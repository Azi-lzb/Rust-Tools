//! Isolated Python/openpyxl adapter for batch edits to existing XLSX files.
//!
//! Bundled Python runs out of process. A CLI scope can reuse a compatible
//! worker while each plan keeps its own workbook, snapshot and validation.

use crate::{
    worker_process::WorkerProcess, BackendCapability, BackendFailure, EditBackend, EditOperation,
    EditOperationKind, ExcelEditPlan, OutputValidator, PreservationRequirement, RangeStyleMode,
    WorkbookFormat,
};
use anyhow::{bail, Context, Result};
use excel_reader::{read_workbook, read_workbook_sheets, SheetDump, WorkbookDump};
use serde::Deserialize;
use std::{
    cell::RefCell,
    collections::{BTreeMap, BTreeSet},
    fs::{self, File, OpenOptions},
    io::{Read, Seek, Write},
    path::{Path, PathBuf},
    process::{Command, Stdio},
    sync::atomic::{AtomicU64, Ordering},
    thread,
    time::{Duration, Instant},
};

static SCRATCH_SEQUENCE: AtomicU64 = AtomicU64::new(0);
const DEFAULT_TIMEOUT: Duration = Duration::from_secs(120);
const SPREADSHEET_MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
/// 单个日志流（stdout/stderr 各自）在单次 worker 运行中的最大字节数；
/// 超出即终止进程树，防止 worker 无限输出耗尽磁盘与内存。
const MAX_WORKER_STREAM_BYTES: u64 = 64 * 1024 * 1024;
/// IPC 响应文件的最大字节数；超出即拒绝解析并给出明确诊断。
const MAX_RESPONSE_BYTES: u64 = 64 * 1024 * 1024;
/// 失败诊断中携带的 stderr 摘要保留字节数（首尾各半，超出插入 TRUNCATED 标记）。
const DIAGNOSTIC_KEEP_BYTES: usize = 2048;

#[derive(Clone, Debug)]
pub struct OpenpyxlWorkerConfig {
    pub python_executable: PathBuf,
    pub worker_script: PathBuf,
    pub timeout: Duration,
}

impl OpenpyxlWorkerConfig {
    pub fn new(
        python_executable: impl Into<PathBuf>,
        worker_script: impl Into<PathBuf>,
    ) -> Result<Self> {
        let config = Self {
            python_executable: python_executable.into(),
            worker_script: worker_script.into(),
            timeout: DEFAULT_TIMEOUT,
        };
        config.validate_paths()?;
        Ok(config)
    }

    pub fn with_timeout(mut self, timeout: Duration) -> Result<Self> {
        anyhow::ensure!(
            !timeout.is_zero(),
            "openpyxl worker timeout must be positive"
        );
        self.timeout = timeout;
        Ok(self)
    }

    /// Resolve the isolated runtime layout installed with a product binary.
    /// For `/usr/bin/pytools`, this returns paths under
    /// `/usr/libexec/pytools/openpyxl/`; no PATH lookup is performed.
    pub fn for_product_binary(binary: impl AsRef<Path>, product: &str) -> Option<Self> {
        if product.is_empty()
            || !product
                .bytes()
                .all(|byte| byte.is_ascii_lowercase() || byte.is_ascii_digit() || byte == b'-')
        {
            return None;
        }
        let binary = binary.as_ref();
        let installation_root = binary.parent()?.parent()?;
        let base = installation_root
            .join("libexec")
            .join(product)
            .join("openpyxl");
        Some(Self {
            python_executable: base.join("runtime/bin/python3"),
            worker_script: base.join("worker/openpyxl_worker.py"),
            timeout: DEFAULT_TIMEOUT,
        })
    }

    /// Worker/协议版本。Rust 与 Python 两侧各自只有这一处定义；
    /// 修改任一侧时必须同步修改 crates/excel-editor/python/openpyxl_worker.py
    /// 中的 WORKER_PROTOCOL_VERSION。
    pub const PROTOCOL_VERSION: u32 = 1;

    /// 启动一次轻量握手探测（带共享缓存）。预检与实际执行共用同一实现，
    /// 保证“预检确认可用”意味着“执行使用同一运行时并通过同一握手”。
    /// 成功结果按运行时身份缓存；失败不缓存，下次调用会重新探测。
    pub fn verify_handshake(&self) -> Result<(), String> {
        verify_handshake_cached(self).map(|_| ())
    }
}

/// 运行时解析所依赖的进程环境快照。显式注入以支持无全局环境副作用的测试。
#[derive(Clone, Debug, Default)]
pub struct RuntimeResolution {
    /// 当前程序目录（current_exe 的父目录）；None 表示无法定位。
    pub exe_dir: Option<PathBuf>,
    /// PYTOOLS_OPENPYXL_PYTHON 显式覆盖。
    pub python_override: Option<PathBuf>,
    /// PYTOOLS_OPENPYXL_WORKER 显式覆盖。
    pub worker_override: Option<PathBuf>,
    /// 是否允许开发树回退（仅 Debug 构建，或 PYTOOLS_OPENPYXL_DEV_TREE=1）。
    pub allow_dev_tree: bool,
}

impl RuntimeResolution {
    /// 从真实进程环境构造解析输入。
    pub fn from_process() -> Self {
        Self {
            exe_dir: std::env::current_exe()
                .ok()
                .and_then(|exe| exe.parent().map(Path::to_path_buf)),
            python_override: std::env::var_os("PYTOOLS_OPENPYXL_PYTHON").map(PathBuf::from),
            worker_override: std::env::var_os("PYTOOLS_OPENPYXL_WORKER").map(PathBuf::from),
            allow_dev_tree: cfg!(debug_assertions)
                || std::env::var_os("PYTOOLS_OPENPYXL_DEV_TREE").is_some_and(|value| value == "1"),
        }
    }
}

impl OpenpyxlWorkerConfig {
    /// 依次按以下顺序解析 openpyxl 运行时（第一个齐全者胜出）：
    /// 1) PYTOOLS_OPENPYXL_PYTHON + PYTOOLS_OPENPYXL_WORKER 显式覆盖
    ///    （两者必须同时有效；仅设置一个或路径无效均返回清晰配置错误）；
    /// 2) `<安装根>/libexec/<product>/openpyxl/...`（Linux deb 布局）；
    /// 3) `<exe目录>/python/{python.exe|python3, openpyxl_worker.py}`
    ///    （Windows ZIP 布局，同时兼容 runtime/bin 变体）；
    /// 4) 开发树回退（仅 debug 构建或 PYTOOLS_OPENPYXL_DEV_TREE=1 时启用；
    ///    解释器必须由 PYTOOLS_OPENPYXL_PYTHON 显式提供）。
    ///
    /// 永远不做 PATH 裸 python 回退——“系统恰好装了 Python”不构成能力可用。
    /// 返回 Err 时携带具体的查找位置与缺失项，供预检与执行共用同一消息。
    pub fn resolve_runtime(binary: impl AsRef<Path>, product: &str) -> Result<Self> {
        Self::resolve_runtime_with(&RuntimeResolution::from_process(), binary, product)
    }

    /// 解析核心：环境快照由调用方注入（测试不得触碰全局环境变量）。
    pub fn resolve_runtime_with(
        env: &RuntimeResolution,
        binary: impl AsRef<Path>,
        product: &str,
    ) -> Result<Self> {
        let mut searched: Vec<String> = Vec::new();

        // 1) 显式覆盖：两者必须同时有效；无效即配置错误，不得静默回退。
        match (&env.python_override, &env.worker_override) {
            (Some(python), Some(worker)) => {
                let config = Self::new(python.clone(), worker.clone())?;
                if config.python_executable.is_file() && config.worker_script.is_file() {
                    return Ok(config);
                }
                bail!(
                    "PYTOOLS_OPENPYXL_PYTHON / PYTOOLS_OPENPYXL_WORKER 显式覆盖无效：{} 或 {} 不存在。\
                     请修正两个环境变量指向的路径，或同时取消设置以使用发行包自带运行时。",
                    config.python_executable.display(),
                    config.worker_script.display()
                );
            }
            (Some(python), None) => {
                searched.push(format!(
                    "显式覆盖不完整：设置了 PYTOOLS_OPENPYXL_PYTHON={} 但缺少 PYTOOLS_OPENPYXL_WORKER（两个变量必须同时设置）",
                    python.display()
                ));
            }
            (None, Some(worker)) => {
                searched.push(format!(
                    "显式覆盖不完整：设置了 PYTOOLS_OPENPYXL_WORKER={} 但缺少 PYTOOLS_OPENPYXL_PYTHON（两个变量必须同时设置）",
                    worker.display()
                ));
            }
            (None, None) => {}
        }

        // 2) Linux deb 布局。
        if let Some(config) = Self::for_product_binary(&binary, product) {
            if config.available() {
                return Ok(config);
            }
            searched.push(format!(
                "deb 布局：{} 与 {}",
                config.python_executable.display(),
                config.worker_script.display()
            ));
        }

        // 3) Windows ZIP / 分发布局 与 4) 开发树回退。
        if let Some(exe_dir) = &env.exe_dir {
            let python_names: &[&str] = if cfg!(windows) {
                &["python.exe"]
            } else {
                &["python3", "python"]
            };
            for base in [
                exe_dir.join("python"),
                exe_dir.join("python").join("runtime").join("bin"),
            ] {
                for python_name in python_names {
                    let python = base.join(python_name);
                    let worker = exe_dir.join("python").join("openpyxl_worker.py");
                    if python.is_file() && worker.is_file() {
                        return Ok(Self::new(python, worker)?);
                    }
                }
            }
            searched.push(format!(
                "ZIP/分发布局：{}\\python\\（或 python/runtime/bin/）",
                exe_dir.display()
            ));

            // 4) 开发树回退：仅在 debug 构建（或显式 PYTOOLS_OPENPYXL_DEV_TREE=1）
            // 且能找到工作区标记时启用；解释器必须显式提供。
            if env.allow_dev_tree {
                let mut cursor = Some(exe_dir.as_path());
                while let Some(dir) = cursor {
                    if dir.join("Cargo.toml").is_file() {
                        let worker = dir.join("crates/excel-editor/python/openpyxl_worker.py");
                        if let Some(python) = &env.python_override {
                            if python.is_file() {
                                return Ok(Self::new(python.clone(), worker)?);
                            }
                            searched.push(format!(
                                "开发树：PYTOOLS_OPENPYXL_PYTHON={} 不存在",
                                python.display()
                            ));
                        } else {
                            searched.push(format!(
                                "开发树（{}）：需要同时设置 PYTOOLS_OPENPYXL_PYTHON 指向可用解释器；系统 PATH 上的 Python 不构成受支持分发",
                                worker.display()
                            ));
                        }
                        break;
                    }
                    cursor = dir.parent();
                }
            }
        } else {
            searched.push("无法定位当前程序目录（current_exe 不可用）".to_owned());
        }

        Err(anyhow::anyhow!(
            "未找到可用的 openpyxl 运行时（openpyxl worker 不可用），不做 PATH 回退。已按顺序查找：{}。\
             请安装包含 openpyxl 运行时的发行包（deb / ZIP），或同时设置 \
             PYTOOLS_OPENPYXL_PYTHON 与 PYTOOLS_OPENPYXL_WORKER 显式指定。",
            searched.join("；")
        ))
    }

    fn validate_paths(&self) -> Result<()> {
        anyhow::ensure!(
            self.python_executable.is_absolute(),
            "Python executable path must be absolute"
        );
        anyhow::ensure!(
            self.worker_script.is_absolute(),
            "openpyxl worker path must be absolute"
        );
        anyhow::ensure!(
            self.timeout > Duration::ZERO,
            "openpyxl worker timeout must be positive"
        );
        Ok(())
    }

    fn available(&self) -> bool {
        if self.validate_paths().is_err()
            || !self.python_executable.is_file()
            || !self.worker_script.is_file()
        {
            return false;
        }
        #[cfg(unix)]
        {
            use std::os::unix::fs::PermissionsExt;
            return fs::metadata(&self.python_executable)
                .map(|metadata| metadata.permissions().mode() & 0o111 != 0)
                .unwrap_or(false);
        }
        #[cfg(not(unix))]
        true
    }
}

/// 握手探测超时：`--version` 是轻量操作；挂死的运行时同样必须能被终止，
/// 否则一次损坏的环境会把整个修改流程卡死。
const PROBE_TIMEOUT: Duration = Duration::from_secs(30);

/// worker --version 探测：校验协议版本一致并确认 openpyxl 可用。
/// 环境问题（启动失败、缺少 openpyxl、worker 过旧、探测超时）与协议问题
/// （版本不匹配、非法版本输出）在错误文本中明确区分。
fn run_worker_version_probe(config: &OpenpyxlWorkerConfig) -> Result<bool, String> {
    let expected = format!("protocol={}", OpenpyxlWorkerConfig::PROTOCOL_VERSION);
    let stdout_scratch = ScratchFile::create(&std::env::temp_dir(), "openpyxl-probe-stdout")
        .map_err(|error| format!("环境问题：无法缓存握手输出：{error:#}"))?;
    let stderr_scratch = ScratchFile::create(&std::env::temp_dir(), "openpyxl-probe-stderr")
        .map_err(|error| format!("环境问题：无法缓存握手输出：{error:#}"))?;
    let stdout_handle = File::create(stdout_scratch.path())
        .map_err(|error| format!("环境问题：无法写入握手输出：{error}"))?;
    let stderr_handle = File::create(stderr_scratch.path())
        .map_err(|error| format!("环境问题：无法写入握手输出：{error}"))?;
    let python = crate::path_for_external_io(&config.python_executable)
        .map_err(|error| format!("环境问题：Python路径无效：{error}"))?;
    let script = crate::path_for_external_io(&config.worker_script)
        .map_err(|error| format!("环境问题：worker路径无效：{error}"))?;
    let mut command = Command::new(python);
    command
        .arg("-I")
        .arg(script)
        .arg("--version")
        .stdin(Stdio::null())
        .stdout(Stdio::from(stdout_handle))
        .stderr(Stdio::from(stderr_handle));
    let mut worker = match WorkerProcess::spawn(command) {
        Ok(worker) => worker,
        Err(error) => {
            return Err(format!(
                "环境问题：无法启动 Python 运行时（{}）：{error}。\
                 请确认发行包包含完整 openpyxl 运行时，或同时设置 \
                 PYTOOLS_OPENPYXL_PYTHON 与 PYTOOLS_OPENPYXL_WORKER。",
                config.python_executable.display()
            ));
        }
    };
    let started = Instant::now();
    let status = loop {
        match worker.try_wait() {
            Ok(Some(status)) => break Ok(status),
            Ok(None) if started.elapsed() < PROBE_TIMEOUT => {
                if stream_over_cap(stdout_scratch.path(), "stdout").is_some()
                    || stream_over_cap(stderr_scratch.path(), "stderr").is_some()
                {
                    let cleanup = terminate_and_reap(&mut worker);
                    break Err(format!(
                        "环境问题：worker --version 输出超过单次运行上限 \
                         （{MAX_WORKER_STREAM_BYTES} 字节），已终止进程树；清理结果：{cleanup}"
                    ));
                }
                thread::sleep(Duration::from_millis(10))
            }
            Ok(None) => {
                let cleanup = terminate_and_reap(&mut worker);
                break Err(format!(
                    "环境问题：worker --version 探测超时（{} ms），已终止进程树；清理结果：{cleanup}；\
                     Python={}，worker={}",
                    PROBE_TIMEOUT.as_millis(),
                    config.python_executable.display(),
                    config.worker_script.display()
                ));
            }
            Err(error) => {
                let cleanup = terminate_and_reap(&mut worker);
                break Err(format!(
                    "环境问题：等待 worker --version 失败：{error}；清理结果：{cleanup}"
                ));
            }
        }
    };
    let stdout =
        String::from_utf8_lossy(&fs::read(stdout_scratch.path()).unwrap_or_default()).to_string();
    let stderr = truncate_text(
        &String::from_utf8_lossy(&fs::read(stderr_scratch.path()).unwrap_or_default()),
        512,
    );
    let status = match status {
        Ok(status) => status,
        Err(message) => return Err(message),
    };
    if !status.success() {
        if stdout.contains("openpyxl=missing") {
            return Err(format!(
                "环境问题：Python 运行时缺少 openpyxl（{}）。\
                 请重新安装包含 openpyxl 的运行时；stderr: {stderr}",
                truncate_text(stdout.trim(), 256)
            ));
        }
        if status.code() == Some(2) {
            // 旧版 worker 没有 --version（argparse 退出码 2），或解释器
            // 打不开脚本：统一归为环境/版本过旧问题并附 stderr。
            return Err(format!(
                "环境问题：worker 不支持 --version（openpyxl_worker.py 版本过旧、\
                 损坏或脚本无法打开，请更新与程序匹配的发行包）；stderr: {stderr}"
            ));
        }
        return Err(format!(
            "环境问题：worker --version 退出码 {:?}；stderr: {stderr}",
            status.code()
        ));
    }
    if stdout.contains("openpyxl=missing") {
        return Err(format!(
            "环境问题：Python 运行时缺少 openpyxl（{}）。请重新安装包含 openpyxl 的运行时。",
            truncate_text(stdout.trim(), 256)
        ));
    }
    if !stdout.contains(&expected) {
        return Err(format!(
            "协议问题：worker 协议版本不匹配——期望包含 {expected:?}，实际输出 {:?}；\
             openpyxl_worker.py 与程序版本不一致，请重新部署匹配的发行包",
            truncate_text(stdout.trim(), 256)
        ));
    }
    Ok(stdout.lines().any(|line| line.trim() == "resident=1"))
}

/// 日志文本截断：保留首部内容，超长部分以省略标记结尾。
fn truncate_text(text: &str, max_chars: usize) -> String {
    if text.chars().count() <= max_chars {
        return text.to_owned();
    }
    let mut truncated: String = text.chars().take(max_chars).collect();
    truncated.push_str("...[已截断]");
    truncated
}

/// 握手缓存身份：解释器路径 + worker 路径 + 各自的文件版本标识（mtime+大小）。
/// 不得仅用 Python 解释器路径作为缓存键——worker 或运行时被替换后必须重新握手。
#[derive(Clone, Debug, PartialEq, Eq)]
struct RuntimeIdentity {
    python: PathBuf,
    python_marker: Option<(u64, u64)>,
    worker: PathBuf,
    worker_marker: Option<(u64, u64)>,
}

/// 文件版本标识：修改时间（纳秒）+ 大小。读不到时返回 None（视为已变化）。
fn file_identity(path: &Path) -> Option<(u64, u64)> {
    let metadata = fs::metadata(path).ok()?;
    let modified = metadata
        .modified()
        .ok()?
        .duration_since(std::time::UNIX_EPOCH)
        .ok()?;
    Some((modified.as_nanos() as u64, metadata.len()))
}

impl RuntimeIdentity {
    fn of(config: &OpenpyxlWorkerConfig) -> Self {
        Self {
            python: config.python_executable.clone(),
            python_marker: file_identity(&config.python_executable),
            worker: config.worker_script.clone(),
            worker_marker: file_identity(&config.worker_script),
        }
    }
}

/// 版本握手结果缓存：按完整运行时身份缓存成功结果。
/// 失败结果不缓存——环境问题是瞬时的可能性更高，重复探测代价可接受且
/// 能在下一次调用中反映环境修复。
static HANDSHAKE_CACHE: std::sync::Mutex<Option<(RuntimeIdentity, bool)>> =
    std::sync::Mutex::new(None);

/// 轻量握手（带共享缓存）：验证 worker 可启动、协议版本一致、openpyxl 可用。
fn verify_handshake_cached(config: &OpenpyxlWorkerConfig) -> Result<bool, String> {
    let identity = RuntimeIdentity::of(config);
    {
        let cached = HANDSHAKE_CACHE.lock().expect("handshake cache poisoned");
        if let Some((cached_identity, cached_result)) = cached.as_ref() {
            if *cached_identity == identity {
                return Ok(*cached_result);
            }
        }
    }
    let result = run_worker_version_probe(config);
    if let Ok(resident) = result {
        let mut cached = HANDSHAKE_CACHE.lock().expect("handshake cache poisoned");
        *cached = Some((identity, resident));
    }
    result
}

#[cfg(test)]
fn reset_handshake_cache_for_tests() {
    *HANDSHAKE_CACHE.lock().expect("handshake cache poisoned") = None;
}

const RESIDENT_REQUEST_LIMIT: usize = 64;

struct ResidentSession {
    worker: WorkerProcess,
    identity: RuntimeIdentity,
    request: ScratchFile,
    response: ScratchFile,
    _staged: ScratchFile,
    stdout: ScratchFile,
    stderr: ScratchFile,
    completed: usize,
}

impl ResidentSession {
    fn start(config: &OpenpyxlWorkerConfig, identity: RuntimeIdentity) -> Result<Self> {
        let temp = std::env::temp_dir();
        let request = ScratchFile::create(&temp, "openpyxl-resident-request")?;
        let response = ScratchFile::create(&temp, "openpyxl-resident-response")?;
        let staged = ScratchFile::create(&temp, "openpyxl-resident-stage")?;
        let stdout = ScratchFile::create(&temp, "openpyxl-resident-stdout")?;
        let stderr = ScratchFile::create(&temp, "openpyxl-resident-stderr")?;
        let external = crate::path_for_external_io;
        let mut command = Command::new(external(&config.python_executable)?);
        command
            .arg("-I")
            .arg(external(&config.worker_script)?)
            .arg("--request")
            .arg(external(request.path())?)
            .arg("--response")
            .arg(external(response.path())?)
            .arg("--resident-stage")
            .arg(external(staged.path())?)
            .stdin(Stdio::piped())
            .stdout(File::create(stdout.path())?)
            .stderr(File::create(stderr.path())?);
        let worker = WorkerProcess::spawn(command)?;
        Ok(Self {
            worker,
            identity,
            request,
            response,
            _staged: staged,
            stdout,
            stderr,
            completed: 0,
        })
    }

    fn execute(&mut self, request: &[u8], response: &Path, timeout: Duration) -> Result<()> {
        // The worker replaces the response file atomically after finishing.
        // No next request is sent before that replacement is observed.
        fs::write(self.request.path(), request)?;
        fs::write(self.response.path(), [])?;
        let started = Instant::now();
        self.worker
            .stdin_mut()
            .context("missing openpyxl request pipe")?
            .write_all(&[1])?;
        loop {
            if stream_over_cap(self.stdout.path(), "stdout").is_some()
                || stream_over_cap(self.stderr.path(), "stderr").is_some()
            {
                bail!("openpyxl worker diagnostics exceeded the session limit");
            }
            let size = fs::metadata(self.response.path()).map_or(0, |meta| meta.len());
            if size > MAX_RESPONSE_BYTES {
                bail!("openpyxl worker response exceeds the size limit");
            }
            if size > 0 {
                fs::copy(self.response.path(), response)?;
                self.completed += 1;
                return Ok(());
            }
            if let Some(status) = self.worker.try_wait()? {
                bail!(
                    "openpyxl worker exited before responding: {status}; {}",
                    read_diagnostic_bounded(self.stderr.path(), DIAGNOSTIC_KEEP_BYTES)
                );
            }
            if started.elapsed() >= timeout {
                bail!("openpyxl worker timed out after {} ms", timeout.as_millis());
            }
            thread::sleep(Duration::from_millis(10));
        }
    }
}

thread_local! {
    static RESIDENT_SCOPE: RefCell<Option<Option<ResidentSession>>> = const { RefCell::new(None) };
}

/// Reuse an isolated Python process for sequential CLI edits on this thread.
/// An older compatible worker keeps its original per-request execution.
pub fn with_openpyxl_worker_reuse<T>(run: impl FnOnce() -> T) -> T {
    struct Restore(Option<Option<ResidentSession>>);
    impl Drop for Restore {
        fn drop(&mut self) {
            RESIDENT_SCOPE.with(|scope| scope.replace(self.0.take()));
        }
    }
    let _restore = Restore(RESIDENT_SCOPE.with(|scope| scope.replace(Some(None))));
    run()
}

fn run_in_resident_scope(
    config: &OpenpyxlWorkerConfig,
    request: &[u8],
    response: &Path,
) -> Result<bool> {
    RESIDENT_SCOPE.with(|scope| {
        let mut scope = scope.borrow_mut();
        let Some(slot) = scope.as_mut() else {
            return Ok(false);
        };
        let identity = RuntimeIdentity::of(config);
        if slot.as_ref().is_some_and(|session| {
            session.identity != identity || session.completed >= RESIDENT_REQUEST_LIMIT
        }) {
            *slot = None;
        }
        if slot.is_none() {
            *slot = Some(ResidentSession::start(config, identity)?);
        }
        if let Err(error) = slot
            .as_mut()
            .unwrap()
            .execute(request, response, config.timeout)
        {
            // Dropping the controlled process kills and reaps its tree. An
            // uncertain request is never replayed on a replacement process.
            *slot = None;
            return Err(error);
        }
        Ok(true)
    })
}

pub struct OpenpyxlXlsxBackend {
    capability: BackendCapability,
    config: Option<OpenpyxlWorkerConfig>,
    unavailable_reason: Option<String>,
    verify_sheet_names: bool,
    normalize_default_cell_styles: bool,
    preserve_formula_caches: bool,
}

impl OpenpyxlXlsxBackend {
    pub fn with_sheet_verification(mut self, verify_sheet_names: bool) -> Self {
        self.verify_sheet_names = verify_sheet_names;
        self
    }

    pub fn with_default_cell_style_normalization(mut self, enabled: bool) -> Self {
        self.normalize_default_cell_styles = enabled;
        self
    }

    pub fn without_formula_cache_preservation(mut self) -> Self {
        self.preserve_formula_caches = false;
        self
    }

    pub fn with_apply_timeout(mut self, timeout: Duration) -> Result<Self> {
        self.config = self
            .config
            .map(|config| config.with_timeout(timeout))
            .transpose()?;
        Ok(self)
    }

    pub fn new(capability: BackendCapability, config: OpenpyxlWorkerConfig) -> Result<Self> {
        Self::build(capability, Some(config))
    }

    /// Register the candidate against the product's bundled runtime paths.
    /// Missing files mark this registration unsupported, allowing the router
    /// to select another independently qualified backend.
    pub fn for_product_binary(
        capability: BackendCapability,
        binary: impl AsRef<Path>,
        product: &str,
    ) -> Result<Self> {
        let config = OpenpyxlWorkerConfig::resolve_runtime(binary, product)?;
        Self::build(capability, Some(config))
    }

    /// 统一入口：与 for_product_binary 相同的解析顺序，但失败时携带
    /// 完整的查找位置与缺失项（供预检复用，保证预检与执行结论一致）。
    pub fn from_environment_or_product_layout(
        capability: BackendCapability,
        binary: impl AsRef<Path>,
        product: &str,
    ) -> Result<Self> {
        let config = OpenpyxlWorkerConfig::resolve_runtime(binary, product)?;
        Self::build(capability, Some(config))
    }

    /// 预检用：在已解析配置上执行轻量握手（带共享缓存，重复调用开销低）。
    /// 预检通过意味着运行时与 worker 可以实际启动并完成协议版本协商，
    /// 而不只是文件存在。
    pub fn verify_worker_handshake(&self) -> Result<(), String> {
        match self.config.as_ref() {
            Some(config) if config.available() => config.verify_handshake(),
            Some(_) => {
                Err("bundled Python/openpyxl worker paths are missing or not executable".to_owned())
            }
            None => Err("bundled Python/openpyxl worker paths could not be resolved".to_owned()),
        }
    }

    fn build(
        mut capability: BackendCapability,
        config: Option<OpenpyxlWorkerConfig>,
    ) -> Result<Self> {
        anyhow::ensure!(
            capability.engine == crate::EngineId::OpenpyxlWorker,
            "openpyxl backend requires an openpyxl_worker capability"
        );
        anyhow::ensure!(
            capability.format == WorkbookFormat::Xlsx,
            "openpyxl worker supports XLSX only"
        );

        capability
            .operations
            .retain(|operation| supported_operation(*operation));
        // Keep routing limited to capabilities covered by preservation evidence.
        // Runtime validation checks that the saved package and sheets can open.
        capability.preserved.retain(|requirement| {
            matches!(
                requirement,
                PreservationRequirement::CellValuesAndTypes
                    | PreservationRequirement::FormulaText
                    | PreservationRequirement::CommentsAndPositions
                    | PreservationRequirement::Styles
                    | PreservationRequirement::MergedRanges
                    | PreservationRequirement::SheetIdentityAndOrder
                    | PreservationRequirement::ConditionalFormatting
                    | PreservationRequirement::DataValidations
                    | PreservationRequirement::DefinedNames
                    | PreservationRequirement::RowAndColumnDimensions
                    | PreservationRequirement::PageSettings
                    | PreservationRequirement::HeaderFooterText
                    | PreservationRequirement::Relationships
                    | PreservationRequirement::FreezePanes
                    | PreservationRequirement::AutoFilter
            )
        });

        let unavailable_reason = match &config {
            Some(config) if config.available() => None,
            Some(_) => Some(
                "bundled Python/openpyxl worker paths are missing or not executable".to_owned(),
            ),
            None => Some("bundled Python/openpyxl worker paths could not be resolved".to_owned()),
        };
        if unavailable_reason.is_some() {
            capability.status = crate::CapabilityStatus::Unsupported;
        }
        Ok(Self {
            capability,
            config,
            unavailable_reason,
            verify_sheet_names: true,
            normalize_default_cell_styles: true,
            preserve_formula_caches: true,
        })
    }
}

impl EditBackend for OpenpyxlXlsxBackend {
    fn capability(&self) -> &BackendCapability {
        &self.capability
    }

    fn apply(&self, plan: &ExcelEditPlan) -> std::result::Result<(), BackendFailure> {
        self.apply_with_validated_output_sha256(plan).map(|_| ())
    }

    fn apply_with_validated_output_sha256(
        &self,
        plan: &ExcelEditPlan,
    ) -> std::result::Result<Option<String>, BackendFailure> {
        let Some(config) = self.config.as_ref().filter(|config| config.available()) else {
            return Err(BackendFailure::unsupported_before_write(
                self.unavailable_reason
                    .as_deref()
                    .unwrap_or("openpyxl worker is unavailable"),
            ));
        };
        if plan.format != WorkbookFormat::Xlsx {
            return Err(BackendFailure::unsupported_before_write(
                "openpyxl worker accepts XLSX only",
            ));
        }
        if !plan.input.is_file() {
            return Err(BackendFailure::failed(format!(
                "input workbook is missing: {}",
                plan.input.display()
            )));
        }
        let observed = crate::inspect_xlsx_profile(&plan.input).map_err(|error| {
            BackendFailure::failed(format!(
                "inspect source workbook before openpyxl: {error:#}"
            ))
        })?;
        if !observed.inventory_complete {
            return Err(BackendFailure::unsupported_before_write(
                "source workbook contains unverified OOXML parts",
            ));
        }
        if observed.features_present != plan.workbook.features_present
            || observed.format != plan.workbook.format
        {
            return Err(BackendFailure::unsupported_before_write(
                "ExcelEditPlan workbook profile differs from the source package inventory",
            ));
        }
        match merged_non_anchor_payloads(&plan.input, None) {
            Ok(payloads) => {
                if let Some((sheet, cell)) = offending_target_merged_payload(plan, payloads) {
                    return Err(BackendFailure::unsupported_before_write(format!(
                        "openpyxl cannot preserve stored content in merged non-anchor cell {sheet}!{cell}"
                    )));
                }
            }
            Err(error) => {
                return Err(BackendFailure::failed(format!(
                    "inspect merged-cell payloads before openpyxl: {error:#}"
                )));
            }
        }
        if !plan
            .operations
            .iter()
            .all(|operation| supported_operation(operation.kind()))
        {
            return Err(BackendFailure::unsupported_before_write(
                "openpyxl worker does not support the complete operation batch",
            ));
        }
        let mut inspected_imports = BTreeSet::new();
        for operation in &plan.operations {
            if let EditOperation::ImportRange {
                source_workbook,
                source_sheet,
                source_range,
                ..
            } = operation
            {
                if inspected_imports.insert(source_workbook) {
                    let profile =
                        crate::inspect_import_source_profile(source_workbook).map_err(|error| {
                            BackendFailure::failed(format!("inspect ImportRange source: {error:#}"))
                        })?;
                    if !profile.inventory_complete {
                        return Err(BackendFailure::unsupported_before_write(
                            "ImportRange source has an incomplete OOXML package inventory",
                        ));
                    }
                }
                match merged_non_anchor_payloads(
                    source_workbook,
                    Some((source_sheet, source_range)),
                ) {
                    Ok(payloads) => {
                        if let Some((sheet, cell)) = payloads.into_iter().next() {
                            return Err(BackendFailure::unsupported_before_write(format!(
                                "openpyxl cannot preserve ImportRange source content in merged non-anchor cell {sheet}!{cell}"
                            )));
                        }
                    }
                    Err(error) => {
                        return Err(BackendFailure::failed(format!(
                            "inspect ImportRange merged-cell payloads before openpyxl: {error:#}"
                        )));
                    }
                }
            }
        }

        // 版本握手（按运行时身份缓存成功结果）：worker 协议版本不匹配或运行
        // 环境不完整时，在派发前直接判为能力不可用，而不是等到解析响应才发现。
        let resident_supported = verify_handshake_cached(config).map_err(|message| {
            BackendFailure::unsupported_before_write(format!(
                "openpyxl worker 版本握手失败：{message}"
            ))
        })?;

        let parent = plan
            .output
            .parent()
            .filter(|path| !path.as_os_str().is_empty())
            .unwrap_or_else(|| Path::new("."));
        let request_file = match ScratchFile::create(parent, "openpyxl-request") {
            Ok(file) => file,
            Err(error) => {
                return Err(BackendFailure::failed(format!(
                    "create worker request file: {error:#}"
                )));
            }
        };
        let response_file = match ScratchFile::create(parent, "openpyxl-response") {
            Ok(file) => file,
            Err(error) => {
                return Err(BackendFailure::failed(format!(
                    "create worker response file: {error:#}"
                )));
            }
        };
        let stdout_file = match ScratchFile::create(parent, "openpyxl-stdout") {
            Ok(file) => file,
            Err(error) => {
                return Err(BackendFailure::failed(format!(
                    "create worker stdout file: {error:#}"
                )));
            }
        };
        let stderr_file = match ScratchFile::create(parent, "openpyxl-stderr") {
            Ok(file) => file,
            Err(error) => {
                return Err(BackendFailure::failed(format!(
                    "create worker stderr file: {error:#}"
                )));
            }
        };
        // Only filesystem fields cross the Windows extended-path boundary.
        // Keep the original plan for validation, logging and safe publication.
        let mut worker_plan = plan.clone();
        let io_path = |path: &Path| {
            crate::path_for_external_io(path).map_err(|error| {
                BackendFailure::failed(format!("prepare openpyxl file path: {error}"))
            })
        };
        worker_plan.input = io_path(&plan.input)?;
        worker_plan.output = io_path(&plan.output)?;
        for operation in &mut worker_plan.operations {
            if let EditOperation::ImportRange {
                source_workbook, ..
            } = operation
            {
                *source_workbook = io_path(source_workbook)?;
            }
        }
        let request = serde_json::json!({
            "schema_version": 1,
            "request_id": plan.request_id,
            "format": "xlsx",
            "input": worker_plan.input,
            "output": worker_plan.output,
            "plan": worker_plan,
            "verify_sheet_names": self.verify_sheet_names,
            "normalize_default_cell_styles": self.normalize_default_cell_styles,
            "preserve_formula_caches": self.preserve_formula_caches,
            // Older packaged workers only recognize the legacy flag.
            "verify_content": self.verify_sheet_names,
        });
        let request_bytes = serde_json::to_vec(&request).map_err(|error| {
            BackendFailure::failed(format!("serialize openpyxl request: {error}"))
        })?;
        fs::write(request_file.path(), &request_bytes)
            .map_err(|error| BackendFailure::failed(format!("write openpyxl request: {error}")))?;

        let started = Instant::now();
        let reused = if resident_supported {
            run_in_resident_scope(config, &request_bytes, response_file.path())
                .map_err(|error| BackendFailure::failed(format!(
                    "openpyxl 常驻 worker 运行失败：{error:#}；候选输出不会发布。请求={}，耗时={} ms",
                    plan.request_id,
                    started.elapsed().as_millis()
                )))?
        } else {
            false
        };
        let (exit_code, worker_succeeded, elapsed) = if reused {
            (None, true, started.elapsed())
        } else {
            let stdout = File::create(stdout_file.path()).map_err(|error| {
                BackendFailure::failed(format!("open worker stdout capture: {error}"))
            })?;
            let stderr = File::create(stderr_file.path()).map_err(|error| {
                BackendFailure::failed(format!("open worker stderr capture: {error}"))
            })?;
            let mut command = Command::new(io_path(&config.python_executable)?);
            command
                .arg("-I")
                .arg(io_path(&config.worker_script)?)
                .arg("--request")
                .arg(io_path(request_file.path())?)
                .arg("--response")
                .arg(io_path(response_file.path())?)
                .stdin(Stdio::null())
                .stdout(Stdio::from(stdout))
                .stderr(Stdio::from(stderr));
            let started = Instant::now();
            let mut worker = match WorkerProcess::spawn(command) {
                Ok(worker) => worker,
                Err(error) => {
                    return Err(BackendFailure::unsupported_before_write(format!(
                        "启动 openpyxl worker 失败（类别=运行环境不完整）：{error}；\
                         Python={}，worker={}。请确认发行包运行时完整，或同时设置 \
                         PYTOOLS_OPENPYXL_PYTHON 与 PYTOOLS_OPENPYXL_WORKER。",
                        config.python_executable.display(),
                        config.worker_script.display()
                    )));
                }
            };
            let status = loop {
                match worker.try_wait() {
                    Ok(Some(status)) => break status,
                    Ok(None) if started.elapsed() < config.timeout => {
                        // 日志容量治理：轮询期间限制 stdout/stderr 的磁盘增长。
                        if let Some(label) = stream_over_cap(stdout_file.path(), "stdout")
                            .or_else(|| stream_over_cap(stderr_file.path(), "stderr"))
                        {
                            let cleanup = terminate_and_reap(&mut worker);
                            return Err(BackendFailure::failed(format!(
                                "openpyxl worker 的 {label} 输出超过单次运行上限 \
                                 （{MAX_WORKER_STREAM_BYTES} 字节），已终止进程树，\
                                 防止内存与磁盘无界增长；清理结果：{cleanup}；候选输出已废弃。{}",
                                worker_run_diagnostics(
                                    config,
                                    &plan.request_id,
                                    None,
                                    true,
                                    started.elapsed(),
                                )
                            )));
                        }
                        thread::sleep(Duration::from_millis(10))
                    }
                    Ok(None) => {
                        // 超时清理：终止整棵受控进程树（Windows Job Object /
                        // Unix 进程组）并回收直接子进程；候选输出废弃。
                        let cleanup = terminate_and_reap(&mut worker);
                        return Err(BackendFailure::failed(format!(
                            "openpyxl worker 超时（{} ms）：已终止整棵受控进程树；\
                             清理结果：{cleanup}；候选输出已废弃，不会发布。{}",
                            config.timeout.as_millis(),
                            worker_run_diagnostics(
                                config,
                                &plan.request_id,
                                None,
                                true,
                                started.elapsed(),
                            )
                        )));
                    }
                    Err(error) => {
                        let cleanup = terminate_and_reap(&mut worker);
                        return Err(BackendFailure::failed(format!(
                            "等待 openpyxl worker 失败：{error}；清理结果：{cleanup}。{}",
                            worker_run_diagnostics(
                                config,
                                &plan.request_id,
                                None,
                                false,
                                started.elapsed(),
                            )
                        )));
                    }
                }
            };
            (status.code(), status.success(), started.elapsed())
        };
        // 响应文件容量限制：异常巨大的响应不是合法 IPC 输出。
        let response_size = fs::metadata(response_file.path()).map_or(0, |meta| meta.len());
        if response_size > MAX_RESPONSE_BYTES {
            return Err(BackendFailure::failed(format!(
                "openpyxl worker 响应文件 {response_size} 字节，超过单次运行上限 \
                 {MAX_RESPONSE_BYTES} 字节，已拒绝解析；候选输出不会发布。{}",
                worker_run_diagnostics(config, &plan.request_id, exit_code, false, elapsed,)
            )));
        }
        let response_bytes = fs::read(response_file.path()).unwrap_or_default();
        let response: WorkerResponse =
            serde_json::from_slice(&response_bytes).map_err(|error| {
                let diagnostic = read_diagnostic_bounded(stderr_file.path(), DIAGNOSTIC_KEEP_BYTES);
                BackendFailure::failed(format!(
                    "openpyxl worker 响应解析失败（类别=IPC 输出异常）：退出码 {:?}，\
                     响应 {response_size} 字节，JSON 解析错误：{error}；\
                     输出不会发布；stderr 摘要：{diagnostic}。{}",
                    exit_code,
                    worker_run_diagnostics(config, &plan.request_id, exit_code, false, elapsed,)
                ))
            })?;
        if response.schema_version != 1
            || response.request_id.as_deref() != Some(plan.request_id.as_str())
        {
            return Err(BackendFailure::failed(
                "openpyxl worker 响应的协议版本或 request_id 与本次请求不一致（类别=IPC 输出异常）",
            ));
        }
        if response.status == "unsupported_before_write" {
            let error = response
                .error
                .map(|error| worker_failure_message(&error.kind, &error.message))
                .unwrap_or_else(|| "worker 在写入前拒绝了本次修改计划".to_owned());
            return Err(BackendFailure::unsupported_before_write(
                worker_failure_with_diagnostics(error, &response.diagnostics),
            ));
        }
        if response.status == "validation_failed" {
            let issue = response
                .error
                .map(|error| error.message)
                .unwrap_or_else(|| "保存后的工作簿未通过轻度校验".to_owned());
            return Err(BackendFailure::saved_output_validation_failed(
                worker_failure_with_diagnostics(issue, &response.diagnostics),
            ));
        }
        if response.status != "applied" || !worker_succeeded {
            let error = response
                .error
                .map(|error| worker_failure_message(&error.kind, &error.message))
                .unwrap_or_else(|| format!("worker 异常退出（退出码 {:?}）", exit_code));
            let error = worker_failure_with_diagnostics(error, &response.diagnostics);
            let diagnostic = read_diagnostic_bounded(stderr_file.path(), DIAGNOSTIC_KEEP_BYTES);
            return Err(BackendFailure::failed(format!(
                "{error}；stderr 摘要：{diagnostic}。{}",
                worker_run_diagnostics(config, &plan.request_id, exit_code, false, elapsed,)
            )));
        }
        if response.operation_count != Some(plan.operations.len()) {
            return Err(BackendFailure::failed(
                "openpyxl worker applied-operation count mismatch",
            ));
        }
        if response.input_sha256_before.is_none()
            || response.input_sha256_before != response.input_sha256_after
            || response.output_sha256.as_deref().map_or(true, |hash| {
                hash.len() != 64 || !hash.bytes().all(|byte| byte.is_ascii_hexdigit())
            })
        {
            return Err(BackendFailure::failed(
                "openpyxl worker integrity diagnostics are incomplete or inconsistent",
            ));
        }
        Ok(response.output_sha256.map(|hash| hash.to_ascii_lowercase()))
    }
}

fn supported_operation(operation: EditOperationKind) -> bool {
    matches!(
        operation,
        EditOperationKind::SetCellValue
            | EditOperationKind::SetFormulaText
            | EditOperationKind::DeleteRows
            | EditOperationKind::InsertRows
            | EditOperationKind::SetComment
            | EditOperationKind::SetColumnWidth
            | EditOperationKind::SetRowHeight
            | EditOperationKind::RenameSheet
            | EditOperationKind::CreateSheet
            | EditOperationKind::CreateSheetAt
            | EditOperationKind::SetFreezePanes
            | EditOperationKind::SetAutoFilter
            | EditOperationKind::DeleteSheet
            | EditOperationKind::SetCellFillColor
            | EditOperationKind::CopyRange
            | EditOperationKind::ImportRange
            | EditOperationKind::SetWorkbookCalculationProperties
            | EditOperationKind::SetPageSettings
            | EditOperationKind::ReplaceHeaderText
    )
}

pub struct OpenpyxlXlsxValidator;

impl OutputValidator for OpenpyxlXlsxValidator {
    fn validate(&self, plan: &ExcelEditPlan, candidate_output: &Path) -> Result<()> {
        self.validate_with_print_area_policy(plan, candidate_output, false)
    }

    fn validate_with_notes(
        &self,
        plan: &ExcelEditPlan,
        candidate_output: &Path,
    ) -> Result<Vec<String>> {
        self.validate_internal(plan, candidate_output, false, false, false, None, None)
    }
}

impl OpenpyxlXlsxValidator {
    // Openpyxl keeps absolute print-layout coordinates when rows move. UMYA
    // adjusts them on deletion. Keep each backend's existing contract strict;
    // accepting either address would hide a genuine, unplanned layout change.
    pub(crate) fn validate_with_print_area_policy(
        &self,
        plan: &ExcelEditPlan,
        candidate_output: &Path,
        adjust_print_areas_for_row_deletions: bool,
    ) -> Result<()> {
        self.validate_internal(
            plan,
            candidate_output,
            adjust_print_areas_for_row_deletions,
            false,
            false,
            None,
            None,
        )
        .map(|_| ())
    }

    /// Compatibility entry point: final Aspose candidates must already be clean.
    pub fn validate_with_evaluation_sheet(
        &self,
        plan: &ExcelEditPlan,
        candidate_output: &Path,
    ) -> Result<()> {
        self.validate_sanitized_aspose_and_notes(plan, candidate_output)
            .map(|_| ())
    }

    pub fn validate_with_evaluation_sheet_and_notes(
        &self,
        plan: &ExcelEditPlan,
        candidate_output: &Path,
    ) -> Result<Vec<String>> {
        self.validate_sanitized_aspose_and_notes(plan, candidate_output)
    }

    /// Keep Aspose's equivalent default-style comparison, but require exactly
    /// the business sheets produced by the plan. Never discard a sheet by name.
    pub fn validate_sanitized_aspose(
        &self,
        plan: &ExcelEditPlan,
        candidate_output: &Path,
    ) -> Result<()> {
        self.validate_sanitized_aspose_and_notes(plan, candidate_output)
            .map(|_| ())
    }

    pub fn validate_sanitized_aspose_and_notes(
        &self,
        plan: &ExcelEditPlan,
        candidate_output: &Path,
    ) -> Result<Vec<String>> {
        self.validate_internal(plan, candidate_output, false, true, false, None, None)
    }

    /// The fill worker changes styles only. Check the original values and
    /// formula caches from the same readback used for the other validations.
    pub fn validate_fill_with_cached_values(
        &self,
        plan: &ExcelEditPlan,
        candidate_output: &Path,
        expected_sheet_count: usize,
    ) -> Result<()> {
        anyhow::ensure!(
            plan.operations
                .iter()
                .all(|op| matches!(op, EditOperation::SetCellFillColor { .. })),
            "exact fill readback requires a fill-only plan"
        );
        let sheets: BTreeSet<_> = plan
            .operations
            .iter()
            .filter_map(|operation| match operation {
                EditOperation::SetCellFillColor { sheet, .. } => Some(sheet.as_str()),
                _ => None,
            })
            .collect();
        let roster = if !sheets.is_empty()
            && package_preserves_unedited_parts(
                &plan.input,
                candidate_output,
                &sheets,
                &["xl/styles.xml"],
                None,
            )? {
            let styles = |path: &Path| -> Result<_> {
                let mut archive = zip::ZipArchive::new(File::open(path)?)?;
                read_zip_part(&mut archive, "xl/styles.xml")
            };
            if style_tables_have_original_prefix(
                &styles(&plan.input)?,
                &styles(candidate_output)?,
                &["fills", "cellXfs"],
            )? {
                Some(excel_reader::read_sheet_names(candidate_output)?)
            } else {
                None
            }
        } else {
            None
        };
        self.validate_internal(
            plan,
            candidate_output,
            false,
            false,
            false,
            roster.as_deref().map(|names| (&sheets, names)),
            Some(expected_sheet_count),
        )
        .map(|_| ())
    }

    pub fn validate_static_print_import(
        &self,
        plan: &ExcelEditPlan,
        candidate_output: &Path,
    ) -> Result<()> {
        self.validate_internal(plan, candidate_output, false, true, true, None, None)
            .map(|_| ())
    }

    /// Reuse the semantic checks on edited worksheets after proving that the
    /// other package content is unchanged. Return false if a full check is needed.
    pub fn try_validate_local_row_split(
        &self,
        plan: &ExcelEditPlan,
        candidate: &Path,
    ) -> Result<bool> {
        let mut sheets = BTreeSet::new();
        for operation in &plan.operations {
            let sheet = match operation {
                EditOperation::DeleteRows { sheet, .. }
                | EditOperation::InsertRows { sheet, .. }
                | EditOperation::SetRowHeight { sheet, .. }
                | EditOperation::SetCellValue { sheet, .. } => sheet,
                EditOperation::ImportRange {
                    target_sheet,
                    style_mode: RangeStyleMode::Full,
                    copy_values: false,
                    copy_formulas: false,
                    copy_comments: false,
                    copy_merges: false,
                    ..
                } => target_sheet,
                _ => return Ok(false),
            };
            sheets.insert(sheet.as_str());
        }
        if sheets.is_empty() || !package_preserves_unedited_parts(
            &plan.input,
            candidate,
            &sheets,
            &["xl/workbook.xml", "xl/_rels/workbook.xml.rels", "[Content_Types].xml", "xl/calcChain.xml"],
            Some("xl/calcChain.xml"),
        )? {
            return Ok(false);
        }
        let expected = excel_reader::read_sheet_names(&plan.input)?;
        let actual = excel_reader::verify_readable_workbook(candidate)?;
        anyhow::ensure!(actual == expected, "拆分候选改变了工作表清单或顺序");
        self.validate_internal(
            plan,
            candidate,
            false,
            true,
            false,
            Some((&sheets, &actual)),
            None,
        )?;
        Ok(true)
    }

    fn validate_internal(
        &self,
        plan: &ExcelEditPlan,
        candidate_output: &Path,
        adjust_print_areas_for_row_deletions: bool,
        aspose_defaults: bool,
        static_print: bool,
        scope: Option<(&BTreeSet<&str>, &[String])>,
        exact_fill_sheet_count: Option<usize>,
    ) -> Result<Vec<String>> {
        let read = |path: &Path| match scope {
            Some((sheets, _)) => read_workbook_sheets(path, sheets),
            None => read_workbook(path),
        };
        let source = read(&plan.input).context("read source workbook for openpyxl validation")?;
        let output = read(candidate_output)
            .context("reopen openpyxl candidate with Calamine/OOXML reader")?;
        let profile = crate::inspect_ooxml_workbook_profile(candidate_output)?;
        anyhow::ensure!(
            profile.inventory_complete,
            "openpyxl output contains unknown OOXML parts"
        );
        anyhow::ensure!(
            !output.sheets.is_empty(),
            "openpyxl output contains no worksheets"
        );
        validate_sheet_names(&source.sheets, &output.sheets, &plan.operations)?;
        if let Some(expected) = exact_fill_sheet_count {
            match scope {
                Some((selected, roster)) => anyhow::ensure!(
                    roster.len() == expected && source.sheets.len() == selected.len(),
                    "填色回执与工作表数不一致"
                ),
                None => anyhow::ensure!(
                    source.sheets.len() == expected && output.sheets.len() == expected,
                    "填色回执与工作表数不一致"
                ),
            }
            for (before, after) in source.sheets.iter().zip(&output.sheets) {
                anyhow::ensure!(
                    before.values == after.values
                        && before.formulas == after.formulas
                        && before.formula_status == after.formula_status,
                    "填色候选的单元格值、公式或缓存发生变化：{}",
                    before.name
                );
            }
        }
        let mut imports = BTreeMap::<&Path, BTreeSet<&str>>::new();
        for operation in &plan.operations {
            if let EditOperation::ImportRange {
                source_workbook,
                source_sheet,
                ..
            } = operation
            {
                imports
                    .entry(source_workbook)
                    .or_default()
                    .insert(source_sheet);
            }
        }
        let imports = imports
            .into_iter()
            .map(|(path, names)| {
                let mut workbook = read_workbook_sheets(path, &names).with_context(|| {
                    format!(
                        "read ImportRange source {} for output validation",
                        path.display()
                    )
                })?;
                if static_print {
                    for sheet in &mut workbook.sheets {
                        sheet.values.retain(|address, value| {
                            !(sheet.formulas.contains_key(address)
                                && value.get("value").and_then(serde_json::Value::as_str)
                                    == Some(""))
                        });
                    }
                }
                Ok((path, workbook))
            })
            .collect::<Result<BTreeMap<_, _>>>()?;
        validate_requested_operations(
            &source.sheets,
            &output.sheets,
            &plan.operations,
            !plan.preserve.contains(&PreservationRequirement::Styles),
            &imports,
        )?;
        validate_calculation_properties(candidate_output, &plan.operations)?;
        let mut notes = Vec::new();
        if plan.operations.iter().any(needs_umya_readback)
            || plan.preserve.contains(&PreservationRequirement::Styles)
        {
            notes = validate_umya_readback(
                plan,
                candidate_output,
                is_append_only(plan, &source.sheets)?,
                static_print,
                scope.map(|(sheets, _)| sheets),
            )?;
        }
        let fill_scope = scope.filter(|_| exact_fill_sheet_count.is_some()).map(|(sheets, _)| sheets);
        let read_array_results = |path: &Path| match fill_scope {
            Some(sheets) => ArrayFormulaResults::read_sheets(path, sheets),
            None => ArrayFormulaResults::read(path),
        };
        let array_results = read_array_results(&plan.input)?;
        if plan
            .preserve
            .contains(&PreservationRequirement::FormulaText)
            && !array_results.ranges.is_empty()
        {
            let actual = read_array_results(candidate_output)?;
            let order = source
                .sheets
                .iter()
                .map(|s| s.name.clone())
                .collect::<Vec<_>>();
            let (retained, _) = planned_sheet_provenance(&order, &plan.operations)?;
            for (old_name, ranges) in &array_results.ranges {
                let Some(new_name) = retained.get(old_name) else {
                    continue;
                };
                // Structural edits have their own reference-rewrite contract.
                // Here protect stationary array extent as well as anchor text.
                if plan.operations.iter().any(|op| matches!(op,
                    EditOperation::InsertRows {sheet,..} | EditOperation::DeleteRows {sheet,..}
                    | EditOperation::InsertColumns {sheet,..} | EditOperation::DeleteColumns {sheet,..} if sheet == old_name)) { continue; }
                for range in ranges {
                    let anchor = format!("{}{}", column_letters(range.1), range.0);
                    if cell_formula_is_modified(old_name, &anchor, &plan.operations) {
                        continue;
                    }
                    anyhow::ensure!(
                        actual
                            .ranges
                            .get(new_name)
                            .is_some_and(|r| r.contains(range)),
                        "unmodified array formula extent changed at {old_name}!{anchor}"
                    );
                }
            }
        }
        if exact_fill_sheet_count.is_none() {
            validate_preserved_values_with_array_results(
                &source.sheets,
                &output.sheets,
                plan,
                &array_results,
            )?;
            let formula_sheets = match scope {
                Some((_, names)) => names.iter().map(String::as_str).collect::<Vec<_>>(),
                None => output
                    .sheets
                    .iter()
                    .map(|sheet| sheet.name.as_str())
                    .collect(),
            };
            validate_preserved_formulas_with_roster(
                &source.sheets,
                &output.sheets,
                plan,
                &formula_sheets,
            )?;
        }
        validate_preserved_comments(&source.sheets, &output.sheets, plan)?;
        validate_preserved_merges(&source.sheets, &output.sheets, plan, &imports)?;
        validate_preserved_ooxml_metadata_internal(
            &plan.input,
            candidate_output,
            plan,
            adjust_print_areas_for_row_deletions,
            aspose_defaults,
            fill_scope,
        )?;
        validate_requested_sheet_layout(plan, candidate_output)?;
        Ok(notes)
    }
}

fn package_preserves_unedited_parts(
    input: &Path,
    candidate: &Path,
    edited_sheets: &BTreeSet<&str>,
    editable_parts: &[&str],
    optional_part: Option<&str>,
) -> Result<bool> {
    let parts = worksheet_parts_by_name(input)?;
    if parts != worksheet_parts_by_name(candidate)? {
        return Ok(false);
    }
    let editable = |name: &str| {
        editable_parts.contains(&name)
            || edited_sheets
                .iter()
                .any(|sheet| parts.get(*sheet).is_some_and(|part| part == name))
    };
    let mut before = zip::ZipArchive::new(File::open(input)?)?;
    let mut after = zip::ZipArchive::new(File::open(candidate)?)?;
    let names =
        |zip: &zip::ZipArchive<File>| zip.file_names().map(str::to_owned).collect::<BTreeSet<_>>();
    let before_names = names(&before);
    let after_names = names(&after);
    if before_names.len() != before.len()
        || after_names.len() != after.len()
        || before_names
            .symmetric_difference(&after_names)
            .any(|name| Some(name.as_str()) != optional_part)
    {
        return Ok(false);
    }
    let mut source = Vec::new();
    let mut output = Vec::new();
    for name in before_names.iter().filter(|name| !editable(name)) {
        let mut a = before.by_name(name)?;
        let mut b = after.by_name(name)?;
        if a.size() != b.size() || a.crc32() != b.crc32() {
            return Ok(false);
        }
        source.clear();
        output.clear();
        a.read_to_end(&mut source)?;
        b.read_to_end(&mut output)?;
        if source != output {
            return Ok(false);
        }
    }
    Ok(true)
}

/// Existing style indices must resolve to the same records after appending
/// fills or number formats. New number formats cannot reuse an existing ID.
pub fn style_tables_have_original_prefix(
    source: &str,
    candidate: &str,
    extendable: &[&str],
) -> Result<bool> {
    let source_doc = roxmltree::Document::parse(source)?;
    let candidate_doc = roxmltree::Document::parse(candidate)?;
    let left = source_doc.root_element();
    let right = candidate_doc.root_element();
    let fixed = |node: &roxmltree::Node<'_, '_>| {
        node.is_element()
            && !(node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
                && extendable.contains(&node.tag_name().name()))
    };
    if !left.has_tag_name((SPREADSHEET_MAIN_NS, "styleSheet"))
        || left.tag_name() != right.tag_name()
        || !left
            .attributes()
            .map(|a| (a.namespace(), a.name(), a.value()))
            .eq(right
                .attributes()
                .map(|a| (a.namespace(), a.name(), a.value())))
        || !left
            .namespaces()
            .map(|n| (n.name(), n.uri()))
            .eq(right.namespaces().map(|n| (n.name(), n.uri())))
        || !left
            .children()
            .filter(fixed)
            .map(|n| &source[n.range()])
            .eq(right
                .children()
                .filter(fixed)
                .map(|n| &candidate[n.range()]))
    {
        return Ok(false);
    }
    for &name in extendable {
        let mut old = left
            .children()
            .filter(|n| n.has_tag_name((SPREADSHEET_MAIN_NS, name)));
        let mut new = right
            .children()
            .filter(|n| n.has_tag_name((SPREADSHEET_MAIN_NS, name)));
        let (before, after) = (old.next(), new.next());
        if old.next().is_some() || new.next().is_some() {
            return Ok(false);
        }
        let entry_name = match name {
            "numFmts" => "numFmt",
            "fills" => "fill",
            "cellXfs" => "xf",
            _ => return Ok(false),
        };
        if after.is_some_and(|table| {
            table
                .children()
                .filter(roxmltree::Node::is_element)
                .any(|node| !node.has_tag_name((SPREADSHEET_MAIN_NS, entry_name)))
        }) {
            return Ok(false);
        }
        if let Some(before) = before {
            let Some(after) = after else {
                return Ok(false);
            };
            let attributes = |attr: &roxmltree::Attribute<'_, '_>| attr.name() != "count";
            let entries = before.children().filter(roxmltree::Node::is_element);
            if !before
                .attributes()
                .filter(attributes)
                .map(|a| (a.namespace(), a.name(), a.value()))
                .eq(after
                    .attributes()
                    .filter(attributes)
                    .map(|a| (a.namespace(), a.name(), a.value())))
                || !before
                    .namespaces()
                    .map(|n| (n.name(), n.uri()))
                    .eq(after.namespaces().map(|n| (n.name(), n.uri())))
                || !entries.clone().map(|n| &source[n.range()]).eq(after
                    .children()
                    .filter(roxmltree::Node::is_element)
                    .take(entries.count())
                    .map(|n| &candidate[n.range()]))
            {
                return Ok(false);
            }
        }
        if name == "numFmts" {
            let mut ids = BTreeSet::new();
            let original_count = before.map_or(0, |table| {
                table.children().filter(roxmltree::Node::is_element).count()
            });
            if let Some(table) = after {
                if !table
                    .children()
                    .filter(roxmltree::Node::is_element)
                    .enumerate()
                    .all(|(index, node)| {
                        node.attribute("numFmtId")
                            .and_then(|id| id.parse::<u32>().ok())
                            .is_some_and(|id| {
                                (index < original_count || id >= 164) && ids.insert(id)
                            })
                    })
                {
                    return Ok(false);
                }
            }
        }
    }
    Ok(true)
}

/// Prove the scope from the actual operations and original data, not a menu
/// label. No replacement, overwrite, row movement or style operation qualifies.
fn is_append_only(plan: &ExcelEditPlan, sheets: &[SheetDump]) -> Result<bool> {
    let mut last_rows = BTreeMap::new();
    for sheet in sheets {
        let mut last = 0;
        for address in sheet
            .values
            .keys()
            .chain(sheet.formulas.keys())
            .chain(sheet.comments.keys())
        {
            last = last.max(parse_cell(address)?.0);
        }
        for range in &sheet.merges {
            last = last.max(parse_range(range)?.2);
        }
        last_rows.insert(sheet.name.as_str(), last);
    }
    let mut wrote = false;
    for op in &plan.operations {
        match op {
            EditOperation::SetCellValue { sheet, cell, .. }
            | EditOperation::SetFormulaText { sheet, cell, .. } => {
                let Some(last) = last_rows.get(sheet.as_str()) else {
                    return Ok(false);
                };
                if parse_cell(cell)?.0 <= *last {
                    return Ok(false);
                }
                wrote = true;
            }
            _ => return Ok(false),
        }
    }
    Ok(wrote)
}

#[derive(Clone, Debug, Eq, Ord, PartialEq, PartialOrd)]
struct CanonicalXmlElement {
    name: String,
    attributes: Vec<(String, String, String)>,
    text: Option<String>,
    children: Vec<Self>,
}

#[derive(Clone, Debug, Default, Eq, PartialEq)]
struct WorkbookPreservationSnapshot {
    sheet_order: Vec<String>,
    defined_names: Vec<CanonicalDefinedName>,
    dimensions: Vec<(
        String,
        Vec<CanonicalXmlElement>,
        Vec<(String, Vec<(String, String)>)>,
    )>,
    page_settings: Vec<(String, Vec<CanonicalXmlElement>)>,
    header_footers: Vec<(String, Option<CanonicalXmlElement>)>,
    conditional_formatting: Vec<(String, Vec<CanonicalXmlElement>)>,
    data_validations: Vec<(String, Option<CanonicalXmlElement>)>,
    relationships: Vec<(String, Vec<CanonicalXmlElement>)>,
    freeze_panes: Vec<(String, Option<CanonicalXmlElement>)>,
    auto_filters: Vec<(String, Option<CanonicalXmlElement>)>,
}

#[derive(Clone, Debug, Eq, Ord, PartialEq, PartialOrd)]
struct CanonicalDefinedName {
    /// The owning worksheet for a local name, resolved from localSheetId.
    /// `None` denotes a workbook-scoped name.
    scope: Option<String>,
    /// The full definedName XML except for localSheetId, which is an order
    /// dependent index rather than a worksheet identity.
    element: CanonicalXmlElement,
}

type DimensionAttributeKey = (String, String);
type DimensionAttributes = BTreeMap<DimensionAttributeKey, String>;
type ColumnDimensionMap = BTreeMap<u32, DimensionAttributes>;
type RowDimensionMap = BTreeMap<u32, DimensionAttributes>;

fn canonical_column_dimensions(
    elements: &[CanonicalXmlElement],
    modified_columns: &BTreeSet<u32>,
) -> Result<ColumnDimensionMap> {
    let mut dimensions = ColumnDimensionMap::new();
    for element in elements {
        let attribute = |name: &str| {
            element
                .attributes
                .iter()
                .find(|(namespace, attribute_name, _)| {
                    namespace.is_empty() && attribute_name == name
                })
                .map(|(_, _, value)| value.as_str())
        };
        let min = attribute("min")
            .context("worksheet column dimension is missing its min attribute")?
            .parse::<u32>()
            .context("parse worksheet column dimension min")?;
        let max = attribute("max")
            .context("worksheet column dimension is missing its max attribute")?
            .parse::<u32>()
            .context("parse worksheet column dimension max")?;
        anyhow::ensure!(
            min > 0 && min <= max && max <= 16_384,
            "worksheet column dimension range {min}..={max} is invalid"
        );

        let attributes = element
            .attributes
            .iter()
            .filter(|(namespace, name, _)| {
                !(namespace.is_empty() && matches!(name.as_str(), "min" | "max"))
            })
            .map(|(namespace, name, value)| ((namespace.clone(), name.clone()), value.clone()))
            .collect::<DimensionAttributes>();
        for column in min..=max {
            let mut effective_attributes = attributes.clone();
            if modified_columns.contains(&column) {
                // The requested width is checked independently by Rust readback.
                // Preserve all other properties on the same column.
                effective_attributes.remove(&(String::new(), "width".to_owned()));
                effective_attributes.remove(&(String::new(), "customWidth".to_owned()));
            }
            if effective_attributes.is_empty() {
                continue;
            }
            if let Some(existing) = dimensions.get(&column) {
                anyhow::ensure!(
                    existing == &effective_attributes,
                    "worksheet column dimension ranges overlap with conflicting attributes at column {column}"
                );
            } else {
                dimensions.insert(column, effective_attributes);
            }
        }
    }
    Ok(dimensions)
}

fn canonical_row_dimensions(
    elements: &[(String, Vec<(String, String)>)],
    modified_rows: &BTreeSet<u32>,
) -> Result<RowDimensionMap> {
    let mut dimensions = RowDimensionMap::new();
    for (row_id, attributes) in elements {
        let row = row_id
            .parse::<u32>()
            .with_context(|| format!("parse worksheet row dimension index {row_id:?}"))?;
        anyhow::ensure!(
            (1..=1_048_576).contains(&row),
            "worksheet row dimension index {row} is out of range"
        );
        let attributes = attributes
            .iter()
            .filter(|(name, _)| name != "r")
            .map(|(name, value)| ((String::new(), name.clone()), value.clone()))
            .collect::<DimensionAttributes>();
        let mut attributes = attributes;
        // OOXML row style `s` is only applied when customFormat is true.
        // Openpyxl can serialize an otherwise unformatted row with an empty
        // default style index (`s="33"`, for example) while omitting
        // customFormat. Treat that representation as equivalent to no row
        // style, but keep checking the index whenever the row style is active.
        let row_style_is_applied = attributes
            .get(&(String::new(), "customFormat".to_owned()))
            .is_some_and(|value| matches!(value.as_str(), "1" | "true"));
        if !row_style_is_applied {
            attributes.remove(&(String::new(), "s".to_owned()));
        }
        if modified_rows.contains(&row) {
            // The requested height is checked independently by Rust readback.
            attributes.remove(&(String::new(), "ht".to_owned()));
            attributes.remove(&(String::new(), "customHeight".to_owned()));
        }
        if attributes.is_empty() {
            continue;
        }
        anyhow::ensure!(
            dimensions.insert(row, attributes).is_none(),
            "duplicate worksheet row dimension index {row}"
        );
    }
    Ok(dimensions)
}

fn shift_row_indices_for_insert(
    indices: BTreeSet<u32>,
    first_row: u32,
    count: u32,
) -> Result<BTreeSet<u32>> {
    indices
        .into_iter()
        .map(|row| {
            let shifted = if row >= first_row {
                row.checked_add(count)
                    .context("row dimension index overflows after row insertion")?
            } else {
                row
            };
            anyhow::ensure!(
                shifted <= 1_048_576,
                "row dimension index exceeds the worksheet limit after row insertion"
            );
            Ok(shifted)
        })
        .collect()
}

fn shift_row_indices_for_delete(
    indices: BTreeSet<u32>,
    first_row: u32,
    count: u32,
) -> Result<BTreeSet<u32>> {
    let last_deleted = first_row
        .checked_add(
            count
                .checked_sub(1)
                .context("row deletion count must not be zero")?,
        )
        .context("row deletion range overflows")?;
    indices
        .into_iter()
        .filter_map(|row| {
            if (first_row..=last_deleted).contains(&row) {
                None
            } else if row > last_deleted {
                Some(
                    row.checked_sub(count)
                        .context("row dimension index underflows after row deletion"),
                )
            } else {
                Some(Ok(row))
            }
        })
        .collect()
}

fn insert_row_dimensions(
    rows: RowDimensionMap,
    first_row: u32,
    count: u32,
) -> Result<RowDimensionMap> {
    let mut shifted = RowDimensionMap::new();
    for (row, attributes) in rows {
        let shifted_row = if row >= first_row {
            row.checked_add(count)
                .context("row dimension index overflows after row insertion")?
        } else {
            row
        };
        anyhow::ensure!(
            shifted_row <= 1_048_576,
            "row dimension index exceeds the worksheet limit after row insertion"
        );
        anyhow::ensure!(
            shifted.insert(shifted_row, attributes).is_none(),
            "row dimension collision after row insertion"
        );
    }
    Ok(shifted)
}

fn delete_row_dimensions(
    rows: RowDimensionMap,
    first_row: u32,
    count: u32,
) -> Result<RowDimensionMap> {
    let last_deleted = first_row
        .checked_add(
            count
                .checked_sub(1)
                .context("row deletion count must not be zero")?,
        )
        .context("row deletion range overflows")?;
    let mut shifted = RowDimensionMap::new();
    for (row, attributes) in rows {
        if (first_row..=last_deleted).contains(&row) {
            continue;
        }
        let shifted_row = if row > last_deleted {
            row.checked_sub(count)
                .context("row dimension index underflows after row deletion")?
        } else {
            row
        };
        anyhow::ensure!(
            shifted.insert(shifted_row, attributes).is_none(),
            "row dimension collision after row deletion"
        );
    }
    Ok(shifted)
}

fn expected_row_dimensions_after_plan(
    mut rows: RowDimensionMap,
    source_sheet: &str,
    output_sheet: &str,
    operations: &[EditOperation],
) -> Result<(RowDimensionMap, BTreeSet<u32>)> {
    let sheet_names = [source_sheet, output_sheet];
    let mut modified_rows = BTreeSet::new();
    for operation in operations {
        match operation {
            EditOperation::SetRowHeight {
                sheet, row_index, ..
            } if sheet_names.contains(&sheet.as_str()) => {
                modified_rows.insert(*row_index);
                if let Some(attributes) = rows.get_mut(row_index) {
                    attributes.remove(&(String::new(), "ht".to_owned()));
                    attributes.remove(&(String::new(), "customHeight".to_owned()));
                    if attributes.is_empty() {
                        rows.remove(row_index);
                    }
                }
            }
            EditOperation::InsertRows {
                sheet,
                first_row,
                count,
            } if sheet_names.contains(&sheet.as_str()) => {
                rows = insert_row_dimensions(rows, *first_row, *count)?;
                modified_rows = shift_row_indices_for_insert(modified_rows, *first_row, *count)?;
            }
            EditOperation::DeleteRows {
                sheet,
                first_row,
                count,
            } if sheet_names.contains(&sheet.as_str()) => {
                rows = delete_row_dimensions(rows, *first_row, *count)?;
                modified_rows = shift_row_indices_for_delete(modified_rows, *first_row, *count)?;
            }
            _ => {}
        }
    }
    Ok((rows, modified_rows))
}

fn row_dimension_attributes_match(
    expected: &DimensionAttributes,
    actual: &DimensionAttributes,
) -> bool {
    if expected == actual {
        return true;
    }

    // openpyxl adds customHeight="1" when serializing an existing explicit
    // height. Accept only that observed normalization when the numeric height
    // and every other effective dimension attribute are unchanged.
    let height = (String::new(), "ht".to_owned());
    let custom_height = (String::new(), "customHeight".to_owned());
    if expected.get(&height).is_some()
        && expected.get(&height) == actual.get(&height)
        && !expected.contains_key(&custom_height)
        && actual.get(&custom_height).is_some_and(|value| value == "1")
    {
        let mut normalized_actual = actual.clone();
        normalized_actual.remove(&custom_height);
        return expected == &normalized_actual;
    }
    false
}

fn row_dimension_maps_match(expected: &RowDimensionMap, actual: &RowDimensionMap) -> bool {
    let indices = expected
        .keys()
        .chain(actual.keys())
        .copied()
        .collect::<BTreeSet<_>>();
    indices.into_iter().all(|row| {
        let expected = expected.get(&row).cloned().unwrap_or_default();
        let actual = actual.get(&row).cloned().unwrap_or_default();
        row_dimension_attributes_match(&expected, &actual)
    })
}

fn validate_preserved_dimensions(
    source: &WorkbookPreservationSnapshot,
    output: &WorkbookPreservationSnapshot,
    plan: &ExcelEditPlan,
) -> Result<()> {
    let (retained_sheets, deleted_sheets) =
        planned_sheet_provenance(&source.sheet_order, &plan.operations)?;
    let imported_dimension_targets = plan
        .operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::ImportRange {
                target_sheet,
                copy_row_heights,
                copy_column_widths,
                copy_row_hidden,
                copy_column_hidden,
                copy_outline_levels,
                ..
            } if *copy_row_heights
                || *copy_column_widths
                || *copy_row_hidden
                || *copy_column_hidden
                || *copy_outline_levels =>
            {
                Some(target_sheet.as_str())
            }
            _ => None,
        })
        .collect::<BTreeSet<_>>();

    for (source_sheet, source_columns, source_rows) in &source.dimensions {
        let no_modified_dimensions = BTreeSet::new();
        let original_columns =
            canonical_column_dimensions(source_columns, &no_modified_dimensions)?;
        let original_rows = canonical_row_dimensions(source_rows, &no_modified_dimensions)?;
        if let Some(output_sheet) = retained_sheets.get(source_sheet) {
            // ImportRange intentionally replaces the target sheet's requested
            // row/column dimensions. The worker verifies those copied values
            // against the source workbook; the preservation snapshot still
            // checks every other worksheet in the edited workbook.
            if imported_dimension_targets.contains(output_sheet.as_str()) {
                continue;
            }
            let (output_columns, output_rows) = output
                .dimensions
                .iter()
                .find(|(name, _, _)| name == output_sheet)
                .map(|(_, columns, rows)| (columns, rows))
                .with_context(|| {
                    format!("openpyxl output is missing worksheet dimensions for {output_sheet:?}")
                })?;
            let dimension_sheet_names = [source_sheet.as_str(), output_sheet.as_str()];
            let modified_columns = plan
                .operations
                .iter()
                .filter_map(|operation| match operation {
                    EditOperation::SetColumnWidth {
                        sheet,
                        column_index,
                        ..
                    } if dimension_sheet_names.contains(&sheet.as_str()) => Some(*column_index),
                    _ => None,
                })
                .collect::<BTreeSet<_>>();
            let expected_columns = canonical_column_dimensions(source_columns, &modified_columns)?;
            let actual_columns = canonical_column_dimensions(output_columns, &modified_columns)?;
            let (expected_rows, modified_rows) = expected_row_dimensions_after_plan(
                original_rows.clone(),
                source_sheet,
                output_sheet,
                &plan.operations,
            )?;
            let actual_rows = canonical_row_dimensions(output_rows, &modified_rows)?;
            anyhow::ensure!(
                expected_columns == actual_columns,
                "openpyxl changed preserved column dimensions on worksheet {source_sheet:?}: expected={expected_columns:?}, actual={actual_columns:?}"
            );
            anyhow::ensure!(
                row_dimension_maps_match(&expected_rows, &actual_rows),
                "openpyxl changed preserved row dimensions on worksheet {source_sheet:?}"
            );
            continue;
        }

        if let Some(deleted_as) = deleted_sheets.get(source_sheet) {
            if !original_columns.is_empty() || !original_rows.is_empty() {
                let may_drop = plan.drop_allowed.get(deleted_as).is_some_and(|allowed| {
                    allowed.contains(&PreservationRequirement::RowAndColumnDimensions)
                });
                anyhow::ensure!(
                    may_drop,
                    "openpyxl would remove row or column dimensions from deleted worksheet {source_sheet:?} without an explicit RowAndColumnDimensions drop allowance"
                );
            }
            continue;
        }

        anyhow::bail!(
            "source worksheet {source_sheet:?} has no planned output identity for dimension validation"
        );
    }
    Ok(())
}

#[cfg(test)]
fn validate_preserved_ooxml_metadata(
    input_path: &Path,
    output_path: &Path,
    plan: &ExcelEditPlan,
) -> Result<()> {
    validate_preserved_ooxml_metadata_with_print_area_policy(input_path, output_path, plan, false)
}

fn validate_preserved_ooxml_metadata_with_print_area_policy(
    input_path: &Path,
    output_path: &Path,
    plan: &ExcelEditPlan,
    adjust_print_areas_for_row_deletions: bool,
) -> Result<()> {
    validate_preserved_ooxml_metadata_internal(
        input_path,
        output_path,
        plan,
        adjust_print_areas_for_row_deletions,
        false,
        None,
    )
}

fn validate_preserved_ooxml_metadata_internal(
    input_path: &Path,
    output_path: &Path,
    plan: &ExcelEditPlan,
    adjust_print_areas_for_row_deletions: bool,
    aspose_defaults: bool,
    selected: Option<&BTreeSet<&str>>,
) -> Result<()> {
    let checked = [
        PreservationRequirement::DefinedNames,
        PreservationRequirement::RowAndColumnDimensions,
        PreservationRequirement::PageSettings,
        PreservationRequirement::HeaderFooterText,
        PreservationRequirement::Relationships,
        PreservationRequirement::ConditionalFormatting,
        PreservationRequirement::DataValidations,
        PreservationRequirement::FreezePanes,
        PreservationRequirement::AutoFilter,
    ];
    if !checked
        .iter()
        .any(|requirement| plan.preserve.contains(requirement))
    {
        return Ok(());
    }

    let mut source = workbook_preservation_snapshot(input_path, selected).map_err(|error| {
        anyhow::anyhow!(
            "read source OOXML metadata for openpyxl preservation validation: {error:#}"
        )
    })?;
    let mut output = workbook_preservation_snapshot(output_path, selected).map_err(|error| {
        anyhow::anyhow!(
            "read output OOXML metadata for openpyxl preservation validation: {error:#}"
        )
    })?;

    if aspose_defaults {
        normalize_evaluation_save_defaults(input_path, &mut source)?;
        normalize_evaluation_save_defaults(output_path, &mut output)?;
        // Equal explicit defaults are safe to ignore only when the worksheet
        // defaults themselves have not changed. Hidden/style/outline attributes remain.
        if plan
            .preserve
            .contains(&PreservationRequirement::RowAndColumnDimensions)
        {
            let a = sheet_format_defaults(input_path)?;
            let b = sheet_format_defaults(output_path)?;
            let (identities, _) = planned_sheet_provenance(&source.sheet_order, &plan.operations)?;
            anyhow::ensure!(
                identities
                    .iter()
                    .all(|(source_name, output_name)| b.get(output_name) == a.get(source_name)),
                "Aspose changed worksheet dimension defaults"
            );
        }
    }
    if plan
        .preserve
        .contains(&PreservationRequirement::DefinedNames)
    {
        validate_preserved_defined_names_with_print_area_policy(
            &source,
            &output,
            plan,
            adjust_print_areas_for_row_deletions,
        )?;
    }
    if plan
        .preserve
        .contains(&PreservationRequirement::RowAndColumnDimensions)
    {
        validate_preserved_dimensions(&source, &output, plan)?;
    }
    if plan
        .preserve
        .contains(&PreservationRequirement::PageSettings)
    {
        anyhow::ensure!(
            per_sheet_entries_match_for_plan(
                &source.page_settings,
                &output.page_settings,
                &source.sheet_order,
                plan
            )?,
            "openpyxl changed worksheet page settings"
        );
    }
    if plan
        .preserve
        .contains(&PreservationRequirement::HeaderFooterText)
    {
        let mut expected = source.header_footers.clone();
        for operation in &plan.operations {
            if let EditOperation::ReplaceHeaderText {
                sheet,
                search,
                replacement,
            } = operation
            {
                if let Some((_, metadata)) = expected.iter_mut().find(|(name, _)| name == sheet) {
                    if let Some(metadata) = metadata {
                        replace_header_footer_text(metadata, search, replacement);
                    }
                }
            }
        }
        anyhow::ensure!(
            per_sheet_entries_match_for_plan(
                &expected,
                &output.header_footers,
                &source.sheet_order,
                plan
            )?,
            "openpyxl changed worksheet header/footer settings"
        );
    }
    if plan
        .preserve
        .contains(&PreservationRequirement::Relationships)
    {
        let (_, deleted) = planned_sheet_provenance(&source.sheet_order, &plan.operations)?;
        let parts = worksheet_parts_by_name(input_path)?;
        let expected_relationships =
            relationships_for_surviving_sheets(&source.relationships, &parts, &deleted);
        let calc_chain_may_be_invalidated = plan.operations.iter().any(|operation| {
            !matches!(
                operation,
                EditOperation::SetComment { .. }
                    | EditOperation::SetColumnWidth { .. }
                    | EditOperation::SetRowHeight { .. }
                    | EditOperation::SetCellFillColor { .. }
                    | EditOperation::SetPageSettings { .. }
                    | EditOperation::SetFreezePanes { .. }
                    | EditOperation::SetAutoFilter { .. }
                    | EditOperation::ReplaceHeaderText { .. }
                    | EditOperation::SetWorkbookCalculationProperties { .. }
            )
        });
        anyhow::ensure!(
            relationships_preserved(
                &expected_relationships,
                &output.relationships,
                calc_chain_may_be_invalidated,
            ),
            "openpyxl changed OOXML relationships: {}",
            relationship_change_summary(&expected_relationships, &output.relationships)
        );
    }
    if plan
        .preserve
        .contains(&PreservationRequirement::ConditionalFormatting)
    {
        anyhow::ensure!(
            per_sheet_entries_match_for_plan(
                &source.conditional_formatting,
                &output.conditional_formatting,
                &source.sheet_order,
                plan
            )?,
            "openpyxl changed conditional formatting rules"
        );
    }
    if plan
        .preserve
        .contains(&PreservationRequirement::DataValidations)
    {
        anyhow::ensure!(
            per_sheet_entries_match_for_plan(
                &source.data_validations,
                &output.data_validations,
                &source.sheet_order,
                plan
            )?,
            "openpyxl changed data validations"
        );
    }
    if plan
        .preserve
        .contains(&PreservationRequirement::FreezePanes)
    {
        anyhow::ensure!(
            preserved_sheet_metadata_matches(
                &source.freeze_panes,
                &output.freeze_panes,
                &plan.operations,
                EditOperationKind::SetFreezePanes,
            ),
            "openpyxl changed freeze-pane metadata on a preserved worksheet"
        );
    }
    if plan.preserve.contains(&PreservationRequirement::AutoFilter) {
        anyhow::ensure!(
            preserved_sheet_metadata_matches(
                &source.auto_filters,
                &output.auto_filters,
                &plan.operations,
                EditOperationKind::SetAutoFilter,
            ),
            "openpyxl changed AutoFilter metadata on a preserved worksheet"
        );
    }
    Ok(())
}

fn replace_header_footer_text(element: &mut CanonicalXmlElement, search: &str, replacement: &str) {
    let local_name = element.name.rsplit(':').next().unwrap_or(&element.name);
    if matches!(local_name, "oddHeader" | "evenHeader" | "firstHeader") {
        if let Some(text) = element.text.as_mut() {
            *text = text.replace(search, replacement);
        }
        return;
    }
    if matches!(local_name, "oddFooter" | "evenFooter" | "firstFooter") {
        return;
    }
    for child in &mut element.children {
        replace_header_footer_text(child, search, replacement);
    }
}

/// Worksheet order changes are legal edit-plan semantics (MoveSheet), so the
/// workbook-order per-sheet snapshot lists compare through sheet names:
/// every source worksheet must appear with identical content, position must
/// not matter. Content within one worksheet keeps its exact-order
/// comparison; sheet-order correctness is owned by `validate_sheet_names`.
// Aspose serializes default row heights and paperSize=1 explicitly. This is
// comparison-only, scoped to the evaluation validator; no package is rewritten.
fn sheet_format_defaults(path: &Path) -> Result<BTreeMap<String, Vec<(String, String)>>> {
    let mut archive = zip::ZipArchive::new(File::open(path)?)?;
    let mut result = BTreeMap::new();
    for (sheet, part) in worksheet_parts_by_name(path)? {
        let xml = read_zip_part(&mut archive, &part)?;
        let document = roxmltree::Document::parse(&xml)?;
        let mut attrs = document
            .root_element()
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "sheetFormatPr")
            .map(|n| {
                n.attributes()
                    .map(|a| (a.name().to_owned(), a.value().to_owned()))
                    .collect::<Vec<_>>()
            })
            .unwrap_or_default();
        attrs.sort();
        result.insert(sheet, attrs);
    }
    Ok(result)
}
fn normalize_evaluation_save_defaults(
    path: &Path,
    snapshot: &mut WorkbookPreservationSnapshot,
) -> Result<()> {
    let defaults = sheet_format_defaults(path)?;
    for (sheet, _, rows) in &mut snapshot.dimensions {
        let height = defaults
            .get(sheet)
            .and_then(|attrs| attrs.iter().find(|(k, _)| k == "defaultRowHeight"))
            .map(|(_, v)| v);
        for (_, attrs) in rows {
            if !attrs
                .iter()
                .any(|(k, v)| k == "customHeight" && v != "0" && v != "false")
                && attrs.iter().any(|(k, v)| k == "ht" && Some(v) == height)
            {
                attrs.retain(|(k, _)| k != "ht");
            }
        }
    }
    // Only truly empty XML nodes are equivalent to an omitted header/footer;
    // spaces, control codes, attributes and nonempty text must remain checked.
    let mut archive = zip::ZipArchive::new(File::open(path)?)?;
    for (sheet, part) in worksheet_parts_by_name(path)? {
        let xml = read_zip_part(&mut archive, &part)?;
        let document = roxmltree::Document::parse(&xml)?;
        let empty = document
            .root_element()
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "headerFooter")
            .map(|header| {
                header
                    .children()
                    .filter(|n| {
                        n.is_element() && n.attributes().len() == 0 && n.children().next().is_none()
                    })
                    .map(|n| n.tag_name().name().to_owned())
                    .collect::<BTreeSet<_>>()
            })
            .unwrap_or_default();
        if let Some((_, Some(header))) = snapshot
            .header_footers
            .iter_mut()
            .find(|(name, _)| name == &sheet)
        {
            header.children.retain(|child| {
                !empty.contains(child.name.rsplit(':').next().unwrap_or(&child.name))
            });
        }
    }
    for (_, settings) in &mut snapshot.page_settings {
        for setting in settings {
            if setting.name.ends_with(":pageSetup") {
                setting
                    .attributes
                    .retain(|(ns, k, v)| !(ns.is_empty() && k == "paperSize" && v == "1"));
            }
        }
    }
    Ok(())
}

fn per_sheet_entries_match_for_plan<T: PartialEq>(
    source: &[(String, T)],
    output: &[(String, T)],
    source_order: &[String],
    plan: &ExcelEditPlan,
) -> Result<bool> {
    let (names, deleted) = planned_sheet_provenance(source_order, &plan.operations)?;
    Ok(source.iter().all(|(source_name, expected)| {
        // Explicitly deleted identities have no output metadata to preserve.
        // Surviving identities must still exist and retain their attributes.
        if deleted.contains_key(source_name) {
            return true;
        }
        let Some(output_name) = names.get(source_name) else {
            return false;
        };
        output
            .iter()
            .find(|(name, _)| name == output_name)
            .is_some_and(|(_, actual)| actual == expected)
    }))
}

fn per_sheet_entries_match<T: PartialEq>(source: &[(String, T)], output: &[(String, T)]) -> bool {
    source.iter().all(|(name, expected)| {
        output
            .iter()
            .find(|(output_name, _)| output_name == name)
            .is_some_and(|(_, actual)| actual == expected)
    })
}

// A deleted worksheet loses its private relationships and its workbook link.
// Package links and links belonging to surviving worksheets still apply.
fn relationships_for_surviving_sheets(
    source: &[(String, Vec<CanonicalXmlElement>)],
    parts: &BTreeMap<String, String>,
    deleted: &BTreeMap<String, String>,
) -> Vec<(String, Vec<CanonicalXmlElement>)> {
    let removed_parts = deleted
        .keys()
        .filter_map(|name| parts.get(name))
        .map(String::as_str)
        .collect::<BTreeSet<_>>();
    let removed_relationship_parts = removed_parts
        .iter()
        .filter_map(|part| {
            let (parent, file) = part.rsplit_once('/')?;
            Some(format!("{parent}/_rels/{file}.rels"))
        })
        .collect::<BTreeSet<_>>();
    source
        .iter()
        .filter(|(part, _)| !removed_relationship_parts.contains(part))
        .map(|(part, entries)| {
            let retained = entries
                .iter()
                .filter(|entry| {
                    if part != "xl/_rels/workbook.xml.rels" {
                        return true;
                    }
                    let is_worksheet = entry.attributes.iter().any(|(_, name, value)| {
                        name == "Type" && value.ends_with("/relationships/worksheet")
                    });
                    let points_to_deleted = entry.attributes.iter().any(|(_, name, value)| {
                        name == "Target" && removed_parts.contains(value.as_str())
                    });
                    !(is_worksheet && points_to_deleted)
                })
                .cloned()
                .collect();
            (part.clone(), retained)
        })
        .collect()
}

fn relationships_preserved(
    source: &[(String, Vec<CanonicalXmlElement>)],
    output: &[(String, Vec<CanonicalXmlElement>)],
    allow_calc_chain_invalidation: bool,
) -> bool {
    source.iter().all(|(part_name, expected)| {
        let Some((_, actual)) = output
            .iter()
            .find(|(output_part, _)| output_part == part_name)
        else {
            return false;
        };
        let mut unmatched = actual.clone();
        expected
            .iter()
            .filter(|relationship| {
                !(allow_calc_chain_invalidation
                    && part_name == "xl/_rels/workbook.xml.rels"
                    && is_calc_chain_relationship(relationship))
            })
            .all(|relationship| {
                unmatched
                    .iter()
                    .position(|candidate| candidate == relationship)
                    .map(|index| {
                        unmatched.remove(index);
                    })
                    .is_some()
            })
    })
}

fn is_calc_chain_relationship(relationship: &CanonicalXmlElement) -> bool {
    relationship
        .attributes
        .iter()
        .any(|(_, name, value)| name == "Type" && value.ends_with("/relationships/calcChain"))
}

fn relationship_change_summary(
    source: &[(String, Vec<CanonicalXmlElement>)],
    output: &[(String, Vec<CanonicalXmlElement>)],
) -> String {
    let mut changes = Vec::new();
    for (part_name, expected) in source {
        let Some((_, actual)) = output
            .iter()
            .find(|(output_part, _)| output_part == part_name)
        else {
            changes.push(format!("relationship part {part_name:?} is missing"));
            continue;
        };
        let mut unmatched = actual.clone();
        for relationship in expected {
            if let Some(index) = unmatched
                .iter()
                .position(|candidate| candidate == relationship)
            {
                unmatched.remove(index);
            } else {
                changes.push(format!(
                    "relationship part {part_name:?} lost {relationship:?}"
                ));
            }
        }
    }
    changes.join("; ")
}

fn preserved_sheet_metadata_matches(
    source: &[(String, Option<CanonicalXmlElement>)],
    output: &[(String, Option<CanonicalXmlElement>)],
    operations: &[EditOperation],
    operation_kind: EditOperationKind,
) -> bool {
    let (renamed, deleted) = sheet_name_changes(operations);
    source.iter().all(|(source_name, metadata)| {
        if deleted.contains(source_name) {
            return true;
        }
        let output_name = renamed.get(source_name).unwrap_or(source_name);
        let modified_by_plan =
            operations
                .iter()
                .any(|operation| match (operation_kind, operation) {
                    (
                        EditOperationKind::SetFreezePanes,
                        EditOperation::SetFreezePanes { sheet, .. },
                    )
                    | (
                        EditOperationKind::SetAutoFilter,
                        EditOperation::SetAutoFilter { sheet, .. },
                    ) => sheet == source_name || sheet == output_name,
                    _ => false,
                });
        if modified_by_plan {
            return true;
        }
        output
            .iter()
            .find(|(name, _)| name == output_name)
            .is_some_and(|(_, actual)| actual == metadata)
    })
}

fn validate_requested_sheet_layout(plan: &ExcelEditPlan, output_path: &Path) -> Result<()> {
    if !plan.operations.iter().any(|operation| {
        matches!(
            operation,
            EditOperation::SetFreezePanes { .. } | EditOperation::SetAutoFilter { .. }
        )
    }) {
        return Ok(());
    }
    let output = workbook_preservation_snapshot(output_path, None)?;
    for operation in &plan.operations {
        match operation {
            EditOperation::SetFreezePanes { sheet, cell } => {
                let actual = output
                    .freeze_panes
                    .iter()
                    .find(|(name, _)| name == sheet)
                    .and_then(|(_, pane)| pane.as_ref())
                    .and_then(|pane| {
                        pane.attributes.iter().find(|(namespace, name, _)| {
                            namespace.is_empty() && name == "topLeftCell"
                        })
                    })
                    .map(|(_, _, value)| normalize_address(value));
                let expected = cell.as_deref().map(normalize_address);
                anyhow::ensure!(
                    actual == expected,
                    "freeze panes readback mismatch for worksheet {sheet:?}: expected {expected:?}, got {actual:?}"
                );
            }
            EditOperation::SetAutoFilter { sheet, range } => {
                let actual = output
                    .auto_filters
                    .iter()
                    .find(|(name, _)| name == sheet)
                    .and_then(|(_, filter)| filter.as_ref())
                    .and_then(|filter| {
                        filter
                            .attributes
                            .iter()
                            .find(|(namespace, name, _)| namespace.is_empty() && name == "ref")
                    })
                    .map(|(_, _, value)| normalize_range(value));
                let expected = range.as_deref().map(normalize_range);
                anyhow::ensure!(
                    actual == expected,
                    "AutoFilter readback mismatch for worksheet {sheet:?}: expected {expected:?}, got {actual:?}"
                );
            }
            _ => {}
        }
    }
    Ok(())
}

fn workbook_preservation_snapshot(path: &Path, selected: Option<&BTreeSet<&str>>) -> Result<WorkbookPreservationSnapshot> {
    const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const DOCUMENT_REL_NS: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const PACKAGE_REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

    let mut archive = zip::ZipArchive::new(File::open(path)?)?;
    let workbook_xml = read_zip_part(&mut archive, "xl/workbook.xml")?;
    let workbook_document = roxmltree::Document::parse(&workbook_xml)?;
    let workbook_relationships_xml = read_zip_part(&mut archive, "xl/_rels/workbook.xml.rels")?;
    let workbook_relationships_document = roxmltree::Document::parse(&workbook_relationships_xml)?;
    let relationship_targets = workbook_relationships_document
        .root_element()
        .children()
        .filter(|node| {
            node.is_element()
                && node.tag_name().namespace() == Some(PACKAGE_REL_NS)
                && node.tag_name().name() == "Relationship"
        })
        .filter_map(|node| {
            let id = node.attribute("Id")?;
            let target = node.attribute("Target")?;
            let target_mode = node.attribute("TargetMode").unwrap_or_default();
            Some((id.to_owned(), (target.to_owned(), target_mode.to_owned())))
        })
        .collect::<BTreeMap<_, _>>();

    let mut sheet_parts = Vec::new();
    for node in workbook_document.descendants().filter(|node| {
        node.is_element()
            && node.tag_name().namespace() == Some(MAIN_NS)
            && node.tag_name().name() == "sheet"
    }) {
        let name = node
            .attribute("name")
            .context("workbook sheet is missing its name")?;
        let relationship_id = node
            .attributes()
            .find(|attribute| {
                attribute.name() == "id" && attribute.namespace() == Some(DOCUMENT_REL_NS)
            })
            .map(|attribute| attribute.value())
            .context("workbook sheet is missing its relationship id")?;
        let (target, target_mode) = relationship_targets
            .get(relationship_id)
            .with_context(|| format!("worksheet relationship {relationship_id:?} is missing"))?;
        anyhow::ensure!(
            target_mode.is_empty(),
            "worksheet relationship {relationship_id:?} is external"
        );
        sheet_parts.push((name.to_owned(), resolve_opc_target("xl", target)?));
    }

    let mut snapshot = WorkbookPreservationSnapshot::default();
    snapshot.sheet_order = sheet_parts
        .iter()
        .map(|(sheet_name, _)| sheet_name.clone())
        .collect();
    if let Some(defined_names) = workbook_document.descendants().find(|node| {
        node.is_element()
            && node.tag_name().namespace() == Some(MAIN_NS)
            && node.tag_name().name() == "definedNames"
    }) {
        snapshot.defined_names = canonical_defined_names(defined_names, &snapshot.sheet_order)?;
    }

    for (sheet_name, part_name) in sheet_parts {
        if selected.is_some_and(|names| !names.contains(sheet_name.as_str())) {
            continue;
        }
        let xml = read_zip_part(&mut archive, &part_name)
            .with_context(|| format!("read worksheet part {part_name}"))?;
        let document = roxmltree::Document::parse(&xml)
            .with_context(|| format!("parse worksheet part {part_name}"))?;
        let root = document.root_element();

        let column_dimensions = root
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "cols")
            .map(|node| {
                node.children()
                    .filter(|child| child.is_element() && child.tag_name().name() == "col")
                    .map(canonical_xml_element)
                    .collect::<Vec<_>>()
            })
            .unwrap_or_default();
        let row_dimensions = root
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "sheetData")
            .map(|node| {
                node.children()
                    .filter(|child| child.is_element() && child.tag_name().name() == "row")
                    .map(|row| {
                        let row_id = row.attribute("r").unwrap_or_default().to_owned();
                        let attributes = row
                            .attributes()
                            .filter(|attribute| {
                                matches!(
                                    attribute.name(),
                                    "r" | "ht"
                                        | "hidden"
                                        | "customHeight"
                                        | "outlineLevel"
                                        | "collapsed"
                                        | "s"
                                        | "customFormat"
                                        | "thickTop"
                                        | "thickBot"
                                )
                            })
                            .map(|attribute| {
                                (attribute.name().to_owned(), attribute.value().to_owned())
                            })
                            .collect::<BTreeMap<_, _>>()
                            .into_iter()
                            .collect();
                        (row_id, attributes)
                    })
                    .collect::<Vec<_>>()
            })
            .unwrap_or_default();
        snapshot
            .dimensions
            .push((sheet_name.clone(), column_dimensions, row_dimensions));

        let page_settings = canonical_page_settings(root);
        snapshot
            .page_settings
            .push((sheet_name.clone(), page_settings));

        let pane = root
            .descendants()
            .find(|node| {
                node.is_element()
                    && node.tag_name().namespace() == Some(MAIN_NS)
                    && node.tag_name().name() == "pane"
            })
            .map(canonical_xml_element);
        snapshot.freeze_panes.push((sheet_name.clone(), pane));
        let auto_filter = root
            .children()
            .find(|node| {
                node.is_element()
                    && node.tag_name().namespace() == Some(MAIN_NS)
                    && node.tag_name().name() == "autoFilter"
            })
            .map(canonical_xml_element);
        snapshot
            .auto_filters
            .push((sheet_name.clone(), auto_filter));

        let header_footer = root
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "headerFooter")
            .map(canonical_xml_element);
        snapshot
            .header_footers
            .push((sheet_name.clone(), header_footer));

        let conditional_formatting = root
            .children()
            .filter(|node| node.is_element() && node.tag_name().name() == "conditionalFormatting")
            .map(canonical_xml_element)
            .collect();
        snapshot
            .conditional_formatting
            .push((sheet_name.clone(), conditional_formatting));

        let data_validations = root
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "dataValidations")
            .map(canonical_xml_element);
        snapshot
            .data_validations
            .push((sheet_name, data_validations));
    }

    let relationship_parts = archive
        .file_names()
        .filter(|name| name.ends_with(".rels"))
        .map(str::to_owned)
        .collect::<Vec<_>>();
    for part_name in relationship_parts {
        let xml = read_zip_part(&mut archive, &part_name)?;
        let document = roxmltree::Document::parse(&xml)
            .with_context(|| format!("parse relationship part {part_name}"))?;
        anyhow::ensure!(
            document.root_element().tag_name().namespace() == Some(PACKAGE_REL_NS),
            "relationship part {part_name} has an unexpected root namespace"
        );
        let mut entries = document
            .root_element()
            .children()
            .filter(|node| {
                node.is_element()
                    && node.tag_name().namespace() == Some(PACKAGE_REL_NS)
                    && node.tag_name().name() == "Relationship"
            })
            .filter(|node| {
                !(part_name == "xl/_rels/workbook.xml.rels"
                    && node
                        .attribute("Type")
                        .is_some_and(|kind| kind.ends_with("/sharedStrings")))
            })
            .map(|node| canonical_relationship_element(node, &part_name))
            .collect::<Vec<_>>();
        entries.sort();
        snapshot.relationships.push((part_name, entries));
    }
    snapshot
        .relationships
        .sort_by(|left, right| left.0.cmp(&right.0));
    Ok(snapshot)
}

fn read_zip_part(archive: &mut zip::ZipArchive<File>, part_name: &str) -> Result<String> {
    let mut part = archive.by_name(part_name)?;
    let mut xml = String::new();
    part.read_to_string(&mut xml)
        .with_context(|| format!("read OOXML part {part_name}"))?;
    Ok(xml)
}

fn canonical_page_settings(root: roxmltree::Node<'_, '_>) -> Vec<CanonicalXmlElement> {
    let mut page_settings = Vec::new();
    for child in root.children().filter(|node| node.is_element()) {
        if matches!(
            child.tag_name().name(),
            "pageMargins" | "pageSetup" | "printOptions" | "rowBreaks" | "colBreaks"
        ) {
            page_settings.push(canonical_page_setting_element(child));
        } else if child.tag_name().name() == "sheetPr" {
            if let Some(setup_properties) = child
                .children()
                .find(|node| node.is_element() && node.tag_name().name() == "pageSetUpPr")
            {
                // An empty pageSetUpPr carries only schema defaults. Umya
                // reads fitToPage as false and omits the empty element again;
                // normalize that representation while retaining strict
                // per-sheet checks for every explicit attribute/child.
                let has_explicit_content = setup_properties.attributes().next().is_some()
                    || setup_properties.children().any(|node| node.is_element());
                if has_explicit_content {
                    page_settings.push(canonical_xml_element(setup_properties));
                }
            }
        }
    }
    page_settings
}

fn canonical_page_setting_element(node: roxmltree::Node<'_, '_>) -> CanonicalXmlElement {
    let mut element = canonical_xml_element(node);
    if node.tag_name().name() == "pageMargins" {
        for (namespace, _, value) in &mut element.attributes {
            if namespace.is_empty() {
                if let Ok(number) = value.parse::<f64>() {
                    // Openpyxl serializes decimal inch values through binary
                    // floating point, which can shift the last digit by one
                    // ULP (for example, 0.19652777777777777 to
                    // 0.1965277777777778). Compare margin values at a precision
                    // far below visible/layout precision while leaving every
                    // non-numeric page setting strict.
                    *value = format!("{number:.14}")
                        .trim_end_matches('0')
                        .trim_end_matches('.')
                        .to_owned();
                }
            }
        }
    }
    element
}

fn canonical_xml_element(node: roxmltree::Node<'_, '_>) -> CanonicalXmlElement {
    let mut attributes = node
        .attributes()
        .map(|attribute| {
            (
                attribute.namespace().unwrap_or_default().to_owned(),
                attribute.name().to_owned(),
                attribute.value().to_owned(),
            )
        })
        .collect::<Vec<_>>();
    if node.tag_name().name() == "definedName" {
        // Some writers materialize the default `hidden="0"` value while
        // preserving the same defined name. Keep non-default hidden state
        // strict, but do not treat this explicit default as a semantic change.
        attributes.retain(|(_, name, value)| !(name == "hidden" && value == "0"));
    }
    attributes.sort();
    let children = node
        .children()
        .filter(|child| child.is_element())
        .map(canonical_xml_element)
        .collect();
    let text = node
        .children()
        .filter(|child| child.is_text())
        .filter_map(|child| child.text())
        .collect::<String>();
    CanonicalXmlElement {
        name: format!(
            "{}:{}",
            node.tag_name().namespace().unwrap_or_default(),
            node.tag_name().name()
        ),
        attributes,
        text: (!text.trim().is_empty()).then_some(text),
        children,
    }
}

fn canonical_relationship_element(
    node: roxmltree::Node<'_, '_>,
    relationship_part: &str,
) -> CanonicalXmlElement {
    let mut element = canonical_xml_element(node);
    for (namespace, name, value) in &mut element.attributes {
        if namespace.is_empty() && name == "Target" {
            let relationship_type = node.attribute("Type").unwrap_or_default();
            *value = if node.attribute("TargetMode").is_none()
                && relationship_type.ends_with("/comments")
            {
                // openpyxl relocates comments parts while preserving their
                // worksheet-level comment data, which is validated separately.
                "[comments]".to_owned()
            } else if node.attribute("TargetMode").is_none()
                && relationship_type.ends_with("/vmlDrawing")
            {
                // Legacy note VML parts are likewise renamed by openpyxl.
                "[vmlDrawing]".to_owned()
            } else {
                normalize_relationship_target(
                    relationship_part,
                    value,
                    node.attribute("TargetMode"),
                )
            };
        }
    }
    // Relationship IDs are local serialization identifiers. openpyxl may
    // renumber them (including comment/VML relationships) while preserving
    // each relationship's type and resolved destination; consumers' ID
    // references are validated with the corresponding workbook/sheet parts.
    element
        .attributes
        .retain(|(namespace, name, _)| !(namespace.is_empty() && name == "Id"));
    element
}

fn normalize_relationship_target(
    relationship_part: &str,
    target: &str,
    target_mode: Option<&str>,
) -> String {
    if target_mode.is_some_and(|mode| mode.eq_ignore_ascii_case("external")) {
        return target.to_owned();
    }

    let source_part = if relationship_part == "_rels/.rels" {
        String::new()
    } else if let Some((directory, file)) = relationship_part.rsplit_once("/_rels/") {
        file.strip_suffix(".rels")
            .map(|name| format!("{directory}/{name}"))
            .unwrap_or_default()
    } else {
        String::new()
    };
    let package_absolute = target.starts_with('/');
    let mut segments = if package_absolute {
        Vec::new()
    } else {
        source_part
            .rsplit_once('/')
            .map(|(directory, _)| directory.split('/').collect::<Vec<_>>())
            .unwrap_or_default()
    };
    let normalized_target = target.trim_start_matches('/').replace('\\', "/");
    for segment in normalized_target.split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop();
            }
            value => segments.push(value),
        }
    }
    segments.join("/")
}

fn canonical_defined_names(
    node: roxmltree::Node<'_, '_>,
    sheet_order: &[String],
) -> Result<Vec<CanonicalDefinedName>> {
    let mut names = Vec::new();
    for defined_name in node.children().filter(|child| child.is_element()) {
        let scope = defined_name
            .attribute("localSheetId")
            .map(|value| {
                let index = value.parse::<usize>().with_context(|| {
                    format!("definedName localSheetId {value:?} is not a valid index")
                })?;
                sheet_order.get(index).cloned().with_context(|| {
                    format!(
                        "definedName localSheetId {index} is outside the {}-sheet workbook",
                        sheet_order.len()
                    )
                })
            })
            .transpose()?;
        let mut element = canonical_xml_element(defined_name);
        element
            .attributes
            .retain(|(namespace, name, _)| !(namespace.is_empty() && name == "localSheetId"));
        names.push(CanonicalDefinedName { scope, element });
    }
    names.sort();
    Ok(names)
}

#[cfg(test)]
fn validate_preserved_defined_names(
    source: &WorkbookPreservationSnapshot,
    output: &WorkbookPreservationSnapshot,
    plan: &ExcelEditPlan,
) -> Result<()> {
    validate_preserved_defined_names_with_print_area_policy(source, output, plan, false)
}

fn validate_preserved_defined_names_with_print_area_policy(
    source: &WorkbookPreservationSnapshot,
    output: &WorkbookPreservationSnapshot,
    plan: &ExcelEditPlan,
    adjust_print_areas_for_row_deletions: bool,
) -> Result<()> {
    let (retained_sheets, deleted_sheets) =
        planned_sheet_provenance(&source.sheet_order, &plan.operations)?;
    let retained_output_sheets: BTreeSet<String> = retained_sheets.values().cloned().collect();
    let overridden_print_areas: BTreeSet<String> = plan
        .operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::SetPageSettings { sheet, settings } if settings.print_area.is_some() => {
                Some(final_sheet_name(plan, sheet))
            }
            _ => None,
        })
        .collect();
    let explicit_auto_filters: BTreeMap<String, Option<String>> = plan
        .operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::SetAutoFilter { sheet, range } => {
                Some((final_sheet_name(plan, sheet), range.clone()))
            }
            _ => None,
        })
        .collect();
    let mut required_filter_database_counts: BTreeMap<String, usize> = explicit_auto_filters
        .iter()
        .map(|(sheet, range)| (sheet.clone(), usize::from(range.is_some())))
        .collect();

    let mut expected = Vec::with_capacity(source.defined_names.len());
    for defined_name in &source.defined_names {
        let Some(source_scope) = &defined_name.scope else {
            let mut rewritten = defined_name.clone();
            if rewrite_defined_name_sheet_references(
                &mut rewritten,
                None,
                &plan.operations,
                adjust_print_areas_for_row_deletions,
            )? {
                expected.push(rewritten);
            }
            continue;
        };
        if let Some(final_scope) = retained_sheets.get(source_scope) {
            if overridden_print_areas.contains(final_scope)
                && is_print_area_name(&defined_name.element)
            {
                // The requested print area is checked independently against
                // the resulting workbook, while all other names stay strict.
                continue;
            }
            let explicit_filter_update = explicit_auto_filters.contains_key(final_scope);
            let preserved_filter_scope =
                plan.preserve.contains(&PreservationRequirement::AutoFilter)
                    && retained_output_sheets.contains(final_scope);
            if is_filter_database_name(&defined_name.element) {
                if explicit_filter_update {
                    // The requested AutoFilter range is independently checked
                    // against the saved worksheet and its generated name.
                    continue;
                }
                if preserved_filter_scope
                    && filter_database_matches_auto_filter(defined_name, source)
                {
                    *required_filter_database_counts
                        .entry(final_scope.clone())
                        .or_default() += 1;
                    continue;
                }
            }
            let mut rewritten = CanonicalDefinedName {
                scope: Some(final_scope.clone()),
                element: defined_name.element.clone(),
            };
            if rewrite_defined_name_sheet_references(
                &mut rewritten,
                Some(source_scope),
                &plan.operations,
                adjust_print_areas_for_row_deletions,
            )? {
                expected.push(rewritten);
            }
            continue;
        }
        if let Some(deleted_as) = deleted_sheets.get(source_scope) {
            let may_drop = plan
                .drop_allowed
                .get(deleted_as)
                .is_some_and(|allowed| allowed.contains(&PreservationRequirement::DefinedNames));
            anyhow::ensure!(
                may_drop,
                "openpyxl would remove defined names scoped to deleted worksheet {source_scope:?} without an explicit DefinedNames drop allowance"
            );
            continue;
        }
        anyhow::bail!(
            "source definedName scope {source_scope:?} is not present in the planned worksheet identities"
        );
    }

    let mut actual: Vec<_> = output
        .defined_names
        .iter()
        .filter(|defined_name| {
            !defined_name.scope.as_ref().is_some_and(|scope| {
                overridden_print_areas.contains(scope) && is_print_area_name(&defined_name.element)
            })
        })
        .cloned()
        .collect();
    let mut actual_filter_database_counts: BTreeMap<String, usize> = BTreeMap::new();
    actual.retain(|defined_name| {
        let Some(scope) = &defined_name.scope else {
            return true;
        };
        let validated_scope = explicit_auto_filters.contains_key(scope)
            || (plan.preserve.contains(&PreservationRequirement::AutoFilter)
                && retained_output_sheets.contains(scope));
        if is_filter_database_name(&defined_name.element)
            && validated_scope
            && filter_database_matches_auto_filter(defined_name, output)
        {
            *actual_filter_database_counts
                .entry(scope.clone())
                .or_default() += 1;
            false
        } else {
            true
        }
    });
    for (scope, expected_count) in &required_filter_database_counts {
        let actual_count = actual_filter_database_counts
            .get(scope)
            .copied()
            .unwrap_or_default();
        anyhow::ensure!(
            actual_count == *expected_count,
            "openpyxl changed the validated AutoFilter defined-name count; expected={expected_count}, actual={actual_count}"
        );
    }
    for actual_count in actual_filter_database_counts.values() {
        anyhow::ensure!(
            *actual_count <= 1,
            "openpyxl output contains duplicate AutoFilter defined names for a worksheet"
        );
    }
    // Writers differ on optional quotes around a simple worksheet name.
    // Normalize only that spelling, using identities of actual worksheets.
    // This also agrees with append's resolved-area name comparison. Formula
    // string literals, external references, coordinates, scope, attributes
    // and the number of names remain strict.
    let sheet_identities: BTreeMap<_, _> = output
        .sheet_order
        .iter()
        .map(|name| (name.clone(), name.clone()))
        .collect();
    for defined_name in expected.iter_mut().chain(actual.iter_mut()) {
        if let Some(text) = defined_name.element.text.as_mut() {
            *text = rewrite_formula_sheet_references(text, &sheet_identities);
        }
    }
    expected.sort();
    actual.sort();
    let mut unmatched_output = actual;
    let mut missing_names = Vec::new();
    for expected_name in &expected {
        if let Some(index) = unmatched_output
            .iter()
            .position(|output_name| output_name == expected_name)
        {
            unmatched_output.remove(index);
        } else {
            missing_names.push(defined_name_identity(expected_name));
        }
    }
    anyhow::ensure!(
        missing_names.is_empty() && unmatched_output.is_empty(),
        "openpyxl changed workbook defined names after worksheet-scope normalization; missing={missing_names:?}, added_or_changed={:?}",
        unmatched_output
            .iter()
            .map(defined_name_identity)
            .collect::<Vec<_>>()
    );
    Ok(())
}

fn defined_name_identity(name: &CanonicalDefinedName) -> (Option<String>, String) {
    let scope = name.scope.clone();
    let defined_name = name
        .element
        .attributes
        .iter()
        .find_map(|(namespace, attribute, value)| {
            (namespace.is_empty() && attribute == "name").then_some(value.clone())
        })
        .unwrap_or_else(|| "unnamed".to_owned());
    (scope, defined_name)
}

fn is_print_area_name(element: &CanonicalXmlElement) -> bool {
    element.attributes.iter().any(|(namespace, name, value)| {
        namespace.is_empty()
            && name == "name"
            && value.eq_ignore_ascii_case("_xlnm.Print_Area")
    })
}

fn is_filter_database_name(element: &CanonicalXmlElement) -> bool {
    element.attributes.iter().any(|(namespace, name, value)| {
        namespace.is_empty()
            && name == "name"
            && value.eq_ignore_ascii_case("_xlnm._FilterDatabase")
    })
}

fn filter_database_matches_auto_filter(
    defined_name: &CanonicalDefinedName,
    workbook: &WorkbookPreservationSnapshot,
) -> bool {
    let Some(scope) = defined_name.scope.as_deref() else {
        return false;
    };
    let Some(auto_filter) = workbook
        .auto_filters
        .iter()
        .find(|(sheet, _)| sheet == scope)
        .and_then(|(_, filter)| filter.as_ref())
    else {
        return false;
    };
    let Some(auto_filter_range) = auto_filter
        .attributes
        .iter()
        .find(|(namespace, name, _)| namespace.is_empty() && name == "ref")
        .map(|(_, _, value)| value)
    else {
        return false;
    };
    let Some(formula) = defined_name.element.text.as_deref() else {
        return false;
    };
    let Some((formula_sheet, formula_range)) = formula.split_once('!') else {
        return false;
    };
    let formula_sheet = formula_sheet.trim().trim_start_matches('=');
    let formula_sheet = if formula_sheet.starts_with('\'') && formula_sheet.ends_with('\'') {
        formula_sheet[1..formula_sheet.len() - 1].replace("''", "'")
    } else {
        formula_sheet.to_owned()
    };
    !formula_sheet.contains('[')
        && !formula_sheet.contains(']')
        && formula_sheet.eq_ignore_ascii_case(scope)
        && normalize_range(formula_range) == normalize_range(auto_filter_range)
}

fn planned_sheet_provenance(
    source_sheet_order: &[String],
    operations: &[EditOperation],
) -> Result<(BTreeMap<String, String>, BTreeMap<String, String>)> {
    #[derive(Clone)]
    struct PlannedSheet {
        name: String,
        source_name: Option<String>,
    }

    let mut sheets: Vec<_> = source_sheet_order
        .iter()
        .map(|name| PlannedSheet {
            name: name.clone(),
            source_name: Some(name.clone()),
        })
        .collect();
    let mut deleted = BTreeMap::new();
    for operation in operations {
        match operation {
            EditOperation::RenameSheet { old_name, new_name } => {
                let sheet = sheets
                    .iter_mut()
                    .find(|sheet| sheet.name == *old_name)
                    .with_context(|| format!("worksheet {old_name:?} is missing in edit plan"))?;
                sheet.name.clone_from(new_name);
            }
            EditOperation::CreateSheet { name } => sheets.push(PlannedSheet {
                name: name.clone(),
                source_name: None,
            }),
            EditOperation::CreateSheetAt { name, index } => {
                anyhow::ensure!(
                    *index <= sheets.len(),
                    "worksheet insertion index {index} exceeds planned sheet count {}",
                    sheets.len()
                );
                sheets.insert(
                    *index,
                    PlannedSheet {
                        name: name.clone(),
                        source_name: None,
                    },
                );
            }
            EditOperation::DeleteSheet { name } => {
                let index = sheets
                    .iter()
                    .position(|sheet| sheet.name == *name)
                    .with_context(|| format!("worksheet {name:?} is missing in edit plan"))?;
                let removed = sheets.remove(index);
                if let Some(source_name) = removed.source_name {
                    deleted.insert(source_name, name.clone());
                }
            }
            _ => {}
        }
    }
    let retained = sheets
        .into_iter()
        .filter_map(|sheet| {
            sheet
                .source_name
                .map(|source_name| (source_name, sheet.name))
        })
        .collect();
    Ok((retained, deleted))
}

fn resolve_opc_target(base: &str, target: &str) -> Result<String> {
    anyhow::ensure!(
        !target.contains(':') && !target.contains('?') && !target.contains('#'),
        "unsupported worksheet relationship target {target:?}"
    );
    let mut segments = if target.starts_with('/') {
        Vec::new()
    } else {
        base.split('/').map(str::to_owned).collect()
    };
    for segment in target.trim_start_matches('/').split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                anyhow::ensure!(
                    segments.pop().is_some(),
                    "relationship target escapes package root"
                );
            }
            value => segments.push(value.to_owned()),
        }
    }
    anyhow::ensure!(!segments.is_empty(), "empty worksheet relationship target");
    Ok(segments.join("/"))
}

fn validate_sheet_names(
    source: &[SheetDump],
    output: &[SheetDump],
    operations: &[EditOperation],
) -> Result<()> {
    let expected = expected_sheet_names_after_edit(
        source.iter().map(|sheet| sheet.name.clone()).collect(),
        operations,
    )?;
    let actual: Vec<String> = output.iter().map(|sheet| sheet.name.clone()).collect();
    anyhow::ensure!(
        actual == expected,
        "sheet identity/order mismatch: expected {expected:?}, got {actual:?}"
    );
    Ok(())
}

pub fn expected_sheet_names_after_edit(
    mut expected: Vec<String>,
    operations: &[EditOperation],
) -> Result<Vec<String>> {
    for operation in operations {
        match operation {
            EditOperation::RenameSheet { old_name, new_name } => {
                let name = expected
                    .iter_mut()
                    .find(|name| *name == old_name)
                    .with_context(|| {
                        format!("source sheet {old_name:?} missing from original workbook")
                    })?;
                *name = new_name.clone();
            }
            EditOperation::CreateSheet { name } => expected.push(name.clone()),
            EditOperation::CreateSheetAt { name, index } => {
                anyhow::ensure!(
                    *index <= expected.len(),
                    "worksheet insertion index {index} exceeds expected sheet count {}",
                    expected.len()
                );
                expected.insert(*index, name.clone());
            }
            EditOperation::DeleteSheet { name } => expected.retain(|candidate| candidate != name),
            EditOperation::MoveSheet { sheet, new_index } => {
                let current = expected
                    .iter()
                    .position(|name| name == sheet)
                    .with_context(|| {
                        format!("source sheet {sheet:?} missing from original workbook")
                    })?;
                anyhow::ensure!(
                    *new_index < expected.len(),
                    "move target index {new_index} exceeds expected sheet count {}",
                    expected.len()
                );
                let moved = expected.remove(current);
                expected.insert(*new_index, moved);
            }
            _ => {}
        }
    }
    Ok(expected)
}

fn validate_requested_operations(
    source_sheets: &[SheetDump],
    sheets: &[SheetDump],
    operations: &[EditOperation],
    ignore_date_format: bool,
    imports: &BTreeMap<&Path, WorkbookDump>,
) -> Result<()> {
    let by_name: BTreeMap<_, _> = sheets
        .iter()
        .map(|sheet| (sheet.name.as_str(), sheet))
        .collect();
    let names: Vec<_> = by_name.keys().copied().collect();
    for (operation_index, operation) in operations.iter().enumerate() {
        match operation {
            EditOperation::SetCellValue { sheet, cell, value } => {
                let sheet = by_name
                    .get(sheet.as_str())
                    .with_context(|| format!("output sheet {sheet:?} missing"))?;
                let address = normalize_address(cell);
                anyhow::ensure!(
                    !sheet.formulas.contains_key(&address),
                    "expected a literal value at {}!{cell}",
                    sheet.name
                );
                let actual = sheet.values.get(&address);
                validate_value(value, actual).with_context(|| format!("verify {cell}"))?;
            }
            EditOperation::SetFormulaText {
                sheet,
                cell,
                formula,
            } => {
                let actual = by_name
                    .get(sheet.as_str())
                    .and_then(|sheet| sheet.formulas.get(&normalize_address(cell)))
                    .with_context(|| {
                        format!("formula {sheet}!{cell} missing after openpyxl edit")
                    })?;
                anyhow::ensure!(
                    excel_reader::canonicalize_formula_for_same_format(actual, &names)
                        == excel_reader::canonicalize_formula_for_same_format(formula, &names),
                    "formula mismatch at {sheet}!{cell}: {actual:?}"
                );
            }
            EditOperation::SetComment {
                sheet, cell, text, ..
            } => {
                let actual = by_name
                    .get(sheet.as_str())
                    .and_then(|sheet| sheet.comments.get(&normalize_address(cell)));
                match (text, actual) {
                    (None, None) => {}
                    (Some(expected), Some(actual)) => anyhow::ensure!(
                        expected == actual,
                        "comment text mismatch at {sheet}!{cell}"
                    ),
                    _ => bail!("comment presence mismatch at {sheet}!{cell}"),
                }
            }
            // Header/footer text is checked against the source and output
            // OOXML snapshots by validate_preserved_ooxml_metadata below.
            EditOperation::ReplaceHeaderText { .. } => {}
            EditOperation::CopyRange {
                source_sheet,
                source_range,
                target_sheet,
                target_start,
                copy_values,
                copy_formulas,
                copy_comments,
                ..
            } => validate_range_copy(
                source_sheets,
                sheets,
                source_sheet,
                source_range,
                target_sheet,
                target_start,
                *copy_values,
                *copy_formulas,
                *copy_comments,
                false,
                &operations[..operation_index],
                ignore_date_format,
            )?,
            EditOperation::ImportRange {
                source_workbook,
                source_sheet,
                source_range,
                target_sheet,
                target_start,
                copy_values,
                copy_formulas,
                copy_comments,
                hide_zero,
                ..
            } => {
                let imported = imports
                    .get(source_workbook.as_path())
                    .context("ImportRange source was not read for output validation")?;
                validate_range_copy(
                    &imported.sheets,
                    sheets,
                    source_sheet,
                    source_range,
                    target_sheet,
                    target_start,
                    *copy_values,
                    *copy_formulas,
                    *copy_comments,
                    *hide_zero,
                    &[],
                    ignore_date_format,
                )?;
            }
            _ => {}
        }
    }
    Ok(())
}

fn validate_calculation_properties(
    candidate_output: &Path,
    operations: &[EditOperation],
) -> Result<()> {
    let Some((full_calc_on_load, force_full_calc)) = operations.iter().find_map(|operation| {
        if let EditOperation::SetWorkbookCalculationProperties {
            full_calc_on_load,
            force_full_calc,
        } = operation
        {
            Some((*full_calc_on_load, *force_full_calc))
        } else {
            None
        }
    }) else {
        return Ok(());
    };
    let actual = ooxml_patch::read_workbook_calculation_properties(candidate_output)?;
    if let Some(expected) = full_calc_on_load {
        anyhow::ensure!(
            actual.full_calc_on_load == Some(expected),
            "fullCalcOnLoad readback mismatch: expected {expected}, got {:?}",
            actual.full_calc_on_load
        );
    }
    if let Some(expected) = force_full_calc {
        anyhow::ensure!(
            actual.force_full_calc == Some(expected),
            "forceFullCalc readback mismatch: expected {expected}, got {:?}",
            actual.force_full_calc
        );
    }
    Ok(())
}

fn needs_umya_readback(operation: &EditOperation) -> bool {
    matches!(
        operation,
        EditOperation::SetColumnWidth { .. }
            | EditOperation::SetRowHeight { .. }
            | EditOperation::SetCellFillColor { .. }
            | EditOperation::SetPageSettings { .. }
            | EditOperation::SetCellValue {
                value: crate::CellValue::DateTime { .. },
                ..
            }
            | EditOperation::CopyRange {
                copy_styles: true,
                ..
            }
            | EditOperation::ImportRange {
                style_mode: RangeStyleMode::Basic | RangeStyleMode::Full,
                ..
            }
    )
}

fn read_style_workbook(path: &Path, selected: Option<&BTreeSet<&str>>) -> Result<crate::Workbook> {
    let Some(selected) = selected else {
        return crate::open_xlsx(path);
    };
    let mut workbook = umya_spreadsheet::reader::xlsx::lazy_read(path)?;
    for name in selected {
        workbook.sheet_by_name_mut(name)?;
    }
    Ok(workbook)
}

fn validate_umya_readback(
    plan: &ExcelEditPlan,
    candidate_output: &Path,
    append_only: bool,
    static_print: bool,
    selected: Option<&BTreeSet<&str>>,
) -> Result<Vec<String>> {
    let source = if plan.preserve.contains(&PreservationRequirement::Styles) {
        Some(
            read_style_workbook(&plan.input, selected)
                .context("open source workbook for style readback")?,
        )
    } else {
        None
    };
    let output = read_style_workbook(candidate_output, selected)
        .context("open openpyxl output with umya for independent Rust readback")?;

    let notes = match &source {
        Some(source) => {
            validate_unmodified_styles_for_sheets(plan, source, &output, append_only, selected)?
        }
        None => Vec::new(),
    };

    if plan.preserve.contains(&PreservationRequirement::Styles) {
        let expected_styles = expected_import_styles(plan, static_print)?;
        for ((sheet_name, address), expected) in expected_styles {
            let actual = style_at(&output, &sheet_name, &address)?;
            let actual = if static_print {
                // A static-print engine can store a merged edge on the perimeter
                // cell instead of repeating it on the anchor. Compare the
                // rendered anchor while still requiring the sheet's merge.
                project_import_style_for_openpyxl_merge(
                    &output,
                    output.sheet_by_name(&sheet_name)?,
                    &address,
                    &actual,
                    RangeStyleMode::Full,
                    true,
                )?
            } else {
                actual
            };
            let styles_match = if static_print {
                static_print_styles_match(&actual, &expected)
            } else {
                styles_semantically_equal(&actual, &expected)
            };
            anyhow::ensure!(
                styles_match,
                "Rust style readback mismatch at {sheet_name}!{address}: expected {expected:?}, got {actual:?}"
            );
        }
        validate_copy_style_results(&output, &plan.operations)?;
    }

    let mut row_heights = BTreeMap::new();
    let mut column_widths = BTreeMap::new();
    for operation in &plan.operations {
        match operation {
            EditOperation::SetRowHeight {
                sheet,
                row_index,
                height,
            } => {
                row_heights.insert((sheet.as_str(), *row_index), *height);
            }
            EditOperation::SetColumnWidth {
                sheet,
                column_index,
                width,
            } => {
                column_widths.insert((sheet.as_str(), *column_index), *width);
            }
            _ => {}
        }
    }
    for ((sheet_name, row_index), expected) in row_heights {
        let row = output
            .sheet_by_name(sheet_name)
            .with_context(|| format!("row-height output sheet {sheet_name:?} missing"))?
            .row_dimension(row_index)
            .with_context(|| format!("row {row_index} missing after openpyxl edit"))?;
        anyhow::ensure!(
            (row.height() - expected).abs() <= 1e-10,
            "Rust row-height readback mismatch at {sheet_name}!{row_index}"
        );
    }
    for ((sheet_name, column_index), expected) in column_widths {
        let column = output
            .sheet_by_name(sheet_name)
            .with_context(|| format!("column-width output sheet {sheet_name:?} missing"))?
            .column_dimension_by_number(column_index)
            .with_context(|| format!("column {column_index} missing after openpyxl edit"))?;
        anyhow::ensure!(
            (column.width() - expected).abs() <= 1e-10,
            "Rust column-width readback mismatch at {sheet_name} column {column_index}"
        );
    }

    for operation in &plan.operations {
        match operation {
            EditOperation::SetCellFillColor { sheet, cell, argb } => {
                let expected = normalize_argb_color(argb)?;
                let actual = output
                    .sheet_by_name(sheet)
                    .with_context(|| format!("fill output sheet {sheet:?} missing"))?
                    .get_cell(cell.as_str())
                    .and_then(|cell| cell.style().fill())
                    .and_then(|fill| fill.pattern_fill())
                    .and_then(|fill| fill.foreground_color())
                    .map(|color| color.argb_str().to_ascii_uppercase());
                anyhow::ensure!(
                    actual.as_deref() == Some(expected.as_str()),
                    "Rust fill-color readback mismatch at {sheet}!{cell}"
                );
            }
            EditOperation::SetCellValue {
                sheet,
                cell,
                value: crate::CellValue::DateTime { number_format, .. },
            } if plan.preserve.contains(&PreservationRequirement::Styles) => {
                let actual = output
                    .sheet_by_name(sheet)
                    .with_context(|| format!("date-style output sheet {sheet:?} missing"))?
                    .get_cell(cell.as_str())
                    .and_then(|cell| {
                        cell.style()
                            .number_format()
                            .map(|format| format.format_code().to_owned())
                    });
                anyhow::ensure!(
                    actual.as_deref() == Some(number_format.as_str()),
                    "Rust date number-format readback mismatch at {sheet}!{cell}"
                );
            }
            EditOperation::SetPageSettings { sheet, settings } => {
                let worksheet = output
                    .sheet_by_name(sheet)
                    .with_context(|| format!("page-settings output sheet {sheet:?} missing"))?;
                let page = worksheet.page_setup();
                if let Some(orientation) = settings.orientation {
                    let matches = match orientation {
                        crate::PageOrientation::Portrait => matches!(
                            page.orientation(),
                            umya_spreadsheet::OrientationValues::Portrait
                        ),
                        crate::PageOrientation::Landscape => matches!(
                            page.orientation(),
                            umya_spreadsheet::OrientationValues::Landscape
                        ),
                    };
                    anyhow::ensure!(
                        matches,
                        "Rust page orientation readback mismatch for {sheet:?}"
                    );
                }
                if let Some(value) = settings.fit_to_page {
                    anyhow::ensure!(
                        page.fit_to_page() == value,
                        "Rust fit-to-page readback mismatch for {sheet:?}"
                    );
                }
                if let Some(value) = settings.fit_to_width {
                    anyhow::ensure!(
                        page.fit_to_width() == u32::from(value),
                        "Rust fit-to-width readback mismatch for {sheet:?}"
                    );
                }
                if let Some(value) = settings.fit_to_height {
                    anyhow::ensure!(
                        page.fit_to_height() == u32::from(value),
                        "Rust fit-to-height readback mismatch for {sheet:?}"
                    );
                }
                if settings.clear_scale {
                    anyhow::ensure!(
                        page.scale() == 0,
                        "Rust scale-clear readback mismatch for {sheet:?}"
                    );
                }
                if let Some(value) = settings.paper_size {
                    anyhow::ensure!(
                        page.paper_size() == u32::from(value),
                        "Rust paper-size readback mismatch for {sheet:?}"
                    );
                }
                if let Some(value) = settings.horizontal_centered {
                    anyhow::ensure!(
                        worksheet.print_options().horizontal_centered() == value,
                        "Rust horizontal-centering readback mismatch for {sheet:?}"
                    );
                }
                if let Some(value) = settings.vertical_centered {
                    anyhow::ensure!(
                        worksheet.print_options().vertical_centered() == value,
                        "Rust vertical-centering readback mismatch for {sheet:?}"
                    );
                }
                if let Some(expected) = &settings.footer {
                    let actual = worksheet.header_footer().odd_footer().value();
                    anyhow::ensure!(
                        actual == expected || actual == format!("&C{expected}"),
                        "Rust footer readback mismatch for {sheet:?}: expected {expected:?}, got {actual:?}"
                    );
                }
                if let Some(expected) = &settings.print_area {
                    let actual = read_local_print_area(candidate_output, sheet)?
                        .map(|value| canonical_print_area(&value));
                    anyhow::ensure!(
                        actual.as_deref() == Some(canonical_print_area(expected).as_str()),
                        "Rust print-area readback mismatch for {sheet:?}: expected {:?}, got {actual:?}",
                        canonical_print_area(expected)
                    );
                }
            }
            _ => {}
        }
    }
    Ok(notes)
}

#[cfg(test)]
fn validate_unmodified_styles(
    plan: &ExcelEditPlan,
    source: &umya_spreadsheet::Workbook,
    output: &umya_spreadsheet::Workbook,
) -> Result<()> {
    validate_unmodified_styles_with_notes(plan, source, output, false).map(|_| ())
}

#[cfg(test)]
fn validate_unmodified_styles_with_notes(
    plan: &ExcelEditPlan,
    source: &umya_spreadsheet::Workbook,
    output: &umya_spreadsheet::Workbook,
    append_only: bool,
) -> Result<Vec<String>> {
    validate_unmodified_styles_for_sheets(plan, source, output, append_only, None)
}

fn validate_unmodified_styles_for_sheets(
    plan: &ExcelEditPlan,
    source: &umya_spreadsheet::Workbook,
    output: &umya_spreadsheet::Workbook,
    append_only: bool,
    selected: Option<&BTreeSet<&str>>,
) -> Result<Vec<String>> {
    let mut notes = Vec::new();
    let mut styled_cells = BTreeMap::<&str, BTreeSet<String>>::new();
    let mut styled_ranges = BTreeMap::<&str, Vec<(&str, &str)>>::new();
    for operation in &plan.operations {
        match operation {
            EditOperation::SetCellFillColor { sheet, cell, .. }
            | EditOperation::SetCellValue {
                sheet,
                cell,
                value: crate::CellValue::DateTime { .. },
            } => {
                styled_cells
                    .entry(sheet)
                    .or_default()
                    .insert(normalize_address(cell));
            }
            EditOperation::CopyRange {
                target_sheet,
                source_range,
                target_start,
                copy_styles: true,
                ..
            }
            | EditOperation::ImportRange {
                target_sheet,
                source_range,
                target_start,
                style_mode: RangeStyleMode::Basic | RangeStyleMode::Full,
                ..
            } => {
                styled_ranges
                    .entry(target_sheet)
                    .or_default()
                    .push((source_range, target_start));
            }
            _ => {}
        }
    }
    for source_sheet in source.sheet_collection_no_check() {
        let source_name = source_sheet.name();
        if selected.is_some_and(|names| !names.contains(source_name)) {
            continue;
        }
        let mut output_name = source_name.to_owned();
        let mut deleted = false;
        // Deletion targets the sheet's name at that point in the plan, which
        // may be a temporary seed name assigned by an earlier RenameSheet.
        for operation in &plan.operations {
            match operation {
                EditOperation::RenameSheet { old_name, new_name } if old_name == &output_name => {
                    output_name = new_name.clone()
                }
                EditOperation::DeleteSheet { name } if name == &output_name => {
                    deleted = true;
                    break;
                }
                _ => {}
            }
        }
        if deleted {
            continue;
        }
        let output_sheet = output
            .sheet_by_name(&output_name)
            .with_context(|| format!("style-preservation output sheet {output_name:?} missing"))?;
        let row_map = plan_row_map(plan, source_name)?;
        let source_styles = styled_cells.get(source_name);
        let output_styles = styled_cells.get(output_name.as_str());
        let ranges = styled_ranges.get(source_name).into_iter().flatten().chain(
            styled_ranges
                .get(output_name.as_str())
                .into_iter()
                .flatten(),
        );
        let mut cosmetic_count = 0;
        let mut examples = Vec::new();
        for source_cell in source_sheet.cells() {
            let address = source_cell.coordinate().to_string();
            let output_address = match &row_map {
                Some(map) => match map.map_address(&address)? {
                    Some(mapped) => mapped,
                    // The plan deletes the row owning this source cell; its
                    // removal is the requested semantics, not a loss.
                    None => continue,
                },
                None => address.clone(),
            };
            if !append_only {
                if source_styles.is_some_and(|cells| cells.contains(output_address.as_str()))
                    || output_styles.is_some_and(|cells| cells.contains(output_address.as_str()))
                {
                    continue;
                }
                let mut in_styled_range = false;
                for (source_range, target_start) in ranges.clone() {
                    if target_range_contains(source_range, target_start, &output_address)? {
                        in_styled_range = true;
                        break;
                    }
                }
                if in_styled_range {
                    continue;
                }
            }
            let actual = output_sheet
                .cell(output_address.as_str())
                .map(|cell| cell.style().clone())
                .unwrap_or_default();
            if append_only
                && !styles_semantically_equal(&actual, source_cell.style())
                && styles_differ_only_cosmetically(&actual, source_cell.style())
            {
                cosmetic_count += 1;
                if examples.len() < 3 {
                    examples.push(output_address.clone());
                }
                continue;
            }
            // openpyxl normalizes non-anchor cells in merged ranges when it
            // loads/saves a workbook. Validate only border sides on the
            // merged range perimeter here; non-border style comes from the
            // anchor, which is checked independently above. The perimeter
            // check compares shared coordinates, so it only applies when the
            // row mapping leaves this address in place.
            if output_address == address {
                if let Some(equal) =
                    merged_anchor_effective_borders_equal(source_sheet, output_sheet, &address)
                {
                    anyhow::ensure!(
                        equal,
                        "Rust unmodified merged-anchor border readback mismatch at {output_name}!{address}"
                    );
                    anyhow::ensure!(
                        styles_semantically_equal_except_borders(&actual, source_cell.style()),
                        "Rust unmodified merged-anchor style readback mismatch at {output_name}!{address}"
                    );
                    continue;
                }
                if let Some(equal) =
                    merged_member_effective_borders_equal(source_sheet, output_sheet, &address)
                {
                    anyhow::ensure!(
                        equal,
                        "Rust unmodified merged-cell border readback mismatch at {output_name}!{address}"
                    );
                    continue;
                }
            }
            anyhow::ensure!(
                styles_semantically_equal(&actual, source_cell.style()),
                "Rust unmodified-style readback mismatch at {output_name}!{address}"
            );
        }
        if cosmetic_count > 0 {
            notes.push(format!("append cosmetic normalization: sheet={output_name:?}, cells={cosmetic_count}, examples={}", examples.join(",")));
        }
    }
    Ok(notes)
}

/// Only ordinary font identity/color, small font-size drift and fill/border
/// colors may differ. Data formats, emphasis, alignment, protection and the
/// presence/shape of fills/borders stay significant even for pure appends.
fn styles_differ_only_cosmetically(
    actual: &umya_spreadsheet::Style,
    expected: &umya_spreadsheet::Style,
) -> bool {
    let mut normalized = actual.clone();
    let a = actual.font().cloned().unwrap_or_default();
    let b = expected.font().cloned().unwrap_or_default();
    if a.bold() != b.bold()
        || a.italic() != b.italic()
        || a.underline() != b.underline()
        || a.strikethrough() != b.strikethrough()
        || (a.size() - b.size()).abs() > 1.0
        || a.vertical_text_alignment() != b.vertical_text_alignment()
    {
        return false;
    }
    normalized.set_font(b);
    let a = actual.fill().cloned().unwrap_or_default();
    let b = expected.fill().cloned().unwrap_or_default();
    if a.gradient_fill() != b.gradient_fill()
        || a.pattern_fill()
            .map(|p| p.pattern_type())
            .unwrap_or(&umya_spreadsheet::PatternValues::None)
            != b.pattern_fill()
                .map(|p| p.pattern_type())
                .unwrap_or(&umya_spreadsheet::PatternValues::None)
    {
        return false;
    }
    normalized.set_fill(b);
    let a = actual.borders().cloned().unwrap_or_default();
    let b = expected.borders().cloned().unwrap_or_default();
    // Compare every border flag and line style after removing colors only.
    let mut a_without_colors = a.clone();
    let mut b_without_colors = b.clone();
    for borders in [&mut a_without_colors, &mut b_without_colors] {
        let clear = |side: &mut umya_spreadsheet::Border| {
            let style = side.style().clone();
            *side = Default::default();
            side.set_style(style);
        };
        clear(borders.left_mut());
        clear(borders.right_mut());
        clear(borders.top_mut());
        clear(borders.bottom_mut());
        clear(borders.diagonal_mut());
        clear(borders.vertical_mut());
        clear(borders.horizontal_mut());
    }
    if a_without_colors != b_without_colors {
        return false;
    }
    normalized.set_borders(b);
    // Protection must remain explicit/default equivalent; never allow an
    // omitted protection record to mask changed locking/hidden-formula flags.
    if actual.protection().cloned().unwrap_or_default()
        != expected.protection().cloned().unwrap_or_default()
    {
        return false;
    }
    styles_semantically_equal(&normalized, expected)
}

/// openpyxl materializes the effective bottom/right edges of a merged range
/// onto the top-left anchor when saving. Compare the effective range perimeter
/// so that this representation change does not look like a lost or added border.
fn merged_anchor_effective_borders_equal(
    source_sheet: &umya_spreadsheet::Worksheet,
    output_sheet: &umya_spreadsheet::Worksheet,
    address: &str,
) -> Option<bool> {
    let (row, column) = parse_cell(address).ok()?;
    let (start_row, start_column, end_row, end_column) =
        source_sheet.merge_cells().iter().find_map(|merged| {
            let range = parse_range(&merged.range()).ok()?;
            (range.0 == row && range.1 == column).then_some(range)
        })?;

    let anchor_address = format!("{}{}", column_letters(start_column), start_row);
    let bottom_right_address = format!("{}{}", column_letters(end_column), end_row);
    let source_anchor = source_sheet
        .cell(anchor_address.as_str())
        .map(|cell| cell.style().clone())
        .unwrap_or_default();
    let output_anchor = output_sheet
        .cell(anchor_address.as_str())
        .map(|cell| cell.style().clone())
        .unwrap_or_default();
    let source_bottom_right = source_sheet
        .cell(bottom_right_address.as_str())
        .map(|cell| cell.style().clone())
        .unwrap_or_default();
    let output_bottom_right = output_sheet
        .cell(bottom_right_address.as_str())
        .map(|cell| cell.style().clone())
        .unwrap_or_default();
    let source_anchor = source_anchor.borders().cloned().unwrap_or_default();
    let output_anchor = output_anchor.borders().cloned().unwrap_or_default();
    let source_bottom_right = source_bottom_right.borders().cloned().unwrap_or_default();
    let output_bottom_right = output_bottom_right.borders().cloned().unwrap_or_default();

    Some(
        source_anchor.top() == output_anchor.top()
            && source_anchor.left() == output_anchor.left()
            && merged_border_side(source_anchor.bottom(), source_bottom_right.bottom())
                == merged_border_side(output_anchor.bottom(), output_bottom_right.bottom())
            && merged_border_side(source_anchor.right(), source_bottom_right.right())
                == merged_border_side(output_anchor.right(), output_bottom_right.right()),
    )
}

fn merged_member_effective_borders_equal(
    source_sheet: &umya_spreadsheet::Worksheet,
    output_sheet: &umya_spreadsheet::Worksheet,
    address: &str,
) -> Option<bool> {
    let Ok((row, column)) = parse_cell(address) else {
        return None;
    };
    let merged = source_sheet.merge_cells().iter().find_map(|merged| {
        let Ok((start_row, start_column, end_row, end_column)) = parse_range(&merged.range())
        else {
            return None;
        };
        (row >= start_row
            && row <= end_row
            && column >= start_column
            && column <= end_column
            && (row != start_row || column != start_column))
            .then_some((start_row, start_column, end_row, end_column))
    })?;

    let anchor_address = format!("{}{}", column_letters(merged.1), merged.0);
    let bottom_right_address = format!("{}{}", column_letters(merged.3), merged.2);
    let source_anchor = source_sheet
        .cell(anchor_address.as_str())
        .map(|cell| cell.style().clone())
        .unwrap_or_default();
    let output_anchor = output_sheet
        .cell(anchor_address.as_str())
        .map(|cell| cell.style().clone())
        .unwrap_or_default();
    let source_bottom_right = source_sheet
        .cell(bottom_right_address.as_str())
        .map(|cell| cell.style().clone())
        .unwrap_or_default();
    let output_bottom_right = output_sheet
        .cell(bottom_right_address.as_str())
        .map(|cell| cell.style().clone())
        .unwrap_or_default();
    let source_anchor = source_anchor.borders().cloned().unwrap_or_default();
    let output_anchor = output_anchor.borders().cloned().unwrap_or_default();
    let source_bottom_right = source_bottom_right.borders().cloned().unwrap_or_default();
    let output_bottom_right = output_bottom_right.borders().cloned().unwrap_or_default();
    let source_bottom = merged_border_side(source_anchor.bottom(), source_bottom_right.bottom());
    let output_bottom = merged_border_side(output_anchor.bottom(), output_bottom_right.bottom());
    let source_right = merged_border_side(source_anchor.right(), source_bottom_right.right());
    let output_right = merged_border_side(output_anchor.right(), output_bottom_right.right());

    // openpyxl builds merged-cell border semantics from the top-left anchor,
    // then fills missing bottom/right edges from the bottom-right cell. An
    // existing anchor side takes precedence over the bottom-right side.
    Some(
        (row != merged.0 || source_anchor.top() == output_anchor.top())
            && (column != merged.1 || source_anchor.left() == output_anchor.left())
            && (row != merged.2 || source_bottom == output_bottom)
            && (column != merged.3 || source_right == output_right),
    )
}

fn merged_border_side<'a>(
    anchor: &'a umya_spreadsheet::Border,
    bottom_right: &'a umya_spreadsheet::Border,
) -> &'a umya_spreadsheet::Border {
    if anchor == &umya_spreadsheet::Border::default() {
        bottom_right
    } else {
        anchor
    }
}

fn final_sheet_name(plan: &ExcelEditPlan, source_name: &str) -> String {
    let mut name = source_name.to_owned();
    for operation in &plan.operations {
        if let EditOperation::RenameSheet { old_name, new_name } = operation {
            if old_name == &name {
                name.clone_from(new_name);
            }
        }
    }
    name
}

/// Sequential source-row → output-row mapping for one worksheet, derived by
/// simulating the plan's DeleteRows/InsertRows operations in application
/// order. Plans author row operations before the cell edits that target the
/// final coordinates; a cell edit authored before a row operation is not
/// remapped.
struct PlanRowMap {
    rows: BTreeMap<u32, Option<u32>>,
    beyond_from: u32,
    beyond_shift: i64,
}

impl PlanRowMap {
    fn output_row(&self, source_row: u32) -> Option<u32> {
        if source_row >= self.beyond_from {
            Some((source_row as i64 + self.beyond_shift) as u32)
        } else {
            self.rows.get(&source_row).copied().flatten()
        }
    }

    /// `Ok(None)` means the plan deletes the row owning this source address.
    fn map_address(&self, address: &str) -> Result<Option<String>> {
        let (row, column) = parse_cell(address)?;
        Ok(self
            .output_row(row)
            .map(|row| format!("{}{}", column_letters(column), row)))
    }
}

/// Build the per-sheet row mapping for the unmodified-readback comparisons.
/// Returns `None` when the plan has no row operations for the worksheet so
/// callers keep the identity fast path.
fn plan_row_map(plan: &ExcelEditPlan, source_sheet: &str) -> Result<Option<PlanRowMap>> {
    let matches_sheet =
        |sheet: &str| sheet == source_sheet || sheet == final_sheet_name(plan, source_sheet);
    let row_operations: Vec<(&u32, &u32, bool)> = plan
        .operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::DeleteRows {
                sheet,
                first_row,
                count,
            } if matches_sheet(sheet) => Some((first_row, count, true)),
            EditOperation::InsertRows {
                sheet,
                first_row,
                count,
            } if matches_sheet(sheet) => Some((first_row, count, false)),
            _ => None,
        })
        .collect();
    if row_operations.is_empty() {
        return Ok(None);
    }
    // rows[i] models current worksheet row i+1: Some(source row) or None for
    // a row the plan inserted. Source rows below the simulated window shift
    // uniformly and resolve through `beyond_shift`.
    let mut rows: Vec<Option<u32>> = Vec::new();
    let mut next_source_row: u32 = 1;
    for (first_row, count, delete) in row_operations {
        let first = *first_row as usize;
        let count = *count as usize;
        if delete {
            let end = first
                .checked_add(count)
                .and_then(|end| end.checked_sub(1))
                .context("row deletion range overflows")?;
            while rows.len() < end {
                rows.push(Some(next_source_row));
                next_source_row += 1;
            }
            rows.drain(first - 1..first - 1 + count);
        } else {
            while rows.len() < first - 1 {
                rows.push(Some(next_source_row));
                next_source_row += 1;
            }
            rows.splice(first - 1..first - 1, std::iter::repeat(None).take(count));
        }
    }
    let highest_placed = next_source_row - 1;
    let mut mapped = BTreeMap::new();
    for (index, entry) in rows.iter().enumerate() {
        if let Some(source_row) = entry {
            mapped.insert(*source_row, Some(index as u32 + 1));
        }
    }
    for source_row in 1..=highest_placed {
        mapped.entry(source_row).or_insert(None);
    }
    let beyond_shift = rows.len() as i64 - i64::from(highest_placed);
    Ok(Some(PlanRowMap {
        rows: mapped,
        beyond_from: highest_placed + 1,
        beyond_shift,
    }))
}

fn target_range_contains(source_range: &str, target_start: &str, address: &str) -> Result<bool> {
    let (source_min_row, source_min_column, source_max_row, source_max_column) =
        parse_range(source_range)?;
    let (target_row, target_column) = parse_cell(target_start)?;
    let (row, column) = parse_cell(address)?;
    let target_max_row = target_row + source_max_row - source_min_row;
    let target_max_column = target_column + source_max_column - source_min_column;
    Ok((target_row..=target_max_row).contains(&row)
        && (target_column..=target_max_column).contains(&column))
}

fn read_local_print_area(path: &Path, sheet_name: &str) -> Result<Option<String>> {
    const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    let mut archive = zip::ZipArchive::new(File::open(path)?)?;
    let mut workbook_xml = String::new();
    archive
        .by_name("xl/workbook.xml")?
        .read_to_string(&mut workbook_xml)?;
    let document = roxmltree::Document::parse(&workbook_xml)?;
    let sheets = document
        .descendants()
        .filter(|node| {
            node.tag_name().namespace() == Some(MAIN_NS) && node.tag_name().name() == "sheet"
        })
        .collect::<Vec<_>>();
    let sheet_index = sheets
        .iter()
        .position(|node| node.attribute("name") == Some(sheet_name))
        .context("find print-area worksheet in workbook.xml")?;
    let sheet_index = sheet_index.to_string();

    Ok(document
        .descendants()
        .find(|node| {
            node.tag_name().namespace() == Some(MAIN_NS)
                && node.tag_name().name() == "definedName"
                && node
                    .attribute("name")
                    .is_some_and(|name| name.eq_ignore_ascii_case("_xlnm.Print_Area"))
                && node.attribute("localSheetId") == Some(sheet_index.as_str())
        })
        .and_then(|node| node.text())
        .map(str::to_owned))
}

fn expected_import_styles(
    plan: &ExcelEditPlan,
    static_print: bool,
) -> Result<BTreeMap<(String, String), umya_spreadsheet::Style>> {
    let mut styles = BTreeMap::new();
    let mut import_sheets = BTreeMap::<&Path, BTreeSet<&str>>::new();
    for operation in &plan.operations {
        if let EditOperation::ImportRange {
            source_workbook,
            source_sheet,
            style_mode: RangeStyleMode::Basic | RangeStyleMode::Full,
            ..
        } = operation
        {
            import_sheets
                .entry(source_workbook)
                .or_default()
                .insert(source_sheet);
        }
    }
    let mut normalized_import_sources = BTreeMap::<&Path, NormalizedImportStyleSource>::new();
    for operation in &plan.operations {
        let EditOperation::ImportRange {
            source_workbook: import_path,
            source_sheet,
            source_range,
            target_sheet,
            target_start,
            style_mode,
            copy_merges,
            materialize_blank_cells,
            ..
        } = operation
        else {
            continue;
        };
        if *style_mode == RangeStyleMode::None {
            continue;
        }
        if !normalized_import_sources.contains_key(import_path.as_path()) {
            let normalized = ScratchFile::create(&std::env::temp_dir(), "style-source-xlsx")?;
            let names = &import_sheets[import_path.as_path()];
            let probe_cells =
                materialize_implicit_style_zero(import_path, normalized.path(), Some(names))?;
            let workbook =
                read_style_workbook(normalized.path(), Some(names)).with_context(|| {
                    format!("open ImportRange styles from {}", import_path.display())
                })?;
            normalized_import_sources.insert(
                import_path,
                NormalizedImportStyleSource {
                    workbook,
                    probe_cells,
                },
            );
        }
        let normalized_source = normalized_import_sources
            .get(import_path.as_path())
            .context("normalized ImportRange style source missing")?;
        let imported = &normalized_source.workbook;
        let worksheet = imported
            .sheet_by_name(source_sheet)
            .with_context(|| format!("ImportRange source sheet {source_sheet:?} missing"))?;
        let (min_row, min_col, max_row, max_col) = parse_range(source_range)?;
        let (target_row, target_col) = parse_cell(target_start)?;
        for row in min_row..=max_row {
            for column in min_col..=max_col {
                let source_cell = format!("{}{}", column_letters(column), row);
                let target_cell = format!(
                    "{}{}",
                    column_letters(target_col + column - min_col),
                    target_row + row - min_row
                );
                // A merged range is rendered from its anchor cell. Some Rust
                // readers expose the anchor's style on merged members even
                // when the source OOXML stores no direct style there, while
                // openpyxl materializes merged members differently. Verify
                // the anchor style and merge structure separately; do not
                // reject an otherwise valid import over an inherited member
                // style that is not independently rendered by Excel.
                if *copy_merges && is_merged_non_anchor(worksheet, &source_cell) {
                    continue;
                }
                let style = if worksheet.cell(source_cell.as_str()).is_none() {
                    if static_print && !materialize_blank_cells {
                        continue;
                    }
                    let probe = normalized_source
                        .probe_cells
                        .get(source_sheet)
                        .with_context(|| {
                            format!("XF0 probe for source sheet {source_sheet:?} missing")
                        })?;
                    style_at(imported, source_sheet, probe)?
                } else {
                    style_at(imported, source_sheet, &source_cell)?
                };
                styles.insert(
                    (target_sheet.clone(), target_cell),
                    project_import_style_for_openpyxl_merge(
                        imported,
                        worksheet,
                        &source_cell,
                        &style,
                        *style_mode,
                        *copy_merges,
                    )?,
                );
            }
        }
    }
    Ok(styles)
}

fn project_import_style_for_openpyxl_merge(
    workbook: &umya_spreadsheet::Workbook,
    worksheet: &umya_spreadsheet::Worksheet,
    address: &str,
    source_style: &umya_spreadsheet::Style,
    mode: RangeStyleMode,
    copy_merges: bool,
) -> Result<umya_spreadsheet::Style> {
    let mut projected = project_import_style(source_style, mode);
    if mode != RangeStyleMode::Full || !copy_merges {
        return Ok(projected);
    }

    let (row, column) = parse_cell(address)?;
    let merge = worksheet.merge_cells().iter().find_map(|merged| {
        let (first_row, first_column, last_row, last_column) = parse_range(&merged.range()).ok()?;
        (first_row == row && first_column == column).then_some((last_row, last_column))
    });
    let Some((last_row, last_column)) = merge else {
        return Ok(projected);
    };

    // openpyxl materializes bottom/right border sides from the bottom-right
    // cell onto the top-left anchor when loading a merged range. This is a
    // serialization normalization: Excel renders the same merged perimeter.
    let bottom_right = format!("{}{}", column_letters(last_column), last_row);
    let bottom_right_style = style_at(workbook, worksheet.name(), &bottom_right)?;
    let bottom_right_borders = bottom_right_style.borders().cloned().unwrap_or_default();
    let mut anchor_borders = source_style.borders().cloned().unwrap_or_default();
    let default_border = umya_spreadsheet::Border::default();
    let mut changed = false;
    if anchor_borders.bottom() == &default_border
        && bottom_right_borders.bottom() != &default_border
    {
        *anchor_borders.bottom_mut() = bottom_right_borders.bottom().clone();
        changed = true;
    }
    if anchor_borders.right() == &default_border && bottom_right_borders.right() != &default_border
    {
        *anchor_borders.right_mut() = bottom_right_borders.right().clone();
        changed = true;
    }
    if changed {
        projected.set_borders(anchor_borders);
    }
    Ok(projected)
}

fn is_merged_non_anchor(sheet: &umya_spreadsheet::Worksheet, address: &str) -> bool {
    let Ok((row, column)) = parse_cell(address) else {
        return false;
    };
    sheet.merge_cells().iter().any(|merged| {
        let Ok((start_row, start_column, end_row, end_column)) = parse_range(&merged.range())
        else {
            return false;
        };
        row >= start_row
            && row <= end_row
            && column >= start_column
            && column <= end_column
            && (row != start_row || column != start_column)
    })
}

/// Umya applies a cell style only when a worksheet cell has an explicit `s`
/// attribute. OOXML defines an omitted `s` as style index 0, which can itself
/// contain non-default properties. Materialize that implicit index only in a
/// temporary readback copy so expected ImportRange styles include XF0. For
/// absent source cells the probe reads the direct cell style used by the
/// openpyxl worker; row/column dimensions remain separate worksheet objects.
struct NormalizedImportStyleSource {
    workbook: umya_spreadsheet::Workbook,
    probe_cells: BTreeMap<String, String>,
}

fn materialize_implicit_style_zero(
    source: &Path,
    output: &Path,
    selected: Option<&BTreeSet<&str>>,
) -> Result<BTreeMap<String, String>> {
    let worksheet_parts = worksheet_parts_by_name(source)?;
    let mut input = zip::ZipArchive::new(File::open(source)?)?;
    let mut writer = zip::ZipWriter::new(File::create(output)?);
    let mut probe_cells = BTreeMap::new();
    for index in 0..input.len() {
        let mut entry = input.by_index(index)?;
        let name = entry.name().to_owned();
        let is_directory = entry.is_dir();
        let compression = entry.compression();
        let options = zip::write::SimpleFileOptions::default().compression_method(compression);

        if is_directory {
            writer.add_directory(name, options)?;
            continue;
        }

        let sheet = worksheet_parts.iter().find(|(sheet, part)| {
            *part == &name && selected.is_none_or(|sheets| sheets.contains(sheet.as_str()))
        });
        if let Some((sheet_name, _)) = sheet {
            writer.start_file(name.clone(), options)?;
            let mut xml = Vec::new();
            entry.read_to_end(&mut xml)?;
            let xml = std::str::from_utf8(&xml)
                .with_context(|| format!("worksheet part {name} is not UTF-8"))?;
            let normalized = materialize_implicit_style_zero_cells(xml)?;
            let (normalized, probe) = append_xf_zero_probe(&normalized)?;
            probe_cells.insert(sheet_name.clone(), probe);
            writer.write_all(normalized.as_bytes())?;
        } else {
            writer.raw_copy_file(entry)?;
        }
    }
    writer.finish()?;
    Ok(probe_cells)
}

fn worksheet_parts_by_name(source: &Path) -> Result<BTreeMap<String, String>> {
    const DOCUMENT_REL_NS: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const PACKAGE_REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
    let mut archive = zip::ZipArchive::new(File::open(source)?)?;
    let workbook_xml = read_zip_part(&mut archive, "xl/workbook.xml")?;
    let relationships_xml = read_zip_part(&mut archive, "xl/_rels/workbook.xml.rels")?;
    let workbook = roxmltree::Document::parse(&workbook_xml)?;
    let relationships = roxmltree::Document::parse(&relationships_xml)?;
    let targets = relationships
        .root_element()
        .children()
        .filter(|node| node.is_element() && node.tag_name().namespace() == Some(PACKAGE_REL_NS))
        .filter_map(|node| {
            Some((
                node.attribute("Id")?.to_owned(),
                (
                    node.attribute("Target")?.to_owned(),
                    node.attribute("TargetMode").unwrap_or_default().to_owned(),
                ),
            ))
        })
        .collect::<BTreeMap<_, _>>();
    let mut parts = BTreeMap::new();
    for sheet in workbook.descendants().filter(|node| {
        node.is_element()
            && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
            && node.tag_name().name() == "sheet"
    }) {
        let name = sheet.attribute("name").context("sheet name missing")?;
        let id = sheet
            .attributes()
            .find(|attribute| {
                attribute.name() == "id" && attribute.namespace() == Some(DOCUMENT_REL_NS)
            })
            .map(|attribute| attribute.value())
            .context("sheet relationship id missing")?;
        let (target, mode) = targets.get(id).context("sheet relationship missing")?;
        anyhow::ensure!(
            mode.is_empty(),
            "external worksheet relationship is unsupported"
        );
        parts.insert(name.to_owned(), resolve_opc_target("xl", target)?);
    }
    Ok(parts)
}

/// Openpyxl's normal worksheet loader removes every non-anchor cell in a
/// merged range. Check target workbooks globally; for ImportRange sources,
/// check only the selected sheet and source range whose payload will be read.
fn merged_non_anchor_payloads(
    source: &Path,
    scope: Option<(&str, &str)>,
) -> Result<Vec<(String, String)>> {
    let parts = worksheet_parts_by_name(source)?;
    if let Some((source_sheet, source_range)) = scope {
        anyhow::ensure!(
            parts
                .keys()
                .any(|name| name.eq_ignore_ascii_case(source_sheet)),
            "ImportRange source sheet {source_sheet:?} is missing"
        );
        parse_range(source_range).context("parse ImportRange source range")?;
    }
    let mut archive = zip::ZipArchive::new(File::open(source)?)?;
    let mut candidates = Vec::new();
    for (sheet, part) in &parts {
        if scope.is_some_and(|(source_sheet, _)| !sheet.eq_ignore_ascii_case(source_sheet)) {
            continue;
        }
        let xml = read_zip_part(&mut archive, part)?;
        let sheet_candidates = non_anchor_payload_cells(sheet, &xml)?;
        if let Some((source_sheet, source_range)) = scope {
            candidates.extend(merged_payload_cells_in_range(
                sheet_candidates,
                source_sheet,
                source_range,
            )?);
        } else {
            candidates.extend(sheet_candidates);
        }
    }
    if candidates.is_empty() {
        return Ok(Vec::new());
    }

    // Use the Rust reader to distinguish actual values from empty styled cells
    // that happen to contain an empty <v> or <is> element.
    let workbook = read_workbook(source).context("read cells identified in merged ranges")?;
    let mut payloads = Vec::new();
    for (sheet_name, address) in candidates {
        let Some(sheet) = workbook
            .sheets
            .iter()
            .find(|sheet| sheet.name == sheet_name)
        else {
            continue;
        };
        let address = normalize_address(&address);
        if sheet.values.contains_key(&address) || sheet.formulas.contains_key(&address) {
            payloads.push((sheet_name, address));
        }
    }
    Ok(payloads)
}

/// First merged non-anchor payload of the target workbook the plan still has
/// to protect: worksheets with an explicit `MergedNonAnchorPayloads` allowance
/// may drop payloads outside every operation target rectangle (openpyxl
/// rewrite loss, baseline-equivalent), while payloads inside a rectangle the
/// plan writes into stay protected, as do payloads on worksheets without the
/// allowance.
fn offending_target_merged_payload(
    plan: &ExcelEditPlan,
    payloads: Vec<(String, String)>,
) -> Option<(String, String)> {
    let target_rectangles: Vec<(&str, &str, &str)> = plan
        .operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::CopyRange {
                target_sheet,
                source_range,
                target_start,
                ..
            }
            | EditOperation::ImportRange {
                target_sheet,
                source_range,
                target_start,
                ..
            } => Some((
                target_sheet.as_str(),
                source_range.as_str(),
                target_start.as_str(),
            )),
            _ => None,
        })
        .collect();
    for (sheet, address) in payloads {
        let allowance = plan.drop_allowed.get(&sheet).is_some_and(|allowed| {
            allowed.contains(&PreservationRequirement::MergedNonAnchorPayloads)
        });
        if !allowance {
            return Some((sheet, address));
        }
        let inside_operation_rectangle =
            target_rectangles
                .iter()
                .any(|(target_sheet, source_range, target_start)| {
                    *target_sheet == sheet.as_str()
                        && target_range_contains(source_range, target_start, &address)
                            .unwrap_or(false)
                });
        if inside_operation_rectangle {
            return Some((sheet, address));
        }
    }
    None
}

fn merged_payload_cells_in_range(
    candidates: Vec<(String, String)>,
    source_sheet: &str,
    source_range: &str,
) -> Result<Vec<(String, String)>> {
    let (range_row_1, range_col_1, range_row_2, range_col_2) = parse_range(source_range)?;
    let min_row = range_row_1.min(range_row_2);
    let max_row = range_row_1.max(range_row_2);
    let min_col = range_col_1.min(range_col_2);
    let max_col = range_col_1.max(range_col_2);
    let mut in_range = Vec::new();
    for (sheet, address) in candidates {
        if !sheet.eq_ignore_ascii_case(source_sheet) {
            continue;
        }
        let (row, column) = parse_cell(&address)?;
        if row >= min_row && row <= max_row && column >= min_col && column <= max_col {
            in_range.push((sheet, address));
        }
    }
    Ok(in_range)
}

fn non_anchor_payload_cells(sheet: &str, xml: &str) -> Result<Vec<(String, String)>> {
    let document = roxmltree::Document::parse(xml)?;
    let root = document.root_element();
    anyhow::ensure!(
        root.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
            && root.tag_name().name() == "worksheet",
        "worksheet part has an unexpected root element"
    );
    let merged_ranges = root
        .descendants()
        .filter(|node| {
            node.is_element()
                && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
                && node.tag_name().name() == "mergeCell"
        })
        .map(|node| {
            let reference = node
                .attribute("ref")
                .context("merged range has no reference")?;
            let (row1, col1, row2, col2) = parse_range(reference)?;
            Ok((
                row1.min(row2),
                col1.min(col2),
                row1.max(row2),
                col1.max(col2),
            ))
        })
        .collect::<Result<Vec<_>>>()?;
    if merged_ranges.is_empty() {
        return Ok(Vec::new());
    }

    let mut candidates = Vec::new();
    for cell in root.descendants().filter(|node| {
        node.is_element()
            && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
            && node.tag_name().name() == "c"
    }) {
        let Some(address) = cell.attribute("r") else {
            continue;
        };
        let (row, column) = parse_cell(address)?;
        let Some((min_row, min_col, _, _)) = merged_ranges.iter().find(|range| {
            row >= range.0 && row <= range.2 && column >= range.1 && column <= range.3
        }) else {
            continue;
        };
        if row == *min_row && column == *min_col {
            continue;
        }
        let has_payload = cell.children().any(|child| {
            if !child.is_element() || child.tag_name().namespace() != Some(SPREADSHEET_MAIN_NS) {
                return false;
            }
            match child.tag_name().name() {
                "f" => true,
                "v" => child.text().is_some_and(|text| !text.is_empty()),
                "is" => child.descendants().any(|text| {
                    text.is_element()
                        && text.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
                        && text.tag_name().name() == "t"
                        && text.text().is_some_and(|text| !text.is_empty())
                }),
                _ => false,
            }
        });
        if has_payload {
            candidates.push((sheet.to_owned(), normalize_address(address)));
        }
    }
    Ok(candidates)
}

fn append_xf_zero_probe(xml: &str) -> Result<(String, String)> {
    let document = roxmltree::Document::parse(xml)?;
    let sheet_data = document
        .descendants()
        .find(|node| {
            node.is_element()
                && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
                && node.tag_name().name() == "sheetData"
        })
        .context("worksheet has no sheetData")?;
    let rows = sheet_data
        .children()
        .filter(|node| {
            node.is_element()
                && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
                && node.tag_name().name() == "row"
        })
        .collect::<Vec<_>>();
    let used = rows
        .iter()
        .filter_map(|row| row.attribute("r")?.parse::<u32>().ok())
        .collect::<BTreeSet<_>>();
    let probe_row = (1..=1_048_576)
        .rev()
        .find(|row| !used.contains(row))
        .context("worksheet has no free row for temporary XF0 probe")?;
    let probe = format!("A{probe_row}");
    let injected = format!(
        "<row xmlns=\"{SPREADSHEET_MAIN_NS}\" r=\"{probe_row}\"><c r=\"{probe}\" s=\"0\"/></row>"
    );
    let sheet_data_range = sheet_data.range();
    let sheet_data_fragment = &xml[sheet_data_range.start..sheet_data_range.end];
    let start_tag_length = xml_start_tag_length(sheet_data_fragment.as_bytes())
        .context("find worksheet sheetData start-tag boundary")?;
    let start_tag = &sheet_data_fragment[..start_tag_length];
    let start_tag_without_end = start_tag[..start_tag.len() - 1].trim_end();
    if start_tag_without_end.ends_with('/') {
        let name_end = start_tag[1..]
            .find(|character: char| {
                character.is_ascii_whitespace() || matches!(character, '/' | '>')
            })
            .map(|offset| offset + 1)
            .context("find worksheet sheetData element name")?;
        let qualified_name = &start_tag[1..name_end];
        let mut slash_offset = start_tag.len() - 1;
        while slash_offset > 0 && start_tag.as_bytes()[slash_offset - 1].is_ascii_whitespace() {
            slash_offset -= 1;
        }
        anyhow::ensure!(
            slash_offset > 0 && start_tag.as_bytes()[slash_offset - 1] == b'/',
            "self-closing worksheet sheetData has no closing slash"
        );

        let mut normalized = xml.to_owned();
        normalized.remove(sheet_data_range.start + slash_offset - 1);
        let insertion = sheet_data_range.end - 1;
        normalized.insert_str(insertion, &format!("{injected}</{qualified_name}>"));
        return Ok((normalized, probe));
    }
    let insertion = if let Some(row) = rows.iter().find(|row| {
        row.attribute("r")
            .and_then(|value| value.parse::<u32>().ok())
            .is_some_and(|number| number > probe_row)
    }) {
        row.range().start
    } else {
        sheet_data_range.start
            + sheet_data_fragment
                .rfind("</")
                .context("sheetData is not an explicit XML element")?
    };
    let mut normalized = xml.to_owned();
    normalized.insert_str(insertion, &injected);
    Ok((normalized, probe))
}

fn materialize_implicit_style_zero_cells(xml: &str) -> Result<String> {
    let document = roxmltree::Document::parse(xml)?;
    let root = document.root_element();
    if root.tag_name().namespace() != Some(SPREADSHEET_MAIN_NS)
        || root.tag_name().name() != "worksheet"
    {
        return Ok(xml.to_owned());
    }

    let mut insertions = Vec::new();
    let bytes = xml.as_bytes();
    for cell in document.descendants().filter(|node| {
        node.is_element()
            && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
            && node.tag_name().name() == "c"
            && node.attribute("s").is_none()
    }) {
        let start = cell.range().start;
        let opening = &bytes[start..];
        let tag_length =
            xml_start_tag_length(opening).context("find worksheet cell start-tag boundary")?;
        let tag_end = start + tag_length;
        let mut insertion = tag_end - 1; // Before the closing '>'.
        let mut previous = insertion;
        while previous > start && bytes[previous - 1].is_ascii_whitespace() {
            previous -= 1;
        }
        if previous > start && bytes[previous - 1] == b'/' {
            insertion = previous - 1; // Preserve the `/>` delimiter.
        }
        insertions.push(insertion);
    }

    if insertions.is_empty() {
        return Ok(xml.to_owned());
    }
    insertions.sort_unstable();
    let mut patched = Vec::with_capacity(bytes.len() + insertions.len() * 6);
    let mut start = 0;
    for insertion in insertions {
        patched.extend_from_slice(&bytes[start..insertion]);
        patched.extend_from_slice(b" s=\"0\"");
        start = insertion;
    }
    patched.extend_from_slice(&bytes[start..]);
    String::from_utf8(patched).context("patched worksheet XML is not UTF-8")
}

fn xml_start_tag_length(bytes: &[u8]) -> Option<usize> {
    let mut quote = None;
    for (index, byte) in bytes.iter().copied().enumerate() {
        match quote {
            Some(delimiter) if byte == delimiter => quote = None,
            Some(_) => {}
            None if byte == b'\'' || byte == b'"' => quote = Some(byte),
            None if byte == b'>' => return Some(index + 1),
            None => {}
        }
    }
    None
}

fn validate_copy_style_results(
    output: &umya_spreadsheet::Workbook,
    operations: &[EditOperation],
) -> Result<()> {
    for operation in operations {
        let EditOperation::CopyRange {
            source_sheet,
            source_range,
            target_sheet,
            target_start,
            copy_styles: true,
            ..
        } = operation
        else {
            continue;
        };
        let (min_row, min_col, max_row, max_col) = parse_range(source_range)?;
        let (target_row, target_col) = parse_cell(target_start)?;
        for row in min_row..=max_row {
            for column in min_col..=max_col {
                let source_cell = format!("{}{}", column_letters(column), row);
                let target_cell = format!(
                    "{}{}",
                    column_letters(target_col + column - min_col),
                    target_row + row - min_row
                );
                let source_style = style_at(output, source_sheet, &source_cell)?;
                let target_style = style_at(output, target_sheet, &target_cell)?;
                anyhow::ensure!(
                    source_style == target_style,
                    "Rust CopyRange style readback mismatch at {target_sheet}!{target_cell}"
                );
            }
        }
    }
    Ok(())
}

fn style_at(
    workbook: &umya_spreadsheet::Workbook,
    sheet: &str,
    address: &str,
) -> Result<umya_spreadsheet::Style> {
    let worksheet = workbook
        .sheet_by_name(sheet)
        .with_context(|| format!("style worksheet {sheet:?} missing"))?;
    Ok(worksheet
        .get_cell(address)
        .map(|cell| cell.style().clone())
        .unwrap_or_default())
}

fn project_import_style(
    source: &umya_spreadsheet::Style,
    mode: RangeStyleMode,
) -> umya_spreadsheet::Style {
    let mut target = umya_spreadsheet::Style::default();
    if let Some(value) = source.font() {
        target.set_font(value.clone());
    }
    if let Some(value) = source.fill() {
        target.set_fill(value.clone());
    }
    if let Some(value) = source.alignment() {
        target.set_alignment(value.clone());
    }
    if let Some(value) = source.number_format() {
        target.set_number_format(value.clone());
    }
    if mode == RangeStyleMode::Full {
        if let Some(value) = source.borders() {
            target.set_borders(value.clone());
        }
        if let Some(value) = source.protection() {
            target.set_protection(value.clone());
        }
    }
    target
}

/// openpyxl 往返会把字体中未显式设置的属性补成 OOXML 默认值
/// （family=0、charset=0、scheme、strike 等），而 umya 侧可能保留为“未设置”。
/// 两者在 Excel 中渲染完全一致，因此按语义字段比较，而不是整体 PartialEq。
fn fonts_semantically_equal(
    actual: Option<&umya_spreadsheet::Font>,
    expected: Option<&umya_spreadsheet::Font>,
) -> bool {
    match (actual, expected) {
        (None, None) => return true,
        (Some(font), None) | (None, Some(font)) => {
            // 一方完全没有字体信息（umya 对该格未显式设置样式），另一方是
            // openpyxl 写出的显式默认渲染字体——Excel 中完全一致。
            // 只要不是粗体/斜体/彩色等可见强调样式，就视为等价。
            // 只以“可见强调样式”判定：粗体/斜体/删除线说明该格确实设置了
            // 样式，而对面完全没有字体记录，才视为真的丢失。
            let has_visible_emphasis = font.bold() || font.italic() || font.strikethrough();
            return !has_visible_emphasis;
        }
        (Some(actual), Some(expected)) => {}
    }
    let (actual, expected) = (
        actual.expect("both fonts present"),
        expected.expect("both fonts present"),
    );
    actual.name() == expected.name()
        && actual.size() == expected.size()
        && actual.bold() == expected.bold()
        && actual.italic() == expected.italic()
        && actual.underline() == expected.underline()
        && actual.strikethrough() == expected.strikethrough()
        && actual.color() == expected.color()
}

fn styles_semantically_equal(
    actual: &umya_spreadsheet::Style,
    expected: &umya_spreadsheet::Style,
) -> bool {
    styles_semantically_equal_except_borders(actual, expected)
        && match (actual.borders(), expected.borders()) {
            (Some(a), Some(b)) => a == b,
            _ => true,
        }
}

fn static_print_styles_match(
    actual: &umya_spreadsheet::Style,
    expected: &umya_spreadsheet::Style,
) -> bool {
    use umya_spreadsheet::{Border, BorderStyleValues, PatternValues};

    // OOXML can carry colors for a line or a pattern that Excel does not draw.
    // Keep the printed foreground, line style, alignment and number format.
    let visible_fill = |style: &umya_spreadsheet::Style| {
        let mut style = style.clone();
        if let Some(fill) = style.fill().filter(|fill| fill.gradient_fill().is_none()) {
            match fill.pattern_fill().map(|pattern| pattern.pattern_type()) {
                None | Some(PatternValues::None) => {
                    style.remove_fill();
                }
                Some(PatternValues::Solid) => {
                    style
                        .fill_mut()
                        .pattern_fill_mut()
                        .remove_background_color();
                }
                _ => {}
            }
        }
        style
    };
    let line_matches = |a: &Border, b: &Border| {
        let color = |line: &Border| {
            line.color().filter(|color| {
                *color != Default::default() && !(color.automatic() && color.tint() == 0.0)
            })
        };
        a.style() == b.style() && (a.style() == &BorderStyleValues::None || color(a) == color(b))
    };
    let a = actual.borders().cloned().unwrap_or_default();
    let b = expected.borders().cloned().unwrap_or_default();
    let diagonal_a = a.diagonal().style() != &BorderStyleValues::None;
    let diagonal_b = b.diagonal().style() != &BorderStyleValues::None;
    styles_semantically_equal_except_borders(&visible_fill(actual), &visible_fill(expected))
        && [
            (a.left(), b.left()),
            (a.right(), b.right()),
            (a.top(), b.top()),
            (a.bottom(), b.bottom()),
            (a.vertical(), b.vertical()),
            (a.horizontal(), b.horizontal()),
        ]
        .into_iter()
        .all(|(left, right)| line_matches(left, right))
        && (a.diagonal_up() && diagonal_a) == (b.diagonal_up() && diagonal_b)
        && (a.diagonal_down() && diagonal_a) == (b.diagonal_down() && diagonal_b)
        && (!(diagonal_a && (a.diagonal_up() || a.diagonal_down()))
            || line_matches(a.diagonal(), b.diagonal()))
}

fn styles_semantically_equal_except_borders(
    actual: &umya_spreadsheet::Style,
    expected: &umya_spreadsheet::Style,
) -> bool {
    fn equal_defaulted<T>(actual: Option<&T>, expected: Option<&T>) -> bool
    where
        T: Clone + Default + PartialEq,
    {
        actual.cloned().unwrap_or_default() == expected.cloned().unwrap_or_default()
    }

    fn fill_is_visually_empty(fill: &umya_spreadsheet::Fill) -> bool {
        fill.gradient_fill().is_none()
            && fill.pattern_fill().is_none_or(|pattern| {
                pattern.pattern_type() == &umya_spreadsheet::PatternValues::None
                    && pattern.foreground_color().is_none()
                    && pattern.background_color().is_none()
            })
    }

    fn equal_fill(
        actual: Option<&umya_spreadsheet::Fill>,
        expected: Option<&umya_spreadsheet::Fill>,
    ) -> bool {
        let actual = actual.cloned().unwrap_or_default();
        let expected = expected.cloned().unwrap_or_default();

        if actual.gradient_fill() != expected.gradient_fill() {
            return false;
        }

        match (actual.pattern_fill(), expected.pattern_fill()) {
            (Some(actual), Some(expected)) => {
                let no_pattern = |pattern: &umya_spreadsheet::PatternFill| {
                    pattern.pattern_type() == &umya_spreadsheet::PatternValues::None
                        && pattern.foreground_color().is_none()
                        && pattern.background_color().is_none()
                };
                (actual.pattern_type() == expected.pattern_type()
                    || (no_pattern(actual) && no_pattern(expected)))
                    && actual.foreground_color() == expected.foreground_color()
                    && actual.background_color() == expected.background_color()
            }
            (None, None) => true,
            (None, Some(_)) => fill_is_visually_empty(&expected),
            (Some(_), None) => fill_is_visually_empty(&actual),
        }
    }

    fonts_semantically_equal(actual.font(), expected.font())
        && equal_fill(actual.fill(), expected.fill())
        // Compare effective values, not EnumValue/BooleanValue presence flags.
        // General/bottom/false/0 can be either explicit or omitted after an
        // engine round trip. Missing non-default alignment still fails.
        && {
            let a = actual.alignment().cloned().unwrap_or_default();
            let b = expected.alignment().cloned().unwrap_or_default();
            a.horizontal() == b.horizontal()
                && a.vertical() == b.vertical()
                && a.wrap_text() == b.wrap_text()
                && a.text_rotation() == b.text_rotation()
                && a.indent() == b.indent()
        }
        && match (actual.protection(), expected.protection()) {
            (Some(a), Some(b)) => a == b,
            _ => true,
        }
        && actual
            .number_format()
            .map(|format| format.format_code())
            .unwrap_or("General")
            == expected
                .number_format()
                .map(|format| format.format_code())
                .unwrap_or("General")
}

fn normalize_argb_color(value: &str) -> Result<String> {
    let mut value = value.trim().trim_start_matches('#').to_ascii_uppercase();
    if value.len() == 6 {
        value.insert_str(0, "FF");
    }
    anyhow::ensure!(
        value.len() == 8 && value.bytes().all(|byte| byte.is_ascii_hexdigit()),
        "fill color must be RGB or ARGB hexadecimal"
    );
    Ok(value)
}

fn canonical_print_area(value: &str) -> String {
    value
        .rsplit('!')
        .next()
        .unwrap_or(value)
        .replace('$', "")
        .replace('\'', "")
        .to_ascii_uppercase()
}

fn validate_range_copy(
    source_sheets: &[SheetDump],
    output_sheets: &[SheetDump],
    source_sheet_name: &str,
    source_range: &str,
    target_sheet_name: &str,
    target_start: &str,
    copy_values: bool,
    copy_formulas: bool,
    copy_comments: bool,
    hide_zero: bool,
    preceding_operations: &[EditOperation],
    ignore_date_format: bool,
) -> Result<()> {
    let source = source_sheets
        .iter()
        .find(|sheet| sheet.name == source_sheet_name)
        .with_context(|| format!("range source sheet {source_sheet_name:?} missing"))?;
    let target = output_sheets
        .iter()
        .find(|sheet| sheet.name == target_sheet_name)
        .with_context(|| format!("range target sheet {target_sheet_name:?} missing"))?;
    let (min_row, min_col, max_row, max_col) = parse_range(source_range)?;
    let (target_row, target_col) = parse_cell(target_start)?;
    for row in min_row..=max_row {
        for column in min_col..=max_col {
            let source_address = format!("{}{}", column_letters(column), row);
            let target_address = format!(
                "{}{}",
                column_letters(target_col + column - min_col),
                target_row + row - min_row
            );
            let mut planned_value = None;
            let mut planned_formula = None;
            let mut planned_comment = None;
            for operation in preceding_operations {
                match operation {
                    EditOperation::SetCellValue { sheet, cell, value }
                        if sheet == source_sheet_name
                            && normalize_address(cell) == source_address =>
                    {
                        planned_value = Some(value.clone());
                        planned_formula = Some(None);
                    }
                    EditOperation::SetFormulaText {
                        sheet,
                        cell,
                        formula,
                    } if sheet == source_sheet_name
                        && normalize_address(cell) == source_address =>
                    {
                        planned_value = Some(crate::CellValue::Blank);
                        planned_formula = Some(Some(formula.clone()));
                    }
                    EditOperation::SetComment {
                        sheet, cell, text, ..
                    } if sheet == source_sheet_name
                        && normalize_address(cell) == source_address =>
                    {
                        planned_comment = Some(text.clone());
                    }
                    _ => {}
                }
            }
            let source_formula = match &planned_formula {
                Some(formula) => formula.as_ref(),
                None => source.formulas.get(&source_address),
            };
            if copy_formulas && source_formula.is_some() {
                anyhow::ensure!(
                    target.formulas.contains_key(&target_address),
                    "copied formula is missing at {target_sheet_name}!{target_address}"
                );
            } else if copy_values {
                let actual = target.values.get(&target_address);
                let hidden_zero = hide_zero
                    && match planned_value.as_ref() {
                        Some(crate::CellValue::Decimal(number)) => {
                            number.parse::<f64>().is_ok_and(|n| n == 0.0)
                        }
                        Some(_) => false,
                        None => source.values.get(&source_address).is_some_and(|value| {
                            matches!(
                                value.get("type").and_then(serde_json::Value::as_str),
                                Some("number" | "integer")
                            ) && value.get("value").and_then(serde_json::Value::as_f64) == Some(0.0)
                        }),
                    };
                if hidden_zero {
                    anyhow::ensure!(
                        actual.is_none() && !target.formulas.contains_key(&target_address),
                        "hidden numeric zero must be blank at {target_sheet_name}!{target_address}"
                    );
                } else if let Some(expected) = planned_value {
                    validate_planned_copy_value(&expected, actual).with_context(|| {
                        format!("copied cell value/type mismatch at {target_sheet_name}!{target_address}")
                    })?;
                } else {
                    let expected = source.values.get(&source_address);
                    anyhow::ensure!(
                        match (expected, actual) {
                            (None, None) => true,
                            (Some(expected), Some(actual)) =>
                                json_value_equal(expected, Some(actual))
                                    || (ignore_date_format
                                        && numeric_value_ignoring_date_format(expected, actual)),
                            _ => false,
                        },
                        "copied cell value/type mismatch at {target_sheet_name}!{target_address}"
                    );
                }
            }
            if copy_comments {
                let expected = match &planned_comment {
                    Some(comment) => comment.as_deref(),
                    None => source.comments.get(&source_address).map(String::as_str),
                };
                let actual = target.comments.get(&target_address);
                anyhow::ensure!(
                    expected == actual.map(String::as_str),
                    "copied comment mismatch at {target_sheet_name}!{target_address}"
                );
            }
        }
    }
    Ok(())
}

fn validate_planned_copy_value(
    expected: &crate::CellValue,
    actual: Option<&serde_json::Value>,
) -> Result<()> {
    use crate::CellValue;
    match expected {
        CellValue::Blank => anyhow::ensure!(actual.is_none(), "expected blank copied cell"),
        CellValue::Text(value) => anyhow::ensure!(
            actual
                .and_then(|value| value.get("value"))
                .and_then(serde_json::Value::as_str)
                == Some(value),
            "copied text value mismatch"
        ),
        CellValue::Boolean(value) => anyhow::ensure!(
            actual
                .and_then(|value| value.get("value"))
                .and_then(serde_json::Value::as_bool)
                == Some(*value),
            "copied boolean value mismatch"
        ),
        CellValue::Error(value) => anyhow::ensure!(
            actual
                .and_then(|value| value.get("value"))
                .and_then(serde_json::Value::as_str)
                == Some(value),
            "copied error value mismatch"
        ),
        CellValue::Decimal(value) | CellValue::DateTime { serial: value, .. } => {
            let expected = value.parse::<f64>().context("parse copied numeric value")?;
            let actual = actual
                .and_then(|value| value.get("value"))
                .and_then(serde_json::Value::as_f64)
                .context("copied numeric value is missing")?;
            let scale = expected.abs().max(actual.abs()).max(1.0);
            anyhow::ensure!(
                (expected - actual).abs() <= scale * 1e-15,
                "copied numeric value mismatch"
            );
        }
    }
    Ok(())
}

fn validate_value(expected: &crate::CellValue, actual: Option<&serde_json::Value>) -> Result<()> {
    use crate::CellValue;
    match expected {
        CellValue::Blank => anyhow::ensure!(actual.is_none(), "expected blank cell"),
        CellValue::Text(value) => anyhow::ensure!(
            actual
                .and_then(|v| v.get("value"))
                .and_then(serde_json::Value::as_str)
                == Some(value),
            "text value mismatch"
        ),
        CellValue::Boolean(value) => anyhow::ensure!(
            actual
                .and_then(|v| v.get("value"))
                .and_then(serde_json::Value::as_bool)
                == Some(*value),
            "boolean value mismatch"
        ),
        CellValue::Error(value) => anyhow::ensure!(
            actual
                .and_then(|v| v.get("value"))
                .and_then(serde_json::Value::as_str)
                == Some(value),
            "error value mismatch"
        ),
        CellValue::Decimal(value) | CellValue::DateTime { serial: value, .. } => {
            let expected = value
                .parse::<f64>()
                .context("parse expected numeric cell")?;
            let actual = actual
                .and_then(|v| v.get("value"))
                .and_then(serde_json::Value::as_f64)
                .with_context(|| "numeric cell missing or has another type")?;
            let scale = expected.abs().max(actual.abs()).max(1.0);
            anyhow::ensure!(
                (expected - actual).abs() <= scale * 1e-15,
                "numeric cell differs beyond 1e-15 relative tolerance"
            );
        }
    }
    Ok(())
}

/// The merge range covering a non-anchor cell, if any.
fn non_anchor_merge_containing(sheet: &SheetDump, address: &str) -> Option<String> {
    let (row, column) = parse_cell(address).ok()?;
    sheet
        .merges
        .iter()
        .find(|merge| {
            let Ok((start_row, start_column, end_row, end_column)) = parse_range(merge) else {
                return false;
            };
            row >= start_row
                && row <= end_row
                && column >= start_column
                && column <= end_column
                && (row != start_row || column != start_column)
        })
        .cloned()
}

/// Baseline-equivalence exemption for merged non-anchor payloads: on a
/// worksheet with an explicit `MergedNonAnchorPayloads` allowance, a source
/// cell hidden under a merged range whose range string is unchanged may
/// surface as empty after the openpyxl rewrite, matching the legacy Python
/// baseline. The strict whole-sheet merge comparison stays in
/// `validate_preserved_merges`; this only exempts the emptied payload cells.
fn merged_non_anchor_payload_loss_exempt(
    plan: &ExcelEditPlan,
    source_sheet: &SheetDump,
    output_sheet: &SheetDump,
    address: &str,
) -> bool {
    plan.drop_allowed
        .get(&source_sheet.name)
        .is_some_and(|allowed| allowed.contains(&PreservationRequirement::MergedNonAnchorPayloads))
        && non_anchor_merge_containing(source_sheet, address)
            .is_some_and(|range| output_sheet.merges.contains(&range))
}

/// A present empty string cache is a valid formula result; a missing <v> is
/// not proof of an empty result. No formula evaluation or string inference.
pub fn read_explicit_empty_formula_results(path: &Path) -> Result<BTreeSet<(String, String)>> {
    let mut result = BTreeSet::new();
    let mut zip = zip::ZipArchive::new(File::open(path)?)?;
    for (sheet, part) in worksheet_parts_by_name(path)? {
        let xml = read_zip_part(&mut zip, &part)?;
        let doc = roxmltree::Document::parse(&xml)?;
        for cell in doc.descendants().filter(|n| {
            n.has_tag_name((SPREADSHEET_MAIN_NS, "c")) && n.attribute("t") == Some("str")
        }) {
            let formula = cell
                .children()
                .any(|n| n.has_tag_name((SPREADSHEET_MAIN_NS, "f")));
            let cache = cell
                .children()
                .find(|n| n.has_tag_name((SPREADSHEET_MAIN_NS, "v")));
            if formula
                && cache.is_some_and(|v| {
                    v.text().is_none_or(str::is_empty) && !v.children().any(|c| c.is_element())
                })
            {
                let address = cell
                    .attribute("r")
                    .context("formula cell address missing")?;
                parse_cell(address)?;
                result.insert((sheet.clone(), normalize_address(address)));
            }
        }
    }
    Ok(result)
}

/// Array followers contain derived results even though only their anchor has
/// an <f> element. Keep finite ranges, never expand a potentially huge grid.
#[derive(Default, Eq, PartialEq)]
pub struct ArrayFormulaResults {
    ranges: BTreeMap<String, Vec<(u32, u32, u32, u32)>>,
}

impl ArrayFormulaResults {
    pub fn from_references(by_sheet: BTreeMap<String, Vec<String>>) -> Result<Self> {
        let mut ranges = BTreeMap::new();
        for (sheet, references) in by_sheet {
            let mut sheet_ranges = references
                .iter()
                .map(|reference| parse_range(reference))
                .collect::<Result<Vec<_>>>()?;
            sheet_ranges.sort_unstable();
            ranges.insert(sheet, sheet_ranges);
        }
        Ok(Self { ranges })
    }

    pub fn read(path: &Path) -> Result<Self> {
        Self::read_matching(path, |_| true)
    }

    pub fn read_sheets(path: &Path, sheets: &BTreeSet<&str>) -> Result<Self> {
        Self::read_matching(path, |name| sheets.contains(name))
    }

    fn read_matching(path: &Path, matches: impl Fn(&str) -> bool) -> Result<Self> {
        let mut result = Self::default();
        let mut zip = zip::ZipArchive::new(File::open(path)?)?;
        for (sheet, part) in worksheet_parts_by_name(path)? {
            if !matches(&sheet) {
                continue;
            }
            let xml = read_zip_part(&mut zip, &part)?;
            let document = roxmltree::Document::parse(&xml)?;
            for formula in document.descendants().filter(|n| {
                n.has_tag_name((SPREADSHEET_MAIN_NS, "f")) && n.attribute("t") == Some("array")
            }) {
                let reference = formula
                    .attribute("ref")
                    .context("array formula result range missing")?;
                let range = parse_range(reference)?;
                let anchor = formula
                    .parent_element()
                    .and_then(|cell| cell.attribute("r"))
                    .context("array formula anchor missing")?;
                anyhow::ensure!(
                    parse_cell(anchor)? == (range.0, range.1),
                    "array formula anchor differs from result range"
                );
                result.ranges.entry(sheet.clone()).or_default().push(range);
            }
        }
        for ranges in result.ranges.values_mut() {
            ranges.sort_unstable();
        }
        Ok(result)
    }

    pub fn contains(&self, sheet: &str, address: &str) -> Result<bool> {
        let Some(ranges) = self.ranges.get(sheet) else {
            return Ok(false);
        };
        let (row, col) = parse_cell(address)?;
        Ok(ranges
            .iter()
            .any(|&(r1, c1, r2, c2)| row >= r1 && row <= r2 && col >= c1 && col <= c2))
    }
}

#[cfg(test)]
fn validate_preserved_values(
    source: &[SheetDump],
    output: &[SheetDump],
    plan: &ExcelEditPlan,
) -> Result<()> {
    validate_preserved_values_with_array_results(
        source,
        output,
        plan,
        &ArrayFormulaResults::default(),
    )
}

fn validate_preserved_values_with_array_results(
    source: &[SheetDump],
    output: &[SheetDump],
    plan: &ExcelEditPlan,
    array_results: &ArrayFormulaResults,
) -> Result<()> {
    if !plan
        .preserve
        .contains(&PreservationRequirement::CellValuesAndTypes)
    {
        return Ok(());
    }
    let append_only = is_append_only(plan, source)?;
    let has_value_writes = plan.operations.iter().any(writes_cell_contents);
    let renamed: BTreeMap<String, String> = plan
        .operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::RenameSheet { old_name, new_name } => {
                Some((old_name.clone(), new_name.clone()))
            }
            _ => None,
        })
        .collect();
    let deleted: BTreeSet<String> = plan
        .operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::DeleteSheet { name } => Some(name.clone()),
            _ => None,
        })
        .collect();
    for old_sheet in source {
        if deleted.contains(&old_sheet.name) {
            continue;
        }
        let output_name = renamed.get(&old_sheet.name).unwrap_or(&old_sheet.name);
        let Some(new_sheet) = output.iter().find(|sheet| &sheet.name == output_name) else {
            continue;
        };
        let row_map = plan_row_map(plan, &old_sheet.name)?;
        for (address, value) in &old_sheet.values {
            let output_address = match &row_map {
                Some(map) => match map.map_address(address)? {
                    Some(mapped) => mapped,
                    // The plan deletes the row owning this source cell.
                    None => continue,
                },
                None => address.clone(),
            };
            if !append_only
                && has_value_writes
                && cell_value_is_modified(&old_sheet.name, &output_address, &plan.operations)
            {
                continue;
            }
            // Stored formula results are caches, never literal business data.
            // Formula text is verified independently, including shared cells.
            if old_sheet.formulas.contains_key(address)
                || array_results.contains(&old_sheet.name, address)?
            {
                continue;
            }
            let actual = new_sheet.values.get(&output_address);
            if actual.is_none()
                && output_address == *address
                && merged_non_anchor_payload_loss_exempt(plan, old_sheet, new_sheet, address)
            {
                continue;
            }
            anyhow::ensure!(
                !new_sheet.formulas.contains_key(&output_address)
                    && (json_value_equal(value, actual)
                        || (!plan.preserve.contains(&PreservationRequirement::Styles)
                            && actual.is_some_and(|actual| numeric_value_ignoring_date_format(
                                value, actual
                            )))),
                "unmodified cell value changed at {}!{}: expected {:?}, got {:?}",
                old_sheet.name,
                address,
                value,
                actual
            );
        }
    }
    Ok(())
}

#[cfg(test)]
fn validate_preserved_formulas(
    source: &[SheetDump],
    output: &[SheetDump],
    plan: &ExcelEditPlan,
) -> Result<()> {
    let names = output
        .iter()
        .map(|sheet| sheet.name.as_str())
        .collect::<Vec<_>>();
    validate_preserved_formulas_with_roster(source, output, plan, &names)
}

fn validate_preserved_formulas_with_roster(
    source: &[SheetDump],
    output: &[SheetDump],
    plan: &ExcelEditPlan,
    names: &[&str],
) -> Result<()> {
    if !plan
        .preserve
        .contains(&PreservationRequirement::FormulaText)
    {
        return Ok(());
    }
    let append_only = is_append_only(plan, source)?;
    let has_value_writes = plan.operations.iter().any(writes_cell_contents);
    let (renamed, deleted) = sheet_name_changes(&plan.operations);
    for old_sheet in source {
        if deleted.contains(&old_sheet.name) {
            continue;
        }
        let output_name = renamed.get(&old_sheet.name).unwrap_or(&old_sheet.name);
        let Some(new_sheet) = output.iter().find(|sheet| &sheet.name == output_name) else {
            continue;
        };
        let row_map = plan_row_map(plan, &old_sheet.name)?;
        for (address, formula) in &old_sheet.formulas {
            let output_address = match &row_map {
                Some(map) => match map.map_address(address)? {
                    Some(mapped) => mapped,
                    // The plan deletes the row owning this source formula.
                    None => continue,
                },
                None => address.clone(),
            };
            if output_address != *address {
                // Row insertion/deletion rewrites the references inside
                // shifted formulas; the engine-neutral validator cannot
                // recompute that rewrite, so shifted formulas are not
                // text-compared here. They stay covered by the engine's own
                // formula adjustment plus the requesting side's readback.
                continue;
            }
            if !append_only
                && has_value_writes
                && cell_formula_is_modified(&old_sheet.name, &output_address, &plan.operations)
            {
                continue;
            }
            if !new_sheet.formulas.contains_key(&output_address)
                && output_address == *address
                && merged_non_anchor_payload_loss_exempt(plan, old_sheet, new_sheet, address)
            {
                continue;
            }
            let expected_formula = if append_only {
                formula.clone()
            } else {
                let adjusted = crate::umya_backend::expected_formula_after_row_deletions(
                    &old_sheet.name,
                    formula,
                    &plan.operations,
                )?;
                rewrite_formula_sheet_references(&adjusted, &renamed)
            };
            anyhow::ensure!(
                new_sheet
                    .formulas
                    .get(&output_address)
                    .is_some_and(|actual| {
                        excel_reader::canonicalize_formula_for_same_format(actual, names)
                            == excel_reader::canonicalize_formula_for_same_format(
                                &expected_formula,
                                names,
                            )
                    }),
                "unmodified formula changed at {}!{}",
                old_sheet.name,
                address
            );
        }
    }
    Ok(())
}

fn validate_preserved_comments(
    source: &[SheetDump],
    output: &[SheetDump],
    plan: &ExcelEditPlan,
) -> Result<()> {
    if !plan
        .preserve
        .contains(&PreservationRequirement::CommentsAndPositions)
    {
        return Ok(());
    }
    let (renamed, deleted) = sheet_name_changes(&plan.operations);
    for old_sheet in source {
        if deleted.contains(&old_sheet.name) {
            continue;
        }
        let output_name = renamed.get(&old_sheet.name).unwrap_or(&old_sheet.name);
        let Some(new_sheet) = output.iter().find(|sheet| &sheet.name == output_name) else {
            continue;
        };
        let row_map = plan_row_map(plan, &old_sheet.name)?;
        for (address, text) in &old_sheet.comments {
            let output_address = match &row_map {
                Some(map) => match map.map_address(address)? {
                    Some(mapped) => mapped,
                    // The plan deletes the row owning this source comment.
                    None => continue,
                },
                None => address.clone(),
            };
            if cell_comment_is_modified(&old_sheet.name, &output_address, &plan.operations) {
                continue;
            }
            anyhow::ensure!(
                new_sheet.comments.get(&output_address) == Some(text),
                "unmodified comment moved or changed at {}!{}",
                old_sheet.name,
                address
            );
        }
    }
    Ok(())
}

fn validate_preserved_merges(
    source: &[SheetDump],
    output: &[SheetDump],
    plan: &ExcelEditPlan,
    imports: &BTreeMap<&Path, WorkbookDump>,
) -> Result<()> {
    if !plan
        .preserve
        .contains(&PreservationRequirement::MergedRanges)
    {
        return Ok(());
    }
    let (renamed, deleted) = sheet_name_changes(&plan.operations);
    let mut expected: BTreeMap<String, BTreeSet<String>> = BTreeMap::new();
    for old_sheet in source {
        if deleted.contains(&old_sheet.name) {
            continue;
        }
        let output_name = renamed.get(&old_sheet.name).unwrap_or(&old_sheet.name);
        let row_map = plan_row_map(plan, &old_sheet.name)?;
        let mut preserved_ranges = BTreeSet::new();
        for range in &old_sheet.merges {
            let normalized = normalize_range(range);
            let expected_range = match &row_map {
                Some(map) => map_range_rows(&normalized, map)?,
                None => Some(normalized),
            };
            if let Some(expected_range) = expected_range {
                preserved_ranges.insert(expected_range);
            }
        }
        expected.insert(output_name.clone(), preserved_ranges);
    }
    for operation in &plan.operations {
        match operation {
            EditOperation::CreateSheet { name } => {
                expected.entry(name.clone()).or_default();
            }
            EditOperation::CreateSheetAt { name, .. } => {
                expected.entry(name.clone()).or_default();
            }
            _ => {}
        }
    }
    for operation in &plan.operations {
        let EditOperation::ImportRange {
            source_workbook,
            source_sheet,
            source_range,
            target_sheet,
            target_start,
            copy_merges: true,
            ..
        } = operation
        else {
            continue;
        };
        let imported = imports
            .get(source_workbook.as_path())
            .context("ImportRange source was not read for merge validation")?;
        let imported_sheet = imported
            .sheets
            .iter()
            .find(|sheet| sheet.name == *source_sheet)
            .with_context(|| format!("ImportRange source sheet {source_sheet:?} missing"))?;
        let (min_row, min_col, max_row, max_col) = parse_range(source_range)?;
        let (target_row, target_col) = parse_cell(target_start)?;
        let target_merges = expected.entry(target_sheet.clone()).or_default();
        for merge in &imported_sheet.merges {
            let (first_row, first_col, last_row, last_col) = parse_range(merge)?;
            let intersects = first_row <= max_row
                && last_row >= min_row
                && first_col <= max_col
                && last_col >= min_col;
            if !intersects {
                continue;
            }
            anyhow::ensure!(
                first_row >= min_row
                    && last_row <= max_row
                    && first_col >= min_col
                    && last_col <= max_col,
                "ImportRange cuts through merged range {merge:?}"
            );
            let row_offset = target_row as i64 - min_row as i64;
            let column_offset = target_col as i64 - min_col as i64;
            let translated = format!(
                "{}{}:{}{}",
                column_letters((first_col as i64 + column_offset) as u32),
                (first_row as i64 + row_offset),
                column_letters((last_col as i64 + column_offset) as u32),
                (last_row as i64 + row_offset),
            );
            target_merges.insert(normalize_range(&translated));
        }
    }
    for sheet in output {
        let actual: BTreeSet<_> = sheet
            .merges
            .iter()
            .map(|range| normalize_range(range))
            .collect();
        let expected_ranges = expected.get(&sheet.name).cloned().unwrap_or_default();
        anyhow::ensure!(
            expected_ranges == actual,
            "merged ranges changed on sheet {:?}: expected {:?}, got {:?}",
            sheet.name,
            expected_ranges,
            actual
        );
    }
    Ok(())
}

fn map_range_rows(range: &str, row_map: &PlanRowMap) -> Result<Option<String>> {
    let (min_row, min_column, max_row, max_column) = parse_range(range)?;
    let mut mapped_rows = (min_row..=max_row).filter_map(|row| row_map.output_row(row));
    let Some(first_row) = mapped_rows.next() else {
        return Ok(None);
    };
    let (first_row, last_row) = mapped_rows.fold((first_row, first_row), |(min, max), row| {
        (min.min(row), max.max(row))
    });
    Ok(Some(format!(
        "{}{}:{}{}",
        column_letters(min_column),
        first_row,
        column_letters(max_column),
        last_row
    )))
}

fn sheet_name_changes(
    operations: &[EditOperation],
) -> (BTreeMap<String, String>, BTreeSet<String>) {
    let renamed = operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::RenameSheet { old_name, new_name } => {
                Some((old_name.clone(), new_name.clone()))
            }
            _ => None,
        })
        .collect();
    let deleted = operations
        .iter()
        .filter_map(|operation| match operation {
            EditOperation::DeleteSheet { name } => Some(name.clone()),
            _ => None,
        })
        .collect();
    (renamed, deleted)
}

fn rewrite_defined_name_sheet_references(
    defined_name: &mut CanonicalDefinedName,
    source_scope: Option<&str>,
    operations: &[EditOperation],
    adjust_print_areas_for_row_deletions: bool,
) -> Result<bool> {
    let (renames, _) = sheet_name_changes(operations);
    if let Some(text) = defined_name.element.text.as_mut() {
        let name = defined_name
            .element
            .attributes
            .iter()
            .find_map(|(namespace, attribute, value)| {
                (namespace.is_empty() && attribute == "name").then_some(value.as_str())
            })
            .unwrap_or("unnamed");
        let Some(expected_address) = (if !adjust_print_areas_for_row_deletions
            && name.eq_ignore_ascii_case("_xlnm.Print_Area")
        {
            Some(text.clone())
        } else {
            crate::umya_backend::expected_defined_name_address_after_row_deletions(
                name,
                text,
                source_scope,
                operations,
            )?
        }) else {
            return Ok(false);
        };
        *text = rewrite_formula_sheet_references(&expected_address, &renames);
    }
    Ok(true)
}

/// Match the direct worksheet-reference rewrite used by the Openpyxl Worker.
/// Formula string literals are kept byte-for-byte because text such as
/// `"OldSheet!A1"` is data, while a token ending in `!` is a live reference.
fn rewrite_formula_sheet_references(formula: &str, renames: &BTreeMap<String, String>) -> String {
    if renames.is_empty() {
        return formula.to_owned();
    }
    let characters: Vec<char> = formula.chars().collect();
    let mut output = String::with_capacity(formula.len());
    let mut outside = String::new();
    let mut index = 0;
    while index < characters.len() {
        if characters[index] != '"' {
            outside.push(characters[index]);
            index += 1;
            continue;
        }
        output.push_str(&rewrite_formula_reference_tokens(&outside, renames));
        outside.clear();
        output.push('"');
        index += 1;
        while index < characters.len() {
            let character = characters[index];
            output.push(character);
            index += 1;
            if character == '"' {
                if index < characters.len() && characters[index] == '"' {
                    output.push('"');
                    index += 1;
                } else {
                    break;
                }
            }
        }
    }
    output.push_str(&rewrite_formula_reference_tokens(&outside, renames));
    output
}

fn rewrite_formula_reference_tokens(formula: &str, renames: &BTreeMap<String, String>) -> String {
    let characters: Vec<char> = formula.chars().collect();
    let mut output = String::with_capacity(formula.len());
    let mut segment_start = 0;
    for index in 0..characters.len() {
        if characters[index] != '!' {
            continue;
        }
        let prefix = &characters[segment_start..index];
        output.push_str(&rewrite_sheet_reference_prefix(prefix, renames));
        output.push('!');
        segment_start = index + 1;
    }
    output.extend(characters[segment_start..].iter());
    output
}

fn rewrite_sheet_reference_prefix(prefix: &[char], renames: &BTreeMap<String, String>) -> String {
    if prefix.last() == Some(&'\'') {
        let mut cursor = prefix.len().saturating_sub(1);
        while cursor > 0 {
            if prefix[cursor - 1] == '\'' {
                if cursor >= 2 && prefix[cursor - 2] == '\'' {
                    cursor -= 2;
                    continue;
                }
                let old_name: String = prefix[cursor..prefix.len() - 1]
                    .iter()
                    .collect::<String>()
                    .replace("''", "'");
                if let Some(new_name) = renamed_sheet_reference(renames, &old_name) {
                    let mut result: String = prefix[..cursor - 1].iter().collect();
                    result.push_str(&render_sheet_reference(new_name));
                    return result;
                }
                break;
            }
            cursor -= 1;
        }
        return prefix.iter().collect();
    }

    let mut start = prefix.len();
    while start > 0 && is_bare_sheet_character(prefix[start - 1]) {
        start -= 1;
    }
    if start == prefix.len() || (start > 0 && prefix[start - 1] == ']') {
        return prefix.iter().collect();
    }
    let old_name: String = prefix[start..].iter().collect();
    let Some(new_name) = renamed_sheet_reference(renames, &old_name) else {
        return prefix.iter().collect();
    };
    let mut result: String = prefix[..start].iter().collect();
    result.push_str(&render_sheet_reference(new_name));
    result
}

fn renamed_sheet_reference<'a>(
    renames: &'a BTreeMap<String, String>,
    old_name: &str,
) -> Option<&'a str> {
    let folded = old_name.to_lowercase();
    renames
        .iter()
        .find(|(name, _)| name.to_lowercase() == folded)
        .map(|(_, new_name)| new_name.as_str())
}

fn is_bare_sheet_character(character: char) -> bool {
    character.is_alphanumeric() || character == '_' || character == '.'
}

fn render_sheet_reference(name: &str) -> String {
    let needs_quotes = name.is_empty()
        || name
            .chars()
            .next()
            .is_some_and(|character| character.is_ascii_digit())
        || name
            .chars()
            .any(|character| character.is_whitespace() || ":\\/?*[]'".contains(character));
    if needs_quotes {
        format!("'{}'", name.replace('\'', "''"))
    } else {
        name.to_owned()
    }
}

fn normalize_range(value: &str) -> String {
    value.replace('$', "").to_ascii_uppercase()
}

fn column_letters(mut column: u32) -> String {
    let mut result = String::new();
    while column > 0 {
        let remainder = ((column - 1) % 26) as u8;
        result.push((b'A' + remainder) as char);
        column = (column - 1) / 26;
    }
    result.chars().rev().collect()
}

fn writes_cell_contents(operation: &EditOperation) -> bool {
    match operation {
        EditOperation::SetCellValue { .. } | EditOperation::SetFormulaText { .. } => true,
        EditOperation::CopyRange {
            copy_values,
            copy_formulas,
            ..
        }
        | EditOperation::ImportRange {
            copy_values,
            copy_formulas,
            ..
        } => *copy_values || *copy_formulas,
        _ => false,
    }
}

fn cell_value_is_modified(sheet: &str, address: &str, operations: &[EditOperation]) -> bool {
    operations.iter().any(|operation| match operation {
        EditOperation::SetCellValue {
            sheet: target_sheet,
            cell,
            ..
        }
        | EditOperation::SetFormulaText {
            sheet: target_sheet,
            cell,
            ..
        } => target_sheet == sheet && normalize_address(cell) == address,
        EditOperation::CopyRange {
            target_sheet,
            target_start,
            source_range,
            copy_values,
            copy_formulas,
            ..
        }
        | EditOperation::ImportRange {
            target_sheet,
            target_start,
            source_range,
            copy_values,
            copy_formulas,
            ..
        } => {
            (*copy_values || *copy_formulas)
                && target_sheet == sheet
                && address_in_copied_range(address, target_start, source_range)
        }
        _ => false,
    })
}

fn cell_formula_is_modified(sheet: &str, address: &str, operations: &[EditOperation]) -> bool {
    operations.iter().any(|operation| match operation {
        EditOperation::SetCellValue {
            sheet: target_sheet,
            cell,
            ..
        }
        | EditOperation::SetFormulaText {
            sheet: target_sheet,
            cell,
            ..
        } => target_sheet == sheet && normalize_address(cell) == address,
        EditOperation::CopyRange {
            target_sheet,
            target_start,
            source_range,
            copy_values,
            copy_formulas,
            ..
        }
        | EditOperation::ImportRange {
            target_sheet,
            target_start,
            source_range,
            copy_values,
            copy_formulas,
            ..
        } => {
            (*copy_values || *copy_formulas)
                && target_sheet == sheet
                && address_in_copied_range(address, target_start, source_range)
        }
        _ => false,
    })
}

fn cell_comment_is_modified(sheet: &str, address: &str, operations: &[EditOperation]) -> bool {
    operations.iter().any(|operation| match operation {
        EditOperation::SetComment {
            sheet: target_sheet,
            cell,
            ..
        } => target_sheet == sheet && normalize_address(cell) == address,
        EditOperation::CopyRange {
            target_sheet,
            target_start,
            source_range,
            copy_comments,
            ..
        }
        | EditOperation::ImportRange {
            target_sheet,
            target_start,
            source_range,
            copy_comments,
            ..
        } => {
            *copy_comments
                && target_sheet == sheet
                && address_in_copied_range(address, target_start, source_range)
        }
        _ => false,
    })
}

fn address_in_copied_range(address: &str, target_start: &str, source_range: &str) -> bool {
    let Ok((row, column)) = parse_cell(address) else {
        return false;
    };
    let Ok((start_row, start_column)) = parse_cell(target_start) else {
        return false;
    };
    let Ok((source_start_row, source_start_column, source_end_row, source_end_column)) =
        parse_range(source_range)
    else {
        return false;
    };
    row >= start_row
        && row <= start_row + source_end_row - source_start_row
        && column >= start_column
        && column <= start_column + source_end_column - source_start_column
}

fn json_value_equal(expected: &serde_json::Value, actual: Option<&serde_json::Value>) -> bool {
    let Some(actual) = actual else {
        return false;
    };
    let expected_type = expected.get("type").and_then(serde_json::Value::as_str);
    let actual_type = actual.get("type").and_then(serde_json::Value::as_str);
    if expected_type != actual_type {
        return false;
    }
    let (Some(left), Some(right)) = (expected.get("value"), actual.get("value")) else {
        return false;
    };
    match (left.as_f64(), right.as_f64()) {
        (Some(left), Some(right)) => {
            (left - right).abs() <= left.abs().max(right.abs()).max(1.0) * 1e-15
        }
        _ => left == right,
    }
}

// A date number format changes the reader's label, not the stored Excel
// serial. Text "0", booleans, blanks and other types stay distinct.
fn numeric_value_ignoring_date_format(a: &serde_json::Value, b: &serde_json::Value) -> bool {
    let numeric = |v: &serde_json::Value| {
        matches!(
            v["type"].as_str(),
            Some("number" | "integer" | "datetime_serial")
        )
    };
    numeric(a)
        && numeric(b)
        && a["value"]
            .as_f64()
            .zip(b["value"].as_f64())
            .is_some_and(|(a, b)| a == b)
}

fn normalize_address(address: &str) -> String {
    address.replace('$', "").to_ascii_uppercase()
}

fn parse_cell(value: &str) -> Result<(u32, u32)> {
    let mut column = 0u32;
    let mut row = 0u32;
    let mut digits = false;
    for character in value.trim().trim_start_matches('$').chars() {
        if character == '$' {
            continue;
        }
        if character.is_ascii_alphabetic() && !digits {
            column = column
                .checked_mul(26)
                .and_then(|v| v.checked_add(character.to_ascii_uppercase() as u32 - 'A' as u32 + 1))
                .context("column overflow")?;
        } else if character.is_ascii_digit() {
            digits = true;
            row = row
                .checked_mul(10)
                .and_then(|v| v.checked_add(character as u32 - '0' as u32))
                .context("row overflow")?;
        } else {
            bail!("invalid A1 coordinate {value:?}");
        }
    }
    anyhow::ensure!(row > 0 && column > 0, "invalid A1 coordinate {value:?}");
    Ok((row, column))
}

fn parse_range(value: &str) -> Result<(u32, u32, u32, u32)> {
    let (start, end) = value.split_once(':').unwrap_or((value, value));
    let (start_row, start_column) = parse_cell(start)?;
    let (end_row, end_column) = parse_cell(end)?;
    Ok((start_row, start_column, end_row, end_column))
}

#[derive(Deserialize)]
struct WorkerResponse {
    schema_version: u32,
    request_id: Option<String>,
    status: String,
    operation_count: Option<usize>,
    input_sha256_before: Option<String>,
    input_sha256_after: Option<String>,
    output_sha256: Option<String>,
    error: Option<WorkerResponseError>,
    #[serde(default)]
    diagnostics: serde_json::Value,
}

#[derive(Deserialize)]
struct WorkerResponseError {
    kind: String,
    message: String,
}

struct ScratchFile(PathBuf);

impl ScratchFile {
    fn create(parent: &Path, purpose: &str) -> Result<Self> {
        for _ in 0..128 {
            let sequence = SCRATCH_SEQUENCE.fetch_add(1, Ordering::Relaxed);
            let path = parent.join(format!(
                ".openpyxl-{}-{sequence}-{purpose}.tmp",
                std::process::id()
            ));
            match OpenOptions::new().write(true).create_new(true).open(&path) {
                Ok(_) => return Ok(Self(path)),
                Err(error) if error.kind() == std::io::ErrorKind::AlreadyExists => continue,
                Err(error) => return Err(error).with_context(|| format!("reserve {purpose}")),
            }
        }
        bail!("could not reserve a unique {purpose} path")
    }
    fn path(&self) -> &Path {
        &self.0
    }
}

impl Drop for ScratchFile {
    fn drop(&mut self) {
        let _ = fs::remove_file(&self.0);
    }
}

/// 有界读取诊断文本：保留开头与结尾各 keep_bytes，超出时插入 TRUNCATED 标记
/// （读取阶段即控制内存占用，不整读大文件）。非 UTF-8 字节按 lossy 处理。
fn read_diagnostic_bounded(path: &Path, keep_bytes: usize) -> String {
    let Ok(metadata) = fs::metadata(path) else {
        return String::new();
    };
    let size = metadata.len();
    if size == 0 {
        return String::new();
    }
    let truncated = size > 2 * keep_bytes as u64;
    let mut bytes = if !truncated {
        fs::read(path).unwrap_or_default()
    } else {
        let mut head = Vec::with_capacity(keep_bytes);
        if let Ok(mut file) = File::open(path) {
            let _ = Read::take(&mut file, keep_bytes as u64).read_to_end(&mut head);
        }
        let mut tail = Vec::with_capacity(keep_bytes);
        if let Ok(mut file) = File::open(path) {
            if file
                .seek(std::io::SeekFrom::End(-(keep_bytes as i64)))
                .is_ok()
            {
                let _ = file.read_to_end(&mut tail);
            }
        }
        let mut bytes = head;
        bytes.extend_from_slice(
            format!("\n...[TRUNCATED：stderr 共 {size} 字节，仅保留首尾各 {keep_bytes} 字节]...\n")
                .as_bytes(),
        );
        bytes.extend_from_slice(&tail);
        bytes
    };
    String::from_utf8_lossy(&bytes).into_owned()
}

/// 单个日志流是否超过容量上限；超过时返回流名称供错误信息引用。
fn stream_over_cap(path: &Path, label: &str) -> Option<&'static str> {
    let over = fs::metadata(path).map_or(false, |meta| meta.len() > MAX_WORKER_STREAM_BYTES);
    if over {
        // 静态化标签：只有 stdout/stderr 两个调用点。
        Some(if label == "stdout" {
            "stdout"
        } else {
            "stderr"
        })
    } else {
        None
    }
}

/// 终止整棵受控进程树并回收直接子进程；返回人类可读的清理结果。
fn terminate_and_reap(worker: &mut WorkerProcess) -> String {
    let terminate = worker.terminate_tree();
    let reaped = worker.wait();
    match (terminate, reaped) {
        (Ok(()), Ok(status)) => format!("进程树已终止并回收（退出码 {:?}）", status.code()),
        (Ok(()), Err(error)) => format!("进程树已终止，但回收失败：{error}"),
        (Err(error), Ok(status)) => {
            format!(
                "进程树终止失败：{error}（已回收，退出码 {:?}）",
                status.code()
            )
        }
        (Err(terminate_error), Err(reap_error)) => {
            format!("进程树终止失败：{terminate_error}；回收失败：{reap_error}")
        }
    }
}

/// 开发者诊断行：覆盖 run_id、运行时与 worker 路径、协议版本、退出码、
/// 超时与耗时。不包含业务工作簿的单元格内容。
fn worker_run_diagnostics(
    config: &OpenpyxlWorkerConfig,
    run_id: &str,
    exit_code: Option<i32>,
    timed_out: bool,
    elapsed: Duration,
) -> String {
    format!(
        "诊断：run_id={run_id}；Python={}; worker={}；协议版本={}；退出码={exit_code:?}；\
         超时={}; 耗时={} ms",
        config.python_executable.display(),
        config.worker_script.display(),
        OpenpyxlWorkerConfig::PROTOCOL_VERSION,
        if timed_out { "是" } else { "否" },
        elapsed.as_millis(),
    )
}

/// 把 worker 错误类型映射为用户可读的类别与修复建议（不含业务单元格内容）。
fn worker_failure_context(kind: &str) -> (&'static str, &'static str) {
    match kind {
        "worker_unavailable" => ("运行环境不完整", "请重新安装包含 openpyxl 运行时的发行包"),
        "unsupported_format"
        | "unsupported_operation"
        | "unsupported_workbook_structure"
        | "unsupported_import_source"
        | "unsupported_formula_kind"
        | "unsupported_whitespace_semantics"
        | "partial_merge_copy"
        | "formula_cache_not_preserved"
        | "unknown_package_parts" => ("当前引擎不支持该修改", "请改用其他引擎或调整修改内容"),
        "invalid_request" | "invalid_operation" | "invalid_range" | "invalid_paths"
        | "invalid_output" | "invalid_xml" => ("修改计划无效", "请检查输入与修改内容后重试"),
        "workbook_open_failed" | "invalid_workbook" => {
            ("工作簿打开失败", "请确认文件未损坏且未被其他程序独占")
        }
        "operation_failed" => ("操作执行失败", "请查看运行日志定位失败步骤"),
        "save_failed" | "source_changed" | "output_reopen_failed" | "style_table_corrupted" => (
            "保存或校验失败",
            "输出未发布；请重试，若复现请携带运行日志反馈",
        ),
        "input_missing" => ("输入文件缺失", "请确认源工作簿存在"),
        "output_exists" => ("输出文件已存在", "请先清理候选输出文件"),
        _ => ("执行失败", "请查看运行日志获取详情"),
    }
}

/// 组装用户可读的失败信息：阶段（由调用方上下文体现）、类别、原因与建议。
fn worker_failure_message(kind: &str, message: &str) -> String {
    let (category, suggestion) = worker_failure_context(kind);
    format!(
        "openpyxl worker 失败（类别={category}）：{}；建议：{suggestion}",
        truncate_text(message, 1024)
    )
}

// Preserve the worker's complete originating traceback for the existing
// error chain/route diagnostics. Terminal adapters map this to a short reason.
fn worker_failure_with_diagnostics(message: String, diagnostics: &serde_json::Value) -> String {
    match diagnostics
        .get("traceback")
        .and_then(serde_json::Value::as_str)
    {
        Some(traceback) if !traceback.is_empty() => {
            format!("{message}\nWorker traceback:\n{traceback}")
        }
        _ => message,
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn local_style_scope_preserves_existing_number_format_overrides() -> Result<()> {
        let before = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="42" formatCode="0"/></numFmts><cellXfs count="1"><xf numFmtId="42"/></cellXfs></styleSheet>"#;
        let valid = before
            .replace("numFmts count=\"1\"", "numFmts count=\"2\"")
            .replace(
                "</numFmts>",
                r#"<numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>"#,
            );
        let tables = ["numFmts", "cellXfs"];
        assert!(style_tables_have_original_prefix(before, &valid, &tables)?);
        for altered in [
            valid.replace("164", "42"),
            valid.replace("164", "43"),
            valid.replace("formatCode=\"0\"", "formatCode=\"0.00\""),
        ] {
            assert!(!style_tables_have_original_prefix(
                before, &altered, &tables
            )?);
        }
        Ok(())
    }

    #[test]
    fn local_row_split_checks_edits_and_requires_unchanged_package_parts() -> Result<()> {
        let directory = exemption_test_directory("local-row-split");
        let source = directory.join("source.xlsx");
        let candidate = directory.join("candidate.xlsx");
        let write = |path: &Path, split_value, other_value, height| -> Result<()> {
            let mut workbook = rust_xlsxwriter::Workbook::new();
            let sheet = workbook.add_worksheet().set_name("Split")?;
            sheet.write_number(0, 0, split_value)?;
            sheet.set_row_height(0, height)?;
            workbook
                .add_worksheet()
                .set_name("Other")?
                .write_number(0, 0, other_value)?;
            workbook.save(path)?;
            Ok(())
        };
        write(&source, 1.0, 8.0, 15.0)?;
        let mut plan = dimension_plan(
            vec![
                EditOperation::SetCellValue {
                    sheet: "Split".to_owned(),
                    cell: "A1".to_owned(),
                    value: crate::CellValue::Decimal("2".to_owned()),
                },
                EditOperation::SetRowHeight {
                    sheet: "Split".to_owned(),
                    row_index: 1,
                    height: 18.0,
                },
            ],
            BTreeMap::new(),
        );
        plan.input = source.clone();
        plan.preserve
            .insert(PreservationRequirement::CellValuesAndTypes);
        let validator = OpenpyxlXlsxValidator;
        write(&candidate, 2.0, 8.0, 18.0)?;
        assert!(validator.try_validate_local_row_split(&plan, &candidate)?);
        write(&candidate, 3.0, 8.0, 18.0)?;
        assert!(validator
            .try_validate_local_row_split(&plan, &candidate)
            .is_err());
        write(&candidate, 2.0, 8.0, 19.0)?;
        assert!(validator
            .try_validate_local_row_split(&plan, &candidate)
            .is_err());
        write(&candidate, 2.0, 9.0, 18.0)?;
        assert!(!validator.try_validate_local_row_split(&plan, &candidate)?);
        assert!(validator
            .validate_sanitized_aspose(&plan, &candidate)
            .is_err());
        fs::remove_file(source)?;
        fs::remove_file(candidate)?;
        fs::remove_dir(directory)?;
        Ok(())
    }

    #[test]
    fn formula_caches_are_not_literal_values_even_without_cell_writes() -> Result<()> {
        let mut original = sheet_dump("Sheet1", &[]);
        original.values.insert(
            "A1".into(),
            serde_json::json!({"type":"number","value":0.0}),
        );
        original.values.insert(
            "B1".into(),
            serde_json::json!({"type":"number","value":3.0}),
        );
        original.values.insert(
            "B2".into(),
            serde_json::json!({"type":"number","value":4.0}),
        );
        original.formulas.insert("B1".into(), "A1+3".into());
        original.formulas.insert("B2".into(), "A2+3".into());
        let mut saved = sheet_dump("Sheet1", &[]);
        saved.values = original.values.clone();
        saved.formulas = original.formulas.clone();
        saved.values.remove("B1");
        saved.values.insert(
            "B2".into(),
            serde_json::json!({"type":"error","value":"#VALUE!"}),
        );
        let mut plan = dimension_plan(vec![], BTreeMap::new());
        plan.preserve = [
            PreservationRequirement::CellValuesAndTypes,
            PreservationRequirement::FormulaText,
        ]
        .into_iter()
        .collect();
        validate_preserved_values(
            std::slice::from_ref(&original),
            std::slice::from_ref(&saved),
            &plan,
        )?;
        validate_preserved_formulas(
            std::slice::from_ref(&original),
            std::slice::from_ref(&saved),
            &plan,
        )?;
        for bad in [
            serde_json::json!({"type":"string","value":"0"}),
            serde_json::json!({"type":"number","value":1.0}),
        ] {
            saved.values.insert("A1".into(), bad);
            assert!(validate_preserved_values(
                std::slice::from_ref(&original),
                std::slice::from_ref(&saved),
                &plan
            )
            .is_err());
        }
        saved
            .values
            .insert("A1".into(), original.values["A1"].clone());
        saved.formulas.insert("A1".into(), "0".into());
        assert!(validate_preserved_values(
            std::slice::from_ref(&original),
            std::slice::from_ref(&saved),
            &plan
        )
        .is_err());
        saved.formulas.remove("A1");
        saved.formulas.insert("B2".into(), "A2+4".into());
        assert!(validate_preserved_formulas(&[original], &[saved], &plan).is_err());
        Ok(())
    }

    #[test]
    fn append_tolerance_requires_proven_tail_writes() -> Result<()> {
        let mut sheet = sheet_dump("Sheet1", &["B8:C10"]);
        sheet
            .values
            .insert("A9".into(), serde_json::json!({"type":"string","value":""}));
        sheet.formulas.insert("AA99".into(), "A9".into());
        let write = |cell: &str| EditOperation::SetCellValue {
            sheet: "Sheet1".into(),
            cell: cell.into(),
            value: crate::CellValue::Text("new".into()),
        };
        let plan = |ops| dimension_plan(ops, BTreeMap::new());
        assert!(is_append_only(
            &plan(vec![write("AA100"), write("Z100")]),
            std::slice::from_ref(&sheet)
        )?);
        for cell in ["A1", "C10", "AA99"] {
            assert!(!is_append_only(
                &plan(vec![write(cell)]),
                std::slice::from_ref(&sheet)
            )?);
        }
        assert!(!is_append_only(
            &plan(vec![]),
            std::slice::from_ref(&sheet)
        )?);
        assert!(!is_append_only(
            &plan(vec![
                write("A100"),
                EditOperation::SetRowHeight {
                    sheet: "Sheet1".into(),
                    row_index: 1,
                    height: 20.0
                }
            ]),
            &[sheet]
        )?);
        Ok(())
    }

    #[test]
    fn print_style_ignores_unrendered_colors_but_checks_visible_formatting() {
        use umya_spreadsheet::{BorderStyleValues, Color, Style};

        let mut expected = Style::default();
        expected.set_background_color_solid("FFFF0000");
        expected
            .borders_mut()
            .bottom_mut()
            .set_style(BorderStyleValues::Thin);
        let mut actual = expected.clone();
        let mut color = Color::default();
        color.set_argb_str("FF112233");
        actual
            .fill_mut()
            .pattern_fill_mut()
            .set_background_color(color.clone());
        actual.borders_mut().left_mut().set_color(color);
        actual.borders_mut().bottom_mut().set_color({
            let mut automatic = Color::default();
            automatic.set_automatic(true);
            automatic
        });
        assert!(!styles_semantically_equal(&actual, &expected));
        assert!(static_print_styles_match(&actual, &expected));
        let mut no_fill = actual.clone();
        no_fill.remove_fill();
        assert!(!static_print_styles_match(&no_fill, &expected));
        let mut no_border = actual.clone();
        no_border.remove_borders();
        assert!(!static_print_styles_match(&no_border, &expected));
        actual
            .alignment_mut()
            .set_vertical(umya_spreadsheet::VerticalAlignmentValues::Center);
        assert!(!static_print_styles_match(&actual, &expected));
    }

    #[test]
    fn append_tolerance_allows_minor_cosmetics_but_keeps_business_styles() {
        use umya_spreadsheet::{BorderStyleValues, Color, NumberingFormat, Style};
        let mut original = Style::default();
        original
            .font_mut()
            .set_name("Calibri")
            .set_size(11.0)
            .set_bold(true);
        original.set_background_color_solid("FFFF0000");
        original
            .borders_mut()
            .bottom_mut()
            .set_style(BorderStyleValues::Thin)
            .set_color(Color::default());
        let mut minor = original.clone();
        minor
            .font_mut()
            .set_name("Arial")
            .set_size(11.5)
            .color_mut()
            .set_argb_str("FF0000FF");
        minor.set_background_color_solid("FFFE0000");
        minor.borders_mut().bottom_mut().set_color({
            let mut c = Color::default();
            c.set_argb_str("FF0000FF");
            c
        });
        assert!(!styles_semantically_equal(&minor, &original));
        assert!(styles_differ_only_cosmetically(&minor, &original));
        for index in 0..7 {
            let mut bad = minor.clone();
            match index {
                0 => {
                    bad.font_mut().set_bold(false);
                }
                1 => {
                    bad.font_mut().set_size(15.0);
                }
                2 => {
                    let mut format = NumberingFormat::default();
                    format.set_format_code("0.00%");
                    bad.set_number_format(format);
                }
                3 => {
                    bad.alignment_mut().set_wrap_text(true);
                }
                4 => {
                    bad.borders_mut()
                        .bottom_mut()
                        .set_style(BorderStyleValues::None);
                }
                5 => {
                    bad.set_fill(Default::default());
                }
                _ => {
                    bad.protection_mut().set_locked(false);
                }
            }
            assert!(
                !styles_differ_only_cosmetically(&bad, &original),
                "unsafe style case {index}"
            );
        }
    }

    #[test]
    fn append_tolerance_reports_cosmetics_without_weakening_data_formula_or_merge_checks(
    ) -> Result<()> {
        let mut original = umya_spreadsheet::new_file();
        original
            .sheet_by_name_mut("Sheet1")
            .unwrap()
            .cell_mut("A1")
            .style_mut()
            .font_mut()
            .set_name("Calibri")
            .set_size(11.0);
        let mut output = original.clone();
        output
            .sheet_by_name_mut("Sheet1")
            .unwrap()
            .cell_mut("A1")
            .style_mut()
            .font_mut()
            .set_name("Arial");
        let mut plan = dimension_plan(
            vec![EditOperation::SetCellValue {
                sheet: "Sheet1".into(),
                cell: "A100".into(),
                value: crate::CellValue::Text("new".into()),
            }],
            BTreeMap::new(),
        );
        assert!(validate_unmodified_styles(&plan, &original, &output).is_err());
        let notes = validate_unmodified_styles_with_notes(&plan, &original, &output, true)?;
        assert_eq!(notes.len(), 1);
        assert!(notes[0].contains("cells=1") && notes[0].contains("A1"));
        let mut source = sheet_dump("Sheet1", &["B1:C1"]);
        source.values.insert(
            "A1".into(),
            serde_json::json!({"type":"number","value":42.0}),
        );
        source.formulas.insert("Z9".into(), "A1*2".into());
        let mut candidate = sheet_dump("Sheet1", &["B1:C1"]);
        candidate.values = source.values.clone();
        candidate.formulas = source.formulas.clone();
        plan.preserve = [
            PreservationRequirement::CellValuesAndTypes,
            PreservationRequirement::FormulaText,
            PreservationRequirement::MergedRanges,
        ]
        .into_iter()
        .collect();
        validate_preserved_values(
            std::slice::from_ref(&source),
            std::slice::from_ref(&candidate),
            &plan,
        )?;
        validate_preserved_formulas(
            std::slice::from_ref(&source),
            std::slice::from_ref(&candidate),
            &plan,
        )?;
        candidate.values.insert(
            "A1".into(),
            serde_json::json!({"type":"number","value":43.0}),
        );
        assert!(validate_preserved_values(
            std::slice::from_ref(&source),
            std::slice::from_ref(&candidate),
            &plan
        )
        .is_err());
        candidate.formulas.insert("Z9".into(), "A1*3".into());
        assert!(validate_preserved_formulas(
            std::slice::from_ref(&source),
            std::slice::from_ref(&candidate),
            &plan
        )
        .is_err());
        candidate.merges.clear();
        assert!(
            validate_preserved_merges(&[source], &[candidate], &plan, &BTreeMap::new()).is_err()
        );
        Ok(())
    }

    #[test]
    fn alignment_defaults_are_equivalent_but_real_changes_are_rejected() {
        use umya_spreadsheet::{
            Alignment, HorizontalAlignmentValues, Style, VerticalAlignmentValues,
        };
        let mut explicit = Alignment::default();
        explicit.set_horizontal(HorizontalAlignmentValues::General);
        explicit.set_vertical(VerticalAlignmentValues::Bottom);
        explicit.set_wrap_text(false);
        explicit.set_indent(0);
        explicit.set_text_rotation(0);
        let mut source = Style::default();
        source.set_alignment(explicit.clone());
        assert!(super::styles_semantically_equal(&source, &Style::default()));
        for index in 0..5 {
            let mut changed = explicit.clone();
            match index {
                0 => changed.set_horizontal(HorizontalAlignmentValues::Center),
                1 => changed.set_vertical(VerticalAlignmentValues::Top),
                2 => changed.set_wrap_text(true),
                3 => changed.set_indent(1),
                _ => changed.set_text_rotation(45),
            }
            let mut output = Style::default();
            output.set_alignment(changed);
            assert!(!super::styles_semantically_equal(&source, &output));
            assert!(!super::styles_semantically_equal(
                &Style::default(),
                &output
            ));
        }
    }

    #[test]
    fn deleted_sheet_relationship_exemption_keeps_package_and_survivor_checks() {
        let source = vec![
            ("xl/worksheets/_rels/sheet1.xml.rels".into(), Vec::new()),
            ("xl/worksheets/_rels/sheet2.xml.rels".into(), Vec::new()),
            ("xl/_rels/workbook.xml.rels".into(), Vec::new()),
        ];
        let parts = BTreeMap::from([
            ("Old".into(), "xl/worksheets/sheet1.xml".into()),
            ("Keep".into(), "xl/worksheets/sheet2.xml".into()),
        ]);
        let deleted = BTreeMap::from([("Old".into(), "__seed".into())]);
        let expected = relationships_for_surviving_sheets(&source, &parts, &deleted);
        assert_eq!(expected.len(), 2);
        assert!(relationships_preserved(&expected, &source[1..], false));
        assert!(!relationships_preserved(&expected, &source[2..], false));
        assert!(!relationships_preserved(&expected, &source[1..2], false));
    }
    #[test]
    fn style_validation_tracks_renamed_deleted_seed_but_requires_surviving_sheets() -> Result<()> {
        let mut source = umya_spreadsheet::new_file();
        source.new_sheet("Keep")?;
        let mut output = umya_spreadsheet::new_file();
        output.sheet_by_name_mut("Sheet1").unwrap().set_name("Keep");
        let plan = dimension_plan(
            vec![
                EditOperation::RenameSheet {
                    old_name: "Sheet1".into(),
                    new_name: "__seed".into(),
                },
                EditOperation::DeleteSheet {
                    name: "__seed".into(),
                },
            ],
            BTreeMap::new(),
        );
        validate_unmodified_styles(&plan, &source, &output)?;
        let missing = umya_spreadsheet::new_file();
        assert!(validate_unmodified_styles(&plan, &source, &missing).is_err());
        Ok(())
    }
    #[test]
    fn range_copy_hide_zero_validates_blanks_without_losing_text_or_nonzero() {
        let mut source = sheet_dump("Source", &[]);
        source.values.insert(
            "A1".to_owned(),
            serde_json::json!({"type":"number","value":0.0}),
        );
        source.values.insert(
            "B1".to_owned(),
            serde_json::json!({"type":"string","value":"0"}),
        );
        source.values.insert(
            "C1".to_owned(),
            serde_json::json!({"type":"number","value":12.5}),
        );
        source.formulas.insert("A1".to_owned(), "1-1".to_owned());
        let mut target = sheet_dump("Target", &[]);
        target
            .values
            .insert("B1".to_owned(), source.values["B1"].clone());
        target
            .values
            .insert("C1".to_owned(), source.values["C1"].clone());
        let check = |target: &SheetDump, hide| {
            validate_range_copy(
                std::slice::from_ref(&source),
                std::slice::from_ref(target),
                "Source",
                "A1:C1",
                "Target",
                "A1",
                true,
                false,
                false,
                hide,
                &[],
                false,
            )
        };
        assert!(check(&target, true).is_ok());
        assert!(check(&target, false).is_err());
        // A formula without a cached value is not a truly blank destination.
        target.formulas.insert("A1".to_owned(), "1-1".to_owned());
        assert!(check(&target, true).is_err());
        target.formulas.remove("A1");
        assert!(check(&target, true).is_ok());
        let saved = target.values.remove("B1").unwrap();
        assert!(check(&target, true).is_err());
        target.values.insert("B1".to_owned(), saved);
        let saved = target.values.remove("C1").unwrap();
        assert!(check(&target, true).is_err());
        target.values.insert("C1".to_owned(), saved);
        target
            .values
            .insert("A1".to_owned(), source.values["A1"].clone());
        assert!(check(&target, true).is_err());
    }

    use super::*;

    /// 运行时解析 / 握手 / 有界输出的测试工具与用例。
    mod runtime {
        use super::super::*;
        use std::io::Write as _;

        /// 测试用受控 Python：优先隔离测试运行时环境变量，其次仓库 dist 运行时。
        fn test_python() -> Option<PathBuf> {
            for name in ["RUST_WORKSPACE_OPENPYXL_PYTHON", "PYTOOLS_OPENPYXL_PYTHON"] {
                if let Some(path) = std::env::var_os(name) {
                    let path = PathBuf::from(path);
                    if path.is_file() {
                        return Some(path);
                    }
                }
            }
            let workspace = Path::new(env!("CARGO_MANIFEST_DIR")).parent()?.parent()?;
            let dist_python = if cfg!(windows) {
                workspace.join("dist/python/python.exe")
            } else {
                workspace.join("dist/python/python3")
            };
            dist_python.is_file().then_some(dist_python)
        }

        fn temp_dir(name: &str) -> PathBuf {
            let path = std::env::temp_dir().join(format!(
                "excel-editor-resolve-{}-{name}-{}",
                std::process::id(),
                std::time::SystemTime::now()
                    .duration_since(std::time::UNIX_EPOCH)
                    .unwrap()
                    .as_nanos()
            ));
            fs::create_dir_all(&path).unwrap();
            path
        }

        /// 创建可执行占位解释器（Unix 上需要权限位才能通过 available()）。
        fn write_executable(path: &Path) {
            if let Some(parent) = path.parent() {
                fs::create_dir_all(parent).unwrap();
            }
            fs::write(path, b"placeholder").unwrap();
            #[cfg(unix)]
            {
                use std::os::unix::fs::PermissionsExt;
                fs::set_permissions(path, fs::Permissions::from_mode(0o755)).unwrap();
            }
        }

        /// 布置 Windows ZIP 布局：<exe>/python/{python.exe, openpyxl_worker.py}。
        fn make_zip_layout(exe_dir: &Path) {
            write_executable(&exe_dir.join("python/python.exe"));
            fs::write(
                exe_dir.join("python/openpyxl_worker.py"),
                b"print('pytools-openpyxl-worker protocol=1')",
            )
            .unwrap();
        }

        /// 布置 Linux deb 布局：<root>/usr/{bin/pytools,
        /// libexec/pytools/openpyxl/{runtime/bin/python3, worker/openpyxl_worker.py}}。
        fn make_libexec_layout(root: &Path) {
            write_executable(&root.join("usr/bin/pytools"));
            write_executable(&root.join("usr/libexec/pytools/openpyxl/runtime/bin/python3"));
            fs::create_dir_all(root.join("usr/libexec/pytools/openpyxl/worker")).unwrap();
            fs::write(
                root.join("usr/libexec/pytools/openpyxl/worker/openpyxl_worker.py"),
                b"worker",
            )
            .unwrap();
        }

        fn empty_env(exe_dir: &Path) -> RuntimeResolution {
            RuntimeResolution {
                exe_dir: Some(exe_dir.to_path_buf()),
                python_override: None,
                worker_override: None,
                allow_dev_tree: false,
            }
        }

        #[test]
        fn resolves_linux_libexec_layout_only() {
            let root = temp_dir("libexec");
            make_libexec_layout(&root);
            let empty = temp_dir("libexec-empty");
            let env = empty_env(&empty);
            let config = OpenpyxlWorkerConfig::resolve_runtime_with(
                &env,
                root.join("usr/bin/pytools"),
                "pytools",
            )
            .expect("libexec layout must resolve");
            assert_eq!(
                config.python_executable,
                root.join("usr/libexec/pytools/openpyxl/runtime/bin/python3")
            );
            assert_eq!(
                config.worker_script,
                root.join("usr/libexec/pytools/openpyxl/worker/openpyxl_worker.py")
            );
            let _ = fs::remove_dir_all(&root);
            let _ = fs::remove_dir_all(&empty);
        }

        #[cfg(windows)]
        #[test]
        fn resolves_windows_zip_layout_only() {
            let exe = temp_dir("zip");
            make_zip_layout(&exe);
            let env = empty_env(&exe);
            let config = OpenpyxlWorkerConfig::resolve_runtime_with(
                &env,
                exe.join("unrelated/bin/pytools"),
                "pytools",
            )
            .expect("zip layout must resolve");
            assert_eq!(config.python_executable, exe.join("python/python.exe"));
            assert_eq!(config.worker_script, exe.join("python/openpyxl_worker.py"));
            let _ = fs::remove_dir_all(&exe);
        }

        #[test]
        fn resolves_zip_runtime_bin_variant() {
            let exe = temp_dir("zip-runtime-bin");
            let interpreter = if cfg!(windows) {
                "python.exe"
            } else {
                "python3"
            };
            write_executable(&exe.join("python/runtime/bin").join(interpreter));
            fs::create_dir_all(exe.join("python")).unwrap();
            fs::write(exe.join("python/openpyxl_worker.py"), b"worker").unwrap();
            let env = empty_env(&exe);
            let config =
                OpenpyxlWorkerConfig::resolve_runtime_with(&env, exe.join("unrelated"), "pytools")
                    .expect("runtime/bin variant must resolve");
            assert_eq!(
                config.python_executable,
                exe.join("python/runtime/bin").join(interpreter)
            );
            let _ = fs::remove_dir_all(&exe);
        }

        #[test]
        fn path_python_alone_is_never_a_runtime() {
            // 只有“裸散落在程序目录根”的 python3（不在 python/ 布局里）且无
            // worker：不允许把 PATH 或任意位置的 Python 当作正式运行时。
            let exe = temp_dir("path-only");
            write_executable(&exe.join("python3"));
            let env = empty_env(&exe);
            let error =
                OpenpyxlWorkerConfig::resolve_runtime_with(&env, exe.join("pytools"), "pytools")
                    .expect_err("a stray interpreter must not resolve as a runtime");
            let text = format!("{error:#}");
            assert!(text.contains("不做 PATH 回退"), "{text}");
            assert!(text.contains("ZIP/分发布局"), "{text}");
            let _ = fs::remove_dir_all(&exe);
        }

        #[cfg(windows)]
        #[test]
        fn dev_tree_fallback_requires_explicit_python() {
            // 合成开发树：<root>/Cargo.toml + crates/excel-editor/python/worker。
            let root = temp_dir("devtree");
            fs::create_dir_all(root.join("target/debug")).unwrap();
            fs::write(root.join("Cargo.toml"), b"[workspace]").unwrap();
            let worker = root.join("crates/excel-editor/python/openpyxl_worker.py");
            fs::create_dir_all(worker.parent().unwrap()).unwrap();
            fs::write(&worker, b"worker").unwrap();
            let exe_dir = root.join("target/debug");

            // 无解释器覆盖：明确报错且不得使用 PATH。
            let env = RuntimeResolution {
                exe_dir: Some(exe_dir.clone()),
                python_override: None,
                worker_override: None,
                allow_dev_tree: true,
            };
            let error =
                OpenpyxlWorkerConfig::resolve_runtime_with(&env, exe_dir.join("app"), "pytools")
                    .expect_err("dev tree without explicit python must not resolve");
            assert!(
                format!("{error:#}").contains("PYTOOLS_OPENPYXL_PYTHON"),
                "{error:#}"
            );

            // 提供解释器覆盖：走开发树 worker。
            let python = test_python().expect("dist runtime required for dev-tree test");
            let env = RuntimeResolution {
                exe_dir: Some(exe_dir.clone()),
                python_override: Some(python.clone()),
                worker_override: None,
                allow_dev_tree: true,
            };
            let config =
                OpenpyxlWorkerConfig::resolve_runtime_with(&env, exe_dir.join("app"), "pytools")
                    .expect("dev tree with explicit python must resolve");
            assert_eq!(config.python_executable, python);
            assert_eq!(config.worker_script, worker);
            let _ = fs::remove_dir_all(&root);
        }

        #[test]
        fn python_override_without_worker_names_the_missing_variable() {
            let exe = temp_dir("only-python");
            let env = RuntimeResolution {
                exe_dir: Some(exe.clone()),
                python_override: Some(exe.join("host-python.exe")),
                worker_override: None,
                allow_dev_tree: false,
            };
            let error =
                OpenpyxlWorkerConfig::resolve_runtime_with(&env, exe.join("app"), "pytools")
                    .expect_err("python-only override must fail");
            let text = format!("{error:#}");
            assert!(
                text.contains("PYTOOLS_OPENPYXL_PYTHON")
                    && text.contains("PYTOOLS_OPENPYXL_WORKER"),
                "{text}"
            );
            let _ = fs::remove_dir_all(&exe);
        }

        #[test]
        fn worker_override_without_python_names_the_missing_variable() {
            let exe = temp_dir("only-worker");
            let env = RuntimeResolution {
                exe_dir: Some(exe.clone()),
                python_override: None,
                worker_override: Some(exe.join("worker.py")),
                allow_dev_tree: false,
            };
            let error =
                OpenpyxlWorkerConfig::resolve_runtime_with(&env, exe.join("app"), "pytools")
                    .expect_err("worker-only override must fail");
            let text = format!("{error:#}");
            assert!(
                text.contains("PYTOOLS_OPENPYXL_PYTHON")
                    && text.contains("PYTOOLS_OPENPYXL_WORKER"),
                "{text}"
            );
            let _ = fs::remove_dir_all(&exe);
        }

        #[test]
        fn invalid_override_paths_are_config_errors_even_with_other_layouts() {
            // 两个变量都设置但路径无效：显式覆盖必须被遵守，即使存在可用
            // 的打包布局也不得静默回退。
            let exe = temp_dir("bad-override");
            make_zip_layout(&exe);
            let env = RuntimeResolution {
                exe_dir: Some(exe.clone()),
                python_override: Some(exe.join("missing-python.exe")),
                worker_override: Some(exe.join("missing-worker.py")),
                allow_dev_tree: false,
            };
            let error =
                OpenpyxlWorkerConfig::resolve_runtime_with(&env, exe.join("app"), "pytools")
                    .expect_err("invalid explicit override must fail");
            assert!(format!("{error:#}").contains("显式覆盖无效"), "{error:#}");
            let _ = fs::remove_dir_all(&exe);
        }

        #[test]
        fn preflight_and_execution_share_the_same_resolution() {
            // 预检（from_environment_or_product_layout / resolve_runtime）与执行
            // （for_product_binary）必须对同一布局得出同一组路径。
            let root = temp_dir("consistent");
            make_libexec_layout(&root);
            let empty = temp_dir("consistent-empty");
            let binary = root.join("usr/bin/pytools");
            let resolved =
                OpenpyxlWorkerConfig::resolve_runtime_with(&empty_env(&empty), &binary, "pytools")
                    .expect("resolve for preflight");
            let via_backend = OpenpyxlWorkerConfig::for_product_binary(&binary, "pytools")
                .expect("resolve for execution");
            assert_eq!(resolved.python_executable, via_backend.python_executable);
            assert_eq!(resolved.worker_script, via_backend.worker_script);
            let _ = fs::remove_dir_all(&root);
            let _ = fs::remove_dir_all(&empty);
        }

        #[cfg(windows)]
        #[test]
        fn unicode_and_space_paths_resolve() {
            let base = temp_dir("unicode-base");
            let exe = base.join("中文 目录 #测试");
            make_zip_layout(&exe);
            let env = empty_env(&exe);
            let config =
                OpenpyxlWorkerConfig::resolve_runtime_with(&env, exe.join("app.exe"), "pytools")
                    .expect("unicode/space paths must resolve");
            assert!(config
                .python_executable
                .display()
                .to_string()
                .contains("中文 目录"));
            let _ = fs::remove_dir_all(&base);
        }

        #[test]
        fn missing_worker_is_reported_with_searched_locations() {
            let exe = temp_dir("missing-worker");
            write_executable(&exe.join("python/python.exe"));
            // 故意不写 openpyxl_worker.py。
            let env = empty_env(&exe);
            let error =
                OpenpyxlWorkerConfig::resolve_runtime_with(&env, exe.join("app.exe"), "pytools")
                    .expect_err("incomplete zip layout must fail");
            let text = format!("{error:#}");
            assert!(text.contains("ZIP/分发布局"), "{text}");
            assert!(text.contains("发行包"), "{text}");
            let _ = fs::remove_dir_all(&exe);
        }

        fn handshake_lock() -> &'static std::sync::Mutex<()> {
            static LOCK: std::sync::Mutex<()> = std::sync::Mutex::new(());
            &LOCK
        }

        /// 允许前序测试 panic 后继续使用（否则毒化会级联失败）。
        fn handshake_guard() -> std::sync::MutexGuard<'static, ()> {
            handshake_lock()
                .lock()
                .unwrap_or_else(|poisoned| poisoned.into_inner())
        }

        fn write_worker_script(path: &Path, body: &str) {
            fs::write(path, body).unwrap();
        }

        #[test]
        fn handshake_success_caches_until_worker_changes() {
            let _guard = handshake_guard();
            let Some(python) = test_python() else {
                eprintln!("SKIP: no local python runtime for handshake tests");
                return;
            };
            reset_handshake_cache_for_tests();
            let dir = temp_dir("handshake");
            let worker = dir.join("worker.py");
            write_worker_script(
                &worker,
                "import sys\nprint('pytools-openpyxl-worker protocol=1')\nprint('openpyxl=3.1.5')\n",
            );
            let config = OpenpyxlWorkerConfig::new(python, worker.clone()).unwrap();
            config
                .verify_handshake()
                .expect("fresh handshake must pass");
            // 缓存命中路径：结果仍为成功。
            config
                .verify_handshake()
                .expect("cached handshake must pass");

            // 替换 worker（内容/大小变化 => 身份变化）：不得继续使用过期缓存。
            write_worker_script(
                &worker,
                "import sys\nprint('pytools-openpyxl-worker protocol=999')\nprint('openpyxl=3.1.5')\n",
            );
            let error = config
                .verify_handshake()
                .expect_err("changed worker must invalidate the cache and re-probe");
            assert!(error.contains("协议问题"), "{error}");
            reset_handshake_cache_for_tests();
            let _ = fs::remove_dir_all(&dir);
        }

        #[test]
        fn handshake_cache_isolates_worker_combinations() {
            let _guard = handshake_guard();
            let Some(python) = test_python() else {
                eprintln!("SKIP: no local python runtime for handshake tests");
                return;
            };
            reset_handshake_cache_for_tests();
            let dir = temp_dir("handshake-isolation");
            let good = dir.join("good.py");
            let bad = dir.join("bad.py");
            write_worker_script(
                &good,
                "print('pytools-openpyxl-worker protocol=1')\nprint('openpyxl=3.1.5')\n",
            );
            write_worker_script(
                &bad,
                "print('pytools-openpyxl-worker protocol=999')\nprint('openpyxl=3.1.5')\n",
            );
            let good_config = OpenpyxlWorkerConfig::new(python.clone(), good).unwrap();
            let bad_config = OpenpyxlWorkerConfig::new(python, bad).unwrap();
            good_config.verify_handshake().expect("good worker passes");
            let error = bad_config
                .verify_handshake()
                .expect_err("bad worker must not inherit the good worker's cache entry");
            assert!(error.contains("协议问题"), "{error}");
            good_config
                .verify_handshake()
                .expect("good cache entry survives");
            reset_handshake_cache_for_tests();
            let _ = fs::remove_dir_all(&dir);
        }

        #[test]
        fn handshake_reports_protocol_mismatch_and_legacy_worker() {
            let _guard = handshake_guard();
            let Some(python) = test_python() else {
                eprintln!("SKIP: no local python runtime for handshake tests");
                return;
            };
            reset_handshake_cache_for_tests();
            let dir = temp_dir("handshake-classify");

            // 非法版本输出。
            let worker = dir.join("garbage.py");
            write_worker_script(&worker, "print('hello world')\n");
            let config = OpenpyxlWorkerConfig::new(python.clone(), worker).unwrap();
            let error = config
                .verify_handshake()
                .expect_err("garbage output must fail");
            assert!(error.contains("协议问题"), "{error}");

            // 旧版 worker 不支持 --version（argparse 退出码 2）。
            let legacy = dir.join("legacy.py");
            write_worker_script(
                &legacy,
                "import argparse\nparser = argparse.ArgumentParser()\n\
                 parser.add_argument('--request', required=True)\n\
                 parser.add_argument('--response', required=True)\n\
                 parser.parse_args()\n",
            );
            let config = OpenpyxlWorkerConfig::new(python, legacy).unwrap();
            let error = config
                .verify_handshake()
                .expect_err("worker without --version must fail");
            assert!(error.contains("不支持 --version"), "{error}");
            reset_handshake_cache_for_tests();
            let _ = fs::remove_dir_all(&dir);
        }

        #[test]
        fn handshake_detects_missing_openpyxl() {
            let _guard = handshake_guard();
            let Some(python) = test_python() else {
                eprintln!("SKIP: no local python runtime for handshake tests");
                return;
            };
            reset_handshake_cache_for_tests();
            let dir = temp_dir("handshake-openpyxl");
            let worker = dir.join("missing_openpyxl.py");
            write_worker_script(
                &worker,
                "import sys\n\
                 print('pytools-openpyxl-worker protocol=1')\n\
                 print('openpyxl=missing (simulated)')\n\
                 sys.exit(3)\n",
            );
            let config = OpenpyxlWorkerConfig::new(python, worker).unwrap();
            let error = config
                .verify_handshake()
                .expect_err("missing openpyxl must fail the handshake");
            assert!(
                error.contains("环境问题") && error.contains("openpyxl"),
                "{error}"
            );
            reset_handshake_cache_for_tests();
            let _ = fs::remove_dir_all(&dir);
        }

        #[test]
        fn missing_interpreter_is_an_environment_problem() {
            let _guard = handshake_guard();
            reset_handshake_cache_for_tests();
            let dir = temp_dir("handshake-missing-python");
            let worker = dir.join("worker.py");
            write_worker_script(&worker, "print('anything')\n");
            let config = OpenpyxlWorkerConfig::new(dir.join("missing-python.exe"), worker).unwrap();
            let error = config
                .verify_handshake()
                .expect_err("missing python must fail");
            assert!(error.contains("环境问题"), "{error}");
            reset_handshake_cache_for_tests();
            let _ = fs::remove_dir_all(&dir);
        }

        #[test]
        fn bounded_diagnostic_reader_keeps_head_and_tail() {
            let dir = temp_dir("bounded");
            let path = dir.join("diagnostic.txt");
            let head = "HEAD-".repeat(64);
            let tail = "-TAIL".repeat(64);
            let mut file = File::create(&path).unwrap();
            for _ in 0..64 {
                file.write_all(head.as_bytes()).unwrap();
            }
            for _ in 0..64 {
                file.write_all(tail.as_bytes()).unwrap();
            }
            drop(file);
            let text = read_diagnostic_bounded(&path, 256);
            assert!(
                text.contains("TRUNCATED"),
                "oversized stderr must be marked: {text}"
            );
            assert!(text.starts_with(&head[..head.len().min(200)]));
            assert!(text.trim_end().ends_with(&tail[tail.len() - 100..]));

            // 小文件不截断。
            fs::write(&path, b"short diagnostic").unwrap();
            let text = read_diagnostic_bounded(&path, 256);
            assert_eq!(text, "short diagnostic");

            // 非 UTF-8 字节安全处理。
            fs::write(&path, [0xff, 0xfe, b'a', b'b']).unwrap();
            let text = read_diagnostic_bounded(&path, 256);
            assert!(
                text.contains("ab"),
                "lossy decoding must keep ascii: {text}"
            );
            let _ = fs::remove_dir_all(&dir);
        }

        #[test]
        fn stream_cap_reports_oversized_streams() {
            let dir = temp_dir("stream-cap");
            let path = dir.join("stderr.txt");
            fs::write(&path, vec![b'x'; (MAX_WORKER_STREAM_BYTES + 1) as usize]).unwrap();
            assert_eq!(stream_over_cap(&path, "stderr"), Some("stderr"));
            fs::write(&path, b"tiny").unwrap();
            assert_eq!(stream_over_cap(&path, "stderr"), None);
            let _ = fs::remove_dir_all(&dir);
        }

        /// “清理时发生错误”：注入 terminate 恒失败的守卫，断言
        /// terminate_and_reap 的结果消息同时携带终止失败原因与回收结果，
        /// 该消息会进入后端超时/异常错误的“清理结果”字段。
        #[test]
        fn cleanup_error_is_reported_in_the_result_message() {
            let Some(python) = test_python() else {
                eprintln!("SKIP: no local python runtime for cleanup-error test");
                return;
            };
            let mut command = Command::new(&python);
            command.arg("-I").arg("-c").arg("import sys; sys.exit(0)");
            command.stdin(Stdio::null());
            let mut worker =
                crate::worker_process::WorkerProcess::spawn_with_failing_termination(command)
                    .expect("spawn worker with failing termination guard");
            // 守卫不会真正终止进程：等 worker 自然退出，回收路径才能立即完成。
            let deadline = Instant::now() + Duration::from_secs(30);
            loop {
                match worker.try_wait().expect("try_wait") {
                    Some(_) => break,
                    None if Instant::now() < deadline => thread::sleep(Duration::from_millis(10)),
                    None => panic!("worker did not exit within the deadline"),
                }
            }
            let message = terminate_and_reap(&mut worker);
            assert!(message.contains("进程树终止失败"), "{message}");
            assert!(message.contains("注入的清理失败"), "{message}");
            assert!(message.contains("已回收"), "{message}");
        }

        #[test]
        fn worker_failure_messages_carry_category_and_suggestion() {
            let message =
                worker_failure_message("worker_unavailable", "openpyxl import failed: boom");
            assert!(message.contains("运行环境不完整"), "{message}");
            assert!(message.contains("重新安装"), "{message}");
            let message = worker_failure_message("save_failed", "disk full");
            assert!(message.contains("保存或校验失败"), "{message}");
        }
    }

    fn defined_name(scope: Option<&str>, name: &str, text: &str) -> CanonicalDefinedName {
        CanonicalDefinedName {
            scope: scope.map(str::to_owned),
            element: CanonicalXmlElement {
                name: format!("{SPREADSHEET_MAIN_NS}:definedName"),
                attributes: vec![(String::new(), "name".to_owned(), name.to_owned())],
                text: Some(text.to_owned()),
                children: Vec::new(),
            },
        }
    }

    fn defined_names_from_xml(
        xml: &str,
        sheet_order: &[String],
    ) -> Result<Vec<CanonicalDefinedName>> {
        let document = roxmltree::Document::parse(xml)?;
        canonical_defined_names(document.root_element(), sheet_order)
    }

    fn defined_name_plan(
        operations: Vec<EditOperation>,
        drop_allowed: BTreeMap<String, BTreeSet<PreservationRequirement>>,
    ) -> ExcelEditPlan {
        ExcelEditPlan {
            request_id: "defined-name-validation".to_owned(),
            input: PathBuf::from("input.xlsx"),
            output: PathBuf::from("output.xlsx"),
            format: WorkbookFormat::Xlsx,
            workbook: crate::WorkbookProfile {
                format: WorkbookFormat::Xlsx,
                inventory_complete: true,
                features_present: BTreeSet::new(),
            },
            operations,
            preserve: [PreservationRequirement::DefinedNames]
                .into_iter()
                .collect(),
            drop_allowed,
        }
    }

    fn dimension_plan(
        operations: Vec<EditOperation>,
        drop_allowed: BTreeMap<String, BTreeSet<PreservationRequirement>>,
    ) -> ExcelEditPlan {
        let mut plan = defined_name_plan(operations, drop_allowed);
        plan.preserve = [PreservationRequirement::RowAndColumnDimensions]
            .into_iter()
            .collect();
        plan
    }

    fn column_dimension(min: u32, max: u32, attributes: &[(&str, &str)]) -> CanonicalXmlElement {
        let mut canonical_attributes = vec![
            (String::new(), "min".to_owned(), min.to_string()),
            (String::new(), "max".to_owned(), max.to_string()),
        ];
        canonical_attributes.extend(
            attributes
                .iter()
                .map(|(name, value)| (String::new(), (*name).to_owned(), (*value).to_owned())),
        );
        CanonicalXmlElement {
            name: format!("{SPREADSHEET_MAIN_NS}:col"),
            attributes: canonical_attributes,
            text: None,
            children: Vec::new(),
        }
    }

    fn row_dimension(row: u32, attributes: &[(&str, &str)]) -> (String, Vec<(String, String)>) {
        let mut canonical_attributes = vec![("r".to_owned(), row.to_string())];
        canonical_attributes.extend(
            attributes
                .iter()
                .map(|(name, value)| ((*name).to_owned(), (*value).to_owned())),
        );
        (row.to_string(), canonical_attributes)
    }

    fn dimension_snapshot(
        sheet: &str,
        columns: Vec<CanonicalXmlElement>,
        rows: Vec<(String, Vec<(String, String)>)>,
    ) -> WorkbookPreservationSnapshot {
        WorkbookPreservationSnapshot {
            sheet_order: vec![sheet.to_owned()],
            dimensions: vec![(sheet.to_owned(), columns, rows)],
            ..WorkbookPreservationSnapshot::default()
        }
    }

    fn auto_filter(range: &str) -> Option<CanonicalXmlElement> {
        Some(CanonicalXmlElement {
            name: format!("{SPREADSHEET_MAIN_NS}:autoFilter"),
            attributes: vec![(String::new(), "ref".to_owned(), range.to_owned())],
            text: None,
            children: Vec::new(),
        })
    }

    #[test]
    fn empty_default_page_setup_properties_are_normalized_but_explicit_settings_remain(
    ) -> Result<()> {
        const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let source_xml = format!(
            r#"<worksheet xmlns="{NS}"><sheetPr><pageSetUpPr/></sheetPr><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>"#
        );
        let normalized_xml = format!(
            r#"<worksheet xmlns="{NS}"><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>"#
        );
        let explicit_xml = format!(
            r#"<worksheet xmlns="{NS}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>"#
        );
        let source = roxmltree::Document::parse(&source_xml)?;
        let normalized = roxmltree::Document::parse(&normalized_xml)?;
        let explicit = roxmltree::Document::parse(&explicit_xml)?;

        assert_eq!(
            canonical_page_settings(source.root_element()),
            canonical_page_settings(normalized.root_element())
        );
        assert_ne!(
            canonical_page_settings(source.root_element()),
            canonical_page_settings(explicit.root_element())
        );
        Ok(())
    }

    #[test]
    fn page_margin_float_serialization_rounding_is_tolerated_but_real_changes_are_not() -> Result<()>
    {
        const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let source_xml = format!(
            r#"<worksheet xmlns="{NS}"><pageMargins left="0.39305555555555555" right="0.39305555555555555" top="0.98402777777777772" bottom="0.59027777777777779" header="0.51111111111111107" footer="0.51111111111111107"/></worksheet>"#
        );
        let normalized_xml = format!(
            r#"<worksheet xmlns="{NS}"><pageMargins left="0.3930555555555555" right="0.3930555555555555" top="0.9840277777777777" bottom="0.5902777777777778" header="0.5111111111111111" footer="0.5111111111111111"/></worksheet>"#
        );
        let changed_xml = format!(
            r#"<worksheet xmlns="{NS}"><pageMargins left="0.2" right="0.3930555555555555" top="0.9840277777777777" bottom="0.5902777777777778" header="0.5111111111111111" footer="0.5111111111111111"/></worksheet>"#
        );
        let source = roxmltree::Document::parse(&source_xml)?;
        let normalized = roxmltree::Document::parse(&normalized_xml)?;
        let changed = roxmltree::Document::parse(&changed_xml)?;

        assert_eq!(
            canonical_page_settings(source.root_element()),
            canonical_page_settings(normalized.root_element())
        );
        assert_ne!(
            canonical_page_settings(source.root_element()),
            canonical_page_settings(changed.root_element())
        );
        Ok(())
    }

    #[test]
    fn replacing_header_text_does_not_change_footer_text() {
        let mut metadata = CanonicalXmlElement {
            name: format!("{SPREADSHEET_MAIN_NS}:headerFooter"),
            attributes: Vec::new(),
            text: None,
            children: vec![
                CanonicalXmlElement {
                    name: format!("{SPREADSHEET_MAIN_NS}:oddHeader"),
                    attributes: Vec::new(),
                    text: Some("Unit: 万元".to_owned()),
                    children: Vec::new(),
                },
                CanonicalXmlElement {
                    name: format!("{SPREADSHEET_MAIN_NS}:oddFooter"),
                    attributes: Vec::new(),
                    text: Some("Report: 万元".to_owned()),
                    children: Vec::new(),
                },
            ],
        };

        replace_header_footer_text(&mut metadata, "万元", "万美元");

        assert_eq!(metadata.children[0].text.as_deref(), Some("Unit: 万美元"));
        assert_eq!(metadata.children[1].text.as_deref(), Some("Report: 万元"));
    }

    #[test]
    fn row_dimensions_allow_only_openpyxl_custom_height_serialization_normalization() -> Result<()>
    {
        let source = dimension_snapshot(
            "Report",
            Vec::new(),
            vec![row_dimension(12, &[("ht", "15.0")])],
        );
        let output = dimension_snapshot(
            "Report",
            Vec::new(),
            vec![row_dimension(12, &[("ht", "15.0"), ("customHeight", "1")])],
        );
        let plan = dimension_plan(Vec::new(), BTreeMap::new());

        validate_preserved_dimensions(&source, &output, &plan)
    }

    #[test]
    fn row_dimensions_still_reject_a_real_height_or_style_change() {
        let source = dimension_snapshot(
            "Report",
            Vec::new(),
            vec![row_dimension(
                12,
                &[("ht", "15.0"), ("s", "2"), ("customFormat", "1")],
            )],
        );
        let changed_height = dimension_snapshot(
            "Report",
            Vec::new(),
            vec![row_dimension(
                12,
                &[
                    ("ht", "16.0"),
                    ("customHeight", "1"),
                    ("s", "2"),
                    ("customFormat", "1"),
                ],
            )],
        );
        let changed_style = dimension_snapshot(
            "Report",
            Vec::new(),
            vec![row_dimension(
                12,
                &[
                    ("ht", "15.0"),
                    ("customHeight", "1"),
                    ("s", "3"),
                    ("customFormat", "1"),
                ],
            )],
        );
        let plan = dimension_plan(Vec::new(), BTreeMap::new());

        assert!(validate_preserved_dimensions(&source, &changed_height, &plan).is_err());
        assert!(validate_preserved_dimensions(&source, &changed_style, &plan).is_err());
    }

    #[test]
    fn row_dimensions_ignore_style_index_when_custom_format_is_disabled() -> Result<()> {
        let source = dimension_snapshot(
            "Report",
            Vec::new(),
            vec![row_dimension(12, &[("ht", "15.0")])],
        );
        let output = dimension_snapshot(
            "Report",
            Vec::new(),
            vec![row_dimension(12, &[("ht", "15.0"), ("s", "33")])],
        );
        let plan = dimension_plan(Vec::new(), BTreeMap::new());

        validate_preserved_dimensions(&source, &output, &plan)
    }

    #[test]
    fn explicit_row_height_only_exempts_the_requested_height_property() -> Result<()> {
        let source = dimension_snapshot(
            "Report",
            Vec::new(),
            vec![row_dimension(12, &[("ht", "15.0"), ("hidden", "1")])],
        );
        let output = dimension_snapshot(
            "Report",
            Vec::new(),
            vec![row_dimension(
                12,
                &[("ht", "20.0"), ("customHeight", "1"), ("hidden", "1")],
            )],
        );
        let changed_hidden = dimension_snapshot(
            "Report",
            Vec::new(),
            vec![row_dimension(
                12,
                &[("ht", "20.0"), ("customHeight", "1"), ("hidden", "0")],
            )],
        );
        let plan = dimension_plan(
            vec![EditOperation::SetRowHeight {
                sheet: "Report".to_owned(),
                row_index: 12,
                height: 20.0,
            }],
            BTreeMap::new(),
        );

        validate_preserved_dimensions(&source, &output, &plan)?;
        assert!(validate_preserved_dimensions(&source, &changed_hidden, &plan).is_err());
        Ok(())
    }

    #[test]
    fn column_ranges_compare_by_effective_column_properties() -> Result<()> {
        let source = dimension_snapshot(
            "Report",
            vec![column_dimension(
                1,
                2,
                &[("width", "22"), ("customWidth", "1")],
            )],
            Vec::new(),
        );
        let output = dimension_snapshot(
            "Report",
            vec![
                column_dimension(1, 1, &[("width", "22"), ("customWidth", "1")]),
                column_dimension(2, 2, &[("width", "22"), ("customWidth", "1")]),
            ],
            Vec::new(),
        );
        let plan = dimension_plan(Vec::new(), BTreeMap::new());

        validate_preserved_dimensions(&source, &output, &plan)
    }

    #[test]
    fn explicit_column_width_only_exempts_the_requested_width_property() -> Result<()> {
        let source = dimension_snapshot(
            "Report",
            vec![column_dimension(
                1,
                2,
                &[("width", "9"), ("customWidth", "1"), ("hidden", "1")],
            )],
            Vec::new(),
        );
        let output = dimension_snapshot(
            "Report",
            vec![
                column_dimension(
                    1,
                    1,
                    &[("width", "22"), ("customWidth", "1"), ("hidden", "1")],
                ),
                column_dimension(
                    2,
                    2,
                    &[("width", "9"), ("customWidth", "1"), ("hidden", "1")],
                ),
            ],
            Vec::new(),
        );
        let plan = dimension_plan(
            vec![EditOperation::SetColumnWidth {
                sheet: "Report".to_owned(),
                column_index: 1,
                width: 22.0,
            }],
            BTreeMap::new(),
        );

        validate_preserved_dimensions(&source, &output, &plan)
    }

    #[test]
    fn recreated_sheet_dimensions_need_a_scoped_drop_allowance() -> Result<()> {
        let source = dimension_snapshot(
            "Managed",
            vec![column_dimension(
                1,
                3,
                &[("width", "9"), ("customWidth", "1")],
            )],
            vec![row_dimension(4, &[("ht", "18")])],
        );
        let output = dimension_snapshot(
            "Managed",
            vec![column_dimension(
                1,
                1,
                &[("width", "22"), ("customWidth", "1")],
            )],
            Vec::new(),
        );
        let operations = vec![
            EditOperation::DeleteSheet {
                name: "Managed".to_owned(),
            },
            EditOperation::CreateSheetAt {
                name: "Managed".to_owned(),
                index: 0,
            },
            EditOperation::SetColumnWidth {
                sheet: "Managed".to_owned(),
                column_index: 1,
                width: 22.0,
            },
        ];
        let allowed = dimension_plan(
            operations.clone(),
            [(
                "Managed".to_owned(),
                [PreservationRequirement::RowAndColumnDimensions].into(),
            )]
            .into_iter()
            .collect(),
        );
        let disallowed = dimension_plan(operations, BTreeMap::new());

        validate_preserved_dimensions(&source, &output, &allowed)?;
        assert!(validate_preserved_dimensions(&source, &output, &disallowed).is_err());
        Ok(())
    }

    #[test]
    fn row_dimensions_follow_planned_row_insertions() -> Result<()> {
        let source = dimension_snapshot(
            "Report",
            Vec::new(),
            vec![row_dimension(10, &[("ht", "18")])],
        );
        let output = dimension_snapshot(
            "Report",
            Vec::new(),
            vec![row_dimension(12, &[("ht", "18"), ("customHeight", "1")])],
        );
        let plan = dimension_plan(
            vec![EditOperation::InsertRows {
                sheet: "Report".to_owned(),
                first_row: 5,
                count: 2,
            }],
            BTreeMap::new(),
        );

        validate_preserved_dimensions(&source, &output, &plan)
    }

    #[test]
    fn defined_names_follow_sheet_scope_when_sheet_order_changes() -> Result<()> {
        let source_order = vec!["Before".to_owned(), "Managed".to_owned(), "Tail".to_owned()];
        let output_order = vec!["Before".to_owned(), "Tail".to_owned(), "Managed".to_owned()];
        let source_names = defined_names_from_xml(
            &format!(
                r#"<definedNames xmlns="{SPREADSHEET_MAIN_NS}">
                    <definedName name="GlobalRange">'Tail'!$A$1</definedName>
                    <definedName name="ManagedPrintArea" localSheetId="1">'Managed'!$A$1:$B$2</definedName>
                    <definedName name="TailLocal" localSheetId="2">'Tail'!$C$3</definedName>
                </definedNames>"#
            ),
            &source_order,
        )?;
        let output_names = defined_names_from_xml(
            &format!(
                r#"<definedNames xmlns="{SPREADSHEET_MAIN_NS}">
                    <definedName name="GlobalRange">'Tail'!$A$1</definedName>
                    <definedName name="TailLocal" localSheetId="1">'Tail'!$C$3</definedName>
                </definedNames>"#
            ),
            &output_order,
        )?;
        let source = WorkbookPreservationSnapshot {
            sheet_order: source_order,
            defined_names: source_names,
            ..WorkbookPreservationSnapshot::default()
        };
        let output = WorkbookPreservationSnapshot {
            sheet_order: output_order,
            defined_names: output_names,
            ..WorkbookPreservationSnapshot::default()
        };
        let plan = defined_name_plan(
            vec![
                EditOperation::DeleteSheet {
                    name: "Managed".to_owned(),
                },
                EditOperation::CreateSheetAt {
                    name: "Managed".to_owned(),
                    index: 2,
                },
            ],
            [(
                "Managed".to_owned(),
                [PreservationRequirement::DefinedNames].into(),
            )]
            .into_iter()
            .collect(),
        );

        validate_preserved_defined_names(&source, &output, &plan)
    }

    #[test]
    fn defined_name_drop_allowance_does_not_waive_other_names() {
        let source = WorkbookPreservationSnapshot {
            sheet_order: vec!["Managed".to_owned(), "Other".to_owned()],
            defined_names: vec![
                defined_name(Some("Managed"), "ManagedLocal", "'Managed'!$A$1"),
                defined_name(Some("Other"), "OtherLocal", "'Other'!$B$2"),
                defined_name(None, "GlobalRange", "'Other'!$C$3"),
            ],
            ..WorkbookPreservationSnapshot::default()
        };
        let output = WorkbookPreservationSnapshot {
            sheet_order: vec!["Other".to_owned(), "Managed".to_owned()],
            defined_names: vec![
                defined_name(Some("Other"), "OtherLocal", "'Other'!$B$9"),
                defined_name(None, "GlobalRange", "'Other'!$C$3"),
            ],
            ..WorkbookPreservationSnapshot::default()
        };
        let plan = defined_name_plan(
            vec![
                EditOperation::DeleteSheet {
                    name: "Managed".to_owned(),
                },
                EditOperation::CreateSheetAt {
                    name: "Managed".to_owned(),
                    index: 1,
                },
            ],
            [(
                "Managed".to_owned(),
                [PreservationRequirement::DefinedNames].into(),
            )]
            .into_iter()
            .collect(),
        );

        assert!(validate_preserved_defined_names(&source, &output, &plan).is_err());
    }

    #[test]
    fn defined_names_on_deleted_sheet_require_an_explicit_scoped_allowance() {
        let source = WorkbookPreservationSnapshot {
            sheet_order: vec!["Managed".to_owned(), "Other".to_owned()],
            defined_names: vec![defined_name(
                Some("Managed"),
                "ManagedLocal",
                "'Managed'!$A$1",
            )],
            ..WorkbookPreservationSnapshot::default()
        };
        let output = WorkbookPreservationSnapshot {
            sheet_order: vec!["Other".to_owned(), "Managed".to_owned()],
            ..WorkbookPreservationSnapshot::default()
        };
        let plan = defined_name_plan(
            vec![
                EditOperation::DeleteSheet {
                    name: "Managed".to_owned(),
                },
                EditOperation::CreateSheetAt {
                    name: "Managed".to_owned(),
                    index: 1,
                },
            ],
            BTreeMap::new(),
        );

        assert!(validate_preserved_defined_names(&source, &output, &plan).is_err());
    }

    #[test]
    fn defined_name_reassigned_to_a_different_sheet_scope_is_rejected() {
        let source = WorkbookPreservationSnapshot {
            sheet_order: vec!["Before".to_owned(), "Managed".to_owned(), "Tail".to_owned()],
            defined_names: vec![defined_name(Some("Tail"), "TailLocal", "'Tail'!$A$1")],
            ..WorkbookPreservationSnapshot::default()
        };
        let output = WorkbookPreservationSnapshot {
            sheet_order: vec!["Before".to_owned(), "Managed".to_owned(), "Tail".to_owned()],
            defined_names: vec![defined_name(Some("Managed"), "TailLocal", "'Tail'!$A$1")],
            ..WorkbookPreservationSnapshot::default()
        };
        let plan = defined_name_plan(
            vec![
                EditOperation::DeleteSheet {
                    name: "Managed".to_owned(),
                },
                EditOperation::CreateSheetAt {
                    name: "Managed".to_owned(),
                    index: 1,
                },
            ],
            [(
                "Managed".to_owned(),
                [PreservationRequirement::DefinedNames].into(),
            )]
            .into_iter()
            .collect(),
        );

        assert!(validate_preserved_defined_names(&source, &output, &plan).is_err());
    }

    #[test]
    fn defined_name_quote_normalization_keeps_references_and_literal_text_strict() -> Result<()> {
        let source = WorkbookPreservationSnapshot {
            sheet_order: vec!["Report".into(), "O'Brien, East".into()],
            defined_names: vec![
                defined_name(None, "Keep", "'Report'!$A$1:$B$50"),
                defined_name(None, "Literal", "\"Report!A1\""),
                defined_name(None, "Escaped", "'O''Brien, East'!$A$1"),
            ],
            ..WorkbookPreservationSnapshot::default()
        };
        let plan = defined_name_plan(Vec::new(), BTreeMap::new());
        let mut output = source.clone();
        output.defined_names[0].element.text = Some("Report!$A$1:$B$50".into());
        validate_preserved_defined_names(&source, &output, &plan)?;
        for (index, changed) in [
            (0, "Report!$A$1:$B$49"),
            (1, "\"'Report'!A1\""),
            (2, "'O''Brien, West'!$A$1"),
        ] {
            let mut damaged = output.clone();
            damaged.defined_names[index].element.text = Some(changed.into());
            assert!(validate_preserved_defined_names(&source, &damaged, &plan).is_err());
        }
        Ok(())
    }

    #[test]
    fn print_area_preserves_absolute_layout_through_openpyxl_row_edits() -> Result<()> {
        let source = WorkbookPreservationSnapshot {
            sheet_order: vec!["Report".to_owned()],
            defined_names: vec![defined_name(
                Some("Report"),
                "_xlnm.Print_Area",
                "'Report'!$A$1:$B$50",
            )],
            ..WorkbookPreservationSnapshot::default()
        };
        let plan = defined_name_plan(
            vec![
                EditOperation::DeleteRows {
                    sheet: "Report".into(),
                    first_row: 30,
                    count: 1,
                },
                EditOperation::InsertRows {
                    sheet: "Report".into(),
                    first_row: 30,
                    count: 2,
                },
            ],
            BTreeMap::new(),
        );
        validate_preserved_defined_names(&source, &source, &plan)?;
        let mut unquoted = source.clone();
        unquoted.defined_names[0].element.text = Some("Report!$A$1:$B$50".into());
        validate_preserved_defined_names(&source, &unquoted, &plan)?;
        unquoted.defined_names[0].element.text = Some("Other!$A$1:$B$50".into());
        assert!(validate_preserved_defined_names(&source, &unquoted, &plan).is_err());
        let mut damaged = source.clone();
        damaged.defined_names[0].element.text = Some("'Report'!$A$1:$B$49".into());
        assert!(validate_preserved_defined_names(&source, &damaged, &plan).is_err());
        damaged.defined_names.clear();
        assert!(validate_preserved_defined_names(&source, &damaged, &plan).is_err());
        // The UMYA adapter keeps its prior, independently checked deletion
        // semantics; the Openpyxl fix must not accept either result loosely.
        let mut adjusted = source.clone();
        adjusted.defined_names[0].element.text = Some("'Report'!$A$1:$B$49".into());
        validate_preserved_defined_names_with_print_area_policy(&source, &adjusted, &plan, true)?;
        assert!(validate_preserved_defined_names_with_print_area_policy(
            &source, &source, &plan, true
        )
        .is_err());
        Ok(())
    }

    #[test]
    fn explicitly_requested_print_area_is_checked_by_its_operation_readback() -> Result<()> {
        let source = WorkbookPreservationSnapshot {
            sheet_order: vec!["Report".to_owned()],
            defined_names: vec![defined_name(
                Some("Report"),
                "_xlnm.Print_Area",
                "'Report'!$A$1:$B$2",
            )],
            ..WorkbookPreservationSnapshot::default()
        };
        let output = WorkbookPreservationSnapshot {
            sheet_order: vec!["Report".to_owned()],
            defined_names: vec![defined_name(
                Some("Report"),
                "_xlnm.Print_Area",
                "'Report'!$C$3:$D$4",
            )],
            ..WorkbookPreservationSnapshot::default()
        };
        let plan = defined_name_plan(
            vec![EditOperation::SetPageSettings {
                sheet: "Report".to_owned(),
                settings: crate::PageSettings {
                    print_area: Some("C3:D4".to_owned()),
                    ..crate::PageSettings::default()
                },
            }],
            BTreeMap::new(),
        );

        validate_preserved_defined_names(&source, &output, &plan)
    }

    #[test]
    fn filter_database_names_are_checked_against_validated_auto_filter_ranges() -> Result<()> {
        let source = WorkbookPreservationSnapshot {
            sheet_order: vec!["Other".to_owned(), "History".to_owned()],
            defined_names: vec![
                defined_name(
                    Some("Other"),
                    "_xlnm._FilterDatabase",
                    "'Other'!$A$1:$Q$2393",
                ),
                defined_name(
                    Some("History"),
                    "_xlnm._FilterDatabase",
                    "'History'!$A$1:$L$10",
                ),
            ],
            auto_filters: vec![
                ("Other".to_owned(), auto_filter("A1:Q2393")),
                ("History".to_owned(), auto_filter("A1:L10")),
            ],
            ..WorkbookPreservationSnapshot::default()
        };
        let output = WorkbookPreservationSnapshot {
            sheet_order: vec!["History".to_owned(), "Other".to_owned()],
            defined_names: vec![
                defined_name(
                    Some("History"),
                    "_xlnm._FilterDatabase",
                    "'History'!$A$1:$M$2",
                ),
                defined_name(Some("Other"), "_xlnm._FilterDatabase", "Other!A1:Q2393"),
            ],
            auto_filters: vec![
                ("History".to_owned(), auto_filter("A1:M2")),
                ("Other".to_owned(), auto_filter("A1:Q2393")),
            ],
            ..WorkbookPreservationSnapshot::default()
        };
        let mut plan = defined_name_plan(
            vec![
                EditOperation::DeleteSheet {
                    name: "History".to_owned(),
                },
                EditOperation::CreateSheetAt {
                    name: "History".to_owned(),
                    index: 0,
                },
                EditOperation::SetAutoFilter {
                    sheet: "History".to_owned(),
                    range: Some("A1:M2".to_owned()),
                },
            ],
            [(
                "History".to_owned(),
                [PreservationRequirement::DefinedNames].into(),
            )]
            .into_iter()
            .collect(),
        );
        plan.preserve.insert(PreservationRequirement::AutoFilter);

        validate_preserved_defined_names(&source, &output, &plan)?;

        let mut damaged = output.clone();
        damaged.defined_names[1].element.text = Some("Other!A1:Q2392".to_owned());
        assert!(validate_preserved_defined_names(&source, &damaged, &plan).is_err());
        Ok(())
    }

    #[test]
    fn xf_zero_probe_expands_self_closing_sheet_data() -> Result<()> {
        let examples = [
            format!(r#"<worksheet xmlns="{SPREADSHEET_MAIN_NS}"><sheetData/></worksheet>"#),
            format!(r#"<worksheet xmlns:x="{SPREADSHEET_MAIN_NS}"><x:sheetData /></worksheet>"#),
        ];

        for xml in examples {
            let (normalized, probe) = append_xf_zero_probe(&xml)?;
            let document = roxmltree::Document::parse(&normalized)?;
            let sheet_data = document
                .descendants()
                .find(|node| {
                    node.is_element()
                        && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
                        && node.tag_name().name() == "sheetData"
                })
                .context("normalized worksheet has no sheetData")?;
            let row = sheet_data
                .children()
                .find(|node| {
                    node.is_element()
                        && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
                        && node.tag_name().name() == "row"
                })
                .context("normalized sheetData has no probe row")?;
            assert_eq!(row.attribute("r"), Some("1048576"));
            let cell = row
                .children()
                .find(|node| {
                    node.is_element()
                        && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
                        && node.tag_name().name() == "c"
                })
                .context("probe row has no cell")?;
            assert_eq!(cell.attribute("r"), Some(probe.as_str()));
        }
        Ok(())
    }

    #[test]
    fn implicit_xf_zero_properties_are_visible_to_umya_expected_style_reader() -> Result<()> {
        let source = ScratchFile::create(&std::env::temp_dir(), "implicit-xf0-source")?;
        let mut workbook = rust_xlsxwriter::Workbook::new();
        workbook.add_worksheet().write_string(4, 10, "value")?;
        workbook.save(source.path())?;

        let styled_source =
            ScratchFile::create(&std::env::temp_dir(), "implicit-xf0-styled-source")?;
        rewrite_test_zip_part(
            source.path(),
            styled_source.path(),
            "xl/styles.xml",
            |xml| add_vertical_center_to_xf_zero(xml),
        )?;

        let source_umya = crate::open_xlsx(styled_source.path())?;
        let source_style = style_at(&source_umya, "Sheet1", "K5")?;
        assert!(source_style.alignment().is_none());

        let explicit_style_zero =
            ScratchFile::create(&std::env::temp_dir(), "explicit-xf0-reader-copy")?;
        let probes = materialize_implicit_style_zero(
            styled_source.path(),
            explicit_style_zero.path(),
            None,
        )?;
        let normalized_umya = crate::open_xlsx(explicit_style_zero.path())?;
        let normalized_style = style_at(&normalized_umya, "Sheet1", "K5")?;
        assert_eq!(
            normalized_style.alignment().unwrap().vertical(),
            &umya_spreadsheet::VerticalAlignmentValues::Center
        );
        let probe = probes.get("Sheet1").unwrap();
        let absent_cell_style = style_at(&normalized_umya, "Sheet1", probe)?;
        assert_eq!(
            absent_cell_style.alignment().unwrap().vertical(),
            &umya_spreadsheet::VerticalAlignmentValues::Center
        );

        let inherited_source =
            ScratchFile::create(&std::env::temp_dir(), "implicit-xf0-dimension-source")?;
        rewrite_test_zip_part(
            styled_source.path(),
            inherited_source.path(),
            "xl/worksheets/sheet1.xml",
            add_test_row_and_column_styles,
        )?;
        let plan = ExcelEditPlan {
            request_id: "missing-source-cell-xf0".to_owned(),
            input: inherited_source.path().to_owned(),
            output: inherited_source.path().with_extension("out.xlsx"),
            format: WorkbookFormat::Xlsx,
            workbook: crate::WorkbookProfile {
                format: WorkbookFormat::Xlsx,
                inventory_complete: true,
                features_present: BTreeSet::new(),
            },
            operations: vec![EditOperation::ImportRange {
                source_workbook: inherited_source.path().to_owned(),
                source_sheet: "Sheet1".to_owned(),
                source_range: "AB4".to_owned(),
                target_sheet: "Target".to_owned(),
                target_start: "A1".to_owned(),
                copy_values: false,
                copy_formulas: false,
                style_mode: RangeStyleMode::Full,
                copy_comments: false,
                copy_merges: false,
                copy_row_heights: false,
                copy_column_widths: false,
                copy_row_hidden: false,
                copy_column_hidden: false,
                copy_outline_levels: false,
                copy_all_row_dimensions: false,
                copy_all_column_dimensions: false,
                materialize_blank_cells: false,
                hide_zero: false,
            }],
            preserve: BTreeSet::new(),
            drop_allowed: BTreeMap::new(),
        };
        let expected = expected_import_styles(&plan, false)?;
        assert_eq!(
            expected[&(String::from("Target"), String::from("A1"))]
                .alignment()
                .unwrap()
                .vertical(),
            &umya_spreadsheet::VerticalAlignmentValues::Center
        );
        Ok(())
    }

    #[test]
    fn detects_stored_content_in_merged_non_anchor_cells() -> Result<()> {
        let xml = format!(
            r#"<worksheet xmlns="{SPREADSHEET_MAIN_NS}"><sheetData>
                <row r="5"><c r="A5" t="s"><v>1</v></c></row>
                <row r="10"><c r="A10" t="s"><v>34</v></c><c r="B10" s="2"/></row>
            </sheetData><mergeCells count="1"><mergeCell ref="A5:A26"/></mergeCells></worksheet>"#
        );
        let cells = non_anchor_payload_cells("Sheet1", &xml)?;
        assert_eq!(cells, vec![("Sheet1".to_owned(), "A10".to_owned())]);
        assert_eq!(
            merged_payload_cells_in_range(cells.clone(), "Sheet1", "A10")?,
            cells
        );
        assert!(merged_payload_cells_in_range(cells.clone(), "Sheet1", "A5:A9")?.is_empty());
        assert!(merged_payload_cells_in_range(cells, "Other", "A5:A26")?.is_empty());
        Ok(())
    }

    #[test]
    fn per_sheet_snapshot_comparison_ignores_sheet_order_only() {
        let source = vec![
            ("使用说明".to_owned(), vec![1]),
            ("核查表校验结果".to_owned(), vec![2, 3]),
        ];
        // Reordered worksheets with identical per-sheet content match.
        let reordered = vec![
            ("核查表校验结果".to_owned(), vec![2, 3]),
            ("使用说明".to_owned(), vec![1]),
        ];
        assert!(per_sheet_entries_match(&source, &reordered));
        // Adding a planned worksheet must not make preserved metadata on the
        // pre-existing worksheets fail validation.
        let with_added_sheet = vec![
            ("核查表校验结果".to_owned(), vec![2, 3]),
            ("使用说明".to_owned(), vec![1]),
            ("新追加工作表".to_owned(), vec![4]),
        ];
        assert!(per_sheet_entries_match(&source, &with_added_sheet));
        // Changed per-sheet content still fails.
        let changed = vec![
            ("核查表校验结果".to_owned(), vec![2, 4]),
            ("使用说明".to_owned(), vec![1]),
        ];
        assert!(!per_sheet_entries_match(&source, &changed));
        // A dropped worksheet still fails.
        assert!(!per_sheet_entries_match(&source, &reordered[0..1].to_vec()));
    }

    #[test]
    fn relationship_snapshot_allows_planned_additions_but_preserves_existing_entries() {
        let relation = |target: &str| CanonicalXmlElement {
            name: "Relationships:Relationship".to_owned(),
            attributes: vec![(String::new(), "Target".to_owned(), target.to_owned())],
            text: None,
            children: Vec::new(),
        };
        let source = vec![(
            "xl/_rels/workbook.xml.rels".to_owned(),
            vec![relation("worksheets/sheet1.xml")],
        )];
        let with_planned_sheet = vec![
            (
                "xl/_rels/workbook.xml.rels".to_owned(),
                vec![
                    relation("worksheets/sheet1.xml"),
                    relation("worksheets/sheet2.xml"),
                ],
            ),
            (
                "xl/worksheets/_rels/sheet2.xml.rels".to_owned(),
                vec![relation("../comments2.xml")],
            ),
        ];
        assert!(relationships_preserved(&source, &with_planned_sheet, false));

        let changed_existing_target = vec![(
            "xl/_rels/workbook.xml.rels".to_owned(),
            vec![
                relation("worksheets/replaced.xml"),
                relation("worksheets/sheet2.xml"),
            ],
        )];
        assert!(!relationships_preserved(
            &source,
            &changed_existing_target,
            false
        ));
        assert!(!relationships_preserved(&source, &[], false));
    }

    #[test]
    fn relationship_snapshot_allows_only_calc_chain_invalidation_for_formula_edits() {
        let relationship = |kind: &str, target: &str| CanonicalXmlElement {
            name: "Relationships:Relationship".to_owned(),
            attributes: vec![
                (String::new(), "Type".to_owned(), kind.to_owned()),
                (String::new(), "Target".to_owned(), target.to_owned()),
            ],
            text: None,
            children: Vec::new(),
        };
        let source = vec![(
            "xl/_rels/workbook.xml.rels".to_owned(),
            vec![
                relationship(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                    "worksheets/sheet1.xml",
                ),
                relationship(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain",
                    "calcChain.xml",
                ),
            ],
        )];
        let output_without_calc_chain = vec![(
            "xl/_rels/workbook.xml.rels".to_owned(),
            vec![relationship(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                "worksheets/sheet1.xml",
            )],
        )];

        assert!(!relationships_preserved(
            &source,
            &output_without_calc_chain,
            false
        ));
        assert!(relationships_preserved(
            &source,
            &output_without_calc_chain,
            true
        ));

        let output_without_sheet = vec![(
            "xl/_rels/workbook.xml.rels".to_owned(),
            vec![relationship(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain",
                "calcChain.xml",
            )],
        )];
        assert!(!relationships_preserved(
            &source,
            &output_without_sheet,
            true
        ));
    }

    fn sheet_dump(name: &str, merges: &[&str]) -> SheetDump {
        SheetDump {
            name: name.to_owned(),
            values: BTreeMap::new(),
            formulas: BTreeMap::new(),
            formula_status: "ok".to_owned(),
            merges: merges.iter().map(|merge| merge.to_string()).collect(),
            merge_status: "ok".to_owned(),
            comments: BTreeMap::new(),
            comments_status: "ok".to_owned(),
            conditional_formatting: Vec::new(),
            conditional_formatting_status: "ok".to_owned(),
            data_validations: Vec::new(),
            data_validations_status: "ok".to_owned(),
        }
    }

    fn exemption_plan(
        directory: &Path,
        operations: Vec<EditOperation>,
        allowance_sheet: Option<&str>,
    ) -> ExcelEditPlan {
        let input = directory.join("input.xlsx");
        std::fs::write(&input, b"original workbook bytes").unwrap();
        let mut plan = ExcelEditPlan {
            request_id: "payload-allowance-test".to_owned(),
            input,
            output: directory.join("output.xlsx"),
            format: WorkbookFormat::Xlsx,
            workbook: crate::WorkbookProfile {
                format: WorkbookFormat::Xlsx,
                inventory_complete: true,
                features_present: BTreeSet::new(),
            },
            operations,
            preserve: [PreservationRequirement::UnmodifiedPackageParts]
                .into_iter()
                .collect(),
            drop_allowed: BTreeMap::new(),
        };
        if let Some(sheet) = allowance_sheet {
            plan.drop_allowed.insert(
                sheet.to_owned(),
                [PreservationRequirement::MergedNonAnchorPayloads]
                    .into_iter()
                    .collect(),
            );
        }
        plan
    }

    fn exemption_test_directory(label: &str) -> PathBuf {
        let directory = std::env::temp_dir().join(format!(
            "excel-editor-payload-allowance-{label}-{}",
            std::process::id()
        ));
        std::fs::create_dir_all(&directory).unwrap();
        directory
    }

    #[test]
    fn payload_allowance_exempts_only_outside_operation_rectangles() -> Result<()> {
        let directory = exemption_test_directory("preflight");
        let operations = vec![
            EditOperation::ImportRange {
                source_workbook: directory.join("source.xlsx"),
                source_sheet: "模板".to_owned(),
                source_range: "A1:M10".to_owned(),
                target_sheet: "汇总".to_owned(),
                target_start: "A1".to_owned(),
                copy_values: true,
                copy_formulas: true,
                style_mode: RangeStyleMode::Basic,
                copy_comments: false,
                copy_merges: false,
                copy_row_heights: false,
                copy_column_widths: false,
                copy_row_hidden: false,
                copy_column_hidden: false,
                copy_outline_levels: false,
                copy_all_row_dimensions: false,
                copy_all_column_dimensions: false,
                materialize_blank_cells: false,
                hide_zero: false,
            },
            EditOperation::SetCellValue {
                sheet: "其他".to_owned(),
                cell: "A1".to_owned(),
                value: crate::CellValue::Text("unrelated".to_owned()),
            },
        ];
        let plan = exemption_plan(&directory, operations, Some("汇总"));

        // Payload on an allowed sheet outside the A1:M10 import rectangle.
        assert_eq!(
            offending_target_merged_payload(&plan, vec![("汇总".to_owned(), "B20".to_owned())]),
            None
        );
        // The same payload one row inside the import rectangle stays protected.
        assert_eq!(
            offending_target_merged_payload(&plan, vec![("汇总".to_owned(), "M10".to_owned())]),
            Some(("汇总".to_owned(), "M10".to_owned()))
        );
        // A payload on a worksheet without the allowance stays protected.
        assert_eq!(
            offending_target_merged_payload(&plan, vec![("其他".to_owned(), "B2".to_owned())]),
            Some(("其他".to_owned(), "B2".to_owned()))
        );
        Ok(())
    }

    #[test]
    fn readback_exemption_requires_allowance_and_unchanged_merge() {
        let source = sheet_dump("汇总", &["A1:C1"]);
        let output = sheet_dump("汇总", &["A1:C1"]);
        let operations = vec![EditOperation::SetCellValue {
            sheet: "汇总".to_owned(),
            cell: "F5".to_owned(),
            value: crate::CellValue::Text("unrelated".to_owned()),
        }];
        let directory = exemption_test_directory("readback");
        let mut plan = exemption_plan(&directory, operations, None);

        // Without the allowance nothing is exempt, even for merged members.
        assert!(!merged_non_anchor_payload_loss_exempt(
            &plan, &source, &output, "B1"
        ));
        assert_eq!(
            non_anchor_merge_containing(&source, "B1"),
            Some("A1:C1".to_owned())
        );
        assert_eq!(non_anchor_merge_containing(&source, "A1"), None);
        assert_eq!(non_anchor_merge_containing(&source, "D4"), None);

        plan.drop_allowed.insert(
            "汇总".to_owned(),
            [PreservationRequirement::MergedNonAnchorPayloads]
                .into_iter()
                .collect(),
        );
        assert!(merged_non_anchor_payload_loss_exempt(
            &plan, &source, &output, "B1"
        ));

        // A changed merge set drops the exemption; the strict merge comparison
        // reports that change separately.
        let rewritten = sheet_dump("汇总", &["A1:D1"]);
        assert!(!merged_non_anchor_payload_loss_exempt(
            &plan, &source, &rewritten, "B1"
        ));
    }

    fn add_test_row_and_column_styles(xml: &str) -> Result<String> {
        let document = roxmltree::Document::parse(xml)?;
        let sheet_data = document
            .descendants()
            .find(|node| {
                node.is_element()
                    && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
                    && node.tag_name().name() == "sheetData"
            })
            .context("test worksheet has no sheetData")?;
        let first_row = sheet_data
            .children()
            .find(|node| node.is_element() && node.tag_name().name() == "row")
            .context("test worksheet has no row")?;
        let mut result = xml.to_owned();
        result.insert_str(
            first_row.range().start,
            "<row xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" r=\"4\" s=\"0\" customFormat=\"1\"/>",
        );
        let document = roxmltree::Document::parse(&result)?;
        let sheet_data = document
            .descendants()
            .find(|node| {
                node.is_element()
                    && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
                    && node.tag_name().name() == "sheetData"
            })
            .context("test worksheet has no sheetData after row insertion")?;
        result.insert_str(
            sheet_data.range().start,
            "<cols xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><col min=\"1\" max=\"28\" style=\"0\"/></cols>",
        );
        Ok(result)
    }

    fn add_vertical_center_to_xf_zero(styles_xml: &str) -> Result<String> {
        let document = roxmltree::Document::parse(styles_xml)?;
        let cell_xfs = document
            .descendants()
            .find(|node| {
                node.is_element()
                    && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
                    && node.tag_name().name() == "cellXfs"
            })
            .context("test workbook has no cellXfs")?;
        let xf = cell_xfs
            .children()
            .find(|node| {
                node.is_element()
                    && node.tag_name().namespace() == Some(SPREADSHEET_MAIN_NS)
                    && node.tag_name().name() == "xf"
            })
            .context("test workbook has no default cellXf")?;
        let range = xf.range();
        let bytes = styles_xml.as_bytes();
        let start_tag_length = xml_start_tag_length(&bytes[range.start..])
            .context("find test cellXf start-tag boundary")?;
        let start_tag_end = range.start + start_tag_length;
        let start_tag = &styles_xml[range.start..start_tag_end];
        if start_tag.ends_with("/>") {
            let mut replacement = start_tag[..start_tag.len() - 2].to_owned();
            replacement.push('>');
            replacement.push_str("<alignment vertical=\"center\"/></xf>");
            let mut output = String::with_capacity(styles_xml.len() + 42);
            output.push_str(&styles_xml[..range.start]);
            output.push_str(&replacement);
            output.push_str(&styles_xml[range.end..]);
            Ok(output)
        } else {
            let mut output = String::with_capacity(styles_xml.len() + 32);
            output.push_str(&styles_xml[..start_tag_end]);
            output.push_str("<alignment vertical=\"center\"/>");
            output.push_str(&styles_xml[start_tag_end..]);
            Ok(output)
        }
    }

    fn rewrite_test_zip_part<F>(
        source: &Path,
        output: &Path,
        part_name: &str,
        rewrite: F,
    ) -> Result<()>
    where
        F: FnOnce(&str) -> Result<String>,
    {
        let mut archive = zip::ZipArchive::new(File::open(source)?)?;
        let mut writer = zip::ZipWriter::new(File::create(output)?);
        let mut rewrite = Some(rewrite);
        for index in 0..archive.len() {
            let mut entry = archive.by_index(index)?;
            let name = entry.name().to_owned();
            let is_directory = entry.is_dir();
            let options =
                zip::write::SimpleFileOptions::default().compression_method(entry.compression());
            if is_directory {
                writer.add_directory(name, options)?;
                continue;
            }
            if name == part_name {
                let mut bytes = Vec::new();
                entry.read_to_end(&mut bytes)?;
                let xml = std::str::from_utf8(&bytes)?;
                writer.start_file(name, options)?;
                writer.write_all(
                    rewrite
                        .take()
                        .context("test ZIP part rewrite was already consumed")?(
                        xml
                    )?
                    .as_bytes(),
                )?;
            } else {
                writer.start_file(name, options)?;
                std::io::copy(&mut entry, &mut writer)?;
            }
        }
        anyhow::ensure!(rewrite.is_none(), "test ZIP part {part_name} missing");
        writer.finish()?;
        Ok(())
    }

    #[test]
    fn imported_merged_anchor_style_includes_openpyxl_perimeter_borders() -> Result<()> {
        let mut workbook = umya_spreadsheet::new_file();
        let worksheet = workbook.sheet_by_name_mut("Sheet1").unwrap();
        worksheet.add_merge_cells("A1:B2");
        worksheet
            .cell_mut("A1")
            .style_mut()
            .borders_mut()
            .top_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Thin);
        worksheet
            .cell_mut("B2")
            .style_mut()
            .borders_mut()
            .right_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Thin);
        worksheet
            .cell_mut("B2")
            .style_mut()
            .borders_mut()
            .bottom_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Double);

        let style = style_at(&workbook, "Sheet1", "A1")?;
        let projected = project_import_style_for_openpyxl_merge(
            &workbook,
            workbook.sheet_by_name("Sheet1").unwrap(),
            "A1",
            &style,
            RangeStyleMode::Full,
            true,
        )?;
        let borders = projected
            .borders()
            .context("projected style has no borders")?;
        assert_eq!(
            borders.bottom().style(),
            &umya_spreadsheet::BorderStyleValues::Double
        );
        assert_eq!(
            borders.right().style(),
            &umya_spreadsheet::BorderStyleValues::Thin
        );
        assert_eq!(
            borders.top().style(),
            &umya_spreadsheet::BorderStyleValues::Thin
        );
        Ok(())
    }

    #[test]
    fn merged_style_readback_treats_only_non_anchor_cells_as_normalized() {
        let mut source = umya_spreadsheet::new_file();
        let source_sheet = source.sheet_by_name_mut("Sheet1").unwrap();
        source_sheet.add_merge_cells("A1:I1");
        source_sheet
            .cell_mut("A1")
            .style_mut()
            .borders_mut()
            .top_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Thin);
        source_sheet
            .cell_mut("A1")
            .style_mut()
            .borders_mut()
            .bottom_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Thin);
        source_sheet
            .cell_mut("I1")
            .style_mut()
            .borders_mut()
            .right_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Thin);
        source_sheet
            .cell_mut("I1")
            .style_mut()
            .borders_mut()
            .bottom_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Double);
        source_sheet
            .cell_mut("G1")
            .style_mut()
            .borders_mut()
            .bottom_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Double);

        let mut output = umya_spreadsheet::new_file();
        let output_sheet = output.sheet_by_name_mut("Sheet1").unwrap();
        output_sheet.add_merge_cells("A1:I1");
        output_sheet
            .cell_mut("A1")
            .style_mut()
            .borders_mut()
            .top_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Thin);
        output_sheet
            .cell_mut("A1")
            .style_mut()
            .borders_mut()
            .bottom_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Thin);
        output_sheet
            .cell_mut("I1")
            .style_mut()
            .borders_mut()
            .right_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Thin);

        // G1 inherits top/bottom from the anchor. The source bottom-right
        // cell's conflicting raw bottom border is ignored because the anchor
        // already defines that side.
        assert_eq!(
            merged_member_effective_borders_equal(source_sheet, output_sheet, "G1"),
            Some(true)
        );
        // The anchor remains under the full style comparison.
        assert_eq!(
            merged_member_effective_borders_equal(source_sheet, output_sheet, "A1"),
            None
        );
        // The right edge must still match: the anchor leaves it empty, so
        // openpyxl fills it from the bottom-right cell.
        output_sheet
            .cell_mut("I1")
            .style_mut()
            .borders_mut()
            .right_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Double);
        assert_eq!(
            merged_member_effective_borders_equal(source_sheet, output_sheet, "I1"),
            Some(false)
        );
        assert_eq!(
            merged_member_effective_borders_equal(source_sheet, output_sheet, "J1"),
            None
        );
    }

    #[test]
    fn merged_anchor_readback_accepts_materialized_perimeter_and_empty_fill() {
        let mut source = umya_spreadsheet::new_file();
        let source_sheet = source.sheet_by_name_mut("Sheet1").unwrap();
        source_sheet.add_merge_cells("A1:A2");
        source_sheet
            .cell_mut("A1")
            .style_mut()
            .borders_mut()
            .top_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Medium);
        source_sheet
            .cell_mut("A1")
            .style_mut()
            .borders_mut()
            .right_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Thin);
        source_sheet
            .cell_mut("A2")
            .style_mut()
            .borders_mut()
            .bottom_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Thin);
        source_sheet
            .cell_mut("A1")
            .style_mut()
            .fill_mut()
            .pattern_fill_mut()
            .set_pattern_type(umya_spreadsheet::PatternValues::None);

        let mut output = umya_spreadsheet::new_file();
        let output_sheet = output.sheet_by_name_mut("Sheet1").unwrap();
        output_sheet.add_merge_cells("A1:A2");
        output_sheet
            .cell_mut("A1")
            .style_mut()
            .borders_mut()
            .top_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Medium);
        output_sheet
            .cell_mut("A1")
            .style_mut()
            .borders_mut()
            .right_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Thin);
        // openpyxl moves the merged range's bottom edge onto the anchor.
        output_sheet
            .cell_mut("A1")
            .style_mut()
            .borders_mut()
            .bottom_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Thin);

        let source_style = source_sheet.cell("A1").unwrap().style();
        let output_style = output_sheet.cell("A1").unwrap().style();
        assert!(!styles_semantically_equal(source_style, output_style));
        assert!(styles_semantically_equal_except_borders(
            source_style,
            output_style
        ));
        assert_eq!(
            merged_anchor_effective_borders_equal(source_sheet, output_sheet, "A1"),
            Some(true)
        );

        output_sheet
            .cell_mut("A1")
            .style_mut()
            .borders_mut()
            .bottom_mut()
            .set_style(umya_spreadsheet::BorderStyleValues::Double);
        assert_eq!(
            merged_anchor_effective_borders_equal(source_sheet, output_sheet, "A1"),
            Some(false)
        );
    }

    #[test]
    fn packaged_runtime_uses_an_absolute_internal_path_and_never_path_lookup() {
        let config =
            OpenpyxlWorkerConfig::for_product_binary("/usr/bin/pytools", "pytools").unwrap();
        assert_eq!(
            config.python_executable,
            PathBuf::from("/usr/libexec/pytools/openpyxl/runtime/bin/python3")
        );
        assert_eq!(
            config.worker_script,
            PathBuf::from("/usr/libexec/pytools/openpyxl/worker/openpyxl_worker.py")
        );
        assert!(
            OpenpyxlWorkerConfig::for_product_binary("/usr/bin/pytools", "../python").is_none()
        );
    }

    #[test]
    fn capability_is_narrowed_to_implemented_operations_and_semantic_parts() {
        let capability = BackendCapability {
            engine: crate::EngineId::OpenpyxlWorker,
            status: crate::CapabilityStatus::Unverified,
            format: WorkbookFormat::Xlsx,
            operations: [
                EditOperationKind::SetCellValue,
                EditOperationKind::DeleteRows,
            ]
            .into_iter()
            .collect(),
            supported_features: BTreeSet::new(),
            preserved: [
                PreservationRequirement::CellValuesAndTypes,
                PreservationRequirement::Styles,
                PreservationRequirement::PageSettings,
                PreservationRequirement::RowAndColumnDimensions,
                PreservationRequirement::Relationships,
                PreservationRequirement::DefinedNames,
                PreservationRequirement::HeaderFooterText,
                PreservationRequirement::ConditionalFormatting,
                PreservationRequirement::DataValidations,
                PreservationRequirement::UnmodifiedPackageParts,
            ]
            .into_iter()
            .collect(),
            platform: "test".into(),
            evidence: None,
        };
        let backend = OpenpyxlXlsxBackend::build(capability, None).unwrap();
        assert!(backend
            .capability()
            .operations
            .contains(&EditOperationKind::SetCellValue));
        assert!(backend
            .capability()
            .operations
            .contains(&EditOperationKind::DeleteRows));
        assert!(!backend
            .capability()
            .preserved
            .contains(&PreservationRequirement::UnmodifiedPackageParts));
        assert!(backend
            .capability()
            .preserved
            .contains(&PreservationRequirement::Styles));
        assert!(backend
            .capability()
            .preserved
            .contains(&PreservationRequirement::PageSettings));
        assert!(backend
            .capability()
            .preserved
            .contains(&PreservationRequirement::RowAndColumnDimensions));
        assert!(backend
            .capability()
            .preserved
            .contains(&PreservationRequirement::Relationships));
        assert!(backend
            .capability()
            .preserved
            .contains(&PreservationRequirement::DefinedNames));
        assert!(backend
            .capability()
            .preserved
            .contains(&PreservationRequirement::HeaderFooterText));
        assert!(backend
            .capability()
            .preserved
            .contains(&PreservationRequirement::ConditionalFormatting));
        assert!(backend
            .capability()
            .preserved
            .contains(&PreservationRequirement::DataValidations));
        assert!(backend
            .capability()
            .preserved
            .contains(&PreservationRequirement::CellValuesAndTypes));
        assert_eq!(
            backend.capability().status,
            crate::CapabilityStatus::Unsupported
        );
    }

    #[test]
    fn style_only_copy_does_not_exempt_values_formulas_or_comments_from_preservation() {
        let operation = EditOperation::CopyRange {
            source_sheet: "Data".into(),
            source_range: "A1:B2".into(),
            target_sheet: "Data".into(),
            target_start: "D4".into(),
            copy_values: false,
            copy_formulas: false,
            copy_styles: true,
            copy_comments: false,
        };
        let operations = [operation];
        assert!(!cell_value_is_modified("Data", "D4", &operations));
        assert!(!cell_formula_is_modified("Data", "D4", &operations));
        assert!(!cell_comment_is_modified("Data", "D4", &operations));
    }

    #[test]
    fn changing_a_value_does_not_exempt_existing_comment_from_preservation() {
        let operations = [EditOperation::SetCellValue {
            sheet: "Data".into(),
            cell: "A1".into(),
            value: crate::CellValue::Text("replacement".into()),
        }];
        assert!(cell_value_is_modified("Data", "A1", &operations));
        assert!(cell_formula_is_modified("Data", "A1", &operations));
        assert!(!cell_comment_is_modified("Data", "A1", &operations));
    }
}

#[cfg(test)]
mod phase2_metadata_identity_tests {
    use super::*;
    #[test]
    fn metadata_follows_planned_sheet_identity_but_still_rejects_attribute_changes() -> Result<()> {
        let mut plan = ExcelEditPlan {
            request_id: "rename-metadata".into(),
            input: "source.xlsx".into(),
            output: "out.xlsx".into(),
            format: WorkbookFormat::Xlsx,
            workbook: crate::WorkbookProfile {
                format: WorkbookFormat::Xlsx,
                inventory_complete: true,
                features_present: Default::default(),
            },
            operations: vec![EditOperation::RenameSheet {
                old_name: "Old".into(),
                new_name: "New".into(),
            }],
            preserve: Default::default(),
            drop_allowed: Default::default(),
        };
        let source = vec![("Old".to_owned(), "landscape")];
        let order = vec!["Old".to_owned()];
        assert!(per_sheet_entries_match_for_plan(
            &source,
            &[("New".into(), "landscape")],
            &order,
            &plan
        )?);
        assert!(!per_sheet_entries_match_for_plan(
            &source,
            &[("New".into(), "portrait")],
            &order,
            &plan
        )?);
        assert!(!per_sheet_entries_match_for_plan(
            &source,
            &[("Old".into(), "landscape")],
            &order,
            &plan
        )?);
        plan.operations
            .push(EditOperation::DeleteSheet { name: "New".into() });
        let source = vec![("Old".into(), "landscape"), ("Keep".into(), "portrait")];
        let order = vec!["Old".into(), "Keep".into()];
        assert!(per_sheet_entries_match_for_plan(
            &source,
            &[("Keep".into(), "portrait")],
            &order,
            &plan
        )?);
        assert!(!per_sheet_entries_match_for_plan(
            &source,
            &[("Keep".into(), "landscape")],
            &order,
            &plan
        )?);
        assert!(!per_sheet_entries_match_for_plan(
            &source,
            &[],
            &order,
            &plan
        )?);
        Ok(())
    }
}

#[cfg(test)]
mod sheet_rename_formula_reference_tests {
    use super::rewrite_formula_sheet_references;
    use std::collections::BTreeMap;

    #[test]
    fn rewrites_chain_and_case_variant_references_once() {
        let renames = BTreeMap::from([
            ("A".to_owned(), "RenamedA".to_owned()),
            ("B".to_owned(), "A".to_owned()),
        ]);
        assert_eq!(
            rewrite_formula_sheet_references("'B'!$A$1+a!A1+\"b!A1\"", &renames),
            "A!$A$1+RenamedA!A1+\"b!A1\""
        );
    }

    #[test]
    fn rewrites_direct_quoted_and_bare_references_but_not_string_or_external_data() {
        let renames = BTreeMap::from([
            ("Old Data".to_owned(), "New Data".to_owned()),
            ("OldSheet".to_owned(), "Clean".to_owned()),
        ]);
        let formula = "SUM(OldSheet!A1,'Old Data'!$B$2)+\"OldSheet!C3\"+'[Book.xlsx]OldSheet'!D4";
        assert_eq!(
            rewrite_formula_sheet_references(formula, &renames),
            "SUM(Clean!A1,'New Data'!$B$2)+\"OldSheet!C3\"+'[Book.xlsx]OldSheet'!D4"
        );
    }
}
