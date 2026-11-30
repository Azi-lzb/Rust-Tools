//! Use a validated report-475 conversion build and restore VBA for XLSM
//! before publishing.

use anyhow::{Result, ensure};
use std::path::Path;

#[cfg(any(windows, target_os = "linux"))]
pub(crate) use platform::ConverterSession;

pub(crate) fn convert(
    input: &Path,
    output: &Path,
    source: &str,
    target: &str,
    runtime: &mut crate::conversion_engine::ConversionRuntime,
) -> Result<String> {
    ensure!(
        source == "xls" && matches!(target, "xlsx" | "xlsm"),
        "UNSUPPORTED: 独立 Rust 转换仅支持 BIFF8 .xls → .xlsx 或 .xlsm"
    );
    ensure!(
        output
            .extension()
            .is_some_and(|ext| ext.eq_ignore_ascii_case(target)),
        "输出文件扩展名必须与目标格式 .{target} 一致"
    );
    #[cfg(any(windows, target_os = "linux"))]
    {
        platform::convert(input, output, target, &runtime.independent_xls)
    }
    #[cfg(not(any(windows, target_os = "linux")))]
    {
        let _ = (input, runtime);
        anyhow::bail!("该功能需要外部引擎: 当前平台没有经验证的独立 Rust XLS 转换器")
    }
}

#[cfg(any(windows, target_os = "linux"))]
mod platform {
    use crate::conversion::XLS_INDEPENDENT_ENGINE;
    use crate::conversion_engine::{TempDirGuard, unique_temp_dir};
    use crate::file_commit::{create_target_from_candidate, sha256_file, verify_planning_snapshot};
    use anyhow::{Context, Result, bail, ensure};
    use std::{
        env, fs,
        path::{Path, PathBuf},
        process::{Command, Stdio},
        sync::{Arc, Mutex},
        thread,
        time::{Duration, Instant},
    };
    #[cfg(windows)]
    use std::os::windows::{fs::OpenOptionsExt, process::CommandExt};
    #[cfg(target_os = "linux")]
    use std::os::unix::fs::PermissionsExt;
    #[cfg(windows)]
    use windows_sys::Win32::Storage::FileSystem::FILE_SHARE_READ;

    #[cfg(windows)]
    const CONVERTER_NAME: &str = "xlsx-research.exe";
    #[cfg(target_os = "linux")]
    const CONVERTER_NAME: &str = "xlsx-research";
    #[cfg(windows)]
    const CONVERTER_SHA256: &str =
        "76cd36ff4581bc4f0ff46725cabeb467bc7fdbeeac070615eaa6a52eeefac26e";
    #[cfg(windows)]
    const OPTIMIZED_CONVERTER_SHA256: &str =
        "48d82caf6348b8c96e2a141a6cb1dbc54f8d4f8fc9c5dd1637c4858bdfa55ac0";
    #[cfg(target_os = "linux")]
    const CONVERTER_SHA256: &str =
        "16ba45e0b57ae890d7aa38ab65135454801cd4dc8b833072806e58a6365952dc";
    #[cfg(target_os = "linux")]
    const OPTIMIZED_CONVERTER_SHA256: &str =
        "c082d09224e86a2fc7fcd4d8583dfbc71a28d292a73006a0a30dd2eb36f533d5";
    const CONVERTER_TIMEOUT: Duration = Duration::from_secs(300);
    #[cfg(windows)]
    const CREATE_NO_WINDOW: u32 = 0x08000000;

    #[derive(Clone, Default)]
    pub(crate) struct ConverterSession(Arc<Mutex<Option<Arc<VerifiedConverter>>>>);

    impl ConverterSession {
        fn converter(&self) -> Result<(Arc<VerifiedConverter>, bool)> {
            let mut saved = self.0.lock().map_err(|_| anyhow::anyhow!("独立转换器会话锁不可用"))?;
            if let Some(converter) = saved.as_ref() {
                return Ok((Arc::clone(converter), true));
            }
            let converter = Arc::new(VerifiedConverter::start()?);
            *saved = Some(Arc::clone(&converter));
            Ok((converter, false))
        }
    }

    struct VerifiedConverter {
        executable: PathBuf,
        sha256: String,
        // Release the lock before the directory guard removes the executable.
        #[cfg(windows)]
        _read_lock: fs::File,
        directory: TempDirGuard,
    }

    impl VerifiedConverter {
        fn start() -> Result<Self> {
            let source = match env::var_os("RUSTTOOLS_XLS_CONVERTER_EXE") {
                Some(path) => PathBuf::from(path),
                None => env::current_exe()?
                    .with_file_name("workers")
                    .join("xls-converter")
                    .join(CONVERTER_NAME),
            };
            ensure!(
                source.is_absolute() && source.is_file(),
                "该功能需要外部引擎: 请通过 RUSTTOOLS_XLS_CONVERTER_EXE 设置本平台已验证的 ASPOSE RUST CLI 绝对路径"
            );
            let directory = TempDirGuard(unique_temp_dir(&env::temp_dir().canonicalize()?)?);
            #[cfg(target_os = "linux")]
            fs::set_permissions(&directory.0, fs::Permissions::from_mode(0o700))?;
            let executable = directory.0.join(CONVERTER_NAME);
            fs::copy(&source, &executable).context("复制独立 Rust XLS 转换器失败")?;
            #[cfg(target_os = "linux")]
            fs::set_permissions(&executable, fs::Permissions::from_mode(0o500))?;
            // Keep the verified file open without write/delete sharing for
            // the entire batch. The loader and hash reader can both read it.
            #[cfg(windows)]
            let read_lock = fs::File::options()
                .read(true)
                .share_mode(FILE_SHARE_READ)
                .open(&executable)
                .context("锁定独立 Rust XLS 转换器副本失败")?;
            let sha256 = sha256_file(&executable)?;
            ensure!(
                sha256 == CONVERTER_SHA256 || sha256 == OPTIMIZED_CONVERTER_SHA256,
                "该功能需要外部引擎: 独立 Rust XLS 转换器 SHA-256 与已登记的报告 475 构建不符"
            );
            Ok(Self {
                executable,
                sha256,
                #[cfg(windows)]
                _read_lock: read_lock,
                directory,
            })
        }
    }

    pub(super) fn convert(
        input: &Path,
        output: &Path,
        target: &str,
        session: &ConverterSession,
    ) -> Result<String> {
        let started = Instant::now();
        let (converter, converter_session_reused) = session.converter()?;
        let scratch = TempDirGuard(unique_temp_dir(&converter.directory.0)?);
        let source_hash = sha256_file(input)?;
        let staged_input = scratch
            .0
            .join(input.file_name().context("XLS 输入缺少文件名")?);
        // Separate generated files from the source copy and worker executable.
        let candidate_dir = scratch.0.join("output");
        fs::create_dir(&candidate_dir)?;
        let candidate = candidate_dir.join(output.file_name().context("输出缺少文件名")?);
        let converted = if target == "xlsm" {
            candidate.with_extension("xlsx")
        } else {
            candidate.clone()
        };
        fs::copy(input, &staged_input).context("创建 XLS 输入副本失败")?;
        verify_planning_snapshot(&staged_input, Some(&source_hash))?;
        let format = excel_xls_simple::extended_output_extension(&staged_input)
            .context("无效或不受支持的 BIFF8 XLS")?;
        ensure!(
            format != "xlsm" || target == "xlsm",
            "UNSUPPORTED: XLS 含 VBA，请使用自动输出格式或指定 XLSM"
        );
        ensure!(format == target, "UNSUPPORTED: XLS 不含可保留的 VBA，请输出 XLSX");

        let converter_started = Instant::now();
        let mut command = Command::new(&converter.executable);
        #[cfg(windows)]
        command.creation_flags(CREATE_NO_WINDOW);
        let mut child = command
            .arg("convert-xls")
            .arg(&staged_input)
            .arg(&converted)
            .current_dir(&scratch.0)
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn()
            .context("启动独立 Rust XLS 转换器失败")?;
        let status = loop {
            match child.try_wait() {
                Ok(Some(status)) => break status,
                Ok(None) if converter_started.elapsed() < CONVERTER_TIMEOUT => {
                    thread::sleep(Duration::from_millis(25));
                }
                result => {
                    let _ = child.kill();
                    let _ = child.wait();
                    result.context("读取独立 Rust XLS 转换器退出状态失败")?;
                    bail!("独立 Rust XLS 转换器超时（300 秒）");
                }
            }
        };
        ensure!(status.success(), "独立 Rust XLS 转换失败（{status}）");
        let validation_started = Instant::now();
        let source_sheets = excel_reader::verify_readable_workbook(&staged_input)?;
        let candidate_sheets = excel_reader::verify_readable_workbook(&converted)
            .context("独立 Rust XLS 转换的候选文件无法读回")?;
        ensure!(
            candidate_sheets == source_sheets,
            "独立 Rust XLS 转换的候选文件工作表名称或顺序与源文件不一致"
        );
        let mut notices = if target == "xlsm" {
            excel_xls_simple::attach_vba_project(&staged_input, &converted, &candidate)?
        } else {
            Vec::new()
        };
        let corrected_formulas =
            crate::xls_simple_recalc::correct_converted_formulas(&staged_input, &candidate)
                .context("独立 Rust XLS 转换的公式引用校正失败")?;
        let restored_tables = excel_xls_simple::attach_legacy_tables(&staged_input, &candidate)?;
        let recalculation_started = Instant::now();
        let recalculation = match crate::xls_simple_recalc::recalculate_converted_formula_caches(&candidate) {
            Ok(updated) => serde_json::json!({
                "engine": "betteroffice",
                "status": "completed",
                "updated_caches": updated,
            }),
            Err(error) => {
                notices.push(format!("BetterOffice 重算未应用，保留原有缓存：{error:#}"));
                serde_json::json!({
                    "engine": "betteroffice",
                    "status": "retained_source_caches",
                    "updated_caches": 0,
                })
            }
        };
        let publication_started = Instant::now();
        verify_planning_snapshot(&staged_input, Some(&source_hash))?;
        verify_planning_snapshot(input, Some(&source_hash))?;
        let publication = create_target_from_candidate(&candidate, output)?;
        notices.extend(publication.cleanup_warning);
        Ok(serde_json::json!({
            "engine": XLS_INDEPENDENT_ENGINE,
            "status": "converted",
            "converter_sha256": converter.sha256,
            "converter_session_reused": converter_session_reused,
            "vba_preserved": target == "xlsm",
            "corrected_formulas": corrected_formulas,
            "restored_tables": restored_tables,
            "formula_recalculation": recalculation,
            "phase_elapsed_ms": {
                "staging": (converter_started - started).as_secs_f64() * 1000.0,
                "converter": (validation_started - converter_started).as_secs_f64() * 1000.0,
                "validation_and_preservation": (recalculation_started - validation_started).as_secs_f64() * 1000.0,
                "recalculation": (publication_started - recalculation_started).as_secs_f64() * 1000.0,
                "publication": publication_started.elapsed().as_secs_f64() * 1000.0,
            },
            "notices": notices,
        })
        .to_string())
    }
}
