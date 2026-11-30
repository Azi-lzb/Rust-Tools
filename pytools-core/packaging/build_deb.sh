#!/usr/bin/env bash
# Assemble the rusttools deb: a self-contained /opt/rusttools application
# root (Windows-zip-style layout) plus FHS integration entries.
#
#   /opt/rusttools/RustTools          real binary (double-click/terminal entry)
#   /opt/rusttools/config/config.xlsx packaged config; registered as a conffile
#                                     so upgrades never overwrite user edits
#   /opt/rusttools/python/            bundled openpyxl runtime + worker, laid
#                                     out for the ZIP-layout resolver
#   /opt/rusttools/doc/README.md      project documentation
#   /usr/bin/RustTools                symlink -> /opt/rusttools/RustTools
#                                     (/proc/self/exe resolves symlinks, so
#                                     config is found from any launcher)
#   /usr/share/applications/rusttools.desktop  desktop menu entry
#   /usr/share/doc/rusttools/         dpkg documentation convention
#
# Runs inside WSL/Ubuntu (needs cargo-zigbuild + Zig for in-script builds,
# or SKIP_BUILD=1 BINARY=<path> with a prebuilt glibc 2.28 binary; also
# needs objdump and dpkg-deb). Stage-level packaging only: final packaging
# acceptance on Kylin V10/UOS V20 belongs to the project acceptance stage.
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
WORKSPACE="$(cd "$SCRIPT_DIR/../.." && pwd)"
CRATE="pytools-core"
product_version="$(sed -n '/^\[package\][[:space:]]*$/,/^\[/s/^version[[:space:]]*=[[:space:]]*"\([0-9][0-9.]*\)".*$/\1/p' "$WORKSPACE/$CRATE/Cargo.toml")"
[[ "$product_version" =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]] || {
    echo "Unable to read product version from $CRATE/Cargo.toml" >&2; exit 1;
}
VERSION="$product_version-$(date +%Y%m%d)"
TARGET="x86_64-unknown-linux-gnu.2.28"
CARGO_TARGET_DIR="${CARGO_TARGET_DIR:-}"

cd "$WORKSPACE"
branch="$(git branch --show-current)"
case "${PACKAGE_KIND:-test}" in
  release)
    [[ "$branch" == main && "${RELEASE_ACCEPTED:-}" == yes ]] || {
      echo "Release requires main and RELEASE_ACCEPTED=yes after acceptance" >&2; exit 1;
    } ;;
  test) VERSION="$VERSION-test-${branch//\//-}" ;;
  *) echo "PACKAGE_KIND must be test or release" >&2; exit 1 ;;
esac
if [[ -n "${PACKAGE_REVISION:-}" ]]; then
    [[ "$PACKAGE_REVISION" =~ ^[a-z0-9][a-z0-9.+]*$ ]] || { echo "Invalid PACKAGE_REVISION" >&2; exit 1; }
    VERSION="$VERSION.$PACKAGE_REVISION"
fi
case "$branch" in
  feature/business-development) default_target=/mnt/d/RustBuild/pytools-feature ;;
  test/business-coverage) default_target=/mnt/d/RustBuild/pytools-test ;;
  main) default_target=/mnt/d/RustBuild/pytools ;;
  *) [[ -n "$CARGO_TARGET_DIR" ]] || { echo "Set a separate CARGO_TARGET_DIR for this branch" >&2; exit 1; } ;;
esac
CARGO_TARGET_DIR="${CARGO_TARGET_DIR:-$default_target}"
OUT_DIR="${PACKAGE_OUTPUT_DIR:-$CARGO_TARGET_DIR/deb}"

check_output_location() {
    local label="$1" location="$2"
    if [[ "$location" != [eEfF]:* ]]; then
        location="$(realpath -m -- "$location")"
    fi
    case "$location" in
        [eEfF]:*|/mnt/[eEfF]|/mnt/[eEfF]/*)
            printf '%s points to E: or F: (%s). Use D: or a Linux-local directory.\n' "$label" "$location" >&2
            return 1 ;;
    esac
}

check_output_location PACKAGE_OUTPUT_DIR "$OUT_DIR"
check_output_location "Packaging staging directory" /tmp
if [[ "${SKIP_BUILD:-0}" != "1" ]]; then
    check_output_location CARGO_TARGET_DIR "$CARGO_TARGET_DIR"
    check_output_location CARGO_BUILD_BUILD_DIR "${CARGO_BUILD_BUILD_DIR:-$CARGO_TARGET_DIR}"
    check_output_location CARGO_HOME "${CARGO_HOME:-$HOME/.cargo}"
    check_output_location RUSTUP_HOME "${RUSTUP_HOME:-$HOME/.rustup}"
    check_output_location ZIG_GLOBAL_CACHE_DIR "${ZIG_GLOBAL_CACHE_DIR:-${XDG_CACHE_HOME:-$HOME/.cache}/zig}"
    check_output_location ZIG_LOCAL_CACHE_DIR "${ZIG_LOCAL_CACHE_DIR:-$WORKSPACE/.zig-cache}"
    check_output_location TMPDIR "${TMPDIR:-/tmp}"
fi
if [[ "${PACKAGE_USE_DEFAULT_CONFIG:-1}" == 0 && ! -f "$WORKSPACE/config.xlsx" ]]; then
    echo "Project config.xlsx is required when PACKAGE_USE_DEFAULT_CONFIG=0" >&2
    exit 1
fi
STAGING="$(mktemp -d /tmp/rusttools-deb-XXXXXX)"
export CARGO_TARGET_DIR
export PATH="/root/.cargo/bin:/root/.local/bin:$PATH"

if [[ "${SKIP_BUILD:-0}" != "1" ]]; then
    echo "== building $TARGET release =="
    cargo zigbuild --release --offline --locked --target "$TARGET" -p "$CRATE" --bin RustTools
fi

# zigbuild normalizes the ".2.28" suffix onto the base triple directory.
binary="${BINARY:-$CARGO_TARGET_DIR/$TARGET/release/RustTools}"
if [ ! -f "$binary" ]; then
    binary="${BINARY:-$CARGO_TARGET_DIR/x86_64-unknown-linux-gnu/release/RustTools}"
fi
echo "== binary: $binary =="

echo "== checking GLIBC symbol ceiling =="
max_glibc="$(objdump -T "$binary" \
    | { grep -o 'GLIBC_[0-9.]*' || true; } | sed 's/GLIBC_//' \
    | sort -t. -k1,1n -k2,2n -k3,3n | tail -1)"
echo "max GLIBC symbol: $max_glibc"
comparable="$max_glibc"
[[ "$comparable" =~ ^[0-9]+\.[0-9]+$ ]] && comparable="$comparable.0"
if [[ ! "$max_glibc" =~ ^[0-9]+\.[0-9]+(\.[0-9]+)?$ ]] ||
   [[ "$(printf '%s\n' "$comparable" 2.28.0 | sort -V | tail -1)" != "2.28.0" ]]; then
    echo "FAIL: max GLIBC symbol $max_glibc is unknown or exceeds the 2.28 delivery ceiling" >&2
    exit 1
fi

echo "== staging openpyxl runtime (required; failure aborts the deb) =="
# 复用统一暂存脚本：先落位到旧 libexec 布局，再重组为 /opt 自包含布局。
"$WORKSPACE/packaging/openpyxl/stage-runtime.sh" pytools     "${OPENPYXL_RUNTIME_SOURCE:?set OPENPYXL_RUNTIME_SOURCE to the relocatable python runtime root}"     "$STAGING"

echo "== assembling /opt/rusttools application root =="
APP_ROOT="$STAGING/opt/rusttools"
install -d -m 0755 "$APP_ROOT/config" "$APP_ROOT/doc"

install -m 0755 "$binary" "$APP_ROOT/RustTools"

# openpyxl runtime: runtime/ 下含 bin/python3 与 lib，worker 提升到 python/
# 根 —— 正好命中 Rust 侧 ZIP 布局解析的 exe_dir/python + python/runtime/bin。
mv "$STAGING/usr/libexec/pytools/openpyxl" "$APP_ROOT/python"
mv "$APP_ROOT/python/worker/openpyxl_worker.py" "$APP_ROOT/python/openpyxl_worker.py"
mv "$APP_ROOT/python/worker/libreoffice_calc_worker.py" "$APP_ROOT/python/libreoffice_calc_worker.py"
rmdir "$APP_ROOT/python/worker"

bash "$WORKSPACE/packaging/aspose/stage-linux-workers.sh" \
    "${ASPOSE_WORKERS_SOURCE:?set ASPOSE_WORKERS_SOURCE to the published linux-x64 Aspose.Cells and ASPOSE RUST worker root}" "$APP_ROOT"

# 默认与 Windows 一样生成配置模板。只有显式传 0 才打包项目根配置。
# 注册为 conffile 后，配置冲突由 dpkg 提供保留或替换选项。
if [[ "${PACKAGE_USE_DEFAULT_CONFIG:-1}" == 0 ]]; then
    install -m 0644 "$WORKSPACE/config.xlsx" "$APP_ROOT/config/config.xlsx"
    echo "config source: project root config.xlsx"
else
    "$APP_ROOT/RustTools" config-init --path "$APP_ROOT/config/config.xlsx"
    echo "config source: generated blank template (config-init)"
fi

install -m 0644 "$WORKSPACE/README.md" "$APP_ROOT/doc/README.md"

echo "== assembling FHS integration entries =="
install -d -m 0755 "$STAGING/usr/bin" "$STAGING/usr/share/applications" \
    "$STAGING/usr/share/doc/rusttools" "$STAGING/DEBIAN"
ln -s /opt/rusttools/RustTools "$STAGING/usr/bin/RustTools"

cat > "$STAGING/usr/share/applications/rusttools.desktop" <<'EOF'
[Desktop Entry]
Type=Application
Name=RustTools
Comment=通用汇总工具（Rust 版）
Exec=/opt/rusttools/RustTools
Terminal=true
Categories=Office;
EOF

cp "$WORKSPACE/$CRATE/packaging/deb/README" "$STAGING/usr/share/doc/rusttools/README"
cp "$WORKSPACE/docs/TEST_PACKAGE_20261116.md" "$APP_ROOT/doc/TEST_PACKAGE_20261116.md"
cat > "$STAGING/usr/share/doc/rusttools/copyright" <<'EOF'
Format: https://www.debian.org/doc/packaging-manuals/copyright-format/1.0/
Upstream-Name: rusttools
Source: workspace-internal Rust migration of py_statistics_tools
Disclaimer: workspace-internal build; licensing follows the workspace repository.
EOF

echo "== conffiles: user config survives upgrades =="
cat > "$STAGING/DEBIAN/conffiles" <<'EOF'
/opt/rusttools/config/config.xlsx
EOF

echo "== protecting application files from group/other writes =="
chmod -R go-w "$APP_ROOT"
installed_size="$(du -sk --exclude=DEBIAN "$STAGING/opt" "$STAGING/usr" | awk '{s+=$1} END {print s}')"
sed -e "s/@VERSION@/$VERSION/" -e "s/@INSTALLED_SIZE@/$installed_size/" \
    "$WORKSPACE/$CRATE/packaging/deb/control.in" > "$STAGING/DEBIAN/control"

echo "== building deb =="
mkdir -p "$OUT_DIR"
deb="$OUT_DIR/rusttools_${VERSION}_amd64.deb"
[[ ! -e "$deb" ]] || { echo "Refusing to overwrite existing DEB: $deb" >&2; exit 1; }
# Older dpkg versions on glibc 2.28 systems cannot unpack zstd-compressed DEBs.
dpkg-deb --build -Zxz -z3 --root-owner-group "$STAGING" "$deb"

echo "== verifying package =="
dpkg-deb --info "$deb"
dpkg-deb --contents "$deb" | grep -vE 'python3\.8|Lib/|libpython|\.so |include/|site-packages/|Tix|\.pyc|__pycache__|\.dist-info'

echo "== smoke test: summary conversion via extracted binary =="
smoke_dir="$(mktemp -d /tmp/rusttools-deb-smoke-XXXXXX)"
dpkg -x "$deb" "$smoke_dir"
fixture="$WORKSPACE/$CRATE/tests/fixtures/summary_used_range/error_token_matrix.xlsx"
(cd /tmp && "$smoke_dir/opt/rusttools/RustTools" summary-used-range \
    --output-dir "$smoke_dir/out" --log-dir "$smoke_dir/out/logs" --log-view off \
    "$fixture" | head -c 200)
echo
echo "== smoke test: openpyxl worker availability =="
"$smoke_dir/opt/rusttools/python/runtime/bin/python3" -I \
    "$smoke_dir/opt/rusttools/python/openpyxl_worker.py" --version

echo "== smoke test: openpyxl synthetic ExcelEditPlan via extracted binary =="
smoke_plan_dir="$(mktemp -d /tmp/rusttools-deb-plan-XXXXXX)"
RUNTIME_PY="$smoke_dir/opt/rusttools/python/runtime/bin/python3"
WORKER_PY="$smoke_dir/opt/rusttools/python/openpyxl_worker.py"
# 合成夹具 + 计划 + 能力记录，通过解压出的 RustTools apply-edit-plan 执行。
"$RUNTIME_PY" -I - "$smoke_plan_dir" "$smoke_dir/opt/rusttools/RustTools" <<'PYEOF'
import json, subprocess, sys
from pathlib import Path

import openpyxl

plan_dir = Path(sys.argv[1])
pytools = Path(sys.argv[2])
fixture = plan_dir / "fixture.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Data"
ws["A1"] = "original"
ws["B1"] = 7
wb.save(fixture)

# 与 Rust 包检查器对齐的部件清单特性（openpyxl 会写出空 <definedNames/>）。
import zipfile
from xml.etree import ElementTree as ET
with zipfile.ZipFile(fixture) as archive:
    workbook_xml = ET.fromstring(archive.read("xl/workbook.xml"))
features = ["relationships"]
if workbook_xml.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}definedName"):
    features.append("defined_names")

output = plan_dir / "result.xlsx"
plan = {
    "request_id": "deb-smoke-1",
    "input": str(fixture),
    "output": str(output),
    "format": "xlsx",
    "workbook": {
        "format": "xlsx",
        "inventory_complete": True,
        "features_present": features,
    },
    "operations": [
        {"operation": "set_cell_value", "sheet": "Data", "cell": "A1",
         "value": {"type": "text", "value": "packaged-deb"}},
    ],
    "preserve": ["cell_values_and_types"],
    "drop_allowed": {},
}
capabilities = [{
    "engine": "openpyxl_worker",
    "status": "passed",
    "format": "xlsx",
    "operations": ["set_cell_value"],
    "supported_features": features,
    "preserved": ["cell_values_and_types"],
    "platform": "linux-x86_64",
    "evidence": {
        "sample_id": "deb-smoke",
        "report_path": "pytools-core/packaging/build_deb.sh",
        "adapter_version": "1",
        "engine_version": "openpyxl",
        "platform": "linux-x86_64",
    },
}]
(plan_dir / "plan.json").write_text(json.dumps(plan), encoding="utf-8")
(plan_dir / "capabilities.json").write_text(json.dumps(capabilities), encoding="utf-8")
result = subprocess.run(
    [str(pytools), "apply-edit-plan",
     "--plan", str(plan_dir / "plan.json"),
     "--capabilities", str(plan_dir / "capabilities.json"),
     "--platform", "linux-x86_64"],
    capture_output=True, text=True, timeout=300,
)
if result.returncode != 0:
    sys.stderr.write(result.stdout[-800:] + result.stderr[-800:])
    raise SystemExit("apply-edit-plan failed")
report = json.loads(result.stdout)
if report.get("engine") != "openpyxl_worker":
    raise SystemExit(f"unexpected engine: {report.get('engine')}")
verify = openpyxl.load_workbook(output)
value = verify["Data"]["A1"].value
if value != "packaged-deb":
    raise SystemExit(f"readback mismatch: {value!r}")
print("synthetic ExcelEditPlan via extracted binary: PASS")
PYEOF
if [ $? -ne 0 ]; then
    echo "FAIL: synthetic openpyxl edit smoke test" >&2
    exit 1
fi

echo "== smoke test: automatic BIFF8 conversion and Rust fallback =="
legacy="$WORKSPACE/$CRATE/tests/fixtures/timeline/wide_summary_legacy.xls"
cp "$legacy" "$smoke_plan_dir/legacy.xls"
env -u PYTOOLS_CONVERT_ENGINES_DISABLED -u RUSTTOOLS_ASPOSE_WORKER_EXE \
    -u RUSTTOOLS_XLS_CONVERTER_EXE -u RUSTTOOLS_ASPOSE_WORKER_DLL -u RUSTTOOLS_ASPOSE_DOTNET \
    XDG_STATE_HOME="$smoke_plan_dir/state" "$smoke_dir/opt/rusttools/RustTools" \
    convert-excel --config "$smoke_dir/opt/rusttools/config/config.xlsx" \
    --engine auto --output-dir "$smoke_plan_dir/independent-output" --log-view off \
    "$smoke_plan_dir/legacy.xls" > "$smoke_plan_dir/independent-result.json"
env -u PYTOOLS_CONVERT_ENGINES_DISABLED -u RUSTTOOLS_ASPOSE_WORKER_EXE \
    -u RUSTTOOLS_ASPOSE_WORKER_DLL -u RUSTTOOLS_ASPOSE_DOTNET \
    RUSTTOOLS_XLS_CONVERTER_EXE="$smoke_plan_dir/unavailable-xls-converter" \
    XDG_STATE_HOME="$smoke_plan_dir/state" "$smoke_dir/opt/rusttools/RustTools" \
    convert-excel --config "$smoke_dir/opt/rusttools/config/config.xlsx" \
    --engine auto --output-dir "$smoke_plan_dir/aspose-output" --log-view off \
    "$smoke_plan_dir/legacy.xls" > "$smoke_plan_dir/aspose-result.json"
env -u PYTOOLS_CONVERT_ENGINES_DISABLED \
    RUSTTOOLS_XLS_CONVERTER_EXE="$smoke_plan_dir/unavailable-xls-converter" \
    RUSTTOOLS_ASPOSE_WORKER_EXE="$smoke_plan_dir/unavailable-aspose-worker" \
    XDG_STATE_HOME="$smoke_plan_dir/state" "$smoke_dir/opt/rusttools/RustTools" \
    convert-excel --config "$smoke_dir/opt/rusttools/config/config.xlsx" \
    --engine auto --output-dir "$smoke_plan_dir/legacy-output" --log-view off \
    "$smoke_plan_dir/legacy.xls" > "$smoke_plan_dir/legacy-result.json"
cmp "$legacy" "$smoke_plan_dir/legacy.xls"
test ! -e "$smoke_dir/opt/rusttools/workers/aspose-words"
"$RUNTIME_PY" -I - "$smoke_plan_dir" <<'PYEOF'
import json
from pathlib import Path
import sys
import openpyxl

root = Path(sys.argv[1])
for label, engines in (
    ("independent", ["xls-independent"]),
    ("aspose", ["xls-independent", "aspose"]),
    ("legacy", ["xls-independent", "aspose", "xls-simple-full"]),
):
    report = json.loads((root / (label + "-result.json")).read_text(encoding="utf-8"))
    assert report["converted"] == 1 and report["failed"] == 0, report
    detail = json.loads(report["items"][0]["detail"])
    assert [attempt["engine"] for attempt in detail["route_attempts"]] == engines, detail
    with (root / (label + "-output") / "legacy.xlsx").open("rb") as stream:
        workbook = openpyxl.load_workbook(stream, read_only=True, data_only=True)
        assert workbook.sheetnames == ["Data"] and workbook["Data"]["B2"].value == 42
        workbook.close()
print("automatic BIFF8 conversion and Rust fallback: PASS")
PYEOF

# Installation/upgrade testing is explicitly separate: isolated_install_smoke.sh.
rm -rf "$smoke_plan_dir" "$smoke_dir" "$STAGING"
echo "== done: $deb =="
