use anyhow::{Context, Result};
use std::fs::{self, OpenOptions};
use std::io::{self, Write};
use std::path::Path;
use std::sync::atomic::{AtomicU64, Ordering};

static NEXT_STAGE: AtomicU64 = AtomicU64::new(0);

/// Keep a partially written workbook out of the destination namespace.
/// The temporary file and final file reside in the same directory.
pub fn write_new_file(output: &Path, contents: &[u8]) -> Result<()> {
    let leaf = output
        .file_name()
        .context("missing conversion output name")?;
    #[cfg(windows)]
    {
        use std::os::windows::ffi::OsStrExt;
        if leaf.encode_wide().any(|unit| unit == u16::from(b':')) {
            return Err(io::Error::new(
                io::ErrorKind::InvalidInput,
                "conversion output must be a new file, not an alternate data stream",
            )
            .into());
        }
    }
    let parent = output
        .parent()
        .filter(|path| !path.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let parent = parent
        .canonicalize()
        .with_context(|| format!("open output directory {}", parent.display()))?;
    let target = parent.join(leaf);
    let (stage, mut file) = loop {
        let serial = NEXT_STAGE.fetch_add(1, Ordering::Relaxed);
        let stage = parent.join(format!(
            ".rusttools-xls-{}-{serial}.tmp",
            std::process::id()
        ));
        match OpenOptions::new().write(true).create_new(true).open(&stage) {
            Ok(file) => break (stage, file),
            Err(error) if error.kind() == io::ErrorKind::AlreadyExists => continue,
            Err(error) => return Err(error).context("create temporary conversion output"),
        }
    };
    let written = file.write_all(contents).and_then(|()| file.sync_all());
    drop(file);
    let installed = written
        .context("write and flush temporary conversion output")
        .and_then(|()| match install(&stage, &target) {
            Ok(installed) => Ok(installed),
            Err(error) if error.kind() == io::ErrorKind::AlreadyExists => {
                Err(error).with_context(|| {
                    format!("refusing to overwrite existing file: {}", output.display())
                })
            }
            Err(error) => Err(error)
                .with_context(|| format!("publish conversion output {}", output.display())),
        });
    // If a rename consumed the staging name, it no longer belongs to us.
    let stage_consumed = installed
        .as_ref()
        .is_ok_and(|installed| installed.stage_consumed);
    if !stage_consumed {
        let _ = fs::remove_file(stage);
    }
    installed.map(|_| ())
}

struct Installed {
    stage_consumed: bool,
}

#[cfg(windows)]
fn install(stage: &Path, target: &Path) -> io::Result<Installed> {
    use std::os::windows::ffi::OsStrExt;
    use windows_sys::Win32::Storage::FileSystem::{MoveFileExW, MOVEFILE_WRITE_THROUGH};

    let encode = |path: &Path| -> io::Result<Vec<u16>> {
        let mut units = path.as_os_str().encode_wide().collect::<Vec<_>>();
        if units.contains(&0) {
            return Err(io::Error::new(
                io::ErrorKind::InvalidInput,
                "NUL in output path",
            ));
        }
        units.push(0);
        Ok(units)
    };
    let stage = encode(stage)?;
    let target = encode(target)?;
    // Both paths are NUL-terminated and the replacement flag is deliberately absent.
    if unsafe { MoveFileExW(stage.as_ptr(), target.as_ptr(), MOVEFILE_WRITE_THROUGH) } == 0 {
        return Err(io::Error::last_os_error());
    }
    Ok(Installed {
        stage_consumed: true,
    })
}

#[cfg(target_os = "linux")]
fn install(stage: &Path, target: &Path) -> io::Result<Installed> {
    use std::ffi::CString;
    use std::os::unix::ffi::OsStrExt;

    let existing = CString::new(stage.as_os_str().as_bytes())?;
    let new = CString::new(target.as_os_str().as_bytes())?;
    // The syscall avoids raising the minimum glibc version. Both C strings
    // remain alive through the call.
    let result = unsafe {
        libc::syscall(
            libc::SYS_renameat2,
            libc::AT_FDCWD,
            existing.as_ptr(),
            libc::AT_FDCWD,
            new.as_ptr(),
            libc::RENAME_NOREPLACE,
        )
    };
    if result == 0 {
        return Ok(Installed {
            stage_consumed: true,
        });
    }
    let error = io::Error::last_os_error();
    if matches!(
        error.raw_os_error(),
        Some(libc::ENOSYS | libc::EINVAL | libc::EOPNOTSUPP)
    ) {
        return fs::hard_link(stage, target).map(|()| Installed {
            stage_consumed: false,
        });
    }
    Err(error)
}

#[cfg(not(any(windows, target_os = "linux")))]
fn install(stage: &Path, target: &Path) -> io::Result<Installed> {
    fs::hard_link(stage, target).map(|()| Installed {
        stage_consumed: false,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn publishing_fully_written_bytes_preserves_a_competing_target() -> Result<()> {
        let serial = NEXT_STAGE.fetch_add(1, Ordering::Relaxed);
        let parent = std::env::temp_dir().join(format!(
            "xls-simple-publish-{}-{serial}",
            std::process::id()
        ));
        fs::create_dir(&parent)?;
        let output = parent.join("报表.xlsx");
        let first = b"first complete workbook".repeat(8_192);
        let second = b"second complete workbook".repeat(8_192);
        let (a, b) = std::thread::scope(|scope| {
            let a = scope.spawn(|| write_new_file(&output, &first));
            let b = scope.spawn(|| write_new_file(&output, &second));
            (a.join().unwrap(), b.join().unwrap())
        });
        let items = fs::read_dir(&parent)?.collect::<io::Result<Vec<_>>>()?;
        let output_bytes = fs::read(&output)?;
        fs::remove_file(&output)?;
        fs::remove_dir(parent)?;
        let first_won = a.is_ok();
        assert_ne!(first_won, b.is_ok());
        let error = if let Err(error) = a {
            error
        } else {
            b.unwrap_err()
        };
        assert!(error
            .downcast_ref::<io::Error>()
            .is_some_and(|cause| cause.kind() == io::ErrorKind::AlreadyExists));
        assert!(output_bytes == if first_won { first } else { second });
        assert_eq!(
            items.len(),
            1,
            "staging file left after publication attempt"
        );
        Ok(())
    }

    #[cfg(windows)]
    #[test]
    fn publishing_rejects_an_alternate_stream_before_staging() {
        let error = write_new_file(Path::new("report.xls:copy.xlsx"), b"workbook").unwrap_err();
        assert!(error
            .downcast_ref::<io::Error>()
            .is_some_and(|cause| cause.kind() == io::ErrorKind::InvalidInput));
    }
}
