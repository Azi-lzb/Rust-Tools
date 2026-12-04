use anyhow::{bail, Context, Result};
use std::{
    fs::{self, File, OpenOptions},
    io,
    path::{Path, PathBuf},
    sync::atomic::{AtomicU64, Ordering},
};

struct TemporaryOutput(PathBuf);

impl Drop for TemporaryOutput {
    fn drop(&mut self) {
        let _ = fs::remove_file(&self.0);
    }
}

fn create_temporary(parent: &Path) -> Result<(TemporaryOutput, File)> {
    static NEXT_FILE: AtomicU64 = AtomicU64::new(0);
    loop {
        let id = NEXT_FILE.fetch_add(1, Ordering::Relaxed);
        let path = parent.join(format!(".xlsx-{}-{id}.tmp", std::process::id()));
        match OpenOptions::new().write(true).create_new(true).open(&path) {
            Ok(file) => return Ok((TemporaryOutput(path), file)),
            Err(error) if error.kind() == io::ErrorKind::AlreadyExists => {}
            Err(error) => return Err(error).context("create temporary XLSX"),
        }
    }
}

pub(crate) fn publish_new(output: &Path, write: impl FnOnce(File) -> Result<File>) -> Result<()> {
    publish_new_checked(output, write, |_| Ok(()))
}

pub(crate) fn publish_new_checked<T>(
    output: &Path,
    write: impl FnOnce(File) -> Result<File>,
    validate: impl FnOnce(&Path) -> Result<T>,
) -> Result<T> {
    match fs::symlink_metadata(output) {
        Ok(_) => bail!("XLSX destination already exists: {}", output.display()),
        Err(error) if error.kind() == io::ErrorKind::NotFound => {}
        Err(error) => return Err(error).context("check XLSX destination"),
    }
    let parent = output
        .parent()
        .filter(|path| !path.as_os_str().is_empty())
        .unwrap_or(Path::new("."));
    fs::create_dir_all(parent).context("create XLSX destination directory")?;
    let (temporary, file) = create_temporary(parent)?;
    let file = write(file)?;
    file.sync_all().context("sync temporary XLSX")?;
    drop(file);
    let checked = validate(&temporary.0)?;
    fs::hard_link(&temporary.0, output)
        .with_context(|| format!("publish new XLSX at {}", output.display()))?;
    Ok(checked)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    #[test]
    fn failed_validation_keeps_candidate_absent() {
        let root =
            std::env::temp_dir().join(format!("xlsx-publication-check-{}", std::process::id()));
        fs::create_dir(&root).unwrap();
        let output = root.join("candidate.xlsx");
        let result = publish_new_checked(
            &output,
            |mut file| {
                file.write_all(b"staged bytes")?;
                Ok(file)
            },
            |staged| -> Result<()> {
                assert_eq!(fs::read(staged)?, b"staged bytes");
                bail!("rejected by validator")
            },
        );
        assert!(result
            .unwrap_err()
            .to_string()
            .contains("rejected by validator"));
        assert!(!output.exists());
        assert_eq!(fs::read_dir(&root).unwrap().count(), 0);
        fs::remove_dir(root).unwrap();
    }
}
