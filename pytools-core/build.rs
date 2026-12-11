//! Embeds a build timestamp so the running executable can show which build
//! the user is actually looking at. The raw UTC value is baked in by Cargo and
//! converted to local time at startup with chrono.

use std::time::{SystemTime, UNIX_EPOCH};

fn main() {
    println!("cargo:rerun-if-changed=src");
    println!("cargo:rerun-if-env-changed=PYTOOLS_BUILD_UTC");
    println!("cargo:rerun-if-env-changed=PYTOOLS_SOURCE_REVISION");
    if let Ok(head) = std::process::Command::new("git")
        .args(["rev-parse", "--short=12", "HEAD"])
        .output()
    {
        if head.status.success() && std::env::var_os("PYTOOLS_SOURCE_REVISION").is_none() {
            let head = String::from_utf8_lossy(&head.stdout);
            let dirty = std::process::Command::new("git")
                .args(["diff", "--quiet", "HEAD", "--"])
                .status()
                .is_ok_and(|status| !status.success());
            println!(
                "cargo:rustc-env=PYTOOLS_SOURCE_REVISION={}{}",
                head.trim(),
                if dirty { "-dirty" } else { "" }
            );
        }
    }
    if std::env::var_os("PYTOOLS_BUILD_UTC").is_none() {
        let seconds = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map(|duration| duration.as_secs())
            .unwrap_or_default();
        println!("cargo:rustc-env=PYTOOLS_BUILD_UTC={seconds}");
    }
}
