//! The folder a snapshot is written to.
//!
//! One rule protects what is already there: a new snapshot is written beside the old one
//! and takes its place only when it is complete. Whatever goes wrong before that — a
//! damaged workbook, a full disk, a panic — leaves the old snapshot as it was.

use std::fs;
use std::path::{Path, PathBuf};

use anyhow::{Context, Result, bail};

pub struct SnapshotDir {
    output: PathBuf,
    staging: PathBuf,
}

impl SnapshotDir {
    /// Creates the new folder, or refuses when `output` holds something else than an
    /// earlier snapshot, because that would be deleted in the end.
    pub fn create(workbook: &Path, output: &Path) -> Result<Self> {
        if let Ok(existing) = output.canonicalize() {
            if workbook.canonicalize()?.starts_with(&existing) {
                bail!(
                    "The output folder {} is replaced on every export, and the workbook is in it. \
                     Choose a folder of its own for the snapshot.",
                    output.display()
                );
            }
            let is_empty = || fs::read_dir(&existing).is_ok_and(|mut dir| dir.next().is_none());
            if !existing.join("workbook.json").is_file() && !is_empty() {
                bail!(
                    "{} is not an earlier snapshot: it has no workbook.json. The export would \
                     delete it, so choose another folder or remove it yourself.",
                    output.display()
                );
            }
        }

        let staging = sibling(output, "new")?;
        fs::create_dir_all(&staging)
            .with_context(|| format!("Failed to create {}", staging.display()))?;
        Ok(Self {
            output: output.to_path_buf(),
            staging,
        })
    }

    /// Where to write the new snapshot.
    pub fn path(&self) -> &Path {
        &self.staging
    }

    /// Puts the finished snapshot in place of the old one.
    pub fn replace_previous(self) -> Result<()> {
        let output = &self.output;
        let old = sibling(output, "old")?;
        let had_previous = output.exists();

        // On Windows this fails while another program holds the folder open.
        if had_previous {
            fs::rename(output, &old).with_context(|| {
                format!(
                    "Cannot replace {}; it is unchanged. Is it open in another program?",
                    output.display()
                )
            })?;
        }
        if let Err(error) = fs::rename(&self.staging, output) {
            if had_previous {
                fs::rename(&old, output)
                    .with_context(|| format!("The previous snapshot is now {}", old.display()))?;
            }
            return Err(error).with_context(|| format!("Cannot create {}", output.display()));
        }
        if had_previous && let Err(error) = fs::remove_dir_all(&old) {
            eprintln!(
                "warning: the previous snapshot could not be deleted completely, remove {} yourself: {error}",
                old.display()
            );
        }
        Ok(())
    }
}

impl Drop for SnapshotDir {
    /// Clears away an unfinished snapshot. After a successful export nothing is left here.
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.staging);
    }
}

/// A name beside `output`, so that renaming never crosses a file system.
fn sibling(output: &Path, role: &str) -> Result<PathBuf> {
    let name = output
        .file_name()
        .with_context(|| format!("{} is not a usable output folder", output.display()))?
        .to_string_lossy();
    Ok(output.with_file_name(format!(".{name}.{role}-{}", std::process::id())))
}

#[cfg(test)]
mod tests {
    use super::SnapshotDir;
    use std::fs;
    use std::path::PathBuf;

    /// A folder with a workbook and a snapshot holding `old.txt`.
    fn setup(name: &str) -> (PathBuf, PathBuf, PathBuf) {
        let id = std::process::id();
        let root = std::env::temp_dir().join(format!("excel-skill-{name}-{id}"));
        let output = root.join("snapshot");
        fs::create_dir_all(&output).unwrap();
        fs::write(output.join("workbook.json"), "{}").unwrap();
        fs::write(output.join("old.txt"), "old").unwrap();
        let workbook = root.join("book.xlsx");
        fs::write(&workbook, "book").unwrap();
        (root, workbook, output)
    }

    #[test]
    fn a_finished_snapshot_replaces_the_old_one() {
        let (root, workbook, output) = setup("replace");
        let snapshot = SnapshotDir::create(&workbook, &output).unwrap();
        fs::write(snapshot.path().join("new.txt"), "new").unwrap();
        assert!(output.join("old.txt").exists());
        snapshot.replace_previous().unwrap();

        assert!(output.join("new.txt").exists());
        assert!(!output.join("old.txt").exists());
        assert_eq!(fs::read_dir(&root).unwrap().count(), 2);
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn an_unfinished_snapshot_leaves_the_old_one() {
        let (root, workbook, output) = setup("unfinished");
        let snapshot = SnapshotDir::create(&workbook, &output).unwrap();
        fs::write(snapshot.path().join("new.txt"), "new").unwrap();
        drop(snapshot);

        assert!(output.join("old.txt").exists());
        assert_eq!(fs::read_dir(&root).unwrap().count(), 2);
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn only_a_snapshot_or_an_empty_folder_is_replaced() {
        let (root, workbook, output) = setup("refuse");
        assert!(SnapshotDir::create(&workbook, &workbook).is_err());
        assert!(SnapshotDir::create(&workbook, &root).is_err());
        fs::remove_file(output.join("workbook.json")).unwrap();
        assert!(SnapshotDir::create(&workbook, &output).is_err());
        fs::remove_file(output.join("old.txt")).unwrap();
        assert!(SnapshotDir::create(&workbook, &output).is_ok());
        fs::remove_dir_all(root).unwrap();
    }

    /// An open file without delete sharing, as an editor may hold it.
    #[cfg(windows)]
    #[test]
    fn a_folder_in_use_keeps_the_old_snapshot() {
        use std::os::windows::fs::OpenOptionsExt;
        let (root, workbook, output) = setup("in-use");
        let mut options = fs::OpenOptions::new();
        let held = options
            .read(true)
            .share_mode(1)
            .open(output.join("old.txt"));
        let held = held.unwrap();
        let snapshot = SnapshotDir::create(&workbook, &output).unwrap();
        assert!(snapshot.replace_previous().is_err());

        assert!(output.join("old.txt").exists());
        assert!(output.join("workbook.json").exists());
        assert_eq!(fs::read_dir(&root).unwrap().count(), 2);
        drop(held);
        fs::remove_dir_all(root).unwrap();
    }
}
