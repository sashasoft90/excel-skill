//! The folder a snapshot is written to.
//!
//! One rule protects what is already there: a new snapshot is written beside the old one
//! and takes its place only when it is complete. Whatever goes wrong before that — a
//! damaged workbook, a full disk, a panic — leaves the old snapshot as it was.
//!
//! Both halves of the exchange live in one work folder that belongs to this run alone. A
//! killed export cannot clear its folder away. Later runs name it but do not touch it:
//! they cannot know whether that export is still running.

use std::fs;
use std::hash::{BuildHasher, RandomState};
use std::io::ErrorKind;
use std::path::{Path, PathBuf};

use anyhow::{Context, Result, bail};

/// Short, because Excel writes into the work folder and limits the length of a path.
const WORK_PREFIX: &str = ".xlsnap-";

pub struct SnapshotDir {
    output: PathBuf,
    /// Holds `new`, and `old/<name of the output>` during the exchange.
    work: PathBuf,
    new: PathBuf,
    old: PathBuf,
}

impl SnapshotDir {
    /// Creates the new folder, or refuses when `output` holds something else than an
    /// earlier snapshot, because that would be deleted in the end.
    pub fn create(workbook: &Path, output: &Path) -> Result<Self> {
        let output = follow_link(output)?;
        refuse_foreign_content(workbook, &output)?;
        let name = output
            .file_name()
            .with_context(|| format!("{} is not a usable output folder", output.display()))?;
        let parent = output.parent().unwrap_or(Path::new(""));

        let work = create_work_folder(parent)
            .with_context(|| format!("Cannot write beside {}", output.display()))?;
        let snapshot = Self {
            new: work.join("new"),
            old: work.join("old").join(name),
            work,
            output,
        };
        fs::create_dir(&snapshot.new)?;
        fs::create_dir(snapshot.work.join("old"))?;
        // Should this run be killed, nobody commits half a snapshot.
        fs::write(snapshot.work.join(".gitignore"), "*\n")?;
        Ok(snapshot)
    }

    /// Where to write the new snapshot.
    pub fn path(&self) -> &Path {
        &self.new
    }

    /// Puts the finished snapshot in place of the old one.
    pub fn replace_previous(self) -> Result<()> {
        let output = &self.output;
        if output.exists()
            && let Err(error) = fs::rename(output, &self.old)
        {
            // On Windows a folder that another program holds open cannot be moved.
            let hint = match error.kind() {
                ErrorKind::NotFound => "",
                _ => " Is it open in another program, or a mount point?",
            };
            return Err(error).with_context(|| {
                format!(
                    "Cannot replace {}; it is unchanged.{hint}",
                    output.display()
                )
            });
        }
        if let Err(error) = fs::rename(&self.new, output) {
            if self.old.exists() {
                fs::rename(&self.old, output).with_context(|| {
                    format!("The previous snapshot is now {}", self.old.display())
                })?;
            }
            return Err(error).with_context(|| format!("Cannot create {}", output.display()));
        }
        if self.old.exists()
            && let Err(error) = fs::remove_dir_all(&self.old)
        {
            eprintln!(
                "warning: the previous snapshot could not be deleted completely, remove {} yourself: {error}",
                self.work.display()
            );
        }
        Ok(())
    }
}

impl Drop for SnapshotDir {
    fn drop(&mut self) {
        // An old snapshot still in there could not be put back: the user needs it.
        let _ = match self.old.exists() {
            true => fs::remove_dir_all(&self.new),
            false => fs::remove_dir_all(&self.work),
        };
        // Only now, because the advice depends on whether this export succeeded.
        for message in leftovers(self.work.parent().unwrap_or(Path::new(""))) {
            eprintln!("warning: {message}");
        }
    }
}

fn refuse_foreign_content(workbook: &Path, output: &Path) -> Result<()> {
    // An output that does not exist yet has no content.
    let Ok(existing) = output.canonicalize() else {
        return Ok(());
    };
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
    Ok(())
}

/// The folder behind a symbolic link, so that the folder is replaced and not the link.
/// Not on Windows, where `canonicalize` gives a `\\?\` path, which Excel refuses.
fn follow_link(output: &Path) -> Result<PathBuf> {
    // Without a slash at the end, which would mean the folder and not the link.
    let output: PathBuf = output.components().collect();
    if cfg!(not(windows)) && output.is_symlink() {
        return output
            .canonicalize()
            .with_context(|| format!("{} is a link that leads nowhere", output.display()));
    }
    Ok(output)
}

/// Creates a folder nobody else has. A snapshot needs it beside the output, so that
/// renaming never crosses a file system.
pub(crate) fn create_work_folder(parent: &Path) -> std::io::Result<PathBuf> {
    fs::create_dir_all(parent)?;
    loop {
        let random = RandomState::new().hash_one(parent) as u32;
        let work = parent.join(format!("{WORK_PREFIX}{random:08x}"));
        match fs::create_dir(&work) {
            Err(error) if error.kind() == ErrorKind::AlreadyExists => {}
            result => return result.map(|()| work),
        }
    }
}

/// What to tell the user about the work folders of stopped exports.
fn leftovers(parent: &Path) -> Vec<String> {
    let mut messages = Vec::new();
    for entry in fs::read_dir(parent).into_iter().flatten().flatten() {
        if !entry.file_name().to_string_lossy().starts_with(WORK_PREFIX) {
            continue;
        }
        let work = entry.path();
        // The snapshot that was being replaced, if it had been moved away already.
        let old = fs::read_dir(work.join("old"))
            .into_iter()
            .flatten()
            .flatten()
            .next();
        messages.push(match old {
            Some(old) if parent.join(old.file_name()).exists() => format!(
                "{} is an earlier copy of {}, left by an export that was stopped.",
                old.path().display(),
                parent.join(old.file_name()).display()
            ),
            Some(old) => format!(
                "an export was stopped before it finished. The snapshot it was replacing is safe; to bring it back:\n  \
                 {} \"{}\" \"{}\"",
                if cfg!(windows) { "move" } else { "mv" },
                old.path().display(),
                parent.join(old.file_name()).display()
            ),
            None => format!(
                "{} belongs to an export that is running or was stopped. If none is running, delete it.",
                work.display()
            ),
        });
    }
    messages
}

#[cfg(test)]
mod tests {
    use super::{SnapshotDir, leftovers};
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

    /// What a killed export can leave: a half-written snapshot, or the old one moved away.
    #[test]
    fn leftovers_are_named_and_never_used() {
        let (root, workbook, output) = setup("killed");
        let work = root.join(".xlsnap-00000000");
        fs::create_dir_all(work.join("new")).unwrap();
        fs::write(work.join("new/ghost.txt"), "ghost").unwrap();
        let [message] = leftovers(&root).try_into().unwrap();
        assert!(message.contains(".xlsnap-00000000 belongs"), "{message}");

        SnapshotDir::create(&workbook, &output)
            .unwrap()
            .replace_previous()
            .unwrap();
        assert_eq!(fs::read_dir(&output).unwrap().count(), 0);
        assert!(work.join("new/ghost.txt").exists());

        fs::create_dir_all(work.join("old")).unwrap();
        let old = work.join("old").join("snapshot");
        fs::rename(&output, &old).unwrap();
        let [message] = leftovers(&root).try_into().unwrap();
        let paths = format!("\"{}\" \"{}\"", old.display(), output.display());
        assert!(message.contains(&paths), "{message}");
        // The advice is for the snapshot that is missing, whatever is exported now.
        drop(SnapshotDir::create(&workbook, &root.join("other")).unwrap());
        assert!(old.exists());
        // Once there is a new one, the old copy must not be moved into it.
        SnapshotDir::create(&workbook, &output)
            .unwrap()
            .replace_previous()
            .unwrap();
        let [message] = leftovers(&root).try_into().unwrap();
        assert!(message.contains("is an earlier copy of"), "{message}");
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn exports_at_the_same_time_do_not_share_a_folder() {
        let (root, workbook, output) = setup("twice");
        let first = SnapshotDir::create(&workbook, &output).unwrap();
        let second = SnapshotDir::create(&workbook, &output).unwrap();
        assert_ne!(first.path(), second.path());
        second.replace_previous().unwrap();
        first.replace_previous().unwrap();
        assert_eq!(fs::read_dir(&root).unwrap().count(), 2);
        fs::remove_dir_all(root).unwrap();
    }

    #[cfg(unix)]
    #[test]
    fn the_folder_behind_a_link_is_replaced() {
        let (root, workbook, output) = setup("link");
        let link = root.join("link");
        std::os::unix::fs::symlink("snapshot", &link).unwrap();
        let snapshot = SnapshotDir::create(&workbook, &link).unwrap();
        snapshot.replace_previous().unwrap();
        assert!(link.is_symlink());
        assert!(!output.join("old.txt").exists());

        // As the shell completes it.
        fs::write(output.join("workbook.json"), "{}").unwrap();
        let snapshot = SnapshotDir::create(&workbook, &root.join("link/")).unwrap();
        snapshot.replace_previous().unwrap();
        assert!(link.is_symlink());
        assert!(!output.join("workbook.json").exists());
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn a_long_folder_name_works() {
        let (root, workbook, _) = setup("long");
        let output = root.join("n".repeat(250));
        let snapshot = SnapshotDir::create(&workbook, &output).unwrap();
        snapshot.replace_previous().unwrap();
        assert!(output.is_dir());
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
