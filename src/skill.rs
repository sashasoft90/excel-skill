//! The AI agent skill, carried inside the binary.
//!
//! Embedding it makes the installed binary the single source of truth: whatever
//! version a user has can always write out the matching skill, so the two cannot
//! drift. A skill copied out of a release archive can — and did, across two renames
//! before 0.1.0.

use std::fs;
use std::path::{Path, PathBuf};

use anyhow::{Context, Result};

/// Folder the skill is installed under. Must match the `name:` in its front matter;
/// `skill_name_matches_the_folder` guards that.
const SKILL_NAME: &str = "excel-cli";

/// Names this skill shipped under previously. Installing removes them, so a rename
/// cannot leave a stale copy that contradicts the current one.
const SUPERSEDED_NAMES: [&str; 2] = ["excel-workbook-git", "excel-skill"];

const SKILL_MARKDOWN: &str = include_str!("../skills/excel-cli/SKILL.md");

/// What an install actually did, so the CLI can report it rather than claim it.
pub struct Installed {
    pub path: PathBuf,
    /// Superseded copies that were removed.
    pub removed: Vec<PathBuf>,
}

pub fn print_to_stdout() {
    print!("{SKILL_MARKDOWN}");
}

/// Resolves where the skill should go when the user did not name a directory.
///
/// Agents look in `.claude/skills` of the project and of the user's home directory.
pub fn default_directory(global: bool) -> Result<PathBuf> {
    let root =
        if global {
            let variable = if cfg!(windows) { "USERPROFILE" } else { "HOME" };
            PathBuf::from(std::env::var(variable).with_context(|| {
                format!("{variable} is not set, so the home directory is unknown")
            })?)
        } else {
            std::env::current_dir().context("Failed to determine the current directory")?
        };

    Ok(root.join(".claude").join("skills"))
}

/// Writes the skill into `skills_dir`, replacing any previous copy of it.
pub fn install(skills_dir: &Path) -> Result<Installed> {
    let removed = remove_superseded(skills_dir);

    let directory = skills_dir.join(SKILL_NAME);
    fs::create_dir_all(&directory)
        .with_context(|| format!("Failed to create {}", directory.display()))?;

    let path = directory.join("SKILL.md");
    fs::write(&path, stamped_markdown())
        .with_context(|| format!("Failed to write {}", path.display()))?;

    Ok(Installed { path, removed })
}

/// The skill with a provenance line naming the version that wrote it.
///
/// This is deliberately *not* a registry of install locations. A copy may sit in any
/// number of project repositories, and rewriting those behind the user's back would
/// produce commits in projects they are not working on. Stamping the version instead
/// makes a stale copy visible where it is used: the skill tells the agent to compare
/// the stamp against `--version` and re-run `skill` when they differ.
fn stamped_markdown() -> String {
    let stamp = format!(
        "\n<!-- Installed by excel-skill-cli {}. If `excel-skill-cli --version` reports \
         a different version, re-run `excel-skill-cli skill` to refresh this file. -->\n",
        env!("CARGO_PKG_VERSION")
    );

    match split_after_front_matter(SKILL_MARKDOWN) {
        Some((front_matter, body)) => format!("{front_matter}{stamp}{body}"),
        None => format!("{SKILL_MARKDOWN}{stamp}"),
    }
}

/// Splits the skill just after the closing `---` of its front matter.
///
/// Matching on `"\n---\n"` looks equivalent and is not: a checkout with
/// `core.autocrlf` enabled — the default on GitHub's Windows runners — yields CRLF,
/// the match fails silently, and the stamp lands at the *end* of the file where
/// nothing looks for it. Splitting on lines makes line endings irrelevant.
fn split_after_front_matter(markdown: &str) -> Option<(&str, &str)> {
    let mut offset = 0;
    let mut seen_opening = false;

    for line in markdown.split_inclusive('\n') {
        offset += line.len();

        if line.trim_end() != "---" {
            continue;
        }
        if seen_opening {
            return Some(markdown.split_at(offset));
        }
        seen_opening = true;
    }

    None
}

/// Removes skill folders this tool published under earlier names.
///
/// Deliberately cautious: a folder is only deleted once its `SKILL.md` identifies
/// itself as that same earlier skill. Anything else in the user's skills directory —
/// including a folder that merely happens to share the name — is left alone, and a
/// failed removal is reported rather than fatal.
fn remove_superseded(skills_dir: &Path) -> Vec<PathBuf> {
    let mut removed = Vec::new();

    for name in SUPERSEDED_NAMES {
        let directory = skills_dir.join(name);
        if !directory.is_dir() || !declares_name(&directory.join("SKILL.md"), name) {
            continue;
        }
        if fs::remove_dir_all(&directory).is_ok() {
            removed.push(directory);
        }
    }

    removed
}

/// Whether a `SKILL.md` front matter declares exactly `name: <expected>`.
fn declares_name(skill_path: &Path, expected: &str) -> bool {
    let Ok(contents) = fs::read_to_string(skill_path) else {
        return false;
    };

    contents.lines().any(|line| {
        line.strip_prefix("name:")
            .is_some_and(|value| value.trim() == expected)
    })
}

#[cfg(test)]
mod tests {
    use super::{SKILL_MARKDOWN, SKILL_NAME, SUPERSEDED_NAMES, declares_name};
    use std::fs;

    /// The installed folder name and the front matter must agree, or an agent lists the
    /// skill under one name while its definition claims another.
    #[test]
    fn skill_name_matches_the_folder() {
        let declared = SKILL_MARKDOWN
            .lines()
            .find_map(|line| line.strip_prefix("name:"))
            .map(str::trim);
        assert_eq!(declared, Some(SKILL_NAME));
    }

    /// The stamp must land right after the front matter. Asserted without depending on
    /// line endings, because a CRLF checkout is exactly how this broke once.
    #[test]
    fn install_stamps_the_version_below_the_front_matter() {
        let stamped = super::stamped_markdown();
        let (front_matter, body) = super::split_after_front_matter(&stamped)
            .expect("the stamped skill still has front matter");

        assert!(front_matter.contains("name:"));
        assert!(!front_matter.contains("Installed by"));
        assert!(
            body.trim_start().starts_with("<!--"),
            "stamp is not first in the body"
        );
        assert!(body.contains(&format!(
            "Installed by excel-skill-cli {}",
            env!("CARGO_PKG_VERSION")
        )));
    }

    /// Guards the CRLF trap directly: the same input with Windows line endings must
    /// produce the same placement.
    #[test]
    fn front_matter_is_found_with_either_line_ending() {
        let lf = "---\nname: x\n---\nbody\n";
        let crlf = lf.replace('\n', "\r\n");

        let (front_matter, body) = super::split_after_front_matter(lf).unwrap();
        assert_eq!(front_matter, "---\nname: x\n---\n");
        assert_eq!(body, "body\n");

        let (front_matter, body) = super::split_after_front_matter(&crlf).unwrap();
        assert_eq!(front_matter, "---\r\nname: x\r\n---\r\n");
        assert_eq!(body, "body\r\n");

        assert!(super::split_after_front_matter("no front matter here\n").is_none());
    }

    #[test]
    fn embedded_skill_looks_like_a_skill() {
        let first_line = SKILL_MARKDOWN.lines().next().map(str::trim_end);
        assert_eq!(first_line, Some("---"), "missing front matter");
        assert!(
            SKILL_MARKDOWN.contains("description:"),
            "missing description"
        );
        // The one rule the skill exists to convey.
        assert!(SKILL_MARKDOWN.contains("import-vba"));
    }

    #[test]
    fn a_superseded_name_is_only_recognised_when_declared() {
        let directory = std::env::temp_dir().join("excel-cli-skill-name-test");
        fs::create_dir_all(&directory).unwrap();
        let skill = directory.join("SKILL.md");

        fs::write(&skill, "---\nname: excel-workbook-git\n---\n").unwrap();
        assert!(declares_name(&skill, SUPERSEDED_NAMES[0]));

        // Someone else's skill that merely sits in a same-named folder stays put.
        fs::write(&skill, "---\nname: something-else\n---\n").unwrap();
        assert!(!declares_name(&skill, SUPERSEDED_NAMES[0]));

        fs::remove_dir_all(&directory).unwrap();
    }
}
