//! Compares a real export of `tests/fixture.xlsm` against the committed snapshot in
//! `tests/expected`.
//!
//! This is the regression test that matters: the unit tests cover pure helpers,
//! while everything that has actually broken in this exporter — path handling,
//! defined names, sheet metadata, cell typing, line endings, ordering — only shows
//! up in the finished snapshot.
//!
//! The fixture deliberately contains no UserForms. Excel writes UserForm `.frx`
//! resources non-reproducibly (see `docs/TODO.md`), so a fixture with forms could
//! not be compared byte for byte.
//!
//! On Windows this requires Microsoft Excel with "Trust access to the VBA project object
//! model" enabled, because exporting VBA and Power Query goes through Excel automation.
//! Elsewhere both are read from the file and the result has to be the same bytes.

use std::collections::BTreeSet;
use std::fs;
use std::path::{Path, PathBuf};
use std::process::Command;

#[test]
fn export_matches_the_committed_snapshot() {
    export_and_compare("fixture.xlsm", "expected");
}

/// Not on Windows, where Excel makes up modules for a workbook without macros. The unit
/// test of `src/details` compares there what is read from the file.
#[cfg(not(windows))]
#[test]
fn details_match_the_committed_snapshot() {
    export_and_compare("details.xlsx", "expected-details");
}

fn export_and_compare(workbook: &str, expected: &str) {
    let root = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
    let workbook = root.join("tests").join(workbook);
    // Under target/ so `cargo clean` disposes of it.
    let actual = root.join("target/golden").join(expected);
    let expected = root.join("tests").join(expected);

    if actual.exists() {
        fs::remove_dir_all(&actual).expect("failed to clear the previous export");
    }

    let output = Command::new(env!("CARGO_BIN_EXE_excel-skill-cli"))
        .arg("export")
        .arg(&workbook)
        .arg("--output")
        .arg(&actual)
        .output()
        .expect("failed to run the exporter");

    assert!(
        output.status.success(),
        "export failed: {}{}",
        String::from_utf8_lossy(&output.stdout),
        String::from_utf8_lossy(&output.stderr),
    );

    compare_trees(&expected, &actual);
}

fn compare_trees(expected: &Path, actual: &Path) {
    let expected_files = relative_files(expected);
    let actual_files = relative_files(actual);

    let missing: Vec<_> = expected_files.difference(&actual_files).collect();
    let unexpected: Vec<_> = actual_files.difference(&expected_files).collect();
    assert!(
        missing.is_empty() && unexpected.is_empty(),
        "snapshot file list differs.\n  missing from the export: {missing:?}\n  not in the snapshot: {unexpected:?}",
    );

    for relative in &expected_files {
        let expected_bytes =
            fs::read(expected.join(relative)).expect("failed to read the snapshot");
        let actual_bytes = fs::read(actual.join(relative)).expect("failed to read the export");

        if expected_bytes == actual_bytes {
            continue;
        }

        // Text artifacts get a readable diff; anything else just reports sizes.
        match (
            String::from_utf8(expected_bytes.clone()),
            String::from_utf8(actual_bytes.clone()),
        ) {
            (Ok(expected_text), Ok(actual_text)) => {
                panic!(
                    "{} differs.\n{}",
                    relative.display(),
                    first_difference(&expected_text, &actual_text)
                );
            }
            _ => panic!(
                "{} differs: {} bytes in the snapshot, {} bytes exported",
                relative.display(),
                expected_bytes.len(),
                actual_bytes.len()
            ),
        }
    }
}

/// Every file under `root`, as paths relative to it, so two trees can be compared.
fn relative_files(root: &Path) -> BTreeSet<PathBuf> {
    let mut files = BTreeSet::new();
    let mut pending = vec![root.to_path_buf()];

    while let Some(directory) = pending.pop() {
        let entries = fs::read_dir(&directory)
            .unwrap_or_else(|error| panic!("failed to read {}: {error}", directory.display()));

        for entry in entries {
            let path = entry.expect("failed to read a directory entry").path();
            if path.is_dir() {
                pending.push(path);
            } else {
                let relative = path
                    .strip_prefix(root)
                    .expect("entry outside the tree being walked");
                files.insert(relative.to_path_buf());
            }
        }
    }

    files
}

/// Reports the first differing line, which is far easier to read than two blobs.
fn first_difference(expected: &str, actual: &str) -> String {
    for (number, (expected_line, actual_line)) in expected.lines().zip(actual.lines()).enumerate() {
        if expected_line != actual_line {
            return format!(
                "  line {}:\n    snapshot: {expected_line}\n    exported: {actual_line}",
                number + 1
            );
        }
    }

    format!(
        "  same lines but different length: {} lines in the snapshot, {} exported",
        expected.lines().count(),
        actual.lines().count()
    )
}
