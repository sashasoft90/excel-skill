//! Cell coordinates, and lists of cells written as few ranges.

use crate::{column_number_to_letters, coordinate_from_numbers};

/// Row and column, both from 1.
pub type Position = (u32, u32);

const LAST_ROW: u32 = 1_048_576;
const LAST_COLUMN: u32 = 16_384;

/// Reads `B7` or `$B$7`.
pub fn parse_cell(text: &str) -> Option<Position> {
    let text = text.trim().replace('$', "");
    let digits = text.find(|character: char| character.is_ascii_digit())?;
    let (letters, row) = text.split_at(digits);
    if letters.is_empty() || letters.len() > 3 {
        return None;
    }
    let mut column = 0;
    for letter in letters.bytes() {
        if !letter.is_ascii_alphabetic() {
            return None;
        }
        column = column * 26 + u32::from(letter.to_ascii_uppercase() - b'A') + 1;
    }
    let row = row.parse().ok()?;
    ((1..=LAST_ROW).contains(&row) && column <= LAST_COLUMN).then_some((row, column))
}

/// Where a reference starts, for sorting; what is not a cell comes last.
pub fn start_of(reference: &str) -> Position {
    let first = reference.split([' ', ':']).next().unwrap_or_default();
    parse_cell(first).unwrap_or((u32::MAX, u32::MAX))
}

/// The cells as rectangles, from top to bottom. The same cells give the same text in
/// whatever order they come.
pub fn compact(mut cells: Vec<Position>) -> Vec<String> {
    cells.sort_unstable_by_key(|(row, column)| (*column, *row));
    cells.dedup();

    // Vertical runs first: (first row, last row, column).
    let mut runs: Vec<(u32, u32, u32)> = Vec::new();
    for (row, column) in cells {
        match runs.last_mut() {
            Some(run) if run.2 == column && run.1 + 1 == row => run.1 = row,
            _ => runs.push((row, row, column)),
        }
    }
    // Then neighbours of the same height.
    runs.sort_unstable();
    let mut areas: Vec<(u32, u32, u32, u32)> = Vec::new();
    for (first, last, column) in runs {
        match areas.last_mut() {
            Some(area) if (area.0, area.1) == (first, last) && area.3 + 1 == column => {
                area.3 = column;
            }
            _ => areas.push((first, last, column, column)),
        }
    }
    areas.sort_unstable_by_key(|area| (area.0, area.2));
    areas
        .into_iter()
        .map(|(first, last, left, right)| {
            let start = coordinate_from_numbers(left, first);
            match (first, left) == (last, right) {
                true => start,
                false => format!("{start}:{}", coordinate_from_numbers(right, last)),
            }
        })
        .collect()
}

/// `5:9` for rows, given as sorted pairs of first and last.
pub fn row_ranges(rows: &[(u32, u32)]) -> Vec<String> {
    joined(rows)
        .iter()
        .map(|(first, last)| format!("{first}:{last}"))
        .collect()
}

/// `B:D` for columns, given as sorted pairs of first and last.
pub fn column_ranges(columns: &[(u32, u32)]) -> Vec<String> {
    let letters = |column: &u32| column_number_to_letters(*column);
    joined(columns)
        .iter()
        .map(|(first, last)| format!("{}:{}", letters(first), letters(last)))
        .collect()
}

fn joined(ranges: &[(u32, u32)]) -> Vec<(u32, u32)> {
    let mut result: Vec<(u32, u32)> = Vec::new();
    for (first, last) in ranges {
        match result.last_mut() {
            Some(previous) if previous.1.saturating_add(1) == *first => previous.1 = *last,
            _ => result.push((*first, *last)),
        }
    }
    result
}

#[cfg(test)]
mod tests {
    use super::{column_ranges, compact, parse_cell, row_ranges, start_of};

    #[test]
    fn cells_are_parsed() {
        assert_eq!(parse_cell("$B$7"), Some((7, 2)));
        assert_eq!(parse_cell("XFD1048576"), Some((1_048_576, 16_384)));
        for bad in ["", "7", "B", "B0", "XFE1", "ABCD1", "B1048577", "Ä1", "B7x"] {
            assert_eq!(parse_cell(bad), None, "{bad}");
        }
        assert_eq!(start_of("C3:D4 A1"), (3, 3));
    }

    #[test]
    fn cells_become_few_ranges() {
        let cells = vec![
            (2, 2),
            (1, 1),
            (1, 2),
            (2, 1),
            (5, 5),
            (2, 2),
            (1, 4),
            (2, 4),
            (3, 4),
        ];
        assert_eq!(compact(cells), ["A1:B2", "D1:D3", "E5"]);
        assert!(compact(Vec::new()).is_empty());
    }

    #[test]
    fn rows_and_columns_are_joined() {
        assert_eq!(row_ranges(&[(2, 2), (3, 3), (7, 7)]), ["2:3", "7:7"]);
        assert_eq!(column_ranges(&[(2, 4), (5, 5), (27, 27)]), ["B:E", "AA:AA"]);
    }
}
