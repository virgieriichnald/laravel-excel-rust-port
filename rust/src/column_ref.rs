//! Excel column references as PHP writes them in `formatColumn`, `setWidth` and `freezePane`:
//! `'B'` for one column, `'B:D'` for a range. Columns are 1-based; the grid is `1..=16384`.

/// Excel's last column (XFD).
pub const MAX_COLUMN: usize = 16_384;

/// `"A"` -> 1, `"AA"` -> 27, `"XFD"` -> 16384. Case-insensitive. None for anything else.
pub fn column_number(letters: &str) -> Option<usize> {
    let letters = letters.trim();
    if letters.is_empty() || letters.len() > 3 {
        return None;
    }
    let mut n = 0usize;
    for b in letters.bytes() {
        if !b.is_ascii_alphabetic() {
            return None;
        }
        n = n * 26 + (b.to_ascii_uppercase() - b'A' + 1) as usize;
    }
    (1..=MAX_COLUMN).contains(&n).then_some(n)
}

/// Expands `"B"` into `[2]` and `"B:D"` into `[2, 3, 4]`. None when either end is invalid
/// or the range is reversed.
pub fn expand_column_spec(spec: &str) -> Option<Vec<usize>> {
    // `$` anchors are accepted, as PhpSpreadsheet's Coordinate accepts them.
    let spec: String = spec.trim().chars().filter(|c| *c != '$').collect();
    let spec = spec.as_str();
    match spec.split_once(':') {
        None => column_number(spec).map(|c| vec![c]),
        Some((a, b)) => {
            let (a, b) = (column_number(a.trim())?, column_number(b.trim())?);
            (a <= b).then(|| (a..=b).collect())
        }
    }
}

/// Parses a cell reference such as `"A2"` into 1-based `(row, column)`.
/// Row must be at least 1 and at most 1048576; column as in `column_number`.
pub fn parse_cell(cell: &str) -> Option<(usize, usize)> {
    let cell: String = cell.trim().chars().filter(|c| *c != '$').collect();
    let cell = cell.as_str();
    let split = cell.find(|c: char| c.is_ascii_digit())?;
    let (letters, digits) = cell.split_at(split);
    let col = column_number(letters)?;
    let row: usize = digits.parse().ok()?;
    (1..=1_048_576).contains(&row).then_some((row, col))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn letters_map_to_numbers() {
        assert_eq!(column_number("A"), Some(1));
        assert_eq!(column_number("z"), Some(26));
        assert_eq!(column_number("AA"), Some(27));
        assert_eq!(column_number("XFD"), Some(16_384));
        assert_eq!(column_number("XFE"), None);
        assert_eq!(column_number(""), None);
        assert_eq!(column_number("A1"), None);
    }

    #[test]
    fn cells_parse_to_row_and_column() {
        assert_eq!(parse_cell("A2"), Some((2, 1)));
        assert_eq!(parse_cell("c10"), Some((10, 3)));
        assert_eq!(parse_cell("A0"), None);
        assert_eq!(parse_cell("A1048577"), None);
        assert_eq!(parse_cell("2A"), None);
        assert_eq!(parse_cell("A"), None);
        assert_eq!(parse_cell("$A$2"), Some((2, 1)));
        assert_eq!(expand_column_spec("$B:$D"), Some(vec![2, 3, 4]));
    }

    #[test]
    fn ranges_expand_and_reject_reversed() {
        assert_eq!(expand_column_spec("B"), Some(vec![2]));
        assert_eq!(expand_column_spec("B:D"), Some(vec![2, 3, 4]));
        assert_eq!(expand_column_spec("D:B"), None);
        assert_eq!(expand_column_spec("B:"), None);
    }
}
