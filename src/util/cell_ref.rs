use crate::error::{Result, TurboError};

pub const MAX_ROWS: usize = 1_048_576;
pub const MAX_COLS: usize = 16_384;

/// Encode a 0-based column index into Excel column letters (A..XFD) on the stack.
/// Returns `(buf, start_offset)` so `&buf[start..]` is the valid ASCII slice.
#[inline]
pub fn col_to_letters_buf(mut col: usize) -> ([u8; 4], usize) {
    let mut buf = [0u8; 4];
    let mut idx = 4;
    loop {
        idx -= 1;
        buf[idx] = (col % 26) as u8 + b'A';
        if col < 26 {
            break;
        }
        col = col / 26 - 1;
    }
    (buf, idx)
}

/// Precompute Excel column letters for `0..count` as compact byte slices.
pub fn precompute_col_letters(count: usize) -> Vec<Box<[u8]>> {
    (0..count)
        .map(|c| {
            let (buf, start) = col_to_letters_buf(c);
            buf[start..].into()
        })
        .collect()
}

/// Parse an Excel cell reference like `b"AB123"` into 0-based `(row, col)`.
#[inline]
pub fn parse_cell_ref(s: &[u8]) -> Option<(usize, usize)> {
    let mut col: usize = 0;
    let mut i = 0;
    while i < s.len() {
        let b = s[i];
        if b.is_ascii_uppercase() {
            col = col * 26 + (b - b'A') as usize + 1;
            i += 1;
        } else if b.is_ascii_lowercase() {
            col = col * 26 + (b - b'a') as usize + 1;
            i += 1;
        } else {
            break;
        }
    }
    if i == 0 || i == s.len() {
        return None;
    }

    let mut row: usize = 0;
    while i < s.len() {
        let b = s[i];
        if !b.is_ascii_digit() {
            return None;
        }
        row = row * 10 + (b - b'0') as usize;
        i += 1;
    }
    if row == 0 {
        return None;
    }
    Some((row - 1, col - 1))
}

/// Parse an Excel column letter prefix (e.g. `b"AB"`) into 0-based column index.
#[inline]
pub fn parse_col_letters(s: &[u8]) -> Option<usize> {
    if s.is_empty() {
        return None;
    }
    let mut col: usize = 0;
    for &b in s {
        let v = if b.is_ascii_uppercase() {
            (b - b'A') as usize + 1
        } else if b.is_ascii_lowercase() {
            (b - b'a') as usize + 1
        } else {
            return None;
        };
        col = col * 26 + v;
    }
    Some(col - 1)
}

/// Validate an Excel worksheet name against OOXML rules.
pub fn validate_sheet_name(name: &str) -> Result<()> {
    if name.is_empty() {
        return Err(TurboError::value("Sheet name cannot be empty"));
    }
    if name.chars().count() > 31 {
        return Err(TurboError::value(format!(
            "Sheet name '{name}' exceeds Excel's 31-character limit"
        )));
    }
    if name.starts_with('\'') || name.ends_with('\'') {
        return Err(TurboError::value(format!(
            "Sheet name '{name}' cannot start or end with an apostrophe"
        )));
    }
    if name
        .bytes()
        .any(|b| matches!(b, b'\\' | b'/' | b'?' | b'*' | b'[' | b']' | b':'))
    {
        return Err(TurboError::value(format!(
            "Sheet name '{name}' contains invalid character (\\ / ? * [ ] :)"
        )));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_col_to_letters() {
        let to_str = |c| {
            let (b, s) = col_to_letters_buf(c);
            std::str::from_utf8(&b[s..]).unwrap().to_owned()
        };
        assert_eq!(to_str(0), "A");
        assert_eq!(to_str(25), "Z");
        assert_eq!(to_str(26), "AA");
        assert_eq!(to_str(27), "AB");
        assert_eq!(to_str(701), "ZZ");
        assert_eq!(to_str(702), "AAA");
        assert_eq!(to_str(MAX_COLS - 1), "XFD");
    }

    #[test]
    fn test_parse_cell_ref() {
        assert_eq!(parse_cell_ref(b"A1"), Some((0, 0)));
        assert_eq!(parse_cell_ref(b"Z10"), Some((9, 25)));
        assert_eq!(parse_cell_ref(b"AA100"), Some((99, 26)));
        assert_eq!(parse_cell_ref(b"XFD1048576"), Some((1_048_575, 16_383)));
        assert_eq!(parse_cell_ref(b"A0"), None);
        assert_eq!(parse_cell_ref(b"123"), None);
    }

    #[test]
    fn test_validate_sheet_name() {
        assert!(validate_sheet_name("Sheet1").is_ok());
        assert!(validate_sheet_name("销售数据_2026").is_ok());
        assert!(validate_sheet_name("").is_err());
        assert!(validate_sheet_name("a/b").is_err());
        assert!(validate_sheet_name("'abc").is_err());
        assert!(validate_sheet_name(&"a".repeat(32)).is_err());
    }
}
