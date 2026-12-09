/// Excel date/datetime conversion utilities (1900 & 1904 systems) and ISO-8601 formatting.

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ExcelDateTime {
    Date {
        year: i32,
        month: u8,
        day: u8,
    },
    DateTime {
        year: i32,
        month: u8,
        day: u8,
        hour: u8,
        minute: u8,
        second: u8,
        microsecond: u32,
    },
}

/// Convert an Excel serial number into `ExcelDateTime`.
/// Returns `None` if out of valid Gregorian / Python datetime bounds.
#[inline]
pub fn serial_to_datetime(serial: f64, is_1904: bool) -> Option<ExcelDateTime> {
    if !serial.is_finite() || serial < 0.0 {
        return None;
    }

    let mut days = serial.floor() as i64;
    let frac = serial - (days as f64);

    // Excel f64 serials have ~1 ms precision; round to nearest millisecond to avoid 59.999999s artifacts.
    let total_ms = (frac * 86_400_000.0).round() as u64;
    let (extra_days, rem_ms) = if total_ms >= 86_400_000 {
        (1, total_ms - 86_400_000)
    } else {
        (0, total_ms)
    };
    days += extra_days;

    // Convert Excel day count to Unix epoch days (days since 1970-01-01):
    // 1900 system: Excel serial 1 = 1900-01-01, serial 60 = bogus 1900-02-29, serial 61 = 1900-03-01.
    // Days between 1899-12-30 and 1970-01-01 is 25569.
    // 1904 system: Excel serial 0 = 1904-01-01. Days between 1904-01-01 and 1970-01-01 is 24107.
    let unix_days = if is_1904 {
        days - 24_107
    } else {
        if days == 60 {
            // Bogus Lotus 1-2-3 leap day (1900-02-29); map to 1900-02-28
            days = 59;
        }
        let adjusted = if days < 60 { days + 1 } else { days };
        adjusted - 25_569
    };

    let (year, month, day) = civil_from_days(unix_days);
    if !(1..=9999).contains(&year) {
        return None;
    }

    if rem_ms == 0 {
        Some(ExcelDateTime::Date { year, month, day })
    } else {
        let total_secs = rem_ms / 1_000;
        let microsecond = ((rem_ms % 1_000) * 1_000) as u32;
        let hour = (total_secs / 3600) as u8;
        let minute = ((total_secs % 3600) / 60) as u8;
        let second = (total_secs % 60) as u8;
        Some(ExcelDateTime::DateTime {
            year,
            month,
            day,
            hour,
            minute,
            second,
            microsecond,
        })
    }
}

/// Howard Hinnant's algorithm: proleptic Gregorian `(y, m, d)` -> days since 1970-01-01.
#[inline]
pub fn days_from_civil(y: i32, m: u8, d: u8) -> i64 {
    let y = y as i64 - i64::from(m <= 2);
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = (y - era * 400) as u64;
    let m = m as u64;
    let d = d as u64;
    let doy = (153 * (if m > 2 { m - 3 } else { m + 9 }) + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + doe as i64 - 719_468
}

/// Convert Gregorian date/datetime to Excel 1900 serial number.
#[inline]
pub fn date_to_excel_serial(year: i32, month: u8, day: u8) -> i64 {
    let unix_days = days_from_civil(year, month, day);
    let serial = unix_days + 25_569;
    // Account for Excel's bogus 1900-02-29 (serial 60)
    if serial <= 60 {
        serial - 1
    } else {
        serial
    }
}

#[inline]
pub fn datetime_to_excel_serial(
    year: i32,
    month: u8,
    day: u8,
    hour: u8,
    minute: u8,
    second: u8,
    microsecond: u32,
) -> f64 {
    let days = date_to_excel_serial(year, month, day) as f64;
    let secs =
        hour as f64 * 3600.0 + minute as f64 * 60.0 + second as f64 + microsecond as f64 * 1e-6;
    days + secs / 86_400.0
}

/// Howard Hinnant's algorithm: days since 1970-01-01 -> proleptic Gregorian `(y, m, d)`.
#[inline]
pub fn civil_from_days(z: i64) -> (i32, u8, u8) {
    let z = z + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let y = yoe as i64 + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let y = y + if m <= 2 { 1 } else { 0 };
    (y as i32, m as u8, d as u8)
}

/// Returns true if an Excel built-in `numFmtId` represents a date/time format.
#[inline]
pub fn is_builtin_date_numfmt(id: u32) -> bool {
    matches!(id, 14..=22 | 27..=36 | 45..=47 | 50..=58 | 71..=81)
}

/// Returns true if a custom Excel `formatCode` represents a date/time format.
pub fn is_date_format_code(code: &str) -> bool {
    let bytes = code.as_bytes();
    let mut i = 0;
    let mut in_quotes = false;
    let mut in_brackets = false;

    while i < bytes.len() {
        let b = bytes[i];
        if b == b'\\' && !in_quotes {
            i += 2;
            continue;
        }
        if b == b'"' {
            in_quotes = !in_quotes;
            i += 1;
            continue;
        }
        if in_quotes {
            i += 1;
            continue;
        }
        if b == b'[' {
            in_brackets = true;
            i += 1;
            continue;
        }
        if b == b']' {
            in_brackets = false;
            i += 1;
            continue;
        }
        if in_brackets {
            i += 1;
            continue;
        }
        if matches!(b, b'y' | b'Y' | b'm' | b'M' | b'd' | b'D' | b'h' | b'H' | b's' | b'S') {
            return true;
        }
        i += 1;
    }
    false
}

impl ExcelDateTime {
    /// Format as ISO-8601 string (`YYYY-MM-DD` or `YYYY-MM-DDTHH:MM:SS[.ffffff]`) into `out`.
    #[inline]
    pub fn format_iso(self, out: &mut String) {
        match self {
            Self::Date { year, month, day } => {
                let mut buf = [b'0'; 10];
                write_4digits(&mut buf[0..4], year as u32);
                buf[4] = b'-';
                write_2digits(&mut buf[5..7], month);
                buf[7] = b'-';
                write_2digits(&mut buf[8..10], day);
                out.push_str(unsafe { std::str::from_utf8_unchecked(&buf) });
            }
            Self::DateTime {
                year,
                month,
                day,
                hour,
                minute,
                second,
                microsecond,
            } => {
                let mut buf = [b'0'; 26];
                write_4digits(&mut buf[0..4], year as u32);
                buf[4] = b'-';
                write_2digits(&mut buf[5..7], month);
                buf[7] = b'-';
                write_2digits(&mut buf[8..10], day);
                buf[10] = b'T';
                write_2digits(&mut buf[11..13], hour);
                buf[13] = b':';
                write_2digits(&mut buf[14..16], minute);
                buf[16] = b':';
                write_2digits(&mut buf[17..19], second);
                let len = if microsecond > 0 {
                    buf[19] = b'.';
                    write_6digits(&mut buf[20..26], microsecond);
                    26
                } else {
                    19
                };
                out.push_str(unsafe { std::str::from_utf8_unchecked(&buf[..len]) });
            }
        }
    }
}

#[inline]
fn write_2digits(dst: &mut [u8], v: u8) {
    dst[0] = b'0' + (v / 10);
    dst[1] = b'0' + (v % 10);
}

#[inline]
fn write_4digits(dst: &mut [u8], v: u32) {
    dst[0] = b'0' + ((v / 1000) % 10) as u8;
    dst[1] = b'0' + ((v / 100) % 10) as u8;
    dst[2] = b'0' + ((v / 10) % 10) as u8;
    dst[3] = b'0' + (v % 10) as u8;
}

#[inline]
fn write_6digits(dst: &mut [u8], v: u32) {
    dst[0] = b'0' + ((v / 100_000) % 10) as u8;
    dst[1] = b'0' + ((v / 10_000) % 10) as u8;
    dst[2] = b'0' + ((v / 1_000) % 10) as u8;
    dst[3] = b'0' + ((v / 100) % 10) as u8;
    dst[4] = b'0' + ((v / 10) % 10) as u8;
    dst[5] = b'0' + (v % 10) as u8;
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_serial_to_datetime_1900() {
        assert_eq!(
            serial_to_datetime(1.0, false),
            Some(ExcelDateTime::Date { year: 1900, month: 1, day: 1 })
        );
        assert_eq!(
            serial_to_datetime(61.0, false),
            Some(ExcelDateTime::Date { year: 1900, month: 3, day: 1 })
        );
        // 2026-12-10 -> serial 46366
        assert_eq!(
            serial_to_datetime(46366.0, false),
            Some(ExcelDateTime::Date { year: 2026, month: 12, day: 10 })
        );
        assert_eq!(
            serial_to_datetime(46366.5, false),
            Some(ExcelDateTime::DateTime {
                year: 2026,
                month: 12,
                day: 10,
                hour: 12,
                minute: 0,
                second: 0,
                microsecond: 0,
            })
        );
        assert_eq!(date_to_excel_serial(2026, 12, 10), 46366);
        assert_eq!(date_to_excel_serial(1900, 1, 1), 1);
        assert_eq!(date_to_excel_serial(1900, 3, 1), 61);
        let ser = datetime_to_excel_serial(2026, 12, 10, 14, 30, 0, 0);
        assert_eq!(
            serial_to_datetime(ser, false),
            Some(ExcelDateTime::DateTime {
                year: 2026,
                month: 12,
                day: 10,
                hour: 14,
                minute: 30,
                second: 0,
                microsecond: 0,
            })
        );
    }

    #[test]
    fn test_date_format_code() {
        assert!(is_date_format_code("yyyy-mm-dd"));
        assert!(is_date_format_code("[$-409]mmmm d, yyyy;@"));
        assert!(!is_date_format_code("#,##0.00"));
        assert!(!is_date_format_code("\"date\" 0.00"));
        assert!(!is_date_format_code("[Red]0.00"));
    }

    #[test]
    fn test_iso_format() {
        let mut s = String::new();
        ExcelDateTime::Date { year: 2026, month: 12, day: 10 }.format_iso(&mut s);
        assert_eq!(s, "2026-12-10");
        s.clear();
        ExcelDateTime::DateTime {
            year: 2026,
            month: 1,
            day: 5,
            hour: 9,
            minute: 8,
            second: 7,
            microsecond: 123,
        }
        .format_iso(&mut s);
        assert_eq!(s, "2026-01-05T09:08:07.000123");
    }
}
