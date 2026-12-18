//! Excel serial date conversion, matching PhpSpreadsheet's 1900 date system.
//!
//! Excel treats 1900 as a leap year (serial 60 = the non-existent 1900-02-29), so
//! serials below 61 are shifted by one day relative to the real calendar.

/// Days from civil date to 1970-01-01 (proleptic Gregorian), Howard Hinnant's algorithm.
pub fn days_from_civil(y: i64, m: i64, d: i64) -> i64 {
    let y = if m <= 2 { y - 1 } else { y };
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = y - era * 400;
    let mp = (m + 9) % 12;
    let doy = (153 * mp + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146097 + doe - 719468
}

/// Inverse of `days_from_civil`: returns (year, month, day).
pub fn civil_from_days(z: i64) -> (i64, i64, i64) {
    let z = z + 719468;
    let era = if z >= 0 { z } else { z - 146096 } / 146097;
    let doe = z - era * 146097;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
    let y = yoe + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    (if m <= 2 { y + 1 } else { y }, m, d)
}

/// Days from 1899-12-30 (the base used for Excel serials) to 1970-01-01.
fn epoch_1899_offset() -> i64 {
    days_from_civil(1899, 12, 30)
}

/// Converts a calendar date and time of day to an Excel serial number.
/// `seconds` is seconds since midnight (0..86400).
pub fn to_excel_serial(y: i64, m: i64, d: i64, seconds: i64) -> f64 {
    let mut days = days_from_civil(y, m, d) - epoch_1899_offset();
    // Dates on or before 1900-02-28 are one day less than the raw count (Excel's leap-year bug).
    if days <= 60 {
        days -= 1;
    }
    days as f64 + seconds as f64 / 86400.0
}

/// Converts an Excel serial number to (year, month, day, seconds since midnight), as
/// `Shared\Date::excelToDateTimeObject` does: the time is rounded to microseconds, and its whole seconds kept
/// (PHP's H:i:s shows them truncated). A serial below 1 is counted from 1970-01-01 (PHP's epoch for that
/// range), and serials 1 to 59 use the 1899-12-31 base, so 60 is 1900-02-28. `None` when the serial is not
/// finite or too far out for the calendar.
pub fn from_excel_serial(serial: f64) -> Option<(i64, i64, i64, i64)> {
    if !serial.is_finite() || serial.abs() > 1e12 {
        return None;
    }
    let whole = serial.floor() as i64;
    let frac = serial - serial.floor();
    let total_micro = (frac * 86_400.0 * 1_000_000.0).round() as i64;
    let days = whole + total_micro.div_euclid(86_400_000_000);
    let seconds = total_micro.rem_euclid(86_400_000_000) / 1_000_000;
    if serial < 1.0 {
        let (y, m, d) = civil_from_days(days + days_from_civil(1970, 1, 1));
        return Some((y, m, d, seconds));
    }
    // Serials 1..=59 map one day earlier in the 1899 base; from 60 on, the base is 1899-12-30.
    let base = if whole < 60 { epoch_1899_offset() + 1 } else { epoch_1899_offset() };
    let (y, m, d) = civil_from_days(days + base);
    Some((y, m, d, seconds))
}

/// PhpSpreadsheet `Shared\Date::stringToExcel` (PHP 8.3, UTC clock). See `php_date_string_to_excel_on`.
pub fn php_date_string_to_excel(text: &str) -> Option<f64> {
    php_date_string_to_excel_on(text, utc_today())
}

/// Today's date (UTC) as `(year, month, day)`. PhpSpreadsheet fills a missing or zero year, month or day
/// from the current date, and PHP runs in UTC here.
fn utc_today() -> (i64, i64, i64) {
    let secs = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_secs() as i64)
        .unwrap_or(0);
    civil_from_days(secs.div_euclid(86400))
}

/// The same conversion with an explicit "today", so results can be checked against PHP on a fixed day.
///
/// Verified against PhpSpreadsheet 5.13 / PHP 8.3 (see the differential tables in the tests):
/// - a 4-digit year decides where the year is: `Y m d`, `d m Y`, `d/m/Y`; the month may be a name
///   (`Jan`, `January`, `Sept`);
/// - two tokens without a year take the current year, except that a second token of 30..=99 is a year
///   (`Jan 31` = 1931-01-01); a 4-digit year gives day 1 (`Jan 2024`); `2024 05` = 2024-01-05;
/// - a zero day, month or year is replaced by today's value, so `2024-00-00` is today's day and month in 2024;
/// - numeric pairs try day/month first and then month/day (`0 15` = 15 December);
/// - an optional time after one space: `H:i`, `H:i:s`, `H:i:s.fraction`. Hours wrap modulo 24 (`25:00` = 01:00),
///   minutes and seconds must be 0..=59. A fraction of a second is ignored, unless its value is above 31,
///   which PHP rejects (`.5`, `.12` are fine; `.55`, `.123` are not).
///
/// Returns `None` where PHP returns `false` (which `(float)` turns into 0).
///
/// Two-digit years follow PHP's `date_parse` guess for triplets without zeros (§59). Deviations (not reproduced):
/// two-digit years with a zero part and with a time, a year-less date with a time
/// in numeric form, `2024 0`, and a year 0. These are listed in PORTING-RUST.md section 25.
pub fn php_date_string_to_excel_on(text: &str, today: (i64, i64, i64)) -> Option<f64> {
    let (date, time) = match text.rfind(' ') {
        Some(p) if text[p + 1..].contains(':') => (&text[..p], Some(&text[p + 1..])),
        _ => (text, None),
    };
    let seconds = match time {
        None => 0.0,
        Some(t) => php_time_seconds(t)?,
    };
    let tokens: Vec<&str> = date.split([' ', '.', '/', '-']).collect();
    let has_time_fraction = time.is_some_and(|t| t.contains('.'));
    let (y, m, d) = resolve_date_tokens(&tokens, time.is_some(), has_time_fraction, today)?;
    let serial = to_excel_serial_checked(y, m, d)?;
    let total = serial + seconds / 86400.0;
    // Serials below 1 (before 1900-01-01, or year 0) are rejected by PHP.
    (total >= 1.0).then_some(total)
}

/// Excel serial for a calendar date, after the 1900 leap-day rule and calendar validation.
fn to_excel_serial_checked(y: i64, m: i64, d: i64) -> Option<f64> {
    // Excel's 1900 leap day (serial 60) exists; any other impossible date is rejected.
    if y == 1900 && m == 2 && d == 29 {
        return Some(60.0);
    }
    if !valid_parts((y, m, d)) {
        return None;
    }
    Some(to_excel_serial(y, m, d, 0))
}

/// Tokens of the date part to `(year, month, day)`, with PhpSpreadsheet's zero and missing-part rules applied.
/// Returns `None` where PHP gives `false`; the calendar check happens afterwards.
fn resolve_date_tokens(tokens: &[&str], has_time: bool, has_time_fraction: bool, today: (i64, i64, i64)) -> Option<(i64, i64, i64)> {
    let ty = today.0;
    // Without a year, PHP's token count changes when the seconds have a fraction ("Jan 15 10:30:00.5" is false
    // for some fractions and wrong for others), so these are rejected.
    if tokens.len() == 2 && has_time_fraction {
        return None;
    }
    let numeric = |t: &str| (1..=4).contains(&t.len()) && t.bytes().all(|b| b.is_ascii_digit());
    let num = |t: &str| t.parse::<i64>().ok();
    let (y, m, d) = match tokens {
        [a, b, c] if numeric(a) && numeric(b) && numeric(c) => {
            let (ai, bi, ci) = (num(a)?, num(b)?, num(c)?);
            if a.len() == 4 {
                (ai, bi, ci)
            } else if c.len() == 4 {
                // Day/month/year first; if that is not a date, month/day/year (`01/15/2024` = 15 January).
                if valid_parts((ci, bi, ai)) || !valid_parts((ci, ai, bi)) {
                    (ci, bi, ai)
                } else {
                    (ci, ai, bi)
                }
            } else if a.len() <= 2 && b.len() <= 2 && c.len() <= 2 && !has_time {
                // A two-digit year (§59). A zero part takes today's value.
                if ai == 0 || bi == 0 || ci == 0 {
                    zero_part_parts(ai, bi, ci, today)?
                } else {
                    two_digit_year_parts(ai, bi, ci)?
                }
            } else {
                return None;
            }
        }
        [a, name, c] if numeric(a) && numeric(c) => {
            let m = month_number(name)?;
            if a.len() == 4 {
                (num(a)?, m, num(c)?)
            } else if c.len() == 4 {
                (num(c)?, m, num(a)?)
            } else {
                return None;
            }
        }
        [name, a, c] if numeric(a) && c.len() == 4 && numeric(c) => (num(c)?, month_number(name)?, num(a)?),
        [name, n] if numeric(n) && month_number(name).is_some() => {
            let m = month_number(name)?;
            let value = num(n)?;
            if n.len() == 4 {
                (value, m, 1)
            } else if has_time {
                if value > 31 {
                    return None;
                }
                (ty, m, value)
            } else if value > 29 && value < 100 {
                (1900 + value, m, 1)
            } else if n.len() <= 2 {
                (ty, m, value)
            } else {
                return None;
            }
        }
        [n, name] if numeric(n) && month_number(name).is_some() => {
            let m = month_number(name)?;
            let value = num(n)?;
            // With a time, PHP accepts only a zero day ("0 Jan 10:30"); "15 Jan 10:30" is false.
            if has_time && value != 0 {
                return None;
            }
            (ty, m, value)
        }
        [a, b] if numeric(a) && numeric(b) => {
            if has_time {
                return None;
            }
            let (ai, bi) = (num(a)?, num(b)?);
            if a.len() == 4 {
                if bi == 0 || b.len() == 4 {
                    return None;
                }
                (ai, 1, bi)
            } else if b.len() == 4 {
                if ai == 0 {
                    return None;
                }
                (bi, 1, ai)
            } else if b.len() == 2 && (30..100).contains(&bi) {
                (1900 + bi, 1, ai)
            } else {
                // Day/month first; if that is not a date, month/day (`0 15` = 15 December).
                let dm = (ty, bi, ai);
                let md = (ty, ai, bi);
                return Some(resolve_zero_parts(dm, today)).filter(|r| valid_parts(*r))
                    .or_else(|| Some(resolve_zero_parts(md, today)).filter(|r| valid_parts(*r)));
            }
        }
        _ => return None,
    };
    Some(resolve_zero_parts((y, m, d), today))
}

/// Three numbers of at most two digits, none zero, with no 4-digit year: PHP's `date_parse` picks the year
/// and the order from the values (PORTING-RUST.md §59). A year 32 to 99 is 1932 to 1999, and 1 to 31 is
/// 2001 to 2031. The rules were checked against PhpSpreadsheet for every such triplet from 1 to 99.
fn two_digit_year_parts(a: i64, b: i64, c: i64) -> Option<(i64, i64, i64)> {
    let year = |v: i64| if v >= 32 { 1900 + v } else { 2000 + v };
    let parts = if a > 31 && c <= 31 {
        // The year comes first: yy/mm/dd.
        (year(a), b, c)
    } else if c > 31 {
        // The year comes last: a month and a day, in the order the second number allows.
        if a > 31 {
            return None;
        }
        if b <= 12 {
            (year(c), b, a)
        } else {
            (year(c), a, b)
        }
    } else if b > 12 {
        (year(b), a, c)
    } else if b == 12 || c >= 12 || a == 31 {
        (year(a), b, c)
    } else {
        (year(c), b, a)
    };
    valid_parts(parts).then_some(parts)
}

/// Three numbers of at most two digits, one of them zero (§59). `DateValue::fromString2` turns numbers 32 to 99
/// into 1932 to 1999, and a zero third number into the current year. `setUpArray` then reads "a-b-c" with
/// `date_parse`; a month above 12 is a parse error, and "b-a-c" is read instead. A zero part of the result
/// takes today's value (`replaceIfEmpty`), and the date must be valid. The rules were checked against
/// PhpSpreadsheet for all 397 triplets with a zero part.
fn zero_part_parts(a: i64, b: i64, c: i64, today: (i64, i64, i64)) -> Option<(i64, i64, i64)> {
    let year_if_above_31 = |v: i64| if v > 31 && v < 100 { 1900 + v } else { v };
    let (tv1, tv2) = (year_if_above_31(a), year_if_above_31(b));
    let mut tv3 = year_if_above_31(c);
    if tv3 == 0 {
        // `strtok(...) ?: format('Y')`: a zero last number is empty, so the current year is used.
        tv3 = today.0;
    }
    // `adjustYear`: a small last number after a small first and second is a year 2000 to 2011.
    if tv1 < 31 && tv2 < 12 && tv3 < 12 {
        tv3 += 2000;
    }
    // timelib on "x-y-z": a year last gives (z, y, x); otherwise the year is 2000 + x (or x, if it is a year).
    let parse = |x: i64, y: i64, z: i64| {
        let (year, month, day) = if z >= 1000 {
            (z, y, x)
        } else {
            (if x >= 1000 { x } else { 2000 + x }, y, z)
        };
        (month <= 12).then_some((year, month, day))
    };
    let (year, month, day) = parse(tv1, tv2, tv3).or_else(|| parse(tv2, tv1, tv3))?;
    let parts = (year, if month == 0 { today.1 } else { month }, if day == 0 { today.2 } else { day });
    valid_parts(parts).then_some(parts)
}

/// Replace zero month or day with today's, as PhpSpreadsheet's `replaceIfEmpty` does.
fn resolve_zero_parts((y, m, d): (i64, i64, i64), today: (i64, i64, i64)) -> (i64, i64, i64) {
    let (_, tm, td) = today;
    (y, if m == 0 { tm } else { m }, if d == 0 { td } else { d })
}

/// True when the parts make a valid date (used for the day/month then month/day fallback).
fn valid_parts((y, m, d): (i64, i64, i64)) -> bool {
    if y == 1900 && m == 2 && d == 29 {
        return true;
    }
    (1..=12).contains(&m) && (1..=days_in_month(y, m)).contains(&d)
}

/// English month name or its three-letter abbreviation (case-insensitive) to 1..=12.
fn month_number(token: &str) -> Option<i64> {
    const NAMES: [&str; 12] = [
        "january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december",
    ];
    if !(3..=9).contains(&token.len()) || !token.bytes().all(|b| b.is_ascii_alphabetic()) {
        return None;
    }
    let lower = token.to_ascii_lowercase();
    if lower == "sept" {
        return Some(9);
    }
    NAMES
        .iter()
        .position(|n| *n == lower || (lower.len() == 3 && n.starts_with(lower.as_str())))
        .map(|i| i as i64 + 1)
}

/// `H:i`, `H:i:s` or `H:i:s.fraction` to seconds since midnight (hours taken modulo 24).
fn php_time_seconds(text: &str) -> Option<f64> {
    let parts: Vec<&str> = text.split(':').collect();
    if !(2..=3).contains(&parts.len()) {
        return None;
    }
    let two_digits = |t: &str| (1..=2).contains(&t.len()) && t.bytes().all(|b| b.is_ascii_digit());
    if !two_digits(parts[0]) || !two_digits(parts[1]) {
        return None;
    }
    let hours: i64 = parts[0].parse().ok()?;
    let minutes: i64 = parts[1].parse().ok()?;
    let sec_text = match parts.get(2) {
        None => "0",
        Some(sec) => match sec.split_once('.') {
            Some((whole, fraction)) => {
                if fraction.is_empty() || !fraction.bytes().all(|b| b.is_ascii_digit()) {
                    return None;
                }
                // PhpSpreadsheet splits the date on '.', so a fraction token above 31 becomes an extra year.
                if fraction.parse::<f64>().ok()? > 31.0 {
                    return None;
                }
                whole
            }
            None => sec,
        },
    };
    if !two_digits(sec_text) {
        return None;
    }
    let seconds: i64 = sec_text.parse().ok()?;
    if minutes > 59 || seconds > 59 {
        return None;
    }
    Some(((hours % 24) * 3600 + minutes * 60 + seconds) as f64)
}

fn days_in_month(y: i64, m: i64) -> i64 {
    match m {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        _ => {
            let leap = (y % 4 == 0 && y % 100 != 0) || y % 400 == 0;
            if leap { 29 } else { 28 }
        }
    }
}

/// PHP `(int)` on a float: NaN and INF give 0; values outside the i64 range wrap modulo 2^64.
pub fn php_int(f: f64) -> i64 {
    if !f.is_finite() {
        return 0;
    }
    const TWO64: f64 = 18446744073709551616.0;
    const TWO63: f64 = 9223372036854775808.0;
    let mut dmod = f % TWO64;
    if dmod < -TWO63 {
        dmod += TWO64;
    } else if dmod > TWO63 - 1.0 {
        dmod -= TWO64;
    }
    dmod as i64
}

#[cfg(test)]
mod tests {
    /// The day PHP was run on when the expected values were recorded.
    const TODAY: (i64, i64, i64) = (2026, 12, 18);

    fn conv(text: &str) -> Option<f64> {
        php_date_string_to_excel_on(text, TODAY)
    }

    use super::*;
    #[test]
    fn two_digit_year_triplets_match_phpspreadsheet() {
        // tests/fixtures/php_triplet_dates.txt: PhpSpreadsheet stringToExcel for every triplet of the values
        // 0, 1, 2, 5, 12, 13, 24, 31, 32, 69, 70, 99, separated by `/`. Empty = PHP returned false (§59).
        let table = include_str!("../tests/fixtures/php_triplet_dates.txt");
        let mut checked = 0;
        let mut zero_parts = 0;
        for line in table.lines() {
            let (input, php) = line.split_once('\t').unwrap();
            if input.split('/').any(|p| p == "0") {
                zero_parts += 1;
            }
            let expected: Option<f64> = if php.is_empty() { None } else { Some(php.parse().unwrap()) };
            assert_eq!(php_date_string_to_excel_on(input, TODAY), expected, "{input}");
            checked += 1;
        }
        assert_eq!((checked, zero_parts), (1728, 397));
    }

    #[test]
    fn date_strings_match_phpspreadsheet_string_to_excel() {
        // Values recorded from PhpSpreadsheet Shared\Date::stringToExcel (PHP 8.3).
        assert_eq!(conv("2024-01-15"), Some(45306.0));
        assert_eq!(conv("2024-1-5"), Some(45296.0));
        assert_eq!(conv("15/01/2024"), Some(45306.0));
        assert_eq!(conv("2024/01/15"), Some(45306.0));
        assert_eq!(conv("2024-01-15 10:30:00"), Some(45306.4375));
        assert_eq!(conv("2024-01-15 10:30"), Some(45306.4375));
        assert_eq!(conv("1900-03-01"), Some(61.0));
        assert_eq!(conv("2024-02-30"), None);
        assert_eq!(conv("2024-01-15T10:30:00"), None);
        assert_eq!(conv(" 2024-01-15 "), None);
        assert_eq!(conv("45292.75"), None);
    }

    #[test]
    fn date_string_formats_match_phpspreadsheet() {
        // Values recorded from PhpSpreadsheet Shared\Date::stringToExcel (PHP 8.3).
        assert_eq!(conv("01/02/2024"), Some(45323.0)); // d/m/Y: 1 Feb 2024
        assert_eq!(conv("2024-02-03"), Some(45325.0));
        for s in ["15 Jan 2024", "Jan 15 2024", "15-Jan-2024", "15.01.2024", "2024.01.15", "15 January 2024",
                  "January 15 2024", "2024 Jan 15", "15/Jan/2024"] {
            assert_eq!(conv(s), Some(45306.0), "{s}");
        }
        // The fraction of a second is ignored by PhpSpreadsheet: 10:30:00.5 is 10:30:00.
        // Hours wrap modulo 24, as PhpSpreadsheet does.
        assert_eq!(conv("2024-01-15 25:00:00"), Some(45306.0 + 1.0 / 24.0));
        assert_eq!(conv("2024-01-15 24:00:00"), Some(45306.0));
        assert_eq!(conv("2024-01-15 48:00:00"), Some(45306.0));
        // Rejected by PHP too.
        for s in ["2024-01-15 10:60", "2024-01-15 10:30:75", "2024-01-15 100:00:00", "2024-01-15 10:30:00:00",
                  "2024-01-15 10", "2024-01-15 10:30:00 PM", "20240115", "2024-01-15.5", "2024-01-15 99:99:99"] {
            assert_eq!(conv(s), None, "{s}");
        }
    }

    #[test]
    fn date_strings_differential_table_from_phpspreadsheet() {
        // Generated from PhpSpreadsheet Shared\\Date::stringToExcel (PHP 8.3). None = PHP returned false.
        // Excluded on purpose (documented deviations in PORTING-RUST.md section 25):
        // two-digit years (PHP's date_parse guesses them), a zero day with a year-only pair ("0 1930"),
        // "2024-0-0" (PHP rejects it, while "2024-00-00" is accepted), and quirks of year-less dates with a time
        // ("Jan 100 10:30", "Jan 32 10:30", fractions such as "Jan 15 10:30:00.55").
        let cases: &[(&str, Option<f64>)] = &[
        ("2024-01-15", Some(45306.0)),
        ("2024-1-5", Some(45296.0)),
        ("2024-02-29", Some(45351.0)),
        ("2023-02-29", None),
        ("2000-02-29", Some(36585.0)),
        ("1900-02-28", Some(59.0)),
        ("1900-03-01", Some(61.0)),
        ("1900-01-01", Some(1.0)),
        ("1900-02-29", Some(60.0)),
        ("1899-12-31", None),
        ("1800-01-01", None),
        ("0000-01-01", None),
        ("0100-01-01", None),
        ("2024-12-31", Some(45657.0)),
        ("2024-04-31", None),
        ("2024-00-01", Some(45627.0)),
        ("2024-00-31", Some(45657.0)),
        ("2023-00-10", Some(45270.0)),
        ("2024-13-10", None),
        ("9999-12-31", Some(2958465.0)),
        ("15/01/2024", Some(45306.0)),
        ("01/02/2024", Some(45323.0)),
        ("31/12/2024", Some(45657.0)),
        ("1/1/2024", Some(45292.0)),
        ("2024/01/15", Some(45306.0)),
        ("2024/1/5", Some(45296.0)),
        ("15.01.2024", Some(45306.0)),
        ("2024.01.15", Some(45306.0)),
        ("01/15/2024", Some(45306.0)),
        ("13/13/2024", None),
        ("15/00/2024", Some(45641.0)),
        ("00/00/2024", Some(45644.0)),
        ("00-00-2024", Some(45644.0)),
        ("0-0-2024", Some(45644.0)),
        ("00 00 2024", Some(45644.0)),
        ("2024-00-00", Some(45644.0)),
        ("2024-02-00", Some(45340.0)),
        ("2024-01-00", Some(45309.0)),
        ("2024-0-15", Some(45641.0)),
        ("2024-00-15", Some(45641.0)),
        ("2024-00-10", Some(45636.0)),
        ("2024-13-00", None),
        ("15 Jan 2024", Some(45306.0)),
        ("Jan 15 2024", Some(45306.0)),
        ("15-Jan-2024", Some(45306.0)),
        ("15 January 2024", Some(45306.0)),
        ("January 15 2024", Some(45306.0)),
        ("2024 Jan 15", Some(45306.0)),
        ("15/Jan/2024", Some(45306.0)),
        ("1 May 2020", Some(43952.0)),
        ("May 1 2020", Some(43952.0)),
        ("30 Feb 2024", None),
        ("15 Sept 2024", Some(45550.0)),
        ("15 Sep 2024", Some(45550.0)),
        ("15 Sept. 2024", None),
        ("15 Foo 2024", None),
        ("Jan 00 2024", Some(45309.0)),
        ("00 Jan 2024", Some(45309.0)),
        ("2024 Jan 00", Some(45309.0)),
        ("0 Jan 2024", Some(45309.0)),
        ("Jan 0 2024", Some(45309.0)),
        ("Jan 15", Some(46037.0)),
        ("15 Jan", Some(46037.0)),
        ("Jan 31", Some(11324.0)),
        ("31 Jan", Some(46053.0)),
        ("Jan 30", Some(10959.0)),
        ("Jan 29", Some(46051.0)),
        ("Jan 28", Some(46050.0)),
        ("Jan 0", Some(46040.0)),
        ("0 Jan", Some(46040.0)),
        ("00 Jan", Some(46040.0)),
        ("Jan 00", Some(46040.0)),
        ("Jan 1", Some(46023.0)),
        ("1 Jan", Some(46023.0)),
        ("Jan 2", Some(46024.0)),
        ("2 Jan", Some(46024.0)),
        ("Jan 99", Some(36161.0)),
        ("Jan 100", None),
        ("Jan 1930", Some(10959.0)),
        ("Jan 2024", Some(45292.0)),
        ("Jan 2030", Some(47484.0)),
        ("Jan 3000", Some(401769.0)),
        ("2024 Jan", None),
        ("15 Sept", Some(46280.0)),
        ("Sept 15", Some(46280.0)),
        ("15 Sep", Some(46280.0)),
        ("Jan 32", Some(11689.0)),
        ("15/01", Some(46037.0)),
        ("15/31", Some(11338.0)),
        ("15/30", Some(10973.0)),
        ("15/29", None),
        ("31/01", Some(46053.0)),
        ("31/12", Some(46387.0)),
        ("15/0", Some(46371.0)),
        ("0/1", Some(46040.0)),
        ("0/01", Some(46040.0)),
        ("0/0", Some(46374.0)),
        ("0 15", Some(46371.0)),
        ("1 1930", Some(10959.0)),
        ("15 1930", Some(10973.0)),
        ("15 2024", Some(45306.0)),
        ("1 2024", Some(45292.0)),
        ("2024 01", Some(45292.0)),
        ("2024 05", Some(45296.0)),
        ("2024 12", Some(45303.0)),
        ("2024 31", Some(45322.0)),
        ("2024 13", Some(45304.0)),
        ("2024 0", None),
        ("2024 1930", None),
        ("2024 Jan", None),
        ("1900 01", Some(1.0)),
        ("1900 5", Some(5.0)),
        ("2024-01-15 10:30:00", Some(45306.4375)),
        ("2024-01-15 10:30", Some(45306.4375)),
        ("2024-01-15 9:05:07", Some(45306.37855324074)),
        ("2024-01-15 00:00:00", Some(45306.0)),
        ("2024-01-15 23:59:59", Some(45306.99998842592)),
        ("2024-01-15 10:30:00.5", Some(45306.4375)),
        ("2024-01-15 10:30:00.12", Some(45306.4375)),
        ("2024-01-15 10:30:00.0", Some(45306.4375)),
        ("2024-01-15 10:30:00.0031", Some(45306.4375)),
        ("2024-01-15 10:30:00.031", Some(45306.4375)),
        ("2024-01-15 10:30:00.032", None),
        ("2024-01-15 10:30:00.9", Some(45306.4375)),
        ("2024-01-15 10:30:00.99", None),
        ("2024-01-15 10:30:00.31", Some(45306.4375)),
        ("2024-01-15 10:30:00.123", None),
        ("2024-01-15 10:30:00.55", None),
        ("2024-01-15 10:30:00.9999", None),
        ("2024-01-15 10:30:00.1234567", None),
        ("2024-01-15 10:30:00.000000000000000000000001", Some(45306.4375)),
        ("2024-01-15 25:00:00", Some(45306.041666666664)),
        ("2024-01-15 24:00:00", Some(45306.0)),
        ("2024-01-15 48:00:00", Some(45306.0)),
        ("2024-01-15 1:5", Some(45306.04513888889)),
        ("2024-01-15 10:60", None),
        ("2024-01-15 10:30:75", None),
        ("2024-01-15 100:00:00", None),
        ("2024-01-15 10:30:00:00", None),
        ("2024-01-15 10", None),
        ("2024-01-15 10:30:00 PM", None),
        ("2024-01-15 10:30:", None),
        ("Jan 31 10:30", Some(46053.4375)),
        ("Jan 15 10:30:00", Some(46037.4375)),
        ("Jan 15 0:00", Some(46037.0)),
        ("15 Jan 10:30", None),
        ("15/01 10:30", None),
        ("15 01 10:30", None),
        ("15/31 10:30", None),
        ("Jan 2024 10:30", Some(45292.4375)),
        ("Jan 0 10:30", Some(46040.4375)),
        ("0 Jan 10:30", Some(46040.4375)),
        ("Jan 2030 10:30", Some(47484.4375)),
        ("1 2024 10:30", None),
        ("Jan 15 10:30:00.5", None),
        ("1900-02-29 10:30:00", Some(60.4375)),
        ("2024-00-10 10:30:00", Some(45636.4375)),
        ("2024-01-00 10:30:00", Some(45309.4375)),
        ("20240115", None),
        ("2024-01-15.5", None),
        ("2024-01-15T10:30:00", None),
        ("2024-01-15 ", None),
        (" 2024-01-15", None),
        ("abc", None),
        ("", None),
        ("12", None),
        ("45292.75", None),
        ("2024--01-15", None),
        ("2024-01-", None),
        ("-2024-01-15", None),
        ("2024 01 15", Some(45306.0)),
        ("2024-01-15  10:30", None),
        ];
        let mut mismatches = Vec::new();
        for (input, want) in cases {
            let got = conv(input);
            let same = match (got, want) {
                (Some(g), Some(w)) => (g - w).abs() < 1e-9,
                _ => got == *want,
            };
            if !same {
                mismatches.push(format!("{input:?}: got {got:?}, want {want:?}"));
            }
        }
        assert!(mismatches.is_empty(), "mismatches:\n{}", mismatches.join("\n"));
    }

    #[test]
    fn php_int_wraps_like_zend() {
        assert_eq!(php_int(2.9), 2);
        assert_eq!(php_int(-2.9), -2);
        assert_eq!(php_int(f64::NAN), 0);
        assert_eq!(php_int(9.3e18), -9146744073709551616);
    }


    #[test]
    fn known_serials() {
        assert_eq!(to_excel_serial(1900, 1, 1, 0), 1.0);
        assert_eq!(to_excel_serial(1900, 2, 28, 0), 59.0);
        assert_eq!(to_excel_serial(1900, 3, 1, 0), 61.0);
        assert_eq!(to_excel_serial(2024, 1, 1, 0), 45292.0);
        assert_eq!(to_excel_serial(2024, 1, 1, 43200), 45292.5);
    }

    #[test]
    fn sub_second_time_is_truncated_to_seconds_like_php() {
        // Carbon keeps microseconds: 45292.9999999999 is 23:59:59.999991 on 2024-01-01 (H:i:s = 23:59:59).
        assert_eq!(from_excel_serial(45292.9999999999), Some((2024, 1, 1, 86399)));
        assert_eq!(from_excel_serial(45306.4374999), Some((2024, 1, 15, 37799)));
    }

    #[test]
    fn serial_bases_match_phpspreadsheet() {
        assert_eq!(from_excel_serial(60.0), Some((1900, 2, 28, 0)));
        assert_eq!(from_excel_serial(61.0), Some((1900, 3, 1, 0)));
        assert_eq!(from_excel_serial(0.5), Some((1970, 1, 1, 43200)));
        assert_eq!(from_excel_serial(-1.5), Some((1969, 12, 30, 43200)));
        assert_eq!(from_excel_serial(f64::INFINITY), None);
        assert_eq!(from_excel_serial(1e300), None);
    }

    #[test]
    fn roundtrip() {
        for &(y, m, d) in &[(1900, 1, 1), (1900, 3, 1), (1999, 12, 31), (2024, 2, 29), (2100, 6, 15)] {
            let s = to_excel_serial(y, m, d, 3600);
            let (yy, mm, dd, ss) = from_excel_serial(s).unwrap();
            assert_eq!((yy, mm, dd, ss), (y, m, d, 3600), "serial {}", s);
        }
    }
}
