//! A subset of Laravel's validation rules, applied per imported row (`WithValidation::rules()`).
//!
//! Supported: `required`, `nullable`, `string`, `numeric`, `integer`, `boolean`, `email`,
//! `min:n`, `max:n`, `in:a,b,c`, `alpha`, `alpha_num`, `alpha_dash`, `digits:n`.
//! Unknown rule names are an error (`unsupported_rule`), never silently ignored.
//!
//! Behaviour follows Laravel's `Validator` where it matters for imports:
//! - A blank value (null or whitespace-only string) that is not `required` skips every other rule.
//! - `min`/`max` compare the numeric value only when `numeric` or `integer` is also present;
//!   otherwise they compare character count, with "characters" in the message.
//! - `boolean` accepts only real booleans, `0`, `1`, `'0'` and `'1'` (strict, as Laravel does).
//! - `integer` follows `filter_var(FILTER_VALIDATE_INT)`: optional sign, no leading zeros.
//! - A missing or invalid rule parameter is a failure, not a silent pass (Laravel throws).
//!
//! Messages use Laravel's English wording with underscores in attribute names turned into spaces.
//! Known deviation: the `email` check is a strict approximation of Laravel's RFC validator.

use crate::value::Value;
use std::collections::BTreeMap;

/// Rule names this port implements. Anything else is a configuration error, not a pass.
pub const SUPPORTED_RULES: &[&str] = &[
    "required", "nullable", "string", "numeric", "integer", "boolean", "email",
    "min", "max", "in", "alpha", "alpha_num", "alpha_dash", "digits",
];

/// Returns the first rule name in `rules` that this port does not implement.
/// Laravel rejects unknown rules; silently passing them would hide missing validation.
pub fn unsupported_rule(rules: &[(String, String)]) -> Option<String> {
    for (_, spec) in rules {
        for part in spec.split('|').map(str::trim).filter(|p| !p.is_empty()) {
            // Same split as `validate`: name before ':', both trimmed.
            let name = part.split(':').next().unwrap_or("").trim();
            if !SUPPORTED_RULES.contains(&name) {
                // Report the whole part when the name is empty (e.g. ":3").
                let shown = if name.is_empty() { part } else { name };
                return Some(shown.to_string());
            }
        }
    }
    None
}

/// Validates one row against `rules` (`attribute -> "rule|rule:arg"`).
/// Returns the first failure's message.
pub fn validate(rules: &[(String, String)], row: &BTreeMap<String, Value>) -> Result<(), String> {
    for (attribute, spec) in rules {
        let value = row.get(attribute).cloned().unwrap_or(Value::Null);
        let parts: Vec<&str> = spec.split('|').map(str::trim).filter(|p| !p.is_empty()).collect();
        let name = snake_attribute(attribute).replace('_', " ");
        let required = parts.contains(&"required");

        if is_blank(&value) {
            if required {
                return Err(format!("The {} field is required.", name));
            }
            // Laravel skips all non-implicit rules for a blank, non-required value.
            continue;
        }

        let numeric_rule = parts.iter().any(|p| *p == "numeric" || *p == "integer");
        for part in &parts {
            let (rule, arg) = match part.split_once(':') {
                Some((r, a)) => (r.trim(), Some(a.trim())),
                None => (*part, None),
            };
            if let Some(msg) = check(rule, arg, &value, &name, numeric_rule) {
                return Err(msg);
            }
        }
    }
    Ok(())
}

fn check(rule: &str, arg: Option<&str>, value: &Value, name: &str, numeric_rule: bool) -> Option<String> {
    // Laravel messages read "The :attribute field ..." (lang/en/validation.php).
    let fail = |what: &str| Some(format!("The {} field {}.", name, what));
    match rule {
        "required" | "nullable" => None,
        "string" => match value {
            Value::Str(_) => None,
            _ => fail("must be a string"),
        },
        "numeric" => parse_number(value).map_or_else(|| fail("must be a number"), |_| None),
        "integer" => {
            if is_integer(value) {
                None
            } else {
                fail("must be an integer")
            }
        }
        "boolean" => {
            let ok = match value {
                Value::Bool(_) => true,
                Value::Int(0) | Value::Int(1) => true,
                Value::Str(s) => s == "0" || s == "1",
                _ => false,
            };
            if ok {
                None
            } else {
                fail("must be true or false")
            }
        }
        "email" => {
            if is_email(&value.to_text()) {
                None
            } else {
                fail("must be a valid email address")
            }
        }
        "min" | "max" => {
            let Some(limit) = arg.and_then(|a| a.trim().parse::<f64>().ok()).filter(|l| l.is_finite()) else {
                return Some(format!("Validation rule {} requires a numeric parameter.", rule));
            };
            // Numeric comparison only when the value is declared numeric; otherwise size is the length.
            let (size, unit) = match (numeric_rule, parse_number(value)) {
                (true, Some(n)) => (n, ""),
                _ => (value.to_text().chars().count() as f64, " characters"),
            };
            let ok = if rule == "min" { size >= limit } else { size <= limit };
            if ok {
                None
            } else if rule == "min" {
                Some(format!("The {} field must be at least {}{}.", name, arg.unwrap_or(""), unit))
            } else {
                Some(format!("The {} field must not be greater than {}{}.", name, arg.unwrap_or(""), unit))
            }
        }
        "in" => {
            let Some(list) = arg else {
                return Some("Validation rule in requires at least one parameter.".to_string());
            };
            let allowed: Vec<&str> = list.split(',').collect();
            if allowed.contains(&value.to_text().as_str()) {
                None
            } else {
                Some(format!("The selected {} is invalid.", name))
            }
        }
        "alpha" | "alpha_num" | "alpha_dash" => {
            // Laravel accepts strings and numbers; booleans and arrays fail.
            let text = match value {
                Value::Str(_) | Value::Int(_) | Value::Float(_) => value.to_text(),
                _ => return fail(&alpha_message(rule)),
            };
            let ok = !text.is_empty()
                && text.chars().all(|c| match rule {
                    "alpha" => is_pl_or_pm(c),
                    "alpha_num" => is_pl_or_pm(c) || is_pn(c),
                    _ => is_pl_or_pm(c) || is_pn(c) || c == '_' || c == '-',
                });
            if ok { None } else { fail(&alpha_message(rule)) }
        }
        "digits" => {
            let Some(n) = arg.and_then(|a| a.trim().parse::<usize>().ok()) else {
                return Some("Validation rule digits requires a numeric parameter.".to_string());
            };
            let text = match value {
                Value::Str(_) | Value::Int(_) | Value::Float(_) => value.to_text(),
                _ => return fail(&format!("must be {} digits", n)),
            };
            let ok = text.len() == n && text.bytes().all(|b| b.is_ascii_digit());
            if ok { None } else { fail(&format!("must be {} digits", n)) }
        }
        _ => Some(format!("Validation rule {} is not supported by this port.", rule)),
    }
}

/// Laravel's `\pL` (letters) plus `\pM` (marks), exact Unicode general categories.
fn is_pl_or_pm(c: char) -> bool {
    use unicode_general_category::{get_general_category, GeneralCategory::*};
    matches!(
        get_general_category(c),
        UppercaseLetter | LowercaseLetter | TitlecaseLetter | ModifierLetter | OtherLetter
            | NonspacingMark | SpacingMark | EnclosingMark
    )
}

/// Laravel's `\pN`: decimal, letter and other numbers.
fn is_pn(c: char) -> bool {
    use unicode_general_category::{get_general_category, GeneralCategory::*};
    matches!(get_general_category(c), DecimalNumber | LetterNumber | OtherNumber)
}

fn alpha_message(rule: &str) -> String {
    match rule {
        "alpha" => "must only contain letters".into(),
        "alpha_num" => "must only contain letters and numbers".into(),
        _ => "must only contain letters, numbers, dashes, and underscores".into(),
    }
}

/// `filter_var(FILTER_VALIDATE_INT)`: optional sign, digits, no leading zeros (except "0").
fn is_integer(value: &Value) -> bool {
    match value {
        Value::Int(_) => true,
        // filter_var(true) is "1", which passes; a float from 1e15 up is written with an exponent, which fails.
        Value::Bool(b) => *b,
        Value::Float(f) => f.fract() == 0.0 && f.is_finite() && f.abs() < 1e15,
        Value::Str(s) => {
            let digits = s.strip_prefix(['+', '-']).unwrap_or(s);
            !digits.is_empty()
                && digits.chars().all(|c| c.is_ascii_digit())
                && (digits == "0" || !digits.starts_with('0'))
                && s.parse::<i64>().is_ok()
        }
        _ => false,
    }
}

/// Approximation of Laravel's default email rule: a dot-atom local part from RFC atext,
/// and a domain of hyphen-allowed labels separated by single dots, with at least one dot.
fn is_email(text: &str) -> bool {
    // Laravel's email rule: at most 254 bytes, and no line break.
    if text.len() > 254 || text.contains(['\r', '\n']) {
        return false;
    }
    // Approximates Laravel's default `email` rule (egulias/email-validator, RFC mode), checked
    // against Illuminate\Validation\Validator outcomes (see the golden test below).
    let Some(at) = text.rfind('@') else {
        return false;
    };
    let (local, domain) = (&text[..at], &text[at + 1..]);
    local_part_ok(local) && domain_ok(domain)
}

/// Removes RFC 5322 comments `(...)` (no nesting handling beyond depth counting).
fn strip_comments(s: &str) -> Option<String> {
    let mut out = String::new();
    let mut depth = 0usize;
    for c in s.chars() {
        match c {
            '(' => depth += 1,
            ')' => {
                if depth == 0 {
                    return None;
                }
                depth -= 1;
            }
            _ if depth == 0 => out.push(c),
            _ => {}
        }
    }
    if depth == 0 { Some(out) } else { None }
}

fn local_part_ok(local: &str) -> bool {
    let local = match strip_comments(local) {
        Some(l) => l,
        None => return false,
    };
    if local.is_empty() {
        return false;
    }
    // Quoted local part: "..." with no unescaped quote inside.
    if local.len() >= 2 && local.starts_with('"') && local.ends_with('"') {
        let inner = &local[1..local.len() - 1];
        return !inner.contains('"') && !inner.contains('\\') && inner.chars().all(|c| !c.is_control());
    }
    // Dot-atom: atext atoms separated by single dots; non-ASCII letters are allowed.
    let atext = |c: char| {
        c.is_ascii_alphanumeric()
            || "!#$%&'*+-/=?^_`{|}~".contains(c)
            || (!c.is_ascii() && c.is_alphabetic())
    };
    !local.starts_with('.')
        && !local.ends_with('.')
        && !local.contains("..")
        && local.chars().all(|c| c == '.' || atext(c))
}

fn domain_ok(domain: &str) -> bool {
    // Address literal: [IPv4].
    if let Some(inner) = domain.strip_prefix('[').and_then(|d| d.strip_suffix(']')) {
        return inner.split('.').count() == 4
            && inner.split('.').all(|p| !p.is_empty() && p.len() <= 3 && p.chars().all(|c| c.is_ascii_digit()));
    }
    if domain.is_empty() {
        return false;
    }
    // Domain labels: letters, digits, interior hyphens (no underscore), any single label allowed.
    domain.split('.').all(|l| {
        !l.is_empty()
            && !l.starts_with('-')
            && !l.ends_with('-')
            && l.chars().all(|c| c.is_ascii_alphanumeric() || c == '-' || (!c.is_ascii() && c.is_alphanumeric()))
    })
}

/// Laravel `blank()`: null or whitespace-only string.
fn is_blank(value: &Value) -> bool {
    match value {
        Value::Null => true,
        Value::Str(s) => s.trim().is_empty(),
        _ => false,
    }
}

fn parse_number(value: &Value) -> Option<f64> {
    match value {
        Value::Int(i) => Some(*i as f64),
        Value::Float(f) => Some(*f),
        // PHP's is_numeric (Laravel's isNumeric) refuses a vertical tab or form feed around the number.
        Value::Str(s) if s.contains(['\u{0b}', '\u{0c}']) => None,
        Value::Str(s) => php_numeric_str(s),
        _ => None,
    }
}

/// Laravel's `Str::snake` on an attribute name: an uppercase letter starts a new word, as in `fullName`.
fn snake_attribute(attribute: &str) -> String {
    let mut out = String::new();
    for (i, c) in attribute.chars().enumerate() {
        if c.is_uppercase() && i > 0 {
            out.push('_');
        }
        out.extend(c.to_lowercase());
    }
    out
}

/// PHP `is_numeric` for strings: optional PHP whitespace, sign, decimal digits with an optional
/// fraction or exponent, optional trailing whitespace. Rejects `inf`, `NAN` and hex.
fn php_numeric_str(s: &str) -> Option<f64> {
    let t = s.trim_matches(|c: char| matches!(c, ' ' | '\t' | '\n' | '\r' | '\x0b' | '\x0c'));
    let b = t.as_bytes();
    let mut i = 0;
    if i < b.len() && (b[i] == b'+' || b[i] == b'-') {
        i += 1;
    }
    let int_start = i;
    while i < b.len() && b[i].is_ascii_digit() {
        i += 1;
    }
    let mut digits = i - int_start;
    if i < b.len() && b[i] == b'.' {
        i += 1;
        let frac_start = i;
        while i < b.len() && b[i].is_ascii_digit() {
            i += 1;
        }
        digits += i - frac_start;
    }
    if digits == 0 {
        return None;
    }
    if i < b.len() && (b[i] == b'e' || b[i] == b'E') {
        let mut j = i + 1;
        if j < b.len() && (b[j] == b'+' || b[j] == b'-') {
            j += 1;
        }
        let exp_start = j;
        while j < b.len() && b[j].is_ascii_digit() {
            j += 1;
        }
        if j == exp_start {
            return None;
        }
        i = j;
    }
    if i != b.len() {
        return None;
    }
    // is_numeric accepts "1e400" (it overflows to INF); only the digit rules above decide.
    t.parse::<f64>().ok()
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn numeric_follows_php_is_numeric() {
        // Values checked with PHP 8.3 is_numeric().
        for ok in [" 5", "5 ", "1e3", ".5", "-.5e2", "+7", "007"] {
            assert!(parse_number(&Value::Str(ok.into())).is_some(), "{ok:?} should be numeric");
        }
        for bad in ["inf", "NAN", "infinity", "0x1A", "1e", "5.5.5", "", "  "] {
            assert!(parse_number(&Value::Str(bad.into())).is_none(), "{bad:?} should not be numeric");
        }
    }


    fn rules(list: &[(&str, &str)]) -> Vec<(String, String)> {
        list.iter().map(|(a, r)| (a.to_string(), r.to_string())).collect()
    }

    fn row(list: &[(&str, Value)]) -> BTreeMap<String, Value> {
        list.iter().map(|(k, v)| (k.to_string(), v.clone())).collect()
    }

    #[test]
    fn required_message_uses_spaced_attribute() {
        let r = rules(&[("full_name", "required")]);
        let err = validate(&r, &row(&[("full_name", Value::Str("  ".into()))])).unwrap_err();
        assert_eq!(err, "The full name field is required.");
    }

    #[test]
    fn blank_optional_values_skip_other_rules() {
        let r = rules(&[("n", "integer"), ("s", "in:a,b"), ("e", "email")]);
        let blank = row(&[("n", Value::Str("".into())), ("s", Value::Str("  ".into())), ("e", Value::Null)]);
        assert!(validate(&r, &blank).is_ok());
        assert!(validate(&r, &row(&[])).is_ok());
    }

    #[test]
    fn numeric_min_max_and_in() {
        let r = rules(&[("qty", "numeric|min:1|max:10"), ("status", "in:a,b")]);
        assert!(validate(&r, &row(&[("qty", Value::Str("5".into())), ("status", Value::Str("a".into()))])).is_ok());
        assert!(validate(&r, &row(&[("qty", Value::Str("0".into())), ("status", Value::Str("a".into()))])).is_err());
        assert!(validate(&r, &row(&[("qty", Value::Int(3)), ("status", Value::Str("z".into()))])).is_err());
    }

    #[test]
    fn min_without_numeric_counts_characters() {
        let r = rules(&[("code", "min:3")]);
        let err = validate(&r, &row(&[("code", Value::Str("12".into()))])).unwrap_err();
        assert_eq!(err, "The code field must be at least 3 characters.");
        assert!(validate(&r, &row(&[("code", Value::Str("123".into()))])).is_ok());
    }

    #[test]
    fn missing_or_bad_parameter_fails() {
        assert!(validate(&rules(&[("x", "min")]), &row(&[("x", Value::Int(5))])).is_err());
        assert!(validate(&rules(&[("x", "max:abc")]), &row(&[("x", Value::Int(5))])).is_err());
    }

    #[test]
    fn integer_follows_filter_var() {
        assert!(!is_integer(&Value::Str("007".into())));
        assert!(is_integer(&Value::Str("+5".into())));
        assert!(is_integer(&Value::Str("-12".into())));
        assert!(is_integer(&Value::Float(2.0)));
        assert!(!is_integer(&Value::Str("4.2".into())));
    }

    #[test]
    fn boolean_is_strict() {
        let r = rules(&[("flag", "boolean")]);
        assert!(validate(&r, &row(&[("flag", Value::Str("true".into()))])).is_err());
        assert!(validate(&r, &row(&[("flag", Value::Str("1".into()))])).is_ok());
        assert!(validate(&r, &row(&[("flag", Value::Int(2))])).is_err());
    }

    #[test]
    fn messages_and_outcomes_match_laravel_validator() {
        // Outcomes and first error messages from Illuminate\Validation\Validator
        // (illuminate/validation 13.x, English lang files), run on the same values.
        let cases: Vec<(&str, Value, Option<&str>)> = vec![
            ("required", Value::Str("".into()), Some("The x field is required.")),
            ("required", Value::Str("  ".into()), Some("The x field is required.")),
            ("required", Value::Str("x".into()), None),
            ("required", Value::Int(0), None),
            ("required", Value::Null, Some("The x field is required.")),
            ("nullable|integer", Value::Str("007".into()), Some("The x field must be an integer.")),
            ("integer", Value::Str("+5".into()), None),
            ("integer", Value::Str("-12".into()), None),
            ("integer", Value::Float(4.0), None),
            ("integer", Value::Str("4.2".into()), Some("The x field must be an integer.")),
            ("integer", Value::Str("abc".into()), Some("The x field must be an integer.")),
            ("integer", Value::Int(7), None),
            ("boolean", Value::Bool(true), None),
            ("boolean", Value::Str("true".into()), Some("The x field must be true or false.")),
            ("boolean", Value::Str("1".into()), None),
            ("boolean", Value::Int(1), None),
            ("boolean", Value::Int(2), Some("The x field must be true or false.")),
            ("boolean", Value::Str("0".into()), None),
            ("boolean", Value::Int(0), None),
            ("boolean", Value::Str("yes".into()), Some("The x field must be true or false.")),
            ("boolean", Value::Bool(false), None),
            ("email", Value::Str("ann@example.com".into()), None),
            ("email", Value::Str("a..b@c.d".into()), Some("The x field must be a valid email address.")),
            ("email", Value::Str("a@b".into()), None),
            ("email", Value::Str("a b@c.d".into()), Some("The x field must be a valid email address.")),
            ("email", Value::Str("-a@b.c".into()), None),
            ("min:3", Value::Str("ab".into()), Some("The x field must be at least 3 characters.")),
            ("min:3", Value::Str("abc".into()), None),
            ("numeric|min:3", Value::Int(2), Some("The x field must be at least 3.")),
            ("numeric|min:3", Value::Str("2".into()), Some("The x field must be at least 3.")),
            ("max:2", Value::Str("abc".into()), Some("The x field must not be greater than 2 characters.")),
            ("string", Value::Str("abc".into()), None),
            ("string", Value::Int(5), Some("The x field must be a string.")),
            ("numeric", Value::Str("1e3".into()), None),
            ("numeric", Value::Str(" 5".into()), None),
            ("numeric", Value::Str("abc".into()), Some("The x field must be a number.")),
            ("numeric", Value::Int(5), None),
            ("numeric", Value::Str("5.5".into()), None),
            ("alpha", Value::Str("Abc".into()), None),
            ("alpha", Value::Str("ab1".into()), Some("The x field must only contain letters.")),
            ("alpha", Value::Str("é".into()), None),
            ("alpha", Value::Str("Ⅻ".into()), Some("The x field must only contain letters.")),
            ("alpha", Value::Int(5), Some("The x field must only contain letters.")),
            ("alpha", Value::Bool(true), Some("The x field must only contain letters.")),
            ("alpha_num", Value::Str("abc123".into()), None),
            ("alpha_num", Value::Str("a b".into()), Some("The x field must only contain letters and numbers.")),
            ("alpha_num", Value::Float(1.0), None),
            ("alpha_num", Value::Str("é1".into()), None),
            ("alpha_dash", Value::Str("a_b-1".into()), None),
            ("alpha_dash", Value::Str("a.b".into()), Some("The x field must only contain letters, numbers, dashes, and underscores.")),
            ("alpha_dash", Value::Int(-5), None),
            ("alpha_dash", Value::Str("é-_".into()), None),
            ("digits:4", Value::Str("2026".into()), None),
            ("digits:4", Value::Int(2026), None),
            ("digits:4", Value::Str("202".into()), Some("The x field must be 4 digits.")),
            ("digits:4", Value::Str("2026.0".into()), Some("The x field must be 4 digits.")),
            ("digits:4", Value::Str(" 202".into()), Some("The x field must be 4 digits.")),
            ("digits:4", Value::Bool(true), Some("The x field must be 4 digits.")),
            ("digits:3", Value::Str("007".into()), None),
            ("in:a,b", Value::Str("a".into()), None),
            ("in:a,b", Value::Str("z".into()), Some("The selected x is invalid.")),
            ("in:a,b", Value::Int(5), Some("The selected x is invalid.")),
        ];
        for (rules, value, want) in cases {
            let mut row = BTreeMap::new();
            row.insert("x".to_string(), value.clone());
            let spec = vec![("x".to_string(), rules.to_string())];
            let got = validate(&spec, &row).err();
            assert_eq!(got.as_deref(), want, "rules {} value {:?}", rules, value);
        }
    }

    #[test]
    fn unknown_rules_are_reported() {
        assert_eq!(unsupported_rule(&rules(&[("d", "required|date")])), Some("date".into()));
        assert_eq!(unsupported_rule(&rules(&[("d", "min:3|max:9|digits:2")])), None);
        assert!(validate(&rules(&[("d", "date")]), &row(&[("d", Value::Str("x".into()))])).is_err());
        // Whitespace around ':' is accepted, and a missing name reports the whole part.
        assert_eq!(unsupported_rule(&rules(&[("d", "min : 3")])), None);
        assert!(validate(&rules(&[("d", "min : 3")]), &row(&[("d", Value::Str("ab".into()))])).is_err());
        assert_eq!(unsupported_rule(&rules(&[("d", ":3")])), Some(":3".into()));
    }

    #[test]
    fn unicode_classes_match_pcre_pl_pm_pn() {
        assert!(is_pl_or_pm('e'));
        assert!(is_pl_or_pm('\u{0301}')); // combining acute, \pM
        assert!(!is_pl_or_pm('\u{216B}')); // Roman numeral twelve, Nl: not \pL
        assert!(is_pn('\u{216B}')); // Nl is \pN
        assert!(is_pn('\u{0661}')); // Arabic-Indic digit one, Nd
        assert!(!is_pn('a'));
        let r = rules(&[("a", "alpha"), ("n", "alpha_num"), ("d", "alpha_dash")]);
        assert!(validate(&r, &row(&[
            ("a", Value::Str("e\u{0301}".into())),
            ("n", Value::Str("e\u{0301}1".into())),
            ("d", Value::Str("e\u{0301}-_".into())),
        ])).is_ok());
        assert!(validate(&rules(&[("a", "alpha")]), &row(&[("a", Value::Str("\u{216B}".into()))])).is_err());
    }

    #[test]
    fn alpha_and_digits_rules() {
        let r = rules(&[("a", "alpha"), ("n", "alpha_num"), ("d", "alpha_dash"), ("k", "digits:4")]);
        let ok = row(&[
            ("a", Value::Str("Abc".into())),
            ("n", Value::Str("abc123".into())),
            ("d", Value::Str("a_b-1".into())),
            ("k", Value::Str("2026".into())),
        ]);
        assert!(validate(&r, &ok).is_ok());
        let bad = row(&[
            ("a", Value::Str("ab1".into())),
            ("n", Value::Str("a b".into())),
            ("d", Value::Str("a.b".into())),
            ("k", Value::Str("202".into())),
        ]);
        assert!(validate(&r, &bad).is_err());
        assert!(validate(&rules(&[("k", "digits")]), &row(&[("k", Value::Int(1))])).is_err());
        assert!(validate(&rules(&[("k", "digits:4")]), &row(&[("k", Value::Bool(true))])).is_err());
    }

    #[test]
    fn email_edge_cases() {
        // Outcomes of Illuminate\Validation\Validator with the `email` rule (illuminate/validation 13.x).
        let cases: &[(&str, bool)] = &[
        ("ann@example.com", true),
        ("a..b@c.d", false),
        ("a@b", true),
        ("a b@c.d", false),
        ("-a@b.c", true),
        ("a@b.", false),
        ("a@.b", false),
        ("a@b-.c", false),
        ("a@[127.0.0.1]", true),
        ("a@b_c.d", false),
        ("a(b)@c.d", true),
        ("\"quoted\"@x.y", true),
        ("a@localhost", true),
        ("a+tag@x.io", true),
        ("plain", false),
        ("a@b@c", false),
        ("a@123.456.789.0", true),
        ("é@x.y", true),
        ("a@xn--bcher-kva.de", true),
        ("a@b c", false),
        ("a@b..c", false),
        (".a@b.c", false),
        ("a.@b.c", false),
        ("a@-b.c", false),
        ("a@b.c.", false),
        ("a@@b.c", false),
        ("a\"b@c.d", false),
        ("a@b:c", false),
        ("a@b;c", false),
        ("a@b.c d", false),
        ("a@ünicode.de", true),
        ("  a@b.c", false),
        ("a@b.c ", false),
        ];
        for (email, want) in cases {
            assert_eq!(is_email(email), *want, "email {:?}", email);
        }
    }
}
