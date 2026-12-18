/// Approximates `Str::slug($value, '_')` as used by `HeadingRowFormatter` (slug mode).
///
/// Laravel's slug DELETES punctuation (`Name's` -> `names`) and maps `@` to `at`
/// via its dictionary (`Email@Host` -> `email_at_host`). Whitespace, `-` and `_`
/// act as separators, collapsed into one `_`.
///
/// Known deviations: non-ASCII letters are dropped (Laravel transliterates them
/// with `Str::ascii`). Golden tests must cover this before release.
pub fn slug_heading(value: &str) -> String {
    // Laravel's Str::slug first transliterates to ASCII (voku/portable-ascii), then slugs.
    // Characters with no ASCII form are dropped, as in PHP.
    let mut ascii = String::with_capacity(value.len());
    for ch in value.chars() {
        if ch.is_ascii() {
            ascii.push(ch);
        } else if let Some(rep) = crate::translit::transliterate(ch) {
            ascii.extend(rep.chars().filter(|c| c.is_ascii()));
        }
    }
    let value = ascii.as_str();
    let mut out = String::new();
    let mut pending_sep = false;
    let push_word = |out: &mut String, pending: &mut bool, word: &str| {
        if *pending && !out.is_empty() {
            out.push('_');
        }
        *pending = false;
        out.push_str(word);
    };
    for ch in value.chars() {
        if ch.is_ascii_alphanumeric() {
            let mut buf = [0u8; 4];
            let s = ch.to_ascii_lowercase().encode_utf8(&mut buf).to_string();
            push_word(&mut out, &mut pending_sep, &s);
        } else if ch == '@' {
            // Dictionary entry: '@' -> ' at ', so it is surrounded by separators.
            pending_sep = true;
            push_word(&mut out, &mut pending_sep, "at");
            pending_sep = true;
        } else if ch.is_whitespace() || ch == '-' || ch == '_' {
            pending_sep = true;
        }
        // Any other character is deleted, not turned into a separator.
    }
    out
}

/// Approximates Laravel's `Str::snake($title)` (default key of `Column::make`):
/// ucwords each whitespace-separated word, drop the whitespace, insert `_` before
/// every uppercase letter that has a character in front of it, then lowercase.
/// `-` and other punctuation are kept, so `ID` -> `i_d` and `Created-At` -> `created-_at`.
pub fn snake_key(title: &str) -> String {
    // ucwords + remove whitespace.
    let mut joined = String::new();
    for word in title.split_whitespace() {
        let mut chars = word.chars();
        if let Some(first) = chars.next() {
            joined.extend(first.to_uppercase());
            joined.push_str(chars.as_str());
        }
    }
    // preg_replace('/(.)(?=[A-Z])/u', '$1_') splits only before ASCII capitals; then mb_strtolower.
    let mut out = String::new();
    let mut prev: Option<char> = None;
    for ch in joined.chars() {
        if ch.is_ascii_uppercase() && prev.is_some() {
            out.push('_');
        }
        out.extend(ch.to_lowercase());
        prev = Some(ch);
    }
    out
}

/// Formats a heading the way `HeadingRowFormatter::callFormatter` does:
/// an empty heading falls back to its positional index (0-based, as in PHP arrays).
pub fn format_heading(value: &str, index: usize) -> String {
    // PHP `empty()` is also true for the string "0".
    if value.is_empty() || value == "0" {
        return index.to_string();
    }
    slug_heading(value)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn snake_splits_only_before_ascii_capitals_like_php() {
        // PHP: Str::snake("Café Été") = "caféété"; Str::snake("ÉtéX") = "été_x".
        assert_eq!(snake_key("Café Été"), "caféété");
        assert_eq!(snake_key("ÉtéX"), "été_x");
    }


    #[test]
    fn slug_transliterates_latin_like_laravel() {
        // Expected values produced by PHP Str::slug (voku/portable-ascii, default language).
        assert_eq!(slug_heading("Größe"), "grosse");
        assert_eq!(slug_heading("Café Crème"), "cafe_creme");
        assert_eq!(slug_heading("Ångström"), "angstrom");
        assert_eq!(slug_heading("naïve façade"), "naive_facade");
    }

    #[test]
    fn snake_matches_php_verified_outputs() {
        // Outputs of PHP Illuminate\Support\Str::snake, run against vendor/ (Laravel 13).
        assert_eq!(snake_key("Qty (kg)"), "qty(kg)");
        assert_eq!(snake_key("Price, USD"), "price,_u_s_d");
        assert_eq!(snake_key("Ann@Example"), "ann@_example");
        assert_eq!(snake_key("Hello World 2"), "hello_world2");
        assert_eq!(snake_key("a-b_c"), "a-b_c");
        assert_eq!(snake_key("ID"), "i_d");
        assert_eq!(snake_key("userId"), "user_id");
        assert_eq!(snake_key("Größe"), "gr\u{f6}\u{df}e");
    }

    #[test]
    fn slug_basic() {
        assert_eq!(slug_heading("Full Name"), "full_name");
        assert_eq!(slug_heading("  Created-At!! "), "created_at");
        assert_eq!(slug_heading("ID"), "id");
    }

    #[test]
    fn slug_at_sign_and_punctuation() {
        assert_eq!(slug_heading("Email@Host"), "email_at_host");
        assert_eq!(slug_heading("a@b"), "a_at_b");
        assert_eq!(slug_heading("Name's"), "names");
    }

    #[test]
    fn snake_matches_laravel() {
        assert_eq!(snake_key("ID"), "i_d");
        assert_eq!(snake_key("Created-At"), "created-_at");
        assert_eq!(snake_key("full name"), "full_name");
        assert_eq!(snake_key("createdAt"), "created_at");
    }

    #[test]
    fn empty_and_zero_fall_back_to_index() {
        assert_eq!(format_heading("", 3), "3");
        assert_eq!(format_heading("0", 2), "2");
        assert_eq!(format_heading("Name", 0), "name");
    }
}
