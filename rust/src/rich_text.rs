//! `RichText` columns: PhpSpreadsheet `Helper\Html::toRichTextObject` for the common tags.
//!
//! The algorithm follows PhpSpreadsheet: a text node is flushed as a run with the font flags in effect
//! at that point; a whitespace-only text node is not flushed and joins the next run; `<br>`, `</p>`
//! and `</h1>`..`</h6>` add a line break; `<ul>`/`<ol>` start a line break unless one is pending.
//! Supported tags: `b`, `strong`, `i`, `em`, `u`, `ins`, `s`, `del`, `sup`, `sub`, `font` (`color`,
//! `size`, `face`), `br`, `p`, `h1`..`h6`, `ul`, `ol`. Other tags (`span`, `li`, `div`, ...) only
//! contribute their text. Malformed HTML is not repaired the way libxml does (see PORTING-RUST.md).

use crate::html_colours::COLOUR_MAP;

/// One run of rich text with the font it was written with (`None` = the cell's default).
#[derive(Debug, Clone, PartialEq, Default)]
pub struct RichRun {
    pub text: String,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub strikethrough: bool,
    pub superscript: bool,
    pub subscript: bool,
    /// `0xRRGGBB`.
    pub color: Option<u32>,
    /// The colour as PhpSpreadsheet keeps it from the source: six hex digits, in the case they were written
    /// (`FF0000` from `#FF0000`, `ff0000` from `red`). Written to the XLSX as `ff` + these digits (§54).
    pub colour_text: Option<String>,
    pub size: Option<f64>,
    pub name: Option<String>,
}

/// The text of all runs, without formatting.
pub fn plain_text(runs: &[RichRun]) -> String {
    runs.iter().map(|r| r.text.as_str()).collect()
}

#[derive(Debug)]
pub(crate) enum Event {
    Text(String),
    Start(String, Vec<(String, String)>),
    End(String),
}

const VOID: &[&str] = &["area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr"];

/// PHP `trim()` default characters.
pub(crate) fn php_trim(s: &str) -> &str {
    s.trim_matches(|c| matches!(c, ' ' | '\t' | '\n' | '\r' | '\0' | '\x0B'))
}

/// The HTML 4.01 named character references (253), which libxml's HTML parser decodes. Generated from
/// PHP's `get_html_translation_table(HTML_ENTITIES, ENT_QUOTES | ENT_HTML401)` (248 entries) plus the
/// four basic ones and `apos`; each entry was checked with `html_entity_decode`.
const NAMED_ENTITIES: &[(&str, char)] = &[
    ("amp", '&'), ("lt", '<'), ("gt", '>'), ("quot", '"'),
    ("apos", '\''), ("AElig", 'Æ'), ("Aacute", 'Á'), ("Acirc", 'Â'),
    ("Agrave", 'À'), ("Alpha", 'Α'), ("Aring", 'Å'), ("Atilde", 'Ã'),
    ("Auml", 'Ä'), ("Beta", 'Β'), ("Ccedil", 'Ç'), ("Chi", 'Χ'),
    ("Dagger", '‡'), ("Delta", 'Δ'), ("ETH", 'Ð'), ("Eacute", 'É'),
    ("Ecirc", 'Ê'), ("Egrave", 'È'), ("Epsilon", 'Ε'), ("Eta", 'Η'),
    ("Euml", 'Ë'), ("Gamma", 'Γ'), ("Iacute", 'Í'), ("Icirc", 'Î'),
    ("Igrave", 'Ì'), ("Iota", 'Ι'), ("Iuml", 'Ï'), ("Kappa", 'Κ'),
    ("Lambda", 'Λ'), ("Mu", 'Μ'), ("Ntilde", 'Ñ'), ("Nu", 'Ν'),
    ("OElig", 'Œ'), ("Oacute", 'Ó'), ("Ocirc", 'Ô'), ("Ograve", 'Ò'),
    ("Omega", 'Ω'), ("Omicron", 'Ο'), ("Oslash", 'Ø'), ("Otilde", 'Õ'),
    ("Ouml", 'Ö'), ("Phi", 'Φ'), ("Pi", 'Π'), ("Prime", '″'),
    ("Psi", 'Ψ'), ("Rho", 'Ρ'), ("Scaron", 'Š'), ("Sigma", 'Σ'),
    ("THORN", 'Þ'), ("Tau", 'Τ'), ("Theta", 'Θ'), ("Uacute", 'Ú'),
    ("Ucirc", 'Û'), ("Ugrave", 'Ù'), ("Upsilon", 'Υ'), ("Uuml", 'Ü'),
    ("Xi", 'Ξ'), ("Yacute", 'Ý'), ("Yuml", 'Ÿ'), ("Zeta", 'Ζ'),
    ("aacute", 'á'), ("acirc", 'â'), ("acute", '´'), ("aelig", 'æ'),
    ("agrave", 'à'), ("alefsym", 'ℵ'), ("alpha", 'α'), ("and", '∧'),
    ("ang", '∠'), ("aring", 'å'), ("asymp", '≈'), ("atilde", 'ã'),
    ("auml", 'ä'), ("bdquo", '„'), ("beta", 'β'), ("brvbar", '¦'),
    ("bull", '•'), ("cap", '∩'), ("ccedil", 'ç'), ("cedil", '¸'),
    ("cent", '¢'), ("chi", 'χ'), ("circ", 'ˆ'), ("clubs", '♣'),
    ("cong", '≅'), ("copy", '©'), ("crarr", '↵'), ("cup", '∪'),
    ("curren", '¤'), ("dArr", '⇓'), ("dagger", '†'), ("darr", '↓'),
    ("deg", '°'), ("delta", 'δ'), ("diams", '♦'), ("divide", '÷'),
    ("eacute", 'é'), ("ecirc", 'ê'), ("egrave", 'è'), ("empty", '∅'),
    ("emsp", '\u{2003}'), ("ensp", '\u{2002}'), ("epsilon", 'ε'), ("equiv", '≡'),
    ("eta", 'η'), ("eth", 'ð'), ("euml", 'ë'), ("euro", '€'),
    ("exist", '∃'), ("fnof", 'ƒ'), ("forall", '∀'), ("frac12", '½'),
    ("frac14", '¼'), ("frac34", '¾'), ("frasl", '⁄'), ("gamma", 'γ'),
    ("ge", '≥'), ("hArr", '⇔'), ("harr", '↔'), ("hearts", '♥'),
    ("hellip", '…'), ("iacute", 'í'), ("icirc", 'î'), ("iexcl", '¡'),
    ("igrave", 'ì'), ("image", 'ℑ'), ("infin", '∞'), ("int", '∫'),
    ("iota", 'ι'), ("iquest", '¿'), ("isin", '∈'), ("iuml", 'ï'),
    ("kappa", 'κ'), ("lArr", '⇐'), ("lambda", 'λ'), ("lang", '〈'),
    ("laquo", '«'), ("larr", '←'), ("lceil", '⌈'), ("ldquo", '“'),
    ("le", '≤'), ("lfloor", '⌊'), ("lowast", '∗'), ("loz", '◊'),
    ("lrm", '\u{200e}'), ("lsaquo", '‹'), ("lsquo", '‘'), ("macr", '¯'),
    ("mdash", '—'), ("micro", 'µ'), ("middot", '·'), ("minus", '−'),
    ("mu", 'μ'), ("nabla", '∇'), ("nbsp", '\u{a0}'), ("ndash", '–'),
    ("ne", '≠'), ("ni", '∋'), ("not", '¬'), ("notin", '∉'),
    ("nsub", '⊄'), ("ntilde", 'ñ'), ("nu", 'ν'), ("oacute", 'ó'),
    ("ocirc", 'ô'), ("oelig", 'œ'), ("ograve", 'ò'), ("oline", '‾'),
    ("omega", 'ω'), ("omicron", 'ο'), ("oplus", '⊕'), ("or", '∨'),
    ("ordf", 'ª'), ("ordm", 'º'), ("oslash", 'ø'), ("otilde", 'õ'),
    ("otimes", '⊗'), ("ouml", 'ö'), ("para", '¶'), ("part", '∂'),
    ("permil", '‰'), ("perp", '⊥'), ("phi", 'φ'), ("pi", 'π'),
    ("piv", 'ϖ'), ("plusmn", '±'), ("pound", '£'), ("prime", '′'),
    ("prod", '∏'), ("prop", '∝'), ("psi", 'ψ'), ("rArr", '⇒'),
    ("radic", '√'), ("rang", '〉'), ("raquo", '»'), ("rarr", '→'),
    ("rceil", '⌉'), ("rdquo", '”'), ("real", 'ℜ'), ("reg", '®'),
    ("rfloor", '⌋'), ("rho", 'ρ'), ("rlm", '\u{200f}'), ("rsaquo", '›'),
    ("rsquo", '’'), ("sbquo", '‚'), ("scaron", 'š'), ("sdot", '⋅'),
    ("sect", '§'), ("shy", '\u{ad}'), ("sigma", 'σ'), ("sigmaf", 'ς'),
    ("sim", '∼'), ("spades", '♠'), ("sub", '⊂'), ("sube", '⊆'),
    ("sum", '∑'), ("sup", '⊃'), ("sup1", '¹'), ("sup2", '²'),
    ("sup3", '³'), ("supe", '⊇'), ("szlig", 'ß'), ("tau", 'τ'),
    ("there4", '∴'), ("theta", 'θ'), ("thetasym", 'ϑ'), ("thinsp", '\u{2009}'),
    ("thorn", 'þ'), ("tilde", '˜'), ("times", '×'), ("trade", '™'),
    ("uArr", '⇑'), ("uacute", 'ú'), ("uarr", '↑'), ("ucirc", 'û'),
    ("ugrave", 'ù'), ("uml", '¨'), ("upsih", 'ϒ'), ("upsilon", 'υ'),
    ("uuml", 'ü'), ("weierp", '℘'), ("xi", 'ξ'), ("yacute", 'ý'),
    ("yen", '¥'), ("yuml", 'ÿ'), ("zeta", 'ζ'), ("zwj", '\u{200d}'),
    ("zwnj", '\u{200c}'),
];

/// Decodes character references: named ones (with `;`) from `NAMED_ENTITIES`, and numeric ones
/// `&#67;`, `&#x43;`, which libxml also accepts without the `;`. Anything else stays as written.
fn decode_entities(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let chars: Vec<char> = s.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        if chars[i] != '&' {
            out.push(chars[i]);
            i += 1;
            continue;
        }
        let rest: String = chars[i + 1..].iter().take(40).collect();
        if let Some(num) = rest.strip_prefix('#') {
            let (hex, digits_src) = match num.strip_prefix(['x', 'X']) {
                Some(h) => (true, h),
                None => (false, num),
            };
            let digits: String = digits_src
                .chars()
                .take_while(|c| if hex { c.is_ascii_hexdigit() } else { c.is_ascii_digit() })
                .collect();
            let code = if digits.is_empty() {
                None
            } else if hex {
                u32::from_str_radix(&digits, 16).ok()
            } else {
                digits.parse::<u32>().ok()
            };
            if let Some(ch) = code.and_then(char::from_u32) {
                let semi = digits_src[digits.len()..].starts_with(';');
                out.push(ch);
                // '&', '#', an optional 'x', the digits, and the optional ';'.
                i += 2 + usize::from(hex) + digits.chars().count() + usize::from(semi);
                continue;
            }
        } else if let Some(semi) = rest.find(';') {
            let name = &rest[..semi];
            if let Some((_, ch)) = NAMED_ENTITIES.iter().find(|(n, _)| *n == name) {
                out.push(*ch);
                i += 2 + name.chars().count();
                continue;
            }
        }
        out.push('&');
        i += 1;
    }
    out
}

/// Splits HTML into text, start and end events. Comments and declarations end a text node.
pub(crate) fn tokenize(html: &str) -> Vec<Event> {
    let chars: Vec<char> = html.chars().collect();
    let mut events = Vec::new();
    let mut text = String::new();
    let flush = |text: &mut String, events: &mut Vec<Event>| {
        if !text.is_empty() {
            events.push(Event::Text(decode_entities(text)));
            text.clear();
        }
    };
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        let next = chars.get(i + 1).copied();
        if c == '<' && next == Some('!') && chars.get(i + 2) == Some(&'-') && chars.get(i + 3) == Some(&'-') {
            flush(&mut text, &mut events);
            // Skip to "-->" (or the end of the input when it is not closed).
            i += 4;
            while i + 2 < chars.len() && !(chars[i] == '-' && chars[i + 1] == '-' && chars[i + 2] == '>') {
                i += 1;
            }
            i = (i + 3).min(chars.len());
        } else if c == '<' && matches!(next, Some('!') | Some('?')) {
            flush(&mut text, &mut events);
            while i < chars.len() && chars[i] != '>' {
                i += 1;
            }
            i += 1;
        } else if c == '<' && next == Some('/') && chars.get(i + 2).is_some_and(|c| c.is_ascii_alphabetic()) {
            flush(&mut text, &mut events);
            let mut j = i + 2;
            let mut name = String::new();
            while j < chars.len() && chars[j] != '>' && !chars[j].is_whitespace() {
                name.push(chars[j].to_ascii_lowercase());
                j += 1;
            }
            while j < chars.len() && chars[j] != '>' {
                j += 1;
            }
            events.push(Event::End(name));
            i = j + 1;
        } else if c == '<' && next.is_some_and(|c| c.is_ascii_alphabetic()) {
            flush(&mut text, &mut events);
            let mut j = i + 1;
            let mut name = String::new();
            while j < chars.len() && (chars[j].is_ascii_alphanumeric() || chars[j] == '-') {
                name.push(chars[j].to_ascii_lowercase());
                j += 1;
            }
            let mut attrs = Vec::new();
            let mut self_closing = false;
            while j < chars.len() && chars[j] != '>' {
                if chars[j].is_whitespace() {
                    j += 1;
                    continue;
                }
                if chars[j] == '/' {
                    self_closing = true;
                    j += 1;
                    continue;
                }
                let mut attr = String::new();
                while j < chars.len() && !chars[j].is_whitespace() && !matches!(chars[j], '=' | '>' | '/') {
                    attr.push(chars[j].to_ascii_lowercase());
                    j += 1;
                }
                while j < chars.len() && chars[j].is_whitespace() {
                    j += 1;
                }
                let mut value = String::new();
                if j < chars.len() && chars[j] == '=' {
                    j += 1;
                    while j < chars.len() && chars[j].is_whitespace() {
                        j += 1;
                    }
                    if j < chars.len() && matches!(chars[j], '"' | '\'') {
                        let quote = chars[j];
                        j += 1;
                        while j < chars.len() && chars[j] != quote {
                            value.push(chars[j]);
                            j += 1;
                        }
                        j += 1;
                    } else {
                        while j < chars.len() && !chars[j].is_whitespace() && chars[j] != '>' {
                            value.push(chars[j]);
                            j += 1;
                        }
                    }
                }
                if !attr.is_empty() && !attrs.iter().any(|(a, _): &(String, String)| *a == attr) {
                    attrs.push((attr, decode_entities(&value)));
                }
            }
            i = j + 1;
            let void = VOID.contains(&name.as_str());
            events.push(Event::Start(name.clone(), attrs));
            if void || (self_closing && name == "br") {
                events.push(Event::End(name));
            }
        } else {
            text.push(c);
            i += 1;
        }
    }
    flush(&mut text, &mut events);
    events
}

/// PhpSpreadsheet's `$this->color`, `$this->size`, `$this->face` state, as strings (PHP null = `None`).
#[derive(Default)]
struct Font {
    face: Option<String>,
    size: Option<String>,
    color: Option<String>,
}

/// PHP truthiness of a font attribute: `""` and `"0"` are false.
fn truthy(s: &Option<String>) -> Option<&str> {
    s.as_deref().filter(|v| !v.is_empty() && *v != "0")
}

/// Closes open elements down to and including `name`, running their end callbacks innermost first.
fn close_until(b: &mut Builder, open: &mut Vec<String>, name: &str) {
    while let Some(top) = open.pop() {
        b.end(&top);
        if top == name {
            break;
        }
    }
}

/// PHP's `(float)` cast of a string: leading whitespace, then the longest numeric prefix; 0 when there is none.
fn php_float(s: &str) -> f64 {
    let t = s.trim_start_matches([' ', '\t', '\n', '\r', '\x0B', '\x0C']);
    let bytes = t.as_bytes();
    let mut end = 0;
    if end < bytes.len() && (bytes[end] == b'+' || bytes[end] == b'-') {
        end += 1;
    }
    let digits_start = end;
    while end < bytes.len() && bytes[end].is_ascii_digit() {
        end += 1;
    }
    let mut has_digits = end > digits_start;
    if end < bytes.len() && bytes[end] == b'.' {
        let frac = end + 1;
        let mut e = frac;
        while e < bytes.len() && bytes[e].is_ascii_digit() {
            e += 1;
        }
        if e > frac || has_digits {
            has_digits |= e > frac;
            end = e;
        }
    }
    if !has_digits {
        return 0.0;
    }
    t[..end].parse::<f64>().unwrap_or(0.0)
}

/// `rgbToColour`: every number in `rgb(...)` as two hex digits, concatenated.
fn rgb_to_colour(text: &str) -> String {
    let mut out = String::new();
    let mut digits = String::new();
    for c in text.chars().chain(std::iter::once(' ')) {
        if c.is_ascii_digit() {
            digits.push(c);
        } else if !digits.is_empty() {
            // PHP's (int) cast saturates at PHP_INT_MAX for a number that does not fit.
            let value: i64 = digits.parse().unwrap_or(i64::MAX);
            out.push_str(&format!("{:02x}", value));
            digits.clear();
        }
    }
    out
}

fn colour_name(name: &str) -> String {
    COLOUR_MAP
        .iter()
        .find(|(n, _)| *n == name)
        .map(|(_, rgb)| format!("{:06x}", rgb))
        .unwrap_or_default()
}

struct Builder {
    runs: Vec<RichRun>,
    string_data: String,
    bold: bool,
    italic: bool,
    underline: bool,
    superscript: bool,
    subscript: bool,
    strikethrough: bool,
    font: Font,
}

impl Builder {
    fn build_text_run(&mut self) {
        if php_trim(&self.string_data).is_empty() {
            return; // not flushed: the spaces join the next run
        }
        // `Color::validateColor` (PHP): a colour that is not six hex digits becomes black, not no colour.
        let colour_text = truthy(&self.font.color).map(|c| {
            if c.len() == 6 && c.bytes().all(|b| b.is_ascii_hexdigit()) { c.to_string() } else { "000000".to_string() }
        });
        // PHP: Color('ff' . $color). Only six-digit colours are representable here.
        let color = colour_text.as_deref().and_then(|c| u32::from_str_radix(c, 16).ok());
        // Font::setSize: the (float) cast, and any value that is not above 0 becomes 10.
        let size = truthy(&self.font.size).map(|v| {
            let size = php_float(v);
            if size > 0.0 { size } else { 10.0 }
        });
        self.runs.push(RichRun {
            text: std::mem::take(&mut self.string_data),
            bold: self.bold,
            italic: self.italic,
            underline: self.underline,
            strikethrough: self.strikethrough,
            superscript: self.superscript,
            subscript: self.subscript,
            color,
            colour_text,
            size,
            name: truthy(&self.font.face).map(str::to_string),
        });
    }

    fn text(&mut self, raw: &str) {
        // Whitespace is normalised as PhpSpreadsheet does: line breaks to spaces, runs of ASCII space to one.
        let mut normalised = String::with_capacity(raw.len());
        let mut last_space = false;
        for c in raw.chars() {
            let is_space = c.is_whitespace();
            if is_space {
                if !last_space {
                    normalised.push(' ');
                }
            } else {
                normalised.push(c);
            }
            last_space = is_space;
        }
        self.string_data.push_str(&normalised);
        self.build_text_run();
    }

    fn line_break(&mut self) {
        self.string_data.push('\n');
    }

    fn start(&mut self, name: &str, attrs: &[(String, String)]) {
        match name {
            "b" | "strong" => self.bold = true,
            "i" | "em" => self.italic = true,
            "u" | "ins" => self.underline = true,
            "del" | "s" => self.strikethrough = true,
            "sup" => self.superscript = true,
            "sub" => self.subscript = true,
            "ul" | "ol" => {
                if !self.string_data.ends_with('\n') {
                    self.line_break();
                }
            }
            "font" => {
                for (attr, value) in attrs {
                    match attr.as_str() {
                        "color" => {
                            self.font.color = Some(if value.contains("rgb") && rgb_call(value) {
                                rgb_to_colour(value)
                            } else if php_trim(value).starts_with('#') {
                                value.trim_start_matches('#').to_string()
                            } else {
                                colour_name(value)
                            });
                        }
                        "face" => self.font.face = Some(value.clone()),
                        "size" => self.font.size = Some(value.clone()),
                        _ => {}
                    }
                }
            }
            _ => {}
        }
    }

    fn end(&mut self, name: &str) {
        match name {
            "b" | "strong" => self.bold = false,
            "i" | "em" => self.italic = false,
            "u" | "ins" => self.underline = false,
            "del" | "s" => self.strikethrough = false,
            "sup" => self.superscript = false,
            "sub" => self.subscript = false,
            "br" | "p" | "h1" | "h2" | "h3" | "h4" | "h5" | "h6" => self.line_break(),
            "font" => self.font = Font::default(),
            _ => {}
        }
    }
}

/// `/rgb\s*\(/`: the text contains `rgb` followed by optional spaces and `(`.
fn rgb_call(value: &str) -> bool {
    value.match_indices("rgb").any(|(at, _)| value[at + 3..].trim_start().starts_with('('))
}

/// HTML to rich text runs, as PhpSpreadsheet's `Html::toRichTextObject` builds them.
pub fn html_to_runs(html: &str) -> Vec<RichRun> {
    let mut b = Builder {
        runs: Vec::new(),
        string_data: String::new(),
        bold: false,
        italic: false,
        underline: false,
        superscript: false,
        subscript: false,
        strikethrough: false,
        font: Font::default(),
    };
    // Text is flushed only at element boundaries: adjacent text (across an ignored end tag) is one DOM text node.
    let mut open: Vec<String> = Vec::new();
    let mut pending = String::new();
    for event in tokenize(html) {
        match event {
            Event::Text(t) => pending.push_str(&t),
            Event::Start(name, attrs) => {
                b.text(&std::mem::take(&mut pending));
                // A block element closes an open paragraph first (libxml), which runs its end callback.
                if name == "p" && open.iter().any(|n| n == "p") {
                    close_until(&mut b, &mut open, "p");
                }
                b.start(&name, &attrs);
                open.push(name);
            }
            Event::End(name) => {
                // libxml closes the elements opened inside this one; an end tag with no open element is ignored.
                if open.contains(&name) {
                    b.text(&std::mem::take(&mut pending));
                    close_until(&mut b, &mut open, &name);
                }
            }
        }
    }
    b.text(&pending);
    while let Some(name) = open.pop() {
        b.end(&name);
    }
    // cleanWhitespace: trim the start of the first run, and drop spaces after each line break.
    for (i, run) in b.runs.iter_mut().enumerate() {
        if i == 0 {
            run.text = php_trim_start(&run.text).to_string();
        }
        let mut out = String::with_capacity(run.text.len());
        let mut after_break = false;
        for c in run.text.chars() {
            if after_break && c == ' ' {
                continue;
            }
            after_break = c == '\n';
            out.push(c);
        }
        run.text = out;
    }
    b.runs
}

fn php_trim_start(s: &str) -> &str {
    s.trim_start_matches([' ', '\t', '\n', '\r', '\0', '\x0B'])
}

#[cfg(test)]
mod tests {
    use super::*;

    fn run(text: &str) -> RichRun {
        RichRun { text: text.into(), ..Default::default() }
    }

    #[test]
    fn plain_and_bold_runs_split_at_tags() {
        let runs = html_to_runs("<b>bold</b> rest");
        assert_eq!(runs, vec![RichRun { bold: true, ..run("bold") }, run(" rest")]);
    }

    #[test]
    fn flags_are_not_stacked_like_phpspreadsheet() {
        // The inner </b> clears bold for the rest of the outer element, as PhpSpreadsheet does.
        let runs = html_to_runs("<b>a <i>b</i> c</b>");
        assert_eq!(
            runs,
            vec![
                RichRun { bold: true, text: "a ".into(), ..Default::default() },
                RichRun { bold: true, italic: true, ..run("b") },
                RichRun { bold: true, ..run(" c") },
            ]
        );
    }

    #[test]
    fn colours_sizes_and_faces() {
        assert_eq!(html_to_runs("<font color=\"#FF0000\">red</font>")[0].color, Some(0xFF0000));
        assert_eq!(html_to_runs("<font color=\"red\">named</font>")[0].color, Some(0xFF0000));
        assert_eq!(html_to_runs("<font color=\"rgb(0, 128, 255)\">rgb</font>")[0].color, Some(0x0080FF));
        assert_eq!(html_to_runs("<font color=\"Red\">case</font>")[0].color, None, "names are case-sensitive");
        assert_eq!(html_to_runs("<font size=\"5\">big</font>")[0].size, Some(5.0));
        assert_eq!(html_to_runs("<font face=\"Arial\">f</font>")[0].name.as_deref(), Some("Arial"));
    }

    #[test]
    fn whitespace_only_text_joins_the_next_run() {
        let runs = html_to_runs("<b>a</b> <i>b</i>");
        assert_eq!(runs, vec![RichRun { bold: true, ..run("a") }, RichRun { italic: true, ..run(" b") }]);
    }

    #[test]
    fn breaks_entities_and_whitespace() {
        assert_eq!(html_to_runs("a<br>b").iter().map(|r| r.text.as_str()).collect::<Vec<_>>(), vec!["a", "\nb"]);
        assert_eq!(plain_text(&html_to_runs("&amp; &lt;tag&gt;")), "& <tag>");
        assert_eq!(plain_text(&html_to_runs("  lead and trail  ")), "lead and trail ");
        assert_eq!(plain_text(&html_to_runs("line1\nline2")), "line1 line2");
        assert_eq!(plain_text(&html_to_runs("<span>sp</span> after")), "sp after");
        assert!(html_to_runs("<b></b>").is_empty());
        assert_eq!(plain_text(&html_to_runs("<ul><li>item</li></ul>")), "item");
    }

    #[test]
    fn runs_match_phpspreadsheet_html_import() {
        type Expected = (&'static str, Vec<(&'static str, [bool; 6], Option<u32>, Option<f64>, Option<&'static str>)>);
        type Got = (String, [bool; 6], Option<u32>, Option<f64>, Option<String>);
        // Generated from PhpSpreadsheet 5.13 Helper\\Html::toRichTextObject (PHP 8.3), written to xlsx and read back.
        // Each run: (text, [bold, italic, underline, strike, superscript, subscript], colour, size, name).
        let cases: Vec<Expected> = vec![
        ("plain text", vec![("plain text", [false, false, false, false, false, false], None, None, None)]),
        ("<b>bold</b> rest", vec![("bold", [true, false, false, false, false, false], None, None, None), (" rest", [false, false, false, false, false, false], None, None, None)]),
        ("<strong>st</strong>", vec![("st", [true, false, false, false, false, false], None, None, None)]),
        ("<i>it</i>", vec![("it", [false, true, false, false, false, false], None, None, None)]),
        ("<em>em</em>", vec![("em", [false, true, false, false, false, false], None, None, None)]),
        ("<u>under</u>", vec![("under", [false, false, true, false, false, false], None, None, None)]),
        ("<ins>ins</ins>", vec![("ins", [false, false, true, false, false, false], None, None, None)]),
        ("<s>strike</s>", vec![("strike", [false, false, false, true, false, false], None, None, None)]),
        ("<del>del</del>", vec![("del", [false, false, false, true, false, false], None, None, None)]),
        ("x<sup>2</sup>", vec![("x", [false, false, false, false, false, false], None, None, None), ("2", [false, false, false, false, true, false], None, None, None)]),
        ("H<sub>2</sub>O", vec![("H", [false, false, false, false, false, false], None, None, None), ("2", [false, false, false, false, false, true], None, None, None), ("O", [false, false, false, false, false, false], None, None, None)]),
        ("<font color=\"#FF0000\">red</font>", vec![("red", [false, false, false, false, false, false], Some(0xFF0000), None, None)]),
        ("<font color=\"red\">named</font>", vec![("named", [false, false, false, false, false, false], Some(0xFF0000), None, None)]),
        ("<font color=\"rgb(0, 128, 255)\">rgb</font>", vec![("rgb", [false, false, false, false, false, false], Some(0x0080FF), None, None)]),
        ("<font size=\"5\">big</font>", vec![("big", [false, false, false, false, false, false], None, Some(5.0), None)]),
        ("<font face=\"Arial\">face</font>", vec![("face", [false, false, false, false, false, false], None, None, Some("Arial"))]),
        ("<b><i>both</i></b>", vec![("both", [true, true, false, false, false, false], None, None, None)]),
        ("a<br>b", vec![("a", [false, false, false, false, false, false], None, None, None), ("\nb", [false, false, false, false, false, false], None, None, None)]),
        ("<p>para</p>", vec![("para", [false, false, false, false, false, false], None, None, None)]),
        ("<b>a <i>b</i> c</b>", vec![("a ", [true, false, false, false, false, false], None, None, None), ("b", [true, true, false, false, false, false], None, None, None), (" c", [true, false, false, false, false, false], None, None, None)]),
        ("&amp; &lt;tag&gt;", vec![("& <tag>", [false, false, false, false, false, false], None, None, None)]),
        ("  lead and trail  ", vec![("lead and trail ", [false, false, false, false, false, false], None, None, None)]),
        ("<span>sp</span> after", vec![("sp", [false, false, false, false, false, false], None, None, None), (" after", [false, false, false, false, false, false], None, None, None)]),
        ("<b></b>", vec![]),
        ("", vec![]),
        ("<b>x</b><b>y</b>", vec![("x", [true, false, false, false, false, false], None, None, None), ("y", [true, false, false, false, false, false], None, None, None)]),
        ("<font color=\"#00ff00\"><b>g</b> n</font>", vec![("g", [true, false, false, false, false, false], Some(0x00FF00), None, None), (" n", [false, false, false, false, false, false], Some(0x00FF00), None, None)]),
        ("line1\nline2", vec![("line1 line2", [false, false, false, false, false, false], None, None, None)]),
        ("<h1>head</h1>", vec![("head", [false, false, false, false, false, false], None, None, None)]),
        ("<ul><li>item</li></ul>", vec![("item", [false, false, false, false, false, false], None, None, None)]),
        ];
        for (html, want) in cases {
            let got: Vec<Got> = html_to_runs(html)
                .into_iter()
                .map(|r| (r.text, [r.bold, r.italic, r.underline, r.strikethrough, r.superscript, r.subscript], r.color, r.size, r.name))
                .collect();
            let want: Vec<Got> = want
                .into_iter()
                .map(|(t, f, c, s, n)| (t.to_string(), f, c, s, n.map(str::to_string)))
                .collect();
            assert_eq!(got, want, "{html:?}");
        }
    }


    #[test]
    fn critic_edge_cases_match_phpspreadsheet() {
        // PhpSpreadsheet 5.13 toRichTextObject on these inputs (PHP 8.3). Runs as in `runs_match_phpspreadsheet_html_import`.
        type Expected = (&'static str, Vec<(&'static str, [bool; 6], Option<u32>, Option<f64>, Option<&'static str>)>);
        type Got = (String, [bool; 6], Option<u32>, Option<f64>, Option<String>);
        let cases: Vec<Expected> = vec![
        ("a&nbsp;b", vec![("a b", [false, false, false, false, false, false], None, None, None)]),
        ("<b>x</b>&nbsp;<i>y</i>", vec![("x", [true, false, false, false, false, false], None, None, None), (" y", [false, true, false, false, false, false], None, None, None)]),
        ("&copy; 2026", vec![("© 2026", [false, false, false, false, false, false], None, None, None)]),
        ("&eacute;t&eacute; &hellip;", vec![("été …", [false, false, false, false, false, false], None, None, None)]),
        ("&#67 tail", vec![("C tail", [false, false, false, false, false, false], None, None, None)]),
        ("&#x43;&#67;", vec![("CC", [false, false, false, false, false, false], None, None, None)]),
        ("<p>line one<p>line two", vec![("line one", [false, false, false, false, false, false], None, None, None), ("\nline two", [false, false, false, false, false, false], None, None, None)]),
        ("<b><i>x</b>y</i>", vec![("x", [true, true, false, false, false, false], None, None, None), ("y", [false, false, false, false, false, false], None, None, None)]),
        ("<font color=\"red\" color=\"blue\">x</font>", vec![("x", [false, false, false, false, false, false], Some(0xFF0000), None, None)]),
        ("<font size=\"12pt\">x</font>", vec![("x", [false, false, false, false, false, false], None, Some(12.0), None)]),
        ("<font size=\"NaN\">x</font>", vec![("x", [false, false, false, false, false, false], None, Some(10.0), None)]),
        ("<font size=\"abc\">x</font>", vec![("x", [false, false, false, false, false, false], None, Some(10.0), None)]),
        ("<font size=\"10.5\">x</font>", vec![("x", [false, false, false, false, false, false], None, Some(10.5), None)]),
        ("<p>para", vec![("para", [false, false, false, false, false, false], None, None, None)]),
        ("a<p>b</p>c", vec![("a", [false, false, false, false, false, false], None, None, None), ("b", [false, false, false, false, false, false], None, None, None), ("\nc", [false, false, false, false, false, false], None, None, None)]),
        ("x</i>y", vec![("xy", [false, false, false, false, false, false], None, None, None)]),
        ("<b>a<br>b</b>", vec![("a", [true, false, false, false, false, false], None, None, None), ("\nb", [true, false, false, false, false, false], None, None, None)]),
        ("<font size=\" 7 \">x</font>", vec![("x", [false, false, false, false, false, false], None, Some(7.0), None)]),
        ("&amp;&#38;&#x26;", vec![("&&&", [false, false, false, false, false, false], None, None, None)]),
        ];
        for (html, want) in cases {
            let got: Vec<Got> = html_to_runs(html)
                .into_iter()
                .map(|r| (r.text, [r.bold, r.italic, r.underline, r.strikethrough, r.superscript, r.subscript], r.color, r.size, r.name))
                .collect();
            let want: Vec<Got> = want
                .into_iter()
                .map(|(t, f, c, s, n)| (t.to_string(), f, c, s, n.map(str::to_string)))
                .collect();
            assert_eq!(got, want, "{html:?}");
        }
    }


    #[test]
    fn all_html4_entities_decode_like_phpspreadsheet() {
        // PhpSpreadsheet 5.13 toRichTextObject("<div>&name;</div>") for each HTML 4.01 name (PHP 8.3).
        let cases: &[(&str, &str)] = &[
        ("amp", "&"),
        ("lt", "<"),
        ("gt", ">"),
        ("quot", "\""),
        ("apos", "'"),
        ("AElig", "Æ"),
        ("Aacute", "Á"),
        ("Acirc", "Â"),
        ("Agrave", "À"),
        ("Alpha", "Α"),
        ("Aring", "Å"),
        ("Atilde", "Ã"),
        ("Auml", "Ä"),
        ("Beta", "Β"),
        ("Ccedil", "Ç"),
        ("Chi", "Χ"),
        ("Dagger", "‡"),
        ("Delta", "Δ"),
        ("ETH", "Ð"),
        ("Eacute", "É"),
        ("Ecirc", "Ê"),
        ("Egrave", "È"),
        ("Epsilon", "Ε"),
        ("Eta", "Η"),
        ("Euml", "Ë"),
        ("Gamma", "Γ"),
        ("Iacute", "Í"),
        ("Icirc", "Î"),
        ("Igrave", "Ì"),
        ("Iota", "Ι"),
        ("Iuml", "Ï"),
        ("Kappa", "Κ"),
        ("Lambda", "Λ"),
        ("Mu", "Μ"),
        ("Ntilde", "Ñ"),
        ("Nu", "Ν"),
        ("OElig", "Œ"),
        ("Oacute", "Ó"),
        ("Ocirc", "Ô"),
        ("Ograve", "Ò"),
        ("Omega", "Ω"),
        ("Omicron", "Ο"),
        ("Oslash", "Ø"),
        ("Otilde", "Õ"),
        ("Ouml", "Ö"),
        ("Phi", "Φ"),
        ("Pi", "Π"),
        ("Prime", "″"),
        ("Psi", "Ψ"),
        ("Rho", "Ρ"),
        ("Scaron", "Š"),
        ("Sigma", "Σ"),
        ("THORN", "Þ"),
        ("Tau", "Τ"),
        ("Theta", "Θ"),
        ("Uacute", "Ú"),
        ("Ucirc", "Û"),
        ("Ugrave", "Ù"),
        ("Upsilon", "Υ"),
        ("Uuml", "Ü"),
        ("Xi", "Ξ"),
        ("Yacute", "Ý"),
        ("Yuml", "Ÿ"),
        ("Zeta", "Ζ"),
        ("aacute", "á"),
        ("acirc", "â"),
        ("acute", "´"),
        ("aelig", "æ"),
        ("agrave", "à"),
        ("alefsym", "ℵ"),
        ("alpha", "α"),
        ("and", "∧"),
        ("ang", "∠"),
        ("aring", "å"),
        ("asymp", "≈"),
        ("atilde", "ã"),
        ("auml", "ä"),
        ("bdquo", "„"),
        ("beta", "β"),
        ("brvbar", "¦"),
        ("bull", "•"),
        ("cap", "∩"),
        ("ccedil", "ç"),
        ("cedil", "¸"),
        ("cent", "¢"),
        ("chi", "χ"),
        ("circ", "ˆ"),
        ("clubs", "♣"),
        ("cong", "≅"),
        ("copy", "©"),
        ("crarr", "↵"),
        ("cup", "∪"),
        ("curren", "¤"),
        ("dArr", "⇓"),
        ("dagger", "†"),
        ("darr", "↓"),
        ("deg", "°"),
        ("delta", "δ"),
        ("diams", "♦"),
        ("divide", "÷"),
        ("eacute", "é"),
        ("ecirc", "ê"),
        ("egrave", "è"),
        ("empty", "∅"),
        ("emsp", ""),
        ("ensp", ""),
        ("epsilon", "ε"),
        ("equiv", "≡"),
        ("eta", "η"),
        ("eth", "ð"),
        ("euml", "ë"),
        ("euro", "€"),
        ("exist", "∃"),
        ("fnof", "ƒ"),
        ("forall", "∀"),
        ("frac12", "½"),
        ("frac14", "¼"),
        ("frac34", "¾"),
        ("frasl", "⁄"),
        ("gamma", "γ"),
        ("ge", "≥"),
        ("hArr", "⇔"),
        ("harr", "↔"),
        ("hearts", "♥"),
        ("hellip", "…"),
        ("iacute", "í"),
        ("icirc", "î"),
        ("iexcl", "¡"),
        ("igrave", "ì"),
        ("image", "ℑ"),
        ("infin", "∞"),
        ("int", "∫"),
        ("iota", "ι"),
        ("iquest", "¿"),
        ("isin", "∈"),
        ("iuml", "ï"),
        ("kappa", "κ"),
        ("lArr", "⇐"),
        ("lambda", "λ"),
        ("lang", "〈"),
        ("laquo", "«"),
        ("larr", "←"),
        ("lceil", "⌈"),
        ("ldquo", "“"),
        ("le", "≤"),
        ("lfloor", "⌊"),
        ("lowast", "∗"),
        ("loz", "◊"),
        ("lrm", "‎"),
        ("lsaquo", "‹"),
        ("lsquo", "‘"),
        ("macr", "¯"),
        ("mdash", "—"),
        ("micro", "µ"),
        ("middot", "·"),
        ("minus", "−"),
        ("mu", "μ"),
        ("nabla", "∇"),
        ("nbsp", ""),
        ("ndash", "–"),
        ("ne", "≠"),
        ("ni", "∋"),
        ("not", "¬"),
        ("notin", "∉"),
        ("nsub", "⊄"),
        ("ntilde", "ñ"),
        ("nu", "ν"),
        ("oacute", "ó"),
        ("ocirc", "ô"),
        ("oelig", "œ"),
        ("ograve", "ò"),
        ("oline", "‾"),
        ("omega", "ω"),
        ("omicron", "ο"),
        ("oplus", "⊕"),
        ("or", "∨"),
        ("ordf", "ª"),
        ("ordm", "º"),
        ("oslash", "ø"),
        ("otilde", "õ"),
        ("otimes", "⊗"),
        ("ouml", "ö"),
        ("para", "¶"),
        ("part", "∂"),
        ("permil", "‰"),
        ("perp", "⊥"),
        ("phi", "φ"),
        ("pi", "π"),
        ("piv", "ϖ"),
        ("plusmn", "±"),
        ("pound", "£"),
        ("prime", "′"),
        ("prod", "∏"),
        ("prop", "∝"),
        ("psi", "ψ"),
        ("rArr", "⇒"),
        ("radic", "√"),
        ("rang", "〉"),
        ("raquo", "»"),
        ("rarr", "→"),
        ("rceil", "⌉"),
        ("rdquo", "”"),
        ("real", "ℜ"),
        ("reg", "®"),
        ("rfloor", "⌋"),
        ("rho", "ρ"),
        ("rlm", "‏"),
        ("rsaquo", "›"),
        ("rsquo", "’"),
        ("sbquo", "‚"),
        ("scaron", "š"),
        ("sdot", "⋅"),
        ("sect", "§"),
        ("shy", "\u{AD}"),
        ("sigma", "σ"),
        ("sigmaf", "ς"),
        ("sim", "∼"),
        ("spades", "♠"),
        ("sub", "⊂"),
        ("sube", "⊆"),
        ("sum", "∑"),
        ("sup", "⊃"),
        ("sup1", "¹"),
        ("sup2", "²"),
        ("sup3", "³"),
        ("supe", "⊇"),
        ("szlig", "ß"),
        ("tau", "τ"),
        ("there4", "∴"),
        ("theta", "θ"),
        ("thetasym", "ϑ"),
        ("thinsp", ""),
        ("thorn", "þ"),
        ("tilde", "˜"),
        ("times", "×"),
        ("trade", "™"),
        ("uArr", "⇑"),
        ("uacute", "ú"),
        ("uarr", "↑"),
        ("ucirc", "û"),
        ("ugrave", "ù"),
        ("uml", "¨"),
        ("upsih", "ϒ"),
        ("upsilon", "υ"),
        ("uuml", "ü"),
        ("weierp", "℘"),
        ("xi", "ξ"),
        ("yacute", "ý"),
        ("yen", "¥"),
        ("yuml", "ÿ"),
        ("zeta", "ζ"),
        ("zwj", "‍"),
        ("zwnj", "‌"),
        ];
        assert_eq!(cases.len(), 253);
        for (name, want) in cases {
            let got = plain_text(&html_to_runs(&format!("&{name};")));
            assert_eq!(got, *want, "&{name};");
        }
    }

    #[test]
    fn script_and_sub_super() {
        let runs = html_to_runs("H<sub>2</sub>O");
        assert_eq!(runs.len(), 3);
        assert!(runs[1].subscript && !runs[0].subscript);
        assert!(html_to_runs("x<sup>2</sup>")[1].superscript);
        assert!(html_to_runs("<s>x</s>")[0].strikethrough);
        assert!(html_to_runs("<u>x</u>")[0].underline);
    }
}
