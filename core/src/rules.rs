//! Rules for page numbers and file names. Pure functions, no file access.

use crate::error::{Error, Result};

pub const MAX_NAME: usize = 180;

/// Turns typed text into a page number. Digits of any script are accepted,
/// because people type with the keyboard of their own language.
pub fn page_number(text: &str, label: &str) -> Result<u64> {
    let text = text.trim();
    if text.is_empty() {
        return Err(Error::new("err.page_empty").with("label", label));
    }
    let digits = text.strip_prefix(['+', '-']).unwrap_or(text);
    if digits.is_empty() {
        return Err(Error::new("err.page_not_int").with("label", label));
    }
    let mut value = 0u64;
    for c in digits.chars() {
        let digit = digit(c).ok_or_else(|| Error::new("err.page_not_int").with("label", label))?;
        value = value.saturating_mul(10).saturating_add(digit.into());
    }
    if value == 0 || text.starts_with('-') {
        return Err(Error::new("err.page_zero").with("label", label));
    }
    Ok(value)
}

fn digit(c: char) -> Option<u32> {
    // The zero of each script: Latin, Arabic, Persian and Urdu, Devanagari,
    // Bengali, Gurmukhi, Gujarati, Odia, Tamil, Telugu, Kannada, Malayalam,
    // Thai, Lao, Tibetan, Myanmar, Khmer, Javanese, full width.
    const ZEROS: [u32; 19] = [
        0x30, 0x660, 0x6F0, 0x966, 0x9E6, 0xA66, 0xAE6, 0xB66, 0xBE6, 0xC66, 0xCE6, 0xD66, 0xE50,
        0xED0, 0xF20, 0x1040, 0x17E0, 0xA9D0, 0xFF10,
    ];
    ZEROS
        .iter()
        .find_map(|zero| (c as u32).checked_sub(*zero).filter(|d| *d < 10))
}

/// First page of File 2: the page right after the midpoint of A and B.
///
/// 10 and 11 cut between 10 and 11. 10 and 12 meet on page 11, and that page
/// stays in File 1.
pub fn split_page(a: &str, b: &str, total: usize) -> Result<usize> {
    let total = total as u64;
    if total < 2 {
        return Err(Error::new("err.single_page"));
    }
    let a = page_number(a, "label.page_a")?;
    let b = page_number(b, "label.page_b")?;
    for (label, value) in [("label.page_a", a), ("label.page_b", b)] {
        if value > total {
            let error = Error::new("err.page_out_of_range").with("label", label);
            return Err(error.with("value", value).with("total", total));
        }
    }
    if a == b {
        return Err(Error::new("err.page_same"));
    }
    Ok(((a + b) / 2 + 1) as usize)
}

/// Checks a file name against the rules of Windows, the strictest system, so
/// that a name is valid everywhere. Returns it with the extension.
pub fn file_name(text: &str, label: &str) -> Result<String> {
    let fail = |key| Err(Error::new(key).with("label", label));
    let text = text.trim();
    if text.is_empty() {
        return fail("err.name_empty");
    }
    if text.chars().any(|c| c.is_control()) {
        return fail("err.name_control");
    }
    let mut bad: Vec<String> = text
        .chars()
        .filter(|c| r#"\/:*?"<>|"#.contains(*c))
        .map(String::from)
        .collect();
    if !bad.is_empty() {
        bad.sort();
        bad.dedup();
        return Err(Error::new("err.name_invalid_chars")
            .with("label", label)
            .with("chars", bad.join(" ")));
    }
    let stem = match text
        .len()
        .checked_sub(5)
        .filter(|&i| text.is_char_boundary(i))
    {
        Some(i) if text[i..].eq_ignore_ascii_case(".docx") => &text[..i],
        _ => text,
    };
    if stem.trim().is_empty() {
        return fail("err.name_only_ext");
    }
    if stem.ends_with([' ', '.']) {
        return fail("err.name_trailing");
    }
    let device = stem.split('.').next().unwrap_or(stem).trim().to_uppercase();
    let numbered = |prefix: &str| {
        device.strip_prefix(prefix).is_some_and(|rest| {
            rest.chars().count() == 1 && rest.chars().all(|c| "123456789¹²³".contains(c))
        })
    };
    if matches!(device.as_str(), "CON" | "PRN" | "AUX" | "NUL")
        || numbered("COM")
        || numbered("LPT")
    {
        return Err(Error::new("err.name_reserved")
            .with("label", label)
            .with("name", stem));
    }
    if stem.encode_utf16().count() > MAX_NAME {
        return Err(Error::new("err.name_too_long")
            .with("label", label)
            .with("max", MAX_NAME));
    }
    Ok(format!("{stem}.docx"))
}

/// Both names at once. They must differ even on systems that ignore case.
pub fn file_names(one: &str, two: &str) -> Result<(String, String)> {
    let one = file_name(one, "label.name1")?;
    let two = file_name(two, "label.name2")?;
    if one.to_lowercase() == two.to_lowercase() {
        return Err(Error::new("err.names_same"));
    }
    Ok((one, two))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn key<T>(result: Result<T>) -> &'static str {
        result.err().map_or("ok", |e| e.key)
    }

    #[test]
    fn page_numbers() {
        for text in ["12", " 12 ", "+12", "١٢", "۱۲", "१२", "１２", "๑๒", "১২"] {
            assert_eq!(page_number(text, "x"), Ok(12), "{text}");
        }
        for text in ["abc", "3.5", "1e3", "10a", "--4", "1 2", "+", "½"] {
            assert_eq!(key(page_number(text, "x")), "err.page_not_int", "{text}");
        }
        assert_eq!(key(page_number("  ", "x")), "err.page_empty");
        assert_eq!(key(page_number("0", "x")), "err.page_zero");
        assert_eq!(key(page_number("-25", "x")), "err.page_zero");
        assert_eq!(page_number("99999999999999999999999", "x"), Ok(u64::MAX));
    }

    #[test]
    fn the_cut_rule() {
        assert_eq!(split_page("10", "11", 40), Ok(11));
        assert_eq!(split_page("11", "10", 40), Ok(11));
        assert_eq!(split_page("10", "12", 40), Ok(12));
        assert_eq!(split_page("10", "13", 40), Ok(12));
        assert_eq!(split_page("1", "2", 2), Ok(2));
        assert_eq!(key(split_page("5", "5", 10)), "err.page_same");
        assert_eq!(key(split_page("1", "2", 1)), "err.single_page");
        let error = split_page("5", "50", 40).unwrap_err();
        assert_eq!(
            error.to_json()["params"],
            serde_json::json!({"label": "label.page_b", "value": 50, "total": 40})
        );
    }

    #[test]
    fn no_choice_leaves_a_file_empty() {
        for total in 2..40usize {
            for a in 1..=total {
                for b in (1..=total).filter(|b| *b != a) {
                    let page = split_page(&a.to_string(), &b.to_string(), total).unwrap();
                    assert!(page >= 2 && page <= total);
                    assert!(a.min(b) < page && a.max(b) >= page);
                }
            }
        }
    }

    #[test]
    fn names() {
        assert_eq!(file_name("Part 1", "x").unwrap(), "Part 1.docx");
        assert_eq!(file_name(" Part 1.DOCX ", "x").unwrap(), "Part 1.docx");
        assert_eq!(file_name("a.b.docx", "x").unwrap(), "a.b.docx");
        for name in [
            "Bab 1–3",
            "第 1 部分",
            "الجزء 1",
            "भाग 1",
            "Część 1",
            "ส่วนที่ 1",
            "communication",
            "COM10",
        ] {
            assert!(file_name(name, "x").is_ok(), "{name}");
        }
        for (name, expected) in [
            ("", "err.name_empty"),
            ("   ", "err.name_empty"),
            (".docx", "err.name_only_ext"),
            ("Part 1.", "err.name_trailing"),
            ("Part 1 .docx", "err.name_trailing"),
            ("CON", "err.name_reserved"),
            ("nul.docx", "err.name_reserved"),
            ("COM1", "err.name_reserved"),
            ("lpt³", "err.name_reserved"),
            ("con.backup", "err.name_reserved"),
            ("a\u{7}b", "err.name_control"),
            ("a/b", "err.name_invalid_chars"),
            ("a:b", "err.name_invalid_chars"),
        ] {
            assert_eq!(key(file_name(name, "x")), expected, "{name}");
        }
        assert_eq!(key(file_name(&"x".repeat(181), "x")), "err.name_too_long");
        assert_eq!(key(file_names("Part", "PART.docx")), "err.names_same");
    }
}
