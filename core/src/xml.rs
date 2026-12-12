//! A small XML index that keeps byte offsets.
//!
//! The splitter never rebuilds a document from a model. It cuts the original
//! bytes, so all it needs to know is where every element begins and ends.

use crate::error::{Error, Result};

pub const WORD_NS: [&str; 2] = [
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "http://purl.oclc.org/ooxml/wordprocessingml/main",
];

#[derive(Debug, Clone, Copy)]
pub struct El<'a> {
    /// Full name, for example `w:p`.
    pub qname: &'a str,
    /// Name without the WordprocessingML prefix (`p`). Elements of every other
    /// namespace keep their prefix (`mc:AlternateContent`).
    pub name: &'a str,
    /// First byte of the start tag.
    pub start: usize,
    /// First byte after the start tag.
    pub inner: usize,
    /// First byte of the end tag. Equal to `inner` in `<a/>`.
    pub close: usize,
    /// First byte after the element.
    pub end: usize,
    /// Index of the parent, or `usize::MAX` at the root.
    pub parent: usize,
    /// Index of the first element after this one and all its descendants.
    pub next: usize,
}

pub struct Doc<'a> {
    pub src: &'a str,
    pub els: Vec<El<'a>>,
    /// WordprocessingML prefix including the colon, normally `w:`.
    pub w: String,
}

/// Real documents stay far below this. Without a limit a crafted file could
/// exhaust the stack of the code that walks through the elements.
const MAX_DEPTH: usize = 1000;

fn broken(what: &str, at: usize) -> Error {
    Error::new("err.zip_corrupt").detail(format!("XML: {what} at byte {at}"))
}

impl<'a> Doc<'a> {
    pub fn parse(src: &'a str) -> Result<Self> {
        let bytes = src.as_bytes();
        let mut els: Vec<El<'a>> = Vec::new();
        let mut open: Vec<usize> = Vec::new();
        let mut at = 0;
        while let Some(step) = src[at..].find('<') {
            let start = at + step;
            let rest = &src[start..];
            let skip_to = |mark: &str| {
                rest.find(mark)
                    .map(|i| start + i + mark.len())
                    .ok_or_else(|| broken("unterminated markup", start))
            };
            if rest.starts_with("<!--") {
                at = skip_to("-->")?;
            } else if rest.starts_with("<![CDATA[") {
                at = skip_to("]]>")?;
            } else if rest.starts_with("<?") {
                at = skip_to("?>")?;
            } else if rest.starts_with("<!") {
                return Err(broken("document type declaration", start)); // forbidden in Office files
            } else if rest.starts_with("</") {
                at = skip_to(">")?;
                let name = src[start + 2..at - 1].trim_end();
                let index = open.pop().ok_or_else(|| broken("stray end tag", start))?;
                if els[index].qname != name {
                    return Err(broken("mismatched end tag", start));
                }
                els[index].close = start;
                els[index].end = at;
                els[index].next = els.len();
            } else {
                let mut quote = 0u8;
                let mut i = start + 1;
                loop {
                    match bytes.get(i) {
                        None => return Err(broken("unterminated tag", start)),
                        Some(&b) if quote != 0 => {
                            if b == quote {
                                quote = 0
                            }
                        }
                        Some(&b @ (b'"' | b'\'')) => quote = b,
                        Some(b'>') => break,
                        _ => {}
                    }
                    i += 1;
                }
                at = i + 1;
                let body = &src[start + 1..i];
                let name_len = body
                    .find(|c: char| c.is_ascii_whitespace() || c == '/')
                    .unwrap_or(body.len());
                let name = &body[..name_len];
                if name.is_empty() {
                    return Err(broken("tag without a name", start));
                }
                let parent = open.last().copied().unwrap_or(usize::MAX);
                let index = els.len();
                els.push(El {
                    qname: name,
                    name,
                    start,
                    inner: at,
                    close: at,
                    end: at,
                    parent,
                    next: index + 1,
                });
                if !body.ends_with('/') {
                    open.push(index);
                    if open.len() > MAX_DEPTH {
                        return Err(broken("too many nested elements", start));
                    }
                }
            }
        }
        if !open.is_empty() || els.is_empty() {
            return Err(broken("document ends early", src.len()));
        }
        let mut doc = Doc {
            src,
            els,
            w: "w:".into(),
        };
        doc.resolve_prefix();
        Ok(doc)
    }

    /// `w` is only a convention, so the prefix is read from the root element.
    fn resolve_prefix(&mut self) {
        let declared = self
            .attrs(0)
            .find(|(_, value)| WORD_NS.contains(value))
            .and_then(|(name, _)| name.strip_prefix("xmlns"))
            .map(|name| name.trim_start_matches(':').to_string());
        if let Some(prefix) = declared {
            self.w = if prefix.is_empty() {
                prefix
            } else {
                prefix + ":"
            };
        }
        for el in &mut self.els {
            el.name = el.qname.strip_prefix(self.w.as_str()).unwrap_or(el.qname);
        }
    }

    /// Attributes of an element as (name, raw value).
    pub fn attrs(&self, index: usize) -> impl Iterator<Item = (&'a str, &'a str)> + use<'a> {
        let el = self.els[index];
        let mut rest = &self.src[el.start + 1 + el.qname.len()..el.inner - 1];
        std::iter::from_fn(move || {
            let (name, tail) = rest.split_once('=')?;
            let tail = tail.trim_start();
            let quote = tail.chars().next().filter(|c| matches!(c, '"' | '\''))?;
            let (value, tail) = tail[1..].split_once(quote)?;
            rest = tail;
            Some((name.trim(), value))
        })
    }

    /// A WordprocessingML attribute by its local name.
    pub fn attr(&self, index: usize, name: &str) -> Option<&'a str> {
        self.attrs(index)
            .find(|(n, _)| n.strip_prefix(self.w.as_str()) == Some(name))
            .map(|(_, v)| v)
    }

    pub fn children(&self, index: usize) -> impl Iterator<Item = usize> + '_ {
        let last = self.els[index].next;
        let mut at = index + 1;
        std::iter::from_fn(move || {
            let current = (at < last).then_some(at)?;
            at = self.els[current].next;
            Some(current)
        })
    }

    pub fn child(&self, index: usize, name: &str) -> Option<usize> {
        self.children(index).find(|&i| self.els[i].name == name)
    }

    /// Chain of parents, nearest first.
    pub fn ancestors(&self, index: usize) -> impl Iterator<Item = usize> + '_ {
        let parent = |i: usize| Some(self.els[i].parent).filter(|&p| p != usize::MAX);
        std::iter::successors(parent(index), move |&i| parent(i))
    }

    pub fn text(&self, index: usize) -> &'a str {
        &self.src[self.els[index].inner..self.els[index].close]
    }
}

/// Byte edits that are collected first and applied in one pass.
#[derive(Default)]
pub struct Edits(Vec<(usize, usize, String)>);

impl Edits {
    pub fn drop(&mut self, from: usize, to: usize) {
        self.0.push((from, to, String::new()));
    }

    pub fn insert(&mut self, at: usize, text: String) {
        self.0.push((at, at, text));
    }

    /// The bytes `from..to` of `src` with every edit inside that range applied.
    /// An edit inside an already removed range is moot and is skipped.
    pub fn apply(&mut self, src: &str, from: usize, to: usize) -> String {
        // Insertions come before a removal that starts at the same byte.
        self.0
            .sort_by_key(|&(start, end, _)| (start, end != start, std::cmp::Reverse(end)));
        let mut out = String::with_capacity(to - from);
        let mut at = from;
        for (start, end, text) in &self.0 {
            if *start < at || *end > to || *start > to {
                continue;
            }
            out.push_str(&src[at..*start]);
            out.push_str(text);
            at = *end;
        }
        out.push_str(&src[at..to]);
        out
    }
}

pub fn escape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for c in text.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            c if c < ' ' && !matches!(c, '\t' | '\n' | '\r') => {}
            c => out.push(c),
        }
    }
    out
}

pub fn unescape(text: &str) -> String {
    if !text.contains('&') {
        return text.into();
    }
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(i) = rest.find('&') {
        out.push_str(&rest[..i]);
        rest = &rest[i..];
        let Some(end) = rest.find(';') else { break };
        let code = &rest[1..end];
        let number = code
            .strip_prefix("#x")
            .map(|hex| u32::from_str_radix(hex, 16))
            .or_else(|| code.strip_prefix('#').map(str::parse))
            .and_then(|n| n.ok())
            .and_then(char::from_u32);
        match (code, number) {
            ("amp", _) => out.push('&'),
            ("lt", _) => out.push('<'),
            ("gt", _) => out.push('>'),
            ("quot", _) => out.push('"'),
            ("apos", _) => out.push('\''),
            (_, Some(c)) => out.push(c),
            _ => out.push_str(&rest[..=end]),
        }
        rest = &rest[end + 1..];
    }
    out.push_str(rest);
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    const ROOT: &str =
        r#"<w:d xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#;

    #[test]
    fn indexes_offsets_and_family() {
        let src = format!(
            r#"<?xml version="1.0"?>{ROOT}<!-- <x> --><w:p a="1>2"><w:r/><w:t>hi</w:t></w:p></w:d>"#
        );
        let doc = Doc::parse(&src).unwrap();
        assert_eq!(
            doc.els.iter().map(|e| e.name).collect::<Vec<_>>(),
            ["d", "p", "r", "t"]
        );
        assert_eq!(doc.text(3), "hi");
        assert_eq!(doc.children(1).collect::<Vec<_>>(), [2, 3]);
        assert_eq!(doc.ancestors(3).collect::<Vec<_>>(), [1, 0]);
        assert_eq!(doc.attrs(1).collect::<Vec<_>>(), [("a", "1>2")]);
        let p = doc.els[1];
        assert!(
            src[p.start..p.end].starts_with("<w:p ") && src[p.start..p.end].ends_with("</w:p>")
        );
    }

    #[test]
    fn accepts_another_prefix() {
        let src = ROOT.replace("w:d xmlns:w", "q:d xmlns:q") + r#"<q:p q:val="7"/></q:d>"#;
        let doc = Doc::parse(&src).unwrap();
        assert_eq!(
            (doc.els[1].name, doc.attr(1, "val"), doc.w.as_str()),
            ("p", Some("7"), "q:")
        );
    }

    #[test]
    fn rejects_broken_markup() {
        for bad in [
            "",
            "text",
            "<a>",
            "<a></b>",
            "</a>",
            "<a",
            "<a b='",
            "<!DOCTYPE a><a/>",
            "<a><!-- </a>",
        ] {
            assert_eq!(
                Doc::parse(bad).err().map(|e| e.key),
                Some("err.zip_corrupt"),
                "{bad}"
            );
        }
        let nested = |depth| "<a>".repeat(depth) + &"</a>".repeat(depth);
        assert!(Doc::parse(&nested(MAX_DEPTH)).is_ok());
        assert!(Doc::parse(&nested(MAX_DEPTH + 1)).is_err());
    }

    #[test]
    fn edits_ignore_nested_changes() {
        let mut edits = Edits::default();
        edits.insert(2, "X".into());
        edits.drop(4, 8);
        edits.drop(5, 6);
        assert_eq!(edits.apply("0123456789", 0, 10), "01X2389");
        assert_eq!(edits.apply("0123456789", 3, 10), "389");
        edits.insert(4, "Y".into());
        assert_eq!(edits.apply("0123456789", 0, 10), "01X23Y89");
    }

    #[test]
    fn escaping_round_trip() {
        let text = "a < b & \"c\" > 'd'";
        assert_eq!(unescape(&escape(text)), text);
        assert_eq!(unescape("&#65;&#x42;&apos;&nope;&"), "AB'&nope;&");
    }
}
