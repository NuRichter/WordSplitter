//! Cuts the main document part in two.
//!
//! Both parts are made from the original bytes. File 1 is everything before
//! the cut plus the end tags that are still open there. File 2 is the same
//! start tags, opened again, plus everything after the cut. Styles, pictures,
//! tables, revisions and anything this program has never heard of survive,
//! because they are copied and never interpreted.

use std::collections::HashSet;

use crate::error::{Error, Result};
use crate::pages::{MARK, any_visible, is_on, kind, sections, visible};
use crate::xml::{Doc, Edits};
use crate::{pages, xml};

pub struct Parts {
    pub one: String,
    pub two: String,
    /// A field, such as a table of contents, crossed the cut and became text.
    pub field_unlinked: bool,
}

/// Elements that describe their parent and have to be repeated in File 2.
const PROPERTIES: [&str; 9] = [
    "pPr",
    "rPr",
    "tblPr",
    "tblGrid",
    "trPr",
    "tcPr",
    "sdtPr",
    "smartTagPr",
    "customXmlPr",
];

/// Moves a page start to the nearest place where a document can be cut.
///
/// A page that starts inside a table row is cut above that row. A page that
/// starts with a paragraph is cut in front of it, not between its tags.
pub fn settle(doc: &Doc, body: usize, at: usize) -> usize {
    let mut at = at;
    let mut chain = containing(doc, body, at); // outermost first
    if let Some(table) = chain.iter().position(|&i| doc.els[i].name == "tbl") {
        chain.truncate(table + 1);
        let rows = doc.els[chain[table]];
        let row =
            (chain[table]..rows.next).find(|&i| doc.els[i].name == "tr" && doc.els[i].end > at);
        at = row.map_or(rows.end, |i| doc.els[i].start.min(at));
    }
    while let Some(index) = chain.pop() {
        let el = doc.els[index];
        if matches!(el.name, "tbl" | "p" | "sdt" | "sdtContent" | "customXml")
            && !any_content(doc, el.inner, at)
        {
            at = el.start;
        }
    }
    at
}

/// Like `any_visible`, but an empty paragraph also counts.
fn any_content(doc: &Doc, from: usize, to: usize) -> bool {
    let first = doc.els.partition_point(|el| el.start < from);
    any_visible(doc, from, to)
        || doc.els[first..]
            .iter()
            .take_while(|el| el.start < to)
            .any(|el| el.name == "p" && el.end <= to)
}

/// The elements open at a position, outermost first, without the body.
fn containing(doc: &Doc, body: usize, at: usize) -> Vec<usize> {
    let mut chain = Vec::new();
    let mut parent = body;
    while let Some(index) = doc
        .children(parent)
        .find(|&i| doc.els[i].start < at && at < doc.els[i].end)
    {
        chain.push(index);
        parent = index;
    }
    chain
}

pub fn cut(doc: &Doc, body: usize, at: usize) -> Result<Parts> {
    let src = doc.src;
    let w = &doc.w;
    let body_el = doc.els[body];
    let all_sections = sections(doc);
    let last = doc
        .children(body)
        .last()
        .filter(|&i| doc.els[i].name == "sectPr");
    let content_end = last.map_or(body_el.close, |i| doc.els[i].start);
    // Breaks alone are no content.
    let empty = |from, to| visible(doc, from, to).all(|i| doc.els[i].name == "br");
    if empty(body_el.inner, at) || empty(at, content_end) {
        return Err(Error::new("err.empty_part"));
    }
    let chain = containing(doc, body, at);
    let (mut one, mut two) = (Edits::default(), Edits::default());

    drop_marks(doc, &mut one);
    drop_marks(doc, &mut two);
    let gone = drop_last_break(doc, body, at, &mut one);
    let unlinked = split_fields(doc, body, &chain, at, gone, &mut one, &mut two);
    let (closed, reopened) = split_ranges(doc, at, &mut one);

    // Section of the last thing in File 1. Its settings become the final ones.
    let previous = last_paragraph(doc, body, |el| el.start < at);
    let own = previous
        .and_then(|p| doc.child(p, "pPr"))
        .and_then(|p| doc.child(p, "sectPr"));
    let first_section = own.or_else(|| {
        all_sections
            .iter()
            .copied()
            .find(|&s| doc.els[s].start >= at)
    });
    if let Some(section) = own {
        one.drop(doc.els[section].start, doc.els[section].end);
    }
    let settings = first_section.map_or("", |s| &src[doc.els[s].start..doc.els[s].end]);

    // Section the first thing in File 2 belongs to.
    let inside_paragraph = chain.iter().any(|&i| doc.els[i].name == "p");
    if let Some(order) = all_sections
        .iter()
        .position(|&s| doc.els[s].end > at || (Some(s) == own && inside_paragraph))
    {
        // A section ends with the paragraph that holds its settings.
        let before = order.checked_sub(1).map(|before| all_sections[before]);
        let begins = before
            .and_then(|s| doc.ancestors(s).nth(1))
            .map_or(body_el.inner, |p| doc.els[p].end);
        inherit_headers(
            doc,
            &all_sections,
            order,
            any_visible(doc, begins, at),
            &mut two,
        );
    }

    let mut first = one.apply(src, body_el.start, at);
    for &index in chain
        .iter()
        .rev()
        .filter(|&&i| doc.els[i].name != "fldSimple")
    {
        first += &format!("</{}>", doc.els[index].qname);
    }
    if ends_with_table(doc, body, &chain, at) {
        // Word wants a paragraph after a table. This one takes no visible space.
        first += &format!(
            "<{w}p><{w}pPr><{w}spacing {w}before=\"0\" {w}after=\"0\" {w}line=\"20\" {w}lineRule=\"exact\"/>\
             <{w}rPr><{w}sz {w}val=\"2\"/></{w}rPr></{w}pPr></{w}p>"
        );
    }
    let head = &src[..body_el.start];
    let tail = &src[body_el.close..];
    let one_text = format!("{head}{first}{closed}{settings}{tail}");

    let mut second = reopened;
    let mut repeated = String::new();
    for &index in chain.iter().filter(|&&i| doc.els[i].name != "fldSimple") {
        let el = doc.els[index];
        second += &src[el.start..el.inner];
        for child in doc.children(index).filter(|&c| doc.els[c].end <= at) {
            let child_el = doc.els[child];
            if PROPERTIES.contains(&child_el.name) {
                second += &two.apply(src, child_el.start, child_el.end);
            }
        }
        if el.name == "tbl" {
            for row in heading_rows(doc, index)
                .into_iter()
                .filter(|&r| doc.els[r].end <= at)
            {
                second += &two.apply(src, doc.els[row].start, doc.els[row].end);
                repeated += &text_of(doc, doc.els[row].start, doc.els[row].end);
            }
        }
    }
    second += &two.apply(src, at, body_el.close);
    let two_text = format!("{}{second}{tail}", &src[..body_el.inner]);

    verify(&one_text, &text_of(doc, body_el.inner, at))?;
    verify(&two_text, &(repeated + &text_of(doc, at, body_el.close)))?;
    Ok(Parts {
        one: one_text,
        two: two_text,
        field_unlinked: unlinked,
    })
}

/// The last paragraph of the text flow that passes a test. Text boxes are not
/// part of the flow.
fn last_paragraph(doc: &Doc, body: usize, test: impl Fn(&xml::El) -> bool) -> Option<usize> {
    (body..doc.els.len()).rev().find(|&i| {
        doc.els[i].name == "p"
            && test(&doc.els[i])
            && doc
                .ancestors(i)
                .take_while(|&a| a > body)
                .all(|a| kind(doc, a) == pages::Kind::Enter)
    })
}

/// Removes the bookmarks this program asked Word to place.
fn drop_marks(doc: &Doc, edits: &mut Edits) {
    let mut ids = Vec::new();
    for (index, el) in doc.els.iter().enumerate() {
        let ours = match el.name {
            "bookmarkStart" if doc.attr(index, "name").is_some_and(|n| n.starts_with(MARK)) => {
                ids.push(doc.attr(index, "id"));
                true
            }
            "bookmarkEnd" => ids.contains(&doc.attr(index, "id")),
            _ => false,
        };
        if ours {
            edits.drop(el.start, el.end);
        }
    }
}

/// A page or column break right before the cut would leave a blank page in
/// File 1. Returns the paragraph that is removed together with its break.
fn drop_last_break(doc: &Doc, body: usize, at: usize, edits: &mut Edits) -> Option<usize> {
    let is_break = |i: usize| {
        doc.els[i].name == "br" && matches!(doc.attr(i, "type"), Some("page" | "column"))
    };
    let first = doc.els.partition_point(|el| el.start < doc.els[body].inner);
    let limit = doc.els.partition_point(|el| el.start < at);
    let candidate = (first..limit)
        .rev()
        .find(|&i| is_break(i) && doc.els[i].end <= at);
    let index = candidate?;
    let el = doc.els[index];
    let owner = doc.ancestors(index).find(|&i| doc.els[i].name == "p");
    if any_content(doc, el.end, at)
        || doc
            .ancestors(index)
            .any(|i| kind(doc, i) == pages::Kind::Visible && i > body)
    {
        return None;
    }
    edits.drop(el.start, el.end);
    // Without its break the paragraph may be empty. Remove it as well, unless
    // it carries a section, a field, a comment or a deletion that is tracked,
    // or is all that stands between two blocks.
    let owner = owner.filter(|&i| doc.els[i].end <= at)?;
    let paragraph = doc.els[owner];
    let inside = owner..paragraph.next;
    let plain = !doc.els[inside].iter().any(|e| {
        matches!(
            e.name,
            "sectPr" | "fldChar" | "fldSimple" | "del" | "moveFrom" | "commentReference"
        ) || e.name.ends_with("Start")
            || e.name.ends_with("End")
    });
    let siblings = doc
        .children(paragraph.parent)
        .filter(|&i| doc.els[i].end <= paragraph.start);
    let follows_paragraph = siblings.last().is_some_and(|i| doc.els[i].name == "p");
    let alone = visible(doc, paragraph.inner, paragraph.close).count() == 1;
    (plain && follows_paragraph && alone).then(|| {
        edits.drop(paragraph.start, paragraph.end);
        owner
    })
}

/// A field is stored as begin, instruction, separator, result, end. When the
/// cut falls inside the result, both halves keep the result as plain text.
/// `gone` is a paragraph that File 1 does not keep.
fn split_fields(
    doc: &Doc,
    body: usize,
    chain: &[usize],
    at: usize,
    gone: Option<usize>,
    one: &mut Edits,
    two: &mut Edits,
) -> bool {
    let mut unlinked = false;
    for &index in chain.iter().filter(|&&i| doc.els[i].name == "fldSimple") {
        one.drop(doc.els[index].start, doc.els[index].inner);
        two.drop(doc.els[index].close, doc.els[index].end);
        unlinked = true;
    }
    struct Field {
        pieces: Vec<usize>,
        in_result: bool,
        crosses: bool,
    }
    let mut open: Vec<Field> = Vec::new();
    for (index, el) in doc.els.iter().enumerate() {
        if el.start >= at
            && !open
                .iter()
                .any(|f| f.pieces.iter().any(|&i| doc.els[i].start < at))
        {
            break;
        }
        match (el.name, doc.attr(index, "fldCharType")) {
            ("fldChar", Some("begin")) => open.push(Field {
                pieces: vec![index],
                in_result: false,
                crosses: el.start < at,
            }),
            ("fldChar", Some("separate")) => {
                if let Some(field) = open.last_mut() {
                    field.pieces.push(index);
                    field.in_result = true;
                }
            }
            ("instrText", _) => {
                if let Some(field) = open.last_mut().filter(|f| !f.in_result) {
                    field.pieces.push(index);
                }
            }
            ("fldChar", Some("end")) => {
                let Some(field) = open.pop() else { continue };
                if !field.crosses || el.end <= at {
                    continue;
                }
                two.drop(el.start, el.end);
                let between_paragraphs = !chain.iter().any(|&i| doc.els[i].name == "p");
                let whole =
                    field.in_result && between_paragraphs && !any_visible(doc, at, el.start);
                let last = last_paragraph(doc, body, |e| {
                    e.end <= at && gone.is_none_or(|g| e.start != doc.els[g].start)
                });
                let last = last.filter(|_| whole);
                if let Some(paragraph) = last.map(|i| doc.els[i]) {
                    // Only the end mark is past the cut. File 1 keeps a live field.
                    let w = &doc.w;
                    one.insert(
                        paragraph.close,
                        format!("<{w}r><{w}fldChar {w}fldCharType=\"end\"/></{w}r>"),
                    );
                    continue;
                }
                for &piece in &field.pieces {
                    let piece = doc.els[piece];
                    let edits = if piece.start < at {
                        &mut *one
                    } else {
                        &mut *two
                    };
                    edits.drop(piece.start, piece.end);
                }
                unlinked = true;
            }
            _ => {}
        }
    }
    unlinked
}

/// Bookmarks and similar ranges that cross the cut are closed in File 1 and
/// opened again in File 2. Returns the tags for both sides.
fn split_ranges(doc: &Doc, at: usize, one: &mut Edits) -> (String, String) {
    let mut open: Vec<(&str, Option<&str>, usize)> = Vec::new();
    for (index, el) in doc
        .els
        .iter()
        .enumerate()
        .take_while(|(_, el)| el.start < at)
    {
        if let Some(kind) = range_kind(el.name, "Start") {
            if !doc.attr(index, "name").is_some_and(|n| n.starts_with(MARK)) {
                open.push((kind, doc.attr(index, "id"), index));
            }
        } else if let Some(kind) = range_kind(el.name, "End") {
            let id = doc.attr(index, "id");
            open.retain(|&(k, i, _)| (k, i) != (kind, id));
        }
    }
    let behind = doc.els.partition_point(|el| el.start < at);
    let ends_later: HashSet<(&str, Option<&str>)> = (behind..doc.els.len())
        .filter_map(|i| Some((range_kind(doc.els[i].name, "End")?, doc.attr(i, "id"))))
        .collect();
    let (mut closed, mut reopened) = (String::new(), String::new());
    for (kind, id, index) in open {
        let el = doc.els[index];
        if !ends_later.contains(&(kind, id)) {
            continue;
        }
        reopened += &doc.src[el.start..el.inner];
        if el.inner == el.end && !doc.src[..el.inner].ends_with("/>") {
            reopened += &format!("</{}>", el.qname);
        }
        if kind == "commentRange" {
            one.drop(el.start, el.end); // the comment itself is anchored at its end
        } else {
            let w = &doc.w;
            closed += &format!("<{w}{kind}End {w}id=\"{}\"/>", id.unwrap_or_default());
        }
    }
    (closed, reopened)
}

fn range_kind<'n>(name: &'n str, suffix: &str) -> Option<&'n str> {
    let kind = name.strip_suffix(suffix)?;
    (matches!(kind, "bookmark" | "perm") || kind.ends_with("Range")).then_some(kind)
}

/// Headers and footers a section does not define come from the section before
/// it. File 2 loses the earlier sections, so its first one gets its own copy.
fn inherit_headers(doc: &Doc, all: &[usize], order: usize, continues: bool, edits: &mut Edits) {
    let section = all[order];
    let has = |s: usize, name: &str, kind: &str| {
        doc.children(s)
            .find(|&i| doc.els[i].name == name && doc.attr(i, "type").unwrap_or("default") == kind)
    };
    let mut missing = String::new();
    for name in ["headerReference", "footerReference"] {
        for kind in ["default", "first", "even"] {
            if has(section, name, kind).is_none()
                && let Some(found) = all[..order].iter().rev().find_map(|&s| has(s, name, kind))
            {
                missing += &doc.src[doc.els[found].start..doc.els[found].end];
            }
        }
    }
    let el = doc.els[section];
    if !missing.is_empty() {
        if el.inner == el.end {
            let tag = doc.src[el.start..el.inner]
                .trim_end_matches("/>")
                .to_string();
            edits.drop(el.start, el.end);
            edits.insert(el.start, format!("{tag}>{missing}</{}>", el.qname));
        } else {
            edits.insert(el.inner, missing);
        }
    }
    // The first page of File 2 is not the first page of its section.
    if continues && is_on(doc, section, "titlePg") {
        let title = doc.els[doc.child(section, "titlePg").unwrap()];
        edits.drop(title.start, title.end);
    }
}

fn heading_rows(doc: &Doc, table: usize) -> Vec<usize> {
    doc.children(table)
        .filter(|&i| doc.els[i].name == "tr")
        .take_while(|&i| {
            doc.child(i, "trPr")
                .is_some_and(|p| is_on(doc, p, "tblHeader"))
        })
        .collect()
}

fn ends_with_table(doc: &Doc, body: usize, chain: &[usize], at: usize) -> bool {
    if chain.iter().any(|&i| doc.els[i].name == "p") {
        return false;
    }
    if chain.iter().any(|&i| doc.els[i].name == "tbl") {
        return true;
    }
    let mut parent = chain.last().copied().unwrap_or(body);
    loop {
        let block = |&i: &usize| {
            matches!(
                doc.els[i].name,
                "p" | "tbl" | "sdt" | "sdtContent" | "customXml"
            )
        };
        match doc
            .children(parent)
            .filter(|&i| doc.els[i].end <= at)
            .filter(block)
            .last()
        {
            Some(i) if doc.els[i].name == "tbl" => return true,
            Some(i) if doc.els[i].name != "p" => parent = i,
            _ => return false,
        }
    }
}

/// All text inside a range, including text boxes and deleted text.
fn text_of(doc: &Doc, from: usize, to: usize) -> String {
    let first = doc.els.partition_point(|el| el.start < from);
    let inside = doc.els[first..].iter().take_while(|el| el.start < to);
    inside
        .filter(|el| matches!(el.name, "t" | "delText" | "m:t"))
        .map(|el| &doc.src[el.inner..el.close])
        .collect()
}

/// The promise of this program, checked on every split: both files are sound
/// XML, and together they hold exactly the text of the original.
fn verify(part: &str, expected: &str) -> Result<()> {
    let failed = |why: &str| Error::new("err.cut_failed").detail(why);
    let doc = xml::Doc::parse(part).map_err(|e| failed(&e.to_string()))?;
    if text_of(&doc, 0, part.len()) != expected {
        return Err(failed("text differs from the original"));
    }
    Ok(())
}
