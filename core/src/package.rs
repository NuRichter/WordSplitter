//! The .docx container: checks, page list, and writing both results.
//!
//! Only parts that change are written anew. Everything else is copied in its
//! compressed form, bit for bit. Content that only the other half used, such
//! as pictures, footnotes and comments, is left out.

use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::io::{Cursor, Read, Write};

use serde_json::{Value, json};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

use crate::error::{Error, Result};
use crate::xml::{Doc, Edits, unescape};
use crate::{cut, layout, pages};

const CONTENT_TYPES: &str = "[Content_Types].xml";
const ROOT_RELS: &str = "_rels/.rels";
/// Larger XML parts do not occur in real documents, only in attacks.
const MAX_PART: u64 = 1 << 30;

type Archive = ZipArchive<Cursor<Vec<u8>>>;

pub struct Docx {
    archive: Archive,
    main: String,
    xml: String,
    /// Where page 2, 3, … begin, moved to places that can be cut.
    starts: Vec<Start>,
    /// The page list agrees with what Word knew about this file.
    pub trusted: bool,
}

struct Start {
    at: usize,
    row_moved: bool,
    text: String,
}

pub struct Split {
    pub files: [Vec<u8>; 2],
    /// Locale keys of things the user should know.
    pub notes: Vec<&'static str>,
}

fn corrupt(why: impl std::fmt::Display) -> Error {
    Error::new("err.zip_corrupt").detail(why)
}

fn unwritable(why: impl std::fmt::Display) -> Error {
    Error::new("err.cut_failed").detail(format!("zip: {why}"))
}

/// Explains what is wrong with a file before anything else looks at it.
fn unpack(bytes: Vec<u8>) -> Result<Archive> {
    if bytes.is_empty() {
        return Err(Error::new("err.empty_file"));
    }
    if bytes.starts_with(b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1") {
        // An encrypted .docx, or an old .doc with a new name.
        return Err(Error::new("err.encrypted_or_legacy"));
    }
    if !bytes.starts_with(b"PK") {
        return Err(Error::new("err.not_zip"));
    }
    ZipArchive::new(Cursor::new(bytes)).map_err(corrupt)
}

fn read(archive: &mut Archive, name: &str) -> Result<Option<String>> {
    if archive.index_for_name(name).is_none() {
        return Ok(None);
    }
    let entry = archive.by_name(name).map_err(corrupt)?;
    let mut data = Vec::new();
    entry
        .take(MAX_PART)
        .read_to_end(&mut data)
        .map_err(|e| corrupt(format!("{name}: {e}")))?;
    let text = String::from_utf8(data).map_err(|_| corrupt(format!("{name}: not UTF-8")))?;
    Ok(Some(
        text.strip_prefix('\u{feff}')
            .map(String::from)
            .unwrap_or(text),
    ))
}

/// A name without its namespace prefix.
fn local(name: &str) -> &str {
    name.rsplit(':').next().unwrap_or(name)
}

/// The view in which Word showed the document when it was saved last.
fn view_of(settings: &str) -> String {
    let Ok(doc) = Doc::parse(settings) else {
        return String::new();
    };
    let view = doc.child(0, "view").and_then(|v| doc.attr(v, "val"));
    view.unwrap_or_default().into()
}

impl Docx {
    /// Opens a document. `from_word` tells that Word itself has just marked
    /// the page starts, so nothing has to be inferred.
    pub fn open(bytes: Vec<u8>, from_word: bool) -> Result<Docx> {
        let mut archive = unpack(bytes)?;
        let missing = |entry: &str| Error::new("err.zip_missing").detail(entry);
        if archive.index_for_name(CONTENT_TYPES).is_none() {
            return Err(missing(CONTENT_TYPES));
        }
        let root = Relations::load(&mut archive, "")?;
        let main = root
            .target("/officeDocument")
            .unwrap_or_else(|| "word/document.xml".into());
        let xml = read(&mut archive, &main)?.ok_or_else(|| missing(&main))?;
        let mut related = |relations: &Relations, kind: &str| match relations.target(kind) {
            Some(name) => read(&mut archive, &name).map(Option::unwrap_or_default),
            None => Ok(String::new()),
        };
        let properties = related(&root, "/extended-properties")?;
        let relations = Relations::load(&mut archive, &main)?;
        let mut related = |relations: &Relations, kind: &str| match relations.target(kind) {
            Some(name) => read(&mut archive, &name).map(Option::unwrap_or_default),
            None => Ok(String::new()),
        };
        let settings = related(&relations, "/settings")?;
        let styles = related(&relations, "/styles")?;

        let doc = Doc::parse(&xml)?;
        let body = doc
            .child(0, "body")
            .filter(|_| doc.els[0].name == "document");
        let body = body.ok_or_else(|| missing("w:body"))?;
        let (found, trusted) = if from_word {
            (pages::marked(&doc), true)
        } else {
            let mut found = pages::stored(&doc, body, settings.contains("splitPgBreakAndParaMark"));
            let remembered = xml.contains("lastRenderedPageBreak");
            let counted = Doc::parse(&properties).ok().and_then(|list| {
                let pages = (0..list.els.len()).find(|&i| local(list.els[i].name) == "Pages");
                list.text(pages?).trim().parse::<usize>().ok()
            });
            // Word counts the pages of the view it shows. Web Layout has one
            // endless page, and Outline hides formatting that decides on length.
            let view = view_of(&settings);
            let counted = counted.filter(|_| view != "web");
            let agrees = counted == Some(found.len() + 1);
            if let Some(total) = counted {
                layout::complete(&doc, body, &styles, &mut found, total);
            }
            // Programs other than Word often claim "one page" for any text.
            if found.is_empty()
                && !(counted == Some(1) && layout::estimate(&doc, body, &styles) < 2.0)
            {
                return Err(Error::new("err.no_pages"));
            }
            let reliable = !matches!(view.as_str(), "outline" | "masterPages");
            (found, agrees && remembered && reliable)
        };
        let starts = found
            .into_iter()
            .map(|pages::Start { at, .. }| {
                let cut = cut::settle(&doc, body, at);
                Start {
                    at: cut,
                    row_moved: pages::any_visible(&doc, cut, at),
                    text: pages::snippet(&doc, cut),
                }
            })
            .collect();
        drop(doc);
        Ok(Docx {
            archive,
            main,
            xml,
            starts,
            trusted,
        })
    }

    pub fn pages(&self) -> usize {
        self.starts.len() + 1
    }

    /// A table has cells that are merged over several rows.
    pub fn has_merged_cells(&self) -> bool {
        self.xml.contains(":vMerge")
    }

    /// What the interface needs to know. `starts[0]` opens page 2.
    pub fn describe(&self) -> Value {
        let starts: Vec<&str> = self.starts.iter().map(|s| s.text.as_str()).collect();
        json!({ "pages": self.pages(), "trusted": self.trusted, "starts": starts })
    }

    /// `page` is the first page of File 2.
    pub fn split(&mut self, page: usize) -> Result<Split> {
        let start = page.checked_sub(2).and_then(|i| self.starts.get(i));
        let start = start.ok_or_else(|| Error::new("err.split_out_of_range"))?;
        let (at, row_moved, total) = (start.at, start.row_moved, self.pages());
        let doc = Doc::parse(&self.xml)?;
        let body = doc
            .child(0, "body")
            .expect("checked when the document was opened");
        let parts = cut::cut(&doc, body, at)?;
        let one = write(
            &mut self.archive,
            &self.main,
            &doc,
            &parts.one,
            page - 1,
            false,
        )?;
        let two = write(
            &mut self.archive,
            &self.main,
            &doc,
            &parts.two,
            total + 1 - page,
            true,
        )?;
        let mut notes = Vec::new();
        if row_moved {
            notes.push("warn.row_moved");
        }
        if parts.field_unlinked {
            notes.push("warn.fields_unlinked");
        }
        Ok(Split {
            files: [one, two],
            notes,
        })
    }
}

/// Builds one result: the original package with new text and without the
/// files that only the other result needs.
fn write(
    archive: &mut Archive,
    main: &str,
    old: &Doc,
    xml: &str,
    pages: usize,
    second: bool,
) -> Result<Vec<u8>> {
    let mut changed: BTreeMap<String, String> = BTreeMap::new();
    let before = reachable(archive, &changed)?;
    let new = Doc::parse(xml)?;
    let relations = Relations::load(archive, main)?;
    for (kind, reference, note) in [
        ("/footnotes", "footnoteReference", "footnote"),
        ("/endnotes", "endnoteReference", "endnote"),
        ("/comments", "commentReference", "comment"),
    ] {
        let Some(name) = relations.target(kind) else {
            continue;
        };
        let Some(text) = read(archive, &name)? else {
            continue;
        };
        let list = Doc::parse(&text)?;
        let used: HashSet<&str> = (0..new.els.len())
            .filter(|&i| new.els[i].name == reference)
            .filter_map(|i| new.attr(i, "id"))
            .collect();
        let mut edits = Edits::default();
        // Notes with a type are the separator lines every document shares.
        for i in (0..list.els.len())
            .filter(|&i| list.els[i].name == note && list.attr(i, "type").is_none())
        {
            if list.attr(i, "id").is_some_and(|id| !used.contains(id)) {
                edits.drop(list.els[i].start, list.els[i].end);
            }
        }
        let kept = edits.apply(&text, 0, text.len());
        if kept.len() != text.len() {
            drop_unused_relations(archive, &name, &list, &Doc::parse(&kept)?, &mut changed)?;
            changed.insert(name, kept);
        }
    }
    drop_unused_relations(archive, main, old, &new, &mut changed)?;
    changed.insert(main.to_string(), xml.to_string());
    refresh_properties(archive, pages, second, &mut changed)?;

    let after = reachable(archive, &changed)?;
    let gone: BTreeSet<&String> = before.difference(&after).collect();
    if let Some(types) = read(archive, CONTENT_TYPES)? {
        let list = Doc::parse(&types)?;
        let mut edits = Edits::default();
        for i in 1..list.els.len() {
            let part = list
                .attrs(i)
                .find(|(name, _)| *name == "PartName")
                .map(|(_, value)| value);
            if part.is_some_and(|p| gone.contains(&p.trim_start_matches('/').to_string())) {
                edits.drop(list.els[i].start, list.els[i].end);
            }
        }
        changed.insert(CONTENT_TYPES.into(), edits.apply(&types, 0, types.len()));
    }

    let mut out = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    for i in 0..archive.len() {
        let entry = archive.by_index_raw(i).map_err(corrupt)?;
        let name = entry.name().map_err(corrupt)?.to_string();
        if gone.contains(&name) {
            continue;
        }
        match changed.get(&name) {
            Some(text) => {
                out.start_file(name, options).map_err(unwritable)?;
                out.write_all(text.as_bytes()).map_err(unwritable)?;
            }
            None => out.raw_copy_file(entry).map_err(unwritable)?,
        }
    }
    Ok(out.finish().map_err(unwritable)?.into_inner())
}

/// Page count, word count, preview picture and signature describe the
/// original, not the half.
fn refresh_properties(
    archive: &mut Archive,
    pages: usize,
    second: bool,
    changed: &mut BTreeMap<String, String>,
) -> Result<()> {
    let root = Relations::load(archive, "")?;
    let stale = |r: &Relation| {
        r.kind.ends_with("/digital-signature/origin")
            || (second && r.kind.ends_with("/metadata/thumbnail"))
    };
    if root.list.iter().any(stale) {
        changed.insert(ROOT_RELS.into(), root.without(stale));
    }
    let Some(name) = root.target("/extended-properties") else {
        return Ok(());
    };
    let Some(text) = read(archive, &name)? else {
        return Ok(());
    };
    let list = Doc::parse(&text)?;
    let mut edits = Edits::default();
    for el in &list.els {
        match local(el.name) {
            "Pages" => {
                edits.drop(el.inner, el.close);
                edits.insert(el.inner, pages.to_string());
            }
            "Words" | "Characters" | "CharactersWithSpaces" | "Lines" | "Paragraphs" => {
                edits.drop(el.start, el.end)
            }
            _ => {}
        }
    }
    let text = edits.apply(&text, 0, text.len());
    changed.insert(name, text);
    Ok(())
}

struct Relation {
    id: String,
    kind: String,
    /// Part name inside the package, or `None` for an external address.
    part: Option<String>,
    span: (usize, usize),
}

/// The `.rels` file that belongs to one part. The package itself is part "".
struct Relations {
    text: String,
    list: Vec<Relation>,
}

impl Relations {
    fn file_of(part: &str) -> String {
        match part.rsplit_once('/') {
            Some((folder, name)) => format!("{folder}/_rels/{name}.rels"),
            None => format!("_rels/{part}.rels"),
        }
    }

    fn load(archive: &mut Archive, part: &str) -> Result<Self> {
        Self::parse(
            part,
            read(archive, &Self::file_of(part))?.unwrap_or_default(),
        )
    }

    fn parse(source: &str, text: String) -> Result<Self> {
        let mut list = Vec::new();
        if !text.is_empty() {
            let doc = Doc::parse(&text)?;
            for (i, el) in doc.els.iter().enumerate().skip(1) {
                let get = |name| {
                    doc.attrs(i)
                        .find(|(n, _)| *n == name)
                        .map(|(_, v)| unescape(v))
                        .unwrap_or_default()
                };
                let part =
                    (get("TargetMode") != "External").then(|| resolve(source, &get("Target")));
                list.push(Relation {
                    id: get("Id"),
                    kind: get("Type"),
                    part,
                    span: (el.start, el.end),
                });
            }
        }
        Ok(Relations { text, list })
    }

    /// Transitional and strict documents use different addresses for the same
    /// relationship type, so only the end is compared.
    fn target(&self, kind: &str) -> Option<String> {
        self.list
            .iter()
            .find(|r| r.kind.ends_with(kind))
            .and_then(|r| r.part.clone())
    }

    fn without(&self, test: impl Fn(&Relation) -> bool) -> String {
        let mut edits = Edits::default();
        for relation in self.list.iter().filter(|r| test(r)) {
            edits.drop(relation.span.0, relation.span.1);
        }
        edits.apply(&self.text, 0, self.text.len())
    }
}

fn resolve(source: &str, target: &str) -> String {
    let folder = source.rsplit_once('/').map_or("", |(folder, _)| folder);
    let path = if target.starts_with('/') {
        target.to_string()
    } else {
        format!("{folder}/{target}")
    };
    let mut parts: Vec<&str> = Vec::new();
    for piece in path.split('/') {
        match piece {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            _ => parts.push(piece),
        }
    }
    parts.join("/")
}

/// Removes relationships the old text used and the new text does not.
fn drop_unused_relations(
    archive: &mut Archive,
    part: &str,
    old: &Doc,
    new: &Doc,
    changed: &mut BTreeMap<String, String>,
) -> Result<()> {
    let relations = Relations::load(archive, part)?;
    let used = |doc: &Doc| -> HashSet<String> {
        let values = (0..doc.els.len()).flat_map(|i| doc.attrs(i));
        values
            .filter(|(name, _)| name.contains(':') && !name.starts_with(&doc.w))
            .map(|(_, v)| v.into())
            .collect()
    };
    let (before, after) = (used(old), used(new));
    let unused = |r: &Relation| before.contains(&r.id) && !after.contains(&r.id);
    if relations.list.iter().any(unused) {
        changed.insert(Relations::file_of(part), relations.without(unused));
    }
    Ok(())
}

/// Every file that can be reached from the package root.
fn reachable(
    archive: &mut Archive,
    changed: &BTreeMap<String, String>,
) -> Result<BTreeSet<String>> {
    let mut seen = BTreeSet::new();
    let mut queue = vec![String::new()];
    while let Some(part) = queue.pop() {
        let file = Relations::file_of(&part);
        let relations = match changed.get(&file) {
            Some(text) => Relations::parse(&part, text.clone())?,
            None => Relations::load(archive, &part)?,
        };
        seen.insert(file);
        for target in relations.list.into_iter().filter_map(|r| r.part) {
            if seen.insert(target.clone()) {
                queue.push(target);
            }
        }
    }
    Ok(seen)
}
