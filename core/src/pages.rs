//! Where does each page begin?
//!
//! A .docx stores a flow of text, not pages. Two sources answer the question:
//!
//! * Bookmarks `_ws_2`, `_ws_3`, … that Microsoft Word placed at the start of
//!   every page moments ago (desktop program on Windows, see `app/src/word.rs`).
//! * The `lastRenderedPageBreak` marks Word writes whenever it saves a file,
//!   combined with explicit page and section breaks. They need no Word at all,
//!   so this source works on every operating system.

use crate::xml::{Doc, unescape};

pub const MARK: &str = "_ws_";

/// The first byte of a page.
#[derive(Clone, Copy)]
pub struct Start {
    pub at: usize,
    /// A break began this page. Otherwise the page before it was full.
    pub forced: bool,
}

#[derive(PartialEq, Clone, Copy)]
pub enum Kind {
    /// A container whose children matter.
    Enter,
    /// Properties, deleted text and the like: skip with all descendants.
    Skip,
    /// Something the reader sees. Never looked into.
    Visible,
}

pub fn kind(doc: &Doc, index: usize) -> Kind {
    let el = &doc.els[index];
    match el.name {
        "p" | "r" | "tbl" | "tr" | "tc" | "hyperlink" | "ins" | "moveTo" | "smartTag" | "sdt"
        | "sdtContent" | "customXml" | "fldSimple" | "bdo" | "dir" => Kind::Enter,
        "pPr"
        | "rPr"
        | "tblPr"
        | "tblPrEx"
        | "tblGrid"
        | "trPr"
        | "tcPr"
        | "sdtPr"
        | "sdtEndPr"
        | "smartTagPr"
        | "customXmlPr"
        | "sectPr"
        | "del"
        | "moveFrom"
        | "delText"
        | "delInstrText"
        | "instrText"
        | "fldChar"
        | "lastRenderedPageBreak"
        | "proofErr"
        | "annotationRef"
        | "commentReference" => Kind::Skip,
        "t" if el.inner == el.close => Kind::Skip,
        name if name.ends_with("RangeStart") || name.ends_with("RangeEnd") => Kind::Skip,
        "bookmarkStart" | "bookmarkEnd" | "permStart" | "permEnd" => Kind::Skip,
        _ => Kind::Visible,
    }
}

/// Visible elements that lie completely inside `from..to`.
pub fn visible<'d>(doc: &'d Doc, from: usize, to: usize) -> impl Iterator<Item = usize> + 'd {
    let mut at = doc.els.partition_point(|el| el.start < from);
    std::iter::from_fn(move || {
        while at < doc.els.len() && doc.els[at].start < to {
            let index = at;
            match kind(doc, index) {
                Kind::Enter => at += 1,
                Kind::Skip => at = doc.els[index].next,
                Kind::Visible => {
                    at = doc.els[index].next;
                    if doc.els[index].end <= to {
                        return Some(index);
                    }
                }
            }
        }
        None
    })
}

pub fn any_visible(doc: &Doc, from: usize, to: usize) -> bool {
    visible(doc, from, to).next().is_some()
}

pub fn is_page_break(doc: &Doc, index: usize) -> bool {
    doc.els[index].name == "br" && doc.attr(index, "type") == Some("page")
}

/// An on/off property such as `<w:titlePg/>` or `<w:titlePg w:val="0"/>`.
pub fn is_on(doc: &Doc, parent: usize, name: &str) -> bool {
    doc.child(parent, name)
        .is_some_and(|i| !matches!(doc.attr(i, "val"), Some("0" | "false" | "off")))
}

/// A table cell that is merged with cells above or below it.
pub fn is_merged(doc: &Doc, cell: usize) -> bool {
    doc.child(cell, "tcPr")
        .is_some_and(|properties| doc.child(properties, "vMerge").is_some())
}

/// Every section, in order, as the index of its `sectPr`.
pub fn sections(doc: &Doc) -> Vec<usize> {
    (0..doc.els.len())
        .filter(|&i| {
            doc.els[i].name == "sectPr" && matches!(doc.els[doc.els[i].parent].name, "pPr" | "body")
        })
        .collect()
}

/// Page starts placed by Word itself. Entry 0 is the start of page 2.
pub fn marked(doc: &Doc) -> Vec<Start> {
    let mut found: Vec<(usize, usize)> = (0..doc.els.len())
        .filter(|&i| doc.els[i].name == "bookmarkStart")
        .filter_map(|i| {
            Some((
                doc.attr(i, "name")?.strip_prefix(MARK)?.parse().ok()?,
                doc.els[i].start,
            ))
        })
        .collect();
    found.sort_unstable();
    found
        .into_iter()
        .map(|(_, at)| Start { at, forced: false })
        .collect()
}

/// Page starts remembered inside the file. Entry 0 is the start of page 2.
pub fn stored(doc: &Doc, body: usize, splits_mark: bool) -> Vec<Start> {
    let mut walk = Walk {
        doc,
        sections: sections(doc),
        splits_mark,
        cell: None,
        resumed: false,
        state: State::default(),
    };
    walk.children(body);
    walk.state.starts
}

#[derive(Default, Clone)]
struct State {
    starts: Vec<Start>,
    /// The current page already shows something.
    visible: bool,
    /// The current page has at least one paragraph, even an empty one.
    touched: bool,
    /// The current page began with an explicit break.
    forced: bool,
    /// Entry of `starts` that was found at the top of the current row.
    row_start: Option<usize>,
}

/// Progress inside one table cell.
#[derive(Default, Clone, Copy)]
struct Cell {
    /// An earlier cell of this row has shown something.
    follows: bool,
    /// This cell has shown something.
    begun: bool,
    /// This cell reaches down over the rows below.
    merged: bool,
}

struct Walk<'d, 'a> {
    doc: &'d Doc<'a>,
    sections: Vec<usize>,
    splits_mark: bool,
    cell: Option<Cell>,
    /// The last visible thing stood in the part of a table row that runs over
    /// a page end. Word then writes a mark in front of the next cell, row or
    /// paragraph, although no page begins there.
    resumed: bool,
    state: State,
}

impl Walk<'_, '_> {
    fn children(&mut self, index: usize) {
        for child in self.doc.children(index).collect::<Vec<_>>() {
            self.element(child);
        }
    }

    fn element(&mut self, index: usize) {
        let el = self.doc.els[index];
        match el.name {
            "p" => self.paragraph(index),
            "tr" => self.row(index),
            "lastRenderedPageBreak" => self.remembered(el.start),
            _ => match kind(self.doc, index) {
                Kind::Enter => self.children(index),
                Kind::Skip => {}
                Kind::Visible if is_page_break(self.doc, index) && self.cell.is_none() => {
                    self.page_break(index)
                }
                Kind::Visible => {
                    self.state.visible = true;
                    self.state.touched = true;
                    self.resumed = false;
                    if let Some(cell) = &mut self.cell {
                        cell.begun = true;
                    }
                }
            },
        }
    }

    fn paragraph(&mut self, index: usize) {
        let el = self.doc.els[index];
        let properties = self.doc.child(index, "pPr");
        if let Some(properties) = properties
            && self.state.touched
            && self.cell.is_none()
            && is_on(self.doc, properties, "pageBreakBefore")
        {
            self.force(el.start);
        }
        self.children(index);
        if self.last() != Some(el.end) {
            self.state.touched = true;
        }
        let Some(section) = properties.and_then(|p| self.doc.child(p, "sectPr")) else {
            return;
        };
        // The type of a section break is stored in the section that follows it.
        let following = self.sections.iter().find(|&&s| s > section).copied();
        let kind = following
            .and_then(|s| self.doc.child(s, "type"))
            .and_then(|t| self.doc.attr(t, "val"));
        if !matches!(kind, Some("continuous" | "nextColumn")) {
            self.force(el.end);
        }
    }

    fn page_break(&mut self, index: usize) {
        let at = self.doc.els[index].end;
        let paragraph = self
            .doc
            .ancestors(index)
            .find(|&i| self.doc.els[i].name == "p");
        let after = paragraph.map(|p| self.doc.els[p]).filter(|p| {
            // Word keeps the paragraph mark on the old page, unless an old
            // compatibility option says otherwise.
            !self.splits_mark && !any_visible(self.doc, at, p.close)
        });
        self.force(after.map_or(at, |p| p.end));
    }

    /// Cells of a row lie side by side, so each one begins where the row
    /// begins. The row ends on the page of the cell that runs furthest.
    fn row(&mut self, index: usize) {
        let outer = self.cell;
        let mut top = self.state.clone();
        let mut longest = top.clone();
        let mut follows = false;
        let mut resumed = self.resumed;
        // A cell with a table inside that runs over a page end leaves such a
        // mark in front of the next row too, even when it is not the last cell.
        let mut nested_ran_over = false;
        for cell in self.doc.children(index).collect::<Vec<_>>() {
            self.state = top.clone();
            self.cell = Some(Cell {
                follows,
                begun: false,
                merged: is_merged(self.doc, cell),
            });
            self.resumed = resumed;
            let before = top.starts.len();
            self.element(cell);
            if self.cell.is_some_and(|cell| cell.begun) {
                if !follows
                    && self.state.starts.len() > before
                    && self.state.row_start == Some(before)
                {
                    // The row itself begins a new page, for all its cells.
                    top = State {
                        starts: self.state.starts[..=before].to_vec(),
                        ..State::default()
                    };
                }
                resumed = self.state.starts.len() > top.starts.len();
                nested_ran_over |= resumed && self.doc.child(cell, "tbl").is_some();
                follows = true;
            }
            if self.state.starts.len() > longest.starts.len() {
                longest = std::mem::take(&mut self.state);
            }
        }
        self.cell = outer.map(|cell| Cell {
            begun: cell.begun || follows,
            ..cell
        });
        self.resumed = resumed || nested_ran_over;
        self.state = State {
            visible: true,
            touched: true,
            row_start: None,
            ..longest
        };
    }

    fn last(&self) -> Option<usize> {
        self.state.starts.last().map(|start| start.at)
    }

    fn force(&mut self, at: usize) {
        if self.last() != Some(at) {
            self.state.starts.push(Start { at, forced: true });
        }
        self.state = State {
            starts: std::mem::take(&mut self.state.starts),
            forced: true,
            ..State::default()
        };
    }

    fn remembered(&mut self, at: usize) {
        let at_top = self.cell.is_none_or(|cell| !cell.begun);
        // The text of a merged cell runs on beside the rows below it. Where it
        // crosses a page end says nothing about the row it is stored in.
        if !at_top && self.cell.is_some_and(|cell| cell.merged) {
            return;
        }
        if at_top && (self.resumed || self.cell.is_some_and(|cell| cell.follows)) {
            return;
        }
        let known = self.state.forced || self.state.starts.is_empty();
        if self.state.visible || (!known && self.state.touched) {
            let mut starts = std::mem::take(&mut self.state.starts);
            let row_start = (at_top && self.cell.is_some()).then_some(starts.len());
            starts.push(Start { at, forced: false });
            self.state = State {
                starts,
                row_start: row_start.or(self.state.row_start),
                ..State::default()
            };
        }
    }
}

/// The first words found at a position, so people can recognise the page.
pub fn snippet(doc: &Doc, at: usize) -> String {
    const LIMIT: usize = 70;
    let mut out = String::new();
    let mut paragraph = usize::MAX;
    for index in visible(doc, at, usize::MAX) {
        let owner = doc
            .ancestors(index)
            .find(|&i| doc.els[i].name == "p")
            .unwrap_or(usize::MAX);
        if owner != paragraph || doc.els[index].name != "t" {
            paragraph = owner;
            out.push(' ');
        }
        if doc.els[index].name == "t" {
            out.push_str(&unescape(doc.text(index)));
        }
        if out.chars().count() > LIMIT * 2 {
            break;
        }
    }
    let words = out.split_whitespace().collect::<Vec<_>>().join(" ");
    if words.chars().count() <= LIMIT {
        return words;
    }
    words
        .chars()
        .take(LIMIT)
        .collect::<String>()
        .trim_end()
        .to_string()
        + "…"
}
