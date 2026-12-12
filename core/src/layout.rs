//! Finds page starts that Word did not write down.
//!
//! Word stores its marks inside text. A page that begins with an empty
//! paragraph has no text to carry one, so its mark is missing. The file still
//! tells how many pages Word counted. This module estimates how much room the
//! content takes, sees which stretches are too long for the pages they are said
//! to have, and places the missing starts at the empty paragraphs that fit best.
//! The result is an estimate, and the interface says so.

use std::collections::HashMap;

use crate::pages::{Kind, Start, any_visible, is_merged, kind, sections, visible};
use crate::xml::Doc;

/// Paragraph settings that decide about the height. `None` is inherited.
#[derive(Clone, Copy, Default)]
struct Format {
    /// Font size in half points.
    size: Option<f64>,
    before: Option<f64>,
    after: Option<f64>,
    line: Option<f64>,
    fixed: Option<bool>,
    left: Option<f64>,
    right: Option<f64>,
}

impl Format {
    fn read(doc: &Doc, paragraph: Option<usize>, run: Option<usize>) -> Self {
        let number = |parent: Option<usize>, name: &str, attribute: &str| {
            doc.attr(doc.child(parent?, name)?, attribute)?
                .parse::<f64>()
                .ok()
        };
        let rule = paragraph
            .and_then(|p| doc.child(p, "spacing"))
            .filter(|&s| doc.attr(s, "line").is_some());
        Format {
            size: number(run, "sz", "val"),
            before: number(paragraph, "spacing", "before"),
            after: number(paragraph, "spacing", "after"),
            line: number(paragraph, "spacing", "line"),
            fixed: rule.map(|s| matches!(doc.attr(s, "lineRule"), Some("exact" | "atLeast"))),
            left: number(paragraph, "ind", "left").or(number(paragraph, "ind", "start")),
            right: number(paragraph, "ind", "right").or(number(paragraph, "ind", "end")),
        }
    }

    fn or(self, base: Self) -> Self {
        Format {
            size: self.size.or(base.size),
            before: self.before.or(base.before),
            after: self.after.or(base.after),
            line: self.line.or(base.line),
            fixed: self.fixed.or(base.fixed),
            left: self.left.or(base.left),
            right: self.right.or(base.right),
        }
    }
}

/// Paragraph styles with everything they inherit.
#[derive(Default)]
struct Styles {
    all: HashMap<String, Format>,
    normal: Format,
}

impl Styles {
    fn read(text: &str) -> Self {
        let Ok(doc) = Doc::parse(text) else {
            return Styles::default();
        };
        let inner = |parent: Option<usize>, name: &str| doc.child(parent?, name);
        let defaults = doc.child(0, "docDefaults");
        let paragraph = inner(inner(defaults, "pPrDefault"), "pPr");
        let defaults = Format::read(&doc, paragraph, inner(inner(defaults, "rPrDefault"), "rPr"));
        let own: HashMap<&str, (usize, Option<&str>)> = doc
            .children(0)
            .filter(|&i| doc.els[i].name == "style" && doc.attr(i, "type") == Some("paragraph"))
            .filter_map(|i| {
                Some((
                    doc.attr(i, "styleId")?,
                    (i, doc.child(i, "basedOn").and_then(|b| doc.attr(b, "val"))),
                ))
            })
            .collect();
        let mut styles = Styles {
            normal: defaults,
            ..Styles::default()
        };
        for &id in own.keys() {
            let (mut format, mut next) = (Format::default(), Some(id));
            // Broken files may contain a circle of styles.
            for _ in 0..20 {
                let Some(&(style, base)) = next.and_then(|id| own.get(id)) else {
                    break;
                };
                format = format.or(Format::read(
                    &doc,
                    doc.child(style, "pPr"),
                    doc.child(style, "rPr"),
                ));
                next = base;
            }
            let format = format.or(defaults);
            if matches!(doc.attr(own[id].0, "default"), Some("1" | "true")) {
                styles.normal = format;
            }
            styles.all.insert(id.to_string(), format);
        }
        styles
    }
}

/// A paragraph or table row of the text flow.
struct Block {
    start: usize,
    end: usize,
    /// Room above this block, in pages.
    above: f64,
    height: f64,
    /// A page that begins here has no mark.
    silent: bool,
}

/// Text area of a section in twips.
#[derive(Clone, Copy)]
struct Area {
    width: f64,
    height: f64,
    columns: f64,
}

struct Ruler<'d, 'a> {
    doc: &'d Doc<'a>,
    styles: Styles,
    blocks: Vec<Block>,
}

impl<'d, 'a> Ruler<'d, 'a> {
    fn new(doc: &'d Doc<'a>, body: usize, styles: &str) -> Self {
        let mut ruler = Ruler {
            doc,
            styles: Styles::read(styles),
            blocks: Vec::new(),
        };
        ruler.measure(body);
        ruler
    }

    fn area(&self, section: Option<usize>) -> Area {
        let number = |name: &str, attribute: &str, default: f64| {
            let value = section
                .and_then(|s| self.doc.child(s, name))
                .and_then(|i| self.doc.attr(i, attribute));
            value.and_then(|v| v.parse().ok()).unwrap_or(default)
        };
        let columns = number("cols", "num", 1.0).clamp(1.0, 12.0);
        let width = number("pgSz", "w", 11906.0)
            - number("pgMar", "left", 1440.0)
            - number("pgMar", "right", 1440.0);
        let height = number("pgSz", "h", 16838.0)
            - number("pgMar", "top", 1440.0).abs()
            - number("pgMar", "bottom", 1440.0).abs();
        Area {
            width: (width / columns).max(1000.0),
            height: height.max(1000.0),
            columns,
        }
    }

    fn measure(&mut self, body: usize) {
        let sections = sections(self.doc);
        let mut queue: Vec<usize> = self.doc.children(body).collect();
        queue.reverse();
        let mut above = 0.0;
        while let Some(index) = queue.pop() {
            let el = self.doc.els[index];
            let silent = match el.name {
                "p" => !any_visible(self.doc, el.inner, el.close),
                "tr" => {
                    let first = (index..el.next)
                        .find(|&i| self.doc.els[i].name == "p")
                        .map(|p| self.doc.els[p]);
                    first.is_some_and(|p| !any_visible(self.doc, p.inner, p.close))
                }
                _ => {
                    if kind(self.doc, index) == Kind::Enter {
                        queue.extend(
                            self.doc
                                .children(index)
                                .collect::<Vec<_>>()
                                .into_iter()
                                .rev(),
                        );
                    }
                    continue;
                }
            };
            let area = self.area(
                sections
                    .iter()
                    .copied()
                    .find(|&s| self.doc.els[s].end > el.start),
            );
            let height = self.height(index, area.width) / area.height / area.columns;
            self.blocks.push(Block {
                start: el.start,
                end: el.end,
                above,
                height,
                silent,
            });
            above += height;
        }
    }

    /// Height of a paragraph, row or cell in twips.
    fn height(&self, index: usize, width: f64) -> f64 {
        let doc = self.doc;
        let children = |name: &'static str| {
            doc.children(index)
                .filter(move |&i| doc.els[i].name == name)
        };
        match doc.els[index].name {
            "p" => self.paragraph(index, width),
            "tr" => {
                let share = width / children("tc").count().max(1) as f64;
                let given = |cell: usize| {
                    let given = doc.child(doc.child(cell, "tcPr")?, "tcW")?;
                    let given = Some(given).filter(|&w| doc.attr(w, "type") == Some("dxa"))?;
                    doc.attr(given, "w")?.parse().ok()
                };
                let height = |cell| self.height(cell, given(cell).unwrap_or(share) - 216.0);
                // A merged cell has room in the rows below as well.
                children("tc")
                    .filter(|&cell| !is_merged(doc, cell))
                    .map(height)
                    .fold(240.0, f64::max)
            }
            _ => doc
                .children(index)
                .filter(|&i| kind(doc, i) == Kind::Enter)
                .map(|i| self.height(i, width))
                .sum(),
        }
    }

    fn paragraph(&self, index: usize, width: f64) -> f64 {
        let doc = self.doc;
        let el = doc.els[index];
        let properties = doc.child(index, "pPr");
        let style = properties
            .and_then(|p| doc.child(p, "pStyle"))
            .and_then(|s| doc.attr(s, "val"));
        let style = style
            .and_then(|id| self.styles.all.get(id))
            .copied()
            .unwrap_or(self.styles.normal);
        let run = (index..el.next)
            .find(|&i| doc.els[i].name == "r")
            .and_then(|r| doc.child(r, "rPr"));
        let mark = properties.and_then(|p| doc.child(p, "rPr"));
        let format = Format::read(doc, properties, run.or(mark)).or(style);

        let size = format.size.unwrap_or(20.0) * 10.0; // in twips
        let single = size * 1.2;
        let line = match (format.line, format.fixed) {
            (Some(line), Some(true)) => line,
            (line, _) => single * line.unwrap_or(240.0) / 240.0,
        };
        let width = (width - format.left.unwrap_or(0.0) - format.right.unwrap_or(0.0)).max(size);
        // Half a font size is the average width of a letter. Scripts of East
        // Asia fill the full square.
        let (mut lines, mut letters, mut pictures) = (1.0, 0.0, 0.0);
        for item in visible(doc, el.inner, el.close) {
            match doc.els[item].name {
                "t" => {
                    letters += doc
                        .text(item)
                        .chars()
                        .map(|c| if c as u32 >= 0x2E80 { 2.0 } else { 1.0 })
                        .sum::<f64>()
                }
                "br" | "cr" => {
                    lines += (letters * size / 2.0 / width).max(0.01).ceil();
                    letters = 0.0;
                }
                "drawing" => {
                    let inline = doc
                        .child(item, "wp:inline")
                        .and_then(|i| doc.child(i, "wp:extent"));
                    let height = inline.and_then(|i| doc.attrs(i).find(|(name, _)| *name == "cy"));
                    pictures += height
                        .and_then(|(_, v)| v.parse::<f64>().ok())
                        .unwrap_or(0.0)
                        / 635.0;
                }
                _ => letters += 1.0,
            }
        }
        lines += (letters * size / 2.0 / width).max(0.01).ceil() - 1.0;
        lines * line + pictures + format.before.unwrap_or(0.0) + format.after.unwrap_or(0.0)
    }

    /// How much room lies above a byte position, in pages.
    fn above(&self, at: usize) -> f64 {
        let next = self.blocks.partition_point(|b| b.start <= at);
        let Some(block) = next.checked_sub(1).map(|i| &self.blocks[i]) else {
            return 0.0;
        };
        let inside = (at.min(block.end) - block.start) as f64 / (block.end - block.start) as f64;
        block.above + block.height * inside
    }
}

/// Roughly how many pages the content fills. The real number lies between half
/// and twice this value.
pub fn estimate(doc: &Doc, body: usize, styles: &str) -> f64 {
    let ruler = Ruler::new(doc, body, styles);
    ruler.blocks.last().map_or(0.0, |b| b.above + b.height)
}

/// Adds the starts that are missing until the document has `total` pages.
/// Leaves the list alone when no plausible solution exists.
pub fn complete(doc: &Doc, body: usize, styles: &str, starts: &mut Vec<Start>, total: usize) {
    if starts.len() + 1 >= total {
        return;
    }
    let ruler = Ruler::new(doc, body, styles);
    let Some(end) = ruler.blocks.last().map(|b| b.above + b.height) else {
        return;
    };

    // Stretches between two known starts, with the silent places inside.
    struct Stretch {
        from: f64,
        height: f64,
        /// Ends because the page was full, not because of a break.
        full: bool,
        silent: Vec<(usize, f64)>,
    }
    let edges: Vec<usize> = std::iter::once(0)
        .chain(starts.iter().map(|s| s.at))
        .chain([usize::MAX])
        .collect();
    let stretches: Vec<Stretch> = (0..edges.len() - 1)
        .map(|i| {
            let (from, to) = (
                ruler.above(edges[i]),
                if edges[i + 1] == usize::MAX {
                    end
                } else {
                    ruler.above(edges[i + 1])
                },
            );
            let inside = ruler
                .blocks
                .iter()
                .filter(|b| b.silent && b.start > edges[i] && b.start < edges[i + 1]);
            Stretch {
                from,
                height: to - from,
                full: starts.get(i).is_some_and(|next| !next.forced),
                silent: inside.map(|b| (b.start, b.above)).collect(),
            }
        })
        .collect();
    let pages_of = |stretch: &Stretch, page: f64| {
        let pages = stretch.height / page;
        let pages = if stretch.full {
            pages.round()
        } else {
            (pages - 0.08).ceil()
        };
        (pages.max(1.0) as usize).min(stretch.silent.len() + 1)
    };
    // The real height of a page is the one that explains the page count.
    let fits = |page: &f64| stretches.iter().map(|s| pages_of(s, *page)).sum::<usize>() == total;
    let candidates: Vec<f64> = (50..200)
        .map(|i| f64::from(i) / 100.0)
        .filter(fits)
        .collect();
    let Some(&page) = candidates.get(candidates.len() / 2) else {
        return;
    };
    for stretch in &stretches {
        let pages = pages_of(stretch, page);
        let step = if stretch.full {
            stretch.height / pages as f64
        } else {
            page
        };
        let mut free = stretch.silent.as_slice();
        for number in 1..pages {
            let target = stretch.from + step * number as f64;
            let usable = free.len() - (pages - 1 - number);
            let best = (0..usable).min_by(|&a, &b| {
                (free[a].1 - target)
                    .abs()
                    .total_cmp(&(free[b].1 - target).abs())
            });
            let best = best.expect("a stretch has at least as many silent places as missing pages");
            starts.push(Start {
                at: free[best].0,
                forced: false,
            });
            free = &free[best + 1..];
        }
    }
    starts.sort_by_key(|s| s.at);
}
