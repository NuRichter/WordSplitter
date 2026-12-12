//! Finding page starts without Microsoft Word.

mod common;

use common::*;
use serde_json::json;
use wordsplitter_core::{Docx, sample};

const BREAK: &str = r#"<w:p><w:r><w:br w:type="page"/></w:r></w:p>"#;

#[test]
fn one_break_counts_once() {
    // Word adds its own mark behind every explicit break.
    assert_eq!(pages_of(&[&p("1"), BREAK, &next("2"), SECTION].concat()), 2);
    assert_eq!(pages_of(&[&p("1"), BREAK, &p("2"), SECTION].concat()), 2);
    let before = |mark: &str| {
        format!("<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r>{mark}<w:t>2</w:t></w:r></w:p>")
    };
    assert_eq!(pages_of(&[&p("1"), &before(""), SECTION].concat()), 2);
    assert_eq!(
        pages_of(&[&p("1"), &before("<w:lastRenderedPageBreak/>"), SECTION].concat()),
        2
    );
    // On the very first paragraph it has nothing to break.
    assert_eq!(
        pages_of(&[&before(""), BREAK, &p("2"), SECTION].concat()),
        2
    );
}

#[test]
fn empty_pages_count() {
    assert_eq!(
        pages_of(&[&p("1"), BREAK, BREAK, &p("3"), SECTION].concat()),
        3
    );
}

#[test]
fn sections() {
    let end = |kind: &str| format!(r#"<w:sectPr><w:type w:val="{kind}"/></w:sectPr>"#);
    let first = "<w:p><w:pPr><w:sectPr/></w:pPr></w:p>";
    assert_eq!(
        pages_of(&[&p("1"), first, &p("2"), &end("nextPage")].concat()),
        2
    );
    assert_eq!(
        pages_of(&[&p("1"), first, &next("2"), "<w:sectPr/>"].concat()),
        2
    );
    assert_eq!(
        pages_of(&[&p("1"), first, &p("1"), &end("continuous")].concat()),
        1
    );
    assert_eq!(
        pages_of(&[&p("1"), first, &next("2"), &end("continuous")].concat()),
        2
    );
}

#[test]
fn rows_that_run_over_a_page_end() {
    let cell = |marks: usize| {
        let lines = "<w:lastRenderedPageBreak/><w:t>y</w:t>".repeat(marks);
        format!("<w:tc><w:p><w:r><w:t>x</w:t>{lines}</w:r></w:p></w:tc>")
    };
    let table = |cells: &[usize]| {
        format!(
            "<w:tbl><w:tr>{}</w:tr></w:tbl>",
            cells.iter().map(|&n| cell(n)).collect::<String>()
        )
    };
    assert_eq!(
        pages_of(&[&p("1"), &table(&[1, 1]), &p("end"), SECTION].concat()),
        2
    );
    assert_eq!(
        pages_of(&[&p("1"), &table(&[0, 2, 1]), &p("end"), SECTION].concat()),
        3
    );
}

#[test]
fn deleted_text_is_not_on_a_page() {
    let deleted =
        r#"<w:p><w:del><w:r><w:br w:type="page"/><w:delText>x</w:delText></w:r></w:del></w:p>"#;
    assert_eq!(pages_of(&[&p("1"), deleted, &p("1"), SECTION].concat()), 1);
}

#[test]
fn trust_needs_marks_and_a_matching_count() {
    let trusted = |body: &str, pages| Docx::open(docx(body, pages, &[]), false).unwrap().trusted;
    let marked = [p("1"), next("2"), SECTION.into()].concat();
    assert!(trusted(&marked, 2));
    assert!(!trusted(&marked, 5));
    assert!(!trusted(&[&p("1"), BREAK, &p("2"), SECTION].concat(), 2));
}

#[test]
fn a_file_without_any_position_is_refused() {
    let error = |body: &str, pages| {
        Docx::open(docx(body, pages, &[]), false)
            .err()
            .map(|e| e.key)
    };
    assert_eq!(error(&(p("text") + SECTION), 4), Some("err.no_pages"));
    assert_eq!(error(&(p("text") + SECTION), 1), None);
    assert_eq!(
        error(&(p(&"long ".repeat(20_000)) + SECTION), 1),
        Some("err.no_pages")
    );
}

#[test]
fn the_first_words_help_to_recognise_a_page() {
    let body = [
        p("1"),
        next("Bab 2 &amp;"),
        p(&"kata ".repeat(40)),
        SECTION.into(),
    ]
    .concat();
    let info = Docx::open(docx(&body, 2, &[]), false).unwrap().describe();
    let words = info["starts"][0].as_str().unwrap();
    assert!(
        words.starts_with("Bab 2 & kata kata")
            && words.ends_with('…')
            && words.chars().count() <= 71,
        "{words}"
    );
}

#[test]
fn the_practice_document() {
    let texts = json!({
        "title": "T & T", "heading": "Page {n} of {total}", "body": "Body {n}", "file1": "one", "file2": "two",
        "font": "Yu Gothic", "lang": "ar", "rtl": true,
    });
    let mut document = Docx::open(sample::build(&texts), false).unwrap();
    assert_eq!((document.pages(), document.trusted), (sample::PAGES, true));
    let split = document.split(sample::LAST + 1).unwrap();
    for (file, word, other) in [(0, "one", "two"), (1, "two", "one")] {
        let file = &split.files[file];
        assert_eq!(text(&body(file)).matches(word).count(), 6);
        assert!(!text(&body(file)).contains(other));
        assert_eq!(Docx::open(file.clone(), false).unwrap().pages(), 6);
    }
}

/// The documents in `samples/`, made and measured with Microsoft Word.
#[test]
fn the_sample_files() {
    for (name, pages) in [
        ("01-dasar-12-halaman", 12),
        ("02-skripsi-section-toc-tabel", 19),
        ("03-lacak-perubahan", 8),
    ] {
        let path = format!("{}/../samples/{name}.docx", env!("CARGO_MANIFEST_DIR"));
        let original = std::fs::read(path).unwrap();
        let whole = text(&body(&original));
        let mut document = Docx::open(original, false).unwrap();
        assert_eq!(document.pages(), pages, "{name}");
        for page in 2..=pages {
            let files = document.split(page).unwrap().files;
            let halves = files.each_ref().map(|f| text(&body(f)));
            assert!(
                whole.starts_with(&halves[0]) && whole.ends_with(halves[1].get(60..).unwrap_or("")),
                "{name} {page}"
            );
        }
    }
}

/// Documents saved by Microsoft Word, with a bookmark `_ws_N` where Word itself
/// says that page N begins. Reading the file without Word must give the same.
#[test]
fn stored_positions_agree_with_word() {
    for (name, pages, trusted) in [
        // Rows that run over a page end repeat their marks in every cell.
        ("long-rows", 14, true),
        // Five pages begin with an empty line, which carries no mark at all.
        ("blank-lines", 19, false),
    ] {
        let path = format!("{}/tests/data/{name}.docx", env!("CARGO_MANIFEST_DIR"));
        let bytes = std::fs::read(path).unwrap();
        let word = Docx::open(bytes.clone(), true).unwrap().describe();
        let stored = Docx::open(bytes, false).unwrap().describe();
        assert_eq!(word["pages"], pages, "{name}");
        assert_eq!(stored["starts"], word["starts"], "{name}");
        assert_eq!(stored["trusted"], trusted, "{name}");
    }
}

#[test]
fn the_view_decides_whether_counts_are_believed() {
    let open = |body: &str, pages: usize, view: &str| {
        let settings = format!(r#"<w:settings {{ns}}><w:view w:val="{view}"/></w:settings>"#);
        let file = docx(body, pages, &[("settings.xml", "settings", &settings)]);
        Docx::open(file, false).map(|d| (d.pages(), d.trusted))
    };
    let two = [p("1"), next("2"), SECTION.into()].concat();
    assert_eq!(open(&two, 2, "print"), Ok((2, true)));
    assert_eq!(open(&two, 2, "outline"), Ok((2, false)));
    // Web Layout says "one page" about every document.
    assert_eq!(open(&p("1"), 1, "print"), Ok((1, false)));
    let error = open(&p("1"), 1, "web").unwrap_err();
    assert_eq!(error.key, "err.no_pages");
}
