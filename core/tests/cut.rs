//! What happens to each kind of content at the cut.

mod common;

use common::*;
use wordsplitter_core::Docx;

#[test]
fn between_paragraphs() {
    let source = [p("one"), next("two"), p("three"), SECTION.into()].concat();
    let (one, two, notes) = split(&source, 2);
    assert_eq!(one, p("one") + SECTION);
    assert_eq!(two, [next("two"), p("three"), SECTION.into()].concat());
    assert!(notes.is_empty());
}

#[test]
fn inside_a_paragraph() {
    let source = format!(
        r#"<w:p w:id="7"><w:pPr><w:jc w:val="both"/></w:pPr><w:hyperlink w:anchor="x"><w:r><w:rPr><w:b/></w:rPr><w:t>A &amp; </w:t><w:lastRenderedPageBreak/><w:t>B</w:t></w:r></w:hyperlink></w:p>{SECTION}"#
    );
    let (one, two, _) = split(&source, 2);
    let open = r#"<w:p w:id="7"><w:pPr><w:jc w:val="both"/></w:pPr><w:hyperlink w:anchor="x"><w:r><w:rPr><w:b/></w:rPr>"#;
    let close = "</w:r></w:hyperlink></w:p>";
    assert_eq!(one, format!("{open}<w:t>A &amp; </w:t>{close}{SECTION}"));
    assert_eq!(
        two,
        format!("{open}<w:lastRenderedPageBreak/><w:t>B</w:t>{close}{SECTION}")
    );
}

#[test]
fn a_page_break_leaves_no_blank_page() {
    let page_break = r#"<w:p><w:r><w:br w:type="page"/></w:r></w:p>"#;
    let (one, two, _) = split(&[&p("one"), page_break, &p("two"), SECTION].concat(), 2);
    assert_eq!((one, two), (p("one") + SECTION, p("two") + SECTION));
    // A break at the end of a paragraph with text.
    let first = r#"<w:p><w:r><w:t>one</w:t><w:br w:type="page"/></w:r></w:p>"#;
    let (one, two, _) = split(&[first, &p("two"), SECTION].concat(), 2);
    assert_eq!((one, two), (p("one") + SECTION, p("two") + SECTION));
    // A column break at the end has the same effect.
    let column = r#"<w:p><w:r><w:t>one</w:t><w:br w:type="column"/></w:r></w:p>"#;
    let (one, _, _) = split(&[column, &next("two"), SECTION].concat(), 2);
    assert_eq!(one, p("one") + SECTION);
    // A break between a table and the cut keeps its paragraph.
    let table = "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
    let (one, _, _) = split(&[table, page_break, &p("two"), SECTION].concat(), 2);
    assert_eq!(one, format!("{table}<w:p><w:r></w:r></w:p>{SECTION}"));
}

fn row(properties: &str, text: &str, mark: bool) -> String {
    let content = if mark { next(text) } else { p(text) };
    format!(
        "<w:tr>{properties}<w:tc>{content}</w:tc><w:tc>{}</w:tc></w:tr>",
        p("-")
    )
}

#[test]
fn a_table_repeats_its_heading_rows() {
    let heading = row("<w:trPr><w:tblHeader/></w:trPr>", "Head", false);
    let start = "<w:tbl><w:tblPr/><w:tblGrid/>";
    let source = [
        start,
        &heading,
        &row("", "a", false),
        &row("", "b", true),
        "</w:tbl>",
        &p("end"),
        SECTION,
    ]
    .concat();
    let (one, two, notes) = split(&source, 2);
    assert!(
        one.starts_with(&[start, &heading, &row("", "a", false), "</w:tbl><w:p>"].concat()),
        "{one}"
    );
    assert_eq!(
        two,
        [
            start,
            &heading,
            &row("", "b", true),
            "</w:tbl>",
            &p("end"),
            SECTION
        ]
        .concat()
    );
    assert!(notes.is_empty());
}

#[test]
fn a_row_is_never_torn() {
    let torn = "<w:tr><w:tc><w:p><w:r><w:t>upper</w:t><w:lastRenderedPageBreak/><w:t>lower</w:t></w:r></w:p></w:tc></w:tr>";
    let source = [
        "<w:tbl>",
        &row("", "a", false),
        torn,
        "</w:tbl>",
        &p("end"),
        SECTION,
    ]
    .concat();
    let (one, two, notes) = split(&source, 2);
    assert_eq!(text(&one), "a-");
    assert_eq!(text(&two), "upperlowerend");
    assert_eq!(notes, ["warn.row_moved"]);
}

#[test]
fn ranges_are_closed_and_reopened() {
    let source = format!(
        r#"<w:bookmarkStart w:id="1" w:name="whole"/>{}<w:bookmarkStart w:id="2" w:name="short"/><w:bookmarkEnd w:id="2"/>{}<w:bookmarkEnd w:id="1"/>{SECTION}"#,
        p("one"),
        next("two"),
    );
    let (one, two, _) = split(&source, 2);
    assert_eq!(one.matches("<w:bookmarkEnd").count(), 2, "{one}");
    assert!(
        one.contains(r#"<w:bookmarkEnd w:id="1"/><w:sectPr>"#),
        "{one}"
    );
    assert!(
        two.starts_with(r#"<w:bookmarkStart w:id="1" w:name="whole"/><w:p>"#),
        "{two}"
    );
    assert_eq!(two.matches("short").count(), 0);
}

#[test]
fn marks_from_word_decide_and_disappear() {
    let source = format!(
        r#"{}<w:p><w:bookmarkStart w:id="5" w:name="_ws_2"/><w:bookmarkEnd w:id="5"/><w:r><w:t>two</w:t></w:r></w:p>{}{SECTION}"#,
        p("one"),
        next("three"),
    );
    let mut document = Docx::open(docx(&source, 9, &[]), true).unwrap();
    assert_eq!((document.pages(), document.trusted), (2, true));
    assert_eq!(document.describe()["starts"][0], "two three");
    let split = document.split(2).unwrap();
    assert_eq!(body(&split.files[0]), p("one") + SECTION);
    assert_eq!(
        body(&split.files[1]),
        [p("two"), next("three"), SECTION.into()].concat()
    );
}

fn field(kind: &str) -> String {
    format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#)
}

#[test]
fn a_field_across_the_cut_becomes_text() {
    let begin =
        field("begin") + r"<w:r><w:instrText>TOC \o</w:instrText></w:r>" + &field("separate");
    let source = [
        format!("<w:p>{begin}<w:r><w:t>first</w:t></w:r></w:p>"),
        next("second"),
        format!("<w:p>{}</w:p>", field("end")),
        SECTION.into(),
    ]
    .concat();
    let (one, two, notes) = split(&source, 2);
    assert_eq!(notes, ["warn.fields_unlinked"]);
    for half in [&one, &two] {
        assert!(
            !half.contains("fldChar") && !half.contains("instrText"),
            "{half}"
        );
    }
    assert_eq!((text(&one), text(&two)), ("first".into(), "second".into()));
}

#[test]
fn a_field_that_only_ends_behind_the_cut_stays_alive() {
    let begin =
        field("begin") + r"<w:r><w:instrText>TOC \o</w:instrText></w:r>" + &field("separate");
    let source = [
        format!("<w:p>{begin}<w:r><w:t>entry</w:t></w:r></w:p>"),
        format!(
            "<w:p>{}<w:r><w:lastRenderedPageBreak/><w:t>text</w:t></w:r></w:p>",
            field("end")
        ),
        SECTION.into(),
    ]
    .concat();
    let (one, two, notes) = split(&source, 2);
    assert!(notes.is_empty());
    assert!(
        one.contains("instrText") && one.contains(r#"w:fldCharType="end""#),
        "{one}"
    );
    assert!(!two.contains("fldChar"), "{two}");
}

fn section(kind: &str, inner: &str) -> String {
    format!(r#"<w:sectPr>{inner}<w:type w:val="{kind}"/></w:sectPr>"#)
}

#[test]
fn each_half_gets_its_own_section() {
    let landscape = r#"<w:pgSz w:orient="landscape"/>"#;
    let first = format!(
        "<w:p><w:pPr>{}</w:pPr><w:r><w:t>one</w:t></w:r></w:p>",
        section("nextPage", landscape)
    );
    let source = [first, p("two"), next("three"), section("nextPage", "")].concat();
    let mut document = Docx::open(docx(&source, 3, &[]), false).unwrap();
    assert_eq!(document.pages(), 3);
    let split = document.split(2).unwrap();
    let (one, two) = (body(&split.files[0]), body(&split.files[1]));
    assert!(
        one.ends_with(&section("nextPage", landscape)) && one.matches("sectPr").count() == 2,
        "{one}"
    );
    assert!(!two.contains("landscape"), "{two}");
    let split = document.split(3).unwrap();
    assert_eq!(
        body(&split.files[1]),
        next("three") + &section("nextPage", "")
    );
}

#[test]
fn headers_follow_the_text() {
    let reference =
        |kind: &str, id: usize| format!(r#"<w:headerReference w:type="{kind}" r:id="rId{id}"/>"#);
    let first = reference("default", 0) + &reference("first", 1) + "<w:titlePg/>";
    let source = [
        format!(
            "<w:p><w:pPr>{}</w:pPr><w:r><w:t>one</w:t></w:r></w:p>",
            section("nextPage", &first)
        ),
        p("two"),
        next("three"),
        format!("<w:sectPr>{}<w:titlePg/></w:sectPr>", reference("first", 2)),
    ]
    .concat();
    let header = "<w:hdr {ns}><w:p/></w:hdr>";
    let extra = [
        ("header1.xml", "header", header),
        ("header2.xml", "header", header),
        ("header3.xml", "header", header),
    ];
    let mut document = Docx::open(docx(&source, 3, &extra), false).unwrap();
    // Page 3 continues the second section: the header of the first section is
    // inherited, and the special first page has already been used.
    let split = document.split(3).unwrap();
    let two = body(&split.files[1]);
    assert!(
        two.contains(&reference("default", 0)) && two.contains(&reference("first", 2)),
        "{two}"
    );
    assert!(!two.contains("titlePg"), "{two}");
    // Page 2 is the first page of the second section and stays special.
    assert!(body(&document.split(2).unwrap().files[1]).contains("titlePg"));
}

#[test]
fn unused_content_is_left_out() {
    let picture = |id: usize| {
        format!(r#"<w:p><w:r><w:drawing><blip r:embed="rId{id}"/></w:drawing></w:r></w:p>"#)
    };
    let note = |id: usize| format!(r#"<w:p><w:r><w:footnoteReference w:id="{id}"/></w:r></w:p>"#);
    let source = [
        picture(0),
        note(1),
        next("two"),
        picture(1),
        note(2),
        SECTION.into(),
    ]
    .concat();
    let notes = r#"<w:footnotes {ns}><w:footnote w:type="separator" w:id="-1"><w:p/></w:footnote><w:footnote w:id="1"><w:p><w:r><w:t>first</w:t></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p><w:hyperlink r:id="rId1"/></w:p></w:footnote></w:footnotes>"#;
    let extra = [
        ("media/a.png", "image", "AAAA"),
        ("media/b.png", "image", "BBBB"),
        ("footnotes.xml", "footnotes", notes),
        ("styles.xml", "styles", "<w:styles {ns}/>"),
    ];
    let original = docx(&source, 2, &extra);
    let split = Docx::open(original.clone(), false)
        .unwrap()
        .split(2)
        .unwrap();
    for (file, kept, gone, note) in [(0, "a", "b", 1), (1, "b", "a", 2)] {
        let file = &split.files[file];
        let names = part_names(file);
        assert!(
            names.contains(&format!("word/media/{kept}.png"))
                && !names.contains(&format!("word/media/{gone}.png"))
        );
        assert!(names.contains(&"word/styles.xml".into()));
        let relations = part(file, "word/_rels/document.xml.rels").unwrap();
        assert!(!relations.contains(&format!("{gone}.png")) && relations.contains("styles.xml"));
        let notes = part(file, "word/footnotes.xml").unwrap();
        assert!(notes.contains(r#"w:id="-1""#) && notes.contains(&format!(r#"w:id="{note}""#)));
        assert!(
            !notes.contains(&format!(r#"w:id="{}""#, 3 - note)),
            "{notes}"
        );
        assert_eq!(
            part(file, "docProps/app.xml").unwrap(),
            "<Properties><Pages>1</Pages></Properties>"
        );
        assert!(file.len() < original.len());
    }
}

#[test]
fn comments_stay_with_their_text() {
    let comment = |id: usize, inner: &str| {
        format!(
            r#"<w:commentRangeStart w:id="{id}"/>{inner}<w:commentRangeEnd w:id="{id}"/><w:p><w:r><w:commentReference w:id="{id}"/></w:r></w:p>"#
        )
    };
    let source = [
        comment(0, &p("one")),
        comment(1, &(p("two") + &next("three"))),
        SECTION.into(),
    ]
    .concat();
    let comments = r#"<w:comments {ns}><w:comment w:id="0"/><w:comment w:id="1"/></w:comments>"#;
    let extra = [("comments.xml", "comments", comments)];
    let split = Docx::open(docx(&source, 2, &extra), false)
        .unwrap()
        .split(2)
        .unwrap();
    let (one, two) = (body(&split.files[0]), body(&split.files[1]));
    assert!(
        one.contains(r#"<w:commentRangeStart w:id="0"/>"#) && !one.contains(r#"w:id="1""#),
        "{one}"
    );
    assert!(
        two.starts_with(r#"<w:commentRangeStart w:id="1"/>"#),
        "{two}"
    );
    assert!(
        !part(&split.files[0], "word/comments.xml")
            .unwrap()
            .contains(r#"w:id="1""#)
    );
    assert!(
        !part(&split.files[1], "word/comments.xml")
            .unwrap()
            .contains(r#"w:id="0""#)
    );
}

#[test]
fn every_cut_of_a_long_document_keeps_all_text() {
    let mut source = String::new();
    for page in 1..=30 {
        source += &if page == 1 {
            p("w1 ")
        } else {
            next(&format!("w{page} "))
        };
        source += &format!(
            "<w:tbl>{}</w:tbl>{}",
            row("", &format!("c{page} "), false),
            p(&format!("e{page} "))
        );
    }
    source += SECTION;
    let mut document = Docx::open(docx(&source, 30, &[]), false).unwrap();
    assert_eq!((document.pages(), document.trusted), (30, true));
    for page in 2..=30 {
        let split = document.split(page).unwrap();
        let (one, two) = (body(&split.files[0]), body(&split.files[1]));
        assert_eq!(text(&one) + &text(&two), text(&source));
        assert!(text(&two).starts_with(&format!("w{page} ")));
        for (half, count) in split.files.into_iter().zip([page - 1, 31 - page]) {
            let half = Docx::open(half, false).unwrap();
            assert_eq!((half.pages(), half.trusted || count == 1), (count, true));
        }
    }
    assert_eq!(
        document.split(1).err().unwrap().key,
        "err.split_out_of_range"
    );
    assert_eq!(
        document.split(31).err().unwrap().key,
        "err.split_out_of_range"
    );
}

#[test]
fn a_break_takes_nothing_else_along() {
    let page_break = r#"<w:r><w:br w:type="page"/></w:r>"#;
    // Text that was deleted with Track Changes is still part of the document.
    let deleted = r#"<w:del w:id="3"><w:r><w:delText>old</w:delText></w:r></w:del>"#;
    let source = format!(
        "{}<w:p>{deleted}{page_break}</w:p>{}{SECTION}",
        p("one"),
        p("two")
    );
    let (one, two, _) = split(&source, 2);
    assert_eq!(
        one,
        format!("{}<w:p>{deleted}<w:r></w:r></w:p>{SECTION}", p("one"))
    );
    assert_eq!(two, p("two") + SECTION);
    // The end of a field moves to a paragraph that stays.
    let begin = field("begin") + "<w:r><w:instrText>TOC</w:instrText></w:r>" + &field("separate");
    let source = format!(
        "<w:p>{begin}<w:r><w:t>entry</w:t></w:r></w:p><w:p>{page_break}</w:p><w:p>{}</w:p>{}{SECTION}",
        field("end"),
        p("two")
    );
    let (one, two, notes) = split(&source, 2);
    assert!(one.contains(&(field("end") + "</w:p>")), "{one}");
    assert!(!two.contains("fldChar") && notes.is_empty(), "{two}");
}

#[test]
fn neither_file_may_be_empty() {
    let page_break = r#"<w:p><w:r><w:br w:type="page"/></w:r></w:p>"#;
    let empty = "<w:p/>";
    for source in [
        [empty, page_break, &p("two"), SECTION].concat(),
        [&p("one"), page_break, empty, SECTION].concat(),
    ] {
        let mut document = Docx::open(docx(&source, 2, &[]), false).unwrap();
        assert_eq!(document.pages(), 2);
        assert_eq!(document.split(2).err().unwrap().key, "err.empty_part");
    }
}

#[test]
fn a_merged_cell_does_not_move_the_page() {
    let merge = |value: &str| format!("<w:tcPr><w:vMerge{value}/></w:tcPr>");
    let long = p("group") + &next("more") + &next("text");
    let rows = [
        format!(
            "<w:tr><w:tc>{}{long}</w:tc><w:tc>{}</w:tc></w:tr>",
            merge(r#" w:val="restart""#),
            p("a")
        ),
        format!(
            "<w:tr><w:tc>{}<w:p/></w:tc><w:tc>{}</w:tc></w:tr>",
            merge(""),
            p("b")
        ),
    ];
    let source = ["<w:tbl>", &rows.concat(), "</w:tbl>", &next("end"), SECTION].concat();
    let document = Docx::open(docx(&source, 2, &[]), false).unwrap();
    assert!(document.has_merged_cells());
    assert_eq!(document.describe()["starts"], serde_json::json!(["end"]));
}
