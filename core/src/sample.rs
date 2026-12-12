//! The 12 page practice document of the guide, in the language of the user.

use std::io::{Cursor, Write};

use serde_json::Value;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

use crate::xml::escape;

pub const PAGES: usize = 12;
/// Last page of File 1 in the practice split.
pub const LAST: usize = 6;

const XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006";
const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006";

/// `texts` holds the strings `title`, `heading`, `body`, `file1`, `file2`,
/// `font` and `lang`, and the flag `rtl`.
pub fn build(texts: &Value) -> Vec<u8> {
    let text = |name: &str| texts[name].as_str().unwrap_or_default().to_string();
    let rtl = texts["rtl"].as_bool().unwrap_or(false);
    let bidi = if rtl { "<w:bidi/>" } else { "" };

    let mut body = format!(
        r#"<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>{}</w:t></w:r></w:p>"#,
        escape(&text("title"))
    );
    for page in 1..=PAGES {
        let fill = |s: String| {
            escape(
                &s.replace("{n}", &page.to_string())
                    .replace("{total}", &PAGES.to_string()),
            )
        };
        let (before, mark) = if page > 1 {
            ("<w:pageBreakBefore/>", "<w:lastRenderedPageBreak/>")
        } else {
            ("", "")
        };
        let (place, color) = if page <= LAST {
            ("file1", "185ABD")
        } else {
            ("file2", "0E7C66")
        };
        body += &format!(
            concat!(
                r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/>{before}</w:pPr><w:r>{mark}<w:t>{heading}</w:t></w:r></w:p>"#,
                r#"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"#,
                r#"<w:p><w:r><w:rPr><w:b/><w:bCs/><w:color w:val="{color}"/></w:rPr><w:t>{place}</w:t></w:r></w:p>"#,
            ),
            before = before,
            mark = mark,
            color = color,
            heading = fill(text("heading")),
            text = fill(text("body")),
            place = fill(text(place)),
        );
    }
    let document = format!(
        concat!(
            r#"{XML}<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>"#,
            r#"<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" "#,
            r#"w:header="708" w:footer="708" w:gutter="0"/>{bidi}</w:sectPr></w:body></w:document>"#,
        ),
        XML = XML,
        W = W,
        body = body,
        bidi = bidi,
    );
    let styles = format!(
        concat!(
            r#"{XML}<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr>"#,
            r#"<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="{font}" w:cs="{font}"/>"#,
            r#"<w:sz w:val="24"/><w:szCs w:val="24"/>{rtl}<w:lang w:val="{lang}" w:eastAsia="{lang}" w:bidi="{lang}"/>"#,
            r#"</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>{bidi}<w:spacing w:after="200" w:line="300" w:lineRule="auto"/>"#,
            r#"</w:pPr></w:pPrDefault></w:docDefaults>"#,
            r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/>"#,
            r#"<w:pPr><w:spacing w:after="120"/></w:pPr>"#,
            r#"<w:rPr><w:color w:val="595959"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>"#,
            r#"<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>"#,
            r#"<w:next w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="240"/>"#,
            r#"<w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="185ABD"/>"#,
            r#"<w:sz w:val="56"/><w:szCs w:val="56"/></w:rPr></w:style></w:styles>"#,
        ),
        XML = XML,
        W = W,
        font = escape(&text("font")),
        lang = escape(&text("lang")),
        rtl = if rtl { "<w:rtl/>" } else { "" },
        bidi = bidi,
    );
    let content = "application/vnd.openxmlformats";
    let types = [
        (
            "/word/document.xml",
            format!("{content}-officedocument.wordprocessingml.document.main+xml"),
        ),
        (
            "/word/styles.xml",
            format!("{content}-officedocument.wordprocessingml.styles+xml"),
        ),
        (
            "/docProps/core.xml",
            format!("{content}-package.core-properties+xml"),
        ),
        (
            "/docProps/app.xml",
            format!("{content}-officedocument.extended-properties+xml"),
        ),
    ]
    .map(|(part, kind)| format!(r#"<Override PartName="{part}" ContentType="{kind}"/>"#))
    .concat();
    let types = format!(
        concat!(
            r#"{XML}<Types xmlns="{PACKAGE}/content-types">"#,
            r#"<Default Extension="rels" ContentType="{content}-package.relationships+xml"/>"#,
            r#"<Default Extension="xml" ContentType="application/xml"/>{types}</Types>"#,
        ),
        XML = XML,
        PACKAGE = PACKAGE,
        content = content,
        types = types,
    );
    let relations = |list: &[(&str, String)]| {
        let items: String = list
            .iter()
            .enumerate()
            .map(|(i, (target, kind))| {
                format!(r#"<Relationship Id="rId{i}" Type="{kind}" Target="{target}"/>"#)
            })
            .collect();
        format!(r#"{XML}<Relationships xmlns="{PACKAGE}/relationships">{items}</Relationships>"#)
    };
    let rels = relations(&[
        (
            "word/document.xml",
            format!("{OFFICE}/relationships/officeDocument"),
        ),
        (
            "docProps/core.xml",
            format!("{PACKAGE}/relationships/metadata/core-properties"),
        ),
        (
            "docProps/app.xml",
            format!("{OFFICE}/relationships/extended-properties"),
        ),
    ]);
    let core = format!(
        concat!(
            r#"{XML}<cp:coreProperties xmlns:cp="{PACKAGE}/metadata/core-properties" "#,
            r#"xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>{title}</dc:title>"#,
            r#"<dc:creator>WordSplitter</dc:creator></cp:coreProperties>"#,
        ),
        XML = XML,
        PACKAGE = PACKAGE,
        title = escape(&text("title")),
    );
    let app = format!(
        r#"{XML}<Properties xmlns="{OFFICE}/extended-properties"><Pages>{PAGES}</Pages><Application>WordSplitter</Application></Properties>"#
    );

    let mut out = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    for (name, data) in [
        ("[Content_Types].xml", types),
        ("_rels/.rels", rels),
        ("word/document.xml", document),
        (
            "word/_rels/document.xml.rels",
            relations(&[("styles.xml", format!("{OFFICE}/relationships/styles"))]),
        ),
        ("word/styles.xml", styles),
        ("docProps/core.xml", core),
        ("docProps/app.xml", app),
    ] {
        out.start_file(name, options)
            .expect("a fresh archive accepts files");
        out.write_all(data.as_bytes()).expect("memory is writable");
    }
    out.finish().expect("memory is writable").into_inner()
}
