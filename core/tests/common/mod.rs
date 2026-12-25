//! Builds small documents and looks inside results.
#![allow(dead_code)]

use std::io::{Cursor, Read, Write};

use wordsplitter_core::Docx;
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

const NAMESPACES: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#,
);
const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// A complete document. `extra` holds (path, relationship type, content) of
/// further parts; their relationship ids are rId0, rId1, …
pub fn docx(body: &str, pages: usize, extra: &[(&str, &str, &str)]) -> Vec<u8> {
    let relation = |id: usize, kind: &str, target: &str| {
        format!(r#"<Relationship Id="rId{id}" Type="{OFFICE}/{kind}" Target="{target}"/>"#)
    };
    let relations = |items: String| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{items}</Relationships>"#
        )
    };
    let mut types: String = r#"<Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>"#.into();
    for (path, kind, _) in extra.iter().filter(|(path, ..)| path.ends_with(".xml")) {
        types += &format!(
            r#"<Override PartName="/word/{path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#
        );
    }
    let mut files = vec![
        (
            "[Content_Types].xml".to_string(),
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">{types}</Types>"#
            ),
        ),
        (
            "_rels/.rels".into(),
            relations(
                relation(1, "officeDocument", "word/document.xml")
                    + &relation(2, "extended-properties", "docProps/app.xml"),
            ),
        ),
        (
            "word/document.xml".into(),
            format!("<w:document {NAMESPACES}><w:body>{body}</w:body></w:document>"),
        ),
        (
            "docProps/app.xml".into(),
            format!("<Properties><Pages>{pages}</Pages><Words>99</Words></Properties>"),
        ),
        (
            "word/_rels/document.xml.rels".into(),
            relations(
                extra
                    .iter()
                    .enumerate()
                    .map(|(i, (path, kind, _))| relation(i, kind, path))
                    .collect(),
            ),
        ),
    ];
    for (path, _, content) in extra {
        let content = content.replace("{ns}", NAMESPACES);
        files.push((format!("word/{path}"), content));
    }
    let mut out = ZipWriter::new(Cursor::new(Vec::new()));
    for (name, text) in files {
        out.start_file(name, SimpleFileOptions::default()).unwrap();
        out.write_all(text.as_bytes()).unwrap();
    }
    out.finish().unwrap().into_inner()
}

pub fn part(file: &[u8], name: &str) -> Option<String> {
    let mut archive = ZipArchive::new(Cursor::new(file)).unwrap();
    let mut text = String::new();
    archive
        .by_name(name)
        .ok()?
        .read_to_string(&mut text)
        .unwrap();
    Some(text)
}

pub fn part_names(file: &[u8]) -> Vec<String> {
    ZipArchive::new(Cursor::new(file))
        .unwrap()
        .file_names()
        .map(|name| name.unwrap().into_owned())
        .collect()
}

/// Only what is between the body tags.
pub fn body(file: &[u8]) -> String {
    let text = part(file, "word/document.xml").unwrap();
    let from = text.find("<w:body>").unwrap() + 8;
    text[from..text.rfind("</w:body>").unwrap()].to_string()
}

/// Splits `body` in front of `page` and returns both new bodies and the notes.
pub fn split(source: &str, page: usize) -> (String, String, Vec<&'static str>) {
    let split = Docx::open(docx(source, 0, &[]), false)
        .unwrap()
        .split(page)
        .unwrap();
    (body(&split.files[0]), body(&split.files[1]), split.notes)
}

pub fn pages_of(source: &str) -> usize {
    Docx::open(docx(source, 1, &[]), false).unwrap().pages()
}

pub fn text(body: &str) -> String {
    let mut out = String::new();
    for piece in body
        .split("<w:t")
        .skip(1)
        .filter(|p| p.starts_with(['>', ' ']))
    {
        out += &piece[piece.find('>').unwrap() + 1
            ..piece
                .find("</w:t>")
                .unwrap_or(0)
                .max(piece.find('>').unwrap() + 1)];
    }
    out
}

pub fn p(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

/// A paragraph that begins a new page, as Word stores it.
pub fn next(text: &str) -> String {
    format!("<w:p><w:r><w:lastRenderedPageBreak/><w:t>{text}</w:t></w:r></w:p>")
}

pub const SECTION: &str = "<w:sectPr><w:pgSz w:w=\"1\"/></w:sectPr>";
