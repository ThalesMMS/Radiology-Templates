use docx_rust::{document::Paragraph, Docx, DocxFile};
use std::{fs, io::Cursor, process::Command};

fn sample_docx() -> Vec<u8> {
    let mut doc = Docx::default();
    doc.document.push(Paragraph::default().push_text("Ação"));
    doc.headers.insert("header1.xml".into(), Default::default());
    doc.custom_xml
        .insert("customXml/item1.xml".into(), b"<test/>".as_slice().into());
    doc.write(Cursor::new(Vec::new())).unwrap().into_inner()
}

#[test]
fn docx_round_trip_preserves_body_and_optional_parts() {
    let file = DocxFile::from_reader(Cursor::new(sample_docx())).unwrap();
    let doc = file.parse().unwrap();
    assert_eq!(doc.document.body.text(), "Ação");
    assert!(doc.headers.contains_key("header1.xml"));
    assert_eq!(doc.custom_xml["customXml/item1.xml"].as_ref(), b"<test/>");
}

#[test]
fn both_readers_reject_inconsistent_document_names() {
    let mut bytes = sample_docx();
    let part = b"word/document.xml";
    // Corrupt just the local name, leaving the central directory unchanged.
    let offset = bytes.windows(part.len()).position(|s| s == part).unwrap();
    bytes[offset] = b'X';

    assert!(DocxFile::from_reader(Cursor::new(&bytes)).is_err());

    let dir = tempfile::tempdir().unwrap();
    let input = dir.path().join("input");
    let output = dir.path().join("output");
    fs::create_dir(&input).unwrap();
    fs::write(input.join("sample.docx"), bytes).unwrap();
    let result = Command::new(env!("CARGO_BIN_EXE_reports-to-llm"))
        .arg("--input-dir")
        .arg(input)
        .arg("--output-dir")
        .arg(&output)
        .output()
        .unwrap();
    assert!(!result.status.success());
    assert!(String::from_utf8_lossy(&result.stderr).contains("header inconsistency"));
    assert!(!output.join("result_1.txt").exists());
}
