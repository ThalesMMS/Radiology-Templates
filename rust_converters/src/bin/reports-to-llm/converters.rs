use anyhow::{ensure, Context, Result};
use docx_rust::DocxFile;
use encoding_rs::WINDOWS_1252;
use quick_xml::{events::Event, Reader};
use regex::Regex;
use rtf_parser::{Lexer, Parser};
use std::fs::{self, File};
use std::io::BufReader;
use std::path::Path;
use std::sync::LazyLock;
use zip::ZipArchive;

pub fn docx(path: &Path) -> Result<String> {
    let mut archive = ZipArchive::new(File::open(path)?).context("Cannot open DOCX archive")?;
    // Reject inconsistent ZIP entries before either XML parser can read them.
    archive.validate_header_consistency()?;
    // Body::text omits tables, tabs and explicit breaks. Prefer the ordered XML.
    match document_xml(&mut archive) {
        Ok(text) if !text.trim().is_empty() => Ok(text),
        _ => {
            let file = DocxFile::from_reader(archive.into_inner()).context("Cannot open DOCX")?;
            Ok(file
                .parse()
                .context("Cannot parse DOCX")?
                .document
                .body
                .text())
        }
    }
}

fn document_xml(archive: &mut ZipArchive<File>) -> Result<String> {
    let xml = archive.by_name("word/document.xml")?;
    let mut reader = Reader::from_reader(BufReader::new(xml));
    let mut buffer = Vec::new();
    let mut text = String::new();
    let mut in_text = false;
    loop {
        match reader.read_event_into(&mut buffer)? {
            Event::Start(e) if e.local_name().as_ref() == b"t" => in_text = true,
            Event::Start(e) | Event::Empty(e) => match e.local_name().as_ref() {
                b"br" | b"cr" => text.push('\n'),
                b"tab" => text.push(' '),
                _ => {}
            },
            Event::End(e) => match e.local_name().as_ref() {
                b"t" => in_text = false,
                b"p" => text.push('\n'),
                _ => {}
            },
            Event::Text(e) if in_text => text.push_str(&e.unescape()?),
            Event::CData(e) if in_text => text.push_str(&e.decode()?),
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }
    Ok(text)
}

pub fn rtf(path: &Path) -> Result<String> {
    let bytes = fs::read(path)?;
    let source = match std::str::from_utf8(&bytes) {
        Ok(text) => std::borrow::Cow::Borrowed(text),
        Err(_) => WINDOWS_1252.decode(&bytes).0,
    };
    let source = source.trim_start_matches('\u{feff}').trim();
    ensure!(source.starts_with(r"{\rtf"), "Missing RTF header");

    // rtf-parser 0.1 uses character offsets as byte indices and drops some controls.
    // Route accented text, hex escapes and paragraph breaks through the token reader.
    static SPECIAL: LazyLock<Regex> = LazyLock::new(|| {
        Regex::new(r"\\(?:['*~]|(?:u|par|line|tab|info|pict|object|header[a-z]*|footer[a-z]*|generator|cell|row|page|emdash|endash|bullet)(?:[^a-z]|$))").unwrap()
    });
    if source.is_ascii() && !SPECIAL.is_match(source) {
        if let Ok(tokens) = Lexer::scan(source) {
            if let Ok(document) = Parser::new(tokens).parse() {
                let text = document.get_text();
                if !text.trim().is_empty() {
                    return Ok(text);
                }
            }
        }
    }
    Ok(read_rtf_text(source))
}

// Group-local destinations and Unicode fallback lengths are inherited by subgroups.
#[derive(Clone, Copy)]
struct Group {
    hidden: bool,
    uc: usize,
}

fn read_rtf_text(source: &str) -> String {
    static TOKEN: LazyLock<Regex> = LazyLock::new(|| {
        Regex::new(r"(?s)\\(?:([a-zA-Z]+)(-?\d+)?[ ]?|'([a-fA-F0-9]{2})|(.))|[{}]|[^\\{}]+")
            .unwrap()
    });
    let mut group = Group {
        hidden: false,
        uc: 1,
    };
    let mut stack = Vec::new();
    let mut skip = 0;
    let mut text = Vec::<u16>::new();
    for token in TOKEN.captures_iter(source) {
        match &token[0] {
            "{" => stack.push(group),
            "}" => {
                if let Some(parent) = stack.pop() {
                    group = parent;
                }
            }
            _ if group.hidden || stack.is_empty() => continue,
            _ if token.get(1).is_some() => {
                let number = token.get(2).and_then(|n| n.as_str().parse::<i32>().ok());
                match &token[1] {
                    "fonttbl" | "colortbl" | "stylesheet" | "info" | "pict" | "object"
                    | "generator" | "listtable" | "listoverridetable" | "fldinst" | "filetbl"
                    | "header" | "headerl" | "headerr" | "headerf" | "footer" | "footerl"
                    | "footerr" | "footerf" => group.hidden = true,
                    "par" | "line" | "row" | "page" => text.push(b'\n' as u16),
                    "tab" | "cell" => text.push(b' ' as u16),
                    "emdash" => text.push('—' as u16),
                    "endash" => text.push('–' as u16),
                    "bullet" => text.push('•' as u16),
                    "uc" => group.uc = number.unwrap_or(1).max(0) as usize,
                    "u" => {
                        if let Some(n) = number {
                            text.push(n as u16);
                            skip = group.uc;
                        }
                    }
                    _ => {}
                }
            }
            _ if token.get(3).is_some() => {
                if skip > 0 {
                    skip -= 1;
                } else if let Ok(byte) = u8::from_str_radix(&token[3], 16) {
                    text.extend(WINDOWS_1252.decode(&[byte]).0.encode_utf16());
                }
            }
            _ if token.get(4).is_some() => match &token[4] {
                "*" => group.hidden = true,
                _ if skip > 0 => skip -= 1,
                "\\" | "{" | "}" => text.extend(token[4].encode_utf16()),
                "~" => text.push(b' ' as u16),
                "_" => text.push(b'-' as u16),
                _ => {}
            },
            plain => {
                for c in plain.chars().filter(|c| !matches!(c, '\r' | '\n')) {
                    if skip > 0 {
                        skip -= 1;
                    } else {
                        text.extend_from_slice(c.encode_utf16(&mut [0; 2]));
                    }
                }
            }
        }
    }
    String::from_utf16_lossy(&text)
}
