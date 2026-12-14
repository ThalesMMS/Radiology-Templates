use crate::{converters, result_files};
use anyhow::{bail, ensure, Context, Result};
use regex::Regex;
use std::fs::{self, File};
use std::io::Write;
use std::path::Path;
use walkdir::WalkDir;

const MAX_LINES: usize = 50_000;

pub fn convert(input: &Path, output: &Path, log: &mut File) -> Result<()> {
    // Stage complete batches, never temporary files named after individual patients.
    let staging = tempfile::tempdir_in(output)?;
    let mut batch = None;
    let mut lines = 0;
    let mut index = 0;
    let mut converted = 0;
    let mut failed = 0;
    let punctuation = Regex::new(r"([.:])(\p{Lu})")?;

    for entry in WalkDir::new(input).sort_by_file_name() {
        let entry = entry.context("Cannot enumerate input directory")?;
        let path = entry.path();
        if !entry.file_type().is_file() || entry.file_name().to_string_lossy().starts_with("~$") {
            continue;
        }
        let extension = path
            .extension()
            .and_then(|e| e.to_str())
            .unwrap_or_default()
            .to_ascii_lowercase();
        let extract = match extension.as_str() {
            "docx" => converters::docx,
            "rtf" => converters::rtf,
            _ => continue,
        };
        let relative = path.strip_prefix(input)?;
        println!("Converting {}", relative.display());
        let report = match extract(path).and_then(|text| {
            ensure!(!text.trim().is_empty(), "No extractable text");
            Ok(format_report(&text, &punctuation))
        }) {
            Ok(report) => report,
            Err(err) => {
                let message = format!("Skipped {}: {err:#}", relative.display());
                eprintln!("{message}");
                writeln!(log, "{message}")?;
                failed += 1;
                continue;
            }
        };

        // Keep even a single oversized report intact. Count the two blank separators.
        let size = report.lines().count();
        if batch.is_none() || lines + 2 + size > MAX_LINES {
            index += 1;
            batch = Some(File::create(
                staging.path().join(format!("result_{index}.txt")),
            )?);
            lines = 0;
        }
        let file = batch.as_mut().context("No open output file")?;
        if lines != 0 {
            file.write_all(b"\n\n")?;
            lines += 2;
        }
        writeln!(file, "{report}")?;
        lines += size;
        converted += 1;
    }
    drop(batch);
    if converted == 0 {
        ensure!(
            failed == 0,
            "All {failed} documents failed. Previous results retained."
        );
        println!(
            "No DOCX or RTF reports in {}. Previous results retained.",
            input.display()
        );
        return Ok(());
    }

    let mut stale: std::collections::HashSet<_> = result_files(output)?.into_iter().collect();
    for n in 1..=index {
        let name = format!("result_{n}.txt");
        let target = output.join(&name);
        fs::rename(staging.path().join(&name), &target)?;
        stale.remove(&target);
    }
    for old in stale {
        fs::remove_file(old)?;
    }
    println!(
        "{converted} converted, {failed} skipped, {index} result file(s) in {}",
        output.display()
    );
    if failed > 0 {
        bail!("Partial output. See log.txt for {failed} skipped report(s).");
    }
    Ok(())
}

fn format_report(text: &str, punctuation: &Regex) -> String {
    let mut text = punctuation.replace_all(text, "$1 $2").into_owned();
    for (from, to) in [
        ("TÉCNICA DO EXAME:", "Técnica do exame:"),
        ("TÉCNICA DE EXAME:", "Técnica de exame:"),
        ("ASPECTOS OBSERVADOS:", "Aspectos observados:"),
        ("IMPRESSÃO DIAGNÓSTICA:", "IMPRESSÃO:"),
        ("Impressão:", "IMPRESSÃO:"),
        ("INFORME CLÍNICO:", "Informe clínico:"),
    ] {
        text = text.replace(from, to);
    }
    for header in [
        "Técnica do exame:",
        "Técnica de exame:",
        "Aspectos observados:",
        "IMPRESSÃO:",
        "Informe clínico:",
    ] {
        text = text.replace(header, &format!("\n\n{header}\n"));
    }
    let mut lines = Vec::new();
    let mut blank = false;
    for line in text.trim().lines() {
        let line = line.split_whitespace().collect::<Vec<_>>().join(" ");
        if line.is_empty() && blank {
            continue;
        }
        blank = line.is_empty();
        lines.push(line);
    }
    lines.join("\n")
}
