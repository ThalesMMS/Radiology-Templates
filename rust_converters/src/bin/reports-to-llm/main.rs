mod converters;
mod processor;
mod quality;

use anyhow::{bail, ensure, Context, Result};
use std::fs::{self, OpenOptions};
use std::io::Write;
use std::path::{Path, PathBuf};

fn main() -> Result<()> {
    let mut input = PathBuf::from("reports_local/docs");
    let mut output = PathBuf::from("reports_local/output");
    let mut check = false;
    let mut args = std::env::args_os().skip(1);
    while let Some(arg) = args.next() {
        match arg.to_str() {
            Some("--input-dir") => input = args.next().context("Missing input directory")?.into(),
            Some("--output-dir") => {
                output = args.next().context("Missing output directory")?.into()
            }
            Some("--check-output") => check = true,
            Some("-h" | "--help") => {
                println!("reports-to-llm [--input-dir reports_local/docs] [--output-dir reports_local/output] [--check-output]\n\
                          Convert local DOCX/RTF reports or check existing results. Output may contain identifiers.");
                return Ok(());
            }
            _ => bail!("Unexpected argument: {}", arg.to_string_lossy()),
        }
    }
    ensure!(!output.as_os_str().is_empty(), "Empty output path");
    if check {
        return quality::check(&result_files(&output)?);
    }
    ensure!(!input.as_os_str().is_empty(), "Empty input path");
    if !input.try_exists()? {
        fs::create_dir_all(&input)?;
        println!(
            "Created {}. Add DOCX or RTF reports and run again.",
            input.display()
        );
        return Ok(());
    }
    ensure!(input.is_dir(), "Expected a directory: {}", input.display());
    fs::create_dir_all(&output)?;
    ensure!(
        input.canonicalize()? != output.canonicalize()?,
        "Use separate input and output directories"
    );
    let mut log = OpenOptions::new()
        .create(true)
        .append(true)
        .open(output.join("log.txt"))?;
    if let Err(err) = processor::convert(&input, &output, &mut log) {
        writeln!(log, "Error: {err:#}")?;
        return Err(err);
    }
    Ok(())
}

// Only numbered results belong to this command. Leave notes and other TXT files alone.
fn result_files(output: &Path) -> Result<Vec<PathBuf>> {
    let mut files = Vec::new();
    for entry in
        fs::read_dir(output).with_context(|| format!("Cannot read {}", output.display()))?
    {
        let entry = entry?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        let name = entry.file_name();
        if let Some(index) = name
            .to_str()
            .and_then(|s| s.strip_prefix("result_"))
            .and_then(|s| s.strip_suffix(".txt"))
        {
            if !index.is_empty()
                && !index.starts_with('0')
                && index.bytes().all(|b| b.is_ascii_digit())
            {
                files.push(entry.path());
            }
        }
    }
    files.sort();
    Ok(files)
}
