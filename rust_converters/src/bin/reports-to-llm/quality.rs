// Diagnostics adapted from reports-to-llm's output_quality checks.
// Never print lines of the source report in diagnostics.
use anyhow::{ensure, Result};
use std::fs;
use std::path::PathBuf;

pub fn check(files: &[PathBuf]) -> Result<()> {
    ensure!(!files.is_empty(), "No numbered result files found");
    let mut problems = 0;
    for path in files {
        let text = fs::read_to_string(path)?;
        let mut flag = |message: &str| {
            eprintln!("{}: {message}", path.display());
            problems += 1;
        };
        if text.trim().is_empty() {
            flag("Empty result");
            continue;
        }
        let contains_any = |patterns: &[&str]| patterns.iter().any(|p| text.contains(p));
        if contains_any(&[
            "s20",
            "fs22",
            "s16",
            "hfdbch",
            "mdefJc",
            "~b0",
            "~b ",
            "eflang1046",
            r"\par",
            r"\rtf",
        ]) {
            flag("Possible RTF controls");
        }
        if contains_any(&[
            "'e3", "'e9", "'f3", "'e7", "'ed", "'e1", "'f5", "'e2", "'ea", "'fa", "�",
        ]) {
            flag("Possible encoding error");
        }
        if contains_any(&[
            "Arial-BoldMT",
            "ArialMT",
            "Arial-ItalicMT",
            "Msftedit",
            ";;;*",
        ]) || text.lines().any(|line| {
            line.matches(';').count() >= 2
                && ["Arial", "Calibri", "Helvetica"]
                    .iter()
                    .any(|font| line.contains(font))
        }) {
            flag("Possible font metadata");
        }
        if contains_any(&[
            "<w:t>", "<w:t ", "</w:t>", "<w:p>", "</w:p>", "<w:tab", "<w:br",
        ]) {
            flag("Possible DOCX markup");
        }
        let lower = text.to_lowercase();
        if ![
            "técnica do exame",
            "técnica de exame",
            "aspectos observados",
            "impressão",
            "informe clínico",
        ]
        .iter()
        .any(|s| lower.contains(s))
        {
            flag("No recognized report sections");
        }
        if text.lines().any(|line| line.chars().count() > 5000) {
            flag("Line longer than 5,000 characters");
        }
        if !text.contains("\n\n") {
            flag("No blank lines between sections or reports");
        }
    }
    ensure!(
        problems == 0,
        "{problems} potential issue(s) across {} file(s)",
        files.len()
    );
    println!(
        "No formatting issues detected in {} result file(s).",
        files.len()
    );
    Ok(())
}
