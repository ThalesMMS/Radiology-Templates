# Local report preprocessing

The `reports-to-llm` binary prepares plain text for search, corpus curation or downstream LLM/RAG research. It runs locally. It does not call an AI service, anonymize documents, perform OCR or assess clinical accuracy.

## Run from the repository root

Install Rust with Cargo. The Python command builds and runs the Rust implementation with the locked dependencies. The first build may download dependencies.

```bash
python run.py reports_to_llm
```

If `reports_local/docs/` is missing, the command creates it and exits. Add DOCX or RTF reports there, including subdirectories, and run the command again. To use another location, pass both paths as needed.

```bash
python run.py reports_to_llm --input-dir /path/to/reports --output-dir reports_local/batch
python run.py reports_to_llm --check-output --output-dir reports_local/batch
```

The native command accepts the same options after `--`.

```bash
cargo run --locked --release --manifest-path rust_converters/Cargo.toml --bin reports-to-llm
cargo run --locked --release --manifest-path rust_converters/Cargo.toml --bin reports-to-llm -- --check-output
```

Paths are relative to the current working directory. To reuse an existing standalone installation, pass its `docs/` directory as `--input-dir`. The default output here is `reports_local/output/`. Only the default `reports_local/` tree is covered by the report-specific Git ignore rule. Keep inputs, outputs, terminal logs and completed [provenance notes](provenance-template.md) private. They may include patient identifiers.

## What gets written

- Files are processed recursively in sorted directory order. The extension check ignores case. Word lock files beginning with `~$` are skipped. A DOCX and RTF with the same base name contribute separate reports.
- DOCX extraction rejects inconsistent ZIP headers before reading the document XML, including paragraphs in tables, with a `docx-rust` fallback.
- RTF extraction handles UTF-8, Windows-1252, hex escapes, Unicode controls and common metadata groups. Other encodings and complex layouts can yield incomplete text.
- Each input document counts as one report. The converter normalizes whitespace and common Portuguese headings, including `TÉCNICA DO EXAME:`, `ASPECTOS OBSERVADOS:` and `IMPRESSÃO DIAGNÓSTICA:`. It inserts two blank lines between reports.
- UTF-8 files are named `result_1.txt`, `result_2.txt` and so on. Each targets 50,000 lines. A longer document gets its own file and can exceed that target.
- Use a dedicated output folder. Once at least one report converts, the command replaces numbered results and removes stale numbered files. It appends diagnostics to `log.txt`. A partial conversion writes the successful reports and returns a nonzero exit code. If no document converts, previous results remain in place.

## Inspect a batch

`--check-output` reads existing numbered files only. It reports empty or missing results, possible RTF controls, encoding artifacts, font metadata, XML tags, missing Portuguese headings, long lines and missing blank lines. It exits with a nonzero status on findings. These heuristics can flag legitimate text and miss omissions. Compare a sample with the source documents before downstream use.

This workflow was adapted from [reports-to-llm at fb06133](https://github.com/ThalesMMS/reports-to-llm/tree/fb06133c1811484b0bc7979e9338e1968653818f) by Thales Matheus Mendonça Santos under the [MIT license](../LICENSE). Record the Radiology-Templates commit and command used for each run.
