# Quickstart

## Prerequisites
- Python 3.8+
- Rust toolchain (for the Rust binaries)
- macOS or Linux shell

## Install Python deps
Only `python_src/convert_to_markdown.py` attempts to auto-install `python-docx` and `striprtf` on first run; on externally managed Python installations it is safer to use a virtual environment explicitly:
```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install python-docx striprtf
```

If you prefer not to use a virtual environment, make sure your Python installation allows package installs before relying on `python_src/convert_to_markdown.py`'s auto-install path.

## Build Rust binaries
```bash
cd rust_converters
cargo build
cd ..
```
Binaries are placed in `rust_converters/target/debug`.

## Run conversions (Python)
Use the unified entrypoint:
```bash
# DOCX -> Markdown
python run.py convert_to_markdown

# Markdown -> DOCX
python run.py convert_to_docx

# Markdown -> TXT (or DOCX -> TXT via temp markdown)
python run.py convert_to_txt [--from-docx]

# TXT -> Markdown
python run.py convert_txt_to_markdown

# Update index
python run.py generate_index

# Move unindexed files to backup/
python run.py backup
```

## Rust equivalents
After building, you can run the Rust binaries directly from `rust_converters/target/debug/`:
```bash
./convert_to_markdown
./convert_to_docx
./convert_to_txt [--from-docx]
./convert_txt_to_markdown
./generate_index
./backup
```

## Prepare a local report collection

From the repository root, use the bundled DOCX templates as an example input. These commands use Cargo and a separate example directory.

```bash
python run.py reports_to_llm --input-dir Templates_docx --output-dir reports_local/example
python run.py reports_to_llm --check-output --output-dir reports_local/example
```

For your own documents, use `reports_local/docs/` and run `python run.py reports_to_llm`. Results go to `reports_local/output/`. The text may still contain identifiers. See [local report processing](docs/reports-to-llm.md) for the native Rust command, batch behavior and limitations.

## Validate template parity
From the repo root:
```bash
python test_equivalence.py
```
This compares Python outputs to Rust outputs (including `generate_index` and `backup`) and should report all tests as passed.
