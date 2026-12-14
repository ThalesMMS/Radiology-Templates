# Radiology Templates

Maintain radiology templates in DOCX, Markdown and TXT, or prepare a separate collection of local DOCX/RTF reports for search and LLM/RAG research.

## Features
- Ships with radiology report templates plus scripts (Python and Rust) to generate DOCX/Markdown/TXT variants.
- `convert_to_docx`: builds DOCX files from `Templates_markdown/` with Arial 10, no extra spacing, justified body text, centered first/last lines, last line forced italic size 8.
- `convert_to_markdown`: converts every `.docx` in `Templates_docx/` to Markdown, preserving headings, bold, italic and underline; cleans common RTF artifacts when present.
- `convert_to_txt`: converts Markdown to TXT (strips `*` and `#`), or use `--from-docx` to convert DOCX → temporary Markdown → TXT.
- `convert_txt_to_markdown`: converts TXT back to Markdown applying rules (first line bold, last line italic, section headers like exam technique bold).
- `generate_index`: builds `reports_index.json` listing files in `Templates_docx`, `Templates_markdown`, and `Templates_txt`.
- `backup`: moves any files not present in `reports_index.json` from those folders into `backup/`, preserving structure.
- [`reports_to_llm`](docs/reports-to-llm.md): converts local reports recursively to normalized UTF-8 batches and checks the resulting text for formatting artifacts.

## Requirements
- Python 3.8+
- macOS or Linux shell (tested on macOS 15)
- `python-docx`, `striprtf` (auto-installed on demand by the markdown converter)
- Rust 1.89+ and Cargo for the Rust binaries and the `reports_to_llm` command

## Usage (Python via unified entrypoint `run.py`)
- DOCX → Markdown:
  ```bash
  python run.py convert_to_markdown
  ```
  Outputs to `Templates_markdown/`.

- Markdown → DOCX:
  ```bash
  python run.py convert_to_docx
  ```
  Outputs to `Templates_docx/` (created if missing).

- Markdown → TXT (default) or DOCX → TXT:
  ```bash
  # from existing markdown
  python run.py convert_to_txt

  # convert docx to markdown in a temp folder, then to txt
  python run.py convert_to_txt --from-docx
  ```
  Outputs to `Templates_txt/`.

- TXT → Markdown (reapplies basic formatting):
  ```bash
  python run.py convert_txt_to_markdown
  ```
  Outputs to `Templates_markdown/`.

- Build/update index of reports:
  ```bash
  python run.py generate_index
  ```
  Outputs to `reports_index.json`.

- Move unindexed files to backup:
  ```bash
  python run.py backup
  ```
  Moves to `backup/` (mirrors source subfolders).

Scripts print progress and overwrite existing outputs; commit or back up generated files as needed.

## Prepare local reports for search or LLM/RAG

From the repository root, put DOCX and RTF files under `reports_local/docs/` or pass `--input-dir DIR`. Use a dedicated output directory. Each conversion with usable reports replaces the previous numbered results.

```bash
python run.py reports_to_llm
python run.py reports_to_llm --check-output
```

The first command runs the Rust binary via Cargo. The second inspects existing `reports_local/output/result_*.txt` files. The default `reports_local/` tree is ignored by Git. Processing is local and does not anonymize the text or call a model. Reports and logs may contain identifiers. See the [workflow and limitations](docs/reports-to-llm.md).

## Repository Structure
- `python_src/` – Python sources; invoke via `python run.py <command>`.
  - `convert_to_docx.py` – Markdown → DOCX generator with alignment/font rules.
  - `convert_to_markdown.py` – DOCX/RTF → Markdown converter.
  - `convert_to_txt.py` – Markdown (or DOCX via temp markdown) → TXT converter.
  - `convert_txt_to_markdown.py` – TXT → Markdown converter with heading/first/last-line rules.
  - `generate_index.py` – creates `reports_index.json` for DOCX/Markdown/TXT folders.
  - `backup.py` – moves files not present in `reports_index.json` into `backup/`.
- `run.py` – unified Python CLI entrypoint to all tools.
- `rust_converters/` – Rust implementation of all tools (converters, `generate_index`, `backup`), binaries land in `rust_converters/target/debug`.
- `Templates_markdown/` – source Markdown templates.
- `Templates_docx/` – DOCX output from Markdown (and DOCX input for md conversion).
- `Templates_txt/` – TXT output.

## Versioning and releases
- This repository is currently **prerelease-only**. Until the first stable release gate is met, use `v0.y.z` tags and publish GitHub releases as pre-releases.
- Track user-visible changes in [CHANGELOG.md](CHANGELOG.md).
- Follow [RELEASING.md](RELEASING.md) before cutting a tag or publishing a release.
- Draft GitHub release notes are maintained automatically by `.github/workflows/release-drafter.yml`.

## Notes
- Markdown parsing in `convert_to_docx.py` supports bold/italic markers and centers the first and last non-empty lines.
- DOCX → Markdown relies on Word styles (e.g., `Heading 1`) to infer heading levels; keep templates consistent.
- RTF parsing uses heuristics; review new outputs when adding unfamiliar RTFs.
- `python test_equivalence.py` compares the six template tools in Python and Rust. The report preprocessing command uses the same Rust implementation from both entry points.

## Community & Support
- Read [SUPPORT.md](SUPPORT.md) for troubleshooting guidance and a short FAQ.
- See [CONTRIBUTING.md](CONTRIBUTING.md) before opening a pull request.
- Review [SECURITY.md](SECURITY.md) for private vulnerability reporting.
- All contributors are expected to follow the [Code of Conduct](CODE_OF_CONDUCT.md).
- Please do not upload real patient data, PHI, or identifying screenshots in issues or pull requests.
