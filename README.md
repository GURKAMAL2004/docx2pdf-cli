# docx2pdf-cli

Convert Microsoft Word `.docx` files to PDF from the command line, entirely on your own
machine. No cloud services, no API keys, no telemetry — and no requirement that Microsoft
Word be installed.

Runs on Windows, macOS and Linux with Python 3.10+.

---

## Features

- **Two conversion engines.** Uses a local LibreOffice for high-fidelity output when it is
  installed, and falls back automatically to a pure-Python engine when it is not.
- **Batch conversion.** Accepts any mix of files and directories, with optional recursion.
  The input directory structure is mirrored in the output directory.
- **Formatting preserved** by the fallback engine: headings, paragraph styles, bold/italic/
  underline/strikethrough, font family, size and colour, text highlighting, superscript and
  subscript, alignment and indentation.
- **Lists.** Bulleted and numbered, including nested levels, letter and Roman numbering, and
  the real indentation Word stores in `numbering.xml`.
- **Tables** with borders, cell shading, vertical alignment, merged cells (both row and
  column spans) and repeating header rows.
- **Images** extracted from the archive and embedded, with three compression presets.
- **Headers and footers**, including live `PAGE` / `NUMPAGES` fields — a footer reading
  *"Page 3 of 12"* comes out correct — and tab-separated left/centre/right layout.
- **Hyperlinks** become real, clickable PDF links.
- **Unicode.** Automatically finds and embeds a font that covers the characters in your
  document, including Greek, Cyrillic, CJK and symbols, rather than printing blank boxes.
- **PDF extras**: document metadata, AES-256 password protection, diagonal watermarks and
  automatic bookmarks generated from your headings.
- **Honest about its limits.** The fallback engine reports what it could not reproduce
  instead of silently dropping it.

---

## Installation

```bash
git clone https://github.com/example/docx2pdf-cli.git
cd docx2pdf-cli
pip install -r requirements.txt
pip install -e .
```

That gives you a `docx2pdf` command. You can also run it without installing:

```bash
python -m docx2pdf.cli input.docx
```

### Optional: LibreOffice (recommended)

The fallback engine is a re-implementation of Word's layout rules and will not match Word
exactly on complex documents. For the best results, install LibreOffice — the tool detects
and uses it automatically, with no configuration.

| Platform | Install |
| --- | --- |
| Windows | [Download the installer](https://www.libreoffice.org/download/), or `winget install TheDocumentFoundation.LibreOffice` |
| macOS | `brew install --cask libreoffice` |
| Debian / Ubuntu | `sudo apt install libreoffice-writer` |
| Fedora / RHEL | `sudo dnf install libreoffice-writer` |

Check which engine will be used:

```bash
docx2pdf --verbose yourfile.docx
# DEBUG [docx2pdf.cli] Engines available here: libreoffice, python
```

If LibreOffice is installed somewhere unusual, point at it with `--soffice /path/to/soffice`
or by setting the `DOCX2PDF_SOFFICE` environment variable.

---

## Usage

```
docx2pdf [OPTIONS] INPUT...
```

`INPUT` is any number of `.docx` files and/or directories.

### Examples

```bash
# One file -> report.pdf, next to the original
docx2pdf report.docx

# One file to an explicit name
docx2pdf report.docx -o final.pdf

# Several files into a directory
docx2pdf file1.docx file2.docx -o ./output_dir/

# A whole tree, recursively, mirroring its structure into ./pdfs/
docx2pdf ./documents/ -r --output ./pdfs/

# Password-protect the result
docx2pdf report.docx --encrypt --password "secret123"

# Override the page geometry
docx2pdf report.docx --page-size A4 --margin 2cm --orientation landscape

# Stamp every page and shrink the images
docx2pdf report.docx --watermark "CONFIDENTIAL" --quality medium

# Set PDF metadata
docx2pdf report.docx --metadata '{"title": "Q3 Report", "author": "Ada Lovelace"}'

# Force the pure-Python engine even though LibreOffice is installed
docx2pdf report.docx --engine python
```

### Options

| Option | Description | Default |
| --- | --- | --- |
| `-o`, `--output PATH` | Output PDF file or directory. Must be a directory when converting more than one document. | Alongside each input |
| `-r`, `--recursive` | Search directories recursively for `.docx` files. | off |
| `--page-size SIZE` | `A0`–`A6`, `Letter`, `Legal`, `Tabloid`, `Ledger`, `Executive`, `Statement`, `Folio`, `B4`, `B5`, or an explicit pair such as `210mmx297mm`. | as stored in the document |
| `--margin LENGTH` | Margin for all four sides: `2cm`, `1in`, `72pt`, `20mm`, `1pc`, or a bare number meaning points. | as stored in the document |
| `--orientation` | `portrait` or `landscape`. | as stored in the document |
| `--metadata JSON\|FILE` | PDF metadata as a JSON object or a path to a `.json` file. Keys: `title`, `author`, `subject`, `keywords`, `creator`. | document properties |
| `--encrypt` | Password-protect the output PDF. Requires `--password`. | off |
| `--password TEXT` | Password for `--encrypt`. Prompted for interactively if omitted. | — |
| `--watermark TEXT` | Draw TEXT diagonally across every page. | none |
| `--quality` | `low`, `medium` or `high` — compression applied to embedded images. | `high` |
| `--engine` | `auto`, `libreoffice` or `python`. | `auto` |
| `--soffice PATH` | Path to the LibreOffice executable, if it is not on `PATH`. | auto-detected |
| `--timeout SECONDS` | How long to let LibreOffice work on a single document. | `120` |
| `-v`, `--verbose` | Print debug information to stderr. | off |
| `-q`, `--quiet` | Only print warnings and errors. | off |
| `-V`, `--version` | Show the version and exit. | — |
| `-h`, `--help` | Show help and exit. | — |

### Exit codes

| Code | Meaning |
| --- | --- |
| `0` | Every document converted successfully. |
| `1` | At least one document failed, or the arguments could not be honoured. |
| `2` | Usage error (an unknown flag or an invalid choice). |

In batch mode, a failure on one document does not stop the others: everything is attempted
and a summary is printed at the end.

### Use as a library

```python
from docx2pdf import convert

summary = convert("report.docx", "out/", watermark="DRAFT", quality="medium")
print(summary.exit_code, len(summary.succeeded), len(summary.failed))

for result in summary.failed:
    print(result.source, result.error)
```

---

## Conversion engines

### Primary: LibreOffice (headless)

If `soffice` (or `libreoffice`) is found on `PATH` or at a well-known install location, the
tool runs:

```
soffice --headless --convert-to pdf --outdir <tmpdir> <input_file>
```

LibreOffice lays out the document with its own Writer engine, which is a mature Word
implementation, so fidelity is far higher than anything reimplemented here. Each conversion
is given a private, throwaway user profile, so it works even while you have LibreOffice open
on your desktop.

`--watermark`, `--metadata` and `--encrypt` are applied afterwards, so they work with this
engine too.

**Limitation:** `--page-size`, `--margin` and `--orientation` are *ignored* by this engine —
it uses the page setup stored in the document. Applying them would mean rewriting the
`.docx` before handing it over, which this tool deliberately does not do. Use
`--engine python` if you need to force a page geometry. The tool warns you when you combine
these options with the LibreOffice engine, rather than silently ignoring them.

### Fallback: pure Python (`python-docx` + `reportlab`)

Used automatically when LibreOffice is not installed. It parses the WordprocessingML into an
intermediate document model and renders that with `reportlab`.

**Handled well:** paragraphs and headings, run-level formatting, alignment and indentation,
bulleted and numbered lists (including nesting and Word's own numbering formats), tables with
merges and shading, inline images, headers and footers with page-number fields, hyperlinks,
page breaks, document metadata, and automatic font substitution for non-Latin scripts.

**Not reproduced.** These are detected and reported as warnings; the PDF is still produced:

| Feature | Behaviour |
| --- | --- |
| Text boxes | Content is rendered inline, losing its position |
| Floating images with text wrap | Placed inline; text does not wrap around them |
| SmartArt, charts, drawing shapes | Skipped |
| Equations (OMML) | Skipped |
| Embedded OLE objects | Skipped |
| Footnotes and endnotes | Skipped |
| EMF/WMF vector images | Skipped (`reportlab` cannot rasterise them) |
| Multiple sections | The first section's page setup applies to the whole PDF |
| Different first-page / even-page headers | The primary header and footer are used on every page |
| Tracked changes | Insertions are accepted; deletions are omitted |
| Tab stops | Approximated with fixed spacing (except in headers/footers, which use left/centre/right columns) |

A run like this tells you exactly what happened:

```
3/3 documents converted in 1.4s using the python engine.

2 fidelity warnings (the PDF was still produced):
  - charts are not rendered
  - floating images were placed inline; text will not wrap around them
  Install LibreOffice for higher-fidelity conversion.
```

---

## Documented defaults

A few behaviours where a choice had to be made:

- **Page geometry defaults to the document, not to A4.** `--page-size`, `--margin` and
  `--orientation` are unset by default and the document's own setup is used. Forcing A4 would
  silently reflow Letter-sized documents, and the LibreOffice engine cannot honour an override
  anyway — so defaulting to "as authored" is the only behaviour that is consistent across both
  engines. A4 is used only when a document specifies nothing at all.
- **`--output` is a file only when it ends in `.pdf`**, is not an existing directory, and
  exactly one input document was found. Otherwise it is treated as a directory and created if
  needed. Passing a `.pdf` path with multiple inputs is an error rather than a guess.
- **Existing PDFs are overwritten** without prompting.
- **Name collisions are disambiguated, not dropped.** Flattening several directories into one
  output directory can produce two `report.pdf`; the second becomes `report_2.pdf` and a
  warning is logged.
- **Encryption uses AES-256** when the `cryptography` package is available (it is pulled in by
  `pypdf[crypto]` in `requirements.txt`) and falls back to RC4-128 with a warning if not.
- **`~$`-prefixed files are skipped** — those are Word's lock files, not documents.
- **`--password` is prompted for** when `--encrypt` is used without it and the session is
  interactive, so passwords need not go into your shell history. In a non-interactive session
  the missing password is an error instead.

---

## Troubleshooting

**"LibreOffice was not found" when using `--engine libreoffice`**
Install it (see above), or pass `--soffice /path/to/soffice`, or set `DOCX2PDF_SOFFICE`. On
macOS the binary is inside the app bundle:
`/Applications/LibreOffice.app/Contents/MacOS/soffice`.

**"... is not a readable .docx file"**
The file is a legacy `.doc`, an RTF renamed to `.docx`, or corrupt. Open it in Word or
LibreOffice and re-save it as `.docx`. Note that this tool does not read `.doc`.

**"LibreOffice timed out"**
Large or complex documents can take a while, especially on the first run when LibreOffice
builds its profile. Raise the limit with `--timeout 300`, or use `--engine python`.

**"cannot overwrite ...: permission denied"**
The target PDF is open in a viewer that locks it (common with Adobe Reader on Windows). Close
it and retry.

**Text renders as blank boxes or the wrong glyphs**
The Python engine embeds a font that covers your characters, but it can only use fonts that
are installed. On a minimal Linux container, install a broad font family:

```bash
sudo apt install fonts-dejavu fonts-noto-cjk
```

**The layout does not match Word**
Expected with the fallback engine on complex documents — check the fidelity warnings it
prints. Installing LibreOffice is the fix.

**Lists show the wrong numbers**
Numbering is read from the document's `numbering.xml`. If a list was manually typed as literal
text ("1.", "2.") rather than being a real Word list, it is passed through unchanged.

**Nothing is converted from a directory**
Without `-r`, only the top level of a directory is searched. Add `--recursive`.

---

## Development

### Project layout

```
docx2pdf-cli/
├── docx2pdf/
│   ├── cli.py                   # click command, option validation, summary output
│   ├── converter.py             # orchestration: jobs, engine choice, post-processing
│   ├── engines/
│   │   ├── libreoffice_engine.py
│   │   └── python_engine.py
│   ├── parser.py                # .docx  -> DocumentModel   (no reportlab imports)
│   ├── models.py                # the intermediate document model
│   ├── renderer.py              # DocumentModel -> PDF      (no python-docx imports)
│   ├── styles.py                # Word style + font mapping, glyph fallback
│   ├── utils.py                 # paths, units, metadata, images, PDF post-processing
│   └── watermark.py
├── tests/
├── sample_docs/generate_samples.py
├── requirements.txt
├── pyproject.toml
└── setup.py
```

The parser and renderer are deliberately isolated from each other by `models.py`: the parser
never imports `reportlab` and the renderer never imports `python-docx`, so each half can be
tested against hand-built inputs.

### Running the tests

```bash
pip install -r requirements.txt
pip install pytest pytest-cov

pytest                                  # everything
pytest -m "not slow"                    # skip the end-to-end subprocess tests
pytest --cov=docx2pdf --cov-report=term-missing
```

Tests that need a real LibreOffice are marked `libreoffice` and skip themselves when it is not
installed; everything else mocks it, so the suite is deterministic either way.

### Sample documents

```bash
python sample_docs/generate_samples.py            # writes into sample_docs/
python sample_docs/generate_samples.py /tmp/docs  # or anywhere else
```

This produces documents covering headings, formatting, lists, tables, images, page breaks,
headers/footers, Unicode, landscape pages and several edge cases (empty, images-only, very
long paragraphs). The test-suite imports the same builders, so the demo files and the
fixtures cannot drift apart.

```bash
python sample_docs/generate_samples.py
docx2pdf sample_docs/ -o /tmp/pdfs/
```

---

## License

MIT.
