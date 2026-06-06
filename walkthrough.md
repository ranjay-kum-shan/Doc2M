# doc2md — Document-to-Markdown Converter

[doc2md.py](doc2md.py) converts DOCX, PDF, HTML, CSV, and plain-text documents to Markdown while
**preserving all embedded media** — images, screenshots, diagrams, flowcharts, and file
attachments. It can scan a single file or recursively walk a folder tree of mixed formats.

**Runs on Windows, macOS, and Linux.** All Markdown links use forward slashes so output is portable
across operating systems.

## Requirements

- **Python 3.7+**
- `pip install python-docx pymupdf beautifulsoup4`
- **Optional — only for legacy formats** (`.doc`, `.rtf`, `.odt`): [LibreOffice](https://www.libreoffice.org/download/).
  Used in headless mode on Windows/macOS/Linux. On macOS, Apple's built-in `textutil` is used
  automatically instead (no install needed), and it additionally handles `.rtfd`/`.webarchive`.
  Modern `.docx`, `.pdf`, `.html`, `.csv`, and `.txt` need no external tools on any platform.

## Usage

```bash
# Single file (Markdown written next to the source as <name>.md)
python3 doc2md.py report.docx

# Single file to a specific output path
python3 doc2md.py report.docx out/report.md

# Whole folder, recursively, mirroring the structure into an output folder
python3 doc2md.py ./docs -o ./markdown -y

# PDF: render full pages to images so vector diagrams/flowcharts are captured
python3 doc2md.py manual.pdf --pdf-page-images -y

# Convert a tree AND gather every resulting .md into BOTH a flat master folder
# and a structure-preserving mirror, in one command
python3 doc2md.py ./docs --collect-md ./collected/master --collect-tree ./collected/structured -y

# Just gather .md files that already exist (no conversion)
python3 doc2md.py ./docs --collect-md ./all_markdown --collect-only -y
```

### Options
| Flag | Description |
| --- | --- |
| `-o`, `--out-dir` | Write Markdown into this folder, mirroring the source tree. |
| `-r` / `--no-recursive` | Recurse into subfolders (recursion is on by default). |
| `--media-dir` | Override where extracted media is written (default: `<name>_media` next to each output). |
| `--pdf-page-images` | Render each PDF page to a PNG (captures vector flowcharts/diagrams that embedded-image extraction misses). |
| `--collect-md DIR` | Gather **all** `.md` into one **flat "master"** folder (every document in one place). |
| `--collect-tree DIR` | Gather **all** `.md` into a folder that **preserves the original sub-folder structure** (a mirror). |
| `--collect-only` | Skip conversion; only gather existing `.md` files into the `--collect-*` folder(s). |
| `--no-collect-media` | When collecting, copy only the `.md` files, not their media folders. |
| `-y`, `--overwrite` | Overwrite existing `.md` files without prompting (also applies to collection). |

### Gathering Markdown into one place
The tool can collect every `.md` from all folders and subfolders into **two complementary layouts**,
either of which can be used alone or together in a single run:

- **`--collect-md DIR` — flat master folder:** all documents in one place. Name clashes (e.g. two
  `report.md` in different subfolders) are resolved automatically — the second becomes
  `<parentfolder>_report.md`, with its media folder and image links renamed to match.
- **`--collect-tree DIR` — structure-preserving mirror:** the original sub-folder hierarchy is
  recreated under `DIR`, so no renaming is needed and every file lands at its familiar relative path.

Both layouts:
- Copy each file's sibling `<name>_media/` folder alongside it, so **image links keep working**
  (use `--no-collect-media` to copy only the `.md` files).
- Are **deterministic and idempotent:** a given source always maps to the same destination, so
  re-running with `-y` refreshes in place instead of piling up duplicates. Without `-y`, existing
  files are left untouched.
- **Never ingest each other or themselves** — a collection folder placed inside the scanned tree is
  automatically excluded from the scan.

Use `--collect-only` to gather pre-existing Markdown without converting anything, or combine it with
a normal run to convert and gather in one step (gathers from `-o` if given, else the source tree).

Each document gets its own `<name>_media/` folder so images from different files never collide.
Media links in the Markdown always use forward slashes, so they work on every OS.

## Supported Inputs
- **Word:** `.docx` (native, all platforms), plus legacy `.doc`, `.rtf`, `.odt` via LibreOffice on
  any OS. macOS additionally handles `.rtfd`, `.webarchive` via `textutil`.
- **PDF:** `.pdf` (text + embedded images; optional full-page rendering for vector graphics).
- **Web:** `.html`, `.htm` (local, embedded `data:` URI, and remote images all handled).
- **Tabular / text:** `.csv` (rendered as a Markdown table), `.txt`, `.md`.

---

## Media Handling (what gets captured)

| Source | Images in body | Images in table cells | Header/footer logos | Screenshots / pasted (legacy VML) | Attachments (OLE) | Hyperlinks | Vector diagrams |
| --- | --- | --- | --- | --- | --- | --- | --- |
| DOCX / DOC / RTF | ✅ | ✅ | ✅ | ✅ | ✅ | ✅ | rasterized by source app |
| PDF | ✅ | ✅ (as page text/images) | n/a | ✅ | ✅ (linked) | ✅ | ✅ with `--pdf-page-images` |
| HTML | ✅ | ✅ | n/a | n/a | n/a | ✅ | ✅ (whatever is in the page) |

---

## Improvements Made in This Review

The tool was reviewed and the following media-loss bugs and robustness issues were fixed and
verified with test fixtures.

### Media capture (primary goal)
1. **Images inside DOCX table cells** were previously dropped (only `cell.text` was read). They are
   now extracted and rendered inline within the table cell.
2. **Legacy VML images** (`<w:pict>` / `<v:imagedata>`) — common in pasted screenshots and in `.doc`
   files converted by `textutil` — are now captured, not just modern DrawingML images.
3. **Header / footer media** (logos, banners) is now extracted, resolving relationships against the
   correct header/footer part (a previous attempt mis-resolved these against the main document part
   and pulled in the wrong file). Each physical image is de-duplicated and written once.
4. **HTML images are now localized:** local image files are copied into the media folder, `data:`
   URIs are decoded to files, and remote URLs are left intact — so links survive being relocated
   with `-o`. (Previously the media arguments were ignored entirely for HTML.)
5. **PDF vector diagrams/flowcharts** can now be captured with `--pdf-page-images`, which renders
   each page; embedded raster images are also de-duplicated across pages.

### Correctness & robustness
6. **Hyperlinks** in DOCX are preserved as `[text](url)` (previously dropped, because hyperlink runs
   are not returned by `paragraph.runs`).
7. **Markdown paths use forward slashes** for cross-platform validity.
8. **PDF documents are closed** after processing; the same image isn't re-extracted per page.
9. **Self-overwrite guard:** an input is never converted onto itself (e.g. an existing `.md` picked
   up by a directory scan), preventing source clobbering.
10. **CSV** is rendered as a proper Markdown table instead of copied raw.
11. **Media folders are kept tidy:** auto-derived `<name>_media` folders are refreshed on re-run so
    duplicates don't accumulate, and empty media folders are pruned. A user-specified single-file
    `--media-dir` is never auto-cleared (it could point at an unrelated location).
12. Robust media extraction: bytes are pulled from python-docx first, with a raw-zip fallback;
    embedded and externally linked parts are both handled.

### Cross-platform support (Windows / macOS / Linux)
13. **Legacy formats now convert on any OS** via LibreOffice headless (auto-detected on `PATH` or in
    standard install locations). macOS keeps using the built-in `textutil` (no install needed), which
    also handles Apple-only `.rtfd`/`.webarchive`. A private LibreOffice profile is used so conversion
    works even if the app is already open, with a clear "install LibreOffice" message if it's missing.
14. **No macOS-only assumptions in the core path:** Markdown links use forward slashes everywhere;
    the AppleScript permission/elevation pop-up is macOS-only and degrades to a plain advisory message
    on Windows/Linux; temp files use a fresh OS temp directory and are always cleaned up.

### Preserved from the original tool
- Recursive directory scanning with structure mirroring (`-o`).
- The macOS permission/elevation pop-up flow for non-writable output locations (other OSes get a
  plain advisory listing the non-writable paths).

---

## Verification

All scenarios below were exercised against generated fixtures:

- DOCX with a body image **and** an image inside a table cell → both extracted; the cell renders
  `![image1.png](sample_media/image1.png)`.
- DOCX with a real hyperlink and a header logo → `[the website](https://example.com)` preserved and
  the header logo extracted as the correct `image1.png`.
- HTML with a local image, a base64 `data:` URI image, a remote image, and an in-cell image,
  converted with `-o` → local/embedded images copied into `page_media/`, remote URL untouched.
- PDF with an embedded raster image and a vector flowchart → embedded image extracted by default;
  the vector flowchart captured with `--pdf-page-images`.
- CSV with quoted commas → rendered as a clean Markdown table.
- Re-running with `-y` → media folder stays clean (no `image1_1.png` duplicates).
- No-media document → empty media folder pruned.
- Full recursive folder conversion into a clean `-o` directory → structure mirrored, 0 failures.
- `--collect-md` (flat master) → all `.md` in one folder; colliding `report.md` files renamed to
  `inner_report.md` with media folder + links rewritten to match.
- `--collect-tree` (structure mirror) → original `A/`, `B/inner/` hierarchy recreated with media
  folders kept as siblings and links unchanged.
- Both layouts in one command → produced together; each excludes the other (and itself) even when
  nested inside the scanned tree; re-running with `-y` is idempotent (no duplicates); without `-y`
  existing files are skipped; `--no-collect-media` copies only the `.md` files.
- Cross-platform legacy conversion → macOS `textutil` path verified end-to-end (bold preserved, temp
  dir cleaned up); simulated Linux/Windows runs confirmed the LibreOffice command (with private
  profile), the "LibreOffice not found" guidance message, no temp-dir leakage on failure, and correct
  Windows `file:///C:/...` profile URI construction.

> Note on legacy `.rtf`: macOS `textutil`'s own DOCX→RTF export is lossy for embedded images, so a
> round-tripped RTF may legitimately contain no images to extract. RTF files that natively contain
> images convert their media normally.
