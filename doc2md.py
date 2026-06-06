#!/usr/bin/env python3
import os
import sys
import argparse
import zipfile
import subprocess
import tempfile
import base64
import mimetypes
import re
import shutil
import csv as csv_module

# Optional dependency check functions
def check_docx():
    try:
        import docx
        return True
    except ImportError:
        return False

def check_pdf():
    try:
        import fitz
        return True
    except ImportError:
        return False

def check_html():
    try:
        from bs4 import BeautifulSoup
        return True
    except ImportError:
        return False

def escape_pipe(text):
    return text.replace('|', '\\|').replace('\n', ' ').strip()

def posix_join(*parts):
    """Join path parts and always use forward slashes (valid in Markdown links on all OSes)."""
    return os.path.join(*parts).replace(os.sep, '/')

def prepare_media_dir(media_dir, clear=False):
    """Ensure the media directory exists. When `clear` is set (auto-derived folders only),
    remove stale top-level files first so repeated runs don't accumulate duplicates."""
    if clear and os.path.isdir(media_dir):
        for entry in os.listdir(media_dir):
            p = os.path.join(media_dir, entry)
            try:
                if os.path.isfile(p) or os.path.islink(p):
                    os.remove(p)
            except Exception:
                pass
    if not os.path.exists(media_dir):
        os.makedirs(media_dir)

# --- DOCX Conversion Logic ---
def convert_docx(input_path, output_path, media_dir, media_rel_path, clear_media=False):
    if not check_docx():
        print("Error: 'python-docx' library is required to convert Word documents.")
        print("Please install it using: pip install python-docx")
        sys.exit(1)

    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    from docx.text.run import Run
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.oxml.ns import qn
    try:
        from docx.text.hyperlink import Hyperlink  # python-docx >= 0.8.11 (modern API)
    except Exception:
        Hyperlink = None

    doc = Document(input_path)
    md_content = []

    # Ensure media directory exists (created up-front; pruned later if it stays empty)
    prepare_media_dir(media_dir, clear=clear_media)

    extracted_cache = {}   # media-part key -> markdown path (so each physical part is written once)
    emitted_keys = set()   # media keys already rendered (to dedupe repeated header/footer logos)

    # --- Media extraction helpers ---
    def resolve_rel(rid, part, want_attachment=False):
        """Extract a related part (image/OLE) to the media dir, resolving rId against the OWNING part
        (body, header, footer, ... each have their own relationships).
        Returns (display_name, markdown_path, key) or None. Handles embedded and external parts."""
        try:
            rels = part.rels
        except Exception:
            return None
        if not rid or rid not in rels:
            return None
        rel = rels[rid]
        # External / linked media (e.g. r:link) -> reference the original target directly
        if getattr(rel, "is_external", False):
            url = rel.target_ref
            return (os.path.basename(url) or url, url, "ext::" + url)

        # Key media by the physical part name so the same image used in body + header is written once
        try:
            target_part = rel.target_part
            key = str(target_part.partname)
        except Exception:
            target_part = None
            key = str(getattr(part, "partname", "")) + "::" + rel.target_ref

        if key in extracted_cache:
            path = extracted_cache[key]
            return (os.path.basename(path), path, key)

        target = rel.target_ref
        filename = os.path.basename(target)
        # Avoid clobbering a different part that happens to share a basename
        target_path = os.path.join(media_dir, filename)
        stem, ext = os.path.splitext(filename)
        dedupe = 1
        while os.path.exists(target_path):
            filename = f"{stem}_{dedupe}{ext}"
            target_path = os.path.join(media_dir, filename)
            dedupe += 1

        # Preferred: pull bytes straight from python-docx (robust to part naming)
        data = None
        if target_part is not None:
            try:
                data = target_part.blob
            except Exception:
                data = None
        # Fallback: read raw bytes from the .docx zip archive
        if data is None:
            try:
                with zipfile.ZipFile(input_path, 'r') as z:
                    names = z.namelist()
                    for prefix in ("word/", ""):
                        full_zip_path = (prefix + target).replace("//", "/")
                        if full_zip_path in names:
                            data = z.read(full_zip_path)
                            break
            except Exception as e:
                print(f"Warning: failed to read media '{filename}' from archive: {e}")

        if data is None:
            kind = "attachment" if want_attachment else "image"
            print(f"Warning: could not extract {kind} '{filename}' (rId {rid}).")
            return None

        try:
            with open(target_path, 'wb') as fh:
                fh.write(data)
        except Exception as e:
            print(f"Warning: failed to write media '{filename}': {e}")
            return None

        md_path = posix_join(media_rel_path, filename)
        extracted_cache[key] = md_path
        return (filename, md_path, key)

    def asset_snippets(element, part, inline=False, skip_emitted=False):
        """Collect markdown for every image / attachment found anywhere under an XML element.
        Covers modern drawings (<a:blip>), legacy VML images (<v:imagedata>) and OLE objects.
        `part` is the owning part whose relationships the rIds resolve against."""
        out = []

        def emit(rid, want_attachment):
            res = resolve_rel(rid, part, want_attachment=want_attachment)
            if not res:
                return
            name, path, key = res
            if skip_emitted and key in emitted_keys:
                return
            emitted_keys.add(key)
            if want_attachment:
                out.append(f"[Attachment: {name}]({path})" if inline else f"[Attachment: {name}]({path})\n\n")
            else:
                out.append(f"![{name}]({path})" if inline else f"![{name}]({path})\n\n")

        # Modern images (DrawingML); a:blip carries r:embed (embedded) or r:link (linked)
        for blip in element.xpath('.//*[local-name()="blip"]'):
            emit(blip.get(qn('r:embed')) or blip.get(qn('r:link')), False)
        # Legacy VML images / pasted screenshots (<v:imagedata r:id=...>)
        for imdata in element.xpath('.//*[local-name()="imagedata"]'):
            emit(imdata.get(qn('r:id')), False)
        # OLE objects / embedded file attachments
        for ole in element.xpath('.//*[local-name()="OLEObject"]'):
            emit(ole.get(qn('r:id')), True)
        return out

    # --- Text helpers ---
    def process_run(run):
        text = run.text
        if not text:
            return ""
        is_bold = run.bold
        is_italic = run.italic
        leading_spaces = len(text) - len(text.lstrip())
        trailing_spaces = len(text) - len(text.rstrip())
        clean_text = text.strip()
        if not clean_text:
            return text
        if is_bold:
            clean_text = f"**{clean_text}**"
        if is_italic:
            clean_text = f"*{clean_text}*"
        return " " * leading_spaces + clean_text + " " * trailing_spaces

    def render_inline(paragraph):
        """Render a paragraph's inline content as markdown, preserving hyperlinks."""
        parts = []
        contents = None
        try:
            contents = list(paragraph.iter_inner_content())
        except Exception:
            contents = None
        if contents is None:
            return "".join(process_run(r) for r in paragraph.runs)
        for item in contents:
            if isinstance(item, Run):
                parts.append(process_run(item))
            elif Hyperlink is not None and isinstance(item, Hyperlink):
                inner = "".join(process_run(r) for r in item.runs).strip()
                addr = item.address
                if addr and inner:
                    parts.append(f"[{inner}]({addr})")
                else:
                    parts.append(inner)
        return "".join(parts)

    def process_paragraph(paragraph):
        style_name = paragraph.style.name if paragraph.style else ""
        asset_mds = asset_snippets(paragraph._p, doc.part, inline=False)
        text = render_inline(paragraph)

        if not text.strip():
            if asset_mds:
                return "".join(asset_mds)
            return "\n"

        outline_level = getattr(paragraph.paragraph_format, 'outline_level', None)
        p_text = ""
        if outline_level is not None:
            level = outline_level + 1
            p_text = f"{'#' * level} {text.strip()}\n\n"
        elif style_name.startswith('Heading'):
            try:
                level = int(style_name.replace('Heading', '').strip())
            except ValueError:
                level = 1
            p_text = f"{'#' * level} {text.strip()}\n\n"
        elif 'List Bullet' in style_name:
            p_text = f"- {text.strip()}\n"
        elif 'List Number' in style_name:
            p_text = f"1. {text.strip()}\n"
        else:
            p_text = f"{text.strip()}\n\n"

        if asset_mds:
            p_text = p_text + "".join(asset_mds)

        return p_text

    def process_table(table):
        md_rows = []
        num_cols = len(table.columns)
        if num_cols == 0:
            return ""

        for i, row in enumerate(table.rows):
            cells = []
            for cell in row.cells:
                # Render cell text (with hyperlinks) and keep any embedded media inline so
                # images inside table cells are not lost.
                cell_text = " ".join(
                    render_inline(p).strip() for p in cell.paragraphs if render_inline(p).strip()
                )
                cell_md = escape_pipe(cell_text)
                inline_assets = asset_snippets(cell._tc, doc.part, inline=True)
                if inline_assets:
                    joined = " ".join(inline_assets)
                    cell_md = (cell_md + " " + joined).strip() if cell_md else joined
                cells.append(cell_md)
            md_row = "| " + " | ".join(cells) + " |"
            md_rows.append(md_row)
            if i == 0:
                sep_row = "| " + " | ".join(["---"] * num_cols) + " |"
                md_rows.append(sep_row)

        return "\n" + "\n".join(md_rows) + "\n\n"

    # Iterate through top-level body elements
    for child in doc.element.body:
        if isinstance(child, CT_P):
            p = Paragraph(child, doc)
            md_content.append(process_paragraph(p))
        elif isinstance(child, CT_Tbl):
            t = Table(child, doc)
            md_content.append(process_table(t))

    # Capture header/footer media (logos, banners) that isn't already in the body.
    header_footer_assets = []
    try:
        for section in doc.sections:
            for hf in (section.header, section.footer,
                       getattr(section, 'first_page_header', None),
                       getattr(section, 'first_page_footer', None),
                       getattr(section, 'even_page_header', None),
                       getattr(section, 'even_page_footer', None)):
                if hf is None:
                    continue
                try:
                    el = hf._element
                    hf_part = hf.part
                except Exception:
                    continue
                header_footer_assets.extend(asset_snippets(el, hf_part, inline=False, skip_emitted=True))
    except Exception as e:
        print(f"Warning: could not scan headers/footers for media: {e}")

    if header_footer_assets:
        md_content.append("\n---\n\n## Document Media (headers & footers)\n\n")
        md_content.extend(header_footer_assets)

    # Format lists cleanly
    final_content = []
    in_list = False
    for item in md_content:
        is_list_item = item.startswith('- ') or item.startswith('1. ')
        if is_list_item:
            in_list = True
            final_content.append(item)
        else:
            if in_list:
                in_list = False
                final_content.append("\n")
            final_content.append(item)

    with open(output_path, 'w', encoding='utf-8') as f:
        f.write("".join(final_content))

    # Remove the media folder if nothing was extracted, to avoid empty clutter.
    try:
        if os.path.isdir(media_dir) and not os.listdir(media_dir):
            os.rmdir(media_dir)
    except Exception:
        pass

    print(f"Converted DOCX to Markdown: {output_path}")

# --- PDF Conversion Logic ---
def convert_pdf(input_path, output_path, media_dir, media_rel_path, render_pages=False, clear_media=False):
    if not check_pdf():
        print("Error: 'PyMuPDF' (fitz) library is required to convert PDF files.")
        print("Please install it using: pip install pymupdf")
        sys.exit(1)

    import fitz

    doc = fitz.open(input_path)
    md_content = []

    prepare_media_dir(media_dir, clear=clear_media)

    seen_xrefs = {}  # xref -> markdown path, so a repeated image is extracted once
    wrote_media = False

    print(f"Processing PDF with {len(doc)} pages..."
          + (" (rendering full pages to capture vector diagrams/flowcharts)" if render_pages else ""))
    try:
        for page_num in range(len(doc)):
            page = doc[page_num]
            md_content.append(f"## Page {page_num + 1}\n\n")

            # Extract page text
            text = page.get_text("text")
            if text.strip():
                md_content.append(text + "\n\n")

            if render_pages:
                # Render the whole page (captures vector diagrams, flowcharts, screenshots, etc.)
                try:
                    pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
                    img_name = f"pdf_page_{page_num + 1}.png"
                    pix.save(os.path.join(media_dir, img_name))
                    wrote_media = True
                    md_content.append(f"![Page {page_num + 1}]({posix_join(media_rel_path, img_name)})\n\n")
                except Exception as e:
                    print(f"Warning: failed to render page {page_num + 1}: {e}")
            else:
                # Extract embedded raster images, de-duplicating by xref across pages
                image_list = page.get_images(full=True)
                for img_idx, img in enumerate(image_list):
                    xref = img[0]
                    if xref in seen_xrefs:
                        md_content.append(f"![Image]({seen_xrefs[xref]})\n\n")
                        continue
                    try:
                        base_image = doc.extract_image(xref)
                        image_bytes = base_image["image"]
                        image_ext = base_image["ext"]

                        img_name = f"pdf_page_{page_num + 1}_img_{img_idx + 1}.{image_ext}"
                        img_path = os.path.join(media_dir, img_name)
                        with open(img_path, 'wb') as img_f:
                            img_f.write(image_bytes)
                        wrote_media = True

                        rel_md_path = posix_join(media_rel_path, img_name)
                        seen_xrefs[xref] = rel_md_path
                        md_content.append(f"![Image]({rel_md_path})\n\n")
                    except Exception as e:
                        print(f"Warning: Failed to extract PDF image at index {img_idx} on page {page_num + 1}: {e}")
    finally:
        doc.close()

    with open(output_path, 'w', encoding='utf-8') as f:
        f.write("".join(md_content))

    if not wrote_media:
        try:
            if os.path.isdir(media_dir) and not os.listdir(media_dir):
                os.rmdir(media_dir)
        except Exception:
            pass

    print(f"Converted PDF to Markdown: {output_path}")

# --- HTML Conversion Logic ---
def convert_html(input_path, output_path, media_dir, media_rel_path, clear_media=False):
    if not check_html():
        print("Error: 'beautifulsoup4' library is required to convert HTML files.")
        print("Please install it using: pip install beautifulsoup4")
        sys.exit(1)

    from bs4 import BeautifulSoup, NavigableString

    with open(input_path, 'r', encoding='utf-8', errors='ignore') as f:
        html_content = f.read()

    soup = BeautifulSoup(html_content, 'html.parser')
    input_dir = os.path.dirname(os.path.abspath(input_path))

    media_state = {"created": False, "count": 0}

    def ensure_media_dir():
        if not media_state["created"]:
            prepare_media_dir(media_dir, clear=clear_media)
            media_state["created"] = True

    def localize_img_src(src):
        """Copy/decode local & data-URI images into the media dir; leave remote URLs untouched.
        Returns a markdown-ready src."""
        if not src:
            return src
        src = src.strip()
        # data: URI -> decode to a file
        if src.startswith('data:'):
            try:
                header, b64data = src.split(',', 1)
                meta = header[5:]  # strip 'data:'
                mime = meta.split(';')[0] if meta else 'application/octet-stream'
                is_b64 = ';base64' in meta
                ext = mimetypes.guess_extension(mime) or '.bin'
                ensure_media_dir()
                media_state["count"] += 1
                fn = f"html_embedded_{media_state['count']}{ext}"
                raw = base64.b64decode(b64data) if is_b64 else b64data.encode('utf-8', 'ignore')
                with open(os.path.join(media_dir, fn), 'wb') as fh:
                    fh.write(raw)
                return posix_join(media_rel_path, fn)
            except Exception as e:
                print(f"Warning: failed to decode embedded HTML image: {e}")
                return src
        # Remote URL (http/https/ftp/etc.) -> keep as-is
        if re.match(r'^[a-zA-Z][a-zA-Z0-9+.\-]*://', src) or src.startswith('//'):
            return src
        # Local path (relative to the HTML file, or absolute) -> copy into media dir
        candidate = src if os.path.isabs(src) else os.path.join(input_dir, src)
        if os.path.isfile(candidate):
            try:
                ensure_media_dir()
                fn = os.path.basename(candidate)
                shutil.copy2(candidate, os.path.join(media_dir, fn))
                return posix_join(media_rel_path, fn)
            except Exception as e:
                print(f"Warning: failed to copy HTML image '{candidate}': {e}")
        return src

    def convert_element(element):
        if isinstance(element, NavigableString):
            return element.string if element.string else ""

        tag = element.name
        if not tag:
            return ""

        if tag in ['script', 'style', 'head', 'meta', 'link', 'noscript']:
            return ""

        inner_md = "".join(convert_element(child) for child in element.children)

        if tag in ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
            level = int(tag[1])
            return f"\n\n{'#' * level} {inner_md.strip()}\n\n"
        elif tag == 'p':
            return f"\n\n{inner_md.strip()}\n\n"
        elif tag in ['strong', 'b']:
            return f"**{inner_md.strip()}**"
        elif tag in ['em', 'i']:
            return f"*{inner_md.strip()}*"
        elif tag == 'code':
            return f"`{inner_md.strip()}`"
        elif tag == 'pre':
            return f"\n```\n{inner_md.strip()}\n```\n"
        elif tag == 'a':
            href = element.get('href', '')
            return f"[{inner_md.strip()}]({href})"
        elif tag == 'img':
            src = localize_img_src(element.get('src', ''))
            alt = element.get('alt', 'Image')
            return f"![{alt}]({src})"
        elif tag == 'br':
            return "\n"
        elif tag == 'li':
            parent = element.parent.name if element.parent else ''
            prefix = "1. " if parent == 'ol' else "- "
            return f"{prefix}{inner_md.strip()}\n"
        elif tag in ['ul', 'ol']:
            return f"\n{inner_md}\n"
        elif tag == 'table':
            rows = []
            for tr in element.find_all('tr'):
                cols = []
                for cell in tr.find_all(['td', 'th']):
                    # Preserve images inside cells (inline), not just text
                    img_md = "".join(
                        f"![{img.get('alt', 'Image')}]({localize_img_src(img.get('src', ''))})"
                        for img in cell.find_all('img')
                    )
                    cell_text = cell.get_text().strip().replace('|', '\\|').replace('\n', ' ')
                    combined = (cell_text + " " + img_md).strip() if img_md else cell_text
                    cols.append(combined)
                if cols:
                    rows.append(cols)
            if not rows:
                return ""
            num_cols = max(len(r) for r in rows)
            md_table = []
            header = rows[0] + [""] * (num_cols - len(rows[0]))
            md_table.append("| " + " | ".join(header) + " |")
            md_table.append("| " + " | ".join(["---"] * num_cols) + " |")
            for row in rows[1:]:
                row_extended = row + [""] * (num_cols - len(row))
                md_table.append("| " + " | ".join(row_extended) + " |")
            return "\n\n" + "\n".join(md_table) + "\n\n"
        elif tag in ['div', 'section', 'article', 'body']:
            return inner_md
        else:
            return inner_md

    body_or_root = soup.body if soup.body else soup
    markdown = convert_element(body_or_root)
    # Collapse excessive blank lines
    markdown = re.sub(r'\n{3,}', '\n\n', markdown)

    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(markdown)
    print(f"Converted HTML to Markdown: {output_path}")

# --- CSV Conversion Logic ---
def convert_csv(input_path, output_path):
    rows = []
    try:
        with open(input_path, newline='', encoding='utf-8', errors='ignore') as f:
            for row in csv_module.reader(f):
                rows.append(row)
    except Exception as e:
        print(f"Warning: could not parse CSV '{input_path}': {e}. Copying as plain text.")
        return convert_txt(input_path, output_path)

    if not rows:
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write("")
        print(f"Converted (empty) CSV to Markdown: {output_path}")
        return

    num_cols = max(len(r) for r in rows)

    def fmt(row):
        row = list(row) + [""] * (num_cols - len(row))
        return "| " + " | ".join(escape_pipe(c) for c in row) + " |"

    md = [fmt(rows[0]), "| " + " | ".join(["---"] * num_cols) + " |"]
    for r in rows[1:]:
        md.append(fmt(r))

    with open(output_path, 'w', encoding='utf-8') as f:
        f.write("\n".join(md) + "\n")
    print(f"Converted CSV to Markdown table: {output_path}")

# --- Text Conversion Logic ---
def convert_txt(input_path, output_path):
    with open(input_path, 'r', encoding='utf-8', errors='ignore') as f:
        content = f.read()
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(content)
    print(f"Copied plain text file to: {output_path}")


# --- Helper functions for recursive scanning, old formats, and permissions ---

def scan_directory(input_dir, recursive=True):
    # Supported formats including old ones
    supported_extensions = {
        '.docx', '.doc', '.rtf', '.odt', '.rtfd', '.webarchive',
        '.pdf', '.html', '.htm', '.txt', '.csv', '.md'
    }
    scanned_files = []
    if recursive:
        for root, dirs, files in os.walk(input_dir):
            for file in files:
                ext = os.path.splitext(file.lower())[1]
                if ext in supported_extensions:
                    scanned_files.append(os.path.join(root, file))
    else:
        for file in os.listdir(input_dir):
            path = os.path.join(input_dir, file)
            if os.path.isfile(path):
                ext = os.path.splitext(file.lower())[1]
                if ext in supported_extensions:
                    scanned_files.append(path)
    return sorted(scanned_files)

def find_libreoffice():
    """Locate a LibreOffice/OpenOffice headless binary on Windows, macOS, or Linux.
    Returns the executable path, or None if not found."""
    # On PATH under any of the common names
    for name in ("soffice", "libreoffice", "soffice.bin"):
        path = shutil.which(name)
        if path:
            return path
    # Common fixed install locations per OS
    candidates = []
    if sys.platform == 'darwin':
        candidates.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    elif sys.platform.startswith('win'):
        for base in (os.environ.get("ProgramFiles", r"C:\Program Files"),
                     os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")):
            if base:
                candidates.append(os.path.join(base, "LibreOffice", "program", "soffice.exe"))
    else:  # Linux / other Unix
        candidates += [
            "/usr/bin/soffice", "/usr/local/bin/soffice",
            "/usr/bin/libreoffice", "/usr/local/bin/libreoffice",
            "/opt/libreoffice/program/soffice", "/snap/bin/libreoffice",
        ]
    for c in candidates:
        if c and os.path.exists(c):
            return c
    return None

def _convert_with_textutil(input_path, out_dir):
    """macOS-only fast path. Returns the produced .docx path."""
    base_no_ext = os.path.splitext(os.path.basename(input_path))[0]
    out_path = os.path.join(out_dir, f"{base_no_ext}.docx")
    cmd = ["textutil", "-convert", "docx", "-output", out_path, input_path]
    try:
        subprocess.run(cmd, check=True, capture_output=True, text=True)
    except subprocess.CalledProcessError as e:
        raise RuntimeError(f"textutil conversion failed: {e.stderr.strip() if e.stderr else str(e)}")
    if not os.path.exists(out_path):
        raise FileNotFoundError(f"textutil produced no output for '{input_path}'")
    return out_path

def _convert_with_libreoffice(soffice, input_path, out_dir):
    """Cross-platform conversion via LibreOffice headless. Returns the produced .docx path."""
    # A private user-profile dir lets us convert even if the user has LibreOffice open.
    profile_dir = os.path.join(out_dir, "lo_profile")
    profile_uri = "file:///" + profile_dir.replace("\\", "/").lstrip("/")
    cmd = [
        soffice, "--headless", "--norestore", "--nolockcheck",
        f"-env:UserInstallation={profile_uri}",
        "--convert-to", "docx", "--outdir", out_dir, input_path,
    ]
    try:
        subprocess.run(cmd, check=True, capture_output=True, text=True, timeout=180)
    except subprocess.CalledProcessError as e:
        raise RuntimeError(f"LibreOffice conversion failed: {e.stderr.strip() if e.stderr else str(e)}")
    except subprocess.TimeoutExpired:
        raise RuntimeError("LibreOffice conversion timed out (is another headless instance stuck?).")
    base_no_ext = os.path.splitext(os.path.basename(input_path))[0]
    out_path = os.path.join(out_dir, f"{base_no_ext}.docx")
    if not os.path.exists(out_path):
        raise FileNotFoundError(f"LibreOffice produced no output for '{input_path}'")
    return out_path

def convert_old_format_to_docx(input_path):
    """Convert legacy formats (.doc, .rtf, .odt, and on macOS .rtfd/.webarchive) to .docx.

    Cross-platform: uses LibreOffice headless on Windows/Linux/macOS. On macOS, Apple's built-in
    `textutil` is preferred (no install needed and it also handles .rtfd/.webarchive).
    The returned .docx lives in a fresh temp directory which the caller is responsible for removing.
    """
    work_dir = tempfile.mkdtemp(prefix="doc2md_")
    ext = os.path.splitext(input_path.lower())[1]
    apple_only = ext in ('.rtfd', '.webarchive')
    try:
        # macOS: textutil is always present and handles Apple-specific formats.
        if sys.platform == 'darwin' and shutil.which("textutil"):
            return _convert_with_textutil(input_path, work_dir)

        soffice = find_libreoffice()
        if soffice and not apple_only:
            return _convert_with_libreoffice(soffice, input_path, work_dir)

        # Nothing suitable available -> clean up and explain how to enable this format.
        shutil.rmtree(work_dir, ignore_errors=True)
        if apple_only:
            raise RuntimeError(
                f"'{ext}' is a macOS-specific format and can only be converted on macOS.")
        raise RuntimeError(
            f"Converting '{ext}' files requires LibreOffice, which was not found.\n"
            "  - Windows/macOS: install from https://www.libreoffice.org/download/\n"
            "  - Linux (Debian/Ubuntu): sudo apt install libreoffice\n"
            "  - Linux (Fedora): sudo dnf install libreoffice\n"
            "Then ensure 'soffice' is on your PATH (or installed in the default location).")
    except Exception:
        shutil.rmtree(work_dir, ignore_errors=True)
        raise

def check_write_permissions(output_paths):
    """
    Returns a list of unique parent directories or files that do not have write permission.
    """
    non_writable = set()
    for path in output_paths:
        if os.path.exists(path):
            if not os.access(path, os.W_OK):
                non_writable.add(path)
        else:
            # Check the closest existing parent directory
            parent = os.path.dirname(path)
            while parent and not os.path.exists(parent):
                parent = os.path.dirname(parent)
            if parent and not os.access(parent, os.W_OK):
                non_writable.add(parent)
    return sorted(list(non_writable))

def grant_permissions_via_popup(paths):
    """
    Triggers an AppleScript GUI pop-up to prompt for permission and elevate privileges to chmod the paths.
    """
    if sys.platform != 'darwin':
        return False

    paths_str = "\n".join(paths[:5])
    if len(paths) > 5:
        paths_str += f"\n... and {len(paths) - 5} more locations."

    message = (
        f"The doc2md script requires write permission for the following locations:\\n\\n"
        f"{paths_str}\\n\\n"
        "Click 'Grant Permission' to authorize write access."
    )
    message_escaped = message.replace('"', '\\"')

    # Show user dialog box to confirm
    script = f'display dialog "{message_escaped}" with title "Permission Required" buttons {{"Cancel", "Grant Permission"}} default button "Grant Permission" with icon caution'

    try:
        res = subprocess.run(["osascript", "-e", script], capture_output=True, text=True)
        if "Grant Permission" in res.stdout:
            # Construct a chmod command for elevated shell execution
            quoted_paths = " ".join(f"'{p}'" for p in paths)
            elevated_cmd = f'do shell script "chmod -R u+rw {quoted_paths}" with administrator privileges'

            print("Requesting administrator privileges to update permissions via system pop-up...")
            elevated_res = subprocess.run(["osascript", "-e", elevated_cmd], capture_output=True, text=True)
            if elevated_res.returncode == 0:
                print("Permissions successfully updated!")
                return True
            else:
                print(f"Privilege elevation failed: {elevated_res.stderr.strip() if elevated_res.stderr else 'Unknown error'}")
                return False
        else:
            print("Permission request cancelled by user.")
            return False
    except Exception as e:
        print(f"Failed to display AppleScript permission dialog: {e}")
        return False


def _scan_md_files(scan_root, recursive, exclude_dirs):
    """Return a sorted list of .md files under scan_root, never descending into excluded dirs."""
    exclude = {os.path.abspath(d) for d in exclude_dirs}
    md_files = []
    if recursive:
        for root, dirs, files in os.walk(scan_root):
            dirs[:] = [d for d in dirs if os.path.abspath(os.path.join(root, d)) not in exclude]
            for f in files:
                if f.lower().endswith('.md'):
                    md_files.append(os.path.join(root, f))
    else:
        for f in os.listdir(scan_root):
            p = os.path.join(scan_root, f)
            if os.path.isfile(p) and f.lower().endswith('.md'):
                md_files.append(p)
    return sorted(p for p in md_files if os.path.dirname(os.path.abspath(p)) not in exclude)


def collect_markdown(scan_root, dest_dir, recursive=True, include_media=True, overwrite=False,
                     flatten=True, exclude_dirs=None):
    """Copy every .md file under scan_root into dest_dir, bringing each file's sibling
    '<name>_media' folder along so image links keep working.

    flatten=True  -> a flat "master" folder with all documents in one place. Name collisions
                     between sources are resolved deterministically (parent-folder prefix / numeric
                     suffix) and the renamed file's media folder + links are rewritten to match.
    flatten=False -> a mirror that preserves the original sub-folder structure (no renaming needed,
                     since relative paths are already unique).

    Re-running is idempotent. An existing destination file is replaced only when overwrite is set.
    exclude_dirs lists folders to skip while scanning (e.g. the other collection target).
    Returns the number of files collected."""
    scan_root = os.path.abspath(scan_root)
    dest_dir = os.path.abspath(dest_dir)
    exclude_dirs = set(exclude_dirs or [])
    exclude_dirs.add(dest_dir)  # never re-ingest our own output

    md_files = _scan_md_files(scan_root, recursive, exclude_dirs)
    layout = "flat master" if flatten else "mirrored structure"
    if not md_files:
        print(f"No Markdown (.md) files found under: {scan_root}")
        return 0

    try:
        os.makedirs(dest_dir, exist_ok=True)
    except Exception as e:
        print(f"Error: could not create collection folder '{dest_dir}': {e}")
        return 0

    # Stems assigned in this run (flatten mode only). Deterministic and derived only from the
    # source tree, so re-runs are stable and a source always overwrites its own destination.
    used_stems = set()
    collected = 0
    skipped = 0
    for src in md_files:
        src_dir = os.path.dirname(src)
        stem = os.path.splitext(os.path.basename(src))[0]
        new_stem = stem

        if flatten:
            # Pick a unique stem for the flattened destination
            if new_stem in used_stems:
                parent = os.path.basename(src_dir)
                base = f"{parent}_{stem}" if parent else stem
                new_stem = base
                i = 1
                while new_stem in used_stems:
                    new_stem = f"{base}_{i}"
                    i += 1
            used_stems.add(new_stem)
            dest_md = os.path.join(dest_dir, new_stem + ".md")
            dest_media = os.path.join(dest_dir, f"{new_stem}_media")
        else:
            # Preserve the source's relative path under dest_dir
            rel = os.path.relpath(src, scan_root)
            dest_md = os.path.join(dest_dir, rel)
            dest_media = os.path.join(os.path.dirname(dest_md), f"{stem}_media")
            try:
                os.makedirs(os.path.dirname(dest_md), exist_ok=True)
            except Exception as e:
                print(f"Warning: could not create '{os.path.dirname(dest_md)}': {e}. Skipping '{src}'.")
                continue

        if os.path.exists(dest_md) and not overwrite:
            print(f"Warning: '{dest_md}' already exists. Skipping '{src}' (use -y/--overwrite to refresh).")
            skipped += 1
            continue

        try:
            with open(src, 'r', encoding='utf-8', errors='ignore') as fh:
                content = fh.read()
        except Exception as e:
            print(f"Warning: could not read '{src}': {e}. Skipping.")
            continue

        # Bring along the sibling media folder so relative image links stay valid
        if include_media:
            media_src = os.path.join(src_dir, f"{stem}_media")
            if os.path.isdir(media_src):
                try:
                    if os.path.exists(dest_media):
                        shutil.rmtree(dest_media)
                    shutil.copytree(media_src, dest_media)
                    if flatten and new_stem != stem:
                        # Re-point links at the renamed media folder
                        content = content.replace(f"{stem}_media/", f"{new_stem}_media/")
                except Exception as e:
                    print(f"Warning: could not copy media for '{src}': {e}")

        try:
            with open(dest_md, 'w', encoding='utf-8') as fh:
                fh.write(content)
            collected += 1
            if flatten and new_stem != stem:
                print(f"Collected '{src}' -> '{dest_md}' (renamed to avoid collision)")
            else:
                print(f"Collected '{src}' -> '{dest_md}'")
        except Exception as e:
            print(f"Warning: could not write '{dest_md}': {e}")

    msg = f"\nCollected {collected} Markdown file(s) into {layout}: {dest_dir}"
    if skipped:
        msg += f" ({skipped} skipped; use -y to overwrite)"
    print(msg)
    return collected


def run_collections(scan_root, args):
    """Run the flat-master (--collect-md) and/or structure-preserving (--collect-tree) collections.
    Each collection excludes the other's destination so they never ingest one another."""
    flat_dest = os.path.abspath(args.collect_md) if args.collect_md else None
    tree_dest = os.path.abspath(args.collect_tree) if args.collect_tree else None
    total = 0
    if flat_dest:
        print(f"\nGathering Markdown into flat master folder: {flat_dest}")
        total += collect_markdown(scan_root, flat_dest, recursive=args.recursive,
                                  include_media=args.collect_media, overwrite=args.overwrite,
                                  flatten=True, exclude_dirs=[tree_dest] if tree_dest else [])
    if tree_dest:
        print(f"\nGathering Markdown into structure-preserving folder: {tree_dest}")
        total += collect_markdown(scan_root, tree_dest, recursive=args.recursive,
                                  include_media=args.collect_media, overwrite=args.overwrite,
                                  flatten=False, exclude_dirs=[flat_dest] if flat_dest else [])
    return total


def main():
    parser = argparse.ArgumentParser(description="Convert DOCX, PDF, HTML, CSV, or TXT documents to Markdown, preserving images, screenshots, diagrams, and attachments.")
    parser.add_argument("input_path", help="Path to the document or folder of documents to convert")
    parser.add_argument("output_file", nargs="?", help="Path to save the Markdown output (only used if input is a single file; defaults to same name with .md extension)")
    parser.add_argument("-r", "--recursive", action="store_true", default=True, help="Recursively scan directories (default: True)")
    parser.add_argument("--no-recursive", dest="recursive", action="store_false", help="Do not scan subdirectories recursively")
    parser.add_argument("-o", "--out-dir", help="Output directory to save the Markdown files (mirrors directory structure if input is a folder)")
    parser.add_argument("--media-dir", help="Directory to save extracted images (defaults to '<file_name>_media' next to each output file)")
    parser.add_argument("-y", "--overwrite", action="store_true", help="Overwrite existing files without prompting")
    parser.add_argument("--pdf-page-images", action="store_true", help="Render each PDF page to a full-page image (captures vector diagrams/flowcharts that embedded-image extraction misses)")
    parser.add_argument("--collect-md", metavar="DIR", help="Gather every .md file into this single FLAT 'master' folder (all documents in one place). Sibling '<name>_media' folders are copied too so image links keep working; name clashes are auto-renamed.")
    parser.add_argument("--collect-tree", metavar="DIR", help="Gather every .md file into this folder while PRESERVING the original sub-folder structure (a mirror). Can be combined with --collect-md to produce both layouts at once.")
    parser.add_argument("--collect-only", action="store_true", help="Skip conversion entirely and only gather existing .md files into --collect-md / --collect-tree")
    parser.add_argument("--no-collect-media", dest="collect_media", action="store_false", default=True, help="When collecting, copy only the .md files and not their '<name>_media' folders")

    args = parser.parse_args()

    if args.collect_only and not (args.collect_md or args.collect_tree):
        parser.error("--collect-only requires --collect-md DIR and/or --collect-tree DIR (where to gather the .md files).")

    input_path = os.path.abspath(args.input_path)
    if not os.path.exists(input_path):
        print(f"Error: Input path '{input_path}' does not exist.")
        sys.exit(1)

    is_dir = os.path.isdir(input_path)

    # Collect-only: skip conversion, just gather existing .md files into the chosen folder(s).
    if args.collect_only:
        scan_root = input_path if is_dir else os.path.dirname(input_path)
        n = run_collections(scan_root, args)
        sys.exit(0 if n > 0 else 1)

    conversions = []

    # 1. Gather all files to convert
    if is_dir:
        scanned_files = scan_directory(input_path, recursive=args.recursive)
        if not scanned_files:
            print(f"No supported documents found in directory: {input_path}")
            sys.exit(0)

        for infile in scanned_files:
            if args.out_dir:
                # Mirror directory structure under out_dir
                rel_path = os.path.relpath(infile, input_path)
                base_rel, _ = os.path.splitext(rel_path)
                outfile = os.path.join(os.path.abspath(args.out_dir), base_rel + ".md")
            else:
                # Place next to input file
                base, _ = os.path.splitext(infile)
                outfile = base + ".md"

            conversions.append((infile, outfile))
    else:
        # Single file
        infile = input_path
        if args.output_file:
            outfile = os.path.abspath(args.output_file)
        elif args.out_dir:
            base_name = os.path.splitext(os.path.basename(infile))[0]
            outfile = os.path.join(os.path.abspath(args.out_dir), base_name + ".md")
        else:
            base, _ = os.path.splitext(infile)
            outfile = base + ".md"

        conversions.append((infile, outfile))

    # 2. Check and handle permissions all at once
    output_paths = [outfile for _, outfile in conversions]
    non_writable = check_write_permissions(output_paths)

    if non_writable:
        print(f"Found {len(non_writable)} locations without write permission.")
        if sys.platform == 'darwin':
            success = grant_permissions_via_popup(non_writable)
            if not success:
                print("Proceeding without administrative permission changes. Conversions in non-writable directories may fail.")
        else:
            print("Write permission is missing for these locations. Please ensure you have write permissions before running.")
            for p in non_writable[:5]:
                print(f"  {p}")
            if len(non_writable) > 5:
                print(f"  ... and {len(non_writable) - 5} more.")

    # 3. Perform conversions
    success_count = 0
    fail_count = 0
    skip_count = 0

    for infile, outfile in conversions:
        # Never convert a file onto itself (e.g. an existing .md picked up by the scan).
        if os.path.abspath(infile) == os.path.abspath(outfile):
            print(f"Skipping '{infile}': source and destination are the same file.")
            skip_count += 1
            continue

        _, ext = os.path.splitext(infile.lower())
        outfile_dir = os.path.dirname(outfile)

        # Create output directory if it doesn't exist
        try:
            os.makedirs(outfile_dir, exist_ok=True)
        except Exception as e:
            print(f"Failed to create directory '{outfile_dir}': {e}. Skipping conversion for '{infile}'.")
            fail_count += 1
            continue

        base_name = os.path.splitext(os.path.basename(infile))[0]

        # Determine media folder path
        if args.media_dir:
            if is_dir:
                doc_media_dir = os.path.join(os.path.abspath(args.media_dir), base_name)
            else:
                doc_media_dir = os.path.abspath(args.media_dir)
        else:
            doc_media_dir = os.path.join(outfile_dir, f"{base_name}_media")

        doc_media_rel = os.path.relpath(doc_media_dir, outfile_dir)

        # Only auto-clear media folders we derive ourselves; never a user-specified single-file
        # --media-dir (which could point at an unrelated location).
        clear_media = (not args.media_dir) or is_dir

        # Check overwrite
        if os.path.exists(outfile) and not args.overwrite:
            print(f"Warning: Output file '{outfile}' already exists. Skipping '{infile}' (use -y/--overwrite to overwrite).")
            skip_count += 1
            continue

        print(f"Converting '{infile}' -> '{outfile}'...")

        temp_docx = None
        try:
            if ext == '.docx':
                convert_docx(infile, outfile, doc_media_dir, doc_media_rel, clear_media=clear_media)
            elif ext in ['.doc', '.rtf', '.odt', '.rtfd', '.webarchive']:
                temp_docx = convert_old_format_to_docx(infile)
                convert_docx(temp_docx, outfile, doc_media_dir, doc_media_rel, clear_media=clear_media)
            elif ext == '.pdf':
                convert_pdf(infile, outfile, doc_media_dir, doc_media_rel, render_pages=args.pdf_page_images, clear_media=clear_media)
            elif ext in ['.html', '.htm']:
                convert_html(infile, outfile, doc_media_dir, doc_media_rel, clear_media=clear_media)
            elif ext == '.csv':
                convert_csv(infile, outfile)
            elif ext in ['.txt', '.md']:
                convert_txt(infile, outfile)
            else:
                print(f"Unsupported format '{ext}'. Attempting to copy as plain text.")
                convert_txt(infile, outfile)
            success_count += 1
        except Exception as e:
            print(f"Error converting '{infile}': {e}")
            fail_count += 1
        finally:
            # The legacy converter returns a .docx inside a fresh temp dir; remove the whole dir.
            if temp_docx:
                temp_root = os.path.dirname(temp_docx)
                try:
                    if os.path.isdir(temp_root) and os.path.basename(temp_root).startswith("doc2md_"):
                        shutil.rmtree(temp_root, ignore_errors=True)
                    elif os.path.exists(temp_docx):
                        os.remove(temp_docx)
                except Exception:
                    pass

    summary = f"\nConversion complete: {success_count} succeeded, {fail_count} failed"
    if skip_count:
        summary += f", {skip_count} skipped"
    print(summary + ".")

    # Optionally gather every resulting .md into a flat master folder and/or a structure mirror.
    if args.collect_md or args.collect_tree:
        if args.out_dir:
            scan_root = os.path.abspath(args.out_dir)
        elif is_dir:
            scan_root = input_path
        else:
            scan_root = os.path.dirname(conversions[0][1]) if conversions else input_path
        run_collections(scan_root, args)

    if fail_count > 0:
        sys.exit(1)

if __name__ == "__main__":
    main()
