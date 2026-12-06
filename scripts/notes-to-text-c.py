"""
notes_to_text.py

Converts teacher-provided notes (.pdf and .docx) into compact plain-text
files, ready to hand to a model.

Pipeline (per file):
  DOCX: read paragraphs + tables in document order. Images, headers/footers,
        page breaks and empty paragraphs never make it into the text.
  PDF : extract text per page -> drop running headers/footers and page
        numbers -> rejoin hard-wrapped lines and hyphenated words ->
        group into paragraphs.
  Both: shared final clean-up (unicode normalisation, bullet unification,
        whitespace collapse, no blank-line runs).

Usage:
    python notes_to_text.py notes1.pdf notes2.docx ...
    python notes_to_text.py /path/to/folder/            (recurses, pdf + docx)
    python notes_to_text.py /path/to/folder/ -o out/
    python notes_to_text.py *.pdf *.docx --merge all_notes.txt

Options:
    -o, --output-dir DIR   where to write .txt files (default: next to input)
    --blank-lines          blank line between paragraphs (default: single \\n)
    --mark-headings        prefix DOCX headings with '#' (keeps structure)
    --workers N            parallel processes for multiple files (default: all cores)
    --merge FILE           also write everything into one file, each source
                           preceded by a '=== name ===' line

Requires: pip install pymupdf python-docx   (pdfplumber works as a slow fallback)
"""

import argparse
import re
import sys
import unicodedata
from collections import Counter
from pathlib import Path

from concurrent.futures import ProcessPoolExecutor

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

try:  # PyMuPDF (C-based MuPDF) is ~80x faster than pdfplumber
    import pymupdf
except ImportError:
    pymupdf = None

# --------------------------------------------------------------------------
# Shared text clean-up
# --------------------------------------------------------------------------

_BULLET_GLYPHS = "•▪▫■□◦●○‣⁃∙·➢➤➔►▶❖✓✔➜–—*"
_BULLET_START_RE = re.compile(rf"^\s*[{re.escape(_BULLET_GLYPHS)}]\s+")
_ZERO_WIDTH_RE = re.compile(r"[\u200b\u200c\u200d\u2060\ufeff\u00ad]")
_CONTROL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def normalize(text: str) -> str:
    """Unicode-normalise one chunk of text and collapse inner whitespace."""
    text = unicodedata.normalize("NFKC", text)  # ligatures (ﬁ -> fi), nbsp, etc.
    text = _ZERO_WIDTH_RE.sub("", text)
    text = _CONTROL_RE.sub(" ", text)
    text = _BULLET_START_RE.sub("- ", text)
    return re.sub(r"\s+", " ", text).strip()


def finalize(blocks: list[str], blank_lines: bool) -> str:
    """Join cleaned blocks, dropping empties and exact consecutive repeats."""
    out = []
    for b in blocks:
        b = b.strip()
        if b and (not out or out[-1] != b):
            out.append(b)
    return ("\n\n" if blank_lines else "\n").join(out) + "\n"


# --------------------------------------------------------------------------
# DOCX
# --------------------------------------------------------------------------

def _iter_blocks(parent_elm, parent):
    """Yield Paragraph / Table objects in true document order."""
    for child in parent_elm.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, parent)
        elif child.tag == qn("w:tbl"):
            yield Table(child, parent)


def _is_list_item(p: Paragraph) -> bool:
    pPr = p._p.pPr
    if pPr is not None and pPr.numPr is not None:
        return True
    return (p.style is not None and p.style.name or "").lower().startswith("list")


def _is_heading(p: Paragraph) -> bool:
    name = (p.style is not None and p.style.name or "").lower()
    return name.startswith("heading") or name == "title"


def _docx_paragraph(p: Paragraph, mark_headings: bool) -> str:
    text = normalize(p.text)
    if not text:
        return ""
    if _is_heading(p):
        return f"# {text}" if mark_headings else text
    if _is_list_item(p) and not text.startswith("- "):
        return f"- {text}"
    return text


def _docx_table(table: Table, mark_headings: bool) -> list[str]:
    rows = []
    for row in table.rows:
        cells, last_tc = [], None
        for cell in row.cells:
            if cell._tc is last_tc:  # merged cell repeats the same element
                continue
            last_tc = cell._tc
            parts = _docx_blocks(cell._tc, cell, mark_headings)
            txt = normalize(" ".join(parts))
            if txt:
                cells.append(txt)
        if cells:
            rows.append(" | ".join(cells))
    return rows


def _docx_blocks(parent_elm, parent, mark_headings: bool) -> list[str]:
    blocks = []
    for item in _iter_blocks(parent_elm, parent):
        if isinstance(item, Paragraph):
            blocks.append(_docx_paragraph(item, mark_headings))
        else:
            blocks.extend(_docx_table(item, mark_headings))
    return blocks


def convert_docx(path: Path, blank_lines: bool, mark_headings: bool) -> str:
    doc = Document(str(path))
    blocks = _docx_blocks(doc.element.body, doc, mark_headings)
    return finalize(blocks, blank_lines)


# --------------------------------------------------------------------------
# PDF
# --------------------------------------------------------------------------

_PAGE_NUM_RE = re.compile(r"^\s*(page\s*)?\d+(\s*(/|of)\s*\d+)?\s*$", re.IGNORECASE)
_HEADING_MAX_LEN = 60
_TRAILING_CONTINUATION_RE = re.compile(r"[,;:\-]\s*$")
_BULLET_OR_NUM_RE = re.compile(rf"^([{re.escape(_BULLET_GLYPHS)}]|\d+[.)])\s+")
_SENTENCE_END_RE = re.compile(r"[.!?:]\s*$")


def _extract_pages(pdf_path: Path) -> list[list[str]]:
    pages = []
    if pymupdf is not None:
        with pymupdf.open(str(pdf_path)) as pdf:
            for page in pdf:
                pages.append(page.get_text("text").split("\n"))
        return pages
    import pdfplumber  # slow fallback
    with pdfplumber.open(str(pdf_path)) as pdf:
        for page in pdf.pages:
            pages.append((page.extract_text() or "").split("\n"))
    return pages


def _find_repeated_lines(pages: list[list[str]]) -> set[str]:
    """Lines appearing on most pages = running headers/footers."""
    if len(pages) < 4:
        return set()
    counts = Counter()
    for lines in pages:
        for norm in {l.strip().lower() for l in lines if l.strip()}:
            counts[norm] += 1
    threshold = max(3, int(len(pages) * 0.6))
    return {l for l, c in counts.items() if c >= threshold}


def _clean_page_lines(lines: list[str], repeated: set[str]) -> list[str]:
    kept = []
    for line in lines:
        norm = line.strip().lower()
        if not norm:
            kept.append("")
        elif norm in repeated or _PAGE_NUM_RE.match(line):
            continue
        else:
            kept.append(line)
    return kept


def _looks_like_heading(s: str) -> bool:
    if len(s) > _HEADING_MAX_LEN or _TRAILING_CONTINUATION_RE.search(s):
        return False
    if s.endswith(".") and s.count(" ") > 6:
        return False
    return s[0].isupper() or s[0].isdigit()


def _join_lines(current: list[str]) -> str:
    """Join wrapped lines; glue words hyphenated across a line break."""
    out = current[0]
    for nxt in current[1:]:
        if re.search(r"[A-Za-z]-$", out) and nxt[:1].islower():
            out = out[:-1] + nxt
        else:
            out += " " + nxt
    return out


def _join_into_paragraphs(all_lines: list[str]) -> list[str]:
    paragraphs: list[str] = []
    current: list[str] = []

    def flush():
        if current:
            para = normalize(_join_lines(current))
            if para:
                paragraphs.append(para)
        current.clear()

    for line in all_lines:
        s = normalize(line) if line.strip() else ""
        if not s:
            flush()
            continue
        is_heading = _looks_like_heading(s) and not _BULLET_OR_NUM_RE.match(s)
        if (_BULLET_OR_NUM_RE.match(s) or is_heading) and current:
            flush()
        current.append(s)
        if is_heading:
            flush()  # headings stand alone
    flush()
    return paragraphs


def convert_pdf(path: Path, blank_lines: bool) -> str:
    pages = _extract_pages(path)
    repeated = _find_repeated_lines(pages)

    all_lines: list[str] = []
    for lines in pages:
        cleaned = _clean_page_lines(lines, repeated)
        all_lines.extend(cleaned)
        # A page boundary only breaks a paragraph if the page ended cleanly;
        # otherwise the sentence continues on the next page.
        last = next((l for l in reversed(cleaned) if l.strip()), "")
        if not last or _SENTENCE_END_RE.search(last) or _looks_like_heading(last.strip()):
            all_lines.append("")

    return finalize(_join_into_paragraphs(all_lines), blank_lines)


def convert_file(path, blank_lines: bool = False, mark_headings: bool = False) -> str:
    """Convert one PDF/DOCX to clean text. Import this from other scripts:
        from notes_to_text import convert_file
        text = convert_file("unit3.pdf")
    """
    path = Path(path)
    if path.suffix.lower() == ".pdf":
        return convert_pdf(path, blank_lines)
    if path.suffix.lower() == ".docx":
        return convert_docx(path, blank_lines, mark_headings)
    raise ValueError(f"Unsupported file type: {path.suffix}")


def _worker(args):
    """Process-pool task: returns (path, text, error)."""
    f, blank_lines, mark_headings = args
    try:
        return f, convert_file(f, blank_lines, mark_headings), None
    except Exception as e:
        return f, None, str(e)


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

SUPPORTED = {".pdf", ".docx"}


def collect_inputs(raw_inputs: list[str]) -> list[Path]:
    paths: list[Path] = []
    for raw in raw_inputs:
        p = Path(raw)
        if p.is_dir():
            paths.extend(sorted(f for f in p.rglob("*")
                                if f.suffix.lower() in SUPPORTED and not f.name.startswith("~$")))
        elif p.suffix.lower() in SUPPORTED:
            paths.append(p)
        elif p.suffix.lower() == ".doc":
            print(f"Skipping {p.name}: old .doc not supported (save as .docx first).")
        else:
            print(f"Skipping {raw}: unsupported or not found.")
    return paths


def main():
    ap = argparse.ArgumentParser(description="Convert PDF/DOCX notes to compact .txt")
    ap.add_argument("inputs", nargs="+", help="PDF/DOCX file(s) or folder(s)")
    ap.add_argument("-o", "--output-dir", default=None)
    ap.add_argument("--blank-lines", action="store_true",
                    help="blank line between paragraphs (default: single newline)")
    ap.add_argument("--mark-headings", action="store_true",
                    help="prefix DOCX headings with '#'")
    ap.add_argument("--workers", type=int, default=0,
                    help="parallel processes for multiple files (default: all cores, 1 = off)")
    ap.add_argument("--merge", metavar="FILE", default=None,
                    help="also write all outputs into one combined file")
    args = ap.parse_args()

    files = collect_inputs(args.inputs)
    if not files:
        print("No PDF/DOCX files found.")
        sys.exit(1)

    out_dir = Path(args.output_dir) if args.output_dir else None
    if out_dir:
        out_dir.mkdir(parents=True, exist_ok=True)

    used_names: set[Path] = set()
    merged: list[str] = []

    jobs = [(f, args.blank_lines, args.mark_headings) for f in files]
    if len(jobs) > 1 and args.workers != 1:
        with ProcessPoolExecutor(max_workers=args.workers or None) as pool:
            results = list(pool.map(_worker, jobs))  # keeps input order
    else:
        results = [_worker(j) for j in jobs]

    for f, text, err in results:
        if err:
            print(f"FAILED {f.name}: {err}")
            continue

        dest = (out_dir or f.parent) / f"{f.stem}.txt"
        if dest in used_names:  # a.pdf and a.docx in the same place
            dest = dest.with_name(f"{f.stem}_{f.suffix.lstrip('.').lower()}.txt")
        used_names.add(dest)
        dest.write_text(text, encoding="utf-8")

        note = ""
        if f.suffix.lower() == ".pdf" and len(text.strip()) < 50:
            note = "  [almost no text - scanned PDF? needs OCR]"
        print(f"{f.name} -> {dest} ({len(text.split())} words){note}")
        merged.append(f"=== {f.name} ===\n{text}")

    if args.merge and merged:
        Path(args.merge).write_text("\n".join(merged), encoding="utf-8")
        print(f"Merged -> {args.merge}")


if __name__ == "__main__":
    main()