
#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Segment a .txt or .epub into sentence-respecting chunks near a target size.
Cleans text (normalize, de-hyphenate, strip page numbers/headers, ASCII-only),
then appends chunks to an .xlsx, one chunk per row, with progress % and ETA.

Usage:
  python segment_to_xlsx.py --input INPUT.(txt|epub) --output out.xlsx --chunk-size 1500
Options:
  --sheet SHEETNAME          Target sheet name. Default: "Chunks"
  --min-chunk 0              Minimum chars for a chunk. Default: 0
  --quiet                    Suppress progress output
"""

import argparse
import os
import re
import sys
import time
import math
import unicodedata
from dataclasses import dataclass
from typing import List, Tuple, Iterable
from zipfile import ZipFile
from html.parser import HTMLParser

try:
    from openpyxl import Workbook, load_workbook
except Exception as e:
    print("Error: this script requires 'openpyxl'. Install with: pip install openpyxl")
    raise

# -------------------------------
# EPUB HTML -> text extractor
# -------------------------------

class _TextExtractor(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self._buf: List[str] = []
        self._block_tags = {
            "p", "div", "br", "hr", "li", "ul", "ol", "section", "article",
            "h1","h2","h3","h4","h5","h6","blockquote","pre","figure","table","tr"
        }

    def handle_starttag(self, tag, attrs):
        if tag in {"br", "hr"}:
            self._buf.append("\n")

    def handle_endtag(self, tag):
        if tag in self._block_tags:
            self._buf.append("\n")

    def handle_data(self, data):
        if data:
            self._buf.append(data)

    def text(self) -> str:
        return "".join(self._buf)

def _read_epub_plaintext(epub_path: str) -> str:
    # Pure stdlib: unzip and extract text from .xhtml/.html/.htm items
    html_exts = {".xhtml", ".html", ".htm"}
    pieces: List[str] = []
    with ZipFile(epub_path, "r") as zf:
        # Try to process spine-ish order by sorting filenames
        names = sorted([n for n in zf.namelist() if os.path.splitext(n)[1].lower() in html_exts])
        for name in names:
            try:
                raw = zf.read(name).decode("utf-8", errors="ignore")
            except Exception:
                continue
            parser = _TextExtractor()
            parser.feed(raw)
            pieces.append(parser.text())
            parser.close()
    return "\n".join(pieces)

# -------------------------------
# Text normalization and cleanup
# -------------------------------

_FANCY_MAP = {
    "\u2018": "'", "\u2019": "'", "\u201A": "'", "\u201B": "'",
    "\u201C": '"', "\u201D": '"', "\u201E": '"', "\u00AB": '"', "\u00BB": '"',
    "\u2013": "-", "\u2014": "-", "\u2212": "-",  # en/em dash and minus
    "\u2026": "...", "\u00A0": " ",               # ellipsis, nbsp
    "\ufeff": "", "\u200b": "", "\u200c": "", "\u200d": "",  # BOM/zero-width
    "\u00B7": "·",
    "\uFB00": "ff", "\uFB01": "fi", "\uFB02": "fl", "\uFB03": "ffi", "\uFB04": "ffl",  # ligatures
}

_PAGE_PATTERNS = [
    re.compile(r"^\s*\d+\s*$"),                         # bare page number
    re.compile(r"^\s*page\s+\d+\s*$", re.I),            # Page 12
    re.compile(r"^\s*\d+\s*/\s*\d+\s*$"),               # 12/345
    re.compile(r"^\s*chapter\s+\d+\s*$", re.I),         # Chapter 3 (optional)
]

def normalize_unicode(s: str) -> str:
    s = unicodedata.normalize("NFKC", s)
    # map fancy to plain
    for k, v in _FANCY_MAP.items():
        s = s.replace(k, v)
    return s

def dehyphenate_linebreaks(s: str) -> str:
    # remove hyphenated line breaks: "exam-\nple" -> "example"
    s = re.sub(r"(\w)-\s*\n\s*(\w)", r"\1\2", s)
    return s

def collapse_whitespace_preserve_paras(s: str) -> str:
    # Normalize paragraph breaks to single '\n', and intra-line spaces to single ' '
    # Step 1: unify CRLF/CR to LF
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    # Step 2: squeeze multiple blank lines to one
    s = re.sub(r"\n[ \t]*\n[ \t]*\n+", "\n\n", s)
    # Step 3: within lines collapse spaces/tabs
    s = "\n".join(re.sub(r"[ \t]+", " ", line).strip() for line in s.split("\n"))
    return s

def strip_page_numbers_and_headers(s: str) -> str:
    # Remove standalone page numbers and common header/footer forms per line
    lines = s.split("\n")
    kept: List[str] = []
    for line in lines:
        if any(pat.match(line) for pat in _PAGE_PATTERNS):
            continue
        kept.append(line)
    return "\n".join(kept)

def crude_header_footer_filter(s: str) -> str:
    """
    Heuristic: remove short lines that repeat often (likely headers/footers).
    Only removes lines <= 60 chars that occur >= 5 times.
    """
    lines = s.split("\n")
    from collections import Counter
    ctr = Counter(l for l in lines if 0 < len(l) <= 60)
    to_drop = {l for l, c in ctr.items() if c >= 5}
    if not to_drop:
        return s
    kept = [l for l in lines if l not in to_drop]
    return "\n".join(kept)

def ascii_only(s: str) -> str:
    # Keep printable ASCII plus newline. Drop others.
    # First, encode-decode to strip, then filter control chars.
    s = s.encode("ascii", errors="ignore").decode("ascii", errors="ignore")
    s = "".join(ch for ch in s if ch == "\n" or (32 <= ord(ch) <= 126))
    return s

_WORDLIKE = re.compile(r"[A-Za-z]")

def prune_non_englishish_tokens(s: str) -> str:
    """
    Keep tokens that look like English words or standard punctuation/numbers.
    Drop tokens with very low alphabetic ratio and weird symbol density.
    Rules:
      - If token has at least one letter, keep it unless >50% are non [A-Za-z0-9,'".;:!?()-].
      - If token has no letters:
          keep if it's purely numeric or simple punctuation group (e.g., '—' already normalized).
    """
    keep_chars = set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789,'\".;:!?()-")
    out_tokens: List[str] = []
    for tok in s.split():
        if _WORDLIKE.search(tok):
            bad = sum(1 for c in tok if c not in keep_chars)
            if bad <= len(tok) / 2:
                out_tokens.append(tok)
        else:
            if tok.isdigit():
                out_tokens.append(tok)
            else:
                # allow simple punctuation-only tokens like "..." or "—" (already -> "...")
                if all(c in ".,;:!?\"'()-" for c in tok):
                    out_tokens.append(tok)
                # else drop
    # Rebuild with single spaces and restore paragraph breaks roughly
    text = " ".join(out_tokens)
    # Repair spaces before punctuation
    text = re.sub(r"\s+([,.;:!?])", r"\1", text)
    # Ensure sentence spacing
    text = re.sub(r"([.!?])([A-Za-z])", r"\1 \2", text)
    return text

def postprocess_text(raw: str) -> str:
    s = normalize_unicode(raw)
    s = dehyphenate_linebreaks(s)
    s = collapse_whitespace_preserve_paras(s)
    s = strip_page_numbers_and_headers(s)
    s = crude_header_footer_filter(s)
    s = ascii_only(s)
    s = prune_non_englishish_tokens(s)
    # Final whitespace collapse
    s = re.sub(r"[ \t]+", " ", s)
    s = re.sub(r"\n\s*\n\s*\n+", "\n\n", s)
    return s.strip()

# -------------------------------
# Sentence split and chunking
# -------------------------------

_SENT_SPLIT = re.compile(
    r"""          # split after terminal punctuation + quotes/parens if present
    (?<=[.!?])   # end punctuation
    ["')\]]?     # optional closing quote or bracket
    \s+          # whitespace to next sentence
    (?=[A-Z0-9]) # next sentence likely starts with cap or digit
    """,
    re.VERBOSE,
)

def sentences_from_text(s: str) -> List[str]:
    # Use two newlines as hard paragraph breaks. Join with spaces to avoid mid-line breaks.
    s = s.replace("\n", " ")
    parts = _SENT_SPLIT.split(s)
    # Clean stray spaces
    parts = [p.strip() for p in parts if p.strip()]
    return parts

@dataclass
class Chunk:
    index: int
    text: str
    char_len: int

def chunk_sentences(sents: List[str], target: int, min_chunk: int = 0) -> List[Chunk]:
    chunks: List[Chunk] = []
    cur: List[str] = []
    cur_len = 0
    idx = 1
    for sent in sents:
        slen = len(sent) + (1 if cur_len > 0 else 0)  # account for space join
        if cur_len == 0:
            # Start new chunk with sentence even if longer than target
            cur.append(sent)
            cur_len = len(sent)
            continue
        if cur_len + 1 + len(sent) <= target:
            cur.append(sent)
            cur_len += 1 + len(sent)
        else:
            # finalize current chunk if it meets min, else include this long sentence anyway
            if cur_len >= max(1, min_chunk) or len(sent) >= target:
                text = " ".join(cur).strip()
                chunks.append(Chunk(idx, text, len(text)))
                idx += 1
                cur = [sent]
                cur_len = len(sent)
            else:
                # still too short: append sentence despite exceeding target
                cur.append(sent)
                cur_len += 1 + len(sent)
    if cur:
        text = " ".join(cur).strip()
        if text:
            chunks.append(Chunk(idx, text, len(text)))
    return chunks

# -------------------------------
# I/O helpers
# -------------------------------

def read_input(path: str) -> str:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".txt":
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read()
    if ext == ".epub":
        return _read_epub_plaintext(path)
    raise ValueError("Unsupported input extension. Use .txt or .epub")

def append_chunks_to_xlsx(xlsx_path: str, sheet: str, chunks: Iterable[Chunk]) -> Tuple[int, int]:
    if os.path.exists(xlsx_path):
        wb = load_workbook(xlsx_path)
        ws = wb[sheet] if sheet in wb.sheetnames else wb.create_sheet(title=sheet)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet
        # header
        ws.append(["index", "chars", "chunk"])
    start_row = ws.max_row + 1
    count = 0
    for c in chunks:
        ws.append([c.index, c.char_len, c.text])
        count += 1
    wb.save(xlsx_path)
    return start_row, count

# -------------------------------
# Progress + ETA
# -------------------------------

def format_eta(seconds: float) -> str:
    if seconds <= 0 or math.isinf(seconds) or math.isnan(seconds):
        return "ETA 0s"
    m, s = divmod(int(seconds), 60)
    h, m = divmod(m, 60)
    if h:
        return f"ETA {h}h {m}m {s}s"
    if m:
        return f"ETA {m}m {s}s"
    return f"ETA {s}s"

def progress_report(done_units: int, total_units: int, t0: float) -> str:
    done_units = max(0, min(done_units, total_units))
    pct = 100.0 * done_units / total_units if total_units else 100.0
    elapsed = time.time() - t0
    eta = (elapsed / done_units * (total_units - done_units)) if done_units else float("inf")
    return f"{pct:5.1f}% {format_eta(eta)}"

# -------------------------------
# Main
# -------------------------------

def main():
    ap = argparse.ArgumentParser(description="Segment text/epub into cleaned chunks and append to XLSX.")
    ap.add_argument("--input", required=True, help="Path to .txt or .epub")
    ap.add_argument("--output", required=True, help="Path to .xlsx")
    ap.add_argument("--chunk-size", type=int, required=True, help="Approx chars per chunk")
    ap.add_argument("--sheet", default="Chunks", help="Worksheet name")
    ap.add_argument("--min-chunk", type=int, default=0, help="Minimum chars per chunk")
    ap.add_argument("--quiet", action="store_true", help="Suppress progress logs")
    args = ap.parse_args()

    raw = read_input(args.input)
    if not args.quiet:
        print("Loaded input. Normalizing…", flush=True)

    cleaned = postprocess_text(raw)
    sents = sentences_from_text(cleaned)
    total_chars = sum(len(s) for s in sents) + max(0, len(sents) - 1)

    if not sents:
        print("No sentences detected after cleaning. Exiting.")
        return

    if not args.quiet:
        print(f"Sentences: {len(sents)}  Total chars: {total_chars}", flush=True)

    t0 = time.time()
    chunks: List[Chunk] = []
    cur: List[str] = []
    cur_len = 0
    processed_chars = 0
    idx = 1

    for i, sent in enumerate(sents, 1):
        # Attempt to add sentence respecting target
        if cur_len == 0:
            cur.append(sent)
            cur_len = len(sent)
        elif cur_len + 1 + len(sent) <= args.chunk_size:
            cur.append(sent)
            cur_len += 1 + len(sent)
        else:
            text = " ".join(cur).strip()
            if cur_len >= max(1, args.min_chunk) or len(sent) >= args.chunk_size:
                chunks.append(Chunk(idx, text, len(text)))
                idx += 1
                cur = [sent]
                cur_len = len(sent)
            else:
                # force add to meet min_chunk
                cur.append(sent)
                cur_len += 1 + len(sent)

        # Progress by characters of sentences consumed
        processed_chars = sum(len(s) for s in sents[:i]) + max(0, i - 1)
        if not args.quiet and (i == len(sents) or i % 25 == 0):
            print(progress_report(processed_chars, total_chars, t0), flush=True)

    if cur:
        text = " ".join(cur).strip()
        if text:
            chunks.append(Chunk(idx, text, len(text)))

    # Write to XLSX
    start_row, wrote = append_chunks_to_xlsx(args.output, args.sheet, chunks)

    if not args.quiet:
        # Final 100% line
        print(progress_report(total_chars, total_chars, t0), flush=True)
        print(f"Wrote {wrote} chunks to '{args.output}' sheet '{args.sheet}' starting at row {start_row}.")

if __name__ == "__main__":
    main()
