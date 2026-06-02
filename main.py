"""
shabdavali_extractor.py
=======================
Extracts the Saral Shabdavali table from saralshabdavali.pdf into:
  - shabdavali.csv   (UTF-8 with BOM, opens correctly in Excel)
  - shabdavali.db    (SQLite3)

Requirements:
    pip install pymupdf

Usage:
    python shabdavali_extractor.py

Columns produced:
    id               – auto-increment unique row id
    sno              – serial number as printed in the PDF
    section          – alphabetic section letter (A, B, C … Z)
    word             – English word / phrase
    hindi_synonyms   – Hindi meaning / synonym (with part-of-speech prefix)
    usage_english    – example sentence in English
    usage_hindi      – example sentence in Hindi
"""

import fitz          # PyMuPDF  →  pip install pymupdf
import re
import csv
import sqlite3
import os
import time
from collections import Counter

# ---------------------------------------------------------------------------
# PATHS  –  edit these two lines
# ---------------------------------------------------------------------------
PDF_PATH = r"D:\Hindi\Data\saralshabdavali.pdf"
OUT_DIR  = r"D:\Hindi\Database"          # output folder for .csv and .db

# ---------------------------------------------------------------------------
# Column x-boundaries (points; page width = 612 pt)
#
# Calibrated by inspecting character x0 positions across all sections.
# Using x0 (left edge of each character) for assignment so that wide
# Devanagari matras/ligatures don't bleed into adjacent columns.
#
#  Col        x0_start   x0_end   notes
#  ─────────────────────────────────────────────────────────────────
#  sno          60        97      widened to 60 – some sections indent to ~70
#  word         94       175      widened to 94 – a few words start at 96
#  hindi       175       260      includes "(n) -" / "(v) -" type markers
#  eng         260       404      English usage examples
#  huse        404       580      Hindi usage examples
# ---------------------------------------------------------------------------
COLS = {
    "sno":   (60,  97),
    "word":  (94,  175),
    "hindi": (175, 260),
    "eng":   (260, 404),
    "huse":  (404, 580),
}

Y_TOP        = 82    # skip page header (column headings row)
Y_BOT_MARGIN = 30   # skip page footer (page number row)

# How far (pt) a section-number y can be BELOW the first text y of its row.
# The sno digit and the word/hindi text are in different font runs, so their
# baseline y values differ slightly.
SNO_OFFSET = 6

# Max y-gap (pt) between two characters that still belong to the same line.
LINE_Y_TOL = 6

# ---------------------------------------------------------------------------
# Devanagari font encoding corrections
# ---------------------------------------------------------------------------
# Both Mangal,Bold and Arial Unicode MS (CID TrueType, Identity-H) fonts have
# corrupt ToUnicode tables that map certain glyph IDs to wrong codepoints.
# These substitutions are SAFE (these sequences never occur in standard Hindi)
# and fix ~830 corrupted spans across the whole PDF:
#
#   Stored (wrong)   →  Correct    Example
#   ──────────────────────────────────────────────────────────
#   वव               →  वि         वविध → विधि, विभाग → विभाग
#   डड               →  डि         डिजिटल → डिजिटल
#   त्ज              →  जि         समायोजित → समायोजित
#   त्क्त            →  क्ति       व्यक्ति → व्यक्ति
#
# Remaining issues (िि, ष्प्र) are context-dependent and require OCR.

_DEVANAGARI_FONT_FIXES = [
    ("त्क्त", "क्ति"),   # longer pattern first to avoid partial matches
    ("वव",    "वि"),
    ("डड",    "डि"),
    ("त्ज",   "जि"),
]

# Font names (or prefixes) that carry Devanagari text needing correction.
_DEVANAGARI_FONTS = {"Mangal,Bold", "ArialUnicodeMS", "Arial Unicode MS"}


def fix_devanagari_font(text: str) -> str:
    """Apply known safe encoding corrections for Devanagari font spans."""
    for wrong, correct in _DEVANAGARI_FONT_FIXES:
        text = text.replace(wrong, correct)
    return text


def fix_mangal_bold(text: str) -> str:
    """Kept for backward compatibility — delegates to fix_devanagari_font."""
    return fix_devanagari_font(text)



# ---------------------------------------------------------------------------
# Section detection
# ---------------------------------------------------------------------------

def build_section_map(doc):
    """
    Return a list of (letter, page_index) sorted by page index.
    Section letters appear as a single capital letter centred near the TOP
    of the first page of each alphabetic section (y < 68 pt).
    """
    found = {}
    for pno in range(len(doc)):
        for b in doc[pno].get_text("dict")["blocks"]:
            if "lines" not in b:
                continue
            for line in b["lines"]:
                for span in line["spans"]:
                    txt = span["text"].strip()
                    if re.match(r"^[A-Z]$", txt) and span["bbox"][1] < 68:
                        if txt not in found:
                            found[txt] = pno
    return sorted(found.items(), key=lambda x: x[1])


def section_for_page(pno, section_map):
    """Return the section letter that covers page index pno."""
    current = "A"
    for letter, start_pno in section_map:
        if pno >= start_pno:
            current = letter
        else:
            break
    return current


# ---------------------------------------------------------------------------
# Per-page extraction
# ---------------------------------------------------------------------------

def assign_sno(span_y, sno_entries):
    """
    Given the y-coordinate of a content span, return the sno value of the
    table row it belongs to.  sno_entries is sorted ascending by y.

    Strategy: walk through sno_entries in y order; the last entry whose y <=
    span_y + SNO_OFFSET is the owner (the sno digit is rendered slightly
    below the first text line of the same row due to font baseline offsets).
    """
    best = None
    for sy, sno in sno_entries:
        if sy <= span_y + SNO_OFFSET:
            best = sno
        else:
            break
    return best


def extract_page(page):
    """
    Extract all table rows from a single PDF page.
    Returns a list of dicts with keys:
        sno, word, hindi_synonyms, usage_english, usage_hindi
    """
    y_bot  = page.rect.height - Y_BOT_MARGIN
    blocks = page.get_text("dict")["blocks"]

    # ── 1. Collect sno entries ──────────────────────────────────────────────
    sno_entries = []
    for b in blocks:
        if "lines" not in b:
            continue
        for line in b["lines"]:
            for span in line["spans"]:
                x0, y = span["bbox"][0], span["bbox"][1]
                if COLS["sno"][0] <= x0 < COLS["sno"][1] and Y_TOP <= y <= y_bot:
                    m = re.match(r"^\s*(\d+)\.?\s*$", span["text"])
                    if m:
                        sno_entries.append((y, int(m.group(1))))

    sno_entries.sort()
    if not sno_entries:
        return []

    # ── 2. Collect content spans per column ────────────────────────────────
    col_fields = [
        ("word",           COLS["word"]),
        ("hindi_synonyms", COLS["hindi"]),
        ("usage_english",  COLS["eng"]),
        ("usage_hindi",    COLS["huse"]),
    ]

    buckets = {sno: {f: [] for f, _ in col_fields}
               for _, sno in sno_entries}

    for b in blocks:
        if "lines" not in b:
            continue
        for line in b["lines"]:
            for span in line["spans"]:
                x0, y = span["bbox"][0], span["bbox"][1]
                text = span["text"].strip()
                if not text or not (Y_TOP <= y <= y_bot):
                    continue
                for field, (cx0, cx1) in col_fields:
                    if cx0 <= x0 < cx1:
                        sno = assign_sno(y, sno_entries)
                        if sno and sno in buckets:
                            if span["font"] in _DEVANAGARI_FONTS:
                                text = fix_devanagari_font(text)
                            buckets[sno][field].append((y, x0, text))
                        break

    # ── 3. Collapse spans → readable text per field ────────────────────────
    def spans_to_text(spans):
        if not spans:
            return ""
        spans = sorted(spans, key=lambda s: (s[0], s[1]))
        lines  = []
        cur_y  = spans[0][0]
        parts  = [(spans[0][1], spans[0][2])]
        for y, x0, txt in spans[1:]:
            if abs(y - cur_y) <= LINE_Y_TOL:
                parts.append((x0, txt))
            else:
                line = " ".join(t for _, t in sorted(parts))
                lines.append(re.sub(r"\s+", " ", line).strip())
                cur_y = y
                parts = [(x0, txt)]
        line = " ".join(t for _, t in sorted(parts))
        lines.append(re.sub(r"\s+", " ", line).strip())
        return " ".join(l for l in lines if l)

    result = []
    for _, sno in sno_entries:
        row = {"sno": sno}
        for field, _ in col_fields:
            row[field] = spans_to_text(buckets[sno][field])
        result.append(row)
    return result


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    t0 = time.perf_counter()

    out_csv = os.path.join(OUT_DIR, "shabdavali.csv")
    out_db  = os.path.join(OUT_DIR, "shabdavali.db")

    print("=" * 60)
    print("  Saral Shabdavali – PDF Table Extractor")
    print("  Uses native PDF text layer (no OCR needed)")
    print("=" * 60)
    print(f"  PDF : {PDF_PATH}")
    print(f"  CSV : {out_csv}")
    print(f"  DB  : {out_db}")
    print()

    if not os.path.exists(PDF_PATH):
        print(f"  ERROR: PDF not found at {PDF_PATH}")
        return

    doc = fitz.open(PDF_PATH)
    num_pages = len(doc)
    print(f"  Pages : {num_pages}")

    section_map = build_section_map(doc)
    print(f"  Sections found : {[s for s, _ in section_map]}")
    print()

    # ── Extract ──────────────────────────────────────────────────────────────
    all_records = []
    errors = []
    bar_width = 40

    for pno in range(num_pages):
        try:
            rows = extract_page(doc[pno])
            sec  = section_for_page(pno, section_map)
            for r in rows:
                r["section"] = sec
            all_records.extend(rows)
        except Exception as e:
            errors.append((pno + 1, str(e)))

        done = pno + 1
        filled = int(bar_width * done / num_pages)
        bar    = "█" * filled + "░" * (bar_width - filled)
        print(f"\r  [{bar}] {done}/{num_pages}", end="", flush=True)

    print()
    doc.close()

    if errors:
        print(f"\n  Warnings ({len(errors)} pages had errors):")
        for pg, msg in errors[:5]:
            print(f"    Page {pg}: {msg}")

    print(f"\n  Raw records    : {len(all_records)}")

    # ── Deduplicate ──────────────────────────────────────────────────────────
    # Same (section, sno, word-prefix) can appear on two consecutive pages
    # when a row spans a page break.
    seen, deduped = set(), []
    for r in all_records:
        key = (r["section"], r["sno"], r["word"][:25])
        if key not in seen:
            seen.add(key)
            deduped.append(r)

    # Sort: use section_map page order, then sno within section
    sm_order = {letter: idx for idx, (letter, _) in enumerate(section_map)}
    deduped.sort(key=lambda r: (sm_order.get(r["section"], 99), r["sno"]))

    for i, r in enumerate(deduped, 1):
        r["id"] = i

    print(f"  After dedup    : {len(deduped)}")

    counts = Counter(r["section"] for r in deduped)
    print(f"  Per section    : { {k: counts[k] for k in sorted(counts)} }")
    print()

    # ── Write CSV ─────────────────────────────────────────────────────────────
    os.makedirs(OUT_DIR, exist_ok=True)
    fields = ["id", "sno", "section", "word",
              "hindi_synonyms", "usage_english", "usage_hindi"]
    with open(out_csv, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        w.writerows(deduped)
    print(f"  CSV saved  : {out_csv}  ({len(deduped)} rows)")

    # ── Write SQLite ──────────────────────────────────────────────────────────
    if os.path.exists(out_db):
        os.remove(out_db)
    conn = sqlite3.connect(out_db)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("""
        CREATE TABLE shabdavali (
            id              INTEGER PRIMARY KEY,
            sno             INTEGER,
            section         TEXT,
            word            TEXT,
            hindi_synonyms  TEXT,
            usage_english   TEXT,
            usage_hindi     TEXT
        )
    """)
    conn.execute("CREATE INDEX idx_word          ON shabdavali (word)")
    conn.execute("CREATE INDEX idx_section_sno   ON shabdavali (section, sno)")
    conn.executemany(
        "INSERT INTO shabdavali VALUES "
        "(:id,:sno,:section,:word,:hindi_synonyms,:usage_english,:usage_hindi)",
        deduped,
    )
    conn.commit()
    db_count = conn.execute("SELECT COUNT(*) FROM shabdavali").fetchone()[0]
    conn.close()
    print(f"  DB  saved  : {out_db}   ({db_count} rows)")

    # ── Sample output ─────────────────────────────────────────────────────────
    print("\n  Sample rows:")
    print("  " + "─" * 72)
    for r in deduped[52:57]:   # entries 53-57 (absolute interest … ownership)
        print(f"  [{r['id']:4d}] {r['section']}-{r['sno']:3d}.  {r['word']}")
        print(f"          Hindi : {r['hindi_synonyms']}")
        print(f"          Eng   : {r['usage_english'][:70]}")
        print(f"          Hindi : {r['usage_hindi'][:70]}")
        print()

    elapsed = time.perf_counter() - t0
    m, s = divmod(elapsed, 60)
    print(f"  Done in {int(m)}m {s:.1f}s")


if __name__ == "__main__":
    main()