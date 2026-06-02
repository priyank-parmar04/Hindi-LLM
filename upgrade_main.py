import sqlite3
import re
import os
import time
import pytesseract
from pdf2image import convert_from_path
from multiprocessing import Pool, cpu_count
from functools import partial

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

PDF_PATH      = r"D:\Hindi\Data\saralshabdavali.pdf"
DB_PATH       = r"D:\Hindi\Database\shabdavali.db"
TESSERACT_CMD = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
POPPLER_PATH  = r"C:\Users\Priyank\Downloads\Release-26.02.0-0\poppler-26.02.0\Library\bin"

DPI         = 300
CHUNK_SIZE  = 5
NUM_WORKERS = max(1, cpu_count() - 1)
TESS_LANG   = "hin+eng"
TESS_CONFIG = "--psm 6"

# ---------------------------------------------------------------------------
# Column x-boundaries as fraction of page width (calibrated from page7.png)
# Page is 2550px wide at 300 DPI.
# Column crop fractions calibrated from TSV gap analysis of page 7 (2550px @ 300 DPI).
# Gaps between columns: word ends at 0.247, hindi starts at 0.296,
#                       eng ends at 0.637, hindi_use starts at 0.668.
# Each crop uses the midpoint of the gap as the boundary.
# sno numbers appear at the left edge of the word column, so we include
# them in the word crop and parse sno from "53. absolute" style lines.
COL_CROPS = {
    "word":           (0.130, 0.272),
    "hindi_synonyms": (0.272, 0.415),   # ends before the | separators at 0.415
    "usage_english":  (0.430, 0.653),   # starts after the | separators
    "usage_hindi":    (0.653, 0.895),
}


# ---------------------------------------------------------------------------
# Database helpers
# ---------------------------------------------------------------------------

def create_db(db_path: str) -> sqlite3.Connection:
    os.makedirs(os.path.dirname(db_path), exist_ok=True)
    conn = sqlite3.connect(db_path)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA synchronous=NORMAL")
    conn.execute("PRAGMA cache_size=-64000")
    conn.execute("""
        CREATE TABLE IF NOT EXISTS shabdavali (
            id                INTEGER PRIMARY KEY AUTOINCREMENT,
            sno               INTEGER,
            word              TEXT,
            hindi_synonyms    TEXT,
            noun_synonyms     TEXT,
            verb_synonyms     TEXT,
            adjective_synonyms TEXT,
            adverb_synonyms   TEXT,
            usage_english     TEXT,
            usage_hindi       TEXT
        )
    """)
    conn.execute("CREATE INDEX IF NOT EXISTS idx_word ON shabdavali(word)")
    conn.commit()
    return conn


def bulk_insert(conn: sqlite3.Connection, records: list) -> int:
    if not records:
        return 0
    conn.executemany(
        """INSERT INTO shabdavali
               (sno, word, hindi_synonyms,
                noun_synonyms, verb_synonyms, adjective_synonyms, adverb_synonyms,
                usage_english, usage_hindi)
           VALUES (:sno, :word, :hindi_synonyms,
                   :noun_synonyms, :verb_synonyms, :adjective_synonyms, :adverb_synonyms,
                   :usage_english, :usage_hindi)""",
        records,
    )
    conn.commit()
    return len(records)


# ---------------------------------------------------------------------------
# hindi_synonyms → noun / verb / adjective / adverb splitter
# ---------------------------------------------------------------------------

_TYPE_RE = re.compile(
    r'\((n|v|adj|adv|n/v|v/n|५|७|0|r|vt|vi)\)',
    re.IGNORECASE
)
_TYPE_MAP = {
    'n': 'noun', 'v': 'verb', 'adj': 'adjective', 'adv': 'adverb',
    'n/v': 'noun', 'v/n': 'noun', '५': 'verb', '७': 'verb',
    '0': 'noun',  'r': 'noun',   'vt': 'verb',  'vi': 'verb',
}


def split_synonyms(text: str) -> dict:
    buckets = {'noun': [], 'verb': [], 'adjective': [], 'adverb': []}
    if not text:
        return buckets
    matches = list(_TYPE_RE.finditer(text))
    if not matches:
        v = re.sub(r'\s+', ' ', text).strip()
        if v:
            buckets['noun'].append(v)
        return buckets
    for i, m in enumerate(matches):
        bucket = _TYPE_MAP.get(m.group(1).lower(), 'noun')
        start  = m.end()
        end    = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        frag   = text[start:end]
        frag   = re.sub(r'^[\s\-—–]+', '', frag)
        frag   = re.sub(r'\s+', ' ', frag).strip()
        frag   = re.sub(r'(\s[A-Za-z]\b)+\s*$', '', frag).strip()
        if frag:
            buckets[bucket].append(frag)
    return buckets


# ---------------------------------------------------------------------------
# OCR + column assignment
# ---------------------------------------------------------------------------

def clean(text: str) -> str:
    if not text:
        return ""
    # Remove stray pipe chars OCR picks up from table borders
    text = text.replace("|", " ")
    return re.sub(r"\s+", " ", text).strip()


# Matches "53. absolute", "54| absolute law", "61 absolve", "6l absolve"
_SNO_WORD_RE = re.compile(r"^(\d+)[.\]|)\s]+(.*)$")

# How close (px) two TSV lines must be to count as the same logical row
_ROW_MERGE_PX = 6


def _crop_ocr_tsv(image, x0f: float, x1f: float):
    """
    Crop a column strip and return TSV data with per-word top positions,
    sorted by top. Returns list of (top, text) tuples for non-empty words.
    Trims the top 10% and bottom 5% to exclude page headers/footers.
    """
    w, h = image.size
    y_top = int(h * 0.10)   # skip header (page number, column headings)
    y_bot = int(h * 0.95)   # skip footer
    crop = image.crop((int(w * x0f), y_top, int(w * x1f), y_bot))
    df = pytesseract.image_to_data(
        crop, lang=TESS_LANG, config=TESS_CONFIG,
        output_type=pytesseract.Output.DATAFRAME
    )
    df["text"] = df["text"].astype(str)
    df = df[df["text"].notna() & (df["conf"] > 0) &
            df["text"].str.strip().ne("") &
            df["text"].str.strip().ne("nan") &
            df["text"].str.strip().ne("|")].copy()
    if df.empty:
        return []
    return list(zip(df["top"].tolist(), df["text"].tolist()))


def _group_by_line(words, merge_px=_ROW_MERGE_PX):
    """
    Group (top, text) word list into lines by merging tops within merge_px.
    Returns list of (avg_top, line_text) sorted by top.
    """
    if not words:
        return []
    lines = []
    cur_top = words[0][0]
    cur_words = [words[0][1]]
    for top, text in words[1:]:
        if top - cur_top <= merge_px:
            cur_words.append(text)
        else:
            lines.append((cur_top, " ".join(cur_words)))
            cur_top = top
            cur_words = [text]
    lines.append((cur_top, " ".join(cur_words)))
    return lines


def process_page_image(image) -> list:
    """
    OCR each column independently using TSV bounding boxes.
    Group words into lines by vertical position.
    Use the word column (which contains the sno prefix) to detect new entries,
    then match other column lines to the nearest word-column line by top position.
    """
    word_words  = _crop_ocr_tsv(image, *COL_CROPS["word"])
    hindi_words = _crop_ocr_tsv(image, *COL_CROPS["hindi_synonyms"])
    eng_words   = _crop_ocr_tsv(image, *COL_CROPS["usage_english"])
    hin_words   = _crop_ocr_tsv(image, *COL_CROPS["usage_hindi"])

    word_lines  = _group_by_line(word_words)
    hindi_lines = _group_by_line(hindi_words)
    eng_lines   = _group_by_line(eng_words)
    hin_lines   = _group_by_line(hin_words)

    # Build entry boundaries from the word column: each new sno starts a new entry.
    # Collect (sno, word_start_top, word_end_top) spans.
    entries = []
    for top, word_raw in word_lines:
        m = _SNO_WORD_RE.match(word_raw.strip())
        if m:
            entries.append({
                "sno":   int(m.group(1)),
                "word":  clean(m.group(2)),
                "top":   top,
                "lines": [],   # continuation word lines
            })
        elif entries:
            entries[-1]["lines"].append(word_raw)

    if not entries:
        return []

    # For each entry, collect all other-column lines that fall between
    # this entry's top and the next entry's top (+ a small buffer).
    def lines_in_range(col_lines, top_start, top_end):
        return " ".join(
            txt for t, txt in col_lines
            if top_start - 10 <= t < top_end + 10
        )

    records = []
    for i, entry in enumerate(entries):
        top_start = entry["top"]
        top_end   = entries[i + 1]["top"] if i + 1 < len(entries) else top_start + 9999

        word  = entry["word"]
        if entry["lines"]:
            word = clean(word + " " + " ".join(entry["lines"]))

        hindi_syn = clean(lines_in_range(hindi_lines, top_start, top_end))
        buckets   = split_synonyms(hindi_syn)

        records.append({
            "sno":               entry["sno"],
            "word":              word,
            "hindi_synonyms":    hindi_syn,
            "noun_synonyms":     " | ".join(buckets["noun"]),
            "verb_synonyms":     " | ".join(buckets["verb"]),
            "adjective_synonyms":" | ".join(buckets["adjective"]),
            "adverb_synonyms":   " | ".join(buckets["adverb"]),
            "usage_english":     clean(lines_in_range(eng_lines,   top_start, top_end)),
            "usage_hindi":       clean(lines_in_range(hin_lines,   top_start, top_end)),
        })

    return records


# ---------------------------------------------------------------------------
# Worker (module-level → picklable)
# ---------------------------------------------------------------------------

def process_page_range(pdf_path: str, page_indices: list) -> list:
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_CMD
    results = []
    try:
        images = convert_from_path(
            pdf_path,
            dpi=DPI,
            first_page=page_indices[0] + 1,
            last_page=page_indices[-1] + 1,
            poppler_path=POPPLER_PATH,
        )
        for img in images:
            try:
                results.extend(process_page_image(img))
            except Exception as e:
                print(f"\n  [WARN] page failed: {e}")
    except Exception as e:
        print(f"\n  [ERROR] worker failed pages {page_indices[:3]}: {e}")
    return results


# ---------------------------------------------------------------------------
# Progress bar
# ---------------------------------------------------------------------------

def _progress_bar(done: int, total: int, width: int = 40) -> str:
    pct    = done / total if total else 0
    filled = int(width * pct)
    bar    = "█" * filled + "░" * (width - filled)
    return f"\r  [{bar}] {done}/{total} chunks  ({pct*100:.1f}%)"


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_CMD

    try:
        ver = pytesseract.get_tesseract_version()
        print(f"  Tesseract version : {ver}")
    except Exception:
        print("\n  ERROR: Tesseract not found.")
        return

    t_start = time.perf_counter()

    print("=" * 60)
    print("  Shabdavali PDF → SQLite Extractor  (OCR / Tesseract)")
    print("=" * 60)
    print(f"  PDF      : {PDF_PATH}")
    print(f"  Database : {DB_PATH}")
    print(f"  DPI      : {DPI}  |  Lang : {TESS_LANG}")
    print(f"  Workers  : {NUM_WORKERS}  |  Chunk : {CHUNK_SIZE} pages")
    print()

    from pdf2image.pdf2image import pdfinfo_from_path
    try:
        info = pdfinfo_from_path(PDF_PATH, poppler_path=POPPLER_PATH)
        num_pages = info["Pages"]
    except Exception:
        import pdfplumber
        with pdfplumber.open(PDF_PATH) as pdf:
            num_pages = len(pdf.pages)

    print(f"  Total pages : {num_pages}")
    chunks       = [list(range(num_pages))[i : i + CHUNK_SIZE]
                    for i in range(0, num_pages, CHUNK_SIZE)]
    total_chunks = len(chunks)
    print(f"  Total chunks: {total_chunks}")
    print()

    worker_fn   = partial(process_page_range, PDF_PATH)
    all_records = []

    print("  Running OCR …")
    with Pool(processes=NUM_WORKERS) as pool:
        for done, batch in enumerate(pool.imap(worker_fn, chunks), start=1):
            all_records.extend(batch)
            print(_progress_bar(done, total_chunks), end="", flush=True)

    print()
    print(f"\n  Records extracted : {len(all_records)}")

    # Deduplicate
    seen, deduped = set(), []
    for r in all_records:
        key = (r["sno"], r["word"])
        if key not in seen:
            seen.add(key)
            deduped.append(r)
    deduped.sort(key=lambda r: (r["sno"], r.get("word", "")))
    print(f"  After dedup      : {len(deduped)}")

    print("\n  Writing to database …", end="", flush=True)
    conn = create_db(DB_PATH)
    inserted = bulk_insert(conn, deduped)
    conn.close()
    print(f" {inserted} rows committed.")

    elapsed = time.perf_counter() - t_start
    mins, secs = divmod(elapsed, 60)
    print(f"\n  Done in {int(mins)}m {secs:.1f}s")
    print(f"  Database saved : {DB_PATH}")

    print("\n  Sample rows:")
    print("  " + "-" * 76)
    conn = sqlite3.connect(DB_PATH)
    for row in conn.execute("SELECT * FROM shabdavali LIMIT 5"):
        print(f"    ID            : {row[0]}")
        print(f"    S.No          : {row[1]}")
        print(f"    Word          : {row[2]}")
        print(f"    Hindi Synonyms: {row[3]}")
        print(f"    English Usage : {row[4]}")
        print(f"    Hindi Usage   : {row[5]}")
        print()
    conn.close()


if __name__ == "__main__":
    main()
