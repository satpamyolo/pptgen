#!/usr/bin/env python3
"""
doctoppt.py

Automated Catholic Mass PowerPoint Presentation Generator (.doc/.docx -> .pptx).
Supports both Bahasa Indonesia and Basa Jawa (Javanese).

Rules & Workflow:
  1. Cover Slides (cover/indo.pptx or cover/java.pptx):
     - Initialized directly from the master cover presentation (20.0" x 11.25" full resolution).
     - Keeps all original image files, high resolutions, graphics, and framing 100% untouched.
     - Simply updates the date, title, and liturgical year text in-place.
  2. ARDAS Slides (rd/ardas/indo.pptx or rd/ardas/java.pptx):
     - Inserted in the presentation when ARDAS is mentioned in the input document.
  3. Section Transition Slides (template/template.pptx):
     - Used ONLY for headings that do NOT contain body text content
       (e.g., "Tanda Salib", "Tobat" / "Pamartobat", "Tuhan Kasihanilah Kami" / "Gusti Nyuwun Kawelasan",
       "Kemuliaan" / "Minulya", "Homili", "Syahadat", "Persiapan Persembahan", "Kudus" / "Suci",
       "Bapa Kami" / "Rama Kawula", "Anak Domba Allah" / "Cempening Allah", "Komuni",
       "Warta Paroki" / "Pawartos Paroki", "Berkat dan Pengutusan" / "Berkat lan Ayahan").
     - Fully clones template slide background (p:bg) and centered title. NO top-left headline added.
  4. Text Converter / Content Slides (Doa Kolekta, Bacaan I, Mazmur, Bacaan II,
     Bait Pengantar Injil, Bacaan Injil, Doa Umat, Doa Persembahan, Doa Komuni):
     - Solid pure black background (#000000).
     - Starts directly on content slides (NO extra transition slide before the section).
     - Top-left section headline.
     - Full-width vertically centered (middle-anchored) body box.
     - Arial Bold 70pt body; text is measured and split into balanced slides
       of at most 6 rendered lines (prompts/responses included).
     - Standard 2-Slide Doa Umat format.
     - Catholic liturgical color styling: White (#FFFFFF) & Gold (#FEBA17).
"""

import argparse
import copy
from datetime import datetime, timedelta
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple

import docx
from docx import Document
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

# --------------------------------------------------------------------------
# Dimensions & Styling Constants (20.0" x 11.25" Master 16:9 Standard)
# --------------------------------------------------------------------------

SLIDE_WIDTH_IN = 20.0
SLIDE_HEIGHT_IN = 11.25

HEADLINE_LEFT_IN = 0.62
HEADLINE_TOP_IN = 0.53
HEADLINE_WIDTH_IN = 11.24       # leaves room for the posture label on the right
HEADLINE_HEIGHT_IN = 1.40
HEADLINE_SUB_FONT_SIZE_PT = 38  # two-line header (e.g. "BACAAN I" + "Yes. 63:16b-17")

POSTURE_LEFT_IN = 12.16
POSTURE_WIDTH_IN = 7.18
POSTURE_HEIGHT_IN = 0.76
HEADLINE_FONT_NAME = "Arial"
HEADLINE_FONT_SIZE_PT = 40

BODY_LEFT_IN = 1.12
BODY_TOP_IN = 1.90
BODY_WIDTH_IN = 17.76
BODY_HEIGHT_IN = 8.20
BODY_FONT_NAME = "Arial"
BODY_FONT_SIZE_PT = 70          # Arial Bold 70 — matches the ARDAS reference slides
BODY_PARA_SPACE_PT = 10
LINE_HEIGHT_FACTOR = 1.2        # single line spacing ≈ 1.2 × font size
MAX_BODY_LINES = 6              # 6 × 84pt = 504pt of 605pt box → never cramped

TRANSITION_MAX_FONT_PT = 140
TRANSITION_MIN_ONE_LINE_PT = 96

COLOR_WHITE = RGBColor(255, 255, 255)
COLOR_GOLD = RGBColor(254, 186, 23)
COLOR_BG_BLACK = RGBColor(0, 0, 0)
_P_NS = '{http://schemas.openxmlformats.org/presentationml/2006/main}'

# --------------------------------------------------------------------------
# Text Measurement (Arial Bold advance widths, 1/1000 em)
# Font-independent so layout is identical on macOS and on Lambda (no Arial).
# --------------------------------------------------------------------------

_ARIAL_BOLD_WIDTH_GROUPS = {
    238: "'", 278: " ,./I\\ijl‘’", 280: "|", 333: "!()-:;[]`ft", 389: "*r{}",
    474: '"', 500: "z“”", 556: "#$0123456789J_aceksvxy–éèêëáàâ", 584: "+<=>^~",
    611: "?FLTZbdghnopqu", 667: "EPSVXYÉÈ", 722: "&ABCDHKNRU", 778: "GOQw",
    833: "M", 889: "%m", 944: "W", 975: "@", 1000: "…—",
}
_ARIAL_BOLD_WIDTHS = {c: w for w, cs in _ARIAL_BOLD_WIDTH_GROUPS.items() for c in cs}
_WRAP_SAFETY = 0.96  # leave slack for renderer differences (PowerPoint/Keynote/LibreOffice)


def text_width_pt(text: str, font_pt: float) -> float:
    return sum(_ARIAL_BOLD_WIDTHS.get(c, 600) for c in text) * font_pt / 1000.0


def wrap_line_count(text: str, font_pt: float, box_width_pt: float) -> int:
    """Greedy word-wrap simulation; returns the number of rendered lines."""
    limit = box_width_pt * _WRAP_SAFETY
    lines, cur = 0, ""
    for word in text.split():
        trial = f"{cur} {word}" if cur else word
        if cur and text_width_pt(trial, font_pt) > limit:
            lines += 1
            cur = word
        else:
            cur = trial
    return lines + (1 if cur else 0)


def body_lines(paragraphs_data: List[Dict[str, Any]], font_pt: float = BODY_FONT_SIZE_PT) -> int:
    width_pt = BODY_WIDTH_IN * 72
    return sum(
        wrap_line_count(''.join(r['text'] for r in p.get('runs', [])), font_pt, width_pt)
        for p in paragraphs_data
    )


def body_fits(paragraphs_data: List[Dict[str, Any]]) -> bool:
    return body_lines(paragraphs_data) <= MAX_BODY_LINES

# --------------------------------------------------------------------------
# Date Parsing & Calculation
# --------------------------------------------------------------------------

MONTH_NAMES_ID = {
    1: 'Januari', 2: 'Februari', 3: 'Maret', 4: 'April', 5: 'Mei', 6: 'Juni',
    7: 'Juli', 8: 'Agustus', 9: 'September', 10: 'Oktober', 11: 'November', 12: 'Desember'
}

MONTH_MAP = {
    'januari': 1, 'jan': 1, 'februari': 2, 'feb': 2, 'maret': 3, 'mar': 3,
    'april': 4, 'apr': 4, 'mei': 5, 'juni': 6, 'jun': 6, 'juli': 7, 'jul': 7,
    'agustus': 8, 'agu': 8, 'agt': 8, 'august': 8, 'september': 9, 'sep': 9,
    'oktober': 10, 'okt': 10, 'november': 11, 'nov': 11, 'desember': 12, 'des': 12
}


def parse_dates_and_metadata(doc: Document) -> Tuple[Optional[str], Optional[str], Optional[str], Optional[str]]:
    """
    Extract Sunday Date, calculate Saturday Date (1 day prior), Sunday Title, and Liturgical Year.
    """
    sunday_str = None
    saturday_str = None
    title_str = None
    year_str = None

    for p in doc.paragraphs[:30]:
        t = p.text.strip()
        if not t:
            continue

        # Extract Date
        if not sunday_str:
            m = re.search(r'(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})', t)
            if m:
                day = int(m.group(1))
                m_str = m.group(2).lower()
                year = int(m.group(3))
                month = MONTH_MAP.get(m_str)
                if month:
                    sunday_dt = datetime(year, month, day)
                    saturday_dt = sunday_dt - timedelta(days=1)
                    sunday_str = f"Minggu, {sunday_dt.day} {MONTH_NAMES_ID[sunday_dt.month]} {sunday_dt.year}"
                    saturday_str = f"Sabtu, {saturday_dt.day} {MONTH_NAMES_ID[saturday_dt.month]} {saturday_dt.year}"

        # Extract Title & Liturgical Year
        m_title = re.search(r'(HARI\s+MINGGU\s+[^\(\n\r]+|NGAHAD\s+[^\(\n\r]+|BOJANA\s+EKARISTI\s+[^\(\n\r]+)', t, re.I)
        if m_title and not title_str:
            clean_title = m_title.group(1).strip()
            clean_title = re.sub(r'^(BOJANA\s+EKARISTI\s+)', '', clean_title, flags=re.I).strip()
            title_str = clean_title.upper()

        m_year = re.search(r'\(([ABC])\)', t)
        if m_year and not year_str:
            year_str = f"TAHUN LITURGI {m_year.group(1).upper()}"

    return sunday_str, saturday_str, title_str, year_str


# --------------------------------------------------------------------------
# Word Document Ingestion & Conversion (.doc -> .docx)
# --------------------------------------------------------------------------

def convert_to_docx(input_path: str) -> str:
    """Convert .doc to .docx using macOS textutil or LibreOffice."""
    out_dir = tempfile.mkdtemp(prefix="docx_to_ppt_out_")
    out_file = os.path.join(out_dir, f"{Path(input_path).stem}.docx")

    # 1. macOS native textutil
    if sys.platform == "darwin":
        textutil_exe = shutil.which("textutil") or ("/usr/bin/textutil" if os.path.exists("/usr/bin/textutil") else None)
        if textutil_exe:
            try:
                res = subprocess.run(
                    [textutil_exe, "-convert", "docx", input_path, "-output", out_file],
                    capture_output=True,
                    text=True,
                    timeout=60,
                )
                if res.returncode == 0 and os.path.exists(out_file):
                    return out_file
            except Exception:
                pass

    # 2. LibreOffice
    soffice_exe = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice_exe:
        profile_dir = tempfile.mkdtemp(prefix="docx_to_ppt_profile_")
        try:
            res = subprocess.run(
                [
                    soffice_exe,
                    "--headless",
                    "--norestore",
                    f"-env:UserInstallation={Path(profile_dir).as_uri()}",
                    "--convert-to", "docx",
                    "--outdir", out_dir,
                    input_path,
                ],
                capture_output=True,
                text=True,
                timeout=180,
            )
            converted = Path(out_dir) / f"{Path(input_path).stem}.docx"
            if res.returncode == 0 and converted.exists():
                return str(converted)
        except Exception:
            pass
        finally:
            shutil.rmtree(profile_dir, ignore_errors=True)

    shutil.rmtree(out_dir, ignore_errors=True)
    raise RuntimeError(
        f"Unable to convert '{input_path}' to .docx. "
        "Please ensure macOS 'textutil' or LibreOffice is available, or supply a .docx file."
    )


def read_docx(input_path: str) -> Document:
    if not os.path.isfile(input_path):
        raise FileNotFoundError(f"File not found: {input_path}")

    ext = os.path.splitext(input_path)[1].lower()
    if ext == ".doc":
        converted_path = convert_to_docx(input_path)
        try:
            return Document(converted_path)
        finally:
            shutil.rmtree(os.path.dirname(converted_path), ignore_errors=True)
    elif ext == ".docx":
        return Document(input_path)
    else:
        raise ValueError(f"Supported input formats are .doc and .docx, got: {input_path}")


def detect_is_javanese(doc: Document) -> bool:
    """Detect if the liturgical document is in Javanese or Indonesian."""
    sample_text = " ".join(p.text for p in doc.paragraphs[:35])
    return bool(re.search(r'\b(waosan|kidung|sembahyang|munjuk|sampeyan\s+dalem|kawula|gusti|ngahad|pethikan)\b', sample_text, re.I))


# --------------------------------------------------------------------------
# Text Chunking Utilities
# --------------------------------------------------------------------------

_STRONG_BREAK = ('.', ';', ':', '!', '?', '.”', '!”', '?”', '."', '.’')
_WEAK_BREAK = (',', '”', '"', '’')


def split_text_into(text: str, num_chunks: int, weights: Optional[List[float]] = None) -> List[str]:
    """
    Split text into exactly `num_chunks` chunks of balanced rendered width
    (proportional to `weights` if given), preferring to break after sentence
    punctuation, then commas.
    """
    words = re.sub(r'\s+', ' ', text).strip().split()
    if not words:
        return []
    num_chunks = max(1, min(num_chunks, len(words)))
    if num_chunks == 1:
        return [' '.join(words)]

    space = text_width_pt(' ', 1000)
    cum = []
    total = 0.0
    for i, w in enumerate(words):
        total += text_width_pt(w, 1000) + (space if i else 0)
        cum.append(total)
    if not weights or len(weights) != num_chunks or sum(weights) <= 0:
        weights = [1.0] * num_chunks
    targets, acc = [], 0.0
    for w in weights[:-1]:
        acc += w
        targets.append(total * acc / sum(weights))
    chunk_w = total / num_chunks

    cuts = []
    prev = 0
    for j in range(1, num_chunks):
        target = targets[j - 1]
        best_i, best_score = None, float('inf')
        # boundary after word index i (exclusive end = i+1); keep room for remaining chunks
        for i in range(prev, len(words) - (num_chunks - j)):
            score = abs(cum[i] - target)
            if words[i].endswith(_STRONG_BREAK):
                score -= chunk_w * 0.30
            elif words[i].endswith(_WEAK_BREAK):
                score -= chunk_w * 0.15
            if score < best_score:
                best_i, best_score = i, score
        cuts.append(best_i + 1)
        prev = best_i + 1

    bounds = [0] + cuts + [len(words)]
    return [' '.join(words[a:b]) for a, b in zip(bounds, bounds[1:])]


def paginate(text: str, build: Any, min_slides: int = 1) -> List[List[Dict[str, Any]]]:
    """
    Split `text` into the fewest balanced slides whose full body (built by
    `build(chunk, index, total)`, including prompts/responses) fits at
    BODY_FONT_SIZE_PT within MAX_BODY_LINES.
    """
    text = re.sub(r'\s+', ' ', text).strip()
    if not text:
        return []
    n_words = len(text.split())
    width_pt = BODY_WIDTH_IN * 72
    est = -(-wrap_line_count(text, BODY_FONT_SIZE_PT, width_pt) // MAX_BODY_LINES)
    k = max(min_slides, est, 1)
    while True:
        # Room left on each slide after its fixed prompt/title/response lines.
        weights = [max(1, MAX_BODY_LINES - body_lines(build('', i, k))) for i in range(k)]
        chunks = split_text_into(text, k, weights)
        slides = [build(c, i, len(chunks)) for i, c in enumerate(chunks)]
        if all(body_fits(s) for s in slides) or k >= n_words:
            return slides
        k += 1


# --------------------------------------------------------------------------
# Liturgical Document Flow Parsing
# --------------------------------------------------------------------------

CONTENT_SECTION_PATTERNS = [
    (re.compile(r'^(Doa|Sembahyang)\s+Kolekta', re.I), 'Doa Kolekta'),
    (re.compile(r'^(Bacaan|Waosan)\s+(I\b|1\b)\s*:?\s*(.*)', re.I), 'Bacaan I'),
    (re.compile(r'^(Mazmur\s+Tanggapan|Kidung\s+Panglimbang)', re.I), 'Mazmur Tanggapan'),
    (re.compile(r'^(Bacaan|Waosan)\s+(II\b|2\b)\s*:?\s*(.*)', re.I), 'Bacaan II'),
    (re.compile(r'^(Bait\s+Pengantar\s+Injil|Kidung\s+Cecala)', re.I), 'Bait Pengantar Injil'),
    (re.compile(r'^(Bacaan|Waosan)\s+Injil\b\s*:?\s*(.*)', re.I), 'Bacaan Injil'),
    (re.compile(r'^(Doa|Sembahyangan)\s+Umat', re.I), 'Doa Umat'),
    (re.compile(r'^(Doa\s+Atas\s+Persembahan|Sembahyang\s+Cecawis\s+Pisungsung)', re.I), 'Doa Atas Persembahan'),
    (re.compile(r'^(Doa\s+Sesudah\s+Komuni|Sembahyang\s+Bakda\s+komuni)', re.I), 'Doa Sesudah Komuni'),
]

HEADING_ONLY_PATTERNS = [
    re.compile(r'^LITURGI\s+SABDA\b', re.I),
    re.compile(r'^Tanda\s+Salib', re.I),
    re.compile(r'^Pengantar\s+oleh', re.I),
    re.compile(r'^(Tobat|Pamartobat)\b', re.I),
    re.compile(r'^(Tuhan\s+Kasihanilah\s+Kami|Gusti\s+Nyuwun\s+Kawelasan)\b', re.I),
    re.compile(r'^(Kemuliaan|Minulya)\b', re.I),
    re.compile(r'^Homili\b', re.I),
    re.compile(r'^Syahadat\b', re.I),
    re.compile(r'^(Persiapan\s+Persembahan|Kidung\s+cecawis\s+pisungsung)\b', re.I),
    re.compile(r'^(Kudus|Suci)\b', re.I),
    re.compile(r'^(Doa\s+Syukur\s+Agung|Sembahyang\s+Puji\s+Panuwun\s+Agung|Semahyangan\s+Ekaristi)\b', re.I),
    re.compile(r'^Prefasi\b', re.I),
    re.compile(r'^(Bapa\s+Kami|Rama\s+Kawula)\b', re.I),
    re.compile(r'^(Anak\s+Domba\s+Allah|Cempening\s+Allah)\b', re.I),
    re.compile(r'^Komuni\b', re.I),
    re.compile(r'^(Warta\s+Paroki|Pawartos\s+Paroki)\b', re.I),
    re.compile(r'^(Berkat-Pengutusan|Berkat\s+lan\s+Ayahan|Berkat)\b', re.I),
]

SKIP_PATTERNS = [
    re.compile(r'^(RITUS\s+P[EA]MBUKA|LITURGI\s+EKARISTI|RITUS\s+PENUTUP)', re.I),
    re.compile(r'^(PAROKI\s+|BUNDA\s+PENASIHAT|Jl\.\s*Sanun|HARI\s+MINGGU|BOJANA\s+EKARISTI|Wates,)', re.I),
    re.compile(r'^PAGE\b', re.I),
]


def clean_paragraph_text(text: str) -> str:
    text = re.sub(r'[\t\r\f\v]+', ' ', text)
    text = re.sub(r' {2,}', ' ', text)
    return text.strip()


_ROLE_SHORT = {'imam': 'I', 'umat': 'U', 'lektor': 'L', 'i': 'I', 'u': 'U', 'l': 'L'}


def format_role_line(text: str) -> str:
    """Normalise a speaker line to 'X: text' (e.g. 'I\tDemikianlah' -> 'I: Demikianlah')."""
    t = clean_paragraph_text(text)
    m = re.match(r'^(Imam|Umat|Lektor|I|U|L)(?:\s*[:.\-]\s*|\s+)(?=\S)', t, re.I)
    if not m:
        return t
    return f"{_ROLE_SHORT[m.group(1).lower()]}: {t[m.end():]}"


def strip_reader_prefix(text: str) -> str:
    """Drop a leading 'L'/'I' reader marker and any 'Pethikan … :' / 'Bacaan dari … :' intro from body text."""
    t = re.sub(r'^(L|I|Lektor|Imam)(?:\s*[:.\-]\s*|\s+)(?=\S)', '', clean_paragraph_text(text))
    t = re.sub(r'^(Pethikan|Bacaan\s+dari)\b[^:]{0,80}\s:\s*', '', t, flags=re.I)
    return t.strip()


def clean_heading_for_transition(raw_text: str, is_javanese: bool = False) -> str:
    """Format raw section headings into clean, uppercase transition slide titles."""
    t = clean_paragraph_text(raw_text)
    if re.match(r'^LITURGI\s+SABDA', t, re.I):
        return 'LITURGI SABDA'
    if re.match(r'^Tanda\s+Salib', t, re.I):
        return 'TANDA SALIB'
    if re.match(r'^Pengantar\b', t, re.I):
        return 'PENGANTAR'
    if re.match(r'^(Tobat|Pamartobat)\b', t, re.I):
        return 'PAMARTOBAT' if 'pamartobat' in t.lower() else 'PERNYATAAN TOBAT'
    if re.match(r'^Komuni\b', t, re.I):
        return 'KOMUNI' if is_javanese else 'PENERIMAAN KOMUNI'
    if re.match(r'^(Tuhan\s+Kasihanilah|Gusti\s+Nyuwun)\b', t, re.I):
        return 'GUSTI NYUWUN KAWELASAN' if 'gusti' in t.lower() else 'TUHAN KASIHANILAH KAMI'
    if re.match(r'^(Kemuliaan|Minulya)\b', t, re.I):
        return 'MINULYA' if 'minulya' in t.lower() else 'KEMULIAAN'
    if re.match(r'^(Berkat-Pengutusan|Berkat\s+lan\s+Ayahan|Berkat)\b', t, re.I):
        return 'BERKAT LAN AYAHAN' if 'ayahan' in t.lower() else 'BERKAT PENGUTUSAN'
    if re.match(r'^(Doa\s+Syukur\s+Agung|Sembahyang\s+Puji|Semahyangan\s+Ekaristi)', t, re.I):
        return 'DOA SYUKUR AGUNG'
    if re.match(r'^(Persiapan\s+Persembahan|Kidung\s+cecawis)', t, re.I):
        return 'PERSIAPAN PERSEMBAHAN'
    if re.match(r'^(Warta\s+Paroki|Pawartos\s+Paroki)', t, re.I):
        return 'PAWARTOS PAROKI' if 'pawartos' in t.lower() else 'WARTA PAROKI'
    if re.match(r'^(Rama\s+Kawula|Bapa\s+Kami)', t, re.I):
        return 'RAMA KAWULA' if 'rama' in t.lower() else 'BAPA KAMI'
    if re.match(r'^(Cempening\s+Allah|Anak\s+Domba)', t, re.I):
        return 'CEMPENING ALLAH' if 'cempening' in t.lower() else 'ANAK DOMBA ALLAH'
    if re.match(r'^(Suci|Kudus)', t, re.I):
        return 'SUCI' if 'suci' in t.lower() else 'KUDUS'
    return re.sub(r'[:.\(\)-]+$', '', t).strip().upper()


def parse_document_flow(doc: Document, is_javanese: bool = False) -> List[Dict[str, Any]]:
    """Parse document into an ordered sequence of flow items."""
    flow = []
    current_content_sec = None

    for p in doc.paragraphs:
        raw = clean_paragraph_text(p.text)
        if not raw:
            continue

        if any(sp.match(raw) for sp in SKIP_PATTERNS):
            continue

        # Check if ARDAS
        if re.search(r'ARDAS', raw, re.I):
            flow.append({'item_type': 'ARDAS', 'raw_text': raw})
            current_content_sec = None
            continue

        # Check if Content Section
        matched_content = None
        for pat, sec_type in CONTENT_SECTION_PATTERNS:
            m = pat.match(raw)
            if m:
                matched_content = sec_type
                break

        if matched_content:
            current_content_sec = {
                'item_type': 'CONTENT_SECTION',
                'sec_type': matched_content,
                'headline': clean_headline(raw),
                'paragraphs': []
            }
            flow.append(current_content_sec)
            continue

        # Check if Heading Only
        matched_heading = any(pat.match(raw) for pat in HEADING_ONLY_PATTERNS)
        if matched_heading:
            trans_title = clean_heading_for_transition(raw, is_javanese)
            flow.append({'item_type': 'HEADING_ONLY', 'transition_title': trans_title, 'raw_text': raw})
            current_content_sec = None
            continue

        # Otherwise body paragraph for current content section
        if current_content_sec:
            current_content_sec['paragraphs'].append(raw)

    return flow


# --------------------------------------------------------------------------
# Slide Building & Template Cloning
# --------------------------------------------------------------------------

def clone_slide_with_media(prs_dest: Presentation, slide_src: Any) -> Any:
    """
    Deep clone a slide with all shapes, text frames, slide background (p:bg),
    AND image/media relationships preserved.
    """
    blank_layout = prs_dest.slide_layouts[6] if len(prs_dest.slide_layouts) > 6 else prs_dest.slide_layouts[0]
    new_slide = prs_dest.slides.add_slide(blank_layout)
    for ph in list(new_slide.placeholders):
        sp = ph._element
        sp.getparent().remove(sp)

    # 1. Map and copy all image relationships from slide_src to new_slide
    rid_map = {}
    for rel_id, rel in slide_src.part.rels.items():
        if 'image' in rel.reltype:
            img_blob = rel.target_part.blob
            img_part = prs_dest.part.package.get_or_add_image_part(io.BytesIO(img_blob))
            new_rid = new_slide.part.relate_to(img_part, RT.IMAGE)
            rid_map[rel_id] = new_rid

    # 2. Deepcopy slide background (p:bg) if present
    bg_src = slide_src._element.find('{http://schemas.openxmlformats.org/presentationml/2006/main}cSld/{http://schemas.openxmlformats.org/presentationml/2006/main}bg')
    if bg_src is not None:
        bg_copy = copy.deepcopy(bg_src)
        xml_bg = pptx.oxml.xmlchemy.serialize_for_reading(bg_copy)
        for old_rid, new_rid in rid_map.items():
            if old_rid != new_rid:
                xml_bg = xml_bg.replace(f'r:embed="{old_rid}"', f'r:embed="{new_rid}"')
                xml_bg = xml_bg.replace(f'r:link="{old_rid}"', f'r:link="{new_rid}"')
        new_bg = pptx.oxml.parse_xml(xml_bg)

        cSld = new_slide._element.find('{http://schemas.openxmlformats.org/presentationml/2006/main}cSld')
        old_bg = cSld.find('{http://schemas.openxmlformats.org/presentationml/2006/main}bg')
        if old_bg is not None:
            cSld.replace(old_bg, new_bg)
        else:
            cSld.insert(0, new_bg)

    # 3. Deepcopy shape tree and remap rIds in XML
    spTree = copy.deepcopy(slide_src.shapes._spTree)
    xml_str = pptx.oxml.xmlchemy.serialize_for_reading(spTree)
    for old_rid, new_rid in rid_map.items():
        if old_rid != new_rid:
            xml_str = xml_str.replace(f'r:embed="{old_rid}"', f'r:embed="{new_rid}"')
            xml_str = xml_str.replace(f'r:link="{old_rid}"', f'r:link="{new_rid}"')

    new_spTree = pptx.oxml.parse_xml(xml_str)
    for child in list(new_slide.shapes._spTree):
        new_slide.shapes._spTree.remove(child)
    for child in list(new_spTree):
        new_slide.shapes._spTree.append(child)

    return new_slide


def create_transition_slide(prs: Presentation, tmpl_prs: Presentation, title_text: str) -> Any:
    """
    Transition card cloned from template/template.pptx (background preserved).
    Two-word titles go one word per line (e.g. "LITURGI / SABDA"), like the manual decks;
    longer titles stay on one line and shrink to fit.
    """
    base_slide = tmpl_prs.slides[0]
    slide = clone_slide_with_media(prs, base_slide)
    words = title_text.upper().split()
    lines = words if len(words) == 2 else [' '.join(words)]

    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        # Grow the box vertically around its original centre so 2 lines never spill.
        center = sh.top + sh.height // 2
        new_h = min(int(Inches(5.0)), int(prs.slide_height))
        sh.top = max(0, center - new_h // 2)
        sh.height = new_h
        box_w, box_h = sh.width / 12700, sh.height / 12700

        font_sz = None
        for sz in range(TRANSITION_MAX_FONT_PT, 59, -5):
            if (all(text_width_pt(l, sz) <= box_w * _WRAP_SAFETY for l in lines)
                    and len(lines) * sz * LINE_HEIGHT_FACTOR <= box_h):
                font_sz = sz
                break
        if font_sz is None:  # very long single title: allow wrapping
            lines = [' '.join(words)]
            font_sz = 60
            for sz in range(TRANSITION_MIN_ONE_LINE_PT, 59, -5):
                if wrap_line_count(lines[0], sz, box_w) * sz * LINE_HEIGHT_FACTOR <= box_h:
                    font_sz = sz
                    break

        tf = sh.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.text = '\n'.join(lines)
        for p in tf.paragraphs:
            p.alignment = PP_ALIGN.CENTER
            for r in p.runs:
                r.font.name = HEADLINE_FONT_NAME
                r.font.size = Pt(font_sz)
                r.font.bold = True
                r.font.color.rgb = COLOR_WHITE
    return slide


def set_black_background(slide: Any):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = COLOR_BG_BLACK


def create_content_slide_base(prs: Presentation) -> Any:
    """Create a content slide with a pure black (#000000) background."""
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    slide = prs.slides.add_slide(blank_layout)
    for ph in list(slide.placeholders):
        sp = ph._element
        sp.getparent().remove(sp)
    set_black_background(slide)
    return slide


def clean_headline(text: str) -> str:
    t = clean_paragraph_text(text).rstrip('.')
    t = re.sub(r'\s+([:;,])', r'\1', t)       # "Injil : Mat" -> "Injil: Mat"
    t = re.sub(r'\(\s+', '(', t)              # "( Ef." -> "(Ef."
    t = re.sub(r'\s+\)', ')', t)
    return t


# Bible reference at the end of a line, e.g. "Yer. 20:7-9", "Èzèkièl 33:7-9", "1 Tim 6:11-16"
_BIBLE_REF_RE = re.compile(r'((?:[1-3]\s?)?[^\W\d_][^\W\d_]*\.?\s*\d+\s*:\s*\d[\d\s\-\.,;:abcd]*)$')


def extract_bible_ref(text: str) -> str:
    t = clean_headline(text).rstrip(' :.')
    t = re.sub(r'[()]', '', t).strip()
    m = _BIBLE_REF_RE.search(t)
    return m.group(1).strip() if m else ''


POSTURE = {
    # sec_type: (Indonesian, Javanese)
    'Doa Kolekta': ('Umat Berdiri', 'Umat Jumeneng'),
    'Bacaan I': ('Umat Duduk', 'Umat Lenggah'),
    'Mazmur Tanggapan': ('Umat Duduk', 'Umat Lenggah'),
    'Bacaan II': ('Umat Duduk', 'Umat Lenggah'),
    'Bait Pengantar Injil': ('Umat Berdiri', 'Umat Jumeneng'),
    'Bacaan Injil': ('Umat Berdiri', 'Umat Jumeneng'),
    'Doa Umat': ('Umat Berdiri', 'Umat Jumeneng'),
    'Doa Atas Persembahan': ('Umat Berdiri', 'Umat Jumeneng'),
    'Doa Sesudah Komuni': ('Umat Berdiri', 'Umat Jumeneng'),
}


def _add_textbox(slide, left, top, width, height):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    return tf


def _style(run, size, bold, color=COLOR_WHITE):
    run.font.name = HEADLINE_FONT_NAME
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def add_content_headline(slide: Any, hdr: Dict[str, Any]):
    """
    Top bar like the manual decks: bold title (+ optional regular second line, e.g. the
    Bible reference or REFREN/AYAT) on the left, posture label ("Umat Berdiri") on the right.
    """
    title, sub, posture = hdr.get('title', ''), hdr.get('sub'), hdr.get('posture')
    size = HEADLINE_SUB_FONT_SIZE_PT if sub else HEADLINE_FONT_SIZE_PT
    while size > 28 and any(wrap_line_count(t, size, HEADLINE_WIDTH_IN * 72) > 1 for t in (title, sub or '')):
        size -= 2

    tf = _add_textbox(slide, HEADLINE_LEFT_IN, HEADLINE_TOP_IN, HEADLINE_WIDTH_IN, HEADLINE_HEIGHT_IN)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    _style(p.add_run(), size, True)
    p.runs[0].text = title
    if sub:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.LEFT
        r = p2.add_run()
        r.text = sub
        _style(r, size, False)

    if posture:
        tf = _add_textbox(slide, POSTURE_LEFT_IN, HEADLINE_TOP_IN, POSTURE_WIDTH_IN, POSTURE_HEIGHT_IN)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        r = p.add_run()
        r.text = posture
        _style(r, HEADLINE_FONT_SIZE_PT, False)


def para(text: str, color: RGBColor = COLOR_WHITE) -> Dict[str, Any]:
    return {'align': PP_ALIGN.CENTER, 'runs': [{'text': text, 'color': color, 'bold': True}]}


def add_body_slide(prs: Presentation, hdr: Dict[str, Any], paragraphs_data: List[Dict[str, Any]]) -> Any:
    slide = create_content_slide_base(prs)
    add_content_headline(slide, hdr)
    if paragraphs_data:
        add_content_body(slide, paragraphs_data)
    return slide


def add_content_body(slide: Any, paragraphs_data: List[Dict[str, Any]]):
    """Add body textbox (Arial Bold 70, centred, middle-anchored)."""
    tf = _add_textbox(slide, BODY_LEFT_IN, BODY_TOP_IN, BODY_WIDTH_IN, BODY_HEIGHT_IN)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    last = len(paragraphs_data) - 1

    for idx, p_data in enumerate(paragraphs_data):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = p_data.get('align', PP_ALIGN.CENTER)
        p.space_after = Pt(BODY_PARA_SPACE_PT if idx < last else 0)

        for r_data in p_data.get('runs', []):
            run = p.add_run()
            run.text = r_data['text']
            run.font.name = BODY_FONT_NAME
            run.font.size = Pt(r_data.get('font_size', BODY_FONT_SIZE_PT))
            run.font.bold = r_data.get('bold', True)
            run.font.color.rgb = r_data.get('color', COLOR_WHITE)


# --------------------------------------------------------------------------
# Content Section Renderers
# --------------------------------------------------------------------------

def render_prayer_section(prs: Presentation, section: Dict[str, Any], is_javanese: bool) -> int:
    """Prayers: gold invitation ("Marilah kita berdoa:" / "Imam:"), text, gold "U: Amin."."""
    hdr = section['hdr']
    paragraphs = section['paragraphs']
    if not paragraphs:
        return 0

    default_prompt = "Ayo padha munjuk:" if is_javanese else "Marilah kita berdoa:"
    prompt_text = default_prompt
    prayer_text = ""
    response_text = "U: Amin."

    for p in paragraphs:
        cleaned = clean_paragraph_text(p)
        if re.match(r'^(I\b|Imam\b)', cleaned, re.I):
            c = re.sub(r'^(I\b|Imam\b)\s*[:.\t-]?\s*', '', cleaned, flags=re.I).strip()
            if "marilah kita berdoa" in c.lower() or "ayo padha munjuk" in c.lower() or not c:
                prompt_text = re.sub(r'\s+:', ':', c) if c else default_prompt
            else:
                prompt_text = "Imam:"
                prayer_text = (prayer_text + " " + c).strip() if prayer_text else c
        elif re.match(r'^(U\b|Umat\b)\s*[:.\t-]?\s*Amin', cleaned, re.I):
            response_text = "U: Amin."
        else:
            prayer_text = (prayer_text + " " + cleaned).strip() if prayer_text else cleaned

    def build(chunk, i, n):
        paras = []
        if i == 0 and prompt_text:
            paras.append(para(prompt_text, COLOR_GOLD))
        paras.append(para(chunk))
        if i == n - 1 and response_text:
            paras.append(para(response_text, COLOR_GOLD))
        return paras

    slides = paginate(prayer_text, build)
    for paras in slides:
        add_body_slide(prs, hdr, paras)
    return len(slides)


def render_reading_section(prs: Presentation, section: Dict[str, Any], is_javanese: bool) -> int:
    """Readings: header "BACAAN I" + reference; text slides; then L:/I: (white) + U: (gold) slide."""
    paragraphs = section['paragraphs']
    sec_type = section['type']
    is_injil = (sec_type == 'Bacaan Injil')

    word = 'WAOSAN' if is_javanese else 'BACAAN'
    title = {'Bacaan I': f'{word} I', 'Bacaan II': f'{word} II', 'Bacaan Injil': f'{word} INJIL'}[sec_type]
    ref = extract_bible_ref(section['raw_headline'])

    body_paragraphs = []
    acclamation_l = ""
    acclamation_u = ""

    for p in paragraphs:
        cleaned = clean_paragraph_text(p)
        if not cleaned:
            continue

        if re.match(r'^(L\b|I\b|Lektor\b|Imam\b)?\s*[:.\t-]?\s*(Bacaan dari|Inilah Injil|Pethikan saking|Pethikan Injil)', cleaned, re.I):
            ref = ref or extract_bible_ref(cleaned)
            continue
        if re.match(r'^(U\b|Umat\b)?\s*[:.\t-]?\s*(Linuhurna Gusti|Terpujilah Kristus)', cleaned, re.I) and not body_paragraphs:
            continue

        if re.match(r'^(L\b|I\b|Lektor\b|Imam\b)?\s*[:.\t-]?\s*(Demikianlah Sabda|Makaten sabda|Rahayu wong)', cleaned, re.I):
            acclamation_l = cleaned
            continue
        if re.match(r'^(U\b|Umat\b)?\s*[:.\t-]?\s*(Syukur kepada Allah|Terpujilah Kristus|Sembah nuwun|Sabda Dalem Gusti iku)', cleaned, re.I):
            acclamation_u = cleaned
            continue

        body = strip_reader_prefix(cleaned)
        if body:
            body_paragraphs.append(body)

    if not acclamation_l:
        if is_javanese:
            acclamation_l = "I: Rahayu wong kang mirengake Sabda Dalem Gusti, lan ngugemi dhawuh-dhawuh Dalem." if is_injil else "L: Makaten sabda Dalem Gusti."
        else:
            acclamation_l = "I: Demikianlah Sabda Tuhan." if is_injil else "L: Demikianlah Sabda Tuhan."

    if not acclamation_u:
        if is_javanese:
            acclamation_u = "U: Sabda Dalem Gusti iku dalan, kasunyatan lan urip." if is_injil else "U: Sembah nuwun konjuk ing Gusti."
        else:
            acclamation_u = "U: Terpujilah Kristus." if is_injil else "U: Syukur kepada Allah."

    hdr = dict(section['hdr'], title=title, sub=ref or None)
    slides = paginate(" ".join(body_paragraphs), lambda c, i, n: [para(c)])
    for paras in slides:
        add_body_slide(prs, hdr, paras)

    add_body_slide(prs, hdr, [para(format_role_line(acclamation_l)),
                              para(format_role_line(acclamation_u), COLOR_GOLD)])
    return len(slides) + 1


def _split_refrain(paragraphs: List[str], verse_marker: str) -> Tuple[str, List[str]]:
    """Return (refrain text, verse paragraphs). Refrain = text on/after 'Reff' up to the verse marker."""
    refrain, verses, mode = [], [], None
    for p in paragraphs:
        if re.match(r'^Ref(f|ren)\b', p, re.I):
            mode = 'refrain'
            rest = re.sub(r'^Ref(f|ren)\b\s*[:.]?\s*', '', p, flags=re.I).strip()
            if rest:
                refrain.append(rest)
            continue
        if re.match(verse_marker, p, re.I):
            mode = 'verse'
            continue
        if mode == 'refrain':
            refrain.append(p)
        else:
            verses.append(p)
    return ' '.join(refrain).strip(), verses


def render_mazmur_section(prs: Presentation, section: Dict[str, Any]) -> int:
    """
    Psalm like the manual decks: REFREN, AYAT, REFREN, AYAT, ..., REFREN.
    The refrain is shown in gold when the doc contains its text; otherwise the
    REFREN slide is left empty for the sung refrain / notation image.
    """
    base = dict(section['hdr'], title=section['hdr']['title'].upper())
    refrain, verses = _split_refrain(section['paragraphs'], r'^(Mazmur\s*\(oleh|Ayat\b|Bait\b)')
    ref_hdr, ayat_hdr = dict(base, sub='REFREN'), dict(base, sub='AYAT')

    def add_refrain():
        add_body_slide(prs, ref_hdr, [para(refrain, COLOR_GOLD)] if refrain else [])

    count = 0
    add_refrain(); count += 1
    for v in verses:
        for paras in paginate(v, lambda c, i, n: [para(c)]):
            add_body_slide(prs, ayat_hdr, paras); count += 1
        add_refrain(); count += 1
    return count


def render_alleluya_section(prs: Presentation, section: Dict[str, Any], is_javanese: bool) -> int:
    """Gospel acclamation like the manual decks: 'Reff: Alleluya…' (gold) + 'Ayat:' + verse."""
    hdr = dict(section['hdr'], title=re.sub(r'\s*:.*$', '', section['hdr']['title']).upper())
    refrain, verses = _split_refrain(section['paragraphs'], r'^Ayat\b')
    refrain = refrain or "Alleluya, alleluya, alleluya"
    verse_text = ' '.join(verses)

    def build(chunk, i, n):
        paras = []
        if i == 0:
            paras.append({'align': PP_ALIGN.CENTER, 'runs': [
                {'text': 'Reff: ', 'color': COLOR_WHITE, 'bold': True},
                {'text': refrain, 'color': COLOR_GOLD, 'bold': True}]})
            paras.append(para('Ayat:'))
        paras.append(para(chunk))
        return paras

    slides = paginate(verse_text, build) or [build('', 0, 1)[:1]]
    for paras in slides:
        add_body_slide(prs, hdr, paras)
    return len(slides)


_DOA_UMAT_PROMPT_RE = re.compile(r'((?:L\s*:\s*)?(?:Marilah kita mohon|Kami mohon|Kawula nyuwun|Nyuwun)\s*[\.…\s]*)$', re.I)


def render_doa_umat_section(prs: Presentation, section: Dict[str, Any], is_javanese: bool) -> int:
    """
    Prayers of the Faithful: gold "Imam:" opening; per intention 2 slides
    (gold title + text | text + doc's prompt in white + gold response); closing + "U: Amin.".
    """
    hdr = section['hdr']
    paragraphs = section['paragraphs']
    slide_count = 0

    opening_text = ""
    closing_text = ""
    closing_response = "U: Amin."
    intentions = []
    cur_intention = None
    default_prompt = "Kawula nyuwun …" if is_javanese else "Marilah kita mohon …"
    last_prompt = None
    default_response = "U: Gusti, Sampeyan Dalem punika sumbering pengajeng-ajeng tuwin kawilujengan kawula." if is_javanese else "U: Tuhan, dengarkanlah umat-Mu."

    for p in paragraphs:
        cleaned = clean_paragraph_text(p)
        if not cleaned:
            continue

        if re.match(r'^(I\b|Imam\b)', cleaned, re.I):
            c = re.sub(r'^(I\b|Imam\b)\s*[:.\t-]?\s*', '', cleaned, flags=re.I).strip()
            if not intentions:
                opening_text = c
            else:
                closing_text = c
                cur_intention = None
        elif re.match(r'^(L\b|Lektor\b|\d+[\.\)]|[a-zA-Z][\.\)])?\s*[:.\t-]?\s*(Bagi|Untuk|Kangge|Kangg[eé]|Kagem|Kag[eê]m|Kagemipun|Kanggepun|Kangg[eé]ipun)\b', cleaned, re.I):
            c_title = re.sub(r'^(L\b|Lektor\b|\d+[\.\)]|[a-zA-Z][\.\)])\s*[:.\t-]?\s*', '', cleaned, flags=re.I).strip()
            cur_intention = {'title': c_title, 'body': '', 'response': default_response, 'prompt': None}
            intentions.append(cur_intention)
        elif re.match(r'^(U\b|Umat\b)', cleaned, re.I):
            c_resp = format_role_line(cleaned)
            if not c_resp.startswith("U:"):
                c_resp = "U: " + c_resp
            if cur_intention:
                cur_intention['response'] = c_resp
                default_response = c_resp
            elif closing_text:
                closing_response = c_resp
        else:
            if cur_intention:
                m = _DOA_UMAT_PROMPT_RE.search(cleaned)
                if m:
                    cur_intention['prompt'] = re.sub(r'\s+', ' ', m.group(1)).strip()
                    last_prompt = cur_intention['prompt']
                    cleaned = cleaned[:m.start()].strip()
                if cleaned:
                    cur_intention['body'] = (cur_intention['body'] + " " + cleaned).strip()
            elif not opening_text:
                opening_text = cleaned

    def emit(slides):
        nonlocal slide_count
        for paras in slides:
            add_body_slide(prs, hdr, paras)
            slide_count += 1

    emit(paginate(opening_text,
                  lambda c, i, n: ([para('Imam:', COLOR_GOLD)] if i == 0 else []) + [para(c)]))

    for it in intentions:
        prompt = it['prompt'] or last_prompt or default_prompt

        def build(chunk, i, n, it=it, prompt=prompt):
            paras = []
            if i == 0 and it['title']:
                paras.append(para(it['title'], COLOR_GOLD))
            if chunk:
                paras.append(para(chunk))
            if i == n - 1:
                paras += [para(prompt), para(it['response'], COLOR_GOLD)]
            return paras

        body = it['body'].strip()
        if body:
            emit(paginate(body, build, min_slides=2 if len(body.split()) > 1 else 1))
        else:
            emit([build('', 0, 1)])

    def build_close(c, i, n):
        paras = ([para('Imam:', COLOR_GOLD)] if i == 0 else []) + [para(c)]
        if i == n - 1:
            paras.append(para(closing_response, COLOR_GOLD))
        return paras

    emit(paginate(closing_text, build_close))
    return slide_count


# --------------------------------------------------------------------------
# Main Presentation Builder
# --------------------------------------------------------------------------

def convert_docx_to_pptx(input_path: str, output_path: str, base_dir: Optional[str] = None) -> int:
    """Convert input Catholic liturgy document to complete presentation deck."""
    if base_dir is None:
        base_dir = os.path.dirname(os.path.abspath(__file__))

    doc = read_docx(input_path)
    is_javanese = detect_is_javanese(doc)
    sunday_str, saturday_str, title_str, year_str = parse_dates_and_metadata(doc)
    flow = parse_document_flow(doc, is_javanese)

    if not flow:
        raise ValueError(f"No liturgical content could be parsed from '{input_path}'.")

    # Locate template and asset presentations
    cover_file = os.path.join(base_dir, "cover", "java.pptx" if is_javanese else "indo.pptx")
    ardas_file = os.path.join(base_dir, "rd", "ardas", "java.pptx" if is_javanese else "indo.pptx")
    template_file = os.path.join(base_dir, "template", "template.pptx")

    if not os.path.isfile(template_file):
        raise FileNotFoundError(f"Template presentation not found: {template_file}")

    tmpl_prs = Presentation(template_file)

    # 1. Initialize Presentation directly from master cover_file
    if os.path.isfile(cover_file):
        prs = Presentation(cover_file)
        # Update ONLY text in text frames (Title, Date, Year) - zero changes to shapes or image resolution
        for s in prs.slides:
            for sh in s.shapes:
                if sh.has_text_frame:
                    for p in sh.text_frame.paragraphs:
                        if re.search(r'Minggu,\s*\d+\s+[A-Za-z]+\s+\d{4}', p.text, re.I) and sunday_str:
                            if p.runs:
                                p.runs[0].text = sunday_str
                                for r in p.runs[1:]: r.text = ''
                        elif re.search(r'Sabtu,\s*\d+\s+[A-Za-z]+\s+\d{4}', p.text, re.I) and saturday_str:
                            if p.runs:
                                p.runs[0].text = saturday_str
                                for r in p.runs[1:]: r.text = ''
                        elif title_str and re.search(r'(HARI\s+MINGGU\s+BIASA|NGAHAD\s+LUMRAH|MINGGU\s+PRAPASKAH|MINGGU\s+ADVEN|MINGGU\s+PASKAH)\b', p.text, re.I):
                            if p.runs:
                                p.runs[0].text = title_str
                                for r in p.runs[1:]: r.text = ''
                        elif year_str and re.search(r'TAHUN\s+LITURGI\s+[ABC]', p.text, re.I):
                            if p.runs:
                                p.runs[0].text = year_str
                                for r in p.runs[1:]: r.text = ''
    else:
        prs = Presentation()
        prs.slide_width = Inches(SLIDE_WIDTH_IN)
        prs.slide_height = Inches(SLIDE_HEIGHT_IN)

    total_slides = len(prs.slides)

    # 2. Iterate through Document Flow
    for item in flow:
        itype = item['item_type']

        if itype == 'ARDAS':
            if os.path.isfile(ardas_file):
                ardas_prs = Presentation(ardas_file)
                for s in ardas_prs.slides:
                    new_slide = clone_slide_with_media(prs, s)
                    # Source slide without its own p:bg would inherit the cover master (white).
                    if s._element.find(f'{_P_NS}cSld/{_P_NS}bg') is None:
                        set_black_background(new_slide)
                    total_slides += 1

        elif itype == 'HEADING_ONLY':
            create_transition_slide(prs, tmpl_prs, item['transition_title'])
            total_slides += 1

        elif itype == 'CONTENT_SECTION':
            sec_type = item['sec_type']
            posture = POSTURE.get(sec_type, (None, None))[1 if is_javanese else 0]
            sec_dict = {
                'hdr': {'title': item['headline'], 'sub': None, 'posture': posture},
                'raw_headline': item['headline'],
                'type': sec_type,
                'paragraphs': item['paragraphs']
            }
            if sec_type in ('Doa Kolekta', 'Doa Atas Persembahan', 'Doa Sesudah Komuni'):
                total_slides += render_prayer_section(prs, sec_dict, is_javanese)
            elif sec_type in ('Bacaan I', 'Bacaan II', 'Bacaan Injil'):
                total_slides += render_reading_section(prs, sec_dict, is_javanese)
            elif sec_type == 'Mazmur Tanggapan':
                total_slides += render_mazmur_section(prs, sec_dict)
            elif sec_type == 'Bait Pengantar Injil':
                total_slides += render_alleluya_section(prs, sec_dict, is_javanese)
            elif sec_type == 'Doa Umat':
                # Manual decks open the section with a "DOA UMAT" / "SEMBAHYANGAN UMAT" card.
                create_transition_slide(prs, tmpl_prs, re.sub(r'[:.].*$', '', item['headline']).strip())
                total_slides += 1
                total_slides += render_doa_umat_section(prs, sec_dict, is_javanese)

    prs.save(output_path)
    return total_slides


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Convert Catholic Liturgical .doc/.docx documents into complete "
                    "PowerPoint presentations matching church projection standards."
    )
    parser.add_argument("input", help="Path to input .doc or .docx file")
    parser.add_argument("output", help="Path to output .pptx file")
    parser.add_argument("--dir", "-d", default=None, help="Base directory containing cover/, rd/, template/")

    args = parser.parse_args()

    try:
        count = convert_docx_to_pptx(args.input, args.output, args.dir)
        print("Conversion completed successfully.")
        print(f"Input: {args.input}")
        print(f"Output: {args.output}")
        print(f"Slides created: {count}")
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
