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
     - Solid dark background (#1A1424) like before.
     - Starts directly on content slides (NO extra transition slide before the section).
     - Top-left section headline.
     - Full-width vertically centered (middle-anchored) body box.
     - Balanced 2-3 line text distribution (~110-150 chars max per slide, not too full).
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
HEADLINE_TOP_IN = 0.40
HEADLINE_WIDTH_IN = 15.00
HEADLINE_HEIGHT_IN = 1.00
HEADLINE_FONT_NAME = "Arial"
HEADLINE_FONT_SIZE_PT = 40

BODY_LEFT_IN = 1.12
BODY_TOP_IN = 1.70
BODY_WIDTH_IN = 17.76
BODY_HEIGHT_IN = 8.40
BODY_FONT_NAME = "Arial"
BODY_FONT_SIZE_PT = 64

TRANSITION_FONT_SIZE_PT = 110
MAX_CHARS_PER_SLIDE = 150

COLOR_WHITE = RGBColor(255, 255, 255)
COLOR_GOLD = RGBColor(254, 186, 23)
COLOR_BG_DARK = RGBColor(26, 20, 36)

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

def split_text_balanced(text: str, max_chars: int = 150) -> List[str]:
    """Split text into balanced, natural chunks of 2-3 lines (~110-150 chars)."""
    text = re.sub(r'\s+', ' ', text).strip()
    if not text:
        return []
    if len(text) <= max_chars:
        return [text]

    num_chunks = max(2, (len(text) + max_chars - 1) // max_chars)
    target_len = len(text) / num_chunks

    words = text.split()
    chunks = []
    cur_words = []

    for word in words:
        cur_words.append(word)
        cur_text = ' '.join(cur_words)

        has_punct = word.endswith(('.', ',', ';', ':', '”', '"', '’', '!', '?'))
        reached_target = len(cur_text) >= (target_len * 0.85)
        exceeds_max = len(cur_text) >= max_chars

        if (exceeds_max or (reached_target and has_punct)) and len(chunks) < num_chunks - 1:
            chunks.append(cur_text)
            cur_words = []

    if cur_words:
        chunks.append(' '.join(cur_words))

    if len(chunks) > 1 and len(chunks[-1]) < 40:
        combined = chunks[-2] + ' ' + chunks[-1]
        c_words = combined.split()
        mid = len(c_words) // 2
        chunks[-2] = ' '.join(c_words[:mid])
        chunks[-1] = ' '.join(c_words[mid:])

    final_chunks = []
    for c in chunks:
        if len(c) > max_chars + 30:
            c_words = c.split()
            mid = len(c_words) // 2
            final_chunks.append(' '.join(c_words[:mid]))
            final_chunks.append(' '.join(c_words[mid:]))
        else:
            final_chunks.append(c)

    return final_chunks


def split_into_two_halves(text: str) -> List[str]:
    """Split text into two roughly equal halves for Doa Umat intentions."""
    text = re.sub(r'\s+', ' ', text).strip()
    if not text:
        return []
    words = text.split()
    if len(words) <= 1:
        return [text]

    target_mid = len(text) // 2
    best_split_idx = len(words) // 2
    best_diff = 999999

    cur_len = 0
    for i, word in enumerate(words[:-1]):
        cur_len += len(word) + (1 if i > 0 else 0)
        has_punct = word.endswith(('.', ',', ';', ':', '”', '"', '’', '!', '?'))
        diff = abs(cur_len - target_mid) - (30 if has_punct else 0)
        if diff < best_diff:
            best_diff = diff
            best_split_idx = i + 1

    part1 = ' '.join(words[:best_split_idx])
    part2 = ' '.join(words[best_split_idx:])
    return [part1, part2]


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
    re.compile(r'^(RITUS\s+P[EA]MBUKA|LITURGI\s+SABDA|LITURGI\s+EKARISTI|RITUS\s+PENUTUP)', re.I),
    re.compile(r'^(PAROKI\s+|BUNDA\s+PENASIHAT|Jl\.\s*Sanun|HARI\s+MINGGU|BOJANA\s+EKARISTI|Wates,)', re.I),
    re.compile(r'^PAGE\b', re.I),
]


def clean_paragraph_text(text: str) -> str:
    text = re.sub(r'[\t\r\f\v]+', ' ', text)
    text = re.sub(r' {2,}', ' ', text)
    return text.strip()


def clean_heading_for_transition(raw_text: str) -> str:
    """Format raw section headings into clean, uppercase transition slide titles."""
    t = clean_paragraph_text(raw_text)
    if re.match(r'^Tanda\s+Salib', t, re.I):
        return 'TANDA SALIB'
    if re.match(r'^(Tobat|Pamartobat)\b', t, re.I):
        return 'PAMARTOBAT' if 'pamartobat' in t.lower() else 'TOBAT'
    if re.match(r'^(Tuhan\s+Kasihanilah|Gusti\s+Nyuwun)\b', t, re.I):
        return 'GUSTI NYUWWUN KAWELASAN' if 'gusti' in t.lower() else 'TUHAN KASIHANILAH KAMI'
    if re.match(r'^(Kemuliaan|Minulya)\b', t, re.I):
        return 'MINULYA' if 'minulya' in t.lower() else 'KEMULIAAN'
    if re.match(r'^(Berkat-Pengutusan|Berkat\s+lan\s+Ayahan|Berkat)\b', t, re.I):
        return 'BERKAT LAN AYAHAN' if 'ayahan' in t.lower() else 'BERKAT DAN PENGUTUSAN'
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


def parse_document_flow(doc: Document) -> List[Dict[str, Any]]:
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
                'headline': raw.rstrip('.'),
                'paragraphs': []
            }
            flow.append(current_content_sec)
            continue

        # Check if Heading Only
        matched_heading = any(pat.match(raw) for pat in HEADING_ONLY_PATTERNS)
        if matched_heading:
            trans_title = clean_heading_for_transition(raw)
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
    Create a transition slide using template/template.pptx with background preserved
    and clean single-line centered title.
    """
    base_slide = tmpl_prs.slides[0]
    slide = clone_slide_with_media(prs, base_slide)

    title_upper = title_text.upper()
    if len(title_upper) > 20:
        font_sz = 95
    elif len(title_upper) > 12:
        font_sz = 110
    else:
        font_sz = 125

    for sh in slide.shapes:
        if sh.has_text_frame:
            tf = sh.text_frame
            tf.text = title_upper
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            if p.runs:
                p.runs[0].font.name = HEADLINE_FONT_NAME
                p.runs[0].font.size = Pt(font_sz)
                p.runs[0].font.bold = True
                p.runs[0].font.color.rgb = COLOR_WHITE
    return slide


def create_content_slide_base(prs: Presentation) -> Any:
    """
    Create a content slide with solid dark background like before (uncluttered, legible).
    """
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    slide = prs.slides.add_slide(blank_layout)
    for ph in list(slide.placeholders):
        sp = ph._element
        sp.getparent().remove(sp)

    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = COLOR_BG_DARK

    return slide


def add_content_headline(slide: Any, text: str):
    """Add standard top-left headline on content slides."""
    txBox = slide.shapes.add_textbox(
        Inches(HEADLINE_LEFT_IN),
        Inches(HEADLINE_TOP_IN),
        Inches(HEADLINE_WIDTH_IN),
        Inches(HEADLINE_HEIGHT_IN)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = text
    run.font.name = HEADLINE_FONT_NAME
    run.font.size = Pt(HEADLINE_FONT_SIZE_PT)
    run.font.bold = True
    run.font.color.rgb = COLOR_WHITE


def add_content_body(slide: Any, paragraphs_data: List[Dict[str, Any]]):
    """Add body textbox with middle vertical anchor and clean spacing."""
    txBox = slide.shapes.add_textbox(
        Inches(BODY_LEFT_IN),
        Inches(BODY_TOP_IN),
        Inches(BODY_WIDTH_IN),
        Inches(BODY_HEIGHT_IN)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

    total_text_len = sum(len(r.get('text', '')) for p in paragraphs_data for r in p.get('runs', []))
    num_paras = len(paragraphs_data)
    if total_text_len > 130 or num_paras >= 3:
        font_sz = 56
        space_after_pt = 8
    else:
        font_sz = BODY_FONT_SIZE_PT
        space_after_pt = 12

    for idx, p_data in enumerate(paragraphs_data):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = p_data.get('align', PP_ALIGN.CENTER)
        p.space_after = Pt(space_after_pt)

        for r_data in p_data.get('runs', []):
            run = p.add_run()
            run.text = r_data['text']
            run.font.name = BODY_FONT_NAME
            run.font.size = Pt(r_data.get('font_size', font_sz))
            run.font.bold = r_data.get('bold', True)
            run.font.color.rgb = r_data.get('color', COLOR_WHITE)


# --------------------------------------------------------------------------
# Content Section Renderers (NO Extra Transition Slide)
# --------------------------------------------------------------------------

def render_prayer_section(prs: Presentation, section: Dict[str, Any], is_javanese: bool) -> int:
    """Render Prayer sections directly on dark background without extra transition slide."""
    headline = section['headline']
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
                prompt_text = c if c else default_prompt
            else:
                prompt_text = "Imam:"
                prayer_text = (prayer_text + " " + c).strip() if prayer_text else c
        elif re.match(r'^(U\b|Umat\b)\s*[:.\t-]?\s*Amin', cleaned, re.I):
            response_text = "U: Amin."
        else:
            prayer_text = (prayer_text + " " + cleaned).strip() if prayer_text else cleaned

    chunks = split_text_balanced(prayer_text, max_chars=MAX_CHARS_PER_SLIDE)
    if not chunks:
        chunks = [prayer_text]

    slide_count = 0
    total_chunks = len(chunks)
    for i, chunk in enumerate(chunks):
        slide = create_content_slide_base(prs)
        add_content_headline(slide, headline)
        paras = []

        if i == 0 and prompt_text:
            paras.append({
                'align': PP_ALIGN.CENTER,
                'runs': [{'text': prompt_text, 'color': COLOR_GOLD, 'bold': True}]
            })

        paras.append({
            'align': PP_ALIGN.CENTER,
            'runs': [{'text': chunk, 'color': COLOR_WHITE, 'bold': True}]
        })

        if i == total_chunks - 1 and response_text:
            paras.append({
                'align': PP_ALIGN.CENTER,
                'runs': [{'text': response_text, 'color': COLOR_GOLD, 'bold': True}]
            })

        add_content_body(slide, paras)
        slide_count += 1

    return slide_count


def render_reading_section(prs: Presentation, section: Dict[str, Any], is_javanese: bool) -> int:
    """Render Reading sections directly on dark background without extra transition slide."""
    headline = section['headline']
    paragraphs = section['paragraphs']
    sec_type = section['type']
    is_injil = (sec_type == 'Bacaan Injil')

    slide_count = 0
    body_paragraphs = []
    acclamation_l = ""
    acclamation_u = ""

    for p in paragraphs:
        cleaned = clean_paragraph_text(p)
        if not cleaned:
            continue

        if re.match(r'^(L\b|I\b|Lektor\b|Imam\b)?\s*[:.\t-]?\s*(Bacaan dari|Inilah Injil|Pethikan saking|Pethikan Injil)', cleaned, re.I):
            continue
        if re.match(r'^(U\b|Umat\b)?\s*[:.\t-]?\s*(Linuhurna Gusti|Terpujilah Kristus)', cleaned, re.I) and not body_paragraphs:
            continue

        if re.match(r'^(L\b|I\b|Lektor\b|Imam\b)?\s*[:.\t-]?\s*(Demikianlah Sabda|Makaten sabda|Rahayu wong)', cleaned, re.I):
            acclamation_l = cleaned
            continue
        if re.match(r'^(U\b|Umat\b)?\s*[:.\t-]?\s*(Syukur kepada Allah|Terpujilah Kristus|Sembah nuwun|Sabda Dalem Gusti iku)', cleaned, re.I):
            acclamation_u = cleaned
            continue

        body_paragraphs.append(cleaned)

    if not acclamation_l:
        if is_javanese:
            acclamation_l = "I : Rahayu wong kang mirengake Sabda Dalem Gusti, lan ngugemi dhawuh-dhawuh Dalem." if is_injil else "L : Makaten sabda Dalem Gusti."
        else:
            acclamation_l = "I : Demikianlah Sabda Tuhan" if is_injil else "L : Demikianlah Sabda Tuhan."

    if not acclamation_u:
        if is_javanese:
            acclamation_u = "U : Sabda Dalem Gusti iku dalan, kasunyatan lan urip." if is_injil else "U : Sembah nuwun konjuk ing Gusti."
        else:
            acclamation_u = "U : Terpujilah Kristus" if is_injil else "U : Syukur kepada Allah."

    full_text = " ".join(body_paragraphs)
    chunks = split_text_balanced(full_text, max_chars=MAX_CHARS_PER_SLIDE)
    if not chunks and full_text:
        chunks = [full_text]

    for chunk in chunks:
        slide = create_content_slide_base(prs)
        add_content_headline(slide, headline)
        add_content_body(slide, [{
            'align': PP_ALIGN.CENTER,
            'runs': [{'text': chunk, 'color': COLOR_WHITE, 'bold': True}]
        }])
        slide_count += 1

    # Final Acclamation slide
    slide = create_content_slide_base(prs)
    add_content_headline(slide, headline)
    add_content_body(slide, [
        {
            'align': PP_ALIGN.CENTER,
            'runs': [{'text': acclamation_l, 'color': COLOR_WHITE, 'bold': True}]
        },
        {
            'align': PP_ALIGN.CENTER,
            'runs': [{'text': acclamation_u, 'color': COLOR_GOLD, 'bold': True}]
        }
    ])
    slide_count += 1

    return slide_count


def render_mazmur_section(prs: Presentation, section: Dict[str, Any]) -> int:
    """Render Responsorial Psalm directly on dark background."""
    headline = section['headline']
    paragraphs = section['paragraphs']
    slide_count = 0

    for p in paragraphs:
        if re.match(r'^(Reff|Mazmur\s*\(oleh|Bait|Ayat)\b', p, re.I):
            continue
        chunks = split_text_balanced(p, max_chars=160)
        for chunk in chunks:
            slide = create_content_slide_base(prs)
            add_content_headline(slide, headline)
            add_content_body(slide, [{
                'align': PP_ALIGN.CENTER,
                'runs': [{'text': chunk, 'color': COLOR_WHITE, 'bold': True}]
            }])
            slide_count += 1

    return slide_count


def render_alleluya_section(prs: Presentation, section: Dict[str, Any]) -> int:
    """Render Gospel Acclamation directly on dark background."""
    headline = section['headline']
    paragraphs = section['paragraphs']
    slide_count = 0

    verse_text = ""
    for p in paragraphs:
        if re.match(r'^(Reff|Ayat\s*\(oleh)\b', p, re.I):
            continue
        verse_text = (verse_text + " " + p).strip() if verse_text else p

    if verse_text:
        slide = create_content_slide_base(prs)
        add_content_headline(slide, headline)
        add_content_body(slide, [
            {
                'align': PP_ALIGN.CENTER,
                'runs': [{'text': "Ayat:", 'color': COLOR_GOLD, 'bold': True}]
            },
            {
                'align': PP_ALIGN.CENTER,
                'runs': [{'text': verse_text, 'color': COLOR_WHITE, 'bold': True}]
            }
        ])
        slide_count += 1

    return slide_count


def render_doa_umat_section(prs: Presentation, section: Dict[str, Any], is_javanese: bool) -> int:
    """Render Prayers of the Faithful directly on dark background with 2-slide intention standard."""
    headline = section['headline']
    paragraphs = section['paragraphs']
    slide_count = 0

    opening_text = ""
    closing_text = ""
    closing_response = "U: Amin."
    intentions = []
    cur_intention = None
    default_prompt = "Kawula nyuwun…" if is_javanese else "Marilah kita mohon…"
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
            cur_intention = {'title': c_title, 'body': '', 'response': default_response}
            intentions.append(cur_intention)
        elif re.match(r'^(U\b|Umat\b)', cleaned, re.I):
            c_resp = re.sub(r'^(U\b|Umat\b)\s*[:.\t-]?\s*', '', cleaned, flags=re.I).strip()
            if not c_resp.startswith("U:"):
                c_resp = "U: " + c_resp
            if cur_intention:
                cur_intention['response'] = c_resp
                default_response = c_resp
            elif closing_text:
                closing_response = c_resp
        else:
            if cur_intention:
                body_p = re.sub(r'(Marilah kita mohon|Kawula nyuwun|Nyuwun)\s*[\.…\s]*$', '', cleaned, flags=re.I).strip()
                cur_intention['body'] = (cur_intention['body'] + " " + body_p).strip() if cur_intention['body'] else body_p
            elif not opening_text:
                opening_text = cleaned

    # Opening Slides
    if opening_text:
        open_chunks = split_text_balanced(opening_text, max_chars=130)
        for i, chunk in enumerate(open_chunks):
            slide = create_content_slide_base(prs)
            add_content_headline(slide, headline)
            paras = []
            if i == 0:
                paras.append({
                    'align': PP_ALIGN.CENTER,
                    'runs': [{'text': 'Imam:', 'color': COLOR_GOLD, 'bold': True}]
                })
            paras.append({
                'align': PP_ALIGN.CENTER,
                'runs': [{'text': chunk, 'color': COLOR_WHITE, 'bold': True}]
            })
            add_content_body(slide, paras)
            slide_count += 1

    # Intentions (2-slide standard)
    for it in intentions:
        body = it['body'].strip()
        halves = split_into_two_halves(body)
        if len(halves) < 2 or not halves[1]:
            halves = [body, ""]

        # Slide 1: Title + Part 1
        slide1 = create_content_slide_base(prs)
        add_content_headline(slide1, headline)
        paras1 = []
        if it['title']:
            paras1.append({
                'align': PP_ALIGN.CENTER,
                'runs': [{'text': it['title'], 'color': COLOR_GOLD, 'bold': True}]
            })
        if halves[0]:
            paras1.append({
                'align': PP_ALIGN.CENTER,
                'runs': [{'text': halves[0], 'color': COLOR_WHITE, 'bold': True}]
            })
        add_content_body(slide1, paras1)
        slide_count += 1

        # Slide 2: Part 2 + Prompt + Response
        slide2 = create_content_slide_base(prs)
        add_content_headline(slide2, headline)
        paras2 = []
        if halves[1]:
            paras2.append({
                'align': PP_ALIGN.CENTER,
                'runs': [{'text': halves[1], 'color': COLOR_WHITE, 'bold': True}]
            })
        paras2.append({
            'align': PP_ALIGN.CENTER,
            'runs': [{'text': default_prompt, 'color': COLOR_GOLD, 'bold': True}]
        })
        paras2.append({
            'align': PP_ALIGN.CENTER,
            'runs': [{'text': it['response'], 'color': COLOR_GOLD, 'bold': True}]
        })
        add_content_body(slide2, paras2)
        slide_count += 1

    # Closing Slides
    if closing_text:
        close_chunks = split_text_balanced(closing_text, max_chars=130)
        for i, chunk in enumerate(close_chunks):
            slide = create_content_slide_base(prs)
            add_content_headline(slide, headline)
            paras = []
            if i == 0:
                paras.append({
                    'align': PP_ALIGN.CENTER,
                    'runs': [{'text': 'Imam:', 'color': COLOR_GOLD, 'bold': True}]
                })
            paras.append({
                'align': PP_ALIGN.CENTER,
                'runs': [{'text': chunk, 'color': COLOR_WHITE, 'bold': True}]
            })
            if i == len(close_chunks) - 1:
                paras.append({
                    'align': PP_ALIGN.CENTER,
                    'runs': [{'text': closing_response, 'color': COLOR_GOLD, 'bold': True}]
                })
            add_content_body(slide, paras)
            slide_count += 1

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
    flow = parse_document_flow(doc)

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
                    clone_slide_with_media(prs, s)
                    total_slides += 1

        elif itype == 'HEADING_ONLY':
            create_transition_slide(prs, tmpl_prs, item['transition_title'])
            total_slides += 1

        elif itype == 'CONTENT_SECTION':
            sec_type = item['sec_type']
            sec_dict = {
                'headline': item['headline'],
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
                total_slides += render_alleluya_section(prs, sec_dict)
            elif sec_type == 'Doa Umat':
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
