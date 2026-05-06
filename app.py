"""
╔══════════════════════════════════════════════════════════════╗
║   SKY Academy AI — Professional Document Generator v3       ║
║   Powered by PageGrid API (https://pagegrid.in)             ║
║   v3: Chunked large-doc (30+ pages) + 500/503 retry logic   ║
╚══════════════════════════════════════════════════════════════╝

pip install streamlit anthropic python-docx reportlab
            requests beautifulsoup4 matplotlib Pillow

streamlit run app.py
"""

import streamlit as st
import json, os, re, traceback, time
import requests
from bs4 import BeautifulSoup
from datetime import datetime
from pathlib import Path
from typing import List, Dict, Optional, Tuple, Any
from io import BytesIO
import copy

import anthropic

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    HRFlowable, Image as RLImage, KeepTogether, PageBreak,
)
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

from docx import Document as DocxDoc
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ══════════════════════════════════════════════════════════════
# CONFIGURATION
# ══════════════════════════════════════════════════════════════
PAGEGRID_API_KEY  = "apikey"
PAGEGRID_BASE_URL = "https://api.pagegrid.in"
OUTPUT_FOLDER     = "SKYDocs"
CHUNK_SIZE        = 5    # pages per AI call for large documents
MAX_RETRIES       = 4    # retry attempts on 500/503/529/network errors

AVAILABLE_MODELS = {
    "claude-sonnet-4-6": "⚡ Sonnet 4.6 — Fast & Smart",
    "claude-opus-4-6":   "🧠 Opus 4.6  — Most Intelligent",
    "claude-haiku-4-5":  "💨 Haiku 4.5 — Fastest",
}
DEFAULT_MODEL = "claude-sonnet-4-6"

DOC_STYLES  = ["Current Affairs", "Concept Notes", "Quick Revision", "Mind Map Notes", "Textbook Style"]
MEDIUMS     = ["English", "Telugu"]

# ══════════════════════════════════════════════════════════════
# REPORTLAB COLOR PALETTE
# ══════════════════════════════════════════════════════════════
C_NAVY     = colors.HexColor("#1a1a2e")
C_DBLUE    = colors.HexColor("#16213e")
C_BLUE     = colors.HexColor("#1a73e8")
C_GREEN    = colors.HexColor("#0da271")
C_ORANGE   = colors.HexColor("#f59e0b")
C_LT_BLUE  = colors.HexColor("#e8f4fd")
C_LT_GREEN = colors.HexColor("#f0fdf4")
C_LT_YEL   = colors.HexColor("#fffbeb")
C_BORDER   = colors.HexColor("#e2e8f0")
C_TBL_EVEN = colors.HexColor("#f0f4ff")
C_TBL_HDR  = colors.HexColor("#1a1a2e")
C_DARK     = colors.HexColor("#1a1a2e")
C_MID      = colors.HexColor("#374151")
C_GRAY     = colors.HexColor("#94a3b8")
C_RED_BG   = colors.HexColor("#fff5f5")
C_RED_BDR  = colors.HexColor("#e53e3e")
C_PURP_BG  = colors.HexColor("#f5f0ff")
C_PURP_BDR = colors.HexColor("#6b21a8")
C_ORA_BG   = colors.HexColor("#fffaf0")
C_ORA_BDR  = colors.HexColor("#dd6b20")
C_GOLD_BG  = colors.HexColor("#fffff0")
C_GOLD_BDR = colors.HexColor("#b7791f")

# ══════════════════════════════════════════════════════════════
# SYSTEM PROMPT BUILDER
# ══════════════════════════════════════════════════════════════
def build_system_prompt(medium: str, pages: int, style: str, special: str) -> str:
    lang = ""
    if medium == "Telugu":
        lang = """
⚠ CRITICAL LANGUAGE RULE:
Generate ALL body text, headings, bullet points, table cells, and explanations in
Telugu script (తెలుగు). Follow Andhra Pradesh SCERT textbook style Telugu.
Only keep proper nouns, numbers, and widely-known acronyms in English.
"""
    spec = ""
    if special.strip():
        spec = f"""
╔══════════════════════════════════════════════╗
║  SPECIAL INSTRUCTIONS  (HIGHEST PRIORITY)   ║
╚══════════════════════════════════════════════╝
{special.strip()}
These override ALL other instructions. Follow them without exception.
"""
    style_map = {
        "Current Affairs":  "Format as current-affairs notes: dates, events, persons, places, static GK.",
        "Concept Notes":    "Format as concept notes: definition → explanation → examples → applications → comparisons.",
        "Quick Revision":   "Format as compact quick-revision: only key facts, numbers, names — no filler.",
        "Mind Map Notes":   "Format as mind-map style: main concept → sub-branches → leaf facts.",
        "Textbook Style":   "Format like a school textbook chapter: intro → detailed body → summary → exercises.",
    }

    if pages == 1:
        density = (
            "ULTRA STRICT: Exactly 1 page object. Maximum 4 elements total. "
            "NO charts. Keep ALL text extremely short and concise. "
            "The entire content MUST fit in one physical PDF page."
        )
    elif pages == 2:
        density = f"Exactly {pages} page objects. Max 5 elements per page. At most 1 chart total."
    elif pages <= 5:
        density = f"Exactly {pages} page objects. 5–7 elements per page."
    else:
        density = f"Exactly {pages} page objects. 6–8 elements per page."

    return f"""You are an expert study-material author for SKY Academy (Andhra Pradesh competitive exams).
{spec}
{lang}
DOCUMENT STYLE: {style_map.get(style, style_map['Current Affairs'])}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
⚠️  MANDATORY PAGE COUNT RULE (NEVER BREAK):
Generate EXACTLY {pages} page object(s) inside the "pages" array.
Not {pages+1}. Not {pages+2}. EXACTLY {pages}.
{density}
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

OUTPUT: Return ONE valid JSON object — nothing before or after it.

JSON SCHEMA (follow exactly):
{{
  "title": "string",
  "subtitle": "string",
  "intro": "One italic sentence describing the document.",
  "pages": [
    {{
      "page_num": 1,
      "topic_name": "string",
      "overview": "One short line summarising what this section covers",
      "elements": [ ...elements... ]
    }}
  ]
}}

ELEMENT TYPES (use all relevant ones):

1. why_matters
   {{"type":"why_matters","text":"..."}}

2. key_info_row  (2–4 items)
   {{"type":"key_info_row","items":[{{"icon":"📅","label":"Date","value":"..."}}]}}

3. paragraph
   {{"type":"paragraph","text":"..."}}

4. table  (ALWAYS include when data fits)
   {{"type":"table","title":"...","headers":["C1","C2","C3"],"rows":[["r1c1","r1c2","r1c3"]]}}

5. bullets
   {{"type":"bullets","title":"Key Points","items":["...","..."]}}

6. numbered_list
   {{"type":"numbered_list","title":"Steps","items":["..."]}}

7. two_column_bullets
   {{"type":"two_column_bullets","title":"...","left_title":"A","right_title":"B",
     "left_items":["..."],"right_items":["..."]}}

8. infobox_static_gk  (end EVERY page with this)
   {{"type":"infobox_static_gk","items":["✓ fact1","✓ fact2","✓ fact3"]}}

9. highlight_box
   {{"type":"highlight_box","title":"Important","text":"..."}}

10. bar_chart  (skip for 1-2 page docs; include for 3+ pages when data supports it)
    {{"type":"bar_chart","title":"...","labels":["A","B","C"],"values":[10,20,30],"xlabel":"","ylabel":""}}

11. pie_chart
    {{"type":"pie_chart","title":"...","labels":["X","Y","Z"],"values":[40,35,25]}}

12. most_important  ← THE single most critical exam-weightage fact on this page
    {{"type":"most_important","text":"..."}}

13. pyq_point  ← Content directly linked to previous year exam questions
    {{"type":"pyq_point","text":"..."}}

14. imp_point  ← Important secondary fact worth remembering
    {{"type":"imp_point","text":"..."}}

15. star_section  ← A standout starred formula, rule, or key concept
    {{"type":"star_section","title":"...","text":"..."}}

RULES:
• Generate EXACTLY {pages} page object(s) — this is the top priority rule.
• {density}
• Every page must end with infobox_static_gk.
• Include at least one of: most_important, pyq_point, imp_point, or star_section per page.
• Include table wherever data fits in a tabular format.
• Be specific: real dates, numbers, names.
• Do NOT include any month name, year, or date in the title, subtitle, or intro fields.
• Return ONLY the JSON — no markdown fences, no extra prose.
"""

# ══════════════════════════════════════════════════════════════
# URL SCRAPER
# ══════════════════════════════════════════════════════════════
def scrape_url(url: str) -> str:
    try:
        r = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=12)
        r.raise_for_status()
        soup = BeautifulSoup(r.content, "html.parser")
        for tag in soup(["script","style","nav","footer","header","aside","form"]):
            tag.decompose()
        text = soup.get_text("\n", strip=True)
        text = re.sub(r"\n{3,}", "\n\n", text)
        return text[:10000]
    except Exception as e:
        return f"[URL scrape error: {e}]"

# ══════════════════════════════════════════════════════════════
# AI CALL  ─ with exponential-backoff retry on 500/503/529
# ══════════════════════════════════════════════════════════════
def call_ai(
    user_prompt: str,
    system: str,
    model: str,
    api_key: str,
) -> Tuple[Optional[dict], str]:
    """
    Calls the PageGrid / Anthropic API.
    Retries up to MAX_RETRIES times on transient errors (500, 503, 529,
    rate-limits, network issues) with exponential back-off.
    """
    if not api_key or "your-key" in api_key:
        return None, "❌ Add your PageGrid API key in the sidebar."

    last_error = ""

    for attempt in range(MAX_RETRIES):
        try:
            client = anthropic.Anthropic(api_key=api_key, base_url=PAGEGRID_BASE_URL)
            resp = client.messages.create(
                model=model,
                max_tokens=8192,
                system=system,
                messages=[{"role": "user", "content": user_prompt}],
            )
            raw = resp.content[0].text if resp.content else ""
            raw = re.sub(r"^```[a-z]*\n?", "", raw.strip())
            raw = re.sub(r"\n?```$",        "", raw.strip())
            m = re.search(r"\{.*\}", raw, re.DOTALL)
            if not m:
                last_error = f"No JSON found in response:\n{raw[:600]}"
                if attempt < MAX_RETRIES - 1:
                    time.sleep(3)
                    continue
                return None, last_error
            data = json.loads(m.group())
            return data, ""

        except json.JSONDecodeError as e:
            last_error = f"JSON parse error: {e}"
            if attempt < MAX_RETRIES - 1:
                time.sleep(3)
                continue
            return None, last_error

        except anthropic.AuthenticationError:
            return None, "❌ 401 — Invalid API key"

        except anthropic.BadRequestError as e:
            return None, f"❌ 400 — Bad Request: {e}"

        except anthropic.PermissionDeniedError:
            return None, "❌ 403 — Permission denied for this model"

        except anthropic.RateLimitError:
            wait = (2 ** attempt) * 6   # 6 s, 12 s, 24 s, 48 s
            if attempt < MAX_RETRIES - 1:
                time.sleep(wait)
                last_error = f"⏳ Rate-limited, retrying in {wait}s… (attempt {attempt+2}/{MAX_RETRIES})"
                continue
            return None, "❌ 429 — Rate limited. Please wait a moment and try again."

        except anthropic.APIStatusError as e:
            # Retry on transient server errors
            if e.status_code in (500, 503, 529) and attempt < MAX_RETRIES - 1:
                wait = (2 ** attempt) * 5   # 5 s, 10 s, 20 s, 40 s
                time.sleep(wait)
                last_error = (
                    f"⚠️ Server error {e.status_code}, "
                    f"retrying in {wait}s… (attempt {attempt+2}/{MAX_RETRIES})"
                )
                continue
            if e.status_code == 402:
                return None, "❌ 402 — Insufficient credits. Top up at pagegrid.in/dashboard"
            return None, f"❌ HTTP {e.status_code} — {e}"

        except (requests.exceptions.ConnectionError,
                requests.exceptions.Timeout,
                Exception) as e:
            last_error = f"❌ Network/unknown error: {e}"
            if attempt < MAX_RETRIES - 1:
                wait = (2 ** attempt) * 4
                time.sleep(wait)
                continue
            return None, last_error

    return None, last_error or "❌ All retry attempts failed."

# ══════════════════════════════════════════════════════════════
# CHUNK USER-PROMPT BUILDER  (for large documents)
# ══════════════════════════════════════════════════════════════
def build_chunk_user_prompt(
    topic: str,
    ref_text: str,
    total_pages: int,
    chunk_idx: int,
    n_chunks: int,
    chunk_sz: int,
    page_from: int,
    page_to: int,
    medium: str,
    style: str,
) -> str:
    parts = []

    if chunk_idx == 0:
        parts.append(
            f"Generate sections {page_from}–{page_to} of a {total_pages}-section study document. "
            f"This is PART {chunk_idx + 1} of {n_chunks}. "
            f"Include the document title, subtitle, and intro fields."
        )
    else:
        parts.append(
            f"Continue the {total_pages}-section document on the topic below. "
            f"Generate sections {page_from}–{page_to} — PART {chunk_idx + 1} of {n_chunks}. "
            f"You may use generic title/subtitle/intro (they will be replaced). "
            f"Do NOT repeat content already covered in sections 1–{page_from - 1}. "
            f"Cover FRESH sub-topics / aspects relevant to sections {page_from}–{page_to}."
        )

    parts.append(f"TOPIC / TITLE: {topic}")

    # Distribute reference text across chunks so each chunk gets relevant content
    if ref_text.strip():
        chunk_ref_len = max(2000, len(ref_text) // n_chunks)
        ref_start = chunk_idx * chunk_ref_len
        ref_slice = ref_text[ref_start: ref_start + 6000]
        if not ref_slice.strip():
            # Fallback: give last chunk the tail of the text
            ref_slice = ref_text[-6000:]
        parts.append(f"\nREFERENCE MATERIAL (extract key info):\n{ref_slice}")

    parts.append(f"\nMEDIUM: {medium}")
    parts.append(f"STYLE: {style}")
    parts.append(
        f"SECTIONS REQUIRED: {chunk_sz}  "
        f"← Generate EXACTLY {chunk_sz} page object(s) (pages {page_from}–{page_to})."
    )
    return "\n".join(parts)


# ══════════════════════════════════════════════════════════════
# STANDARD USER-PROMPT BUILDER  (small docs, ≤ CHUNK_SIZE)
# ══════════════════════════════════════════════════════════════
def build_user_prompt(topic: str, ref_text: str, pages: int, medium: str, style: str) -> str:
    parts = [f"Generate a {pages}-section study document."]
    parts.append(f"TOPIC / TITLE: {topic}")
    if ref_text.strip():
        parts.append(f"\nREFERENCE MATERIAL (extract key info):\n{ref_text[:6000]}")
    parts.append(f"\nMEDIUM: {medium}")
    parts.append(f"STYLE: {style}")
    parts.append(f"SECTIONS REQUIRED: {pages}  ← Generate EXACTLY {pages} page object(s).")
    return "\n".join(parts)

# ══════════════════════════════════════════════════════════════
# CHART GENERATORS
# ══════════════════════════════════════════════════════════════
_PALETTE = ["#1a73e8","#0da271","#f59e0b","#e74c3c","#9b59b6","#1abc9c","#e67e22","#3498db"]

def _bar_chart(title: str, labels: list, values: list, xlabel="", ylabel="") -> BytesIO:
    fig, ax = plt.subplots(figsize=(7, 3.2), dpi=130)
    clrs = [_PALETTE[i % len(_PALETTE)] for i in range(len(labels))]
    bars = ax.bar(labels, values, color=clrs, edgecolor="white", linewidth=0.8)
    for b, v in zip(bars, values):
        ax.text(b.get_x()+b.get_width()/2, b.get_height()+max(values)*0.01,
                str(v), ha="center", va="bottom", fontsize=8, fontweight="bold", color="#333")
    ax.set_title(title, fontsize=11, fontweight="bold", color="#1a1a2e", pad=8)
    ax.set_xlabel(xlabel, fontsize=8); ax.set_ylabel(ylabel, fontsize=8)
    ax.set_facecolor("#f8f9fa"); fig.patch.set_facecolor("#ffffff")
    for sp in ["top","right"]: ax.spines[sp].set_visible(False)
    ax.spines["left"].set_color("#e2e8f0"); ax.spines["bottom"].set_color("#e2e8f0")
    ax.tick_params(labelsize=7); ax.grid(axis="y", alpha=0.3, linestyle="--")
    if len(labels) > 5: plt.xticks(rotation=30, ha="right")
    plt.tight_layout()
    buf = BytesIO(); plt.savefig(buf, format="png", bbox_inches="tight"); plt.close(); buf.seek(0)
    return buf

def _pie_chart(title: str, labels: list, values: list) -> BytesIO:
    fig, ax = plt.subplots(figsize=(6, 3.2), dpi=130)
    clrs = [_PALETTE[i % len(_PALETTE)] for i in range(len(labels))]
    wedges, texts, autotexts = ax.pie(
        values, labels=labels, colors=clrs, autopct="%1.1f%%",
        startangle=90, pctdistance=0.78,
        wedgeprops={"edgecolor":"white","linewidth":1.5}
    )
    for t in texts: t.set_fontsize(7.5)
    for a in autotexts: a.set_fontsize(7); a.set_color("white"); a.set_fontweight("bold")
    ax.set_title(title, fontsize=11, fontweight="bold", color="#1a1a2e", pad=10)
    plt.tight_layout()
    buf = BytesIO(); plt.savefig(buf, format="png", bbox_inches="tight"); plt.close(); buf.seek(0)
    return buf

# ══════════════════════════════════════════════════════════════
# PDF GENERATOR
# ══════════════════════════════════════════════════════════════
def _page_cb(canvas, doc):
    W, H = A4
    canvas.saveState()
    canvas.setFont("Helvetica-Bold", 62)
    canvas.setFillColor(colors.Color(0.75, 0.75, 0.75, alpha=0.07))
    canvas.translate(W / 2, H / 2)
    canvas.rotate(45)
    canvas.drawCentredString(0, 0, "SKY ACADEMY")
    canvas.restoreState()
    canvas.saveState()
    canvas.setFont("Helvetica", 7.5)
    canvas.setFillColor(colors.HexColor("#94a3b8"))
    canvas.drawCentredString(W / 2, 1.3 * cm, f"Page {canvas.getPageNumber()}")
    canvas.restoreState()


def generate_pdf(doc_data: dict) -> bytes:
    buf = BytesIO()
    W, H = A4
    MARGIN = 1.8 * cm
    CW = W - 2 * MARGIN

    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        leftMargin=MARGIN, rightMargin=MARGIN,
        topMargin=1.8 * cm, bottomMargin=2 * cm,
    )

    S = getSampleStyleSheet()

    def ps(name, parent=None, **kw):
        resolved_parent = parent if parent is not None else S["Normal"]
        return ParagraphStyle(name, parent=resolved_parent, **kw)

    s_brand    = ps("BRD", fontSize=26, fontName="Helvetica-Bold",
                    textColor=colors.white, alignment=TA_CENTER, leading=34)
    s_title    = ps("DT",  fontSize=18, fontName="Helvetica-Bold",
                    textColor=colors.white, alignment=TA_CENTER, leading=24)
    s_sub      = ps("DS",  fontSize=11, fontName="Helvetica",
                    textColor=colors.HexColor("#b0c4de"), alignment=TA_CENTER)
    s_intro    = ps("IN",  fontSize=9.5, fontName="Helvetica-Oblique",
                    textColor=colors.HexColor("#555"), alignment=TA_CENTER, leading=15)
    s_topic_hd = ps("TH",  fontSize=13, fontName="Helvetica-Bold",
                    textColor=colors.white, leading=18)
    s_why      = ps("WM",  fontSize=9.5, fontName="Helvetica-Oblique",
                    textColor=colors.HexColor("#744210"), leading=14)
    s_body     = ps("BD",  fontSize=10,  fontName="Helvetica",
                    textColor=C_MID, leading=15, leftIndent=10, spaceAfter=3)
    s_bullet   = ps("BL",  fontSize=9.5, fontName="Helvetica",
                    textColor=C_DARK, leading=14, leftIndent=14, spaceAfter=2)
    s_tbl_hdr  = ps("TBH", fontSize=8.5, fontName="Helvetica-Bold",
                    textColor=colors.white, alignment=TA_CENTER, leading=12)
    s_tbl_cell = ps("TBC", fontSize=8.5, fontName="Helvetica",
                    textColor=C_DARK, alignment=TA_CENTER, leading=12)
    s_tbl_title= ps("TBT", fontSize=10,  fontName="Helvetica-Bold",
                    textColor=C_DARK, alignment=TA_CENTER, spaceAfter=4)
    s_sec_hdr  = ps("SH",  fontSize=10.5, fontName="Helvetica-Bold",
                    textColor=C_DARK, spaceBefore=6, spaceAfter=3)
    s_gk       = ps("GK",  fontSize=9,   fontName="Helvetica",
                    textColor=colors.HexColor("#065f46"), leading=14, leftIndent=8, spaceAfter=2)
    s_gk_title = ps("GKT", fontSize=10,  fontName="Helvetica-Bold",
                    textColor=colors.HexColor("#065f46"), spaceAfter=4)
    s_hl       = ps("HL",  fontSize=9.5, fontName="Helvetica",
                    textColor=C_DARK, leading=14, leftIndent=8)
    s_ki       = ps("KI",  fontSize=9,   fontName="Helvetica-Bold",
                    textColor=C_DARK, leading=13)
    s_footer   = ps("FT",  fontSize=7.5, fontName="Helvetica",
                    textColor=C_GRAY, alignment=TA_CENTER, leading=11)
    s_idx_hdr  = ps("IXH", fontSize=10.5, fontName="Helvetica-Bold",
                    textColor=C_BLUE, spaceAfter=0)
    s_idx_num  = ps("IXN", fontSize=11,  fontName="Helvetica-Bold",
                    textColor=C_BLUE, alignment=TA_CENTER, leading=14)
    s_idx_top  = ps("IXT", fontSize=9,   fontName="Helvetica-Bold",
                    textColor=C_DARK, leading=13)
    s_idx_ov   = ps("IXO", fontSize=8.5, fontName="Helvetica",
                    textColor=C_MID, leading=12)
    s_mimp     = ps("MIMP", fontSize=9.5, fontName="Helvetica-Bold",
                    textColor=colors.HexColor("#c53030"), leading=14, leftIndent=8)
    s_pyq      = ps("PYQ",  fontSize=9.5, fontName="Helvetica",
                    textColor=colors.HexColor("#6b21a8"), leading=14, leftIndent=8)
    s_impp     = ps("IMPP", fontSize=9.5, fontName="Helvetica",
                    textColor=colors.HexColor("#dd6b20"), leading=14, leftIndent=8)
    s_star     = ps("STAR", fontSize=9.5, fontName="Helvetica",
                    textColor=colors.HexColor("#92400e"), leading=14, leftIndent=8)

    def tbl(data, col_widths, style_cmds):
        t = Table(data, colWidths=col_widths, repeatRows=1)
        t.setStyle(TableStyle(style_cmds))
        return t

    story = []

    title     = doc_data.get("title", "SKY Academy Notes")
    subtitle  = doc_data.get("subtitle", "Complete Study Guide")
    intro_txt = doc_data.get("intro", "")
    pages     = doc_data.get("pages", [])

    # ── SKY ACADEMY Brand Strip ───────────────────────────────
    sky_brand = tbl(
        [[Paragraph("<b>SKY ACADEMY</b>", s_brand)]],
        [CW],
        [("BACKGROUND", (0,0), (-1,-1), C_BLUE),
         ("ALIGN",      (0,0), (-1,-1), "CENTER"),
         ("TOPPADDING", (0,0), (-1,-1), 12),
         ("BOTTOMPADDING",(0,0),(-1,-1), 10),
         ("LEFTPADDING", (0,0), (-1,-1), 14),
         ("RIGHTPADDING",(0,0), (-1,-1), 14),
         ("LINEBELOW",  (0,0), (-1,-1), 2.5, colors.HexColor("#1557c0"))]
    )
    story.append(sky_brand)

    # ── Title & Subtitle ──────────────────────────────────────
    t1 = tbl(
        [[Paragraph(title, s_title)]],
        [CW],
        [("BACKGROUND",    (0,0), (-1,-1), C_NAVY),
         ("ALIGN",         (0,0), (-1,-1), "CENTER"),
         ("TOPPADDING",    (0,0), (-1,-1), 14),
         ("BOTTOMPADDING", (0,0), (-1,-1), 8),
         ("LEFTPADDING",   (0,0), (-1,-1), 14),
         ("RIGHTPADDING",  (0,0), (-1,-1), 14)]
    )
    t2 = tbl(
        [[Paragraph(subtitle, s_sub)]],
        [CW],
        [("BACKGROUND",    (0,0), (-1,-1), C_DBLUE),
         ("TOPPADDING",    (0,0), (-1,-1), 6),
         ("BOTTOMPADDING", (0,0), (-1,-1), 6)]
    )
    story += [t1, t2, Spacer(1, 8)]

    if intro_txt:
        story.append(Paragraph(f"<i>{intro_txt}</i>", s_intro))

    story += [Spacer(1, 8), HRFlowable(width=CW, thickness=1, color=C_BORDER), Spacer(1, 8)]

    # ── Index / Contents ──────────────────────────────────────
    if pages:
        idx_header = tbl(
            [[Paragraph("<b>📋  What's Inside This Document</b>", s_idx_hdr)]],
            [CW],
            [("BACKGROUND",    (0,0), (-1,-1), C_LT_BLUE),
             ("BOX",           (0,0), (-1,-1), 0.8, C_BLUE),
             ("TOPPADDING",    (0,0), (-1,-1), 8),
             ("BOTTOMPADDING", (0,0), (-1,-1), 8),
             ("LEFTPADDING",   (0,0), (-1,-1), 12)]
        )
        story.append(idx_header)

        for pi, page in enumerate(pages):
            row_bg = C_TBL_EVEN if pi % 2 == 0 else colors.white
            overview = page.get("overview", "")
            idx_row = tbl(
                [[
                    Paragraph(f"<b>{pi + 1}</b>", s_idx_num),
                    Paragraph(f"<b>{page.get('topic_name', '')}</b>", s_idx_top),
                    Paragraph(overview, s_idx_ov),
                ]],
                [0.7 * cm, CW * 0.38, CW - 0.7 * cm - CW * 0.38],
                [("BACKGROUND",    (0,0), (-1,-1), row_bg),
                 ("TOPPADDING",    (0,0), (-1,-1), 5),
                 ("BOTTOMPADDING", (0,0), (-1,-1), 5),
                 ("LEFTPADDING",   (0,0), (-1,-1), 8),
                 ("RIGHTPADDING",  (0,0), (-1,-1), 8),
                 ("VALIGN",        (0,0), (-1,-1), "MIDDLE"),
                 ("LINEBELOW",     (0,0), (-1,-1), 0.3, C_BORDER)]
            )
            story.append(idx_row)

        story += [Spacer(1, 10),
                  HRFlowable(width=CW, thickness=1.5, color=C_BLUE),
                  Spacer(1, 12)]

    # ── Topic Pages ───────────────────────────────────────────
    for pi, page in enumerate(pages):
        tname = page.get("topic_name", f"Topic {pi + 1}")
        elems = page.get("elements", [])

        topic_box = tbl(
            [[Paragraph(f"<b>📌  Topic {pi + 1}: {tname}</b>", s_topic_hd)]],
            [CW],
            [("BACKGROUND",    (0,0), (-1,-1), C_NAVY),
             ("TOPPADDING",    (0,0), (-1,-1), 10),
             ("BOTTOMPADDING", (0,0), (-1,-1), 10),
             ("LEFTPADDING",   (0,0), (-1,-1), 14)]
        )
        story.append(KeepTogether([topic_box]))
        story.append(HRFlowable(width=CW, thickness=2, color=C_BLUE))
        story.append(Spacer(1, 6))

        for elem in elems:
            etype = elem.get("type", "")

            if etype == "why_matters":
                b = tbl(
                    [[Paragraph(
                        f"<b><i>Why it Matters for Exams:</i></b>&nbsp; {elem.get('text','')}",
                        s_why)]],
                    [CW],
                    [("BACKGROUND",    (0,0), (-1,-1), C_LT_YEL),
                     ("BOX",           (0,0), (-1,-1), 0.5, C_ORANGE),
                     ("TOPPADDING",    (0,0), (-1,-1), 8),
                     ("BOTTOMPADDING", (0,0), (-1,-1), 8),
                     ("LEFTPADDING",   (0,0), (-1,-1), 10),
                     ("RIGHTPADDING",  (0,0), (-1,-1), 10)]
                )
                story += [b, Spacer(1, 7)]

            elif etype == "key_info_row":
                items = elem.get("items", [])
                if items:
                    ncols = len(items)
                    row = [Paragraph(
                        f"<b>{i.get('icon','')} {i.get('label','')}:</b>  {i.get('value','')}",
                        s_ki) for i in items]
                    b = tbl([row], [CW / ncols] * ncols, [
                        ("BACKGROUND",    (0,0), (-1,-1), C_TBL_EVEN),
                        ("TOPPADDING",    (0,0), (-1,-1), 6),
                        ("BOTTOMPADDING", (0,0), (-1,-1), 6),
                        ("LEFTPADDING",   (0,0), (-1,-1), 8),
                        ("VALIGN",        (0,0), (-1,-1), "MIDDLE"),
                        ("BOX",           (0,0), (-1,-1), 0.4, C_BORDER),
                        ("INNERGRID",     (0,0), (-1,-1), 0.3, C_BORDER),
                    ])
                    story += [b, Spacer(1, 7)]

            elif etype == "paragraph":
                story += [Paragraph(elem.get("text", ""), s_body), Spacer(1, 4)]

            elif etype == "table":
                ttitle  = elem.get("title", "")
                headers = elem.get("headers", [])
                rows    = elem.get("rows", [])
                if ttitle:
                    story.append(Paragraph(f"<b>{ttitle}</b>", s_tbl_title))
                if headers and rows:
                    ncols = len(headers)
                    col_w = CW / ncols
                    td = [[Paragraph(f"<b>{h}</b>", s_tbl_hdr) for h in headers]]
                    for r in rows:
                        td.append([Paragraph(str(c), s_tbl_cell) for c in r])
                    cmds = [
                        ("BACKGROUND",    (0,0), (-1,0), C_TBL_HDR),
                        ("ALIGN",         (0,0), (-1,-1), "CENTER"),
                        ("VALIGN",        (0,0), (-1,-1), "MIDDLE"),
                        ("TOPPADDING",    (0,0), (-1,-1), 5),
                        ("BOTTOMPADDING", (0,0), (-1,-1), 5),
                        ("LEFTPADDING",   (0,0), (-1,-1), 6),
                        ("RIGHTPADDING",  (0,0), (-1,-1), 6),
                        ("GRID",          (0,0), (-1,-1), 0.3, C_BORDER),
                        ("BOX",           (0,0), (-1,-1), 0.5, C_BORDER),
                    ]
                    for ri in range(1, len(td)):
                        cmds.append(("BACKGROUND", (0,ri), (-1,ri),
                                     C_TBL_EVEN if ri % 2 == 0 else colors.white))
                    story += [tbl(td, [col_w] * ncols, cmds), Spacer(1, 8)]

            elif etype == "bullets":
                ttl = elem.get("title", "")
                if ttl: story.append(Paragraph(f"<b>{ttl}</b>", s_sec_hdr))
                for it in elem.get("items", []):
                    story.append(Paragraph(f"• &nbsp;{it}", s_bullet))
                story.append(Spacer(1, 5))

            elif etype == "numbered_list":
                ttl = elem.get("title", "")
                if ttl: story.append(Paragraph(f"<b>{ttl}</b>", s_sec_hdr))
                for i, it in enumerate(elem.get("items", []), 1):
                    story.append(Paragraph(f"{i}. &nbsp;{it}", s_bullet))
                story.append(Spacer(1, 5))

            elif etype == "two_column_bullets":
                ttl = elem.get("title", "")
                lt  = elem.get("left_title", "A"); rt = elem.get("right_title", "B")
                li  = elem.get("left_items", []); ri = elem.get("right_items", [])
                if ttl: story.append(Paragraph(f"<b>{ttl}</b>", s_sec_hdr))
                hrow = [Paragraph(f"<b>{lt}</b>", s_tbl_hdr),
                        Paragraph(f"<b>{rt}</b>", s_tbl_hdr)]
                td2 = [hrow]
                for i in range(max(len(li), len(ri))):
                    l = li[i] if i < len(li) else ""
                    r = ri[i] if i < len(ri) else ""
                    td2.append([
                        Paragraph(f"• {l}" if l else "", s_bullet),
                        Paragraph(f"• {r}" if r else "", s_bullet),
                    ])
                hw = CW / 2
                cmds2 = [
                    ("BACKGROUND",    (0,0), (-1,0), C_DBLUE),
                    ("TOPPADDING",    (0,0), (-1,-1), 5),
                    ("BOTTOMPADDING", (0,0), (-1,-1), 5),
                    ("LEFTPADDING",   (0,0), (-1,-1), 8),
                    ("VALIGN",        (0,0), (-1,-1), "TOP"),
                    ("GRID",          (0,0), (-1,-1), 0.3, C_BORDER),
                    ("BOX",           (0,0), (-1,-1), 0.5, C_BORDER),
                ]
                for ri2 in range(1, len(td2)):
                    cmds2.append(("BACKGROUND", (0,ri2), (-1,ri2),
                                  C_TBL_EVEN if ri2 % 2 == 0 else colors.white))
                story += [tbl(td2, [hw, hw], cmds2), Spacer(1, 8)]

            elif etype == "infobox_static_gk":
                gk_items = elem.get("items", [])
                inner = [Paragraph("<b>📚 Static GK to Remember:</b>", s_gk_title)]
                for it in gk_items:
                    inner.append(Paragraph(it, s_gk))
                gk_box = tbl([[inner]], [CW], [
                    ("BACKGROUND",    (0,0), (-1,-1), C_LT_GREEN),
                    ("BOX",           (0,0), (-1,-1), 0.5, colors.HexColor("#86efac")),
                    ("TOPPADDING",    (0,0), (-1,-1), 8),
                    ("BOTTOMPADDING", (0,0), (-1,-1), 8),
                    ("LEFTPADDING",   (0,0), (-1,-1), 12),
                    ("RIGHTPADDING",  (0,0), (-1,-1), 12),
                ])
                story += [gk_box, Spacer(1, 8)]

            elif etype == "highlight_box":
                ttl = elem.get("title", "Important")
                txt = elem.get("text", "")
                hl_box = tbl(
                    [[Paragraph(f"<b>🔑 {ttl}:</b>  {txt}", s_hl)]],
                    [CW],
                    [("BACKGROUND",    (0,0), (-1,-1), C_LT_BLUE),
                     ("BOX",           (0,0), (-1,-1), 0.5, C_BLUE),
                     ("TOPPADDING",    (0,0), (-1,-1), 8),
                     ("BOTTOMPADDING", (0,0), (-1,-1), 8),
                     ("LEFTPADDING",   (0,0), (-1,-1), 10),
                     ("RIGHTPADDING",  (0,0), (-1,-1), 10)]
                )
                story += [hl_box, Spacer(1, 8)]

            elif etype == "most_important":
                box = tbl(
                    [[Paragraph(
                        f"<b>🌟 Most Important Point:</b>  {elem.get('text','')}", s_mimp)]],
                    [CW],
                    [("BACKGROUND",    (0,0), (-1,-1), C_RED_BG),
                     ("BOX",           (0,0), (-1,-1), 1.2, C_RED_BDR),
                     ("TOPPADDING",    (0,0), (-1,-1), 9),
                     ("BOTTOMPADDING", (0,0), (-1,-1), 9),
                     ("LEFTPADDING",   (0,0), (-1,-1), 10),
                     ("RIGHTPADDING",  (0,0), (-1,-1), 10)]
                )
                story += [box, Spacer(1, 7)]

            elif etype == "pyq_point":
                box = tbl(
                    [[Paragraph(
                        f"<b>📝 PYQ Point:</b>  {elem.get('text','')}", s_pyq)]],
                    [CW],
                    [("BACKGROUND",    (0,0), (-1,-1), C_PURP_BG),
                     ("BOX",           (0,0), (-1,-1), 1.2, C_PURP_BDR),
                     ("TOPPADDING",    (0,0), (-1,-1), 9),
                     ("BOTTOMPADDING", (0,0), (-1,-1), 9),
                     ("LEFTPADDING",   (0,0), (-1,-1), 10),
                     ("RIGHTPADDING",  (0,0), (-1,-1), 10)]
                )
                story += [box, Spacer(1, 7)]

            elif etype == "imp_point":
                box = tbl(
                    [[Paragraph(
                        f"<b>⚠️  IMP Point:</b>  {elem.get('text','')}", s_impp)]],
                    [CW],
                    [("BACKGROUND",    (0,0), (-1,-1), C_ORA_BG),
                     ("BOX",           (0,0), (-1,-1), 1.2, C_ORA_BDR),
                     ("TOPPADDING",    (0,0), (-1,-1), 9),
                     ("BOTTOMPADDING", (0,0), (-1,-1), 9),
                     ("LEFTPADDING",   (0,0), (-1,-1), 10),
                     ("RIGHTPADDING",  (0,0), (-1,-1), 10)]
                )
                story += [box, Spacer(1, 7)]

            elif etype == "star_section":
                ttl = elem.get("title", "Star Section")
                txt = elem.get("text", "")
                box = tbl(
                    [[Paragraph(f"<b>⭐ {ttl}:</b>  {txt}", s_star)]],
                    [CW],
                    [("BACKGROUND",    (0,0), (-1,-1), C_GOLD_BG),
                     ("BOX",           (0,0), (-1,-1), 1.2, C_GOLD_BDR),
                     ("TOPPADDING",    (0,0), (-1,-1), 9),
                     ("BOTTOMPADDING", (0,0), (-1,-1), 9),
                     ("LEFTPADDING",   (0,0), (-1,-1), 10),
                     ("RIGHTPADDING",  (0,0), (-1,-1), 10)]
                )
                story += [box, Spacer(1, 7)]

            elif etype in ("bar_chart", "pie_chart"):
                ct     = elem.get("title", "Chart")
                labels = elem.get("labels", [])
                vals   = elem.get("values", [])
                if labels and vals and len(labels) == len(vals):
                    try:
                        vals_n = [float(v) for v in vals]
                        if etype == "bar_chart":
                            cbuf = _bar_chart(ct, labels, vals_n,
                                              elem.get("xlabel", ""), elem.get("ylabel", ""))
                        else:
                            cbuf = _pie_chart(ct, labels, vals_n)
                        img = RLImage(cbuf, width=CW * 0.80, height=CW * 0.38)
                        chart_wrap = tbl([[img]], [CW], [
                            ("ALIGN",         (0,0), (-1,-1), "CENTER"),
                            ("BOX",           (0,0), (-1,-1), 0.4, C_BORDER),
                            ("TOPPADDING",    (0,0), (-1,-1), 6),
                            ("BOTTOMPADDING", (0,0), (-1,-1), 6),
                        ])
                        story += [chart_wrap, Spacer(1, 8)]
                    except Exception:
                        story.append(Paragraph(f"[Chart: {ct}]", s_body))

        story += [Spacer(1, 10),
                  HRFlowable(width=CW, thickness=1, color=C_BORDER),
                  Spacer(1, 6)]
        if pi < len(pages) - 1:
            story.append(PageBreak())

    story += [Spacer(1, 8)]
    s_footer2 = ps("FT2", fontSize=7.5, fontName="Helvetica",
                   textColor=C_GRAY, alignment=TA_CENTER, leading=11)
    ftbl = tbl(
        [[Paragraph(
            "SKY Academy Telugu  •  Stop Mugging up all facts — Opt our memory hint courses  •  "
            "Download SKY Academy Telugu app from Play Store  •  Contact: 9491370061",
            s_footer2)]],
        [CW],
        [("TOPPADDING",  (0,0), (-1,-1), 5),
         ("BOTTOMPADDING",(0,0), (-1,-1), 5),
         ("LINEABOVE",   (0,0), (-1,0), 0.5, C_BORDER)]
    )
    story.append(ftbl)

    doc.build(story, onFirstPage=_page_cb, onLaterPages=_page_cb)
    buf.seek(0)
    return buf.read()

# ══════════════════════════════════════════════════════════════
# DOCX GENERATOR
# ══════════════════════════════════════════════════════════════
def _docx_shading(para, hex_fill: str):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill.lstrip("#"))
    para._p.get_or_add_pPr().append(shd)

def _docx_border(para, color_hex="E2E8F0"):
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    for side in ["top", "bottom", "left", "right"]:
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single"); el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "2"); el.set(qn("w:color"), color_hex)
        pBdr.append(el)
    pPr.append(pBdr)

def generate_docx(doc_data: dict) -> bytes:
    doc = DocxDoc()
    for sec in doc.sections:
        sec.top_margin = sec.bottom_margin = Cm(1.8)
        sec.left_margin = sec.right_margin = Cm(2.0)

    # ── SKY ACADEMY Brand ─────────────────────────────────────
    sky_p = doc.add_paragraph()
    sky_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _docx_shading(sky_p, "1a73e8")
    sky_r = sky_p.add_run("  SKY ACADEMY  ")
    sky_r.bold = True; sky_r.font.size = Pt(22)
    sky_r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # ── Title / Subtitle ──────────────────────────────────────
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _docx_shading(title_p, "1a1a2e")
    r = title_p.add_run(f"  {doc_data.get('title', 'SKY Academy Notes')}  ")
    r.bold = True; r.font.size = Pt(16)
    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    sub_p = doc.add_paragraph()
    sub_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _docx_shading(sub_p, "16213e")
    rs = sub_p.add_run(f"  {doc_data.get('subtitle', '')}  ")
    rs.font.size = Pt(11); rs.font.color.rgb = RGBColor(0xB0, 0xC4, 0xDE)

    if doc_data.get("intro"):
        ip = doc.add_paragraph()
        ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ir = ip.add_run(doc_data["intro"])
        ir.italic = True; ir.font.size = Pt(9.5)
        ir.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    doc.add_paragraph()

    # ── Index ─────────────────────────────────────────────────
    pages = doc_data.get("pages", [])
    if pages:
        idx_hdr = doc.add_paragraph()
        _docx_shading(idx_hdr, "e8f4fd")
        _docx_border(idx_hdr, "1a73e8")
        idx_hdr.paragraph_format.left_indent = Cm(0.3)
        idxr = idx_hdr.add_run("📋  Document Contents")
        idxr.bold = True; idxr.font.size = Pt(11)
        idxr.font.color.rgb = RGBColor(0x1A, 0x73, 0xE8)

        for pi, page in enumerate(pages):
            fill = "f0f4ff" if pi % 2 == 0 else "ffffff"
            ip2 = doc.add_paragraph()
            _docx_shading(ip2, fill)
            ip2.paragraph_format.left_indent = Cm(0.6)
            rn = ip2.add_run(f"{pi + 1}.  ")
            rn.bold = True; rn.font.size = Pt(9.5)
            rn.font.color.rgb = RGBColor(0x1A, 0x73, 0xE8)
            rt2 = ip2.add_run(page.get("topic_name", ""))
            rt2.bold = True; rt2.font.size = Pt(9.5)
            rt2.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)
            ov = page.get("overview", "")
            if ov:
                ro = ip2.add_run(f"  —  {ov}")
                ro.font.size = Pt(8.5)
                ro.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

        doc.add_paragraph()

    # ── Pages ─────────────────────────────────────────────────
    for pi, page in enumerate(pages):
        tname = page.get("topic_name", "")

        tp = doc.add_paragraph()
        _docx_shading(tp, "1a1a2e")
        tr = tp.add_run(f"  📌  Topic {pi + 1}: {tname}  ")
        tr.bold = True; tr.font.size = Pt(12)
        tr.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

        for elem in page.get("elements", []):
            etype = elem.get("type", "")

            if etype == "why_matters":
                p = doc.add_paragraph()
                _docx_shading(p, "fffbeb"); _docx_border(p, "f59e0b")
                p.paragraph_format.left_indent = Cm(0.3)
                r1 = p.add_run("Why it Matters: ")
                r1.bold = True; r1.italic = True
                r1.font.color.rgb = RGBColor(0x74, 0x42, 0x10)
                r2 = p.add_run(elem.get("text", ""))
                r2.italic = True; r2.font.size = Pt(9.5)
                r2.font.color.rgb = RGBColor(0x74, 0x42, 0x10)

            elif etype == "key_info_row":
                for it in elem.get("items", []):
                    p = doc.add_paragraph()
                    _docx_shading(p, "f0f4ff")
                    p.paragraph_format.left_indent = Cm(0.5)
                    rk = p.add_run(f"{it.get('icon','')} {it.get('label','')}: ")
                    rk.bold = True; rk.font.size = Pt(9)
                    rv = p.add_run(it.get("value", ""))
                    rv.font.size = Pt(9)

            elif etype == "paragraph":
                p = doc.add_paragraph(elem.get("text", ""))
                p.paragraph_format.left_indent = Cm(0.4)
                if p.runs: p.runs[0].font.size = Pt(10)

            elif etype == "table":
                headers = elem.get("headers", []); rows = elem.get("rows", [])
                ttl = elem.get("title", "")
                if ttl:
                    tp2 = doc.add_paragraph(ttl)
                    tp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    if tp2.runs:
                        tp2.runs[0].bold = True
                        tp2.runs[0].font.size = Pt(10)
                if headers and rows:
                    tbl_obj = doc.add_table(rows=1 + len(rows), cols=len(headers))
                    tbl_obj.style = "Table Grid"
                    hrow = tbl_obj.rows[0]
                    for ci, h in enumerate(headers):
                        cell = hrow.cells[ci]
                        cell.text = h
                        for run in cell.paragraphs[0].runs:
                            run.bold = True; run.font.size = Pt(8.5)
                            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                        shd = OxmlElement("w:shd")
                        shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto")
                        shd.set(qn("w:fill"), "1a1a2e")
                        cell._tc.get_or_add_tcPr().append(shd)
                        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for ri, row in enumerate(rows):
                        tr2 = tbl_obj.rows[ri + 1]
                        fill = "f0f4ff" if ri % 2 == 0 else "ffffff"
                        for ci, cell_val in enumerate(row):
                            c = tr2.cells[ci]
                            c.text = str(cell_val)
                            for run in c.paragraphs[0].runs:
                                run.font.size = Pt(8.5)
                            c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                            shd2 = OxmlElement("w:shd")
                            shd2.set(qn("w:val"), "clear"); shd2.set(qn("w:color"), "auto")
                            shd2.set(qn("w:fill"), fill)
                            c._tc.get_or_add_tcPr().append(shd2)

            elif etype in ("bullets", "numbered_list"):
                ttl = elem.get("title", "")
                if ttl:
                    tp3 = doc.add_paragraph(ttl)
                    if tp3.runs:
                        tp3.runs[0].bold = True; tp3.runs[0].font.size = Pt(10)
                for idx, it in enumerate(elem.get("items", []), 1):
                    pref = f"{idx}. " if etype == "numbered_list" else "• "
                    p = doc.add_paragraph(f"{pref}{it}")
                    p.paragraph_format.left_indent = Cm(0.5)
                    if p.runs: p.runs[0].font.size = Pt(9.5)

            elif etype == "two_column_bullets":
                li = elem.get("left_items", []); ri2 = elem.get("right_items", [])
                lt = elem.get("left_title", "A"); rt = elem.get("right_title", "B")
                ttl = elem.get("title", "")
                if ttl:
                    tp4 = doc.add_paragraph(ttl)
                    if tp4.runs:
                        tp4.runs[0].bold = True; tp4.runs[0].font.size = Pt(10)
                tbl2 = doc.add_table(rows=1 + max(len(li), len(ri2)), cols=2)
                tbl2.style = "Table Grid"
                for ci, txt in enumerate([lt, rt]):
                    c = tbl2.rows[0].cells[ci]
                    c.text = txt
                    for run in c.paragraphs[0].runs:
                        run.bold = True; run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                    shd3 = OxmlElement("w:shd"); shd3.set(qn("w:val"), "clear")
                    shd3.set(qn("w:color"), "auto"); shd3.set(qn("w:fill"), "16213e")
                    c._tc.get_or_add_tcPr().append(shd3)
                for i in range(max(len(li), len(ri2))):
                    l = li[i] if i < len(li) else ""
                    r = ri2[i] if i < len(ri2) else ""
                    row2 = tbl2.rows[i + 1]
                    row2.cells[0].text = f"• {l}" if l else ""
                    row2.cells[1].text = f"• {r}" if r else ""
                    fill2 = "f0f4ff" if i % 2 == 0 else "ffffff"
                    for c2 in row2.cells:
                        shd4 = OxmlElement("w:shd"); shd4.set(qn("w:val"), "clear")
                        shd4.set(qn("w:color"), "auto"); shd4.set(qn("w:fill"), fill2)
                        c2._tc.get_or_add_tcPr().append(shd4)
                        for run in c2.paragraphs[0].runs:
                            run.font.size = Pt(9)

            elif etype == "infobox_static_gk":
                tp5 = doc.add_paragraph()
                _docx_shading(tp5, "f0fdf4"); _docx_border(tp5, "86efac")
                tp5.paragraph_format.left_indent = Cm(0.4)
                rg = tp5.add_run("📚 Static GK to Remember:")
                rg.bold = True; rg.font.size = Pt(10)
                rg.font.color.rgb = RGBColor(0x06, 0x5F, 0x46)
                for it in elem.get("items", []):
                    gp = doc.add_paragraph(it)
                    _docx_shading(gp, "f0fdf4")
                    gp.paragraph_format.left_indent = Cm(0.6)
                    if gp.runs:
                        gp.runs[0].font.size = Pt(9)
                        gp.runs[0].font.color.rgb = RGBColor(0x06, 0x5F, 0x46)

            elif etype == "highlight_box":
                hp = doc.add_paragraph()
                _docx_shading(hp, "e8f4fd"); _docx_border(hp, "1a73e8")
                hp.paragraph_format.left_indent = Cm(0.4)
                rh1 = hp.add_run(f"🔑 {elem.get('title','Important')}: ")
                rh1.bold = True; rh1.font.size = Pt(9.5)
                rh2 = hp.add_run(elem.get("text", ""))
                rh2.font.size = Pt(9.5)

            elif etype == "most_important":
                p = doc.add_paragraph()
                _docx_shading(p, "fff5f5"); _docx_border(p, "e53e3e")
                p.paragraph_format.left_indent = Cm(0.3)
                r1 = p.add_run("🌟 Most Important Point: ")
                r1.bold = True; r1.font.size = Pt(9.5)
                r1.font.color.rgb = RGBColor(0xC5, 0x30, 0x30)
                r2 = p.add_run(elem.get("text", ""))
                r2.font.size = Pt(9.5)
                r2.font.color.rgb = RGBColor(0xC5, 0x30, 0x30)

            elif etype == "pyq_point":
                p = doc.add_paragraph()
                _docx_shading(p, "f5f0ff"); _docx_border(p, "6b21a8")
                p.paragraph_format.left_indent = Cm(0.3)
                r1 = p.add_run("📝 PYQ Point: ")
                r1.bold = True; r1.font.size = Pt(9.5)
                r1.font.color.rgb = RGBColor(0x6B, 0x21, 0xA8)
                r2 = p.add_run(elem.get("text", ""))
                r2.font.size = Pt(9.5)
                r2.font.color.rgb = RGBColor(0x6B, 0x21, 0xA8)

            elif etype == "imp_point":
                p = doc.add_paragraph()
                _docx_shading(p, "fffaf0"); _docx_border(p, "dd6b20")
                p.paragraph_format.left_indent = Cm(0.3)
                r1 = p.add_run("⚠️  IMP Point: ")
                r1.bold = True; r1.font.size = Pt(9.5)
                r1.font.color.rgb = RGBColor(0xDD, 0x6B, 0x20)
                r2 = p.add_run(elem.get("text", ""))
                r2.font.size = Pt(9.5)
                r2.font.color.rgb = RGBColor(0xDD, 0x6B, 0x20)

            elif etype == "star_section":
                p = doc.add_paragraph()
                _docx_shading(p, "fffff0"); _docx_border(p, "b7791f")
                p.paragraph_format.left_indent = Cm(0.3)
                r1 = p.add_run(f"⭐ {elem.get('title','Star Section')}: ")
                r1.bold = True; r1.font.size = Pt(9.5)
                r1.font.color.rgb = RGBColor(0x92, 0x40, 0x0E)
                r2 = p.add_run(elem.get("text", ""))
                r2.font.size = Pt(9.5)
                r2.font.color.rgb = RGBColor(0x74, 0x42, 0x10)

            elif etype in ("bar_chart", "pie_chart"):
                labels = elem.get("labels", []); vals = elem.get("values", [])
                if labels and vals and len(labels) == len(vals):
                    try:
                        vals_n = [float(v) for v in vals]
                        if etype == "bar_chart":
                            cb = _bar_chart(elem.get("title", ""), labels, vals_n,
                                            elem.get("xlabel", ""), elem.get("ylabel", ""))
                        else:
                            cb = _pie_chart(elem.get("title", ""), labels, vals_n)
                        doc.add_picture(cb, width=Inches(5.5))
                    except Exception:
                        doc.add_paragraph(f"[Chart: {elem.get('title','')}]")

        doc.add_paragraph()

    fp = doc.add_paragraph()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = fp.add_run(
        "SKY Academy Telugu  •  Download app from Play Store  •  Contact: 9491370061"
    )
    fr.font.size = Pt(7.5); fr.font.color.rgb = RGBColor(0x94, 0xA3, 0xB8)

    buf = BytesIO(); doc.save(buf); buf.seek(0)
    return buf.read()

# ══════════════════════════════════════════════════════════════
# HTML PREVIEW RENDERER
# ══════════════════════════════════════════════════════════════
def render_html_preview(doc_data: dict) -> str:
    if not doc_data:
        return ('<div style="display:flex;align-items:center;justify-content:center;'
                'height:300px;color:#aaa;font-size:15px;">📄 Preview will appear here after generation</div>')
    parts = ['<div style="font-family:Georgia,serif;padding:0;">']

    parts.append(f'''
    <div style="background:#1a73e8;border-radius:10px 10px 0 0;padding:14px 20px 10px;
                text-align:center;border-bottom:3px solid #1557c0;">
      <div style="font-size:22px;font-weight:900;color:white;letter-spacing:4px;
                  text-shadow:0 2px 6px rgba(0,0,0,0.4);">SKY ACADEMY</div>
    </div>
    <div style="background:linear-gradient(180deg,#1a1a2e,#16213e);
                padding:14px 20px 10px;text-align:center;">
      <div style="font-size:18px;font-weight:bold;color:white;">{doc_data.get("title","")}</div>
      <div style="font-size:11px;color:#b0c4de;margin-top:4px;">{doc_data.get("subtitle","")}</div>
      <div style="font-size:9px;color:#7ec8e3;font-style:italic;margin-top:4px;">{doc_data.get("intro","")}</div>
    </div>''')

    pages = doc_data.get("pages", [])
    if pages:
        index_rows = "".join(
            f'<tr style="background:{"#f0f4ff" if pi % 2 == 0 else "#fff"};">'
            f'<td style="padding:5px 8px;font-size:9px;font-weight:bold;color:#1a73e8;'
            f'text-align:center;border:1px solid #e2e8f0;width:28px;">{pi+1}</td>'
            f'<td style="padding:5px 8px;font-size:9px;font-weight:bold;color:#1a1a2e;'
            f'border:1px solid #e2e8f0;width:38%;">{page.get("topic_name","")}</td>'
            f'<td style="padding:5px 8px;font-size:8.5px;color:#555;'
            f'border:1px solid #e2e8f0;">{page.get("overview","")}</td>'
            f'</tr>'
            for pi, page in enumerate(pages)
        )
        parts.append(f'''
        <div style="background:#e8f4fd;border:1.5px solid #1a73e8;border-radius:8px;
                    padding:8px 12px;margin:6px 0;">
          <div style="font-size:11px;font-weight:bold;color:#1a73e8;margin-bottom:6px;
                      font-family:sans-serif;">📋 Document Contents</div>
          <table style="width:100%;border-collapse:collapse;font-family:sans-serif;">
            <thead>
              <tr style="background:#1a1a2e;">
                <th style="padding:5px 8px;font-size:8.5px;color:white;text-align:center;">#</th>
                <th style="padding:5px 8px;font-size:8.5px;color:white;text-align:left;">Topic</th>
                <th style="padding:5px 8px;font-size:8.5px;color:white;text-align:left;">Overview</th>
              </tr>
            </thead>
            <tbody>{index_rows}</tbody>
          </table>
        </div>''')

    for pi, page in enumerate(pages):
        parts.append(f'''
        <div style="background:#1a1a2e;border-radius:8px 8px 0 0;
                    padding:10px 14px;margin-top:14px;">
          <span style="color:white;font-weight:bold;font-size:13px;font-family:sans-serif;">
            📌 Topic {pi+1}: {page.get("topic_name","")}
          </span>
        </div>
        <div style="border-bottom:2px solid #1a73e8;margin-bottom:8px;"></div>''')

        for elem in page.get("elements", []):
            et = elem.get("type", "")

            if et == "why_matters":
                parts.append(f'''
                <div style="background:#fffbeb;border-left:3px solid #f59e0b;
                            padding:8px 12px;border-radius:0 6px 6px 0;margin:6px 0;
                            font-family:sans-serif;font-size:9.5px;color:#744210;font-style:italic;">
                  <b>Why it Matters for Exams:</b> {elem.get("text","")}
                </div>''')

            elif et == "key_info_row":
                items_html = "".join(
                    f'<div style="flex:1;padding:5px 8px;font-size:9px;font-family:sans-serif;">'
                    f'<b>{i.get("icon","")} {i.get("label","")}:</b> {i.get("value","")}</div>'
                    for i in elem.get("items", [])
                )
                parts.append(f'''
                <div style="display:flex;background:#f0f4ff;border:1px solid #e2e8f0;
                            border-radius:6px;margin:6px 0;">{items_html}</div>''')

            elif et == "paragraph":
                parts.append(f'<p style="font-size:10px;font-family:sans-serif;color:#374151;'
                              f'line-height:1.6;margin:6px 0 4px;padding-left:10px;">'
                              f'{elem.get("text","")}</p>')

            elif et == "table":
                hdrs = elem.get("headers", []); rows2 = elem.get("rows", [])
                ttl2 = elem.get("title", "")
                if ttl2:
                    parts.append(f'<div style="font-weight:bold;font-size:10px;'
                                  f'text-align:center;margin:8px 0 4px;font-family:sans-serif;">{ttl2}</div>')
                if hdrs and rows2:
                    hcells = "".join(
                        f'<th style="background:#1a1a2e;color:white;padding:5px 8px;'
                        f'font-size:8.5px;font-family:sans-serif;">{h}</th>' for h in hdrs)
                    rhtml = ""
                    for ri2, row in enumerate(rows2):
                        bg = "#f0f4ff" if ri2 % 2 == 0 else "#fff"
                        rcells = "".join(
                            f'<td style="background:{bg};padding:5px 8px;font-size:8.5px;'
                            f'text-align:center;font-family:sans-serif;border:1px solid #e2e8f0;">'
                            f'{str(c)}</td>' for c in row)
                        rhtml += f"<tr>{rcells}</tr>"
                    parts.append(f'<table style="width:100%;border-collapse:collapse;margin:4px 0 8px;">'
                                  f'<tr>{hcells}</tr>{rhtml}</table>')

            elif et in ("bullets", "numbered_list"):
                ttl3 = elem.get("title", "")
                if ttl3:
                    parts.append(f'<div style="font-weight:bold;font-size:10px;'
                                  f'font-family:sans-serif;margin:6px 0 3px;">{ttl3}</div>')
                for idx2, it in enumerate(elem.get("items", []), 1):
                    pref = f"{idx2}." if et == "numbered_list" else "•"
                    parts.append(f'<div style="font-size:9.5px;font-family:sans-serif;'
                                  f'padding:2px 0 2px 12px;color:#1a1a2e;">{pref} {it}</div>')

            elif et == "two_column_bullets":
                lt2 = elem.get("left_title","A"); rt2 = elem.get("right_title","B")
                li2 = elem.get("left_items",[]); ri3 = elem.get("right_items",[])
                ttl4 = elem.get("title","")
                if ttl4:
                    parts.append(f'<div style="font-weight:bold;font-size:10px;'
                                  f'font-family:sans-serif;margin:6px 0 3px;">{ttl4}</div>')
                lcells = "".join(f'<div style="font-size:9px;padding:2px 0;">• {i}</div>' for i in li2)
                rcells2 = "".join(f'<div style="font-size:9px;padding:2px 0;">• {i}</div>' for i in ri3)
                parts.append(f'''
                <table style="width:100%;border-collapse:collapse;margin:4px 0 8px;">
                  <tr>
                    <th style="background:#16213e;color:white;padding:5px 8px;font-size:9px;
                                font-family:sans-serif;width:50%;">{lt2}</th>
                    <th style="background:#16213e;color:white;padding:5px 8px;font-size:9px;
                                font-family:sans-serif;width:50%;">{rt2}</th>
                  </tr>
                  <tr>
                    <td style="padding:8px;vertical-align:top;border:1px solid #e2e8f0;">{lcells}</td>
                    <td style="padding:8px;vertical-align:top;border:1px solid #e2e8f0;">{rcells2}</td>
                  </tr>
                </table>''')

            elif et == "infobox_static_gk":
                items_li = "".join(
                    f'<div style="font-size:9px;color:#065f46;padding:2px 0 2px 6px;">{i}</div>'
                    for i in elem.get("items", [])
                )
                parts.append(f'''
                <div style="background:#f0fdf4;border:1px solid #86efac;border-radius:6px;
                            padding:8px 12px;margin:6px 0;font-family:sans-serif;">
                  <div style="font-size:10px;font-weight:bold;color:#065f46;margin-bottom:4px;">
                    📚 Static GK to Remember:
                  </div>{items_li}
                </div>''')

            elif et == "highlight_box":
                parts.append(f'''
                <div style="background:#e8f4fd;border-left:3px solid #1a73e8;
                            padding:8px 12px;border-radius:0 6px 6px 0;margin:6px 0;
                            font-family:sans-serif;font-size:9.5px;">
                  <b>🔑 {elem.get("title","Important")}:</b> {elem.get("text","")}
                </div>''')

            elif et == "most_important":
                parts.append(f'''
                <div style="background:#fff5f5;border:1.5px solid #e53e3e;border-radius:6px;
                            padding:9px 12px;margin:6px 0;font-family:sans-serif;font-size:9.5px;">
                  <span style="color:#c53030;font-weight:bold;">🌟 Most Important Point: </span>
                  <span style="color:#c53030;">{elem.get("text","")}</span>
                </div>''')

            elif et == "pyq_point":
                parts.append(f'''
                <div style="background:#f5f0ff;border:1.5px solid #6b21a8;border-radius:6px;
                            padding:9px 12px;margin:6px 0;font-family:sans-serif;font-size:9.5px;">
                  <span style="color:#6b21a8;font-weight:bold;">📝 PYQ Point: </span>
                  <span style="color:#6b21a8;">{elem.get("text","")}</span>
                </div>''')

            elif et == "imp_point":
                parts.append(f'''
                <div style="background:#fffaf0;border:1.5px solid #dd6b20;border-radius:6px;
                            padding:9px 12px;margin:6px 0;font-family:sans-serif;font-size:9.5px;">
                  <span style="color:#dd6b20;font-weight:bold;">⚠️ IMP Point: </span>
                  <span style="color:#dd6b20;">{elem.get("text","")}</span>
                </div>''')

            elif et == "star_section":
                parts.append(f'''
                <div style="background:#fffff0;border:1.5px solid #b7791f;border-radius:6px;
                            padding:9px 12px;margin:6px 0;font-family:sans-serif;font-size:9.5px;">
                  <span style="color:#92400e;font-weight:bold;">⭐ {elem.get("title","Star Section")}: </span>
                  <span style="color:#744210;">{elem.get("text","")}</span>
                </div>''')

            elif et in ("bar_chart", "pie_chart"):
                parts.append(
                    f'<div style="background:#f8f9fa;border:1px solid #e2e8f0;border-radius:6px;'
                    f'padding:8px;text-align:center;margin:6px 0;font-size:9px;'
                    f'color:#64748b;font-family:sans-serif;">'
                    f'📊 Chart: {elem.get("title","")} '
                    f'({", ".join(str(v) for v in elem.get("values",[]))})</div>')

    parts.append("</div>")
    return "".join(parts)

# ══════════════════════════════════════════════════════════════
# HELPERS
# ══════════════════════════════════════════════════════════════
def ensure_output_dir():
    Path(OUTPUT_FOLDER).mkdir(exist_ok=True)

def save_files(doc_data: dict) -> Tuple[bytes, bytes]:
    pdf_bytes  = generate_pdf(doc_data)
    docx_bytes = generate_docx(doc_data)
    return pdf_bytes, docx_bytes

# ══════════════════════════════════════════════════════════════
# STREAMLIT APP
# ══════════════════════════════════════════════════════════════
def main():
    st.set_page_config(
        page_title="SKY Academy Doc Generator",
        page_icon="🎓",
        layout="wide",
        initial_sidebar_state="expanded",
    )

    st.markdown("""
    <style>
    .stApp { background:#f0f2f6; }
    [data-testid="stSidebar"] {
        background:linear-gradient(180deg,#1a1a2e 0%,#16213e 100%) !important;
    }
    [data-testid="stSidebar"] *, [data-testid="stSidebar"] label { color:#e0e0e0 !important; }
    [data-testid="stSidebar"] .stTextInput input,
    [data-testid="stSidebar"] .stSelectbox>div>div {
        background:#2a2a3e !important; color:#fff !important;
        border:1px solid #444 !important; border-radius:8px !important;
    }
    .stButton>button { border-radius:9px !important; font-weight:500 !important; }
    textarea { border-radius:8px !important; }
    .block-container { padding-top:.6rem !important; }
    footer, #MainMenu { visibility:hidden; }
    </style>
    """, unsafe_allow_html=True)

    ensure_output_dir()

    defaults = {
        "api_key":    PAGEGRID_API_KEY,
        "model":      DEFAULT_MODEL,
        "doc_data":   None,
        "pdf_bytes":  None,
        "docx_bytes": None,
        "generating": False,
        "error_msg":  "",
        "doc_title":  "",
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

    # ── SIDEBAR ───────────────────────────────────────────────
    with st.sidebar:
        st.markdown("""
        <div style="text-align:center;padding:12px 0 6px;">
          <div style="font-size:44px;">🎓</div>
          <div style="font-size:16px;font-weight:bold;color:white;margin-top:4px;">SKY Academy AI</div>
          <div style="font-size:9px;color:#555;letter-spacing:1.2px;margin-top:2px;">
            DOCUMENT GENERATOR v3
          </div>
        </div>""", unsafe_allow_html=True)
        st.divider()

        new_key = st.text_input(
            "🔑 PageGrid API Key",
            value=st.session_state.api_key,
            type="password",
            placeholder="sk-pgrid-…",
            help="Get your key at pagegrid.in → Dashboard",
        )
        st.session_state.api_key = new_key
        if new_key.startswith("sk-pgrid-") and "your-key" not in new_key:
            st.markdown('<p style="color:#0da271;font-size:11px;margin-top:-8px;">✅ Key looks valid</p>',
                        unsafe_allow_html=True)
        else:
            st.markdown('<p style="color:#f59e0b;font-size:11px;margin-top:-8px;">⚠️ Enter valid sk-pgrid- key</p>',
                        unsafe_allow_html=True)

        st.session_state.model = st.selectbox(
            "🤖 Model",
            list(AVAILABLE_MODELS.keys()),
            format_func=lambda x: AVAILABLE_MODELS[x],
        )

        st.divider()
        st.markdown(f"""
        <div style="font-size:10px;color:#666;line-height:1.9;">
        📌 <b>Page count tip:</b><br>
        &nbsp; 1 = Single-page cheatsheet<br>
        &nbsp; 3–5 = Standard notes<br>
        &nbsp; 10+ = Full chapter guide<br>
        &nbsp; 20–30 = Chunked auto-split ✅<br><br>
        🔄 <b>Large doc strategy:</b><br>
        &nbsp; Docs &gt; {CHUNK_SIZE} pages are split into<br>
        &nbsp; {CHUNK_SIZE}-page chunks and merged<br>
        &nbsp; automatically. Progress shown live.<br><br>
        🎨 <b>Callout boxes:</b><br>
        &nbsp; 🌟 Most Important Point<br>
        &nbsp; 📝 PYQ Point<br>
        &nbsp; ⚠️ IMP Point<br>
        &nbsp; ⭐ Star Section
        </div>""", unsafe_allow_html=True)

    # ── MAIN LAYOUT ───────────────────────────────────────────
    left, right = st.columns([1, 1], gap="medium")

    with left:
        st.markdown("""
        <div style="background:linear-gradient(135deg,#1a1a2e,#16213e);
                    border-radius:12px 12px 0 0;padding:12px 18px;
                    border:1px solid #2e2e44;border-bottom:none;">
          <span style="color:#e2e8f0;font-weight:bold;font-size:14px;">⚙️ Document Settings</span>
        </div>""", unsafe_allow_html=True)

        with st.container():
            st.markdown('<div style="background:white;padding:16px;border:1px solid #e2e8f0;'
                        'border-radius:0 0 12px 12px;margin-bottom:10px;">',
                        unsafe_allow_html=True)

            input_type = st.radio(
                "📥 Input Type",
                ["📝 Topic Name", "🔗 URL(s)", "📄 Upload File"],
                horizontal=True,
            )

            ref_text  = ""
            topic_val = ""

            if input_type == "📝 Topic Name":
                topic_val = st.text_input(
                    "Topic / Title",
                    placeholder="e.g. India-UK Free Trade Agreement 2025",
                )

            elif input_type == "🔗 URL(s)":
                urls_input = st.text_area(
                    "Enter URL(s) — one per line",
                    placeholder="https://example.com/article",
                    height=80,
                )
                if urls_input.strip():
                    all_urls = [u.strip() for u in urls_input.strip().split("\n") if u.strip()]
                    if st.button("🔍 Scrape URLs Now"):
                        with st.spinner("Scraping…"):
                            scraped = []
                            for u in all_urls:
                                scraped.append(f"--- {u} ---\n{scrape_url(u)}")
                            ref_text = "\n\n".join(scraped)
                            st.session_state["scraped_ref"] = ref_text
                            st.success(f"✅ Scraped {len(all_urls)} URL(s). {len(ref_text)} chars.")
                    ref_text  = st.session_state.get("scraped_ref", "")
                    topic_val = ", ".join(all_urls[:2])

            elif input_type == "📄 Upload File":
                uploaded = st.file_uploader(
                    "Upload .txt or .pdf reference file",
                    type=["txt", "pdf"],
                )
                if uploaded:
                    if uploaded.name.endswith(".txt"):
                        ref_text = uploaded.read().decode("utf-8", errors="ignore")
                    else:
                        try:
                            import io as _io
                            pdf_bytes_raw = uploaded.read()
                            try:
                                from pypdf import PdfReader
                                reader = PdfReader(_io.BytesIO(pdf_bytes_raw))
                                ref_text = "\n".join(p.extract_text() or "" for p in reader.pages)
                            except ImportError:
                                ref_text = "[Install pypdf: pip install pypdf]"
                        except Exception as e:
                            ref_text = f"[File read error: {e}]"
                    st.success(f"✅ Loaded {len(ref_text)} chars.")
                    topic_val = uploaded.name.replace(".txt","").replace(".pdf","")

            st.markdown("---")
            c1, c2, c3 = st.columns(3)
            with c1:
                medium = st.selectbox("🌐 Medium", MEDIUMS)
            with c2:
                n_pages = st.number_input(
                    "📄 Sections",
                    min_value=1, max_value=50,
                    value=5, step=1,
                    help=f"1–50 pages. Docs >{CHUNK_SIZE} pages are auto-chunked.",
                )
            with c3:
                doc_style = st.selectbox("🎨 Style", DOC_STYLES)

            st.markdown("""
            <div style="background:#fff8e7;border:2px solid #f59e0b;border-radius:8px;
                        padding:8px 12px;margin:8px 0 4px;">
              <span style="font-size:11px;font-weight:bold;color:#92400e;">
                ⚡ SPECIAL INSTRUCTIONS (Overrides Everything)
              </span>
            </div>""", unsafe_allow_html=True)
            special_instr = st.text_area(
                "special_instructions_area",
                placeholder="e.g. 'Focus only on APPSC Mains topics' or 'Include Telugu medium table'…",
                height=80,
                label_visibility="collapsed",
                key="special_instr_input",
            )

            st.markdown("</div>", unsafe_allow_html=True)

            # ── Estimated time banner for large docs ──────────
            if n_pages > CHUNK_SIZE:
                n_chunks_est = (n_pages + CHUNK_SIZE - 1) // CHUNK_SIZE
                est_min = n_chunks_est * 30
                est_max = n_chunks_est * 75
                st.info(
                    f"📑 **Large document mode:** {n_pages} pages → "
                    f"{n_chunks_est} chunks × {CHUNK_SIZE} pages each. "
                    f"Estimated time: **{est_min}–{est_max} seconds**."
                )

            gen_disabled = not topic_val.strip() and not ref_text.strip()
            if st.button(
                "🚀 Generate Document",
                use_container_width=True,
                type="primary",
                disabled=gen_disabled,
            ):
                st.session_state.error_msg = ""
                topic_final = topic_val or "Document from reference material"

                # ── Progress widgets (stay visible outside spinner) ──
                prog_bar    = st.progress(0.0)
                status_text = st.empty()

                if n_pages <= CHUNK_SIZE:
                    # ── Single-call path ─────────────────────
                    status_text.markdown("🤖 **Generating content…** (30–60 s)")
                    system_prompt = build_system_prompt(medium, n_pages, doc_style, special_instr)
                    user_prompt   = build_user_prompt(topic_final, ref_text, n_pages, medium, doc_style)
                    data, err = call_ai(
                        user_prompt, system_prompt,
                        st.session_state.model, st.session_state.api_key,
                    )
                    prog_bar.progress(1.0)

                else:
                    # ── Chunked path ─────────────────────────
                    chunk_starts = list(range(0, n_pages, CHUNK_SIZE))
                    n_chunks     = len(chunk_starts)
                    all_pages    = []
                    base_doc     = None
                    err          = ""
                    data         = None

                    for ci, start in enumerate(chunk_starts):
                        end       = min(start + CHUNK_SIZE, n_pages)
                        chunk_sz  = end - start
                        page_from = start + 1
                        page_to   = end

                        prog_bar.progress(ci / n_chunks)
                        status_text.markdown(
                            f"🤖 **Chunk {ci+1} / {n_chunks}** — "
                            f"generating pages {page_from}–{page_to} of {n_pages}…"
                        )

                        sys_p  = build_system_prompt(medium, chunk_sz, doc_style, special_instr)
                        usr_p  = build_chunk_user_prompt(
                            topic_final, ref_text, n_pages,
                            ci, n_chunks, chunk_sz, page_from, page_to,
                            medium, doc_style,
                        )
                        chunk_data, chunk_err = call_ai(
                            usr_p, sys_p,
                            st.session_state.model, st.session_state.api_key,
                        )

                        if chunk_err:
                            err = f"❌ Chunk {ci+1}/{n_chunks} failed: {chunk_err}"
                            break

                        pages_in_chunk = chunk_data.get("pages", [])
                        if not pages_in_chunk:
                            err = f"❌ Chunk {ci+1}/{n_chunks} returned 0 pages."
                            break

                        if ci == 0:
                            base_doc  = chunk_data
                            all_pages = list(pages_in_chunk)
                        else:
                            all_pages.extend(pages_in_chunk)

                        status_text.markdown(
                            f"✅ Chunk {ci+1}/{n_chunks} done "
                            f"({len(all_pages)} pages collected so far)."
                        )

                    if not err:
                        if base_doc is None:
                            err = "❌ No data generated."
                        else:
                            # Fix page numbers & merge
                            for i, p in enumerate(all_pages):
                                p["page_num"] = i + 1
                            base_doc["pages"] = all_pages
                            data = base_doc

                    prog_bar.progress(1.0)

                # ── Render ───────────────────────────────────
                if err:
                    prog_bar.empty()
                    status_text.empty()
                    st.session_state.error_msg = err
                    st.error(err)
                else:
                    status_text.markdown("🎨 **Rendering PDF & DOCX…**")
                    try:
                        pdf_b, docx_b = save_files(data)
                        st.session_state.doc_data   = data
                        st.session_state.pdf_bytes  = pdf_b
                        st.session_state.docx_bytes = docx_b
                        st.session_state.doc_title  = data.get("title", "document")
                        prog_bar.empty()
                        status_text.empty()
                        actual_pages = len(data.get("pages", []))
                        st.success(f"✅ Document generated! ({actual_pages} sections)")
                        st.rerun()
                    except Exception as e:
                        prog_bar.empty()
                        status_text.empty()
                        st.session_state.error_msg = traceback.format_exc()
                        st.error(f"Render error: {e}")

        # ── Regenerate specific page ──────────────────────────
        if st.session_state.doc_data:
            pages_list = st.session_state.doc_data.get("pages", [])
            if pages_list:
                st.markdown("""
                <div style="background:white;border:1px solid #e2e8f0;border-radius:10px;
                            padding:12px 14px;margin-top:8px;">
                  <div style="font-size:12px;font-weight:bold;color:#1a1a2e;margin-bottom:8px;">
                    🔄 Regenerate a Specific Section
                  </div>""", unsafe_allow_html=True)

                page_opts = {
                    f"Section {p['page_num']}: {p['topic_name']}": i
                    for i, p in enumerate(pages_list)
                }
                sel_page_label = st.selectbox(
                    "Select section to regenerate",
                    list(page_opts.keys()),
                    label_visibility="collapsed",
                )
                sel_page_idx = page_opts[sel_page_label]
                regen_instr = st.text_input(
                    "Extra instruction (optional)",
                    placeholder="e.g. Add more tables, add PYQ points…",
                    key="regen_instr",
                )
                if st.button("🔄 Regenerate This Section", use_container_width=True):
                    old_page = pages_list[sel_page_idx]
                    regen_prompt = (
                        f"Regenerate ONLY section {sel_page_idx+1} titled '{old_page['topic_name']}'.\n"
                        f"Return JSON with ONLY the 'pages' array containing ONE page object.\n"
                        f"Medium: {medium}, Style: {doc_style}.\n"
                        f"{'Extra: ' + regen_instr if regen_instr else ''}"
                    )
                    regen_sys = build_system_prompt(medium, 1, doc_style, special_instr)
                    with st.spinner(f"🔄 Regenerating Section {sel_page_idx+1}…"):
                        rdata, rerr = call_ai(
                            regen_prompt, regen_sys,
                            st.session_state.model,
                            st.session_state.api_key,
                        )
                    if rerr:
                        st.error(rerr)
                    else:
                        new_pages = rdata.get("pages", [])
                        if new_pages:
                            new_doc  = copy.deepcopy(st.session_state.doc_data)
                            new_page = new_pages[0]
                            new_page["page_num"] = sel_page_idx + 1
                            new_doc["pages"][sel_page_idx] = new_page
                            with st.spinner("🎨 Re-rendering…"):
                                pb, db = save_files(new_doc)
                                st.session_state.doc_data   = new_doc
                                st.session_state.pdf_bytes  = pb
                                st.session_state.docx_bytes = db
                            st.success(f"✅ Section {sel_page_idx+1} regenerated!")
                            st.rerun()
                        else:
                            st.error("No section returned from AI.")

                st.markdown("</div>", unsafe_allow_html=True)

    # ── RIGHT — PREVIEW + DOWNLOAD ────────────────────────────
    with right:
        doc_info = ""
        if st.session_state.doc_data:
            np2 = len(st.session_state.doc_data.get("pages", []))
            doc_info = f"<span style='color:#0da271;font-size:11px;'>{np2} sections ready</span>"

        st.markdown(f"""
        <div style="background:linear-gradient(135deg,#1a1a2e,#16213e);
                    border-radius:12px 12px 0 0;padding:12px 18px;
                    display:flex;justify-content:space-between;align-items:center;
                    border:1px solid #2e2e44;border-bottom:none;">
          <span style="color:#e2e8f0;font-weight:bold;font-size:14px;">📄 Document Preview</span>
          {doc_info}
        </div>""", unsafe_allow_html=True)

        preview_html = render_html_preview(st.session_state.doc_data)
        st.markdown(
            f'<div style="background:white;border:1px solid #e2e8f0;'
            f'height:460px;overflow-y:auto;padding:14px;">'
            f'{preview_html}</div>',
            unsafe_allow_html=True,
        )

        st.markdown(
            '<div style="background:white;border:1px solid #e2e8f0;'
            'border-radius:0 0 12px 12px;padding:10px 14px;">',
            unsafe_allow_html=True,
        )

        d1, d2, d3 = st.columns([1, 1, 1])
        safe_title = re.sub(r"[^\w\-]", "_",
                     st.session_state.doc_title or "SKY_Academy_Notes")[:40]

        with d1:
            if st.session_state.pdf_bytes:
                st.download_button(
                    label="📥 Download PDF",
                    data=st.session_state.pdf_bytes,
                    file_name=f"{safe_title}.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                    type="primary",
                )
            else:
                st.button("📥 Download PDF", disabled=True, use_container_width=True)

        with d2:
            if st.session_state.docx_bytes:
                st.download_button(
                    label="📝 Download DOCX",
                    data=st.session_state.docx_bytes,
                    file_name=f"{safe_title}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                )
            else:
                st.button("📝 Download DOCX", disabled=True, use_container_width=True)

        with d3:
            if st.session_state.doc_data:
                if st.button("🗑️ Clear / New", use_container_width=True):
                    for k in ("doc_data","pdf_bytes","docx_bytes","doc_title","scraped_ref"):
                        st.session_state[k] = None if k != "scraped_ref" else ""
                    st.session_state.error_msg = ""
                    st.rerun()
            else:
                st.button("🗑️ Clear / New", disabled=True, use_container_width=True)

        st.markdown("</div>", unsafe_allow_html=True)

        if st.session_state.error_msg:
            with st.expander("❌ Error Details", expanded=True):
                st.code(st.session_state.error_msg)

        if st.session_state.doc_data:
            pages2   = st.session_state.doc_data.get("pages", [])
            n_tables = sum(1 for p in pages2 for e in p.get("elements",[]) if e.get("type") == "table")
            n_charts = sum(1 for p in pages2 for e in p.get("elements",[]) if e.get("type") in ("bar_chart","pie_chart"))
            n_elems  = sum(len(p.get("elements",[])) for p in pages2)
            n_call   = sum(1 for p in pages2 for e in p.get("elements",[])
                          if e.get("type") in ("most_important","pyq_point","imp_point","star_section"))

            st.markdown(f"""
            <div style="display:flex;gap:6px;margin-top:10px;">
              <div style="flex:1;background:#e8f4fd;border:1px solid #bfdbfe;
                          padding:9px;border-radius:10px;text-align:center;">
                <div style="font-size:18px;font-weight:bold;color:#1a73e8;">{len(pages2)}</div>
                <div style="font-size:9px;color:#64748b;">Sections</div>
              </div>
              <div style="flex:1;background:#f0fdf4;border:1px solid #86efac;
                          padding:9px;border-radius:10px;text-align:center;">
                <div style="font-size:18px;font-weight:bold;color:#0da271;">{n_tables}</div>
                <div style="font-size:9px;color:#64748b;">Tables</div>
              </div>
              <div style="flex:1;background:#fff7ed;border:1px solid #fed7aa;
                          padding:9px;border-radius:10px;text-align:center;">
                <div style="font-size:18px;font-weight:bold;color:#f59e0b;">{n_charts}</div>
                <div style="font-size:9px;color:#64748b;">Charts</div>
              </div>
              <div style="flex:1;background:#fff5f5;border:1px solid #fca5a5;
                          padding:9px;border-radius:10px;text-align:center;">
                <div style="font-size:18px;font-weight:bold;color:#e53e3e;">{n_call}</div>
                <div style="font-size:9px;color:#64748b;">Callouts</div>
              </div>
              <div style="flex:1;background:#faf5ff;border:1px solid #d8b4fe;
                          padding:9px;border-radius:10px;text-align:center;">
                <div style="font-size:18px;font-weight:bold;color:#7c3aed;">{n_elems}</div>
                <div style="font-size:9px;color:#64748b;">Elements</div>
              </div>
            </div>""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════
if __name__ == "__main__":
    main()
