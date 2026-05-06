# FULL REPLACEMENT app.py

````python
import streamlit as st
import anthropic
import json
import re
import time
import gc
import traceback
import requests
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

from io import BytesIO
from bs4 import BeautifulSoup
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib import colors
from docx import Document
from typing import Optional, Tuple

# ============================================================
# CONFIG
# ============================================================

PAGEGRID_BASE_URL = "https://api.pagegrid.in"
DEFAULT_MODEL = "claude-sonnet-4-6"
MAX_RETRIES = 6
MAX_TOKENS = 3500
REQUEST_TIMEOUT = 180

# ============================================================
# PAGE PROMPT
# ============================================================


def build_system_prompt(medium, style, special=""):

    lang = ""

    if medium == "Telugu":
        lang = """
ALL CONTENT MUST BE IN TELUGU SCRIPT.
USE CLEAN NATURAL TELUGU.
"""

    return f"""
You are SKY Academy professional notes generator.

{lang}

STYLE:
{style}

SPECIAL:
{special}

IMPORTANT:
Generate ONLY ONE PAGE.

Return ONLY valid JSON.

FORMAT:
{{
  "title":"...",
  "pages":[
    {{
      "page_num":1,
      "topic_name":"...",
      "elements":[
        {{"type":"paragraph","text":"..."}},
        {{"type":"bullets","title":"...","items":["...","..."]}},
        {{"type":"table","title":"...","headers":["A","B"],"rows":[["1","2"]]}},
        {{"type":"most_important","text":"..."}},
        {{"type":"infobox_static_gk","items":["...","..."]}}
      ]
    }}
  ]
}}
"""

# ============================================================
# SAFE JSON EXTRACTION
# ============================================================


def extract_json_safely(text):

    start = text.find("{")

    if start == -1:
        return None

    stack = 0

    for i in range(start, len(text)):

        if text[i] == "{":
            stack += 1

        elif text[i] == "}":
            stack -= 1

            if stack == 0:
                try:
                    return json.loads(text[start:i+1])
                except:
                    return None

    return None

# ============================================================
# VALIDATION
# ============================================================


def validate_page(data, page_no):

    if not isinstance(data, dict):
        return None

    pages = data.get("pages", [])

    if not pages:
        return None

    page = pages[0]

    if "elements" not in page:
        page["elements"] = []

    page["page_num"] = page_no

    return page

# ============================================================
# AI CALL
# ============================================================


def call_ai(api_key, model, system_prompt, user_prompt):

    client = anthropic.Anthropic(
        api_key=api_key,
        base_url=PAGEGRID_BASE_URL,
        timeout=REQUEST_TIMEOUT
    )

    last_error = ""

    for attempt in range(MAX_RETRIES):

        try:

            response = client.messages.create(
                model=model,
                max_tokens=MAX_TOKENS,
                temperature=0.4,
                system=system_prompt,
                messages=[
                    {
                        "role": "user",
                        "content": user_prompt
                    }
                ]
            )

            raw = response.content[0].text

            raw = raw.replace("```json", "")
            raw = raw.replace("```", "")

            data = extract_json_safely(raw)

            if not data:
                raise Exception("JSON extraction failed")

            return data, ""

        except anthropic.APIStatusError as e:

            last_error = str(e)

            if e.status_code not in [500, 502, 503, 504, 529]:
                return None, str(e)

        except Exception as e:
            last_error = str(e)

        wait_time = min(2 ** attempt, 40)

        time.sleep(wait_time)

    return None, last_error

# ============================================================
# LARGE DOCUMENT GENERATION
# ============================================================


def generate_large_document(
    topic,
    total_pages,
    api_key,
    model,
    medium,
    style,
    special
):

    all_pages = []

    progress = st.progress(0)
    status = st.empty()

    for page_no in range(1, total_pages + 1):

        status.info(f"Generating page {page_no}/{total_pages}")

        system_prompt = build_system_prompt(
            medium=medium,
            style=style,
            special=special
        )

        user_prompt = f"""
Generate ONLY page {page_no}.

TOPIC:
{topic}
"""

        data, err = call_ai(
            api_key=api_key,
            model=model,
            system_prompt=system_prompt,
            user_prompt=user_prompt
        )

        if err:
            st.warning(f"Page {page_no} failed: {err}")
            continue

        page = validate_page(data, page_no)

        if page:
            all_pages.append(page)

        progress.progress(page_no / total_pages)

        gc.collect()

    status.success("Generation completed")

    return {
        "title": topic,
        "pages": all_pages
    }

# ============================================================
# PDF GENERATOR
# ============================================================


def generate_pdf(doc_data):

    buffer = BytesIO()

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=1.5 * cm,
        rightMargin=1.5 * cm,
        topMargin=1.5 * cm,
        bottomMargin=1.5 * cm,
    )

    styles = getSampleStyleSheet()

    story = []

    title = doc_data.get("title", "Document")

    story.append(Paragraph(f"<b>{title}</b>", styles['Title']))
    story.append(Spacer(1, 12))

    for page in doc_data.get("pages", []):

        topic = page.get("topic_name", "Topic")

        story.append(Paragraph(f"<b>{topic}</b>", styles['Heading2']))
        story.append(Spacer(1, 8))

        for elem in page.get("elements", []):

            etype = elem.get("type", "")

            if etype == "paragraph":
                story.append(Paragraph(elem.get("text", ""), styles['BodyText']))
                story.append(Spacer(1, 6))

            elif etype == "bullets":

                story.append(Paragraph(
                    f"<b>{elem.get('title', '')}</b>",
                    styles['Heading4']
                ))

                for item in elem.get("items", []):
                    story.append(Paragraph(f"• {item}", styles['BodyText']))

                story.append(Spacer(1, 6))

            elif etype == "most_important":

                txt = elem.get("text", "")

                story.append(
                    Paragraph(
                        f"<font color='red'><b>IMPORTANT:</b> {txt}</font>",
                        styles['BodyText']
                    )
                )

                story.append(Spacer(1, 6))

            elif etype == "infobox_static_gk":

                story.append(Paragraph(
                    "<b>Static GK</b>",
                    styles['Heading4']
                ))

                for item in elem.get("items", []):
                    story.append(Paragraph(f"• {item}", styles['BodyText']))

                story.append(Spacer(1, 6))

        story.append(PageBreak())

    doc.build(story)

    buffer.seek(0)

    return buffer.read()

# ============================================================
# DOCX GENERATOR
# ============================================================


def generate_docx(doc_data):

    doc = Document()

    doc.add_heading(doc_data.get("title", "Document"), level=1)

    for page in doc_data.get("pages", []):

        doc.add_heading(page.get("topic_name", "Topic"), level=2)

        for elem in page.get("elements", []):

            etype = elem.get("type", "")

            if etype == "paragraph":
                doc.add_paragraph(elem.get("text", ""))

            elif etype == "bullets":

                doc.add_heading(elem.get("title", ""), level=3)

                for item in elem.get("items", []):
                    doc.add_paragraph(item, style='List Bullet')

            elif etype == "most_important":
                p = doc.add_paragraph()
                r = p.add_run(elem.get("text", ""))
                r.bold = True

            elif etype == "infobox_static_gk":

                doc.add_heading("Static GK", level=3)

                for item in elem.get("items", []):
                    doc.add_paragraph(item, style='List Bullet')

    buffer = BytesIO()

    doc.save(buffer)

    buffer.seek(0)

    return buffer.read()

# ============================================================
# URL SCRAPER
# ============================================================


def scrape_url(url):

    try:

        r = requests.get(
            url,
            timeout=15,
            headers={
                "User-Agent": "Mozilla/5.0"
            }
        )

        soup = BeautifulSoup(r.text, 'html.parser')

        for tag in soup(['script', 'style']):
            tag.decompose()

        text = soup.get_text('\n')

        return text[:12000]

    except Exception as e:
        return str(e)

# ============================================================
# STREAMLIT UI
# ============================================================


st.set_page_config(
    page_title="SKY Academy AI",
    layout="wide"
)

st.title("SKY Academy AI Document Generator")

api_key = st.sidebar.text_input(
    "PageGrid API Key",
    type="password"
)

model = st.sidebar.selectbox(
    "Model",
    [
        "claude-sonnet-4-6",
        "claude-opus-4-6",
        "claude-haiku-4-5"
    ]
)

medium = st.sidebar.selectbox(
    "Medium",
    ["English", "Telugu"]
)

style = st.sidebar.selectbox(
    "Style",
    [
        "Current Affairs",
        "Concept Notes",
        "Quick Revision",
        "Textbook Style"
    ]
)

pages = st.sidebar.slider(
    "Pages",
    1,
    50,
    10
)

special = st.sidebar.text_area(
    "Special Instructions"
)

topic = st.text_input(
    "Topic"
)

if st.button("Generate Document"):

    if not api_key:
        st.error("Enter API key")
        st.stop()

    if not topic:
        st.error("Enter topic")
        st.stop()

    try:

        doc_data = generate_large_document(
            topic=topic,
            total_pages=pages,
            api_key=api_key,
            model=model,
            medium=medium,
            style=style,
            special=special
        )

        st.success("Document generated successfully")

        pdf_bytes = generate_pdf(doc_data)
        docx_bytes = generate_docx(doc_data)

        st.download_button(
            "Download PDF",
            pdf_bytes,
            file_name="sky_notes.pdf",
            mime="application/pdf"
        )

        st.download_button(
            "Download DOCX",
            docx_bytes,
            file_name="sky_notes.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

        st.json(doc_data)

    except Exception as e:

        st.error(str(e))

        st.code(traceback.format_exc())
````
