"""Cancer research critical-review app.

Run locally:
    streamlit run app.py

Provide an OpenAI or Anthropic API key in the sidebar, an environment
variable, or Streamlit secrets. Never commit API keys to the repository.
"""

from __future__ import annotations

import html
import os
import re
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Optional

import streamlit as st
from anthropic import Anthropic
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from openai import OpenAI
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    Paragraph,
    SimpleDocTemplate,
    Spacer,
)


APP_TITLE = "Cancer Research — Critical Reviewer"

REVIEWER_INSTRUCTIONS = """
You are a rigorous, skeptical scientific peer reviewer specializing in cancer
research, experimental design, and biostatistics. Review the submitted material
constructively but do not flatter the author or assume their claims are correct.

Review the material provided, not an imagined study. Do not invent data,
references, statistical results, or methodological details. If information is
missing, clearly say what is missing and how it affects interpretation. Do not
claim to have independently verified calculations unless the necessary data and
assumptions are supplied. Do not infer patient-specific treatment advice.

Assess, where relevant:
- Whether the hypothesis is specific, falsifiable, and aligned with the design.
- Experimental and clinical design, controls, inclusion/exclusion criteria,
  randomization, blinding, batch effects, and reproducibility.
- Sample-size rationale, statistical power, effect-size assumptions, and
  independent biological versus technical replicates.
- Whether the chosen statistical test/model fits the outcome, design,
  distribution, and dependency structure.
- P-values, confidence intervals, effect sizes, multiple testing, post-hoc
  analyses, missing data, outliers, and potential p-hacking.
- Endpoint definitions, confounding, bias, validation, and limitations.
- Cancer-specific issues such as model relevance, tumor heterogeneity, cell-line
  authentication, treatment dose/timing, and translational claims, when relevant.

Use this structure:
1. Overall assessment
2. Major concerns (ranked by severity)
3. Statistical review
4. Methodological and cancer-specific review
5. Required revisions / analyses
6. Minor comments
7. Information needed before a reliable assessment

For each major concern, explain why it matters and give a specific remedy. Be
direct, precise, and scientifically fair. Distinguish fatal limitations from
fixable issues. If a concern cannot be assessed from the submitted text, state
that explicitly. This is a research-review aid, not a clinical decision tool.
"""


def get_saved_secret(name: str) -> str:
    """Read a key from environment variables or Streamlit secrets."""
    value = os.getenv(name, "")
    if value:
        return value

    try:
        return str(st.secrets.get(name, ""))
    except Exception:
        # Streamlit secrets may be unavailable during local development.
        return ""


def call_openai(model: str, api_key: str, research_text: str) -> str:
    """Submit the text to OpenAI and return the review."""
    client = OpenAI(api_key=api_key)
    response = client.chat.completions.create(
        model=model,
        temperature=0.2,
        messages=[
            {"role": "system", "content": REVIEWER_INSTRUCTIONS},
            {
                "role": "user",
                "content": (
                    "Critically review the following cancer research material. "
                    "Do not assume missing details.\n\n"
                    f"<research_material>\n{research_text}\n</research_material>"
                ),
            },
        ],
    )
    result = response.choices[0].message.content
    if not result:
        raise RuntimeError("The AI provider returned an empty review.")
    return result


def call_anthropic(model: str, api_key: str, research_text: str) -> str:
    """Submit the text to Anthropic and return the review."""
    client = Anthropic(api_key=api_key)
    response = client.messages.create(
        model=model,
        max_tokens=5000,
        temperature=0.2,
        system=REVIEWER_INSTRUCTIONS,
        messages=[
            {
                "role": "user",
                "content": (
                    "Critically review the following cancer research material. "
                    "Do not assume missing details.\n\n"
                    f"<research_material>\n{research_text}\n</research_material>"
                ),
            }
        ],
    )
    text_parts = [
        block.text for block in response.content
        if getattr(block, "type", None) == "text"
    ]
    result = "\n".join(text_parts).strip()
    if not result:
        raise RuntimeError("The AI provider returned an empty review.")
    return result


def add_report_content(doc: Document, title: str, source: str, review: str) -> None:
    """Add the source text and review to a formatted Word document."""
    doc.add_heading(title, level=0)
    doc.add_paragraph(
        f"Generated: {datetime.now().astimezone().strftime('%Y-%m-%d %H:%M %Z')}"
    )
    doc.add_paragraph(
        "AI-assisted research review. Verify all statistical and scientific "
        "claims independently."
    )

    doc.add_heading("Submitted research material", level=1)
    for line in source.splitlines():
        if line.strip():
            doc.add_paragraph(line)
        else:
            doc.add_paragraph("")

    doc.add_heading("Critical review", level=1)
    for line in review.splitlines():
        clean_line = line.strip()
        if not clean_line:
            continue
        if clean_line.startswith("### "):
            doc.add_heading(clean_line[4:], level=3)
        elif clean_line.startswith("## "):
            doc.add_heading(clean_line[3:], level=2)
        elif clean_line.startswith("# "):
            doc.add_heading(clean_line[2:], level=2)
        elif re.match(r"^[-*]\s+", clean_line):
            doc.add_paragraph(re.sub(r"^[-*]\s+", "", clean_line), style="List Bullet")
        elif re.match(r"^\d+[.)]\s+", clean_line):
            doc.add_paragraph(
                re.sub(r"^\d+[.)]\s+", "", clean_line),
                style="List Number",
            )
        else:
            doc.add_paragraph(clean_line)


def make_docx(source: str, review: str) -> bytes:
    """Create a downloadable Word report."""
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10)
    normal.font.color.rgb = RGBColor(40, 40, 40)

    add_report_content(doc, "Cancer Research Critical Review", source, review)

    output = BytesIO()
    doc.save(output)
    return output.getvalue()


def find_unicode_font() -> Optional[tuple[str, str]]:
    """Find a Unicode font for PDF output, if one is installed."""
    candidates = [
        (
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        ),
        (
            "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
            "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf",
        ),
        (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"),
        (
            "/System/Library/Fonts/Supplemental/Arial.ttf",
            "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        ),
    ]
    for regular, bold in candidates:
        if Path(regular).is_file() and Path(bold).is_file():
            return regular, bold
    return None


def markdown_to_pdf_flowables(text: str, body_style, heading_style, bullet_style):
    """Convert basic Markdown headings and lists to ReportLab flowables."""
    flowables = []
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped:
            flowables.append(Spacer(1, 4))
            continue

        if stripped.startswith("### "):
            flowables.append(Paragraph(_safe_inline(stripped[4:]), heading_style))
        elif stripped.startswith("## "):
            flowables.append(Paragraph(_safe_inline(stripped[3:]), heading_style))
        elif stripped.startswith("# "):
            flowables.append(Paragraph(_safe_inline(stripped[2:]), heading_style))
        elif re.match(r"^[-*]\s+", stripped):
            item = re.sub(r"^[-*]\s+", "", stripped)
            flowables.append(Paragraph("&#8226;&nbsp; " + _safe_inline(item), bullet_style))
        elif re.match(r"^\d+[.)]\s+", stripped):
            flowables.append(Paragraph(_safe_inline(stripped), bullet_style))
        else:
            flowables.append(Paragraph(_safe_inline(stripped), body_style))
    return flowables


def _safe_inline(text: str) -> str:
    """Escape user/model text before placing it in a ReportLab Paragraph."""
    escaped = html.escape(text, quote=False)
    # Preserve simple bold Markdown without allowing arbitrary HTML.
    escaped = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", escaped)
    return escaped


def make_pdf(source: str, review: str) -> bytes:
    """Create a downloadable PDF report."""
    output = BytesIO()
    doc = SimpleDocTemplate(
        output,
        pagesize=A4,
        rightMargin=20 * mm,
        leftMargin=20 * mm,
        topMargin=18 * mm,
        bottomMargin=18 * mm,
        title="Cancer Research Critical Review",
        author="AI-assisted research review",
    )

    font_pair = find_unicode_font()
    if font_pair:
        regular_path, bold_path = font_pair
        pdfmetrics.registerFont(TTFont("ReviewSans", regular_path))
        pdfmetrics.registerFont(TTFont("ReviewSans-Bold", bold_path))
        font_name = "ReviewSans"
        bold_name = "ReviewSans-Bold"
    else:
        # Helvetica is a safe fallback, but may not support all Unicode characters.
        font_name = "Helvetica"
        bold_name = "Helvetica-Bold"

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Title"],
        fontName=bold_name,
        fontSize=20,
        leading=25,
        textColor=colors.HexColor("#17365D"),
        alignment=TA_LEFT,
        spaceAfter=8,
    )
    heading_style = ParagraphStyle(
        "SectionHeading",
        parent=styles["Heading2"],
        fontName=bold_name,
        fontSize=13,
        leading=17,
        textColor=colors.HexColor("#17365D"),
        spaceBefore=10,
        spaceAfter=5,
    )
    body_style = ParagraphStyle(
        "ReportBody",
        parent=styles["BodyText"],
        fontName=font_name,
        fontSize=9.5,
        leading=13,
        spaceAfter=5,
        wordWrap="CJK",
    )
    bullet_style = ParagraphStyle(
        "ReportBullet",
        parent=body_style,
        leftIndent=12,
        firstLineIndent=0,
        spaceAfter=4,
    )

    story = [
        Paragraph("Cancer Research Critical Review", title_style),
        Paragraph(
            "Generated: "
            + html.escape(datetime.now().astimezone().strftime("%Y-%m-%d %H:%M %Z")),
            body_style,
        ),
        Paragraph(
            "AI-assisted research review. Verify all statistical and scientific "
            "claims independently.",
            body_style,
        ),
        Spacer(1, 8),
        Paragraph("Submitted research material", heading_style),
    ]
    story.extend(markdown_to_pdf_flowables(source, body_style, heading_style, bullet_style))
    story.extend(
        [
            Spacer(1, 8),
            Paragraph("Critical review", heading_style),
        ]
    )
    story.extend(markdown_to_pdf_flowables(review, body_style, heading_style, bullet_style))

    doc.build(story)
    return output.getvalue()


# ------------------------------ Streamlit UI ------------------------------

st.set_page_config(page_title=APP_TITLE, page_icon="🔬", layout="wide")
st.title("🔬 Cancer Research Critical Reviewer")
st.write(
    "Gipoteza, eksperimental dizayn yoki statistik hisob-kitoblaringizni kiriting. "
    "AI ularni tanqidiy ko‘rib chiqib, Word va PDF hisobotlarini tayyorlaydi."
)
st.warning(
    "Maxfiy yoki bemorni aniqlashi mumkin bo‘lgan ma’lumotlarni kiritmang. "
    "Natijalar AI tomonidan yaratiladi va mustaqil tekshirilishi kerak."
)

with st.sidebar:
    st.header("AI sozlamalari")
    provider = st.selectbox("AI provayderi", ["OpenAI", "Anthropic"])

    if provider == "OpenAI":
        model = st.text_input("Model", value="gpt-4o-mini")
        api_key = st.text_input(
            "OpenAI API kaliti",
            value=get_saved_secret("OPENAI_API_KEY"),
            type="password",
            help="Kalitni kiritish ixtiyoriy: OPENAI_API_KEY env yoki Streamlit secrets ham ishlaydi.",
        )
    else:
        model = st.text_input("Model", value="claude-3-5-sonnet-latest")
        api_key = st.text_input(
            "Anthropic API kaliti",
            value=get_saved_secret("ANTHROPIC_API_KEY"),
            type="password",
            help="Kalitni kiritish ixtiyoriy: ANTHROPIC_API_KEY env yoki Streamlit secrets ham ishlaydi.",
        )

research_text = st.text_area(
    "Tadqiqot materiali",
    height=300,
    placeholder=(
        "Masalan: gipoteza, model/hujayra liniyasi, guruhlar, namuna hajmi, "
        "asosiy endpoint, statistik test, p-qiymat va hisoblash taxminlari..."
    ),
)

if st.button("Tanqidiy taqriz yaratish", type="primary", use_container_width=True):
    if not research_text.strip():
        st.error("Avval tadqiqot matnini kiriting.")
    elif not api_key.strip():
        st.error(
            "API kaliti kiritilmagan. Kalitni yon panelga kiriting yoki "
            "environment variable / Streamlit secrets sozlang."
        )
    else:
        with st.spinner("Taqriz hazırlanmoqda..."):
            try:
                if provider == "OpenAI":
                    review = call_openai(model.strip(), api_key.strip(), research_text.strip())
                else:
                    review = call_anthropic(
                        model.strip(), api_key.strip(), research_text.strip()
                    )

                st.session_state["review"] = review
                st.session_state["review_source"] = research_text.strip()
                st.session_state["review_provider"] = provider
                st.session_state["review_model"] = model.strip()
                st.success("Taqriz tayyor.")
            except Exception as exc:
                # Avoid printing API keys or request payloads in the UI.
                st.error(f"AI so‘rovi bajarilmadi: {exc}")

if st.session_state.get("review"):
    st.subheader("AI taqrizi")
    st.caption(
        f"Provayder: {st.session_state.get('review_provider', '')} · "
        f"Model: {st.session_state.get('review_model', '')}"
    )
    st.markdown(st.session_state["review"])

    st.subheader("Hisobotni yuklab olish")
    col_docx, col_pdf = st.columns(2)

    with col_docx:
        st.download_button(
            "Word (.docx) yuklab olish",
            data=make_docx(
                st.session_state["review_source"],
                st.session_state["review"],
            ),
            file_name="cancer_research_critical_review.docx",
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "wordprocessingml.document"
            ),
            use_container_width=True,
        )

    with col_pdf:
        st.download_button(
            "PDF (.pdf) yuklab olish",
            data=make_pdf(
                st.session_state["review_source"],
                st.session_state["review"],
            ),
            file_name="cancer_research_critical_review.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
