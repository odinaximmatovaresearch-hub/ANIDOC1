from __future__ import annotations

import os
import sqlite3
from pathlib import Path

import bcrypt
import pandas as pd
import streamlit as st
from docx import Document
from openai import OpenAI
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from openpyxl import Workbook


APP_TITLE = "OncoResearch Hub"


def db_path() -> str:
    configured = os.getenv("ONCORESEARCH_DB", "").strip()

    if configured:
        path = Path(configured)
    elif Path("/mount/data").is_dir():
        path = Path("/mount/data/research_platform.db")
    else:
        path = Path("research_platform.db")

    path.parent.mkdir(parents=True, exist_ok=True)
    return str(path)


DATABASE_PATH = db_path()


def connect_db() -> sqlite3.Connection:
    connection = sqlite3.connect(DATABASE_PATH, timeout=30)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.execute("PRAGMA busy_timeout = 30000")
    return connection


def initialize_database() -> None:
    with connect_db() as connection:
        connection.executescript(
            """
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL UNIQUE COLLATE NOCASE,
                password_hash BLOB NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS analyses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                version INTEGER NOT NULL,
                title TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL DEFAULT '',
                inputs_json TEXT NOT NULL DEFAULT '{}',
                metrics_json TEXT NOT NULL DEFAULT '{}',
                critique TEXT NOT NULL DEFAULT '',
                ai_provider TEXT NOT NULL DEFAULT '',
                ai_model TEXT NOT NULL DEFAULT '',
                FOREIGN KEY (user_id)
                    REFERENCES users(id) ON DELETE CASCADE,
                UNIQUE (user_id, version)
            );

            CREATE TABLE IF NOT EXISTS audit_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                analysis_id INTEGER,
                event_type TEXT NOT NULL,
                details TEXT,
                created_at TEXT NOT NULL,
                FOREIGN KEY (user_id)
                    REFERENCES users(id) ON DELETE CASCADE,
                FOREIGN KEY (analysis_id)
                    REFERENCES analyses(id) ON DELETE SET NULL
            );
            """
        )

        columns = {
            row["name"]
            for row in connection.execute(
                "PRAGMA table_info(analyses)"
            ).fetchall()
        }

        required_columns = {
            "title": "TEXT NOT NULL DEFAULT ''",
            "created_at": "TEXT NOT NULL DEFAULT ''",
            "inputs_json": "TEXT NOT NULL DEFAULT '{}'",
            "metrics_json": "TEXT NOT NULL DEFAULT '{}'",
            "critique": "TEXT NOT NULL DEFAULT ''",
            "ai_provider": "TEXT NOT NULL DEFAULT ''",
            "ai_model": "TEXT NOT NULL DEFAULT ''",
        }

        for name, definition in required_columns.items():
            if name not in columns:
                connection.execute(
                    f"ALTER TABLE analyses "
                    f"ADD COLUMN {name} {definition}"
                )


def utc_now() -> str:
    from datetime import datetime, timezone
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def register_user(username: str, password: str) -> tuple[bool, str]:
    username = username.strip()

    if len(username) < 3 or len(username) > 32:
        return False, "Username 3–32 belgidan iborat bo‘lishi kerak."

    if len(password) < 12:
        return False, "Parol kamida 12 belgidan iborat bo‘lishi kerak."

    password_bytes = password.encode("utf-8")
    if len(password_bytes) > 72:
        return False, "Parol 72 baytdan oshmasligi kerak."

    password_hash = bcrypt.hashpw(password_bytes, bcrypt.gensalt())

    try:
        with connect_db() as connection:
            connection.execute(
                """
                INSERT INTO users(username, password_hash, created_at)
                VALUES (?, ?, ?)
                """,
                (username, password_hash, utc_now()),
            )
        return True, "Hisob yaratildi."
    except sqlite3.IntegrityError:
        return False, "Bu username band."


def authenticate_user(username: str, password: str) -> int | None:
    with connect_db() as connection:
        row = connection.execute(
            """
            SELECT id, password_hash
            FROM users
            WHERE username = ?
            """,
            (username.strip(),),
        ).fetchone()

    if row is None:
        bcrypt.checkpw(password.encode("utf-8"), bcrypt.gensalt())
        return None

    try:
        matches = bcrypt.checkpw(
            password.encode("utf-8"),
            row["password_hash"],
        )
    except (TypeError, ValueError):
        return None

    return int(row["id"]) if matches else None


def save_analysis(
    user_id: int,
    title: str,
    inputs: dict,
    metrics: dict,
    critique: str,
    provider: str,
    model: str,
) -> int:
    with connect_db() as connection:
        version_row = connection.execute(
            """
            SELECT COALESCE(MAX(version), 0) + 1 AS next_version
            FROM analyses
            WHERE user_id = ?
            """,
            (user_id,),
        ).fetchone()

        version = int(version_row["next_version"])

        cursor = connection.execute(
            """
            INSERT INTO analyses(
                user_id,
                version,
                title,
                created_at,
                inputs_json,
                metrics_json,
                critique,
                ai_provider,
                ai_model
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                user_id,
                version,
                title,
                utc_now(),
                json.dumps(inputs, ensure_ascii=False),
                json.dumps(metrics, ensure_ascii=False),
                critique,
                provider,
                model,
            ),
        )

        return int(cursor.lastrowid)


def list_analyses(user_id: int) -> list[sqlite3.Row]:
    with connect_db() as connection:
        return list(
            connection.execute(
                """
                SELECT *
                FROM analyses
                WHERE user_id = ?
                ORDER BY version DESC
                """,
                (user_id,),
            ).fetchall()
        )


def get_openai_key() -> str:
    value = os.getenv("OPENAI_API_KEY", "").strip()
    if value:
        return value

    try:
        return str(st.secrets.get("OPENAI_API_KEY", "")).strip()
    except Exception:
        return ""


def request_openai_review(
    api_key: str,
    model: str,
    text: str,
) -> str:
    client = OpenAI(api_key=api_key)

    system_prompt = """
You are a rigorous oncology research peer reviewer.

Do not agree blindly. Identify methodological and statistical flaws.
Do not invent data or references.

Return exactly these sections:
1. Critical Flaws & Safety Alerts
2. Cross-Module Consistency Check
3. Required Protocol Corrections
4. Next-Step Experimental Roadmap
"""

    response = client.chat.completions.create(
        model=model,
        temperature=0.1,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": text},
        ],
    )

    return response.choices[0].message.content.strip()


def make_word_report(
    title: str,
    source_text: str,
    critique: str,
) -> bytes:
    document = Document()
    document.add_heading(title, level=0)
    document.add_heading("Submitted Research", level=1)
    document.add_paragraph(source_text)
    document.add_heading("Critical Review", level=1)

    for line in critique.splitlines():
        line = line.strip()
        if line:
            document.add_paragraph(line)

    output = BytesIO()
    document.save(output)
    return output.getvalue()


def make_pdf_report(
    title: str,
    source_text: str,
    critique: str,
) -> bytes:
    output = BytesIO()
    pdf = canvas.Canvas(output, pagesize=A4)
    width, height = A4

    y = height - 50
    pdf.setFont("Helvetica-Bold", 16)
    pdf.drawString(50, y, title)
    y -= 35

    pdf.setFont("Helvetica", 9)

    for line in (source_text + "\n\n" + critique).splitlines():
        if y < 45:
            pdf.showPage()
            pdf.setFont("Helvetica", 9)
            y = height - 50

        pdf.drawString(50, y, line[:100])
        y -= 13

    pdf.save()
    return output.getvalue()


def make_excel_report(
    source_text: str,
    critique: str,
) -> bytes:
    workbook = Workbook()
    source_sheet = workbook.active
    source_sheet.title = "Raw Inputs"
    source_sheet.append(["Input"])
    source_sheet.append([source_text])

    critique_sheet = workbook.create_sheet("AI Critique")
    critique_sheet.append(["Critique"])
    for line in critique.splitlines():
        critique_sheet.append([line])

    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


st.set_page_config(
    page_title=APP_TITLE,
    page_icon="🔬",
    layout="wide",
)

try:
    initialize_database()
except sqlite3.Error:
    st.error("Database unavailable. Check application logs.")
    st.stop()


if "user_id" not in st.session_state:
    st.title("🔬 " + APP_TITLE)

    login_tab, register_tab = st.tabs(
        ["Sign in", "Create account"]
    )

    with login_tab:
        with st.form("login"):
            username = st.text_input("Username")
            password = st.text_input("Password", type="password")
            submitted = st.form_submit_button("Sign in")

        if submitted:
            account_id = authenticate_user(username, password)

            if account_id is None:
                st.error("Invalid username or password.")
            else:
                st.session_state.user_id = account_id
                st.session_state.username = username.strip()
                st.rerun()

    with register_tab:
        with st.form("register"):
            username = st.text_input("New username")
            password = st.text_input(
                "Password",
                type="password",
            )
            confirmation = st.text_input(
                "Confirm password",
                type="password",
            )
            submitted = st.form_submit_button("Create account")

        if submitted:
            if password != confirmation:
                st.error("Passwords do not match.")
            else:
                created, message = register_user(
                    username,
                    password,
                )

                if created:
                    st.success(message)
                else:
                    st.error(message)

    st.stop()


user_id = int(st.session_state.user_id)
username = str(st.session_state.username)


with st.sidebar:
    st.title("OncoResearch Hub")
    st.write(f"Signed in: {username}")

    page = st.radio(
        "Navigation",
        [
            "Overview",
            "AI Oncology Consultant",
            "History & Audit",
        ],
    )

    if st.button("Sign out"):
        st.session_state.clear()
        st.rerun()


if page == "Overview":
    st.title("Project Overview")

    col1, col2, col3 = st.columns(3)
    col1.metric("Modules", "1")
    col2.metric("AI", "OpenAI")
    col3.metric("Exports", "3")

    try:
        analyses = list_analyses(user_id)
    except sqlite3.Error:
        st.error("Cannot read analysis history.")
        analyses = []

    if analyses:
        st.dataframe(
            pd.DataFrame([
                {
                    "Version": row["version"],
                    "Title": row["title"],
                    "Created": row["created_at"],
                    "Provider": row["ai_provider"],
                    "Model": row["ai_model"],
                }
                for row in analyses
            ]),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("No saved analyses.")


elif page == "AI Oncology Consultant":
    st.title("AI Oncology Consultant")

    research_text = st.text_area(
        "Submit hypothesis, experiment or statistical calculation",
        height=300,
    )

    model = st.text_input(
        "OpenAI model",
        value="gpt-4o-mini",
    )

    api_key = get_openai_key()

    if not api_key:
        st.warning(
            "OpenAI API key is not configured."
        )

    if st.button("Generate Critical Review"):
        if not research_text.strip():
            st.error("Enter research material.")
        elif not api_key:
            st.error("Configure OPENAI_API_KEY.")
        else:
            try:
                critique = request_openai_review(
                    api_key,
                    model,
                    research_text,
                )

                st.session_state["critique"] = critique
                st.session_state["source"] = research_text

            except Exception:
                st.error(
                    "AI review could not be completed."
                )

    critique = st.session_state.get("critique")
    source = st.session_state.get("source", "")

    if critique:
        st.markdown(critique)

        col1, col2, col3 = st.columns(3)

        with col1:
            st.download_button(
                "Download Word",
                data=make_word_report(
                    "OncoResearch Hub Critical Review",
                    source,
                    critique,
                ),
                file_name="oncology_review.docx",
                mime=(
                    "application/"
                    "vnd.openxmlformats-officedocument."
                    "wordprocessingml.document"
                ),
            )

        with col2:
            st.download_button(
                "Download PDF",
                data=make_pdf_report(
                    "OncoResearch Hub Critical Review",
                    source,
                    critique,
                ),
                file_name="oncology_review.pdf",
                mime="application/pdf",
            )

        with col3:
            st.download_button(
                "Download Excel",
                data=make_excel_report(
                    source,
                    critique,
                ),
                file_name="oncology_review.xlsx",
                mime=(
                    "application/"
                    "vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
            )

        if st.button("Save analysis"):
            try:
                save_analysis(
                    user_id,
                    "Cancer research critique",
                    {"research_text": source},
                    {},
                    critique,
                    "OpenAI",
                    model,
                )
                st.success("Analysis saved.")
            except sqlite3.Error:
                st.error("Could not save analysis.")


elif page == "History & Audit":
    st.title("History & Audit")

    try:
        analyses = list_analyses(user_id)
    except sqlite3.Error:
        st.error("Cannot read history.")
        analyses = []

    if not analyses:
        st.info("No saved analyses.")
    else:
        st.dataframe(
            pd.DataFrame([
                {
                    "Version": row["version"],
                    "Title": row["title"],
                    "Created": row["created_at"],
                }
                for row in analyses
            ]),
            use_container_width=True,
            hide_index=True,
        )

        selected_version = st.selectbox(
            "Select version",
            [row["version"] for row in analyses],
        )

        selected = next(
            row
            for row in analyses
            if row["version"] == selected_version
        )

        st.json(json.loads(selected["inputs_json"]))
        st.json(json.loads(selected["metrics_json"]))

        if selected["critique"]:
            st.markdown(selected["critique"])
