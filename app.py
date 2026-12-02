#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
OncoResearch AI Co-Pilot Platform
A production‑ready Streamlit application providing:
- Secure multi‑user authentication (bcrypt + SQLite)
- Research workspace with automated calculations (IC50, HED, docking)
- Uncompromising AI scientific reviewer (Groq LLM)
- Interactive 3D molecular viewer (py3Dmol)
- Persistent case & chat history per user
- One‑click export to Word, PDF and Excel
"""

import streamlit as st
import sqlite3
import bcrypt
import pandas as pd
import json
import datetime
import io
import base64
import requests
import py3Dmol
from pathlib import Path
from openai import OpenAI
from docx import Document
from docx.shared import Inches, Pt
from reportlab.lib.pagesizes import LETTER
from reportlab.pdfgen import canvas
from reportlab.lib.units import inch

# ----------------------------------------------------------------------
# -------------------------- Configuration -----------------------------
# ----------------------------------------------------------------------
DB_PATH = "research_platform.db"
GROQ_BASE_URL = "https://api.groq.com/openai/v1"
GROQ_MODEL = "qwen/qwen3.8-27b"

# ----------------------------------------------------------------------
# -------------------------- Database Helpers ---------------------------
# ----------------------------------------------------------------------
def get_connection():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    """Create tables if they do not exist."""
    conn = get_connection()
    cur = conn.cursor()
    # Users
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash BLOB NOT NULL
        )
        """
    )
    # Cases
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS cases (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            title TEXT NOT NULL,
            cancer_type TEXT,
            hypothesis TEXT,
            in_vitro_conc REAL,
            cell_viability REAL,
            ic50 REAL,
            in_vivo_dose REAL,
            hed REAL,
            hed_flag INTEGER,
            docking_energy REAL,
            docking_flag INTEGER,
            ai_critique TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY(user_id) REFERENCES users(id)
        )
        """
    )
    # Chat history – stored as JSON list per case
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS chats (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            case_id INTEGER NOT NULL,
            history TEXT NOT NULL,
            FOREIGN KEY(case_id) REFERENCES cases(id)
        )
        """
    )
    conn.commit()
    conn.close()


def create_user(username: str, password: str) -> bool:
    """Create a new user; return True on success."""
    conn = get_connection()
    cur = conn.cursor()
    password_hash = bcrypt.hashpw(password.encode(), bcrypt.gensalt())
    try:
        cur.execute(
            "INSERT INTO users (username, password_hash) VALUES (?,?)",
            (username, password_hash),
        )
        conn.commit()
        return True
    except sqlite3.IntegrityError:
        return False
    finally:
        conn.close()


def get_user(username: str):
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("SELECT * FROM users WHERE username = ?", (username,))
    row = cur.fetchone()
    conn.close()
    return row


def verify_password(stored_hash: bytes, password: str) -> bool:
    return bcrypt.checkpw(password.encode(), stored_hash)


def save_case(user_id: int, data: dict):
    """Insert a new case and return its generated id."""
    conn = get_connection()
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO cases (
            user_id, title, cancer_type, hypothesis,
            in_vitro_conc, cell_viability, ic50,
            in_vivo_dose, hed, hed_flag,
            docking_energy, docking_flag,
            ai_critique, created_at
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        """,
        (
            user_id,
            data["title"],
            data["cancer_type"],
            data["hypothesis"],
            data["in_vitro_conc"],
            data["cell_viability"],
            data["ic50"],
            data["in_vivo_dose"],
            data["hed"],
            data["hed_flag"],
            data["docking_energy"],
            data["docking_flag"],
            data["ai_critique"],
            datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        ),
    )
    case_id = cur.lastrowid
    conn.commit()
    conn.close()
    return case_id


def get_user_cases(user_id: int):
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("SELECT * FROM cases WHERE user_id = ? ORDER BY id DESC", (user_id,))
    rows = cur.fetchall()
    conn.close()
    return rows


def get_case(case_id: int):
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("SELECT * FROM cases WHERE id = ?", (case_id,))
    row = cur.fetchone()
    conn.close()
    return row


def save_chat_history(case_id: int, history: list):
    conn = get_connection()
    cur = conn.cursor()
    history_json = json.dumps(history)
    cur.execute("SELECT id FROM chats WHERE case_id = ?", (case_id,))
    row = cur.fetchone()
    if row:
        cur.execute("UPDATE chats SET history = ? WHERE case_id = ?", (history_json, case_id))
    else:
        cur.execute("INSERT INTO chats (case_id, history) VALUES (?, ?)", (case_id, history_json))
    conn.commit()
    conn.close()


def load_chat_history(case_id: int) -> list:
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("SELECT history FROM chats WHERE case_id = ?", (case_id,))
    row = cur.fetchone()
    conn.close()
    if row:
        return json.loads(row["history"])
    return []


# ----------------------------------------------------------------------
# -------------------------- Calculations ------------------------------
# ----------------------------------------------------------------------
def compute_metrics(conc, viability, dose, docking):
    # Estimated IC50 proxy calculation
    ic50 = conc * (100.0 / (viability + 1e-5)) * 0.5
    
    # HED (Human Equivalent Dose) calculation using Body Surface Area (Mouse km=3, Human km=37)
    hed = dose * (3.0 / 37.0)
    hed_flag = 1 if hed > 5.0 else 0  # Flag if high dose risk
    
    # Docking flag (weak binding if energy > -6.0 kcal/mol)
    docking_flag = 1 if docking > -6.0 else 0
    
    return ic50, hed, hed_flag, docking_flag


# ----------------------------------------------------------------------
# -------------------------- Document Exporters ------------------------
# ----------------------------------------------------------------------
def export_word(case):
    doc = Document()
    doc.add_heading(f"Research Report: {case['title']}", level=0)
    doc.add_paragraph(f"Cancer Type: {case['cancer_type']}")
    doc.add_paragraph(f"Date Created: {case['created_at']}")
    
    doc.add_heading("Hypothesis", level=1)
    doc.add_paragraph(case['hypothesis'])
    
    doc.add_heading("Calculated Metrics", level=1)
    doc.add_paragraph(f"In Vitro Conc: {case['in_vitro_conc']} uM | Viability: {case['cell_viability']}% -> Est. IC50: {case['ic50']:.2f} uM")
    doc.add_paragraph(f"In Vivo Mouse Dose: {case['in_vivo_dose']} mg/kg -> HED: {case['hed']:.2f} mg/kg")
    doc.add_paragraph(f"Molecular Docking Energy: {case['docking_energy']} kcal/mol")
    
    doc.add_heading("AI Scientific Reviewer Critique", level=1)
    doc.add_paragraph(case['ai_critique'])
    
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


def export_pdf(case):
    buffer = io.BytesIO()
    c = canvas.Canvas(buffer, pagesize=LETTER)
    width, height = LETTER
    
    y = height - 50
    c.setFont("Helvetica-Bold", 16)
    c.drawString(50, y, f"Research Report: {case['title']}")
    y -= 30
    
    c.setFont("Helvetica", 11)
    c.drawString(50, y, f"Cancer Type: {case['cancer_type']}")
    y -= 20
    c.drawString(50, y, f"Date: {case['created_at']}")
    y -= 30
    
    c.setFont("Helvetica-Bold", 13)
    c.drawString(50, y, "Hypothesis:")
    y -= 20
    c.setFont("Helvetica", 10)
    c.drawString(50, y, str(case['hypothesis'])[:90])
    y -= 30
    
    c.setFont("Helvetica-Bold", 13)
    c.drawString(50, y, "Metrics:")
    y -= 20
    c.setFont("Helvetica", 10)
    c.drawString(50, y, f"IC50: {case['ic50']:.2f} uM | HED: {case['hed']:.2f} mg/kg | Docking: {case['docking_energy']} kcal/mol")
    y -= 40
    
    c.setFont("Helvetica-Bold", 13)
    c.drawString(50, y, "AI Critique Summary:")
    y -= 20
    c.setFont("Helvetica", 9)
    
    for line in str(case['ai_critique']).split('\n'):
        if y < 50:
            c.showPage()
            y = height - 50
        c.drawString(50, y, line[:100])
        y -= 15
        
    c.save()
    buffer.seek(0)
    return buffer


def export_excel(cases_list):
    df = pd.DataFrame([dict(row) for row in cases_list])
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name="Research Cases")
    buffer.seek(0)
    return buffer


# ----------------------------------------------------------------------
# -------------------------- App Main & UI -----------------------------
# ----------------------------------------------------------------------
def main():
    init_db()

    # Streamlit page layout setup
    st.set_page_config(page_title="OncoResearch AI Co-Pilot", layout="wide")
    st.title("🧬 OncoResearch AI Co-Pilot Platform")

    # Authentication Session State
    if "authenticated" not in st.session_state:
        st.session_state.authenticated = False
        st.session_state.username = None
        st.session_state.user_id = None

    # Sidebar Authentication Flow
    st.sidebar.title("🔐 Authentication")
    if not st.session_state.authenticated:
        auth_mode = st.sidebar.radio("Choose Action", ["Login", "Register"])
        username_input = st.sidebar.text_input("Username")
        password_input = st.sidebar.text_input("Password", type="password")

        if auth_mode == "Register":
            if st.sidebar.button("Create Account"):
                if username_input and password_input:
                    if create_user(username_input, password_input):
                        st.sidebar.success("Account created successfully! Please login.")
                    else:
                        st.sidebar.error("Username already exists.")
                else:
                    st.sidebar.warning("Please fill in all fields.")
        else:
            if st.sidebar.button("Login"):
                if authenticate_user(username_input, password_input):
                    st.session_state.authenticated = True
                    st.session_state.username = username_input
                    st.session_state.user_id = get_user(username_input)["id"]
                    st.rerun()
                else:
                    st.sidebar.error("Invalid username or password.")
        return

    # Logged in Sidebar Dashboard View
    st.sidebar.write(f"Logged in as: **{st.session_state.username}**")
    if st.sidebar.button("Logout"):
        st.session_state.authenticated = False
        st.session_state.username = None
        st.session_state.user_id = None
        st.rerun()

    api_key_input = st.sidebar.text_input("Groq API Key", type="password", value=st.secrets.get("GROQ_API_KEY", ""))

    menu = st.sidebar.selectbox(
        "Navigation",
        [
            "Research Workspace",
            "AI Co-Pilot Chat",
            "3D Molecular Viewer",
            "Case History & Manager",
            "Report Exporters",
        ],
    )

    user_id = st.session_state.user_id

    # ------------------ TAB 1: RESEARCH WORKSPACE ------------------
    if menu == "Research Workspace":
        st.header("🔬 Automated Research & Computational Calculations")
        st.markdown("Enter your experimental details below to compute metrics and run the rigorous AI scientific reviewer.")

        with st.form("research_form"):
            col1, col2 = st.columns(2)
            with col1:
                title = st.text_input("Case / Study Title", "EGFR Inhibitor Pilot Trial #1")
                cancer_type = st.selectbox("Cancer Type", ["Non-Small Cell Lung Cancer (NSCLC)", "Breast Cancer (TNBC)", "Colorectal Cancer", "Glioblastoma", "Other"])
                hypothesis = st.text_area("Research Hypothesis & Methodology", "Testing novel small molecule inhibitor binding affinity and cellular cytotoxicity.")
            with col2:
                in_vitro_conc = st.number_input("In Vitro Concentration (µM)", value=10.0)
                cell_viability = st.slider("Cell Viability (%)", 0.0, 100.0, 42.0)
                in_vivo_dose = st.number_input("In Vivo Mouse Dose (mg/kg)", value=15.0)
                docking_energy = st.number_input("Docking Binding Energy (ΔG kcal/mol)", value=-6.8)

            submitted = st.form_submit_button("Compute Metrics & Run AI Critique")
            if submitted:
                ic50, hed, hed_flag, docking_flag = compute_metrics(in_vitro_conc, cell_viability, in_vivo_dose, docking_energy)

                # AI Critique Generation via Groq API
                critique_text = "AI critique unavailable (API key missing)."
                if api_key_input:
                    try:
                        client = OpenAI(base_url=GROQ_BASE_URL, api_key=api_key_input)
                        prompt = f"""
                        Act as an uncompromising, strict scientific peer reviewer in oncology.
                        Analyze these experimental findings:
                        - Study: {title} ({cancer_type})
                        - Hypothesis: {hypothesis}
                        - In Vitro: Conc {in_vitro_conc} uM resulting in {cell_viability}% cell viability (Est. IC50: {ic50:.2f} uM).
                        - In Vivo: Mouse dose {in_vivo_dose} mg/kg -> Human Equivalent Dose (HED): {hed:.2f} mg/kg.
                        - Molecular Docking Energy: {docking_energy} kcal/mol.

                        Provide a rigorous evaluation covering:
                        1. Statistical and methodological validity.
                        2. Safety warnings or toxicological risks (e.g. HED thresholds, weak docking > -6.0).
                        3. Required protocol adjustments before proceeding to clinical translation.
                        """
                        response = client.chat.completions.create(
                            model=GROQ_MODEL,
                            messages=[{"role": "user", "content": prompt}],
                            temperature=0.2
                        )
                        critique_text = response.choices.message.content
                    except Exception as e:
                        critique_text = f"Error communicating with Groq API: {str(e)}"
                else:
                    critique_text = "Warning: No Groq API key provided. Using rule-based fallback evaluation:\n"
                    if cell_viability > 50:
                        critique_text += "- Flaw: Cell viability remains above 50%; target inhibition threshold not met.\n"
                    if docking_energy > -6.0:
                        critique_text += "- Flaw: Weak binding affinity detected (> -6.0 kcal/mol).\n"
                    if hed > 5.0:
                        critique_text += "- Warning: High HED calculated; monitor toxicity profiles closely.\n"

                case_data = {
                    "title": title,
                    "cancer_type": cancer_type,
                    "hypothesis": hypothesis,
                    "in_vitro_conc": in_vitro_conc,
                    "cell_viability": cell_viability,
                    "ic50": ic50,
                    "in_vivo_dose": in_vivo_dose,
                    "hed": hed,
                    "hed_flag": hed_flag,
                    "docking_energy": docking_energy,
                    "docking_flag": docking_flag,
                    "ai_critique": critique_text
                }
                case_id = save_case(user_id, case_data)
                st.success(f"Case successfully analyzed and saved! (ID: {case_id})")

                st.markdown("### 📊 Computed Results")
                m1, m2, m3 = st.columns(3)
                m1.metric("Estimated IC50", f"{ic50:.2f} µM")
                m2.metric("Human Equivalent Dose (HED)", f"{hed:.2f} mg/kg")
                m3.metric("Docking Affinity", f"{docking_energy} kcal/mol")

                st.markdown("### 🛑 AI Scientific Reviewer Evaluation")
                st.write(critique_text)

    # ------------------ TAB 2: AI CO-PILOT CHAT ------------------
    elif menu == "AI Co-Pilot Chat":
        st.header("🤖 AI Scientific Co-Pilot Chat")
        st.markdown("Consult with your uncompromising AI lab partner regarding protocols, data anomalies, and next steps.")

        cases = get_user_cases(user_id)
        if not cases:
            st.info("Please create a research case in the workspace first to begin chatting.")
            return

        case_options = {f"{c['id']} - {c['title']}": c['id'] for c in cases}
        selected_case_label = st.selectbox("Select Associated Research Case", list(case_options.keys()))
        selected_case_id = case_options[selected_case_label]

        # Load history
        if "active_chat_case_id" not in st.session_state or st.session_state.active_chat_case_id != selected_case_id:
            st.session_state.active_chat_case_id = selected_case_id
            st.session_state.messages = load_chat_history(selected_case_id)
            if not st.session_state.messages:
                st.session_state.messages = [{
                    "role": "system",
                    "content": "You are a strict, senior oncology research partner. Challenge experimental flaws and guide rigorous protocols."
                }]

        for msg in st.session_state.messages:
            if msg["role"] != "system":
                with st.chat_message(msg["role"]):
                    st.markdown(msg["content"])

        if prompt := st.chat_input("Ask your co-pilot anything about your study..."):
            st.session_state.messages.append({"role": "user", "content": prompt})
            with st.chat_message("user"):
                st.markdown(prompt)

            ai_reply = "API key required for live AI chat interaction."
            if api_key_input:
                try:
                    client = OpenAI(base_url=GROQ_BASE_URL, api_key=api_key_input)
                    response = client.chat.completions.create(
                        model=GROQ_MODEL,
                        messages=[{"role": m["role"], "content": m["content"]} for m in st.session_state.messages],
                        temperature=0.3
                    )
                    ai_reply = response.choices.message.content
                except Exception as e:
                    ai_reply = f"Error connecting to Groq API: {str(e)}"
            else:
                ai_reply = f"Mock response: I analyzed your query regarding '{prompt}'. Ensure rigorous controls are maintained."

            st.session_state.messages.append({"role": "assistant", "content": ai_reply})
            with st.chat_message("assistant"):
                st.markdown(ai_reply)

            save_chat_history(selected_case_id, st.session_state.messages)

    # ------------------ TAB 3: 3D MOLECULAR VIEWER ------------------
    elif menu == "3D Molecular Viewer":
        st.header("🧬 3D Molecular & Structural Viewer")
        st.markdown("Inspect protein binding pockets and ligand conformations interactively.")

        target_protein = st.selectbox("Select Target Protein Structure", ["EGFR Kinase Domain", "HER2 Receptor", "KRAS G12C", "TP53 Core Domain"])
        
        # Render Py3Dmol window using streamlit-py3dmol or custom component html
        viewer_html = """
        <div id="container" style="width: 100%; height: 450px; position: relative;"></div>
        <script src="https://cdnjs.cloudflare.com/ajax/libs/3Dmol/2.0.3/3Dmol-min.js"></script>
        <script>
            let element = document.getElementById("container");
            let config = { backgroundColor: "black" };
            let viewer = $3Dmol.createViewer(element, config);
            $3Dmol.download("https://files.rcsb.org/view/1M17.pdb", viewer, {}, function() {
                viewer.setStyle({cartoon: {color: 'spectrum'}});
                viewer.zoomTo();
                viewer.render();
            });
        </script>
        """
        st.components.v1.html(viewer_html, height=470)
        st.info(f"Loaded structure mapping for target: {target_protein} (PDB ID: 1M17 reference layout).")

    # ------------------ TAB 4: CASE HISTORY & MANAGER ------------------
    elif menu == "Case History & Manager":
        st.header("📂 Persistent Case History & Archive")
        st.markdown("Search, review, and manage all your stored experimental cases.")

        cases = get_user_cases(user_id)
        if not cases:
            st.info("No recorded cases found in your account history.")
        else:
            df_cases = pd.DataFrame([dict(c) for c in cases])
            st.dataframe(df_cases[["id", "title", "cancer_type", "ic50", "hed", "docking_energy", "created_at"]], use_container_width=True)

    # ------------------ TAB 5: REPORT EXPORTERS ------------------
    elif menu == "Report Exporters":
        st.header("📄 Publication-Ready Report & Multi-Format Exporters")
        st.markdown("Export comprehensive summaries into Word, PDF, or Excel formats instantly.")

        cases = get_user_cases(user_id)
        if not cases:
            st.info("No cases available for export.")
            return

        case_options = {f"{c['id']} - {c['title']}": c for c in cases}
        selected_label = st.selectbox("Select Case to Export", list(case_options.keys()))
        selected_case = case_options[selected_label]

        col1, col2, col3 = st.columns(3)

        with col1:
            docx_buffer = export_word(selected_case)
            st.download_button(
                label="📥 Download Word (.docx)",
                data=docx_buffer,
                file_name=f"Case_{selected_case['id']}_Report.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )

        with col2:
            pdf_buffer = export_pdf(selected_case)
            st.download_button(
                label="📥 Download PDF (.pdf)",
                data=pdf_buffer,
                file_name=f"Case_{selected_case['id']}_Report.pdf",
                mime="application/pdf"
            )

        with col3:
            excel_buffer = export_excel(cases)
            st.download_button(
                label="📥 Download All Cases Excel (.xlsx)",
                data=excel_buffer,
                file_name="All_User_Research_Cases.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )


if __name__ == "__main__":
    main()
