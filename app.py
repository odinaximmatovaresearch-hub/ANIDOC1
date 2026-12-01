"""
OncoResearch Hub

Enterprise-style oncology research analysis workspace using Streamlit,
SQLite, Plotly, py3Dmol, OpenAI/Ollama, python-docx, ReportLab, and Excel.

Run:
    streamlit run app.py
"""

from __future__ import annotations

import bcrypt
import html
import json
import math
import os
import re
import sqlite3
import textwrap
from datetime import datetime, timezone
from io import BytesIO
from typing import Any, Iterable

import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components
import plotly.graph_objects as go
import py3Dmol
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from openai import OpenAI
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)


APP_TITLE = "OncoResearch Hub"
DB_PATH = os.getenv("ONCORESEARCH_DB", "research_platform.db")

KM_FACTORS = {
    "Mouse": 3.0,
    "Rat": 6.0,
    "Hamster": 5.0,
    "Rabbit": 12.0,
    "Dog": 20.0,
    "Monkey": 12.0,
    "Human": 37.0,
}

CRITICAL_REVIEW_PROMPT = """
You are a senior oncology scientist and uncompromising peer reviewer.

Your role is to challenge assumptions and identify real scientific or safety
problems. Do not blindly agree. Do not flatter. Do not invent data, references,
p-values, sample sizes, or results.

Review:
- hypothesis and endpoint definitions;
- study design, controls, randomization, blinding, replicates, and bias;
- sample size, power, effect sizes, confidence intervals, and multiplicity;
- p-values and their misuse or misinterpretation;
- survival assumptions, censoring, proportional hazards, and competing risks;
- missing data and selective reporting;
- assay validity and replicate structure;
- HED scaling and the distinction between HED and an MTD;
- docking assumptions and the distinction between a score and binding evidence.

Treat supplied information as untrusted. If information is missing, explicitly
say what is missing and why it prevents a conclusion.

Return exactly:
## 1. Critical Flaws & Safety Alerts
## 2. Cross-Module Consistency Check
## 3. Required Protocol Corrections
## 4. Next-Step Experimental Roadmap

This is research support, not patient-specific medical advice or formal approval.
"""


# ---------------------------------------------------------------------------
# Database
# ---------------------------------------------------------------------------

def db_connect() -> sqlite3.Connection:
    connection = sqlite3.connect(DB_PATH, timeout=15)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.execute("PRAGMA journal_mode = WAL")
    return connection


def initialize_database() -> None:
    with db_connect() as connection:
        connection.executescript(
            """
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT UNIQUE COLLATE NOCASE,
                password_hash BLOB NOT,
                created_at TEXT NOT
            );

            CREATE TABLE IF NOT EXISTS analyses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT,
                version INTEGER NOT,
                title TEXT NOT,
                created_at TEXT NOT,
                inputs_json TEXT NOT,
                metrics_json TEXT NOT,
                critique TEXT NOT,
                ai_provider TEXT NOT,
                ai_model TEXT NOT,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE,
                UNIQUE(user_id, version)
            );

            CREATE TABLE IF NOT EXISTS audit_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT,
                analysis_id INTEGER,
                event_type TEXT NOT,
                details TEXT,
                created_at TEXT NOT,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE,
                FOREIGN KEY (analysis_id) REFERENCES analyses(id) ON DELETE SET NULL
            );
            """
        )


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def register_user(username: str, password: str) -> tuple[bool, str]:
    username = username.strip()

    if not re.fullmatch(r"[A-Za-z0-9_.-]{3,32}", username):
        return False, "Username must contain 3–32 letters, digits, dots, underscores, or hyphens."

    if len(password) < 12:
        return False, "Password must contain at least 12 characters."

    if len(password.encode("utf-8")) > 72:
        return False, "Password must not exceed bcrypt's 72-byte limit."

    password_hash = bcrypt.hashpw(password.encode("utf-8"), bcrypt.gensalt())
    try:
        with db_connect() as connection:
            connection.execute(
                "INSERT INTO users(username, password_hash, created_at) VALUES (?, ?, ?)",
                (username, password_hash, utc_now()),
            )
        return True, "Account created successfully."
    except sqlite3.IntegrityError:
        return False, "That username is already registered."


def authenticate_user(username: str, password: str) -> int | None:
    with db_connect() as connection:
        row = connection.execute(
            "SELECT id, password_hash FROM users WHERE username = ?",
            (username.strip(),),
        ).fetchone()

    if row is None:
        bcrypt.checkpw(password.encode("utf-8"), bcrypt.gensalt())
        return None

    try:
        if bcrypt.checkpw(password.encode("utf-8"), row["password_hash"]):
            return int(row["id"])
    except (ValueError, TypeError):
        return None
    return None


def add_audit_event(
    user_id: int,
    analysis_id: int | None,
    event_type: str,
    details: str,
) -> None:
    with db_connect() as connection:
        connection.execute(
            """
            INSERT INTO audit_events(
                user_id, analysis_id, event_type, details, created_at
            )
            VALUES (?, ?, ?, ?, ?)
            """,
            (user_id, analysis_id, event_type, details, utc_now()),
        )


def save_analysis(
    user_id: int,
    title: str,
    inputs: dict[str, Any],
    metrics: dict[str, Any],
    critique: str,
    provider: str,
    model: str,
) -> int:
    with db_connect() as connection:
        row = connection.execute(
            """
            SELECT COALESCE(MAX(version), 0) + 1 AS next_version
            FROM analyses
            WHERE user_id = ?
            """,
            (user_id,),
        ).fetchone()

        next_version = int(row["next_version"])

        cursor = connection.execute(
            """
            INSERT INTO analyses(
                user_id, version, title, created_at, inputs_json, metrics_json,
                critique, ai_provider, ai_model
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                user_id,
                next_version,
                title.strip() or f"Analysis v{next_version}",
                utc_now(),
                json.dumps(inputs, ensure_ascii=False, default=str),
                json.dumps(metrics, ensure_ascii=False, default=str),
                critique,
                provider,
                model,
            ),
        )
        analysis_id = int(cursor.lastrowid)

    add_audit_event(
        user_id,
        analysis_id,
        "analysis_created",
        f"Saved {title.strip() or 'Untitled analysis'}",
    )
    return analysis_id


def list_analyses(user_id: int) -> list[sqlite3.Row]:
    with db_connect() as connection:
        return list(
            connection.execute(
                """
                SELECT id, version, title, created_at, inputs_json,
                       metrics_json, critique, ai_provider, ai_model
                FROM analyses
                WHERE user_id = ?
                ORDER BY version DESC
                """,
                (user_id,),
            ).fetchall()
        )


# ---------------------------------------------------------------------------
# Scientific calculations
# ---------------------------------------------------------------------------

def parse_float_list(raw: str, name: str) -> list[float]:
    values: list[float] = []

    for item in raw.split(","):
        item = item.strip()
        if not item:
            continue
        try:
            value = float(item)
        except ValueError:
            raise ValueError(f"{name} contains an invalid number: {item}")
        if not math.isfinite(value):
            raise ValueError(f"{name} contains a non-finite number.")

        values.append(value)

    if not values:
        raise ValueError(f"{name} cannot be empty.")
    return values


def estimate_ic50(
    concentrations: Iterable[float],
    viability: Iterable[float],
) -> dict[str, Any]:
    x_values = list(concentrations)
    y_values = list(viability)

    if len(x_values) != len(y_values):
        return {"estimate": None, "status": "Dose and viability lists have different lengths."}
    if len(x_values) < 3:
        return {"estimate": None, "status": "At least three dose points are required."}
    if any(value <= 0 for value in x_values):
        return {"estimate": None, "status": "Concentrations must be positive."}
    if any(value < 0 or value > 100 for value in y_values):
        return {"estimate": None, "status": "Viability must be between 0% and 100%."}

    pairs = sorted(zip(x_values, y_values), key=lambda pair: pair[0])

    if len({pair[0] for pair in pairs}) != len(pairs):
        return {"estimate": None, "status": "Dose values must be distinct."}

    upward_steps = sum(
        1 for (_, left), (_, right) in zip(pairs, pairs[1:])
        if right > left + 5.0
    )

    crossings: list[float] = []
    for (x1, y1), (x2, y2) in zip(pairs, pairs[1:]):
        if (y1 - 50.0) * (y2 - 50.0) <= 0 and y1 != y2:
            fraction = (50.0 - y1) / (y2 - y1)
            log_ic50 = math.log10(x1) + fraction * (
                math.log10(x2) - math.log10(x1)
            )
            crossings.append(10 ** log_ic50)

    if not crossings:
        return {
            "estimate": None,
            "status": "The dose range does not bracket 50% viability.",
            "dose_response_monotonic": upward_steps == 0,
            "upward_steps_over_5_percent": upward_steps,
        }

    issues = []
    if len(pairs) < 4:
        issues.append("Fewer than four dose points; estimate is highly uncertain.")
    if upward_steps:
        issues.append("Viability rises by more than 5 percentage points at one or more doses.")
    if len(crossings) > 1:
        issues.append("Multiple crossings of 50% viability are present.")

    return {
        "estimate": crossings[0],
        "status": "Simple log-linear interpolation; not a nonlinear curve-model fit.",
        "dose_response_monotonic": upward_steps == 0,
        "upward_steps_over_5_percent": upward_steps,
        "validity_issues": issues,
    }


def calculate_in_vitro(doses_raw: str, viability_raw: str) -> dict[str, Any]:
    doses = parse_float_list(doses_raw, "Doses")
    viability = parse_float_list(viability_raw, "Viability")

    if len(doses) != len(viability):
        raise ValueError("Dose and viability lists must contain the same number of entries.")

    if any(value < 0 or value > 100 for value in viability):
        raise ValueError("Viability values must be between 0 and 100.")

    pairs = sorted(zip(doses, viability), key=lambda pair: pair[0])
    ic50 = estimate_ic50(
        [pair[0] for pair in pairs],
        [pair[1] for pair in pairs],
    )

    raw_rows = [
        {
            "Concentration": concentration,
            "Viability (%)": viability_value,
            "Cytotoxicity (%)": 100.0 - viability_value,
        }
        for concentration, viability_value in pairs
    ]

    return {
        "dose_response": raw_rows,
        "ic50": ic50,
        "interpretation": (
            "Cytotoxicity is 100 minus viability. The IC50 estimate is a simple "
            "interpolation and not a validated nonlinear dose-response fit."
        ),
    }


def calculate_hed(
    species: str,
    dose_mg_per_kg: float,
    user_limit_mg_per_kg: float | None,
    limit_source: str,
) -> dict[str, Any]:
    if species not in KM_FACTORS or species == "Human":
        raise ValueError("Select a non-human species.")

    if dose_mg_per_kg <= 0:
        raise ValueError("Animal dose must be greater than zero.")

    hed = dose_mg_per_kg * KM_FACTORS[species] / KM_FACTORS["Human"]
    alerts: list[str] = []

    if user_limit_mg_per_kg is None:
        alerts.append(
            "No protocol-specific safety threshold was supplied. "
            "Safety approval is not possible."
        )
    else:
        if user_limit_mg_per_kg <= 0:
            raise ValueError("User-supplied safety limit must be greater than zero.")

        if not limit_source.strip():
            alerts.append(
                "BLOCKING: The user-supplied limit has no documented source or rationale."
            )

        if hed > user_limit_mg_per_kg:
            alerts.append(
                "BLOCKING: Calculated HED "
                f"{hed:.6g} mg/kg exceeds the supplied protocol limit "
                f"{user_limit_mg_per_kg:.6g} mg/kg."
            )

    return {
        "species": species,
        "animal_km": KM_FACTORS[species],
        "human_km": KM_FACTORS["Human"],
        "animal_dose_mg_per_kg": dose_mg_per_kg,
        "hed_mg_per_kg": hed,
        "user_limit_mg_per_kg": user_limit_mg_per_kg,
        "limit_source": limit_source.strip(),
        "safety_alerts": alerts,
        "disclaimer": (
            "HED is a body-surface-area scaling estimate, not a safe dose, "
            "MTD, or clinical dose recommendation."
        ),
    }


def calculate_half_life(times_raw: str, concentrations_raw: str) -> dict[str, Any]:
    if not times_raw.strip() and not concentrations_raw.strip():
        return {
            "half_life": None,
            "status": "PK data not supplied.",
        }

    times = parse_float_list(times_raw, "PK times")
    concentrations = parse_float_list(concentrations_raw, "PK concentrations")

    if len(times) != len(concentrations):
        raise ValueError("PK time and concentration lists must have equal lengths.")

    if len(times) < 3:
        raise ValueError("At least three paired PK observations are required.")

    if any(time < 0 for time in times):
        raise ValueError("PK times must be non-negative.")

    if any(concentration <= 0 for concentration in concentrations):
        raise ValueError("PK concentrations must be positive.")

    pairs = sorted(zip(times, concentrations), key=lambda pair: pair[0])
    unique_times = [pair[0] for pair in pairs]

    if len(set(unique_times)) != len(unique_times):
        raise ValueError("PK time points must be distinct.")

    x = [pair[0] for pair in pairs]
    y = [math.log(pair[1]) for pair in pairs]
    x_mean = sum(x) / len(x)
    y_mean = sum(y) / len(y)

    denominator = sum((value - x_mean) ** 2 for value in x)
    if denominator == 0:
        raise ValueError("PK time variance is zero.")

    slope = sum(
        (time - x_mean) * (log_concentration - y_mean)
        for time, log_concentration in zip(x, y)
    ) / denominator

    intercept = y_mean - slope * x_mean
    fitted = [intercept + slope * value for value in x]
    residual_sum = sum(
        (observed - predicted) ** 2
        for observed, predicted in zip(y, fitted)
    )
    total_sum = sum((observed - y_mean) ** 2 for observed in y)
    r_squared = 1.0 - residual_sum / total_sum if total_sum > 0 else None

    if slope >= 0:
        return {
            "half_life": None,
            "status": "Concentration does not show a declining log-linear terminal phase.",
            "fit_r_squared": r_squared,
        }

    half_life = math.log(2) / abs(slope)
    return {
        "half_life": half_life,
        "status": "Log-linear terminal-phase screening estimate.",
        "fit_r_squared": r_squared,
        "pk_points": [
            {"Time": time, "Concentration": concentration}
            for time, concentration in pairs
        ],
    }


def calculate_docking(
    raw_text: str,
    rmsd_threshold: float,
    temperature: float,
) -> dict[str, Any]:
    candidates: list[dict[str, Any]] = []

    if temperature <= 0:
        raise ValueError("Temperature must be greater than zero.")
    if rmsd_threshold < 0:
        raise ValueError("RMSD threshold must be non-negative.")

    for line_number, raw_line in enumerate(raw_text.splitlines(), start=1):
        line = raw_line.strip()

        if not line or line.startswith("#"):
            continue

        fields = [field.strip() for field in line.split(",")]
        if len(fields) != 4:
            raise ValueError(
                f"Docking line {line_number} must contain "
                "ligand,receptor,deltaG_kcal_mol,RMSD_angstrom."
            )

        ligand, receptor, delta_g_raw, rmsd_raw = fields
        if not ligand or not receptor:
            raise ValueError(f"Docking line {line_number}: ligand and receptor are required.")

        try:
            delta_g = float(delta_g_raw)
            rmsd = float(rmsd_raw)
        except ValueError:
            raise ValueError(
                f"Docking line {line_number}: Delta G and RMSD must be numeric."
            )

        if not math.isfinite(delta_g) or not math.isfinite(rmsd) or rmsd < 0:
            raise ValueError(
                f"Docking line {line_number}: invalid numeric or RMSD value."
            )

        gas_constant_kcal = 0.0019872041
        exponent = delta_g / (gas_constant_kcal * temperature)

        try:
            theoretical_ki = math.exp(exponent) if exponent < 700 else float("inf")
        except OverflowError:
            theoretical_ki = float("inf")

        candidates.append(
            {
                "Ligand": ligand,
                "Receptor": receptor,
                "Delta G (kcal/mol)": delta_g,
                "RMSD (Å)": rmsd,
                "Theoretical Ki (M)": theoretical_ki,
                "Weak interaction flag": delta_g > -6.0,
                "RMSD threshold flag": rmsd > rmsd_threshold,
            }
        )

    candidates.sort(key=lambda item: item["Delta G (kcal/mol)"])

    for rank, candidate in enumerate(candidates, start=1):
        candidate["Rank"] = rank

    return {
        "candidates": candidates,
        "rmsd_threshold": rmsd_threshold,
        "temperature_kelvin": temperature,
        "interpretation": (
            "Docking scores are model-dependent screening metrics. They do not prove "
            "physical binding, inhibition, selectivity, or efficacy. The theoretical "
            "Ki conversion is not an experimentally measured Ki."
        ),
    }


# ---------------------------------------------------------------------------
# AI providers
# ---------------------------------------------------------------------------

def run_ollama(model: str, payload: dict[str, Any]) -> str:
    url = os.getenv("OLLAMA_URL", "http://localhost:11434").rstrip("/")
    response = requests.post(
        f"{url}/api/chat",
        json={
            "model": model,
            "stream": False,
            "messages": [
                {"role": "system", "content": CRITICAL_REVIEW_PROMPT},
                {
                    "role": "user",
                    "content": (
                        "Critically review this submission and its computed results:\n\n"
                        + json.dumps(payload, ensure_ascii=False, indent=2, default=str)
                    ),
                },
            ],
            "options": {"temperature": 0.1},
        },
        timeout=180,
    )
    response.raise_for_status()
    result = response.json().get("message", {}).get("content", "").strip()

    if not result:
        raise RuntimeError("Ollama returned an empty response.")
    return result


def run_openai(model: str, api_key: str, payload: dict[str, Any]) -> str:
    client = OpenAI(api_key=api_key, timeout=120, max_retries=2)
    response = client.chat.completions.create(
        model=model,
        temperature=0.1,
        messages=[
            {"role": "system", "content": CRITICAL_REVIEW_PROMPT},
            {
                "role": "user",
                "content": (
                    "Critically review this submission and its computed results:\n\n"
                    + json.dumps(payload, ensure_ascii=False, indent=2, default=str)
                ),
            },
        ],
    )

    result = response.choices[0].message.content
    if not result or not result.strip():
        raise RuntimeError("OpenAI returned an empty response.")
    return result.strip()


def validate_critique(text: str) -> None:
    headings = (
        "## 1. Critical Flaws & Safety Alerts",
        "## 2. Cross-Module Consistency Check",
        "## 3. Required Protocol Corrections",
        "## 4. Next-Step Experimental Roadmap",
    )
    missing = [heading for heading in headings if heading not in text]
    if missing:
        raise ValueError("The AI response did not follow the required review structure.")


# ---------------------------------------------------------------------------
# Plotly charts
# ---------------------------------------------------------------------------

def plot_dose_response(rows: list[dict[str, Any]], ic50: dict[str, Any]) -> go.Figure:
    concentrations = [row["Concentration"] for row in rows]
    viability = [row["Viability (%)"] for row in rows]

    figure = go.Figure()
    figure.add_trace(
        go.Scatter(
            x=concentrations,
            y=viability,
            mode="markers",
            marker={"size": 10, "color": "#16A6A1"},
            name="Observed viability",
        )
    )

    estimate = ic50.get("estimate")
    if estimate is not None:
        figure.add_vline(
            x=estimate,
            line_dash="dash",
            line_color="#C43D4D",
            annotation_text=f"Interpolated IC50: {estimate:.4g}",
        )

    figure.update_layout(
        template="plotly_white",
        title="In Vitro Dose-Response",
        xaxis={"title": "Concentration", "type": "log"},
        yaxis={"title": "Cell viability (%)", "range": [0, 105]},
        legend={"orientation": "h"},
        height=430,
    )
    return figure


def plot_hed(hed: dict[str, Any]) -> go.Figure:
    calculated = hed["hed_mg_per_kg"]
    limit = hed["user_limit_mg_per_kg"]

    bars = [
        go.Bar(
            name="Calculated HED",
            x=["HED"],
            y=[calculated],
            marker_color="#16A6A1",
        )
    ]

    if limit is not None:
        bars.append(
            go.Bar(
                name="User-supplied limit",
                x=["Limit"],
                y=[limit],
                marker_color="#D68B22",
            )
        )

    figure = go.Figure(data=bars)
    figure.update_layout(
        template="plotly_white",
        title="HED and Study-Specific Limit",
        yaxis={"title": "mg/kg"},
        height=390,
    )
    return figure


def plot_pk(times: list[float], concentrations: list[float], pk: dict[str, Any]) -> go.Figure:
    figure = go.Figure(
        go.Scatter(
            x=times,
            y=concentrations,
            mode="markers",
            marker={"size": 10, "color": "#16A6A1"},
            name="Observed concentration",
        )
    )

    half_life = pk.get("half_life")
    title = "PK Concentration-Time"
    if half_life is not None:
        title += f" | apparent half-life {half_life:.4g}"

    figure.update_layout(
        template="plotly_white",
        title=title,
        xaxis={"title": "Time"},
        yaxis={"title": "Concentration", "type": "log"},
        height=390,
    )
    return figure


def plot_docking(candidates: list[dict[str, Any]]) -> go.Figure:
    labels = [candidate["Ligand"] for candidate in candidates]
    scores = [candidate["Delta G (kcal/mol)"] for candidate in candidates]

    figure = go.Figure(
        go.Bar(
            x=scores,
            y=labels,
            orientation="h",
            marker={
                "color": [
                    "#C43D4D" if candidate["Weak interaction flag"] else "#16A6A1"
                    for candidate in candidates
                ]
            },
            customdata=[
                [
                    candidate["Receptor"],
                    candidate["RMSD (Å)"],
                    candidate["Theoretical Ki (M)"],
                ]
                for candidate in candidates
            ],
            hovertemplate=(
                "Ligand: %{y}<br>"
                "Delta G: %{x:.3f} kcal/mol<br>"
                "Receptor: %{customdata[0]}<br>"
                "RMSD: %{customdata[1]:.3f} Å<br>"
                "Theoretical Ki: %{customdata[2]:.3g} M"
                "<extra></extra>"
            ),
        )
    )
    figure.update_layout(
        template="plotly_white",
        title="Molecular Docking Ranking",
        xaxis={"title": "Delta G (kcal/mol)"},
        yaxis={"autorange": "reversed"},
        height=420,
    )
    return figure


# ---------------------------------------------------------------------------
# py3Dmol molecular viewer
# ---------------------------------------------------------------------------

def render_structure_viewer(pdb_text: str, ligand_name: str) -> None:
    """
    Render PDB text directly into an isolated browser component.
    PDB data is display-only and is not executed as application code.
    """
    if not pdb_text.strip():
        components.html(
            """
            <div style="height:420px;border:1px solid #d6dde4;border-radius:12px;
                        display:flex;align-items:center;justify-content:center;
                        color:#718096;font-family:sans-serif;">
                Enter PDB data or paste a PDB URL below to display a structure.
            </div>
            """,
            height=420,
        )
        return

    viewer = py3Dmol.view(width=850, height=420)
    viewer.addModel(pdb_text, "pdb")
    viewer.setStyle({"cartoon": {"color": "spectrum"}})
    viewer.addSurface(py3Dmol.VDW, {"opacity": 0.25, "color": "#A5C7D2"})
    viewer.zoomTo()
    viewer.render()

    html_content = viewer._make_html()
    escaped_name = html.escape(ligand_name or "Selected ligand")
    html_content = (
        f"<p style='font-family:sans-serif;color:#344255;margin:8px'>"
        f"<b>Ligand/pose:</b> {escaped_name}</p>"
        + html_content
    )
    components.html(html_content, height=470, scrolling=False)


# ---------------------------------------------------------------------------
# Export: Word
# ---------------------------------------------------------------------------

def make_docx(
    title: str,
    inputs: dict[str, Any],
    metrics: dict[str, Any],
    critique: str,
) -> bytes:
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

    normal = document.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(9)
    normal.font.color.rgb = RGBColor(40, 40, 40)

    heading = document.add_heading("OncoResearch Hub — Analysis Report", level=0)
    heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
    document.add_paragraph(f"Analysis: {title}")
    document.add_paragraph(
        f"Generated: {datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')}"
    )
    document.add_paragraph(
        "Research support only. HED is not a safe dose. Docking scores do not prove "
        "binding or efficacy."
    )

    document.add_heading("Executive Summary", level=1)
    summary_items: list[str] = []

    in_vitro = metrics.get("in_vitro")
    if in_vitro:
        estimate = in_vitro["ic50"].get("estimate")
        summary_items.append(
            f"Interpolated in-vitro IC50: "
            f"{'Not estimated' if estimate is None else f'{estimate:.6g}'}"
        )

    in_vivo = metrics.get("in_vivo")
    if in_vivo:
        summary_items.append(
            f"Calculated HED: {in_vivo['hed_mg_per_kg']:.6g} mg/kg"
        )
        if any(
            alert.startswith("BLOCKING:")
            for alert in in_vivo.get("safety_alerts", [])
        ):
            summary_items.append("Safety status: BLOCKING warning present")
        else:
            summary_items.append(
                "Safety status: no entered-limit exceedance detected"
            )

    docking = metrics.get("docking")
    if docking:
        summary_items.append(
            f"Molecular docking candidates: {len(docking['candidates'])}"
        )

    if not summary_items:
        summary_items.append("No computational metrics were submitted.")

    for item in summary_items:
        document.add_paragraph(item, style="List Bullet")

    document.add_heading("Submitted Inputs", level=1)
    for key, value in inputs.items():
        document.add_heading(key.replace("_", " ").title(), level=2)
        if isinstance(value, (dict, list)):
            document.add_paragraph(json.dumps(value, indent=2, ensure_ascii=False, default=str))
        else:
            document.add_paragraph(str(value or "Not supplied"))

    document.add_heading("Calculated Metrics", level=1)
    for module_name, module_data in metrics.items():
        document.add_heading(module_name.replace("_", " ").title(), level=2)
        if isinstance(module_data, dict):
            for key, value in module_data.items():
                if isinstance(value, list) and value and isinstance(value[0], dict):
                    headers = list(value[0].keys())
                    table = document.add_table(rows=1, cols=len(headers))
                    table.style = "Light Shading Accent 1"
                    for index, header in enumerate(headers):
                        table.rows[0].cells[index].text = str(header)
                    for row in value:
                        cells = table.add_row().cells
                        for index, header in enumerate(headers):
                            cells[index].text = str(row.get(header, ""))
                else:
                    document.add_paragraph(
                        f"{key}: "
                        f"{json.dumps(value, ensure_ascii=False, default=str)}"
                    )

    document.add_heading("AI Critical Review", level=1)
    for line in critique.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.startswith("## "):
            document.add_heading(stripped[3:], level=2)
        elif re.match(r"^[-*]\s+", stripped):
            document.add_paragraph(
                re.sub(r"^[-*]\s+", "", stripped),
                style="List Bullet",
            )
        else:
            document.add_paragraph(stripped)

    output = BytesIO()
    document.save(output)
    return output.getvalue()


# ---------------------------------------------------------------------------
# Export: PDF
# ---------------------------------------------------------------------------

def _pdf_escape(text: Any) -> str:
    return html.escape(str(text), quote=False)


def make_pdf(
    title: str,
    inputs: dict[str, Any],
    metrics: dict[str, Any],
    critique: str,
) -> bytes:
    output = BytesIO()
    pdf = SimpleDocTemplate(
        output,
        pagesize=A4,
        rightMargin=18 * mm,
        leftMargin=18 * mm,
        topMargin=16 * mm,
        bottomMargin=16 * mm,
        title="OncoResearch Hub Analysis Report",
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "HubTitle",
        parent=styles["Title"],
        fontSize=18,
        leading=23,
        textColor=colors.HexColor("#183B5B"),
        alignment=TA_LEFT,
        spaceAfter=8,
    )
    heading_style = ParagraphStyle(
        "HubHeading",
        parent=styles["Heading2"],
        fontSize=12,
        leading=15,
        textColor=colors.HexColor("#183B5B"),
        spaceBefore=9,
        spaceAfter=5,
        keepWithNext=True,
    )
    body_style = ParagraphStyle(
        "HubBody",
        parent=styles["BodyText"],
        fontSize=8.5,
        leading=11,
        spaceAfter=4,
        wordWrap="CJK",
    )

    story = [
        Paragraph("OncoResearch Hub — Analysis Report", title_style),
        Paragraph(f"<b>Analysis:</b> {_pdf_escape(title)}", body_style),
        Paragraph(
            f"<b>Generated:</b> "
            f"{datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')}",
            body_style,
        ),
        Paragraph(
            "Research support only. HED is not a safe dose. Docking scores do "
            "not prove binding or efficacy.",
            body_style,
        ),
        Spacer(1, 7),
        Paragraph("Submitted Inputs", heading_style),
    ]

    for key, value in inputs.items():
        if isinstance(value, (dict, list)):
            rendered = json.dumps(value, ensure_ascii=False, indent=2, default=str)
        else:
            rendered = str(value or "Not supplied")

        story.append(
            Paragraph(
                f"<b>{_pdf_escape(key.replace('_', ' ').title())}:</b> "
                f"{_pdf_escape(rendered)}",
                body_style,
            )
        )

    story.append(Paragraph("Calculated Metrics", heading_style))

    for module_name, module_data in metrics.items():
        story.append(
            Paragraph(_pdf_escape(module_name.replace("_", " ").title()), heading_style)
        )
        if not isinstance(module_data, dict):
            continue

        for key, value in module_data.items():
            if isinstance(value, list) and value and isinstance(value[0], dict):
                headers = list(value[0].keys())
                table_data = [[_pdf_escape(header) for header in headers]]
                for row in value:
                    table_data.append(
                        [_pdf_escape(row.get(header, "")) for header in headers]
                    )
                table = Table(table_data, repeatRows=1, hAlign="LEFT")
                table.setStyle(
                    TableStyle(
                        [
                            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9EAF4")),
                            ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#9AAAB5")),
                            ("VALIGN", (0, 0), (-1, -1), "TOP"),
                            ("FONTSIZE", (0, 0), (-1, -1), 7),
                        ]
                    )
                )
                story.extend([table, Spacer(1, 5)])
            else:
                rendered = json.dumps(value, ensure_ascii=False, default=str)
                story.append(
                    Paragraph(
                        f"<b>{_pdf_escape(key)}:</b> {_pdf_escape(rendered)}",
                        body_style,
                    )
                )

    story.append(Paragraph("AI Critical Review", heading_style))

    for line in critique.splitlines():
        stripped = line.strip()
        if not stripped:
            story.append(Spacer(1, 3))
        elif stripped.startswith("## "):
            story.append(Paragraph(_pdf_escape(stripped[3:]), heading_style))
        elif re.match(r"^[-*]\s+", stripped):
            story.append(
                Paragraph(
                    "&#8226;&nbsp;" +
                    _pdf_escape(re.sub(r"^[-*]\s+", "", stripped)),
                    body_style,
                )
            )
        else:
            story.append(Paragraph(_pdf_escape(stripped), body_style))

    pdf.build(story)
    return output.getvalue()


# ---------------------------------------------------------------------------
# Export: Excel
# ---------------------------------------------------------------------------

def make_xlsx(
    inputs: dict[str, Any],
    metrics: dict[str, Any],
    critique: str,
) -> bytes:
    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(
            [{"Field": key, "Value": str(value)} for key, value in inputs.items()]
        ).to_excel(writer, sheet_name="Raw Inputs", index=False)

        in_vitro = metrics.get("in_vitro", {})
        pd.DataFrame(
            in_vitro.get("dose_response", [])
            or [{"Status": "No in-vitro data supplied"}]
        ).to_excel(writer, sheet_name="In Vitro", index=False)

        in_vivo = metrics.get("in_vivo", {})
        pd.DataFrame(
            [{"Metric": key, "Value": json.dumps(value, default=str)}
             for key, value in in_vivo.items()]
            or [{"Metric": "Status", "Value": "No in-vivo data supplied"}]
        ).to_excel(writer, sheet_name="In Vivo PKPD", index=False)

        docking = metrics.get("docking", {})
        pd.DataFrame(
            docking.get("candidates", [])
            or [{"Status": "No docking data supplied"}]
        ).to_excel(writer, sheet_name="Docking", index=False)

        alerts = in_vivo.get("safety_alerts", [])
        pd.DataFrame(
            [{"Severity": "BLOCKING" if alert.startswith("BLOCKING:")
              else "WARNING", "Safety Flag": alert}
             for alert in alerts]
            or [{"Severity": "INFO", "Safety Flag": "No safety flags generated"}]
        ).to_excel(writer, sheet_name="Safety Flags", index=False)

        pd.DataFrame(
            [{"Critique Section": critique}]
        ).to_excel(writer, sheet_name="AI Critique", index=False)

        workbook = writer.book
        for worksheet in workbook.worksheets:
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for cell in worksheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="183B5B")
                cell.alignment = Alignment(wrap_text=True, vertical="top")

            for column_cells in worksheet.columns:
                column_letter = get_column_letter(column_cells[0].column)
                width = min(
                    max(
                        len(str(cell.value or ""))
                        for cell in column_cells
                    ) + 2,
                    60,
                )
                worksheet.column_dimensions[column_letter].width = max(12, width)

            for row in worksheet.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")

    return output.getvalue()


# ---------------------------------------------------------------------------
# UI
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title=APP_TITLE,
    page_icon="🔬",
    layout="wide",
    initial_sidebar_state="expanded",
)

initialize_database()

if "theme" not in st.session_state:
    st.session_state.theme = "light"

st.markdown(
    """
    <style>
        [data-testid="stMetric"] {
            background: var(--secondary-background-color);
            border: 1px solid rgba(127,127,127,0.18);
            border-radius: 12px;
            padding: 14px;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 8px;
        }
        .stTabs [data-baseweb="tab"] {
            height: 44px;
            padding: 0 18px;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


def sign_in_screen() -> None:
    st.title("🔬 " + APP_TITLE)
    st.caption("Secure research analysis workspace")

    login_tab, register_tab = st.tabs(["Sign in", "Create account"])

    with login_tab:
        with st.form("login"):
            username = st.text_input("Username")
            password = st.text_input("Password", type="password")
            submitted = st.form_submit_button("Sign in", type="primary")

        if submitted:
            user_id = authenticate_user(username, password)
            if user_id is None:
                st.error("Invalid username or password.")
            else:
                st.session_state.user_id = user_id
                st.session_state.username = username.strip()
                st.rerun()

    with register_tab:
        with st.form("registration"):
            username = st.text_input("Username")
            password = st.text_input("Password", type="password")
            confirm = st.text_input("Confirm password", type="password")
            submitted = st.form_submit_button("Create account")

        if submitted:
            if password != confirm:
                st.error("Passwords do not match.")
            else:
                success, message = register_user(username, password)
                (st.success if success else st.error)(message)


if "user_id" not in st.session_state:
    sign_in_screen()
    st.stop()


user_id = int(st.session_state.user_id)
username = str(st.session_state.username)


with st.sidebar:
    st.markdown("## 🔬 OncoResearch Hub")
    st.caption("Research analysis platform")
    st.write(f"**User:** {username}")

    page = st.radio(
        "Navigation",
        [
            "Overview",
            "In Vitro",
            "In Vivo / PK",
            "Molecular Docking",
            "AI Oncology Consultant",
            "History & Audit",
            "Reports",
        ],
        label_visibility="collapsed",
    )

    st.divider()
    st.markdown("### AI backend")

    ai_backend = st.radio(
        "Backend",
        ["Ollama - Local", "OpenAI - Cloud"],
    )

    if ai_backend == "Ollama - Local":
        ollama_model = st.text_input("Ollama model", "llama3")
        st.caption(
            "Data is sent to the Ollama endpoint configured on the application server."
        )
    else:
        openai_model = st.text_input("OpenAI model", "gpt-4o-mini")
        openai_key = st.text_input(
            "OpenAI API key",
            value=os.getenv("OPENAI_API_KEY", ""),
            type="password",
        )

    st.divider()
    if st.button("Sign out", use_container_width=True):
        for key in list(st.session_state.keys()):
            del st.session_state[key]
        st.rerun()


st.warning(
    "De-identify patient information. HED is not a validated safe dose, docking "
    "is not experimental proof, and every result requires independent review."
)


# ---------------------------------------------------------------------------
# Overview
# ---------------------------------------------------------------------------

if page == "Overview":
    st.title("Project Overview")
    st.caption("Research execution, safety, analysis readiness, and audit status")

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Workspace", "Oncology")
    col2.metric("Modules", "3")
    col3.metric("AI Providers", "2")
    col4.metric("Export Formats", "3")

    st.subheader("Recent activity")
    analyses = list_analyses(user_id)
    if analyses:
        rows = [
            {
                "Version": analysis["version"],
                "Title": analysis["title"],
                "Created": analysis["created_at"],
                "Provider": analysis["ai_provider"],
                "Model": analysis["ai_model"],
            }
            for analysis in analyses[:8]
        ]
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    else:
        st.info("No analyses have been saved.")

    st.subheader("Workflow readiness")
    readiness = [
        ("In Vitro", "Dose-response and replicate inputs", "Ready"),
        ("In Vivo / PK", "Study-specific limit and PK observations", "Manual check"),
        ("Docking", "Scores and RMSD data", "Screening only"),
        ("Peer review", "Critical review with missing-data checks", "Available"),
    ]
    st.dataframe(
        pd.DataFrame(readiness, columns=["Module", "Requirement", "Status"]),
        use_container_width=True,
        hide_index=True,
    )


# ---------------------------------------------------------------------------
# In Vitro
# ---------------------------------------------------------------------------

elif page == "In Vitro":
    st.title("In Vitro Analysis")
    st.caption("Dose-response, cytotoxicity, and exploratory IC50 estimation")

    with st.form("in_vitro_form"):
        title = st.text_input("Analysis title", "In vitro dose-response")
        cell_model = st.text_input("Cell model")
        drug_name = st.text_input("Drug or compound")
        exposure = st.text_input("Exposure time and unit")
        doses = st.text_input(
            "Concentration values",
            placeholder="0.01, 0.1, 1, 10, 100",
        )
        viability = st.text_input(
            "Viability values (%)",
            placeholder="98, 91, 72, 43, 12",
        )
        biological_replicates = st.number_input(
            "Biological replicates",
            min_value=1,
            value=3,
            step=1,
        )
        submitted = st.form_submit_button(
            "Calculate dose-response",
            type="primary",
        )

    if submitted:
        try:
            metrics = calculate_in_vitro(doses, viability)
            ic50 = metrics["ic50"]

            col1, col2, col3 = st.columns(3)
            col1.metric(
                "Interpolated IC50",
                "Not estimated"
                if ic50["estimate"] is None
                else f"{ic50['estimate']:.6g}",
            )
            col2.metric(
                "Dose points",
                str(len(metrics["dose_response"])),
            )
            col3.metric(
                "Biological replicates",
                str(biological_replicates),
            )

            st.plotly_chart(
                plot_dose_response(metrics["dose_response"], ic50),
                use_container_width=True,
            )

            st.info(ic50["status"])
            if ic50.get("validity_issues"):
                for issue in ic50["validity_issues"]:
                    st.warning(issue)

            st.dataframe(
                pd.DataFrame(metrics["dose_response"]),
                use_container_width=True,
                hide_index=True,
            )

            st.session_state["draft_metrics"] = {"in_vitro": metrics}
            st.session_state["draft_inputs"] = {
                "title": title,
                "cell_model": cell_model,
                "drug_name": drug_name,
                "exposure": exposure,
                "doses": doses,
                "viability": viability,
                "biological_replicates": biological_replicates,
            }
        except Exception as exc:
            st.error(str(exc))


# ---------------------------------------------------------------------------
# In Vivo / PK
# ---------------------------------------------------------------------------

elif page == "In Vivo / PK":
    st.title("In Vivo and PK/PD")
    st.caption("HED scaling, PK half-life screening, and study-specific safety alerts")

    with st.form("in_vivo_form"):
        title = st.text_input("Analysis title", "In vivo and PK/PD")
        species = st.selectbox(
            "Animal species",
            [species_name for species_name in KM_FACTORS if species_name != "Human"],
        )
        dose = st.number_input(
            "Animal dose",
            min_value=0.000001,
            value=1.0,
            format="%.6f",
        )
        has_limit = st.checkbox("Use a protocol-specific dose limit")
        limit = None
        limit_source = ""

        if has_limit:
            limit = st.number_input(
                "Protocol-specific limit (mg/kg)",
                min_value=0.000001,
                value=1.0,
                format="%.6f",
            )
            limit_source = st.text_input(
                "Limit source or institutional rationale",
            )

        pk_times = st.text_input(
            "PK times",
            placeholder="0, 1, 2, 4, 8",
        )
        pk_concentrations = st.text_input(
            "PK concentrations",
            placeholder="100, 72, 48, 25, 8",
        )

        submitted = st.form_submit_button(
            "Calculate HED and PK",
            type="primary",
        )

    if submitted:
        try:
            hed = calculate_hed(
                species,
                float(dose),
                float(limit) if has_limit else None,
                limit_source,
            )
            pk = calculate_half_life(pk_times, pk_concentrations)

            metrics = {
                "in_vivo": hed,
                "pkpd": pk,
            }

            col1, col2, col3 = st.columns(3)
            col1.metric("Calculated HED", f"{hed['hed_mg_per_kg']:.6g} mg/kg")
            col2.metric(
                "Apparent half-life",
                "Not estimated"
                if pk["half_life"] is None
                else f"{pk['half_life']:.6g}",
            )
            col3.metric(
                "Blocking alerts",
                str(
                    sum(
                        1
                        for alert in hed["safety_alerts"]
                        if alert.startswith("BLOCKING:")
                    )
                ),
            )

            st.plotly_chart(plot_hed(hed), use_container_width=True)

            if pk_times.strip() and pk_concentrations.strip():
                times = parse_float_list(pk_times, "PK times")
                concentrations = parse_float_list(
                    pk_concentrations,
                    "PK concentrations",
                )
                st.plotly_chart(
                    plot_pk(times, concentrations, pk),
                    use_container_width=True,
                )

            for alert in hed["safety_alerts"]:
                if alert.startswith("BLOCKING"):
                    st.error(alert)
                else:
                    st.warning(alert)

            st.info(pk["status"])
            st.caption(hed["disclaimer"])

            st.session_state["draft_metrics"] = metrics
            st.session_state["draft_inputs"] = {
                "title": title,
                "species": species,
                "animal_dose_mg_per_kg": dose,
                "protocol_limit_mg_per_kg":
                    float(limit) if has_limit else None,
                "protocol_limit_source": limit_source,
                "pk_times": pk_times,
                "pk_concentrations": pk_concentrations,
            }
        except Exception as exc:
            st.error(str(exc))


# ---------------------------------------------------------------------------
# Docking
# ---------------------------------------------------------------------------

elif page == "Molecular Docking":
    st.title("Molecular Docking")
    st.caption("Candidate ranking, RMSD inspection, and docking-viewer preparation")

    docking_tab, structure_tab = st.tabs(["Docking results", "3D structure viewer"])

    with docking_tab:
        with st.form("docking_form"):
            title = st.text_input("Analysis title", "Molecular docking analysis")
            docking_rows = st.text_area(
                "One candidate per line",
                placeholder=(
                    "compound_A,EGFR,-8.2,1.4\n"
                    "compound_B,EGFR,-5.7,2.8"
                ),
                height=150,
            )
            rmsd_threshold = st.number_input(
                "RMSD warning threshold (Å)",
                min_value=0.0,
                value=2.0,
                step=0.1,
            )
            temperature = st.number_input(
                "Temperature for theoretical Ki (K)",
                min_value=1.0,
                value=298.15,
                step=0.1,
            )
            submitted = st.form_submit_button(
                "Rank docking candidates",
                type="primary",
            )

        if submitted:
            try:
                metrics = calculate_docking(
                    docking_rows,
                    float(rmsd_threshold),
                    float(temperature),
                )
                candidates = metrics["candidates"]

                if not candidates:
                    st.warning("No docking candidates were supplied.")
                else:
                    col1, col2, col3 = st.columns(3)
                    col1.metric("Candidates", str(len(candidates)))
                    col2.metric(
                        "Weak interactions",
                        str(
                            sum(
                                1
                                for candidate in candidates
                                if candidate["Weak interaction flag"]
                            )
                        ),
                    )
                    col3.metric(
                        "RMSD warnings",
                        str(
                            sum(
                                1
                                for candidate in candidates
                                if candidate["RMSD threshold flag"]
                            )
                        ),
                    )

                    st.plotly_chart(
                        plot_docking(candidates),
                        use_container_width=True,
                    )
                    st.dataframe(
                        pd.DataFrame(candidates),
                        use_container_width=True,
                        hide_index=True,
                    )
                    st.caption(metrics["interpretation"])

                    st.session_state["draft_metrics"] = {
                        "docking": metrics
                    }
                    st.session_state["draft_inputs"] = {
                        "title": title,
                        "docking_rows": docking_rows,
                        "rmsd_threshold_angstrom": rmsd_threshold,
                        "temperature_kelvin": temperature,
                    }
            except Exception as exc:
                st.error(str(exc))

    with structure_tab:
        st.subheader("Protein-Ligand 3D Viewer")
        ligand_name = st.text_input("Ligand or pose identifier")
        pdb_source = st.text_area(
            "PDB text",
            height=180,
            placeholder="Paste PDB formatted text here...",
        )
        if not pdb_source.strip():
            st.caption(
                "Example PDB data can be fetched separately and pasted here. "
                "Do not use third-party data without confirming licensing and relevance."
            )
        render_structure_viewer(pdb_source, ligand_name)


# ---------------------------------------------------------------------------
# AI consultant
# ---------------------------------------------------------------------------

elif page == "AI Oncology Consultant":
    st.title("AI Oncology Consultant")
    st.caption(
        "Challenging, structured scientific review — not clinical decision support"
    )

    if "chat_history" not in st.session_state:
        st.session_state.chat_history = []

    for role, message in st.session_state.chat_history:
        with st.chat_message(role):
            st.markdown(message)

    question = st.chat_input(
        "Ask a question or submit a protocol, calculation, or critique request"
    )

    if question:
        st.session_state.chat_history.append(("user", question))
        with st.chat_message("user"):
            st.markdown(question)

        payload = {
            "question": question,
            "draft_inputs": st.session_state.get("draft_inputs", {}),
            "draft_metrics": st.session_state.get("draft_metrics", {}),
        }

        try:
            with st.chat_message("assistant"):
                with st.spinner("Conducting critical review..."):
                    if ai_backend == "Ollama - Local":
                        response = run_ollama(ollama_model, payload)
                    else:
                        if not openai_key.strip():
                            raise ValueError("Enter an OpenAI API key.")
                        response = run_openai(openai_model, openai_key, payload)

                    validate_critique(response)
                    st.markdown(response)

            st.session_state.chat_history.append(("assistant", response))
            st.session_state["last_critique"] = response
        except Exception as exc:
            st.error(str(exc))


# ---------------------------------------------------------------------------
# History and audit
# ---------------------------------------------------------------------------

elif page == "History & Audit":
    st.title("History & Audit Log")
    analyses = list_analyses(user_id)

    if not analyses:
        st.info("No saved analyses.")
    else:
        overview = pd.DataFrame(
            [
                {
                    "Version": analysis["version"],
                    "Title": analysis["title"],
                    "Created": analysis["created_at"],
                    "Provider": analysis["ai_provider"],
                    "Model": analysis["ai_model"],
                }
                for analysis in analyses
            ]
        )
        st.dataframe(overview, use_container_width=True, hide_index=True)

        labels = {
            f"v{analysis['version']} — {analysis['title']} — "
            f"{analysis['created_at']}": analysis
            for analysis in analyses
        }

        selected_label = st.selectbox("Inspect analysis", list(labels))
        selected = labels[selected_label]

        inputs = json.loads(selected["inputs_json"])
        metrics = json.loads(selected["metrics_json"])

        st.subheader(f"Version {selected['version']}: {selected['title']}")
        st.json({"inputs": inputs, "metrics": metrics})

        if selected["critique"]:
            st.subheader("Saved Critique")
            st.markdown(selected["critique"])

        st.subheader("Compare versions")
        if len(analyses) >= 2:
            compare_labels = st.multiselect(
                "Select exactly two versions",
                list(labels),
                max_selections=2,
            )
            if len(compare_labels) == 2:
                first = labels[compare_labels[0]]
                second = labels[compare_labels[1]]
                st.json(
                    {
                        "first": {
                            "version": first["version"],
                            "metrics": json.loads(first["metrics_json"]),
                        },
                        "second": {
                            "version": second["version"],
                            "metrics": json.loads(second["metrics_json"]),
                        },
                    }
                )


# ---------------------------------------------------------------------------
# Reports
# ---------------------------------------------------------------------------

elif page == "Reports":
    st.title("Publication-Ready Reports")
    st.caption(
        "Compile module outputs, inputs, safety flags, and AI critique "
        "for independent scientific review."
    )

    with st.form("report_form"):
        title = st.text_input("Report title", "OncoResearch Hub Report")
        st.markdown("### Reported Module Data")
        use_in_vitro = st.checkbox("Include In Vitro", value=True)
        use_in_vivo = st.checkbox("Include In Vivo / PKPD", value=True)
        use_docking = st.checkbox("Include Molecular Docking", value=True)
        critique = st.text_area(
            "AI critique",
            value=st.session_state.get("last_critique", ""),
            height=220,
        )
        generate = st.form_submit_button(
            "Prepare report exports",
            type="primary",
        )

    if generate:
        draft_inputs = st.session_state.get("draft_inputs", {})
        draft_metrics = st.session_state.get("draft_metrics", {})

        selected_metrics: dict[str, Any] = {}
        if use_in_vitro and "in_vitro" in draft_metrics:
            selected_metrics["in_vitro"] = draft_metrics["in_vitro"]
        if use_in_vivo:
            if "in_vivo" in draft_metrics:
                selected_metrics["in_vivo"] = draft_metrics["in_vivo"]
            if "pkpd" in draft_metrics:
                selected_metrics["pkpd"] = draft_metrics["pkpd"]
        if use_docking and "docking" in draft_metrics:
            selected_metrics["docking"] = draft_metrics["docking"]

        if not critique.strip():
            critique = (
                "## 1. Critical Flaws & Safety Alerts\n"
                "No AI review is present. Independent review is required.\n\n"
                "## 2. Cross-Module Consistency Check\n"
                "Not assessed.\n\n"
                "## 3. Required Protocol Corrections\n"
                "Not assessed.\n\n"
                "## 4. Next-Step Experimental Roadmap\n"
                "Obtain independent scientific and statistical review."
            )

        docx_data = make_docx(
            title,
            draft_inputs,
            selected_metrics,
            critique,
        )
        pdf_data = make_pdf(
            title,
            draft_inputs,
            selected_metrics,
            critique,
        )
        xlsx_data = make_xlsx(
            draft_inputs,
            selected_metrics,
            critique,
        )

        st.success("Report artifacts prepared.")

        col1, col2, col3 = st.columns(3)
        with col1:
            st.download_button(
                "Download DOCX",
                docx_data,
                file_name="oncoresearch_report.docx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "wordprocessingml.document"
                ),
                use_container_width=True,
            )
        with col2:
            st.download_button(
                "Download PDF",
                pdf_data,
                file_name="oncoresearch_report.pdf",
                mime="application/pdf",
                use_container_width=True,
            )
        with col3:
            st.download_button(
                "Download Excel",
                xlsx_data,
                file_name="oncoresearch_report.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True,
            )
