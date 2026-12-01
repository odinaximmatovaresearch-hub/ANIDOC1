"""
OncoResearch Hub

A secure Streamlit research workspace for:
- In vitro dose-response analysis
- In vivo HED and PK/PD screening
- Molecular docking ranking
- AI-assisted oncology peer review
- SQLite history and audit logging
- DOCX, PDF, and XLSX reporting
"""

from __future__ import annotations

import bcrypt
import html
import json
import math
import os
import re
import sqlite3
from datetime import datetime, timezone
from io import BytesIO
from typing import Any

import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st
import streamlit.components.v1 as components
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
}

CRITICAL_REVIEW_PROMPT = """
You are a rigorous oncology scientist and scientific peer reviewer.

Do not blindly agree, flatter the author, or invent data, references,
calculations, p-values, sample sizes, or results.

Review:
- Methodological quality, controls, randomization, blinding, bias
- Biological and technical replicate structure
- Sample-size rationale, power, effect sizes, confidence intervals
- P-value misuse, multiple-testing, missing data, and selective reporting
- Survival assumptions, censoring, competing risks, and event counts
- IC50 assumptions and nonlinear dose-response fitting
- HED scaling and the distinction between HED and an actual MTD
- Docking scoring and the distinction between calculated affinity and evidence
  of physical binding or efficacy
- Assumptions that cannot be evaluated from the supplied information

Return exactly these sections:

## 1. Critical Flaws & Safety Alerts
## 2. Cross-Module Consistency Check
## 3. Required Protocol Corrections
## 4. Next-Step Experimental Roadmap

For each concern, explain the evidence, scientific consequence, and a concrete
correction. Clearly label missing information and non-assessable findings.

This is research-support content, not patient-specific clinical advice or formal
scientific approval.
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
    """Create all tables. This function is also safe to run repeatedly."""
    with db_connect() as connection:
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
                title TEXT NOT NULL,
                created_at TEXT NOT NULL,
                inputs_json TEXT NOT NULL,
                metrics_json TEXT NOT NULL,
                critique TEXT NOT NULL,
                ai_provider TEXT NOT NULL,
                ai_model TEXT NOT NULL,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE,
                UNIQUE(user_id, version)
            );

            CREATE TABLE IF NOT EXISTS audit_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                analysis_id INTEGER,
                event_type TEXT NOT NULL,
                details TEXT,
                created_at TEXT NOT NULL,
                FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE,
                FOREIGN KEY (analysis_id)
                    REFERENCES analyses(id) ON DELETE SET NULL
            );

            CREATE INDEX IF NOT EXISTS idx_analyses_user_version
            ON analyses(user_id, version DESC);

            CREATE INDEX IF NOT EXISTS idx_audit_user_created
            ON audit_events(user_id, created_at DESC);
            """
        )


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def register_user(username: str, password: str) -> tuple[bool, str]:
    username = username.strip()

    if not re.fullmatch(r"[A-Za-z0-9_.-]{3,32}", username):
        return False, (
            "Username must contain 3–32 letters, digits, periods, "
            "underscores, or hyphens."
        )

    if len(password) < 12:
        return False, "Password must contain at least 12 characters."

    password_bytes = password.encode("utf-8")
    if len(password_bytes) > 72:
        return False, "Password must not exceed 72 UTF-8 bytes."

    password_hash = bcrypt.hashpw(password_bytes, bcrypt.gensalt())

    try:
        with db_connect() as connection:
            connection.execute(
                """
                INSERT INTO users(username, password_hash, created_at)
                VALUES (?, ?, ?)
                """,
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
        matches = bcrypt.checkpw(
            password.encode("utf-8"),
            row["password_hash"],
        )
        return int(row["id"]) if matches else None
    except (TypeError, ValueError):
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
                user_id,
                analysis_id,
                event_type,
                details,
                created_at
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
        "analysis_saved",
        "Saved analysis and calculated metrics.",
    )
    return analysis_id


def list_analyses(user_id: int) -> list[sqlite3.Row]:
    with db_connect() as connection:
        return list(
            connection.execute(
                """
                SELECT
                    id,
                    version,
                    title,
                    created_at,
                    inputs_json,
                    metrics_json,
                    critique,
                    ai_provider,
                    ai_model
                FROM analyses
                WHERE user_id = ?
                ORDER BY version DESC
                """,
                (user_id,),
            ).fetchall()
        )


def list_audit_events(user_id: int) -> list[sqlite3.Row]:
    with db_connect() as connection:
        return list(
            connection.execute(
                """
                SELECT
                    analysis_id,
                    event_type,
                    details,
                    created_at
                FROM audit_events
                WHERE user_id = ?
                ORDER BY created_at DESC
                LIMIT 500
                """,
                (user_id,),
            ).fetchall()
        )


# ---------------------------------------------------------------------------
# Numeric parsing
# ---------------------------------------------------------------------------

def parse_float_list(raw: str, label: str) -> list[float]:
    values: list[float] = []

    for item in raw.split(","):
        item = item.strip()
        if not item:
            continue

        try:
            value = float(item)
        except ValueError:
            raise ValueError(f"{label} contains an invalid number: {item}")

        if not math.isfinite(value):
            raise ValueError(f"{label} contains a non-finite number.")

        values.append(value)

    if not values:
        raise ValueError(f"{label} cannot be empty.")

    return values


# ---------------------------------------------------------------------------
# In vitro
# ---------------------------------------------------------------------------

def calculate_in_vitro(
    concentration_text: str,
    viability_text: str,
) -> dict[str, Any]:
    concentrations = parse_float_list(concentration_text, "Concentrations")
    viability = parse_float_list(viability_text, "Viability")

    if len(concentrations) != len(viability):
        raise ValueError(
            "Concentration and viability lists must contain the same "
            "number of values."
        )

    if len(concentrations) < 3:
        raise ValueError("At least three dose points are required.")

    if any(value <= 0 for value in concentrations):
        raise ValueError("Concentrations must be positive.")

    if any(value < 0 or value > 100 for value in viability):
        raise ValueError("Viability values must be between 0 and 100.")

    pairs = sorted(
        zip(concentrations, viability),
        key=lambda pair: pair[0],
    )

    if len({concentration for concentration, _ in pairs}) != len(pairs):
        raise ValueError("Concentration values must be distinct.")

    upward_steps = sum(
        1
        for (_, previous), (_, current) in zip(pairs, pairs[1:])
        if current > previous + 5.0
    )

    crossings: list[float] = []

    for (x1, y1), (x2, y2) in zip(pairs, pairs[1:]):
        if (y1 - 50.0) * (y2 - 50.0) <= 0 and y1 != y2:
            fraction = (50.0 - y1) / (y2 - y1)
            log_ic50 = math.log10(x1) + fraction * (
                math.log10(x2) - math.log10(x1)
            )
            crossings.append(10 ** log_ic50)

    validity_issues: list[str] = []

    if len(pairs) < 4:
        validity_issues.append(
            "Fewer than four dose points. The IC50 estimate is highly uncertain."
        )

    if upward_steps:
        validity_issues.append(
            "At least one viability value increases by more than five percentage "
            "points with dose."
        )

    if len(crossings) > 1:
        validity_issues.append(
            "Multiple crossings of 50% viability were found."
        )

    if crossings:
        ic50 = crossings[0]
        status = (
            "Simple log-linear interpolation; this is not a fitted "
            "nonlinear dose-response model."
        )
    else:
        ic50 = None
        status = "The observed dose range does not bracket 50% viability."

    rows = [
        {
            "Concentration": concentration,
            "Viability (%)": viability_value,
            "Cytotoxicity (%)": 100.0 - viability_value,
        }
        for concentration, viability_value in pairs
    ]

    return {
        "dose_response": rows,
        "ic50": ic50,
        "status": status,
        "validity_issues": validity_issues,
        "upward_steps_over_5_percent": upward_steps,
        "interpretation": (
            "Cytotoxicity is calculated as 100 minus viability. "
            "IC50 is an exploratory interpolation and is not a validated "
            "four-parameter logistic fit."
        ),
    }


# ---------------------------------------------------------------------------
# In vivo / HED and PK/PD
# ---------------------------------------------------------------------------

def calculate_hed(
    species: str,
    animal_dose_mg_per_kg: float,
    user_limit_mg_per_kg: float | None,
    limit_source: str,
) -> dict[str, Any]:
    if species not in KM_FACTORS:
        raise ValueError("Select a valid animal species.")

    if not math.isfinite(animal_dose_mg_per_kg):
        raise ValueError("Animal dose must be finite.")

    if animal_dose_mg_per_kg <= 0:
        raise ValueError("Animal dose must be greater than zero.")

    animal_km = KM_FACTORS[species]
    human_km = 37.0
    hed = animal_dose_mg_per_kg * animal_km / human_km

    alerts: list[str] = []

    if user_limit_mg_per_kg is None:
        alerts.append(
            "No protocol-specific safety threshold was supplied. "
            "Dose approval is not possible."
        )
    else:
        if not math.isfinite(user_limit_mg_per_kg):
            raise ValueError("Study limit must be finite.")

        if user_limit_mg_per_kg <= 0:
            raise ValueError("Study limit must be greater than zero.")

        if not limit_source.strip():
            alerts.append(
                "BLOCKING: The entered limit has no documented source or rationale."
            )

        if hed > user_limit_mg_per_kg:
            alerts.append(
                "BLOCKING: Calculated HED "
                f"{hed:.6g} mg/kg exceeds the user-entered limit "
                f"{user_limit_mg_per_kg:.6g} mg/kg."
            )

    return {
        "species": species,
        "animal_km": animal_km,
        "human_km": human_km,
        "animal_dose_mg_per_kg": animal_dose_mg_per_kg,
        "hed_mg_per_kg": hed,
        "study_limit_mg_per_kg": user_limit_mg_per_kg,
        "limit_source": limit_source.strip(),
        "safety_alerts": alerts,
        "disclaimer": (
            "HED is a body-surface-area scaling estimate, not a safe dose, "
            "MTD, or clinical recommendation."
        ),
    }


def calculate_half_life(
    time_text: str,
    concentration_text: str,
) -> dict[str, Any]:
    if not time_text.strip() and not concentration_text.strip():
        return {
            "half_life": None,
            "status": "PK data were not supplied.",
            "r_squared": None,
        }

    times = parse_float_list(time_text, "PK times")
    concentrations = parse_float_list(
        concentration_text,
        "PK concentrations",
    )

    if len(times) != len(concentrations):
        raise ValueError(
            "PK time and concentration lists must have equal lengths."
        )

    if len(times) < 3:
        raise ValueError(
            "At least three paired PK observations are required."
        )

    if any(value < 0 for value in times):
        raise ValueError("PK times must be non-negative.")

    if any(value <= 0 for value in concentrations):
        raise ValueError("PK concentrations must be positive.")

    pairs = sorted(zip(times, concentrations), key=lambda pair: pair[0])

    if len({time for time, _ in pairs}) != len(pairs):
        raise ValueError("PK time values must be distinct.")

    x = [time for time, _ in pairs]
    y = [math.log(concentration) for _, concentration in pairs]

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

    r_squared = (
        1.0 - residual_sum / total_sum
        if total_sum > 0
        else None
    )

    if slope >= 0:
        return {
            "half_life": None,
            "status": (
                "The concentrations do not show a declining log-linear "
                "terminal phase."
            ),
            "r_squared": r_squared,
        }

    half_life = math.log(2.0) / abs(slope)

    return {
        "half_life": half_life,
        "status": (
            "Exploratory log-linear terminal-phase half-life estimate."
        ),
        "r_squared": r_squared,
        "pk_points": [
            {"Time": time, "Concentration": concentration}
            for time, concentration in pairs
        ],
    }


# ---------------------------------------------------------------------------
# Molecular docking
# ---------------------------------------------------------------------------

def calculate_docking(
    docking_text: str,
    rmsd_threshold: float,
    temperature_kelvin: float,
) -> dict[str, Any]:
    if rmsd_threshold < 0:
        raise ValueError("RMSD threshold must be non-negative.")

    if temperature_kelvin <= 0:
        raise ValueError("Temperature must be greater than zero.")

    candidates: list[dict[str, Any]] = []

    for line_number, raw_line in enumerate(docking_text.splitlines(), start=1):
        line = raw_line.strip()

        if not line or line.startswith("#"):
            continue

        fields = [field.strip() for field in line.split(",")]

        if len(fields) != 4:
            raise ValueError(
                f"Docking line {line_number} must be: "
                "ligand,receptor,deltaG_kcal_mol,RMSD_angstrom"
            )

        ligand, receptor, delta_g_raw, rmsd_raw = fields

        if not ligand or not receptor:
            raise ValueError(
                f"Docking line {line_number}: ligand and receptor are required."
            )

        try:
            delta_g = float(delta_g_raw)
            rmsd = float(rmsd_raw)
        except ValueError:
            raise ValueError(
                f"Docking line {line_number}: Delta G and RMSD must be numeric."
            )

        if not math.isfinite(delta_g) or not math.isfinite(rmsd):
            raise ValueError(
                f"Docking line {line_number}: numeric values must be finite."
            )

        if rmsd < 0:
            raise ValueError(
                f"Docking line {line_number}: RMSD cannot be negative."
            )

        gas_constant = 0.0019872041
        exponent = delta_g / (gas_constant * temperature_kelvin)

        try:
            theoretical_ki = (
                math.exp(exponent)
                if exponent < 700
                else float("inf")
            )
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

    candidates.sort(
        key=lambda candidate: candidate["Delta G (kcal/mol)"]
    )

    for rank, candidate in enumerate(candidates, start=1):
        candidate["Rank"] = rank

    return {
        "candidates": candidates,
        "rmsd_threshold_angstrom": rmsd_threshold,
        "temperature_kelvin": temperature_kelvin,
        "interpretation": (
            "Docking scores are model-dependent screening estimates. "
            "They do not prove physical binding, inhibition, selectivity, "
            "or efficacy. The theoretical Ki conversion is not an "
            "experimental binding constant."
        ),
    }


# ---------------------------------------------------------------------------
# AI backends
# ---------------------------------------------------------------------------

def run_ollama(
    model: str,
    payload: dict[str, Any],
) -> str:
    base_url = os.getenv(
        "OLLAMA_URL",
        "http://localhost:11434",
    ).rstrip("/")

    response = requests.post(
        f"{base_url}/api/chat",
        json={
            "model": model,
            "stream": False,
            "messages": [
                {
                    "role": "system",
                    "content": CRITICAL_REVIEW_PROMPT,
                },
                {
                    "role": "user",
                    "content": (
                        "Critically review this submission. "
                        "Do not assume missing details.\n\n"
                        + json.dumps(
                            payload,
                            ensure_ascii=False,
                            indent=2,
                            default=str,
                        )
                    ),
                },
            ],
            "options": {
                "temperature": 0.1,
            },
        },
        timeout=180,
    )

    response.raise_for_status()
    critique = (
        response.json()
        .get("message", {})
        .get("content", "")
        .strip()
    )

    if not critique:
        raise RuntimeError("Ollama returned an empty response.")

    return critique


def run_openai(
    model: str,
    api_key: str,
    payload: dict[str, Any],
) -> str:
    client = OpenAI(
        api_key=api_key,
        timeout=120,
        max_retries=2,
    )

    response = client.chat.completions.create(
        model=model,
        temperature=0.1,
        messages=[
            {
                "role": "system",
                "content": CRITICAL_REVIEW_PROMPT,
            },
            {
                "role": "user",
                "content": (
                    "Critically review this submission. "
                    "Do not assume missing details.\n\n"
                    + json.dumps(
                        payload,
                        ensure_ascii=False,
                        indent=2,
                        default=str,
                    )
                ),
            },
        ],
    )

    critique = response.choices[0].message.content

    if not critique or not critique.strip():
        raise RuntimeError("OpenAI returned an empty response.")

    return critique.strip()


def validate_critique(critique: str) -> None:
    required = (
        "## 1. Critical Flaws & Safety Alerts",
        "## 2. Cross-Module Consistency Check",
        "## 3. Required Protocol Corrections",
        "## 4. Next-Step Experimental Roadmap",
    )

    missing = [
        heading
        for heading in required
        if heading not in critique
    ]

    if missing:
        raise ValueError(
            "The AI response did not contain the required review structure."
        )


# ---------------------------------------------------------------------------
# Plotly charts
# ---------------------------------------------------------------------------

def plot_dose_response(
    rows: list[dict[str, Any]],
    ic50: float | None,
) -> go.Figure:
    figure = go.Figure()

    figure.add_trace(
        go.Scatter(
            x=[row["Concentration"] for row in rows],
            y=[row["Viability (%)"] for row in rows],
            mode="markers",
            marker={
                "size": 10,
                "color": "#16A6A1",
            },
            name="Observed viability",
        )
    )

    if ic50 is not None:
        figure.add_vline(
            x=ic50,
            line_dash="dash",
            line_color="#C43D4D",
            annotation_text=f"Interpolated IC50: {ic50:.4g}",
        )

    figure.update_layout(
        template="plotly_white",
        title="In Vitro Dose-Response",
        xaxis={
            "title": "Concentration",
            "type": "log",
        },
        yaxis={
            "title": "Cell viability (%)",
            "range": [0, 105],
        },
        height=430,
    )

    return figure


def plot_hed(hed: dict[str, Any]) -> go.Figure:
    traces = [
        go.Bar(
            x=["Calculated HED"],
            y=[hed["hed_mg_per_kg"]],
            name="Calculated HED",
            marker_color="#16A6A1",
        )
    ]

    limit = hed["study_limit_mg_per_kg"]

    if limit is not None:
        traces.append(
            go.Bar(
                x=["User-supplied limit"],
                y=[limit],
                name="Study limit",
                marker_color="#D68B22",
            )
        )

    figure = go.Figure(data=traces)

    figure.update_layout(
        template="plotly_white",
        title="HED versus Entered Study Limit",
        yaxis={"title": "mg/kg"},
        height=390,
    )

    return figure


def plot_pk(pk_points: list[dict[str, Any]]) -> go.Figure:
    figure = go.Figure(
        go.Scatter(
            x=[point["Time"] for point in pk_points],
            y=[point["Concentration"] for point in pk_points],
            mode="markers",
            marker={
                "size": 10,
                "color": "#16A6A1",
            },
            name="Observed concentration",
        )
    )

    figure.update_layout(
        template="plotly_white",
        title="PK Concentration-Time",
        xaxis={"title": "Time"},
        yaxis={
            "title": "Concentration",
            "type": "log",
        },
        height=390,
    )

    return figure


def plot_docking(
    candidates: list[dict[str, Any]],
) -> go.Figure:
    figure = go.Figure(
        go.Bar(
            x=[
                candidate["Delta G (kcal/mol)"]
                for candidate in candidates
            ],
            y=[
                candidate["Ligand"]
                for candidate in candidates
            ],
            orientation="h",
            marker={
                "color": [
                    "#C43D4D"
                    if candidate["Weak interaction flag"]
                    else "#16A6A1"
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
        title="Docking Energy Ranking",
        xaxis={"title": "Delta G (kcal/mol)"},
        yaxis={"autorange": "reversed"},
        height=420,
    )

    return figure


# ---------------------------------------------------------------------------
# Word exporter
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

    title_paragraph = document.add_heading(
        "OncoResearch Hub — Analysis Report",
        level=0,
    )
    title_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT

    document.add_paragraph(f"Analysis: {title}")
    document.add_paragraph(
        "Generated: "
        + datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    )
    document.add_paragraph(
        "Research support only. HED is not a safe dose. Docking scores "
        "do not prove binding or efficacy."
    )

    document.add_heading("Executive Summary", level=1)

    summary_items: list[str] = []

    if "in_vitro" in metrics:
        ic50 = metrics["in_vitro"]["ic50"]
        summary_items.append(
            "Interpolated IC50: "
            + (
                "Not estimated"
                if ic50 is None
                else f"{ic50:.6g}"
            )
        )

    if "in_vivo" in metrics:
        hed = metrics["in_vivo"]
        summary_items.append(
            f"Calculated HED: "
            f"{hed['hed_mg_per_kg']:.6g} mg/kg"
        )

        if any(
            alert.startswith("BLOCKING:")
            for alert in hed["safety_alerts"]
        ):
            summary_items.append("Safety status: BLOCKING ALERT")
        else:
            summary_items.append(
                "Safety status: No supplied-limit exceedance detected"
            )

    if "docking" in metrics:
        summary_items.append(
            f"Docking candidates: "
            f"{len(metrics['docking']['candidates'])}"
        )

    if not summary_items:
        summary_items.append("No computational metrics were supplied.")

    for item in summary_items:
        document.add_paragraph(item, style="List Bullet")

    document.add_heading("Submitted Inputs", level=1)

    for key, value in inputs.items():
        document.add_heading(
            key.replace("_", " ").title(),
            level=2,
        )

        if isinstance(value, (dict, list)):
            document.add_paragraph(
                json.dumps(
                    value,
                    ensure_ascii=False,
                    indent=2,
                    default=str,
                )
            )
        else:
            document.add_paragraph(str(value or "Not supplied"))

    document.add_heading("Calculated Metrics", level=1)

    for module_name, module_data in metrics.items():
        document.add_heading(
            module_name.replace("_", " ").title(),
            level=2,
        )

        if not isinstance(module_data, dict):
            document.add_paragraph(str(module_data))
            continue

        for key, value in module_data.items():
            if (
                isinstance(value, list)
                and value
                and isinstance(value[0], dict)
            ):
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
                    + json.dumps(
                        value,
                        ensure_ascii=False,
                        default=str,
                    )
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
# PDF exporter
# ---------------------------------------------------------------------------

def pdf_escape(value: Any) -> str:
    return html.escape(str(value), quote=False)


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

    base_styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "HubTitle",
        parent=base_styles["Title"],
        fontSize=18,
        leading=23,
        textColor=colors.HexColor("#183B5B"),
        alignment=TA_LEFT,
    )

    heading_style = ParagraphStyle(
        "HubHeading",
        parent=base_styles["Heading2"],
        fontSize=12,
        leading=15,
        textColor=colors.HexColor("#183B5B"),
        spaceBefore=9,
        spaceAfter=5,
        keepWithNext=True,
    )

    body_style = ParagraphStyle(
        "HubBody",
        parent=base_styles["BodyText"],
        fontSize=8.5,
        leading=11,
        wordWrap="CJK",
        spaceAfter=4,
    )

    story = [
        Paragraph(
            "OncoResearch Hub — Analysis Report",
            title_style,
        ),
        Paragraph(
            f"<b>Analysis:</b> {pdf_escape(title)}",
            body_style,
        ),
        Paragraph(
            "<b>Generated:</b> "
            + datetime.now(timezone.utc).strftime(
                "%Y-%m-%d %H:%M UTC"
            ),
            body_style,
        ),
        Paragraph(
            "Research support only. HED is not a safe dose. Docking scores "
            "do not prove binding or efficacy.",
            body_style,
        ),
        Spacer(1, 7),
        Paragraph("Submitted Inputs", heading_style),
    ]

    for key, value in inputs.items():
        if isinstance(value, (dict, list)):
            rendered = json.dumps(
                value,
                ensure_ascii=False,
                indent=2,
                default=str,
            )
        else:
            rendered = str(value or "Not supplied")

        story.append(
            Paragraph(
                f"<b>{pdf_escape(key.replace('_', ' ').title())}:</b> "
                f"{pdf_escape(rendered)}",
                body_style,
            )
        )

    story.append(Paragraph("Calculated Metrics", heading_style))

    for module_name, module_data in metrics.items():
        story.append(
            Paragraph(
                pdf_escape(
                    module_name.replace("_", " ").title()
                ),
                heading_style,
            )
        )

        if not isinstance(module_data, dict):
            continue

        for key, value in module_data.items():
            if (
                isinstance(value, list)
                and value
                and isinstance(value[0], dict)
            ):
                headers = list(value[0].keys())
                table_data = [
                    [pdf_escape(header) for header in headers]
                ]

                for row in value:
                    table_data.append(
                        [
                            pdf_escape(row.get(header, ""))
                            for header in headers
                        ]
                    )

                table = Table(
                    table_data,
                    repeatRows=1,
                    hAlign="LEFT",
                )
                table.setStyle(
                    TableStyle(
                        [
                            (
                                "BACKGROUND",
                                (0, 0),
                                (-1, 0),
                                colors.HexColor("#D9EAF4"),
                            ),
                            (
                                "GRID",
                                (0, 0),
                                (-1, -1),
                                0.35,
                                colors.HexColor("#9AAAB5"),
                            ),
                            (
                                "VALIGN",
                                (0, 0),
                                (-1, -1),
                                "TOP",
                            ),
                            (
                                "FONTSIZE",
                                (0, 0),
                                (-1, -1),
                                7,
                            ),
                        ]
                    )
                )
                story.extend([table, Spacer(1, 5)])
            else:
                rendered = json.dumps(
                    value,
                    ensure_ascii=False,
                    default=str,
                )
                story.append(
                    Paragraph(
                        f"<b>{pdf_escape(key)}:</b> "
                        f"{pdf_escape(rendered)}",
                        body_style,
                    )
                )

    story.append(Paragraph("AI Critical Review", heading_style))

    for line in critique.splitlines():
        stripped = line.strip()

        if not stripped:
            story.append(Spacer(1, 3))
        elif stripped.startswith("## "):
            story.append(
                Paragraph(
                    pdf_escape(stripped[3:]),
                    heading_style,
                )
            )
        elif re.match(r"^[-*]\s+", stripped):
            story.append(
                Paragraph(
                    "&#8226;&nbsp;"
                    + pdf_escape(
                        re.sub(r"^[-*]\s+", "", stripped)
                    ),
                    body_style,
                )
            )
        else:
            story.append(
                Paragraph(
                    pdf_escape(stripped),
                    body_style,
                )
            )

    pdf.build(story)
    return output.getvalue()


# ---------------------------------------------------------------------------
# Excel exporter
# ---------------------------------------------------------------------------

def make_xlsx(
    inputs: dict[str, Any],
    metrics: dict[str, Any],
    critique: str,
) -> bytes:
    output = BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl",
    ) as writer:
        pd.DataFrame(
            [
                {
                    "Field": key,
                    "Value": str(value),
                }
                for key, value in inputs.items()
            ]
        ).to_excel(
            writer,
            sheet_name="Raw Inputs",
            index=False,
        )

        in_vitro = metrics.get("in_vitro", {})

        pd.DataFrame(
            in_vitro.get("dose_response", [])
            or [{"Status": "No in-vitro data"}]
        ).to_excel(
            writer,
            sheet_name="In Vitro",
            index=False,
        )

        in_vivo = metrics.get("in_vivo", {})
        pd.DataFrame(
            [
                {
                    "Metric": key,
                    "Value": json.dumps(
                        value,
                        ensure_ascii=False,
                        default=str,
                    ),
                }
                for key, value in in_vivo.items()
            ]
            or [{"Metric": "Status", "Value": "No in-vivo data"}]
        ).to_excel(
            writer,
            sheet_name="In Vivo PKPD",
            index=False,
        )

        docking = metrics.get("docking", {})
        pd.DataFrame(
            docking.get("candidates", [])
            or [{"Status": "No docking data"}]
        ).to_excel(
            writer,
            sheet_name="Docking",
            index=False,
        )

        alerts = in_vivo.get("safety_alerts", [])

        pd.DataFrame(
            [
                {
                    "Severity":
                        "BLOCKING"
                        if alert.startswith("BLOCKING:")
                        else "WARNING",
                    "Safety flag": alert,
                }
                for alert in alerts
            ]
            or [{
                "Severity": "INFO",
                "Safety flag": "No safety flag generated",
            }]
        ).to_excel(
            writer,
            sheet_name="Safety Flags",
            index=False,
        )

        pd.DataFrame(
            [{"AI Critique": critique}]
        ).to_excel(
            writer,
            sheet_name="AI Critique",
            index=False,
        )

        workbook = writer.book

        for worksheet in workbook.worksheets:
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for cell in worksheet[1]:
                cell.font = Font(
                    bold=True,
                    color="FFFFFF",
                )
                cell.fill = PatternFill(
                    "solid",
                    fgColor="183B5B",
                )
                cell.alignment = Alignment(
                    wrap_text=True,
                    vertical="top",
                )

            for column_cells in worksheet.columns:
                column_letter = get_column_letter(
                    column_cells[0].column
                )

                width = min(
                    max(
                        len(str(cell.value or ""))
                        for cell in column_cells
                    ) + 2,
                    60,
                )

                worksheet.column_dimensions[column_letter].width = max(
                    12,
                    width,
                )

            for row in worksheet.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(
                        wrap_text=True,
                        vertical="top",
                    )

    return output.getvalue()


# ---------------------------------------------------------------------------
# Streamlit UI
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title=APP_TITLE,
    page_icon="🔬",
    layout="wide",
)

initialize_database()

st.markdown(
    """
    <style>
    [data-testid="stMetric"] {
        background: var(--secondary-background-color);
        border: 1px solid rgba(127,127,127,0.18);
        border-radius: 12px;
        padding: 14px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

if "user_id" not in st.session_state:
    st.title("🔬 " + APP_TITLE)
    st.caption("Secure oncology research analysis workspace")

    login_tab, registration_tab = st.tabs(
        [
            "Sign in",
            "Create account",
        ]
    )

    with login_tab:
        with st.form("login"):
            username = st.text_input("Username")
            password = st.text_input(
                "Password",
                type="password",
            )
            submitted = st.form_submit_button(
                "Sign in",
                type="primary",
            )

        if submitted:
            user_id = authenticate_user(username, password)

            if user_id is None:
                st.error("Invalid username or password.")
            else:
                st.session_state.user_id = user_id
                st.session_state.username = username.strip()
                st.rerun()

    with registration_tab:
        with st.form("registration"):
            username = st.text_input(
                "Username",
                key="registration_username",
            )
            password = st.text_input(
                "Password",
                type="password",
                key="registration_password",
            )
            confirmation = st.text_input(
                "Confirm password",
                type="password",
            )
            submitted = st.form_submit_button(
                "Create account"
            )

        if submitted:
            if password != confirmation:
                st.error("Passwords do not match.")
            else:
                success, message = register_user(
                    username,
                    password,
                )

                if success:
                    st.success(message)
                else:
                    st.error(message)

    st.stop()

user_id = int(st.session_state.user_id)
username = str(st.session_state.username)


with st.sidebar:
    st.markdown("## 🔬 OncoResearch Hub")
    st.write(f"**Signed in:** {username}")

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
    )

    st.divider()
    st.markdown("### AI backend")

    ai_backend = st.radio(
        "Provider",
        [
            "Ollama - Local",
            "OpenAI - Cloud",
        ],
    )

    if ai_backend == "Ollama - Local":
        ai_model = st.text_input(
            "Ollama model",
            value="llama3",
        )
        openai_key = ""
    else:
        ai_model = st.text_input(
            "OpenAI model",
            value="gpt-4o-mini",
        )
        openai_key = st.text_input(
            "OpenAI API key",
            value=os.getenv("OPENAI_API_KEY", ""),
            type="password",
        )

    st.divider()

    if st.button(
        "Sign out",
        use_container_width=True,
    ):
        st.session_state.clear()
        st.rerun()


st.warning(
    "Do not enter identifiable patient data. HED is not a safe dose, "
    "docking scores do not prove efficacy, and all results require "
    "independent review."
)


# ---------------------------------------------------------------------------
# Overview
# ---------------------------------------------------------------------------

if page == "Overview":
    st.title("Project Overview")
    st.caption(
        "Research modules, recent results, and workflow readiness"
    )

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Modules", "3")
    col2.metric("AI Backends", "2")
    col3.metric("Export Formats", "3")
    col4.metric("Storage", "SQLite")

    st.subheader("Recent analyses")

    analyses = list_analyses(user_id)

    if analyses:
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "Version": analysis["version"],
                        "Title": analysis["title"],
                        "Created": analysis["created_at"],
                        "Provider": analysis["ai_provider"],
                        "Model": analysis["ai_model"],
                    }
                    for analysis in analyses[:10]
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("No saved analyses yet.")

    st.subheader("Workflow readiness")

    st.dataframe(
        pd.DataFrame(
            [
                [
                    "In Vitro",
                    "Dose range, viability, replicate structure",
                    "Available",
                ],
                [
                    "In Vivo / PK",
                    "HED, optional study limit, PK observations",
                    "Available",
                ],
                [
                    "Docking",
                    "Ligand/receptor, Delta G, RMSD",
                    "Screening only",
                ],
                [
                    "AI Review",
                    "Four-section structured critique",
                    "Available",
                ],
            ],
            columns=[
                "Module",
                "Evidence Required",
                "Status",
            ],
        ),
        use_container_width=True,
        hide_index=True,
    )


# ---------------------------------------------------------------------------
# In vitro module
# ---------------------------------------------------------------------------

elif page == "In Vitro":
    st.title("In Vitro Analysis")
    st.caption(
        "Dose-response screening and exploratory IC50 interpolation"
    )

    with st.form("in_vitro"):
        title = st.text_input(
            "Analysis title",
            value="In vitro dose-response",
        )
        cell_model = st.text_input("Cell model")
        compound = st.text_input("Compound")
        exposure = st.text_input("Exposure time")
        concentration_text = st.text_input(
            "Concentrations",
            placeholder="0.01, 0.1, 1, 10, 100",
        )
        viability_text = st.text_input(
            "Viability (%)",
            placeholder="98, 91, 72, 43, 12",
        )
        biological_replicates = st.number_input(
            "Biological replicates",
            min_value=1,
            value=3,
            step=1,
        )
        submitted = st.form_submit_button(
            "Calculate",
            type="primary",
        )

    if submitted:
        try:
            result = calculate_in_vitro(
                concentration_text,
                viability_text,
            )

            col1, col2, col3 = st.columns(3)

            col1.metric(
                "Interpolated IC50",
                (
                    "Not estimated"
                    if result["ic50"] is None
                    else f"{result['ic50']:.6g}"
                ),
            )
            col2.metric(
                "Dose points",
                str(len(result["dose_response"])),
            )
            col3.metric(
                "Biological replicates",
                str(biological_replicates),
            )

            st.plotly_chart(
                plot_dose_response(
                    result["dose_response"],
                    result["ic50"],
                ),
                use_container_width=True,
            )

            st.info(result["status"])

            for issue in result["validity_issues"]:
                st.warning(issue)

            st.dataframe(
                pd.DataFrame(result["dose_response"]),
                use_container_width=True,
                hide_index=True,
            )

            st.session_state.draft_metrics = {
                "in_vitro": result,
            }

            st.session_state.draft_inputs = {
                "title": title,
                "cell_model": cell_model,
                "compound": compound,
                "exposure": exposure,
                "concentration_values": concentration_text,
                "viability_values": viability_text,
                "biological_replicates": biological_replicates,
            }

        except Exception as exc:
            st.error(str(exc))


# ---------------------------------------------------------------------------
# In vivo / PK
# ---------------------------------------------------------------------------

elif page == "In Vivo / PK":
    st.title("In Vivo and PK/PD")
    st.caption(
        "HED calculation and exploratory half-life estimation"
    )

    with st.form("in_vivo"):
        title = st.text_input(
            "Analysis title",
            value="In vivo PK/PD",
        )
        species = st.selectbox(
            "Animal species",
            list(KM_FACTORS.keys()),
        )
        animal_dose = st.number_input(
            "Animal dose (mg/kg)",
            min_value=0.000001,
            value=1.0,
            format="%.6f",
        )

        use_limit = st.checkbox(
            "Compare against a study-specific limit"
        )

        study_limit = None
        limit_source = ""

        if use_limit:
            study_limit = st.number_input(
                "Study limit (mg/kg)",
                min_value=0.000001,
                value=1.0,
                format="%.6f",
            )
            limit_source = st.text_input(
                "Limit source or institutional rationale"
            )

        time_text = st.text_input(
            "PK times",
            placeholder="0, 1, 2, 4, 8",
        )
        concentration_text = st.text_input(
            "PK concentrations",
            placeholder="100, 72, 48, 25, 8",
        )

        submitted = st.form_submit_button(
            "Calculate",
            type="primary",
        )

    if submitted:
        try:
            hed = calculate_hed(
                species,
                float(animal_dose),
                float(study_limit) if use_limit else None,
                limit_source,
            )

            pk = calculate_half_life(
                time_text,
                concentration_text,
            )

            col1, col2, col3 = st.columns(3)

            col1.metric(
                "Calculated HED",
                f"{hed['hed_mg_per_kg']:.6g} mg/kg",
            )

            col2.metric(
                "Half-life",
                (
                    "Not estimated"
                    if pk["half_life"] is None
                    else f"{pk['half_life']:.6g}"
                ),
            )

            col3.metric(
                "Blocking alerts",
                str(
                    sum(
                        alert.startswith("BLOCKING:")
                        for alert in hed["safety_alerts"]
                    )
                ),
            )

            st.plotly_chart(
                plot_hed(hed),
                use_container_width=True,
            )

            if pk.get("pk_points"):
                st.plotly_chart(
                    plot_pk(pk["pk_points"]),
                    use_container_width=True,
                )

            for alert in hed["safety_alerts"]:
                if alert.startswith("BLOCKING"):
                    st.error(alert)
                else:
                    st.warning(alert)

            st.info(pk["status"])
            st.caption(hed["disclaimer"])

            st.session_state.draft_metrics = {
                "in_vivo": hed,
                "pkpd": pk,
            }

            st.session_state.draft_inputs = {
                "title": title,
                "species": species,
                "animal_dose_mg_per_kg": animal_dose,
                "study_limit_mg_per_kg":
                    float(study_limit) if use_limit else None,
                "study_limit_source": limit_source,
                "pk_times": time_text,
                "pk_concentrations": concentration_text,
            }

        except Exception as exc:
            st.error(str(exc))


# ---------------------------------------------------------------------------
# Docking module
# ---------------------------------------------------------------------------

elif page == "Molecular Docking":
    st.title("Molecular Docking")
    st.caption(
        "Candidate ranking and theoretical Ki screening"
    )

    with st.form("docking"):
        title = st.text_input(
            "Analysis title",
            value="Molecular docking analysis",
        )

        docking_text = st.text_area(
            "Ligand, receptor, Delta G, RMSD",
            placeholder=(
                "compound_A,EGFR,-8.2,1.4\n"
                "compound_B,EGFR,-5.7,2.8"
            ),
            height=160,
        )

        rmsd_threshold = st.number_input(
            "RMSD warning threshold (Å)",
            min_value=0.0,
            value=2.0,
            step=0.1,
        )

        temperature = st.number_input(
            "Temperature (K)",
            min_value=1.0,
            value=298.15,
            step=0.1,
        )

        submitted = st.form_submit_button(
            "Rank candidates",
            type="primary",
        )

    if submitted:
        try:
            result = calculate_docking(
                docking_text,
                float(rmsd_threshold),
                float(temperature),
            )

            candidates = result["candidates"]

            col1, col2, col3 = st.columns(3)
            col1.metric("Candidates", str(len(candidates)))
            col2.metric(
                "Weak interaction flags",
                str(
                    sum(
                        candidate["Weak interaction flag"]
                        for candidate in candidates
                    )
                ),
            )
            col3.metric(
                "RMSD warnings",
                str(
                    sum(
                        candidate["RMSD threshold flag"]
                        for candidate in candidates
                    )
                ),
            )

            if candidates:
                st.plotly_chart(
                    plot_docking(candidates),
                    use_container_width=True,
                )

                st.dataframe(
                    pd.DataFrame(candidates),
                    use_container_width=True,
                    hide_index=True,
                )

            st.caption(result["interpretation"])

            st.session_state.draft_metrics = {
                "docking": result,
            }

            st.session_state.draft_inputs = {
                "title": title,
                "docking_candidates": docking_text,
                "rmsd_threshold_angstrom": rmsd_threshold,
                "temperature_kelvin": temperature,
            }

        except Exception as exc:
            st.error(str(exc))


# ---------------------------------------------------------------------------
# AI consultant
# ---------------------------------------------------------------------------

elif page == "AI Oncology Consultant":
    st.title("AI Oncology Consultant")
    st.caption(
        "A strict peer-review assistant, not a clinical decision system"
    )

    if "chat_history" not in st.session_state:
        st.session_state.chat_history = []

    for role, message in st.session_state.chat_history:
        with st.chat_message(role):
            st.markdown(message)

    question = st.chat_input(
        "Submit a hypothesis, protocol, calculation, or question"
    )

    if question:
        st.session_state.chat_history.append(
            ("user", question)
        )

        payload = {
            "question": question,
            "draft_inputs":
                st.session_state.get("draft_inputs", {}),
            "draft_metrics":
                st.session_state.get("draft_metrics", {}),
        }

        try:
            with st.spinner("Generating critical review..."):
                if ai_backend == "Ollama - Local":
                    critique = run_ollama(
                        ai_model,
                        payload,
                    )
                else:
                    if not openai_key.strip():
                        raise ValueError(
                            "Enter an OpenAI API key."
                        )

                    critique = run_openai(
                        ai_model,
                        openai_key,
                        payload,
                    )

                validate_critique(critique)

            st.session_state.chat_history.append(
                ("assistant", critique)
            )
            st.session_state.last_critique = critique
            st.rerun()

        except Exception as exc:
            st.error(str(exc))


# ---------------------------------------------------------------------------
# History and audit
# ---------------------------------------------------------------------------

elif page == "History & Audit":
    st.title("History & Audit Log")

    analyses = list_analyses(user_id)

    if not analyses:
        st.info("No saved analyses yet.")
    else:
        st.dataframe(
            pd.DataFrame(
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
            ),
            use_container_width=True,
            hide_index=True,
        )

        choices = {
            f"v{analysis['version']} — {analysis['title']}":
            analysis
            for analysis in analyses
        }

        selected_label = st.selectbox(
            "Inspect analysis",
            list(choices),
        )

        selected = choices[selected_label]

        st.subheader(
            f"Version {selected['version']}: "
            f"{selected['title']}"
        )

        st.json(
            {
                "inputs":
                    json.loads(selected["inputs_json"]),
                "metrics":
                    json.loads(selected["metrics_json"]),
            }
        )

        if selected["critique"]:
            st.subheader("Saved AI critique")
            st.markdown(selected["critique"])

    st.subheader("Audit Events")

    events = list_audit_events(user_id)

    if events:
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "Analysis ID": event["analysis_id"],
                        "Event": event["event_type"],
                        "Details": event["details"],
                        "Created": event["created_at"],
                    }
                    for event in events
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("No audit events yet.")


# ---------------------------------------------------------------------------
# Reports
# ---------------------------------------------------------------------------

elif page == "Reports":
    st.title("Publication-Ready Reports")

    st.caption(
        "Compile module results and the critical review into a reproducible "
        "research report."
    )

    report_title = st.text_input(
        "Report title",
        value="OncoResearch Hub Report",
    )

    critique = st.text_area(
        "AI critique",
        value=st.session_state.get("last_critique", ""),
        height=260,
    )

    include_in_vitro = st.checkbox(
        "Include In Vitro",
        value=True,
    )
    include_in_vivo = st.checkbox(
        "Include In Vivo / PKPD",
        value=True,
    )
    include_docking = st.checkbox(
        "Include Molecular Docking",
        value=True,
    )

    draft_inputs = st.session_state.get(
        "draft_inputs",
        {},
    )
    draft_metrics = st.session_state.get(
        "draft_metrics",
        {},
    )

    selected_metrics: dict[str, Any] = {}

    if include_in_vitro and "in_vitro" in draft_metrics:
        selected_metrics["in_vitro"] = draft_metrics["in_vitro"]

    if include_in_vivo:
        if "in_vivo" in draft_metrics:
            selected_metrics["in_vivo"] = draft_metrics["in_vivo"]

        if "pkpd" in draft_metrics:
            selected_metrics["pkpd"] = draft_metrics["pkpd"]

    if include_docking and "docking" in draft_metrics:
        selected_metrics["docking"] = draft_metrics["docking"]

    if not critique.strip():
        critique = (
            "## 1. Critical Flaws & Safety Alerts\n"
            "No AI critique was supplied. Independent review is required.\n\n"
            "## 2. Cross-Module Consistency Check\n"
            "Not assessed.\n\n"
            "## 3. Required Protocol Corrections\n"
            "Not assessed.\n\n"
            "## 4. Next-Step Experimental Roadmap\n"
            "Obtain independent scientific and statistical review."
        )

    if st.button(
        "Generate reports",
        type="primary",
    ):
        docx_data = make_docx(
            report_title,
            draft_inputs,
            selected_metrics,
            critique,
        )
        pdf_data = make_pdf(
            report_title,
            draft_inputs,
            selected_metrics,
            critique,
        )
        xlsx_data = make_xlsx(
            draft_inputs,
            selected_metrics,
            critique,
        )

        col1, col2, col3 = st.columns(3)

        with col1:
            st.download_button(
                "Download DOCX",
                data=docx_data,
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
                data=pdf_data,
                file_name="oncoresearch_report.pdf",
                mime="application/pdf",
                use_container_width=True,
            )

        with col3:
            st.download_button(
                "Download Excel",
                data=xlsx_data,
                file_name="oncoresearch_report.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True,
            )
