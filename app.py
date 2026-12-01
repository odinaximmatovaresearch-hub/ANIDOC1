from __future__ import annotations

import json
import math
import os
import re
import sqlite3
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from typing import Any

import bcrypt
import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st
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
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


APP_TITLE = "OncoResearch Hub"

KM_FACTORS = {
    "Mouse": 3.0,
    "Rat": 6.0,
    "Hamster": 5.0,
    "Rabbit": 12.0,
    "Dog": 20.0,
    "Monkey": 12.0,
}

CRITICAL_REVIEW_PROMPT = """
You are a rigorous oncology peer reviewer. Do not flatter or agree blindly.

Do not invent data, calculations, references, p-values, or sample sizes.

Review:
- Hypothesis and endpoint definition
- Randomization, blinding, controls, bias, and replicate structure
- Sample-size rationale and statistical power
- P-values, confidence intervals, multiplicity, and missing data
- Survival assumptions, censoring, proportional hazards, and competing risks
- IC50 and dose-response assumptions
- HED versus MTD
- Docking scores versus experimental binding evidence

Clearly state missing information.

Return exactly these sections:

## 1. Critical Flaws & Safety Alerts
## 2. Cross-Module Consistency Check
## 3. Required Protocol Corrections
## 4. Next-Step Experimental Roadmap

This is research support, not patient-specific clinical advice.
"""


# ---------------------------------------------------------------------------
# Database
# ---------------------------------------------------------------------------

def resolve_database_path() -> str:
    configured = os.getenv("ONCORESEARCH_DB", "").strip()

    if configured:
        path = Path(configured)
    elif Path("/mount/data").is_dir():
        path = Path("/mount/data/research_platform.db")
    else:
        path = Path("research_platform.db")

    path.parent.mkdir(parents=True, exist_ok=True)
    return str(path)


DB_PATH = resolve_database_path()


def db_connect() -> sqlite3.Connection:
    connection = sqlite3.connect(DB_PATH, timeout=30)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.execute("PRAGMA busy_timeout = 30000")
    connection.execute("PRAGMA journal_mode = WAL")
    return connection


def initialize_database() -> None:
    with db_connect() as connection:
        integrity = connection.execute("PRAGMA integrity_check").fetchone()
        if integrity is None or integrity[0] != "ok":
            raise sqlite3.DatabaseError(
                "SQLite integrity check failed: "
                + (integrity[0] if integrity else "unknown")
            )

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
                ai_provider TEXT NOT NULL DEFAULT '',
                ai_model TEXT NOT NULL DEFAULT '',
                FOREIGN KEY (user_id)
                    REFERENCES users(id) ON DELETE CASCADE,
                UNIQUE(user_id, version)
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

        existing_columns = {
            row["name"]
            for row in connection.execute(
                "PRAGMA table_info(analyses)"
            ).fetchall()
        }

        migrations = {
            "title": "TEXT NOT NULL DEFAULT ''",
            "created_at": "TEXT NOT NULL DEFAULT ''",
            "inputs_json": "TEXT NOT NULL DEFAULT '{}'",
            "metrics_json": "TEXT NOT NULL DEFAULT '{}'",
            "critique": "TEXT NOT NULL DEFAULT ''",
            "ai_provider": "TEXT NOT NULL DEFAULT ''",
            "ai_model": "TEXT NOT NULL DEFAULT ''",
        }

        for column_name, definition in migrations.items():
            if column_name not in existing_columns:
                connection.execute(
                    f"ALTER TABLE analyses "
                    f"ADD COLUMN {column_name} {definition}"
                )

        connection.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_analyses_user_version
            ON analyses(user_id, version DESC)
            """
        )

        connection.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_audit_user_created
            ON audit_events(user_id, created_at DESC)
            """
        )


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def register_user(username: str, password: str) -> tuple[bool, str]:
    username = username.strip()

    if not re.fullmatch(r"[A-Za-z0-9_.-]{3,32}", username):
        return False, (
            "Username must contain 3–32 letters, digits, dots, "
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
        bcrypt.checkpw(
            password.encode("utf-8"),
            bcrypt.gensalt(),
        )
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
    inputs: dict[str, Any],
    metrics: dict[str, Any],
    critique: str,
    ai_provider: str,
    ai_model: str,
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
                ai_provider,
                ai_model,
            ),
        )

        analysis_id = int(cursor.lastrowid)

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
            (
                user_id,
                analysis_id,
                "analysis_saved",
                "Saved analysis and calculated metrics",
                utc_now(),
            ),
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
# Calculations
# ---------------------------------------------------------------------------

def parse_float_list(raw: str, label: str) -> list[float]:
    values = []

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
        raise ValueError(f"{label} is empty.")

    return values


def calculate_in_vitro(
    concentration_text: str,
    viability_text: str,
) -> dict[str, Any]:
    concentrations = parse_float_list(
        concentration_text,
        "Concentrations",
    )
    viability = parse_float_list(
        viability_text,
        "Viability",
    )

    if len(concentrations) != len(viability):
        raise ValueError(
            "Concentration and viability lists must have the same length."
        )

    if len(concentrations) < 3:
        raise ValueError("At least three dose points are required.")

    if any(value <= 0 for value in concentrations):
        raise ValueError("Concentrations must be positive.")

    if any(value < 0 or value > 100 for value in viability):
        raise ValueError("Viability values must be from 0 to 100.")

    pairs = sorted(
        zip(concentrations, viability),
        key=lambda pair: pair[0],
    )

    if len({pair[0] for pair in pairs}) != len(pairs):
        raise ValueError("Concentration values must be distinct.")

    crossings = []
    for (x1, y1), (x2, y2) in zip(pairs, pairs[1:]):
        if (y1 - 50) * (y2 - 50) <= 0 and y1 != y2:
            fraction = (50 - y1) / (y2 - y1)
            log_ic50 = math.log10(x1) + fraction * (
                math.log10(x2) - math.log10(x1)
            )
            crossings.append(10 ** log_ic50)

    rows = [
        {
            "Concentration": concentration,
            "Viability (%)": viability_value,
            "Cytotoxicity (%)": 100 - viability_value,
        }
        for concentration, viability_value in pairs
    ]

    validity_issues = []
    if len(pairs) < 4:
        validity_issues.append(
            "Fewer than four dose points. The estimate is highly uncertain."
        )

    upward_steps = sum(
        1
        for (_, previous), (_, current) in zip(pairs, pairs[1:])
        if current > previous + 5
    )
    if upward_steps:
        validity_issues.append(
            "Viability increases by more than five percentage points "
            "at one or more dose transitions."
        )

    if len(crossings) > 1:
        validity_issues.append(
            "Multiple crossings of 50% viability were detected."
        )

    if crossings:
        ic50 = crossings[0]
        status = (
            "Simple interpolation. "
            "This is not a fitted nonlinear dose-response model."
        )
    else:
        ic50 = None
        status = "The dose range does not bracket 50% viability."

    return {
        "dose_response": rows,
        "ic50": ic50,
        "status": status,
        "validity_issues": validity_issues,
    }


def calculate_hed(
    species: str,
    animal_dose: float,
    study_limit: float | None,
    limit_source: str,
) -> dict[str, Any]:
    if species not in KM_FACTORS:
        raise ValueError("Invalid animal species.")

    if not math.isfinite(animal_dose) or animal_dose <= 0:
        raise ValueError("Animal dose must be finite and greater than zero.")

    human_km = 37.0
    animal_km = KM_FACTORS[species]
    hed = animal_dose * animal_km / human_km
    alerts = []

    if study_limit is None:
        alerts.append(
            "No protocol-specific safety threshold was supplied."
        )
    else:
        if not math.isfinite(study_limit) or study_limit <= 0:
            raise ValueError("Study limit must be finite and greater than zero.")

        if not limit_source.strip():
            alerts.append(
                "BLOCKING: No documented source or rationale was supplied "
                "for the study limit."
            )

        if hed > study_limit:
            alerts.append(
                "BLOCKING: Calculated HED "
                f"{hed:.6g} mg/kg exceeds the study limit "
                f"{study_limit:.6g} mg/kg."
            )

    return {
        "species": species,
        "animal_km": animal_km,
        "human_km": human_km,
        "animal_dose_mg_per_kg": animal_dose,
        "hed_mg_per_kg": hed,
        "study_limit_mg_per_kg": study_limit,
        "limit_source": limit_source.strip(),
        "safety_alerts": alerts,
        "disclaimer": (
            "HED is a scaling estimate, not a safe dose, MTD, "
            "or clinical dose recommendation."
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
        raise ValueError("At least three PK observations are required.")

    if any(value < 0 for value in times):
        raise ValueError("PK times must be non-negative.")

    if any(value <= 0 for value in concentrations):
        raise ValueError("PK concentrations must be positive.")

    pairs = sorted(
        zip(times, concentrations),
        key=lambda pair: pair[0],
    )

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
        (time - x_mean) * (log_value - y_mean)
        for time, log_value in zip(x, y)
    ) / denominator

    intercept = y_mean - slope * x_mean
    fitted = [intercept + slope * value for value in x]

    residual_sum = sum(
        (observed - predicted) ** 2
        for observed, predicted in zip(y, fitted)
    )
    total_sum = sum((observed - y_mean) ** 2 for observed in y)

    r_squared = (
        1 - residual_sum / total_sum
        if total_sum > 0
        else None
    )

    if slope >= 0:
        return {
            "half_life": None,
            "status": "No declining log-linear terminal phase was detected.",
            "r_squared": r_squared,
        }

    return {
        "half_life": math.log(2) / abs(slope),
        "status": "Exploratory log-linear terminal-phase estimate.",
        "r_squared": r_squared,
        "pk_points": [
            {"Time": time, "Concentration": concentration}
            for time, concentration in pairs
        ],
    }


def calculate_docking(
    docking_text: str,
    rmsd_threshold: float,
    temperature: float,
) -> dict[str, Any]:
    if rmsd_threshold < 0:
        raise ValueError("RMSD threshold must be non-negative.")

    if temperature <= 0:
        raise ValueError("Temperature must be greater than zero.")

    candidates = []

    for line_number, raw_line in enumerate(
        docking_text.splitlines(),
        start=1,
    ):
        line = raw_line.strip()

        if not line or line.startswith("#"):
            continue

        fields = [field.strip() for field in line.split(",")]
        if len(fields) != 4:
            raise ValueError(
                f"Docking line {line_number} must be "
                "ligand,receptor,deltaG_kcal_mol,RMSD_angstrom"
            )

        ligand, receptor, delta_g_text, rmsd_text = fields

        if not ligand or not receptor:
            raise ValueError(
                f"Docking line {line_number}: ligand and receptor are required."
            )

        try:
            delta_g = float(delta_g_text)
            rmsd = float(rmsd_text)
        except ValueError:
            raise ValueError(
                f"Docking line {line_number}: Delta G and RMSD must be numeric."
            )

        if not math.isfinite(delta_g) or not math.isfinite(rmsd):
            raise ValueError(
                f"Docking line {line_number}: values must be finite."
            )

        if rmsd < 0:
            raise ValueError(
                f"Docking line {line_number}: RMSD cannot be negative."
            )

        gas_constant = 0.0019872041
        exponent = delta_g / (gas_constant * temperature)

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
                "Weak interaction flag": delta_g > -6,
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
        "temperature_kelvin": temperature,
        "interpretation": (
            "Docking scores are screening estimates. "
            "They do not prove binding, inhibition, selectivity, or efficacy."
        ),
    }


# ---------------------------------------------------------------------------
# AI
# ---------------------------------------------------------------------------

def run_ollama(model: str, payload: dict[str, Any]) -> str:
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
                    "content": json.dumps(
                        payload,
                        ensure_ascii=False,
                        indent=2,
                        default=str,
                    ),
                },
            ],
            "options": {"temperature": 0.1},
        },
        timeout=180,
    )
    response.raise_for_status()

    critique = response.json().get(
        "message",
        {},
    ).get("content", "").strip()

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
                "content": json.dumps(
                    payload,
                    ensure_ascii=False,
                    indent=2,
                    default=str,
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
            "The AI response does not contain the required section structure."
        )


# ---------------------------------------------------------------------------
# Plotting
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
            marker={"size": 10, "color": "#16A6A1"},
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
        xaxis={"title": "Concentration", "type": "log"},
        yaxis={"title": "Viability (%)", "range": [0, 105]},
        height=430,
    )
    return figure


def plot_hed(hed: dict[str, Any]) -> go.Figure:
    traces = [
        go.Bar(
            x=["Calculated HED"],
            y=[hed["hed_mg_per_kg"]],
            marker_color="#16A6A1",
            name="Calculated HED",
        )
    ]

    if hed["study_limit_mg_per_kg"] is not None:
        traces.append(
            go.Bar(
                x=["Study limit"],
                y=[hed["study_limit_mg_per_kg"]],
                marker_color="#D68B22",
                name="Study limit",
            )
        )

    figure = go.Figure(data=traces)
    figure.update_layout(
        template="plotly_white",
        title="HED and Study-Specific Limit",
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
            marker={"size": 10, "color": "#16A6A1"},
        )
    )
    figure.update_layout(
        template="plotly_white",
        title="PK Concentration-Time",
        xaxis={"title": "Time"},
        yaxis={"title": "Concentration", "type": "log"},
        height=390,
    )
    return figure


def plot_docking(candidates: list[dict[str, Any]]) -> go.Figure:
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
# Document exporters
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

    document.add_heading(
        "OncoResearch Hub - Analysis Report",
        level=0,
    )
    document.add_paragraph(f"Analysis: {title}")
    document.add_paragraph(
        "Generated: "
        + datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    )
    document.add_paragraph(
        "Research support only. HED is not a safe dose. "
        "Docking scores do not prove efficacy."
    )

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
    )

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "TitleStyle",
        parent=styles["Title"],
        fontSize=18,
        textColor=colors.HexColor("#183B5B"),
        alignment=TA_LEFT,
    )

    heading_style = ParagraphStyle(
        "HeadingStyle",
        parent=styles["Heading2"],
        fontSize=12,
        textColor=colors.HexColor("#183B5B"),
        spaceBefore=9,
        spaceAfter=5,
    )

    body_style = ParagraphStyle(
        "BodyStyle",
        parent=styles["BodyText"],
        fontSize=8.5,
        leading=11,
        wordWrap="CJK",
    )

    def escape(value: Any) -> str:
        return (
            str(value)
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
        )

    story = [
        Paragraph("OncoResearch Hub - Analysis Report", title_style),
        Paragraph(f"<b>Analysis:</b> {escape(title)}", body_style),
        Paragraph(
            "<b>Generated:</b> "
            + datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
            body_style,
        ),
        Spacer(1, 8),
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
                f"<b>{escape(key.replace('_', ' ').title())}:</b> "
                f"{escape(rendered)}",
                body_style,
            )
        )

    story.append(Paragraph("Calculated Metrics", heading_style))

    for module_name, module_data in metrics.items():
        story.append(
            Paragraph(
                escape(module_name.replace("_", " ").title()),
                heading_style,
            )
        )

        if not isinstance(module_data, dict):
            continue

        for key, value in module_data.items():
            rendered = json.dumps(
                value,
                ensure_ascii=False,
                default=str,
            )
            story.append(
                Paragraph(
                    f"<b>{escape(key)}:</b> {escape(rendered)}",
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
                    escape(stripped[3:]),
                    heading_style,
                )
            )
        elif re.match(r"^[-*]\s+", stripped):
            story.append(
                Paragraph(
                    "&#8226;&nbsp;"
                    + escape(re.sub(r"^[-*]\s+", "", stripped)),
                    body_style,
                )
            )
        else:
            story.append(
                Paragraph(
                    escape(stripped),
                    body_style,
                )
            )

    pdf.build(story)
    return output.getvalue()


def make_xlsx(
    inputs: dict[str, Any],
    metrics: dict[str, Any],
    critique: str,
) -> bytes:
    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(
            [
                {"Field": key, "Value": str(value)}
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
            or [{"Status": "No in-vivo data"}]
        ).to_excel(
            writer,
            sheet_name="In Vivo",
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
            or [{"Severity": "INFO", "Safety flag": "No flags"}]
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
                cell.font = Font(bold=True, color="FFFFFF")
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

    return output.getvalue()


# ---------------------------------------------------------------------------
# Streamlit UI
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title=APP_TITLE,
    page_icon="🔬",
    layout="wide",
)

try:
    initialize_database()
except Exception as exc:
    st.error(f"Database startup failed: {exc}")
    st.stop()


# Authentication

if "user_id" not in st.session_state:
    st.title("🔬 " + APP_TITLE)
    st.caption("Oncology research analysis workspace")

    login_tab, register_tab = st.tabs(
        ["Sign in", "Create account"]
    )

    with login_tab:
        with st.form("login"):
            username = st.text_input("Username")
            password = st.text_input("Password", type="password")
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

    with register_tab:
        with st.form("register"):
            username = st.text_input("Username")
            password = st.text_input("Password", type="password")
            confirmation = st.text_input(
                "Confirm password",
                type="password",
            )
            submitted = st.form_submit_button("Create account")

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
        ["Ollama - Local", "OpenAI - Cloud"],
    )

    if ai_backend == "Ollama - Local":
        ai_model = st.text_input("Ollama model", value="llama3")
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
    if st.button("Sign out", use_container_width=True):
        st.session_state.clear()
        st.rerun()


st.warning(
    "Do not enter identifiable patient data. HED is not a safe dose, "
    "docking scores do not prove efficacy, and all results require "
    "independent review."
)


# Overview

if page == "Overview":
    st.title("Project Overview")

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Modules", "3")
    col2.metric("AI Backends", "2")
    col3.metric("Export Formats", "3")
    col4.metric("Storage", "SQLite")

    st.subheader("Recent analyses")

    try:
        analyses = list_analyses(user_id)
    except Exception as exc:
        st.error(str(exc))
        analyses = []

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
                    for analysis in analyses[:10]
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )


# In Vitro

elif page == "In Vitro":
    st.title("In Vitro Analysis")

    with st.form("in_vitro"):
        title = st.text_input(
            "Analysis title",
            value="In vitro dose-response",
        )
        cell_model = st.text_input("Cell model")
        compound = st.text_input("Compound")
        exposure = st.text_input("Exposure")
        concentrations = st.text_input(
            "Concentrations",
            placeholder="0.01, 0.1, 1, 10, 100",
        )
        viability = st.text_input(
            "Viability (%)",
            placeholder="98, 91, 72, 43, 12",
        )
        replicates = st.number_input(
            "Biological replicates",
            min_value=1,
            value=3,
        )
        submitted = st.form_submit_button(
            "Calculate",
            type="primary",
        )

    if submitted:
        try:
            result = calculate_in_vitro(
                concentrations,
                viability,
            )

            col1, col2, col3 = st.columns(3)
            col1.metric(
                "Interpolated IC50",
                "Not estimated"
                if result["ic50"] is None
                else f"{result['ic50']:.6g}",
            )
            col2.metric(
                "Dose points",
                str(len(result["dose_response"])),
            )
            col3.metric(
                "Biological replicates",
                str(replicates),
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

            st.session_state.draft_inputs = {
                "title": title,
                "cell_model": cell_model,
                "compound": compound,
                "exposure": exposure,
                "concentrations": concentrations,
                "viability": viability,
                "biological_replicates": replicates,
            }
            st.session_state.draft_metrics = {
                "in_vitro": result,
            }

        except Exception as exc:
            st.error(str(exc))


# In Vivo

elif page == "In Vivo / PK":
    st.title("In Vivo and PK/PD")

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
            "Use a study-specific limit"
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
                "Limit source or rationale"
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
            "Calculate",
            type="primary",
        )

    if submitted:
        try:
            hed = calculate_hed(
                species,
                float(animal_dose),
                float(study_limit)
                if use_limit else None,
                limit_source,
            )
            pk = calculate_half_life(
                pk_times,
                pk_concentrations,
            )

            col1, col2, col3 = st.columns(3)
            col1.metric(
                "Calculated HED",
                f"{hed['hed_mg_per_kg']:.6g} mg/kg",
            )
            col2.metric(
                "Half-life",
                "Not estimated"
                if pk["half_life"] is None
                else f"{pk['half_life']:.6g}",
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

            st.session_state.draft_inputs = {
                "title": title,
                "species": species,
                "animal_dose_mg_per_kg": animal_dose,
                "study_limit_mg_per_kg":
                    float(study_limit) if use_limit else None,
                "limit_source": limit_source,
                "pk_times": pk_times,
                "pk_concentrations": pk_concentrations,
            }
            st.session_state.draft_metrics = {
                "in_vivo": hed,
                "pkpd": pk,
            }

        except Exception as exc:
            st.error(str(exc))


# Molecular Docking

elif page == "Molecular Docking":
    st.title("Molecular Docking")

    with st.form("docking"):
        title = st.text_input(
            "Analysis title",
            value="Molecular docking",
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
            "RMSD threshold (Å)",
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
            col1.metric(
                "Candidates",
                str(len(candidates)),
            )
            col2.metric(
                "Weak interactions",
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

            st.session_state.draft_inputs = {
                "title": title,
                "docking_candidates": docking_text,
                "rmsd_threshold_angstrom": rmsd_threshold,
                "temperature_kelvin": temperature,
            }
            st.session_state.draft_metrics = {
                "docking": result,
            }

        except Exception as exc:
            st.error(str(exc))


# AI Consultant

elif page == "AI Oncology Consultant":
    st.title("AI Oncology Consultant")

    if "chat_history" not in st.session_state:
        st.session_state.chat_history = []

    for role, message in st.session_state.chat_history:
        with st.chat_message(role):
            st.markdown(message)

    question = st.chat_input(
        "Submit a hypothesis, protocol, or calculation"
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


# History

elif page == "History & Audit":
    st.title("History & Audit")

    analyses = list_analyses(user_id)

    if not analyses:
        st.info("No saved analyses.")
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
            f"v{analysis['version']} - {analysis['title']}":
            analysis
            for analysis in analyses
        }
        selected_label = st.selectbox(
            "Inspect analysis",
            list(choices),
        )
        selected = choices[selected_label]

        st.json(
            {
                "inputs":
                    json.loads(selected["inputs_json"]),
                "metrics":
                    json.loads(selected["metrics_json"]),
            }
        )

        if selected["critique"]:
            st.markdown(selected["critique"])

    st.subheader("Audit events")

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
        st.info("No audit events.")


# Reports

elif page == "Reports":
    st.title("Publication-Ready Report")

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
        "Include In Vivo / PK",
        value=True,
    )
    include_docking = st.checkbox(
        "Include Docking",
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

    selected_metrics = {}

    if include_in_vitro:
        if "in_vitro" in draft_metrics:
            selected_metrics["in_vitro"] = (
                draft_metrics["in_vitro"]
            )

    if include_in_vivo:
        if "in_vivo" in draft_metrics:
            selected_metrics["in_vivo"] = (
                draft_metrics["in_vivo"]
            )
        if "pkpd" in draft_metrics:
            selected_metrics["pkpd"] = (
                draft_metrics["pkpd"]
            )

    if include_docking:
        if "docking" in draft_metrics:
            selected_metrics["docking"] = (
                draft_metrics["docking"]
            )

    if not critique.strip():
        critique = (
            "## 1. Critical Flaws & Safety Alerts\n"
            "No AI critique supplied.\n\n"
            "## 2. Cross-Module Consistency Check\n"
            "Not assessed.\n\n"
            "## 3. Required Protocol Corrections\n"
            "Not assessed.\n\n"
            "## 4. Next-Step Experimental Roadmap\n"
            "Independent scientific and statistical review required."
        )

    if st.button(
        "Save analysis",
        type="primary",
    ):
        try:
            provider_name = ai_backend
            model_name = ai_model

            analysis_id = save_analysis(
                user_id=user_id,
                title=report_title,
                inputs=draft_inputs,
                metrics=selected_metrics,
                critique=critique,
                ai_provider=provider_name,
                ai_model=model_name,
            )
            st.success(
                f"Saved analysis version {analysis_id}"
            )
        except Exception as exc:
            st.error(str(exc))

    if st.button("Generate exports"):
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
        
