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
import requests
import streamlit as st
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from openai import OpenAI
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from plotly.graph_objects import Figure, Scatter
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer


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

REVIEW_PROMPT = """
You are a rigorous oncology scientific peer reviewer.

Do not invent data, calculations, references, p-values, sample sizes or results.
Do not blindly agree with the author.

Review:
- Hypothesis and endpoint definition
- Controls, randomization, blinding and bias
- Biological versus technical replicates
- Sample-size rationale and statistical power
- P-values, confidence intervals and multiplicity
- Missing data and selective reporting
- Survival-analysis assumptions
- IC50 fitting assumptions
- HED limitations
- Docking score limitations

State missing information clearly. Do not give patient-specific treatment advice.

Return exactly these sections:
## 1. Critical Flaws & Safety Alerts
## 2. Cross-Module Consistency Check
## 3. Required Protocol Corrections
## 4. Next-Step Experimental Roadmap
"""


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def db_connect() -> sqlite3.Connection:
    db_path = Path(DB_PATH)
    db_path.parent.mkdir(parents=True, exist_ok=True)

    connection = sqlite3.connect(str(db_path), timeout=30)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.execute("PRAGMA journal_mode = WAL")
    connection.execute("PRAGMA busy_timeout = 30000")
    return connection


def initialize_database() -> None:
    with db_connect() as connection:
        integrity = connection.execute("PRAGMA integrity_check").fetchone()
        if integrity is None or integrity[0] != "ok":
            raise sqlite3.DatabaseError("SQLite integrity check failed.")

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

        existing = {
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
            if column_name not in existing:
                connection.execute(
                    f"ALTER TABLE analyses "
                    f"ADD COLUMN {column_name} {definition}"
                )


def register_user(username: str, password: str) -> tuple[bool, str]:
    username = username.strip()

    if not re.fullmatch(r"[A-Za-z0-9_.-]{3,32}", username):
        return False, (
            "Username 3–32 ta belgidan iborat bo‘lishi kerak."
        )

    if len(password) < 12:
        return False, "Parol kamida 12 ta belgidan iborat bo‘lishi kerak."

    password_bytes = password.encode("utf-8")
    if len(password_bytes) > 72:
        return False, "Parol 72 UTF-8 baytdan oshmasligi kerak."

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
        return True, "Hisob muvaffaqiyatli yaratildi."
    except sqlite3.IntegrityError:
        return False, "Bu username avval ro‘yxatdan o‘tgan."


def authenticate_user(username: str, password: str) -> int | None:
    with db_connect() as connection:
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

    if matches:
        return int(row["id"])
    return None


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
        next_version_row = connection.execute(
            """
            SELECT COALESCE(MAX(version), 0) + 1 AS next_version
            FROM analyses
            WHERE user_id = ?
            """,
            (user_id,),
        ).fetchone()

        next_version = int(next_version_row["next_version"])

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


def parse_float_list(raw: str, label: str) -> list[float]:
    values: list[float] = []

    for item in raw.split(","):
        item = item.strip()
        if not item:
            continue

        try:
            value = float(item)
        except ValueError as exc:
            raise ValueError(
                f"{label} ichida noto‘g‘ri son bor: {item}"
            ) from exc

        if not math.isfinite(value):
            raise ValueError(
                f"{label} ichida chekli son bo‘lishi shart."
            )

        values.append(value)

    if not values:
        raise ValueError(f"{label} bo‘sh bo‘lmasligi kerak.")

    return values


def calculate_in_vitro(
    concentration_text: str,
    viability_text: str,
) -> dict[str, Any]:
    concentrations = parse_float_list(
        concentration_text,
        "Konsentratsiya",
    )
    viability = parse_float_list(
        viability_text,
        "Viability",
    )

    if len(concentrations) != len(viability):
        raise ValueError(
            "Konsentratsiya va viability qiymatlarining soni teng bo‘lishi kerak."
        )

    if len(concentrations) < 3:
        raise ValueError("Kamida 3 ta dose nuqtasi kerak.")

    if any(value <= 0 for value in concentrations):
        raise ValueError("Konsentratsiya noldan katta bo‘lishi kerak.")

    if any(value < 0 or value > 100 for value in viability):
        raise ValueError("Viability 0–100 oralig‘ida bo‘lishi kerak.")

    pairs = sorted(
        zip(concentrations, viability),
        key=lambda item: item[0],
    )

    if len({concentration for concentration, _ in pairs}) != len(pairs):
        raise ValueError("Konsentratsiya qiymatlarida takrorlanmaslik kerak.")

    crossings: list[float] = []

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

    issues: list[str] = []

    if len(pairs) < 4:
        issues.append("4 tadan kam dose nuqtasi; IC50 bahosi noaniq.")

    upward_steps = sum(
        1
        for (_, previous), (_, current) in zip(pairs, pairs[1:])
        if current > previous + 5
    )
    if upward_steps:
        issues.append(
            "Viability ayni bir dose oshishi bilan 5 foizdan ko‘p oshgan."
        )

    if len(crossings) > 1:
        issues.append("Bir necha 50% viability kesishuvi aniqlangan.")

    ic50 = crossings[0] if crossings else None

    status = (
        "Oddiy log-dose interpolation; bu nonlinear curve fit emas."
        if ic50 is not None
        else "50% viability nuqtasi berilgan dose oralig‘ida aniqlanmadi."
    )

    return {
        "dose_response": rows,
        "ic50": ic50,
        "status": status,
        "validity_issues": issues,
        "method_note": (
            "Bu natija replicate uncertainty yoki 4-parameter curve fit "
            "hisoblamaydi."
        ),
    }


def calculate_hed(
    species: str,
    animal_dose: float,
    study_limit: float | None,
    limit_source: str,
) -> dict[str, Any]:
    if species not in KM_FACTORS:
        raise ValueError("Hayvon turi noto‘g‘ri tanlangan.")

    if not math.isfinite(animal_dose) or animal_dose <= 0:
        raise ValueError("Animal dose musbat chekli son bo‘lishi kerak.")

    animal_km = KM_FACTORS[species]
    human_km = 37.0
    hed = animal_dose * animal_km / human_km
    alerts: list[str] = []

    if study_limit is None:
        alerts.append(
            "Protocolga tegishli xavfsizlik limiti kiritilmagan."
        )
    else:
        if not math.isfinite(study_limit) or study_limit <= 0:
            raise ValueError("Study limit musbat chekli son bo‘lishi kerak.")

        if not limit_source.strip():
            alerts.append(
                "BLOCKING: Study limit manbasi yoki asoslanishi kiritilmagan."
            )

        if hed > study_limit:
            alerts.append(
                f"BLOCKING: Calculated HED {hed:.6g} mg/kg "
                f"study limit {study_limit:.6g} mg/kg dan yuqori."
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
            "HED tana yuzi scaling taxminidir. Bu safe dose, MTD "
            "yoki klinik tavsiya emas."
        ),
    }


def calculate_half_life(
    time_text: str,
    concentration_text: str,
) -> dict[str, Any]:
    if not time_text.strip() and not concentration_text.strip():
        return {
            "half_life": None,
            "r_squared": None,
            "status": "PK ma’lumotlari kiritilmagan.",
        }

    times = parse_float_list(time_text, "PK time")
    concentrations = parse_float_list(
        concentration_text,
        "PK concentration",
    )

    if len(times) != len(concentrations):
        raise ValueError(
            "PK time va concentration qiymatlari soni teng bo‘lishi kerak."
        )

    if len(times) < 3:
        raise ValueError("Kamida 3 ta paired PK nuqtasi kerak.")

    if any(time < 0 for time in times):
        raise ValueError("PK time manfiy bo‘lmasligi kerak.")

    if any(value <= 0 for value in concentrations):
        raise ValueError("PK concentration noldan katta bo‘lishi kerak.")

    pairs = sorted(
        zip(times, concentrations),
        key=lambda item: item[0],
    )

    if len({time for time, _ in pairs}) != len(pairs):
        raise ValueError("PK time qiymatlari takrorlanmasligi kerak.")

    x = [time for time, _ in pairs]
    y = [math.log(value) for _, value in pairs]

    x_mean = sum(x) / len(x)
    y_mean = sum(y) / len(y)
    denominator = sum((value - x_mean) ** 2 for value in x)

    if denominator == 0:
        raise ValueError("PK time qiymatlari bir xil.")

    slope = sum(
        (time - x_mean) * (log_value - y_mean)
        for time, log_value in zip(x, y)
    ) / denominator

    intercept = y_mean - slope * x_mean
    fitted = [intercept + slope * time for time in x]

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
            "r_squared": r_squared,
            "status": "Terminal log-linear decline aniqlanmadi.",
        }

    return {
        "half_life": math.log(2) / abs(slope),
        "r_squared": r_squared,
        "status": "Exploratory log-linear terminal-phase estimate.",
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
        raise ValueError("RMSD threshold manfiy bo‘lmasligi kerak.")

    if temperature <= 0:
        raise ValueError("Temperature noldan katta bo‘lishi kerak.")

    candidates: list[dict[str, Any]] = []

    for line_number, raw_line in enumerate(
        docking_text.splitlines(),
        start=1,
    ):
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue

        fields = [part.strip() for part in line.split(",")]
        if len(fields) != 4:
            raise ValueError(
                f"{line_number}-qator: "
                "ligand,receptor,deltaG_kcal_mol,RMSD_angstrom"
            )

        ligand, receptor, delta_text, rmsd_text = fields
        if not ligand or not receptor:
            raise ValueError(
                f"{line_number}-qator: ligand va receptor kerak."
            )

        try:
            delta_g = float(delta_text)
            rmsd = float(rmsd_text)
        except ValueError as exc:
            raise ValueError(
                f"{line_number}-qator: Delta G va RMSD son bo‘lishi kerak."
            ) from exc

        if not math.isfinite(delta_g) or not math.isfinite(rmsd):
            raise ValueError(
                f"{line_number}-qator: qiymatlar chekli bo‘lishi kerak."
            )

        if rmsd < 0:
            raise ValueError(
                f"{line_number}-qator: RMSD manfiy bo‘lishi mumkin emas."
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

        candidates.append({
            "Ligand": ligand,
            "Receptor": receptor,
            "Delta G (kcal/mol)": delta_g,
            "RMSD (Å)": rmsd,
            "Theoretical Ki (M)": theoretical_ki,
            "Weak interaction flag": delta_g > -6.0,
            "RMSD threshold flag": rmsd > rmsd_threshold,
        })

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
            "Docking score screening ko‘rsatkichidir; "
            "binding, inhibition yoki efficacy isboti emas."
        ),
    }


def get_secret(name: str) -> str:
    value = os.getenv(name, "")
    if value:
        return value

    try:
        return str(st.secrets.get(name, "")).strip()
    except Exception:
        return ""


def check_ollama() -> tuple[bool, str]:
    base_url = get_secret("OLLAMA_URL") or "http://localhost:11434"
    base_url = base_url.rstrip("/")

    try:
        response = requests.get(
            f"{base_url}/api/tags",
            timeout=5,
        )
        response.raise_for_status()
        return True, base_url
    except requests.exceptions.RequestException:
        return False, (
            "Ollama serveriga ulanib bo‘lmadi. "
            "Lokal Ollama yoki OLLAMA_URL sozlamasini tekshiring."
        )


def request_ollama_review(
    model: str,
    payload: dict[str, Any],
) -> str:
    available, base_url = check_ollama()
    if not available:
        raise ConnectionError(base_url)

    response = requests.post(
        f"{base_url}/api/chat",
        json={
            "model": model,
            "stream": False,
            "messages": [
                {
                    "role": "system",
                    "content": REVIEW_PROMPT,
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

    critique = (
        response.json()
        .get("message", {})
        .get("content", "")
        .strip()
    )

    if not critique:
        raise RuntimeError("Ollama bo‘sh javob qaytardi.")

    return critique


def request_openai_review(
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
                "content": REVIEW_PROMPT,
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
        raise RuntimeError("OpenAI bo‘sh javob qaytardi.")

    return critique.strip()


def validate_critique(critique: str) -> None:
    headings = (
        "## 1. Critical Flaws & Safety Alerts",
        "## 2. Cross-Module Consistency Check",
        "## 3. Required Protocol Corrections",
        "## 4. Next-Step Experimental Roadmap",
    )

    if any(heading not in critique for heading in headings):
        raise ValueError(
            "AI javobi talab qilingan 4 bo‘lim tuzilmasiga mos emas."
        )


def dose_response_chart(
    rows: list[dict[str, Any]],
    ic50: float | None,
) -> Figure:
    figure = Figure()

    figure.add_trace(Scatter(
        x=[row["Concentration"] for row in rows],
        y=[row["Viability (%)"] for row in rows],
        mode="markers+lines",
        name="Observed viability",
        marker={"size": 9, "color": "#16A6A1"},
        line={"color": "#16A6A1"},
    ))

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
        height=420,
    )
    return figure


def hed_chart(hed: dict[str, Any]) -> Figure:
    figure = Figure()

    figure.add_bar(
        x=["Calculated HED"],
        y=[hed["hed_mg_per_kg"]],
        name="Calculated HED",
        marker_color="#16A6A1",
    )

    if hed["study_limit_mg_per_kg"] is not None:
        figure.add_bar(
            x=["Entered study limit"],
            y=[hed["study_limit_mg_per_kg"]],
            name="Entered limit",
            marker_color="#D68B22",
        )

    figure.update_layout(
        template="plotly_white",
        title="HED and Study Limit",
        yaxis={"title": "mg/kg"},
        height=370,
    )
    return figure


def pk_chart(pk_points: list[dict[str, Any]]) -> Figure:
    figure = Figure()

    figure.add_trace(Scatter(
        x=[point["Time"] for point in pk_points],
        y=[point["Concentration"] for point in pk_points],
        mode="markers+lines",
        name="Observed concentration",
        marker={"size": 9, "color": "#16A6A1"},
        line={"color": "#16A6A1"},
    ))

    figure.update_layout(
        template="plotly_white",
        title="PK Concentration-Time",
        xaxis={"title": "Time"},
        yaxis={"title": "Concentration", "type": "log"},
        height=390,
    )
    return figure


def docking_chart(
    candidates: list[dict[str, Any]],
) -> Figure:
    figure = Figure()

    figure.add_bar(
        x=[candidate["Delta G (kcal/mol)"] for candidate in candidates],
        y=[candidate["Ligand"] for candidate in candidates],
        orientation="h",
        marker_color=[
            "#C43D4D"
            if candidate["Weak interaction flag"]
            else "#16A6A1"
            for candidate in candidates
        ],
    )

    figure.update_layout(
        template="plotly_white",
        title="Docking Energy Ranking",
        xaxis={"title": "Delta G (kcal/mol)"},
        yaxis={"autorange": "reversed"},
        height=400,
    )
    return figure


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
        "OncoResearch Hub — Research Report",
        level=0,
    )
    document.add_paragraph(f"Report: {title}")
    document.add_paragraph(
        "Generated: "
        + datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    )
    document.add_paragraph(
        "Research support only. HED is not a safe dose or MTD. "
        "Docking scores are not proof of binding or efficacy."
    )

    document.add_heading("Executive Summary", level=1)

    if "in_vitro" in metrics:
        ic50 = metrics["in_vitro"].get("ic50")
        document.add_paragraph(
            "Interpolated IC50: "
            + ("Not estimated" if ic50 is None else f"{ic50:.6g}"),
            style="List Bullet",
        )

    if "in_vivo" in metrics:
        in_vivo = metrics["in_vivo"]
        document.add_paragraph(
            f"Calculated HED: "
            f"{in_vivo.get('hed_mg_per_kg')} mg/kg",
            style="List Bullet",
        )
        for alert in in_vivo.get("safety_alerts", []):
            document.add_paragraph(alert, style="List Bullet")

    if "docking" in metrics:
        document.add_paragraph(
            f"Docking candidates: "
            f"{len(metrics['docking'].get('candidates', []))}",
            style="List Bullet",
        )

    document.add_heading("Submitted Inputs", level=1)
    for key, value in inputs.items():
        document.add_heading(
            key.replace("_", " ").title(),
            level=2,
        )

        if isinstance(value, (dict, list)):
            text = json.dumps(
                value,
                ensure_ascii=False,
                indent=2,
                default=str,
            )
        else:
            text = str(value or "Not supplied")

        document.add_paragraph(text)

    document.add_heading("Calculated Metrics", level=1)
    for module_name, module_data in metrics.items():
        document.add_heading(
            module_name.replace("_", " ").title(),
            level=2,
        )
        document.add_paragraph(
            json.dumps(
                module_data,
                ensure_ascii=False,
                indent=2,
                default=str,
            )
        )

    document.add_heading("Critical Peer Review", level=1)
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

    buffer = BytesIO()
    document.save(buffer)
    return buffer.getvalue()


def make_pdf(
    title: str,
    inputs: dict[str, Any],
    metrics: dict[str, Any],
    critique: str,
) -> bytes:
    buffer = BytesIO()

    pdf = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=18 * mm,
        rightMargin=18 * mm,
        topMargin=16 * mm,
        bottomMargin=16 * mm,
        title="OncoResearch Hub Research Report",
    )

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "HubTitle",
        parent=styles["Title"],
        fontSize=18,
        leading=23,
        textColor=colors.HexColor("#183B5B"),
        alignment=TA_LEFT,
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
        wordWrap="CJK",
        spaceAfter=4,
    )

    def escape(value: Any) -> str:
        return str(value).replace("&", "&amp;").replace(
            "<",
            "&lt;",
        ).replace(">", "&gt;")

    story = [
        Paragraph(
            "OncoResearch Hub — Research Report",
            title_style,
        ),
        Paragraph(
            f"<b>Report:</b> {escape(title)}",
            body_style,
        ),
        Paragraph(
            "<b>Generated:</b> "
            + datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
            body_style,
        ),
        Paragraph(
            "Research support only. HED is not a safe dose or MTD. "
            "Docking scores are not proof of binding or efficacy.",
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

        story.append(Paragraph(
            f"<b>{escape(key.replace('_', ' ').title())}:</b> "
            f"{escape(rendered)}",
            body_style,
        ))

    story.append(Paragraph("Calculated Metrics", heading_style))

    for module_name, module_data in metrics.items():
        story.append(Paragraph(
            escape(module_name.replace("_", " ").title()),
            heading_style,
        ))
        story.append(Paragraph(
            escape(
                json.dumps(
                    module_data,
                    ensure_ascii=False,
                    default=str,
                )
            ),
            body_style,
        ))

    story.append(Paragraph("Critical Peer Review", heading_style))

    for line in critique.splitlines():
        stripped = line.strip()

        if not stripped:
            story.append(Spacer(1, 3))
        elif stripped.startswith("## "):
            story.append(Paragraph(
                escape(stripped[3:]),
                heading_style,
            ))
        elif re.match(r"^[-*]\s+", stripped):
            story.append(Paragraph(
                "&#8226;&nbsp;"
                + escape(re.sub(r"^[-*]\s+", "", stripped)),
                body_style,
            ))
        else:
            story.append(Paragraph(
                escape(stripped),
                body_style,
            ))

    pdf.build(story)
    return buffer.getvalue()


def make_xlsx(
    inputs: dict[str, Any],
    metrics: dict[str, Any],
    critique: str,
) -> bytes:
    buffer = BytesIO()

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        pd.DataFrame(
            [
                {"Field": key, "Value": str(value)}
                for key, value in inputs.items()
            ]
            or [{"Field": "None", "Value": ""}]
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

        for worksheet in writer.book.worksheets:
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

    return buffer.getvalue()


st.set_page_config(
    page_title=APP_TITLE,
    page_icon="🔬",
    layout="wide",
)

st.markdown(
    """
    <style>
    [data-testid="stMetric"] {
        background: var(--secondary-background-color);
        border: 1px solid rgba(127,127,127,0.16);
        border-radius: 14px;
        padding: 14px;
    }
    .block-container {
        max-width: 1500px;
        padding-top: 1.5rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

try:
    initialize_database()
except (sqlite3.DatabaseError, sqlite3.OperationalError):
    st.error(
        "Database is temporarily unavailable. "
        "Check persistent storage and application logs."
    )
    st.stop()


if "user_id" not in st.session_state:
    st.title("🔬 " + APP_TITLE)
    st.caption("Secure oncology research analysis workspace")

    login_tab, register_tab = st.tabs(
        ["Sign in", "Create account"]
    )

    with login_tab:
        with st.form("login_form"):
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
            account_id = authenticate_user(username, password)

            if account_id is None:
                st.error("Invalid username or password.")
            else:
                st.session_state.user_id = account_id
                st.session_state.username = username.strip()
                st.rerun()

    with register_tab:
        with st.form("register_form"):
            new_username = st.text_input("Username")
            new_password = st.text_input(
                "Password",
                type="password",
            )
            confirm_password = st.text_input(
                "Confirm password",
                type="password",
            )
            submitted = st.form_submit_button(
                "Create account"
            )

        if submitted:
            if new_password != confirm_password:
                st.error("Passwords do not match.")
            else:
                success, message = register_user(
                    new_username,
                    new_password,
                )
                (st.success if success else st.error)(message)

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
            "AI Reviewer",
            "History & Audit",
            "Reports",
        ],
    )

    st.divider()
    st.markdown("### AI backend")

    provider = st.radio(
        "Provider",
        ["Ollama — Local", "OpenAI — Cloud"],
    )

    if provider == "Ollama — Local":
        ai_model = st.text_input(
            "Ollama model",
            value="llama3",
        )
        available, status = check_ollama()

        if available:
            st.success("Ollama is available.")
        else:
            st.warning(status)

        api_key = ""

    else:
        ai_model = st.text_input(
            "OpenAI model",
            value="gpt-4o-mini",
        )
        api_key = st.text_input(
            "OpenAI API key",
            value=get_secret("OPENAI_API_KEY"),
            type="password",
        )

        if not api_key.strip():
            st.warning("Enter an API key to use AI review.")


    st.divider()

    if st.button("Sign out", use_container_width=True):
        st.session_state.clear()
        st.rerun()


st.warning(
    "Do not enter identifiable patient data. HED is not a safe dose, "
    "docking scores do not prove efficacy, and all results require "
    "independent review."
)


if page == "Overview":
    st.title("Project Overview")
    st.caption(
        "Research modules, recent activity and workflow readiness"
    )

    column1, column2, column3, column4 = st.columns(4)
    column1.metric("Analysis modules", "3")
    column2.metric("AI providers", "2")
    column3.metric("Export formats", "3")
    column4.metric("Storage", "SQLite")

    st.subheader("Recent analyses")

    try:
        analyses = list_analyses(user_id)
    except sqlite3.Error:
        st.error("Analysis history is temporarily unavailable.")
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
                for row in analyses[:10]
            ]),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("No saved analyses yet.")

    st.subheader("Workflow readiness")

    st.dataframe(
        pd.DataFrame(
            [
                ["In Vitro", "Dose-response and viability", "Available"],
                ["In Vivo / PK", "HED and optional threshold", "Available"],
                ["Molecular Docking", "Score and RMSD", "Screening only"],
                ["AI Reviewer", "Four-section critique", "Available"],
            ],
            columns=["Module", "Evidence", "Status"],
        ),
        use_container_width=True,
        hide_index=True,
    )


elif page == "In Vitro":
    st.title("In Vitro Analysis")
    st.caption("Dose-response and exploratory IC50 interpolation")

    with st.form("in_vitro_form"):
        title = st.text_input(
            "Analysis title",
            value="In vitro dose-response",
        )
        cell_model = st.text_input("Cell model")
        compound = st.text_input("Compound")
        exposure = st.text_input("Exposure time")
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
            step=1,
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
                len(result["dose_response"]),
            )
            col3.metric(
                "Biological replicates",
                replicates,
            )

            st.plotly_chart(
                dose_response_chart(
                    result["dose_response"],
                    result["ic50"],
                ),
                use_container_width=True,
            )

            st.info(result["status"])

            for issue in result["validity_issues"]:
                st.warning(issue)

            st.caption(result["method_note"])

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


elif page == "In Vivo / PK":
    st.title("In Vivo and PK/PD")
    st.caption(
        "HED scaling and exploratory half-life estimation"
    )

    with st.form("in_vivo_form"):
        title = st.text_input(
            "Analysis title",
            value="In vivo PK/PD",
        )
        species = st.selectbox(
            "Animal species",
            list(KM_FACTORS),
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
                float(study_limit) if use_limit else None,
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
                sum(
                    alert.startswith("BLOCKING:")
                    for alert in hed["safety_alerts"]
                ),
            )

            st.plotly_chart(
                hed_chart(hed),
                use_container_width=True,
            )

            if pk.get("pk_points"):
                st.plotly_chart(
                    pk_chart(pk["pk_points"]),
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


elif page == "Molecular Docking":
    st.title("Molecular Docking")
    st.caption(
        "Rank candidates and flag weak interactions"
    )

    with st.form("docking_form"):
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

            if candidates:
                col1, col2, col3 = st.columns(3)
                col1.metric(
                    "Candidates",
                    len(candidates),
                )
                col2.metric(
                    "Weak interactions",
                    sum(
                        candidate["Weak interaction flag"]
                        for candidate in candidates
                    ),
                )
                col3.metric(
                    "RMSD warnings",
                    sum(
                        candidate["RMSD threshold flag"]
                        for candidate in candidates
                    ),
                )

                st.plotly_chart(
                    docking_chart(candidates),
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
                "docking_rows": docking_text,
                "rmsd_threshold_angstrom": rmsd_threshold,
                "temperature_kelvin": temperature,
            }

            st.session_state.draft_metrics = {
                "docking": result,
            }

        except Exception as exc:
            st.error(str(exc))


elif page == "AI Reviewer":
    st.title("AI Oncology Consultant")
    st.caption(
        "Strict peer review, not patient-specific clinical advice"
    )

    if "chat_history" not in st.session_state:
        st.session_state.chat_history = []

    for role, message in st.session_state.chat_history:
        with st.chat_message(role):
            st.markdown(message)

    question = st.chat_input(
        "Submit a hypothesis, protocol, calculation or question"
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
            with st.spinner("Preparing critical review..."):
                if provider == "Ollama — Local":
                    critique = request_ollama_review(
                        ai_model,
                        payload,
                    )
                else:
                    if not api_key.strip():
                        raise ValueError(
                            "Enter an OpenAI API key."
                        )
                    critique = request_openai_review(
                        ai_model,
                        api_key,
                        payload,
                    )

                validate_critique(critique)

            st.session_state.chat_history.append(
                ("assistant", critique)
            )
            st.session_state.last_critique = critique
            st.rerun()

        except ValueError as exc:
            st.error(str(exc))
        except ConnectionError:
            st.error(
                "AI provider unavailable: Ollama is not reachable."
            )
        except requests.exceptions.Timeout:
            st.error("AI provider timed out.")
        except requests.exceptions.RequestException:
            st.error("AI provider connection failed.")
        except Exception:
            st.error(
                "The AI review could not be completed."
            )


elif page == "History & Audit":
    st.title("History & Audit")

    try:
        analyses = list_analyses(user_id)
        events = list_audit_events(user_id)
    except sqlite3.Error:
        st.error("History is temporarily unavailable.")
        analyses = []
        events = []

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

        choices = {
            f"v{row['version']} — {row['title']}": row
            for row in analyses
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

        st.json({
            "inputs":
                json.loads(selected["inputs_json"]),
            "metrics":
                json.loads(selected["metrics_json"]),
        })

        if selected["critique"]:
            st.subheader("Saved AI critique")
            st.markdown(selected["critique"])
    else:
        st.info("No saved analyses.")

    st.subheader("Audit events")

    if events:
        st.dataframe(
            pd.DataFrame([
                {
                    "Analysis ID": row["analysis_id"],
                    "Event": row["event_type"],
                    "Details": row["details"],
                    "Created": row["created_at"],
                }
                for row in events
            ]),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("No audit events.")


elif page == "Reports":
    st.title("Publication-Ready Reports")
    st.caption(
        "Compile module results and peer review into Word, PDF and Excel."
    )

    report_title = st.text_input(
        "Report title",
        value="OncoResearch Hub Report",
    )

    critique = st.text_area(
        "AI critique",
        value=st.session_state.get("last_critique", ""),
        height=240,
    )

    draft_inputs = st.session_state.get(
        "draft_inputs",
        {},
    )
    draft_metrics = st.session_state.get(
        "draft_metrics",
        {},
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
            "No AI critique supplied.\n\n"
            "## 2. Cross-Module Consistency Check\n"
            "Not assessed.\n\n"
            "## 3. Required Protocol Corrections\n"
            "Not assessed.\n\n"
            "## 4. Next-Step Experimental Roadmap\n"
            "Obtain independent scientific and statistical review."
        )

    col_save, col_export = st.columns(2)

    with col_save:
        if st.button(
            "Save analysis",
            type="primary",
            use_container_width=True,
        ):
            try:
                analysis_id = save_analysis(
                    user_id=user_id,
                    title=report_title,
                    inputs=draft_inputs,
                    metrics=selected_metrics,
                    critique=critique,
                    provider=provider,
                    model=ai_model,
                )
                st.success(
                    f"Saved as analysis version {analysis_id}"
                )
            except sqlite3.Error:
                st.error(
                    "The analysis could not be saved."
                )

    with col_export:
        prepare = st.button(
            "Prepare exports",
            use_container_width=True,
        )

    if prepare:
        try:
            st.session_state.report_docx = make_docx(
                report_title,
                draft_inputs,
                selected_metrics,
                critique,
            )
            st.session_state.report_pdf = make_pdf(
                report_title,
                draft_inputs,
                selected_metrics,
                critique,
            )
            st.session_state.report_xlsx = make_xlsx(
                draft_inputs,
                selected_metrics,
                critique,
            )
            st.success(
                "Report exports prepared."
            )
        except Exception:
            st.error(
                "Export files could not be generated."
            )

    if (
        "report_docx" in st.session_state
        and "report_pdf" in st.session_state
        and "report_xlsx" in st.session_state
    ):
        col1, col2, col3 = st.columns(3)

        with col1:
            st.download_button(
                "Download DOCX",
                data=st.session_state.report_docx,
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
                data=st.session_state.report_pdf,
                file_name="oncoresearch_report.pdf",
                mime="application/pdf",
                use_container_width=True,
            )

        with col3:
            st.download_button(
                "Download Excel",
                data=st.session_state.report_xlsx,
                file_name="oncoresearch_report.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True,
            )


st.divider()
st.caption(
    "OncoResearch Hub is a research support tool. "
    "Independent scientific, statistical and clinical review is required."
)from __future__ import annotations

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
import requests
import streamlit as st
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from openai import OpenAI
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from plotly.graph_objects import Figure, Scatter
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer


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

REVIEW_PROMPT = """
You are a rigorous oncology scientific peer reviewer.

Do not invent data, calculations, references, p-values, sample sizes or results.
Do not blindly agree with the author.

Review:
- Hypothesis and endpoint definition
- Controls, randomization, blinding and bias
- Biological versus technical replicates
- Sample-size rationale and statistical power
- P-values, confidence intervals and multiplicity
- Missing data and selective reporting
- Survival-analysis assumptions
- IC50 fitting assumptions
- HED limitations
- Docking score limitations

State missing information clearly. Do not give patient-specific treatment advice.

Return exactly these sections:
## 1. Critical Flaws & Safety Alerts
## 2. Cross-Module Consistency Check
## 3. Required Protocol Corrections
## 4. Next-Step Experimental Roadmap
"""


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def db_connect() -> sqlite3.Connection:
    db_path = Path(DB_PATH)
    db_path.parent.mkdir(parents=True, exist_ok=True)

    connection = sqlite3.connect(str(db_path), timeout=30)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.execute("PRAGMA journal_mode = WAL")
    connection.execute("PRAGMA busy_timeout = 30000")
    return connection


def initialize_database() -> None:
    with db_connect() as connection:
        integrity = connection.execute("PRAGMA integrity_check").fetchone()
        if integrity is None or integrity[0] != "ok":
            raise sqlite3.DatabaseError("SQLite integrity check failed.")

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

        existing = {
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
            if column_name not in existing:
                connection.execute(
                    f"ALTER TABLE analyses "
                    f"ADD COLUMN {column_name} {definition}"
                )


def register_user(username: str, password: str) -> tuple[bool, str]:
    username = username.strip()

    if not re.fullmatch(r"[A-Za-z0-9_.-]{3,32}", username):
        return False, (
            "Username 3–32 ta belgidan iborat bo‘lishi kerak."
        )

    if len(password) < 12:
        return False, "Parol kamida 12 ta belgidan iborat bo‘lishi kerak."

    password_bytes = password.encode("utf-8")
    if len(password_bytes) > 72:
        return False, "Parol 72 UTF-8 baytdan oshmasligi kerak."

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
        return True, "Hisob muvaffaqiyatli yaratildi."
    except sqlite3.IntegrityError:
        return False, "Bu username avval ro‘yxatdan o‘tgan."


def authenticate_user(username: str, password: str) -> int | None:
    with db_connect() as connection:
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

    if matches:
        return int(row["id"])
    return None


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
        next_version_row = connection.execute(
            """
            SELECT COALESCE(MAX(version), 0) + 1 AS next_version
            FROM analyses
            WHERE user_id = ?
            """,
            (user_id,),
        ).fetchone()

        next_version = int(next_version_row["next_version"])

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


def parse_float_list(raw: str, label: str) -> list[float]:
    values: list[float] = []

    for item in raw.split(","):
        item = item.strip()
        if not item:
            continue

        try:
            value = float(item)
        except ValueError as exc:
            raise ValueError(
                f"{label} ichida noto‘g‘ri son bor: {item}"
            ) from exc

        if not math.isfinite(value):
            raise ValueError(
                f"{label} ichida chekli son bo‘lishi shart."
            )

        values.append(value)

    if not values:
        raise ValueError(f"{label} bo‘sh bo‘lmasligi kerak.")

    return values


def calculate_in_vitro(
    concentration_text: str,
    viability_text: str,
) -> dict[str, Any]:
    concentrations = parse_float_list(
        concentration_text,
        "Konsentratsiya",
    )
    viability = parse_float_list(
        viability_text,
        "Viability",
    )

    if len(concentrations) != len(viability):
        raise ValueError(
            "Konsentratsiya va viability qiymatlarining soni teng bo‘lishi kerak."
        )

    if len(concentrations) < 3:
        raise ValueError("Kamida 3 ta dose nuqtasi kerak.")

    if any(value <= 0 for value in concentrations):
        raise ValueError("Konsentratsiya noldan katta bo‘lishi kerak.")

    if any(value < 0 or value > 100 for value in viability):
        raise ValueError("Viability 0–100 oralig‘ida bo‘lishi kerak.")

    pairs = sorted(
        zip(concentrations, viability),
        key=lambda item: item[0],
    )

    if len({concentration for concentration, _ in pairs}) != len(pairs):
        raise ValueError("Konsentratsiya qiymatlarida takrorlanmaslik kerak.")

    crossings: list[float] = []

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

    issues: list[str] = []

    if len(pairs) < 4:
        issues.append("4 tadan kam dose nuqtasi; IC50 bahosi noaniq.")

    upward_steps = sum(
        1
        for (_, previous), (_, current) in zip(pairs, pairs[1:])
        if current > previous + 5
    )
    if upward_steps:
        issues.append(
            "Viability ayni bir dose oshishi bilan 5 foizdan ko‘p oshgan."
        )

    if len(crossings) > 1:
        issues.append("Bir necha 50% viability kesishuvi aniqlangan.")

    ic50 = crossings[0] if crossings else None

    status = (
        "Oddiy log-dose interpolation; bu nonlinear curve fit emas."
        if ic50 is not None
        else "50% viability nuqtasi berilgan dose oralig‘ida aniqlanmadi."
    )

    return {
        "dose_response": rows,
        "ic50": ic50,
        "status": status,
        "validity_issues": issues,
        "method_note": (
            "Bu natija replicate uncertainty yoki 4-parameter curve fit "
            "hisoblamaydi."
        ),
    }


def calculate_hed(
    species: str,
    animal_dose: float,
    study_limit: float | None,
    limit_source: str,
) -> dict[str, Any]:
    if species not in KM_FACTORS:
        raise ValueError("Hayvon turi noto‘g‘ri tanlangan.")

    if not math.isfinite(animal_dose) or animal_dose <= 0:
        raise ValueError("Animal dose musbat chekli son bo‘lishi kerak.")

    animal_km = KM_FACTORS[species]
    human_km = 37.0
    hed = animal_dose * animal_km / human_km
    alerts: list[str] = []

    if study_limit is None:
        alerts.append(
            "Protocolga tegishli xavfsizlik limiti kiritilmagan."
        )
    else:
        if not math.isfinite(study_limit) or study_limit <= 0:
            raise ValueError("Study limit musbat chekli son bo‘lishi kerak.")

        if not limit_source.strip():
            alerts.append(
                "BLOCKING: Study limit manbasi yoki asoslanishi kiritilmagan."
            )

        if hed > study_limit:
            alerts.append(
                f"BLOCKING: Calculated HED {hed:.6g} mg/kg "
                f"study limit {study_limit:.6g} mg/kg dan yuqori."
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
            "HED tana yuzi scaling taxminidir. Bu safe dose, MTD "
            "yoki klinik tavsiya emas."
        ),
    }


def calculate_half_life(
    time_text: str,
    concentration_text: str,
) -> dict[str, Any]:
    if not time_text.strip() and not concentration_text.strip():
        return {
            "half_life": None,
            "r_squared": None,
            "status": "PK ma’lumotlari kiritilmagan.",
        }

    times = parse_float_list(time_text, "PK time")
    concentrations = parse_float_list(
        concentration_text,
        "PK concentration",
    )

    if len(times) != len(concentrations):
        raise ValueError(
            "PK time va concentration qiymatlari soni teng bo‘lishi kerak."
        )

    if len(times) < 3:
        raise ValueError("Kamida 3 ta paired PK nuqtasi kerak.")

    if any(time < 0 for time in times):
        raise ValueError("PK time manfiy bo‘lmasligi kerak.")

    if any(value <= 0 for value in concentrations):
        raise ValueError("PK concentration noldan katta bo‘lishi kerak.")

    pairs = sorted(
        zip(times, concentrations),
        key=lambda item: item[0],
    )

    if len({time for time, _ in pairs}) != len(pairs):
        raise ValueError("PK time qiymatlari takrorlanmasligi kerak.")

    x = [time for time, _ in pairs]
    y = [math.log(value) for _, value in pairs]

    x_mean = sum(x) / len(x)
    y_mean = sum(y) / len(y)
    denominator = sum((value - x_mean) ** 2 for value in x)

    if denominator == 0:
        raise ValueError("PK time qiymatlari bir xil.")

    slope = sum(
        (time - x_mean) * (log_value - y_mean)
        for time, log_value in zip(x, y)
    ) / denominator

    intercept = y_mean - slope * x_mean
    fitted = [intercept + slope * time for time in x]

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
            "r_squared": r_squared,
            "status": "Terminal log-linear decline aniqlanmadi.",
        }

    return {
        "half_life": math.log(2) / abs(slope),
        "r_squared": r_squared,
        "status": "Exploratory log-linear terminal-phase estimate.",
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
        raise ValueError("RMSD threshold manfiy bo‘lmasligi kerak.")

    if temperature <= 0:
        raise ValueError("Temperature noldan katta bo‘lishi kerak.")

    candidates: list[dict[str, Any]] = []

    for line_number, raw_line in enumerate(
        docking_text.splitlines(),
        start=1,
    ):
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue

        fields = [part.strip() for part in line.split(",")]
        if len(fields) != 4:
            raise ValueError(
                f"{line_number}-qator: "
                "ligand,receptor,deltaG_kcal_mol,RMSD_angstrom"
            )

        ligand, receptor, delta_text, rmsd_text = fields
        if not ligand or not receptor:
            raise ValueError(
                f"{line_number}-qator: ligand va receptor kerak."
            )

        try:
            delta_g = float(delta_text)
            rmsd = float(rmsd_text)
        except ValueError as exc:
            raise ValueError(
                f"{line_number}-qator: Delta G va RMSD son bo‘lishi kerak."
            ) from exc

        if not math.isfinite(delta_g) or not math.isfinite(rmsd):
            raise ValueError(
                f"{line_number}-qator: qiymatlar chekli bo‘lishi kerak."
            )

        if rmsd < 0:
            raise ValueError(
                f"{line_number}-qator: RMSD manfiy bo‘lishi mumkin emas."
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

        candidates.append({
            "Ligand": ligand,
            "Receptor": receptor,
            "Delta G (kcal/mol)": delta_g,
            "RMSD (Å)": rmsd,
            "Theoretical Ki (M)": theoretical_ki,
            "Weak interaction flag": delta_g > -6.0,
            "RMSD threshold flag": rmsd > rmsd_threshold,
        })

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
            "Docking score screening ko‘rsatkichidir; "
            "binding, inhibition yoki efficacy isboti emas."
        ),
    }


def get_secret(name: str) -> str:
    value = os.getenv(name, "")
    if value:
        return value

    try:
        return str(st.secrets.get(name, "")).strip()
    except Exception:
        return ""


def check_ollama() -> tuple[bool, str]:
    base_url = get_secret("OLLAMA_URL") or "http://localhost:11434"
    base_url = base_url.rstrip("/")

    try:
        response = requests.get(
            f"{base_url}/api/tags",
            timeout=5,
        )
        response.raise_for_status()
        return True, base_url
    except requests.exceptions.RequestException:
        return False, (
            "Ollama serveriga ulanib bo‘lmadi. "
            "Lokal Ollama yoki OLLAMA_URL sozlamasini tekshiring."
        )


def request_ollama_review(
    model: str,
    payload: dict[str, Any],
) -> str:
    available, base_url = check_ollama()
    if not available:
        raise ConnectionError(base_url)

    response = requests.post(
        f"{base_url}/api/chat",
        json={
            "model": model,
            "stream": False,
            "messages": [
                {
                    "role": "system",
                    "content": REVIEW_PROMPT,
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

    critique = (
        response.json()
        .get("message", {})
        .get("content", "")
        .strip()
    )

    if not critique:
        raise RuntimeError("Ollama bo‘sh javob qaytardi.")

    return critique


def request_openai_review(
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
                "content": REVIEW_PROMPT,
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
        raise RuntimeError("OpenAI bo‘sh javob qaytardi.")

    return critique.strip()


def validate_critique(critique: str) -> None:
    headings = (
        "## 1. Critical Flaws & Safety Alerts",
        "## 2. Cross-Module Consistency Check",
        "## 3. Required Protocol Corrections",
        "## 4. Next-Step Experimental Roadmap",
    )

    if any(heading not in critique for heading in headings):
        raise ValueError(
            "AI javobi talab qilingan 4 bo‘lim tuzilmasiga mos emas."
        )


def dose_response_chart(
    rows: list[dict[str, Any]],
    ic50: float | None,
) -> Figure:
    figure = Figure()

    figure.add_trace(Scatter(
        x=[row["Concentration"] for row in rows],
        y=[row["Viability (%)"] for row in rows],
        mode="markers+lines",
        name="Observed viability",
        marker={"size": 9, "color": "#16A6A1"},
        line={"color": "#16A6A1"},
    ))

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
        height=420,
    )
    return figure


def hed_chart(hed: dict[str, Any]) -> Figure:
    figure = Figure()

    figure.add_bar(
        x=["Calculated HED"],
        y=[hed["hed_mg_per_kg"]],
        name="Calculated HED",
        marker_color="#16A6A1",
    )

    if hed["study_limit_mg_per_kg"] is not None:
        figure.add_bar(
            x=["Entered study limit"],
            y=[hed["study_limit_mg_per_kg"]],
            name="Entered limit",
            marker_color="#D68B22",
        )

    figure.update_layout(
        template="plotly_white",
        title="HED and Study Limit",
        yaxis={"title": "mg/kg"},
        height=370,
    )
    return figure


def pk_chart(pk_points: list[dict[str, Any]]) -> Figure:
    figure = Figure()

    figure.add_trace(Scatter(
        x=[point["Time"] for point in pk_points],
        y=[point["Concentration"] for point in pk_points],
        mode="markers+lines",
        name="Observed concentration",
        marker={"size": 9, "color": "#16A6A1"},
        line={"color": "#16A6A1"},
    ))

    figure.update_layout(
        template="plotly_white",
        title="PK Concentration-Time",
        xaxis={"title": "Time"},
        yaxis={"title": "Concentration", "type": "log"},
        height=390,
    )
    return figure


def docking_chart(
    candidates: list[dict[str, Any]],
) -> Figure:
    figure = Figure()

    figure.add_bar(
        x=[candidate["Delta G (kcal/mol)"] for candidate in candidates],
        y=[candidate["Ligand"] for candidate in candidates],
        orientation="h",
        marker_color=[
            "#C43D4D"
            if candidate["Weak interaction flag"]
            else "#16A6A1"
            for candidate in candidates
        ],
    )

    figure.update_layout(
        template="plotly_white",
        title="Docking Energy Ranking",
        xaxis={"title": "Delta G (kcal/mol)"},
        yaxis={"autorange": "reversed"},
        height=400,
    )
    return figure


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
        "OncoResearch Hub — Research Report",
        level=0,
    )
    document.add_paragraph(f"Report: {title}")
    document.add_paragraph(
        "Generated: "
        + datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    )
    document.add_paragraph(
        "Research support only. HED is not a safe dose or MTD. "
        "Docking scores are not proof of binding or efficacy."
    )

    document.add_heading("Executive Summary", level=1)

    if "in_vitro" in metrics:
        ic50 = metrics["in_vitro"].get("ic50")
        document.add_paragraph(
            "Interpolated IC50: "
            + ("Not estimated" if ic50 is None else f"{ic50:.6g}"),
            style="List Bullet",
        )

    if "in_vivo" in metrics:
        in_vivo = metrics["in_vivo"]
        document.add_paragraph(
            f"Calculated HED: "
            f"{in_vivo.get('hed_mg_per_kg')} mg/kg",
            style="List Bullet",
        )
        for alert in in_vivo.get("safety_alerts", []):
            document.add_paragraph(alert, style="List Bullet")

    if "docking" in metrics:
        document.add_paragraph(
            f"Docking candidates: "
            f"{len(metrics['docking'].get('candidates', []))}",
            style="List Bullet",
        )

    document.add_heading("Submitted Inputs", level=1)
    for key, value in inputs.items():
        document.add_heading(
            key.replace("_", " ").title(),
            level=2,
        )

        if isinstance(value, (dict, list)):
            text = json.dumps(
                value,
                ensure_ascii=False,
                indent=2,
                default=str,
            )
        else:
            text = str(value or "Not supplied")

        document.add_paragraph(text)

    document.add_heading("Calculated Metrics", level=1)
    for module_name, module_data in metrics.items():
        document.add_heading(
            module_name.replace("_", " ").title(),
            level=2,
        )
        document.add_paragraph(
            json.dumps(
                module_data,
                ensure_ascii=False,
                indent=2,
                default=str,
            )
        )

    document.add_heading("Critical Peer Review", level=1)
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

    buffer = BytesIO()
    document.save(buffer)
    return buffer.getvalue()


def make_pdf(
    title: str,
    inputs: dict[str, Any],
    metrics: dict[str, Any],
    critique: str,
) -> bytes:
    buffer = BytesIO()

    pdf = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=18 * mm,
        rightMargin=18 * mm,
        topMargin=16 * mm,
        bottomMargin=16 * mm,
        title="OncoResearch Hub Research Report",
    )

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "HubTitle",
        parent=styles["Title"],
        fontSize=18,
        leading=23,
        textColor=colors.HexColor("#183B5B"),
        alignment=TA_LEFT,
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
        wordWrap="CJK",
        spaceAfter=4,
    )

    def escape(value: Any) -> str:
        return str(value).replace("&", "&amp;").replace(
            "<",
            "&lt;",
        ).replace(">", "&gt;")

    story = [
        Paragraph(
            "OncoResearch Hub — Research Report",
            title_style,
        ),
        Paragraph(
            f"<b>Report:</b> {escape(title)}",
            body_style,
        ),
        Paragraph(
            "<b>Generated:</b> "
            + datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
            body_style,
        ),
        Paragraph(
            "Research support only. HED is not a safe dose or MTD. "
            "Docking scores are not proof of binding or efficacy.",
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

        story.append(Paragraph(
            f"<b>{escape(key.replace('_', ' ').title())}:</b> "
            f"{escape(rendered)}",
            body_style,
        ))

    story.append(Paragraph("Calculated Metrics", heading_style))

    for module_name, module_data in metrics.items():
        story.append(Paragraph(
            escape(module_name.replace("_", " ").title()),
            heading_style,
        ))
        story.append(Paragraph(
            escape(
                json.dumps(
                    module_data,
                    ensure_ascii=False,
                    default=str,
                )
            ),
            body_style,
        ))

    story.append(Paragraph("Critical Peer Review", heading_style))

    for line in critique.splitlines():
        stripped = line.strip()

        if not stripped:
            story.append(Spacer(1, 3))
        elif stripped.startswith("## "):
            story.append(Paragraph(
                escape(stripped[3:]),
                heading_style,
            ))
        elif re.match(r"^[-*]\s+", stripped):
            story.append(Paragraph(
                "&#8226;&nbsp;"
                + escape(re.sub(r"^[-*]\s+", "", stripped)),
                body_style,
            ))
        else:
            story.append(Paragraph(
                escape(stripped),
                body_style,
            ))

    pdf.build(story)
    return buffer.getvalue()


def make_xlsx(
    inputs: dict[str, Any],
    metrics: dict[str, Any],
    critique: str,
) -> bytes:
    buffer = BytesIO()

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        pd.DataFrame(
            [
                {"Field": key, "Value": str(value)}
                for key, value in inputs.items()
            ]
            or [{"Field": "None", "Value": ""}]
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

        for worksheet in writer.book.worksheets:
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

    return buffer.getvalue()


st.set_page_config(
    page_title=APP_TITLE,
    page_icon="🔬",
    layout="wide",
)

st.markdown(
    """
    <style>
    [data-testid="stMetric"] {
        background: var(--secondary-background-color);
        border: 1px solid rgba(127,127,127,0.16);
        border-radius: 14px;
        padding: 14px;
    }
    .block-container {
        max-width: 1500px;
        padding-top: 1.5rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

try:
    initialize_database()
except (sqlite3.DatabaseError, sqlite3.OperationalError):
    st.error(
        "Database is temporarily unavailable. "
        "Check persistent storage and application logs."
    )
    st.stop()


if "user_id" not in st.session_state:
    st.title("🔬 " + APP_TITLE)
    st.caption("Secure oncology research analysis workspace")

    login_tab, register_tab = st.tabs(
        ["Sign in", "Create account"]
    )

    with login_tab:
        with st.form("login_form"):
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
            account_id = authenticate_user(username, password)

            if account_id is None:
                st.error("Invalid username or password.")
            else:
                st.session_state.user_id = account_id
                st.session_state.username = username.strip()
                st.rerun()

    with register_tab:
        with st.form("register_form"):
            new_username = st.text_input("Username")
            new_password = st.text_input(
                "Password",
                type="password",
            )
            confirm_password = st.text_input(
                "Confirm password",
                type="password",
            )
            submitted = st.form_submit_button(
                "Create account"
            )

        if submitted:
            if new_password != confirm_password:
                st.error("Passwords do not match.")
            else:
                success, message = register_user(
                    new_username,
                    new_password,
                )
                (st.success if success else st.error)(message)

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
            "AI Reviewer",
            "History & Audit",
            "Reports",
        ],
    )

    st.divider()
    st.markdown("### AI backend")

    provider = st.radio(
        "Provider",
        ["Ollama — Local", "OpenAI — Cloud"],
    )

    if provider == "Ollama — Local":
        ai_model = st.text_input(
            "Ollama model",
            value="llama3",
        )
        available, status = check_ollama()

        if available:
            st.success("Ollama is available.")
        else:
            st.warning(status)

        api_key = ""

    else:
        ai_model = st.text_input(
            "OpenAI model",
            value="gpt-4o-mini",
        )
        api_key = st.text_input(
            "OpenAI API key",
            value=get_secret("OPENAI_API_KEY"),
            type="password",
        )

        if not api_key.strip():
            st.warning("Enter an API key to use AI review.")


    st.divider()

    if st.button("Sign out", use_container_width=True):
        st.session_state.clear()
        st.rerun()


st.warning(
    "Do not enter identifiable patient data. HED is not a safe dose, "
    "docking scores do not prove efficacy, and all results require "
    "independent review."
)


if page == "Overview":
    st.title("Project Overview")
    st.caption(
        "Research modules, recent activity and workflow readiness"
    )

    column1, column2, column3, column4 = st.columns(4)
    column1.metric("Analysis modules", "3")
    column2.metric("AI providers", "2")
    column3.metric("Export formats", "3")
    column4.metric("Storage", "SQLite")

    st.subheader("Recent analyses")

    try:
        analyses = list_analyses(user_id)
    except sqlite3.Error:
        st.error("Analysis history is temporarily unavailable.")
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
                for row in analyses[:10]
            ]),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("No saved analyses yet.")

    st.subheader("Workflow readiness")

    st.dataframe(
        pd.DataFrame(
            [
                ["In Vitro", "Dose-response and viability", "Available"],
                ["In Vivo / PK", "HED and optional threshold", "Available"],
                ["Molecular Docking", "Score and RMSD", "Screening only"],
                ["AI Reviewer", "Four-section critique", "Available"],
            ],
            columns=["Module", "Evidence", "Status"],
        ),
        use_container_width=True,
        hide_index=True,
    )


elif page == "In Vitro":
    st.title("In Vitro Analysis")
    st.caption("Dose-response and exploratory IC50 interpolation")

    with st.form("in_vitro_form"):
        title = st.text_input(
            "Analysis title",
            value="In vitro dose-response",
        )
        cell_model = st.text_input("Cell model")
        compound = st.text_input("Compound")
        exposure = st.text_input("Exposure time")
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
            step=1,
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
                len(result["dose_response"]),
            )
            col3.metric(
                "Biological replicates",
                replicates,
            )

            st.plotly_chart(
                dose_response_chart(
                    result["dose_response"],
                    result["ic50"],
                ),
                use_container_width=True,
            )

            st.info(result["status"])

            for issue in result["validity_issues"]:
                st.warning(issue)

            st.caption(result["method_note"])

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


elif page == "In Vivo / PK":
    st.title("In Vivo and PK/PD")
    st.caption(
        "HED scaling and exploratory half-life estimation"
    )

    with st.form("in_vivo_form"):
        title = st.text_input(
            "Analysis title",
            value="In vivo PK/PD",
        )
        species = st.selectbox(
            "Animal species",
            list(KM_FACTORS),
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
                float(study_limit) if use_limit else None,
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
                sum(
                    alert.startswith("BLOCKING:")
                    for alert in hed["safety_alerts"]
                ),
            )

            st.plotly_chart(
                hed_chart(hed),
                use_container_width=True,
            )

            if pk.get("pk_points"):
                st.plotly_chart(
                    pk_chart(pk["pk_points"]),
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


elif page == "Molecular Docking":
    st.title("Molecular Docking")
    st.caption(
        "Rank candidates and flag weak interactions"
    )

    with st.form("docking_form"):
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

            if candidates:
                col1, col2, col3 = st.columns(3)
                col1.metric(
                    "Candidates",
                    len(candidates),
                )
                col2.metric(
                    "Weak interactions",
                    sum(
                        candidate["Weak interaction flag"]
                        for candidate in candidates
                    ),
                )
                col3.metric(
                    "RMSD warnings",
                    sum(
                        candidate["RMSD threshold flag"]
                        for candidate in candidates
                    ),
                )

                st.plotly_chart(
                    docking_chart(candidates),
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
                "docking_rows": docking_text,
                "rmsd_threshold_angstrom": rmsd_threshold,
                "temperature_kelvin": temperature,
            }

            st.session_state.draft_metrics = {
                "docking": result,
            }

        except Exception as exc:
            st.error(str(exc))


elif page == "AI Reviewer":
    st.title("AI Oncology Consultant")
    st.caption(
        "Strict peer review, not patient-specific clinical advice"
    )

    if "chat_history" not in st.session_state:
        st.session_state.chat_history = []

    for role, message in st.session_state.chat_history:
        with st.chat_message(role):
            st.markdown(message)

    question = st.chat_input(
        "Submit a hypothesis, protocol, calculation or question"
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
            with st.spinner("Preparing critical review..."):
                if provider == "Ollama — Local":
                    critique = request_ollama_review(
                        ai_model,
                        payload,
                    )
                else:
                    if not api_key.strip():
                        raise ValueError(
                            "Enter an OpenAI API key."
                        )
                    critique = request_openai_review(
                        ai_model,
                        api_key,
                        payload,
                    )

                validate_critique(critique)

            st.session_state.chat_history.append(
                ("assistant", critique)
            )
            st.session_state.last_critique = critique
            st.rerun()

        except ValueError as exc:
            st.error(str(exc))
        except ConnectionError:
            st.error(
                "AI provider unavailable: Ollama is not reachable."
            )
        except requests.exceptions.Timeout:
            st.error("AI provider timed out.")
        except requests.exceptions.RequestException:
            st.error("AI provider connection failed.")
        except Exception:
            st.error(
                "The AI review could not be completed."
            )


elif page == "History & Audit":
    st.title("History & Audit")

    try:
        analyses = list_analyses(user_id)
        events = list_audit_events(user_id)
    except sqlite3.Error:
        st.error("History is temporarily unavailable.")
        analyses = []
        events = []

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

        choices = {
            f"v{row['version']} — {row['title']}": row
            for row in analyses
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

        st.json({
            "inputs":
                json.loads(selected["inputs_json"]),
            "metrics":
                json.loads(selected["metrics_json"]),
        })

        if selected["critique"]:
            st.subheader("Saved AI critique")
            st.markdown(selected["critique"])
    else:
        st.info("No saved analyses.")

    st.subheader("Audit events")

    if events:
        st.dataframe(
            pd.DataFrame([
                {
                    "Analysis ID": row["analysis_id"],
                    "Event": row["event_type"],
                    "Details": row["details"],
                    "Created": row["created_at"],
                }
                for row in events
            ]),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("No audit events.")


elif page == "Reports":
    st.title("Publication-Ready Reports")
    st.caption(
        "Compile module results and peer review into Word, PDF and Excel."
    )

    report_title = st.text_input(
        "Report title",
        value="OncoResearch Hub Report",
    )

    critique = st.text_area(
        "AI critique",
        value=st.session_state.get("last_critique", ""),
        height=240,
    )

    draft_inputs = st.session_state.get(
        "draft_inputs",
        {},
    )
    draft_metrics = st.session_state.get(
        "draft_metrics",
        {},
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
            "No AI critique supplied.\n\n"
            "## 2. Cross-Module Consistency Check\n"
            "Not assessed.\n\n"
            "## 3. Required Protocol Corrections\n"
            "Not assessed.\n\n"
            "## 4. Next-Step Experimental Roadmap\n"
            "Obtain independent scientific and statistical review."
        )

    col_save, col_export = st.columns(2)

    with col_save:
        if st.button(
            "Save analysis",
            type="primary",
            use_container_width=True,
        ):
            try:
                analysis_id = save_analysis(
                    user_id=user_id,
                    title=report_title,
                    inputs=draft_inputs,
                    metrics=selected_metrics,
                    critique=critique,
                    provider=provider,
                    model=ai_model,
                )
                st.success(
                    f"Saved as analysis version {analysis_id}"
                )
            except sqlite3.Error:
                st.error(
                    "The analysis could not be saved."
                )

    with col_export:
        prepare = st.button(
            "Prepare exports",
            use_container_width=True,
        )

    if prepare:
        try:
            st.session_state.report_docx = make_docx(
                report_title,
                draft_inputs,
                selected_metrics,
                critique,
            )
            st.session_state.report_pdf = make_pdf(
                report_title,
                draft_inputs,
                selected_metrics,
                critique,
            )
            st.session_state.report_xlsx = make_xlsx(
                draft_inputs,
                selected_metrics,
                critique,
            )
            st.success(
                "Report exports prepared."
            )
        except Exception:
            st.error(
                "Export files could not be generated."
            )

    if (
        "report_docx" in st.session_state
        and "report_pdf" in st.session_state
        and "report_xlsx" in st.session_state
    ):
        col1, col2, col3 = st.columns(3)

        with col1:
            st.download_button(
                "Download DOCX",
                data=st.session_state.report_docx,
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
                data=st.session_state.report_pdf,
                file_name="oncoresearch_report.pdf",
                mime="application/pdf",
                use_container_width=True,
            )

        with col3:
            st.download_button(
                "Download Excel",
                data=st.session_state.report_xlsx,
                file_name="oncoresearch_report.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True,
            )


st.divider()
st.caption(
    "OncoResearch Hub is a research support tool. "
    "Independent scientific, statistical and clinical review is required."
)
