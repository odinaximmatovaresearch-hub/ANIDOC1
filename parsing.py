"""Parsing of pasted numeric data. Non-numeric tokens are never silently dropped."""
from __future__ import annotations

import re

from core.exceptions import ValidationError

_MISSING = {"", "na", "n/a", "nan", "null", "none", "-"}


def parse_numbers(text: str, label: str = "data") -> list[float | None]:
    """Split on whitespace, commas or semicolons. Missing tokens (NA, nan, -, empty) -> None (so the statistics module can
    count them); any other non-numeric token raises ValidationError naming the offending token."""
    out: list[float | None] = []
    for tok in re.split(r"[,\s;]+", (text or "").strip()):
        if tok.lower() in _MISSING:
            if tok != "":
                out.append(None)
            continue
        try:
            out.append(float(tok))
        except ValueError as exc:
            raise ValidationError(f"'{label}' contains the non-numeric value '{tok}'.") from exc
    return out
