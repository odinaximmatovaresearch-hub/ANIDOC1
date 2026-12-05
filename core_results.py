from __future__ import annotations

import hashlib
import json
import platform
import uuid
from dataclasses import dataclass, field
from datetime import datetime, timezone
from typing import Any, Iterable

import numpy as np
import scipy


def canonical_checksum(payload: Any) -> str:
    text = json.dumps(
        payload,
        sort_keys=True,
        separators=(",", ":"),
        ensure_ascii=False,
        default=str,
    )
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


@dataclass
class QualityCheck:
    name: str
    status: str
    detail: str

    def to_dict(self) -> dict[str, str]:
        return {"name": self.name, "status": self.status, "detail": self.detail}


@dataclass
class ScientificResult:
    module: str
    method: str
    algorithm_version: str
    parameters: dict[str, Any]
    input_summary: dict[str, Any]
    input_checksum: str
    result: dict[str, Any]
    uncertainty: dict[str, Any] = field(default_factory=dict)
    quality_checks: list[QualityCheck] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    limitations: list[str] = field(default_factory=list)
    references: list[str] = field(default_factory=list)
    status: str = "ok"
    analysis_id: str = field(default_factory=lambda: str(uuid.uuid4()))
    timestamp_utc: str = field(
        default_factory=lambda: datetime.now(timezone.utc).isoformat()
    )
    software_version: str = "1.0.0"
    environment: dict[str, str] = field(default_factory=dict)

    def finalize(self) -> "ScientificResult":
        if not self.environment:
            self.environment = {
                "python": platform.python_version(),
                "numpy": np.__version__,
                "scipy": scipy.__version__,
                "platform": platform.platform(),
            }
        return self

    def to_dict(self) -> dict[str, Any]:
        return {
            "analysis_id": self.analysis_id,
            "module": self.module,
            "method": self.method,
            "algorithm_version": self.algorithm_version,
            "parameters": self.parameters,
            "input_summary": self.input_summary,
            "input_checksum": self.input_checksum,
            "result": self.result,
            "uncertainty": self.uncertainty,
            "quality_checks": [q.to_dict() for q in self.quality_checks],
            "warnings": list(self.warnings),
            "limitations": list(self.limitations),
            "references": list(self.references),
            "timestamp_utc": self.timestamp_utc,
            "software_version": self.software_version,
            "environment": self.environment,
            "status": self.status,
        }

    def to_json(self) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=2)