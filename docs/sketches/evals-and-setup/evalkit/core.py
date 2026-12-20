"""Eval harness core: result models, the Eval protocol, a results store and a
regression check. NOT part of the demo; written for the evals-first doc.

Standard library + pydantic only (pydantic is already a demo dependency)."""

from __future__ import annotations

import hashlib
import json
import platform
import time
from collections.abc import Callable
from datetime import datetime, timezone
from importlib.metadata import PackageNotFoundError, version
from pathlib import Path
from typing import Any, Protocol

from pydantic import BaseModel, Field

# ---------------------------------------------------------------- result models


class CaseResult(BaseModel):
    """One golden case: what went in, what we wanted, what we got."""
    case_id: str
    input: str
    expected: Any = None
    got: Any = None
    passed: bool
    detail: dict[str, Any] = Field(default_factory=dict)


class SliceReport(BaseModel):
    """Everything one eval produced for one slice of the build."""
    slice: str                      # "s4_search"
    eval_name: str                  # "retrieval_hybrid"
    metrics: dict[str, float]       # {"hit@1": 0.92, ...}
    higher_is_better: dict[str, bool] = Field(default_factory=dict)
    cases: list[CaseResult] = Field(default_factory=list)
    duration_s: float = 0.0
    skipped: str | None = None      # reason, when the eval could not run (e.g. needs a model key)


class RunManifest(BaseModel):
    """What was tested, so two runs can be compared honestly."""
    run_id: str
    started_at: str
    code_hash: str                  # sha256 over xlrag/*.py + golden/*
    golden_hash: str
    workbook_sha256: dict[str, str]
    packages: dict[str, str]
    python: str
    settings: dict[str, Any]


# ---------------------------------------------------------------- the protocol


class Eval(Protocol):
    """Anything with a slice, a name and a run() that returns a SliceReport."""
    slice: str
    name: str
    needs_model: bool

    def run(self) -> SliceReport: ...


class FunctionEval:
    """Adapter: turn a plain function into an Eval. Times it and fills in slice/name."""

    def __init__(self, slice: str, name: str, fn: Callable[[], SliceReport], needs_model: bool = False) -> None:
        self.slice, self.name, self.fn, self.needs_model = slice, name, fn, needs_model

    def run(self) -> SliceReport:
        t0 = time.perf_counter()
        report = self.fn()
        return report.model_copy(update={"slice": self.slice, "eval_name": self.name,
                                         "duration_s": round(time.perf_counter() - t0, 3)})


# ---------------------------------------------------------------- manifest helpers


def sha256_files(paths: list[Path]) -> str:
    h = hashlib.sha256()
    for p in sorted(paths):
        h.update(p.as_posix().encode())
        h.update(p.read_bytes())
    return h.hexdigest()[:16]


PACKAGES = ["duckdb", "bm25s", "openpyxl", "pandas", "numpy", "sqlglot", "fastapi", "pydantic", "httpx2"]


def build_manifest(root: Path, workbooks: list[Path], settings: dict[str, Any]) -> RunManifest:
    def ver(p: str) -> str:
        try:
            return version(p)
        except PackageNotFoundError:
            return "not installed"
    now = datetime.now(timezone.utc)
    code = sha256_files(list((root / "xlrag").glob("*.py")) + list((root / "golden").glob("*")))
    return RunManifest(
        run_id=now.strftime("%Y%m%dT%H%M%SZ") + "-" + code[:6],
        started_at=now.isoformat(timespec="seconds"),
        code_hash=code,
        golden_hash=sha256_files(list((root / "golden").glob("*"))),
        workbook_sha256={str(w.relative_to(root)): sha256_files([w]) for w in workbooks},
        packages={p: ver(p) for p in PACKAGES},
        python=platform.python_version(),
        settings=settings,
    )


# ---------------------------------------------------------------- results store


class ResultStore:
    """eval_results/
         runs/<run_id>/manifest.json
         runs/<run_id>/<slice>__<eval>.json     full report, every case
         history.jsonl                          one line per (run, eval): metrics only
         baseline.json                          metrics you promised not to fall below
    """

    def __init__(self, root: Path) -> None:
        self.root = root
        (root / "runs").mkdir(parents=True, exist_ok=True)

    def save(self, manifest: RunManifest, reports: list[SliceReport]) -> Path:
        run_dir = self.root / "runs" / manifest.run_id
        run_dir.mkdir(parents=True, exist_ok=True)
        (run_dir / "manifest.json").write_text(manifest.model_dump_json(indent=2))
        with open(self.root / "history.jsonl", "a") as hist:
            for r in reports:
                (run_dir / f"{r.slice}__{r.eval_name}.json").write_text(r.model_dump_json(indent=2))
                hist.write(json.dumps({"run_id": manifest.run_id, "code_hash": manifest.code_hash,
                                       "slice": r.slice, "eval": r.eval_name, "metrics": r.metrics,
                                       "skipped": r.skipped}) + "\n")
        return run_dir

    def load_baseline(self) -> dict[str, dict[str, float]]:
        p = self.root / "baseline.json"
        return json.loads(p.read_text()) if p.exists() else {}

    def set_baseline(self, reports: list[SliceReport]) -> None:
        data = {f"{r.slice}/{r.eval_name}": r.metrics for r in reports if not r.skipped}
        (self.root / "baseline.json").write_text(json.dumps(data, indent=2))


# ---------------------------------------------------------------- regression check


class Regression(BaseModel):
    key: str
    metric: str
    baseline: float
    current: float


def find_regressions(reports: list[SliceReport], baseline: dict[str, dict[str, float]],
                     tolerance: float = 0.0) -> list[Regression]:
    """A metric regresses when it moves the wrong way by more than `tolerance`."""
    out = []
    for r in reports:
        key = f"{r.slice}/{r.eval_name}"
        for metric, base in baseline.get(key, {}).items():
            if metric not in r.metrics:
                continue
            cur = r.metrics[metric]
            better_high = r.higher_is_better.get(metric, True)
            worse = (base - cur) if better_high else (cur - base)
            if worse > tolerance:
                out.append(Regression(key=key, metric=metric, baseline=base, current=cur))
    return out
