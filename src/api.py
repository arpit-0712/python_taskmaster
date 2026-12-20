"""FastAPI backend for the React + Bootstrap UI.

Exposes validation, report generation, manifest listing and deck download. The
pipeline itself is delegated to :mod:`src.report_service`, so the web UI and the
CLI share exactly the same ingestion, quality gate, LLM and deck logic.
"""

from __future__ import annotations

import asyncio
import json
import re
from datetime import date
from pathlib import Path
from typing import Any, cast

from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from src import __version__, report_service
from src.models import AppConfig
from src.report_service import QualityGateError, ReportOptions
from src.settings_service import Settings, SettingsError

ROOT = Path(__file__).resolve().parents[1]
BASE_CONFIG = ROOT / "config.yaml"
WORKSPACE = ROOT / "output" / "web"
UPLOADS = WORKSPACE / "uploads"
REPORTS = WORKSPACE / "reports"
DIST = ROOT / "web" / "dist"
SAFE_ID = re.compile(r"^[A-Za-z0-9_-]+$")
_GENERATION_LOCK = asyncio.Lock()

for directory in (UPLOADS, REPORTS):
    directory.mkdir(parents=True, exist_ok=True)

app = FastAPI(title="Sprint Report API", version=__version__)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)


def _parse_date(value: str | None, field: str) -> date | None:
    if not value:
        return None
    try:
        return date.fromisoformat(value)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=f"{field} must be YYYY-MM-DD") from exc


def _parse_bool(value: str | None) -> bool | None:
    if value is None:
        return None
    return value.strip().lower() in {"1", "true", "yes", "on"}


def _options(
    sprint: str | None,
    start_date: str | None,
    end_date: str | None,
    as_of: str | None,
    llm_enabled: str | None,
) -> ReportOptions:
    return ReportOptions(
        sprint=sprint or None,
        start_date=_parse_date(start_date, "start_date"),
        end_date=_parse_date(end_date, "end_date"),
        as_of=_parse_date(as_of, "as_of"),
        llm_enabled=_parse_bool(llm_enabled),
    )


def _config_for(upload_path: Path, deck_path: Path) -> AppConfig:
    deck_path.parent.mkdir(parents=True, exist_ok=True)
    return AppConfig.from_yaml(
        BASE_CONFIG,
        overrides={
            "input": {"excel_path": str(upload_path)},
            "output": {"pptx_path": str(deck_path), "overwrite": True},
            "logging": {"file_path": None},
        },
    )


def _safe_report_dir(report_id: str) -> Path:
    if not SAFE_ID.fullmatch(report_id):
        raise HTTPException(status_code=400, detail="Invalid report id")
    path = REPORTS / report_id
    if not path.is_dir():
        raise HTTPException(status_code=404, detail="Report not found")
    return path


@app.get("/api/health")
async def health() -> dict[str, Any]:
    return {
        "status": "ok",
        "version": __version__,
        "reports": len(list(REPORTS.glob("*/manifest.json"))),
    }


@app.get("/api/config")
async def config() -> dict[str, Any]:
    return report_service.describe_config(AppConfig.from_yaml(BASE_CONFIG))


def _settings_view(settings: Settings) -> dict[str, Any]:
    view = settings.model_dump_json_compatible()
    view["apiKey"] = "********" if settings.api_key or settings.resolved_api_key() else ""
    view["apiKeyConfigured"] = bool(settings.resolved_api_key())
    return view


@app.get("/api/settings")
async def get_settings() -> dict[str, Any]:
    return _settings_view(Settings.load())


@app.put("/api/settings")
async def save_settings(payload: dict[str, Any]) -> dict[str, Any]:
    current = Settings.load()
    if payload.get("apiKey") in (None, "", "********"):
        payload = {**payload, "apiKey": current.api_key}
    try:
        settings = Settings.model_validate(payload)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    settings.save()
    return _settings_view(settings)


@app.post("/api/settings/models")
async def detect_models(payload: dict[str, Any] | None = None) -> dict[str, Any]:
    try:
        settings = Settings.model_validate(payload) if payload else Settings.load()
        models = await run_in_threadpool(settings.detect_models)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except SettingsError as exc:
        raise HTTPException(status_code=502, detail=str(exc)) from exc
    return {"models": models}


@app.post("/api/summarize")
async def summarize_selected(
    file: UploadFile = File(...),
    sprint: str | None = Form(None),
    start_date: str | None = Form(None),
    end_date: str | None = Form(None),
    as_of: str | None = Form(None),
    llm_enabled: str | None = Form(None),
    selected: str | None = Form(None),
) -> dict[str, Any]:
    if not (file.filename or "").lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Only .xlsx workbooks are supported")
    options = _options(sprint, start_date, end_date, as_of, llm_enabled)
    report_id = report_service.new_run_id()
    upload = UPLOADS / f"{report_id}.xlsx"
    upload.write_bytes(await file.read())
    config = _config_for(upload, WORKSPACE / "uploads" / f"{report_id}.pptx")
    developers = [name.strip() for name in (selected or "").split(",") if name.strip()]
    try:
        return await run_in_threadpool(
            report_service.summarize, config, options, developers or None
        )
    except (ValueError, OSError) as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/reports/validate")
async def validate_report(
    file: UploadFile = File(...),
    sprint: str | None = Form(None),
    start_date: str | None = Form(None),
    end_date: str | None = Form(None),
    as_of: str | None = Form(None),
    llm_enabled: str | None = Form(None),
) -> dict[str, Any]:
    if not (file.filename or "").lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Only .xlsx workbooks are supported")
    options = _options(sprint, start_date, end_date, as_of, llm_enabled)
    report_id = report_service.new_run_id()
    upload = UPLOADS / f"{report_id}.xlsx"
    upload.write_bytes(await file.read())
    config = _config_for(upload, WORKSPACE / "uploads" / f"{report_id}.pptx")
    try:
        return await run_in_threadpool(report_service.validate, config, options)
    except (ValueError, OSError) as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/reports")
async def generate_report(
    file: UploadFile = File(...),
    sprint: str | None = Form(None),
    start_date: str | None = Form(None),
    end_date: str | None = Form(None),
    as_of: str | None = Form(None),
    llm_enabled: str | None = Form(None),
    ignore_quality_gate: str | None = Form(None),
) -> Any:
    if not (file.filename or "").lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="Only .xlsx workbooks are supported")
    options = _options(sprint, start_date, end_date, as_of, llm_enabled)
    report_id = report_service.new_run_id()
    upload = UPLOADS / f"{report_id}.xlsx"
    upload.write_bytes(await file.read())
    output = REPORTS / report_id / "sprint_report.pptx"
    config = _config_for(upload, output)
    ignore_gate = _parse_bool(ignore_quality_gate) or False

    try:
        async with _GENERATION_LOCK:
            if not ignore_gate:
                preview = await run_in_threadpool(report_service.validate, config, options)
                if preview["status"] == "failed":
                    return JSONResponse(
                        status_code=422,
                        content={**preview, "detail": "Data-quality gate failed"},
                    )
            payload = await run_in_threadpool(
                report_service.generate, config, options, ignore_gate
            )
    except QualityGateError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except report_service.NoTasksError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except (ValueError, OSError) as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

    manifest = {
        **payload,
        "report_id": report_id,
        "download_url": f"/api/reports/{report_id}/download",
    }
    (REPORTS / report_id / "manifest.json").write_text(
        json.dumps(manifest, indent=2, default=str), encoding="utf-8"
    )
    return manifest


@app.get("/api/reports")
async def list_reports() -> list[dict[str, Any]]:
    summaries: list[dict[str, Any]] = []
    for manifest_path in REPORTS.glob("*/manifest.json"):
        try:
            data = json.loads(manifest_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        summaries.append(
            {
                "report_id": data.get("report_id", manifest_path.parent.name),
                "sprint": data.get("sprint"),
                "generated_at": data.get("generated_at"),
                "tasks": data.get("totals", {}).get("tasks"),
                "download_url": data.get("download_url"),
            }
        )
    return sorted(summaries, key=lambda item: str(item.get("generated_at") or ""), reverse=True)


@app.get("/api/reports/{report_id}")
async def get_report(report_id: str) -> dict[str, Any]:
    directory = _safe_report_dir(report_id)
    manifest = directory / "manifest.json"
    if not manifest.is_file():
        raise HTTPException(status_code=404, detail="Manifest not found")
    return cast(dict[str, Any], json.loads(manifest.read_text(encoding="utf-8")))


@app.get("/api/reports/{report_id}/download")
async def download_report(report_id: str) -> FileResponse:
    directory = _safe_report_dir(report_id)
    deck = directory / "sprint_report.pptx"
    if not deck.is_file():
        raise HTTPException(status_code=404, detail="Deck not found")
    return FileResponse(
        path=str(deck),
        filename="sprint_report.pptx",
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )


# Mount the built SPA last so /api routes always take precedence.
if DIST.is_dir():
    app.mount("/", StaticFiles(directory=str(DIST), html=True), name="spa")
else:
    @app.get("/")
    async def index() -> dict[str, str]:
        return {
            "message": "React UI not built yet. Run 'python run.py' or 'npm install && npm run build' in web/.",
            "docs": "/docs",
        }
