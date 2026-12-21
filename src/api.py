"""FastAPI backend for the React + Bootstrap UI.

Exposes validation, report generation, manifest listing and deck download. The
pipeline itself is delegated to :mod:`src.report_service`, so the web UI and the
CLI share exactly the same ingestion, quality gate, LLM and deck logic.
"""

from __future__ import annotations

import asyncio
import json
import re
import shutil
import threading
import time
from datetime import date
from pathlib import Path
from queue import Empty
from typing import Any, cast

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles

from src import __version__, report_service
from src.metrics import metrics
from src.models import AppConfig
from src.progress import ProgressHub
from src.report_service import QualityGateError, ReportOptions
from src.settings_service import Settings, SettingsError

ROOT = Path(__file__).resolve().parents[1]
BASE_CONFIG = ROOT / "config.yaml"
WORKSPACE = ROOT / "output" / "web"
UPLOADS = WORKSPACE / "uploads"
REPORTS = WORKSPACE / "reports"
DIST = ROOT / "web" / "dist"
SAFE_ID = re.compile(r"^[A-Za-z0-9_-]+$")
_job_lock_guard = threading.Lock()
_job_locks: dict[str, asyncio.Lock] = {}
_jobs: dict[str, dict[str, Any]] = {}
progress_hub = ProgressHub()


def job_lock(key: str) -> asyncio.Lock:
    """Per-output lock: distinct reports can generate in parallel."""
    with _job_lock_guard:
        return _job_locks.setdefault(key, asyncio.Lock())


def set_job_status(run_id: str, status: str, **details: Any) -> None:
    with _job_lock_guard:
        _jobs[run_id] = {"run_id": run_id, "status": status, **details}
        if len(_jobs) > 500:  # bounded bookkeeping for long-running servers
            for stale in list(_jobs)[: len(_jobs) - 500]:
                _jobs.pop(stale, None)
        if len(_job_locks) > 500:
            for key, lock in list(_job_locks.items()):
                if not lock.locked():
                    _job_locks.pop(key, None)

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


@app.middleware("http")
async def count_requests(request: Request, call_next: Any) -> Any:
    metrics.record("api_requests")
    return await call_next(request)


def cleanup_workspace(max_reports: int = 50, ttl_seconds: int = 7 * 86400) -> int:
    """Keep the newest reports and remove old uploads. Returns removed count."""
    removed = 0
    reports = sorted(
        (path for path in REPORTS.iterdir() if path.is_dir()),
        key=lambda path: path.stat().st_mtime,
        reverse=True,
    )
    for stale in reports[max_reports:]:
        try:
            shutil.rmtree(stale)
            removed += 1
        except OSError:  # pragma: no cover - filesystem races / in-flight job
            continue
    now = time.time()
    for upload in UPLOADS.iterdir():
        try:
            if now - upload.stat().st_mtime > ttl_seconds or not upload.is_file():
                upload.unlink(missing_ok=True)
                removed += 1
        except OSError:  # pragma: no cover - filesystem races
            continue
    return removed


def _upload_suffix(filename: str | None) -> str:
    suffix = Path(filename or "").suffix.lower()
    if suffix not in {".xls", ".xlsx"}:
        raise HTTPException(status_code=400, detail="Only .xls/.xlsx workbooks are supported")
    return suffix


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
    config = AppConfig.from_yaml(
        BASE_CONFIG,
        overrides={
            "input": {"excel_path": str(upload_path)},
            "output": {"pptx_path": str(deck_path), "overwrite": True},
            "logging": {"file_path": None},
        },
    )
    # Honour LLM settings saved from the web UI. A fresh install (no settings
    # file) keeps the config.yaml defaults so offline runs stay deterministic.
    settings_path = Settings.default_location()
    if settings_path.is_file():
        Settings.load(settings_path).apply_to(config, deck_path)
    return config


def _run_id(value: str | None) -> str:
    """Client run ids become filesystem paths, so reject traversal early."""
    run_id = value or report_service.new_run_id()
    if not SAFE_ID.fullmatch(run_id):
        raise HTTPException(status_code=400, detail="Invalid run_id")
    return run_id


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


@app.get("/api/progress/{run_id}")
async def progress_stream(run_id: str) -> StreamingResponse:
    """Server-Sent Events stream of real pipeline progress for one run."""
    if not SAFE_ID.fullmatch(run_id):
        raise HTTPException(status_code=400, detail="Invalid run_id")

    async def events() -> Any:
        # Subscribe lazily so a client that disconnects before streaming starts
        # never leaks a subscriber.
        subscriber = progress_hub.subscribe(run_id)
        idle_since = time.monotonic()
        try:
            while time.monotonic() - idle_since < 300:  # no orphaned streams
                try:
                    event = subscriber.get_nowait()
                except Empty:
                    await asyncio.sleep(0.2)
                    continue
                idle_since = time.monotonic()
                yield "data: " + json.dumps(event, default=str) + "\n\n"
                fraction = event.get("fraction", 0)
                if isinstance(fraction, (int, float)) and fraction >= 1:
                    break
        finally:
            progress_hub.unsubscribe(run_id, subscriber)

    return StreamingResponse(
        events(),
        media_type="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


@app.get("/api/metrics")
async def get_metrics() -> dict[str, Any]:
    return metrics.snapshot()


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


def _settings_from_payload(payload: dict[str, Any] | None) -> Settings:
    """Validate a payload while preserving the masked/persisted API key."""
    current = Settings.load()
    if not payload:
        return current
    merged = dict(payload)
    if merged.get("apiKey") in (None, "", "********"):
        merged["apiKey"] = current.api_key
    try:
        return Settings.model_validate(merged)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.put("/api/settings")
async def save_settings(payload: dict[str, Any]) -> dict[str, Any]:
    settings = _settings_from_payload(payload)
    settings.save()
    return _settings_view(settings)


@app.post("/api/settings/models")
async def detect_models(payload: dict[str, Any] | None = None) -> dict[str, Any]:
    settings = _settings_from_payload(payload)
    try:
        models = await run_in_threadpool(settings.detect_models)
    except SettingsError as exc:
        raise HTTPException(status_code=502, detail=str(exc)) from exc
    return {"models": models}


@app.post("/api/settings/test")
async def test_connection(payload: dict[str, Any] | None = None) -> dict[str, Any]:
    settings = _settings_from_payload(payload)
    ok, message = await run_in_threadpool(settings.test_connection)
    return {"ok": ok, "message": message}


@app.post("/api/summarize")
async def summarize_selected(
    file: UploadFile = File(...),
    sprint: str | None = Form(None),
    start_date: str | None = Form(None),
    end_date: str | None = Form(None),
    as_of: str | None = Form(None),
    llm_enabled: str | None = Form(None),
    selected: str | None = Form(None),
    run_id: str | None = Form(None),
) -> dict[str, Any]:
    suffix = _upload_suffix(file.filename)
    options = _options(sprint, start_date, end_date, as_of, llm_enabled)
    report_id = _run_id(run_id)
    upload = UPLOADS / f"{report_id}{suffix}"
    upload.write_bytes(await file.read())
    config = _config_for(upload, WORKSPACE / "uploads" / f"{report_id}.pptx")
    developers = [name.strip() for name in (selected or "").split(",") if name.strip()]
    try:
        return await run_in_threadpool(
            report_service.summarize, config, options, developers or None,
            progress_hub.listener(report_id), report_id,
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
    run_id: str | None = Form(None),
) -> dict[str, Any]:
    suffix = _upload_suffix(file.filename)
    options = _options(sprint, start_date, end_date, as_of, llm_enabled)
    report_id = _run_id(run_id)
    upload = UPLOADS / f"{report_id}{suffix}"
    upload.write_bytes(await file.read())
    config = _config_for(upload, WORKSPACE / "uploads" / f"{report_id}.pptx")
    try:
        return await run_in_threadpool(
            report_service.validate, config, options, progress_hub.listener(report_id), report_id
        )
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
    run_id: str | None = Form(None),
) -> Any:
    suffix = _upload_suffix(file.filename)
    options = _options(sprint, start_date, end_date, as_of, llm_enabled)
    report_id = _run_id(run_id)
    upload = UPLOADS / f"{report_id}{suffix}"
    upload.write_bytes(await file.read())
    output = REPORTS / report_id / "sprint_report.pptx"
    config = _config_for(upload, output)
    ignore_gate = _parse_bool(ignore_quality_gate) or False
    set_job_status(report_id, "queued", output=str(output))
    try:
        async with job_lock(str(output)):
            set_job_status(report_id, "running", output=str(output))
            if not ignore_gate:
                preview = await run_in_threadpool(report_service.validate, config, options)
                if preview["status"] == "failed":
                    set_job_status(report_id, "failed", reason="quality gate")
                    return JSONResponse(
                        status_code=422,
                        content={**preview, "detail": "Data-quality gate failed"},
                    )
            payload = await run_in_threadpool(
                report_service.generate, config, options, ignore_gate,
                progress_hub.listener(report_id), report_id,
            )
    except QualityGateError as exc:
        set_job_status(report_id, "failed", reason=str(exc))
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except report_service.NoTasksError as exc:
        set_job_status(report_id, "failed", reason=str(exc))
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except (ValueError, OSError) as exc:
        set_job_status(report_id, "failed", reason=str(exc))
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:  # keep job state consistent on any failure
        set_job_status(report_id, "failed", reason=str(exc))
        raise

    manifest = {
        **payload,
        "report_id": report_id,
        "download_url": f"/api/reports/{report_id}/download",
    }
    (REPORTS / report_id / "manifest.json").write_text(
        json.dumps(manifest, indent=2, default=str), encoding="utf-8"
    )
    set_job_status(report_id, "complete", output=str(output))
    upload.unlink(missing_ok=True)  # no reason to retain source workbooks
    cleanup_workspace()
    return manifest


@app.get("/api/reports")
async def list_reports() -> list[dict[str, Any]]:
    cleanup_workspace()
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


@app.get("/api/jobs/{run_id}")
async def job_status(run_id: str) -> dict[str, Any]:
    with _job_lock_guard:
        status = _jobs.get(run_id)
    if status is None:
        raise HTTPException(status_code=404, detail="Job not found")
    return status


@app.get("/api/reports/{report_id}/tasks")
async def report_tasks(report_id: str) -> list[dict[str, Any]]:
    directory = _safe_report_dir(report_id)
    manifest = directory / "manifest.json"
    if not manifest.is_file():
        raise HTTPException(status_code=404, detail="Manifest not found")
    data = cast(dict[str, Any], json.loads(manifest.read_text(encoding="utf-8")))
    tasks = data.get("tasks", [])
    return cast(list[dict[str, Any]], tasks)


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
