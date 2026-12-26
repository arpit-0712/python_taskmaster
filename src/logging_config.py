"""Structured logging setup (SLF4J/Logback equivalent).

JSON formatter for machine consumption, console formatter for humans, rotating
file handler, and a ``run_id`` context variable injected into every record so
all lines from one report run can be correlated.
"""

from __future__ import annotations

import json
import logging
import sys
from contextvars import ContextVar, Token
from datetime import UTC, datetime
from logging.handlers import RotatingFileHandler
from pathlib import Path
from typing import Any, ClassVar

from src.models import LoggingConfig

_run_id: ContextVar[str] = ContextVar("sprint_run_id", default="no-run")


def set_run_id(value: str) -> Token[str]:
    """Bind a correlation ID to the current context."""
    return _run_id.set(value)


def reset_run_id(token: Token[str]) -> None:
    _run_id.reset(token)


class ContextFilter(logging.Filter):
    """Attach the active run ID to each log record."""

    def filter(self, record: logging.LogRecord) -> bool:
        record.run_id = _run_id.get()
        return True


class JsonFormatter(logging.Formatter):
    """Emit one JSON object per log record."""

    RESERVED: ClassVar[set[str]] = {
        "name", "msg", "args", "levelname", "levelno", "pathname", "filename",
        "module", "exc_info", "exc_text", "stack_info", "lineno", "funcName",
        "created", "msecs", "relativeCreated", "thread", "threadName",
        "processName", "process", "taskName",
    }

    def format(self, record: logging.LogRecord) -> str:
        payload: dict[str, Any] = {
            "timestamp": datetime.fromtimestamp(
                record.created, tz=UTC
            ).isoformat(timespec="milliseconds"),
            "level": record.levelname,
            "logger": record.name,
            "run_id": getattr(record, "run_id", _run_id.get()),
            "message": record.getMessage(),
        }
        if record.exc_info:
            payload["exception"] = self.formatException(record.exc_info)
        for key, value in record.__dict__.items():
            if key not in self.RESERVED and not key.startswith("_"):
                payload[key] = value
        return json.dumps(payload, ensure_ascii=False, default=str)


def _build_formatter(cfg: LoggingConfig) -> logging.Formatter:
    if cfg.format == "json":
        return JsonFormatter()
    return logging.Formatter(
        fmt="%(asctime)s | %(levelname)-8s | %(run_id)s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )


def setup_logging(cfg: LoggingConfig) -> logging.Logger:
    """Configure root logger with console (stderr) + optional rotating file."""
    root = logging.getLogger()
    root.setLevel(getattr(logging, cfg.level, logging.INFO))
    # Only replace handlers installed by this app; never close foreign handlers
    # (pytest caplog, notebook/embedding loggers). Root-level filter attaches
    # run_id to every record regardless of handler origin.
    for handler in list(root.handlers):
        if getattr(handler, "_sprint_managed", False):
            root.removeHandler(handler)
            handler.close()
    if not any(isinstance(f, ContextFilter) for f in root.filters):
        root.addFilter(ContextFilter())

    formatter = _build_formatter(cfg)

    console = logging.StreamHandler(stream=sys.stderr)
    console._sprint_managed = True  # type: ignore[attr-defined]
    console.setFormatter(formatter)
    console.setLevel(root.level)
    root.addHandler(console)

    if cfg.file_path is not None:
        path: Path = cfg.file_path
        path.parent.mkdir(parents=True, exist_ok=True)
        file_handler = RotatingFileHandler(
            filename=str(path),
            maxBytes=cfg.max_bytes,
            backupCount=cfg.backup_count,
            encoding="utf-8",
        )
        file_handler._sprint_managed = True  # type: ignore[attr-defined]
        file_handler.setFormatter(formatter)
        file_handler.setLevel(root.level)
        root.addHandler(file_handler)

    root.info("Logging initialized", extra={"level": cfg.level, "format": cfg.format})
    return root
