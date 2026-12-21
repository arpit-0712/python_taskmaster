"""Cross-platform launcher for the Sprint Report web UI and API.

Runs on Windows, Linux and macOS through Python alone. ``run.sh``, ``run.ps1``
and ``run.bat`` are thin wrappers around this file for each native terminal.
"""

from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
import threading
import webbrowser
from pathlib import Path

ROOT = Path(__file__).resolve().parent
WEB_DIR = ROOT / "web"
DIST_DIR = WEB_DIR / "dist"


def _ui_sources_newer() -> bool:
    """True when any SPA source is newer than the built bundle."""
    index = DIST_DIR / "index.html"
    if not index.is_file():
        return True
    built_at = index.stat().st_mtime
    candidates = [WEB_DIR / "package.json", WEB_DIR / "vite.config.js", WEB_DIR / "index.html"]
    candidates.extend(path for path in (WEB_DIR / "src").rglob("*") if path.is_file())
    return any(path.is_file() and path.stat().st_mtime > built_at for path in candidates)


def build_ui(force: bool = False) -> bool:
    """Build the React SPA if missing or stale. Returns True when a build is available."""
    if (DIST_DIR / "index.html").is_file() and not force and not _ui_sources_newer():
        return True
    npm = shutil.which("npm")
    if npm is None:
        print("[warn] npm not found - starting API only. Install Node.js to build the UI.")
        return False
    if not (WEB_DIR / "node_modules").is_dir():
        print("[info] Installing UI dependencies (npm install) ...")
        subprocess.run([npm, "install"], cwd=str(WEB_DIR), check=True)
    print("[info] Building React UI (npm run build) ...")
    subprocess.run([npm, "run", "build"], cwd=str(WEB_DIR), check=True)
    return (DIST_DIR / "index.html").is_file()


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Launch Sprint Report Studio")
    parser.add_argument("--host", default="127.0.0.1", help="Bind address (default 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8000, help="Port (default 8000)")
    parser.add_argument("--rebuild-ui", action="store_true", help="Force npm run build")
    parser.add_argument(
        "--api-only", action="store_true",
        help="Skip the UI build/rebuild (serves an existing web/dist if present)",
    )
    parser.add_argument("--no-browser", action="store_true", help="Do not open a browser tab")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    if str(ROOT) not in sys.path:
        sys.path.insert(0, str(ROOT))

    ui_ready = False if args.api_only else build_ui(args.rebuild_ui)
    url = f"http://{'localhost' if args.host == '127.0.0.1' else args.host}:{args.port}"

    print("\n" + "=" * 58)
    print("  Sprint Report Studio")
    print("=" * 58)
    if ui_ready:
        print(f"  UI:       {url}")
    elif args.api_only and (DIST_DIR / "index.html").is_file():
        print(f"  UI:       {url} (existing build; --api-only skipped rebuild)")
    else:
        print("  UI:       not built (API + docs only)")
        print("            run 'npm install && npm run build' in web/")
    print(f"  API docs: {url}/docs")
    print(f"  Health:   {url}/api/health")
    print("  Stop:     Ctrl+C")
    print("=" * 58 + "\n")

    if ui_ready and not args.no_browser:
        threading.Timer(1.0, webbrowser.open, args=[url]).start()

    try:
        import uvicorn

        from src.api import app
    except ImportError as exc:
        print(f"[error] Missing dependency: {exc}\nInstall with: pip install -r requirements.txt")
        return 2

    uvicorn.run(app, host=args.host, port=args.port, log_level="info")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
