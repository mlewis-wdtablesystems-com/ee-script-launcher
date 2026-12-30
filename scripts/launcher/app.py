"""
Local script launcher.

Run with:  powershell -ExecutionPolicy Bypass -File run.ps1
Then open http://127.0.0.1:8765 in your browser.

Add new scripts in registry.py.
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
from dataclasses import asdict
from pathlib import Path

from fastapi import FastAPI, HTTPException, Request
from starlette.datastructures import UploadFile
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel

import paths
import production_checked_db
import registry

paths.load_arena_env()

HERE = paths.resource_dir()
templates = Jinja2Templates(directory=str(HERE / "templates"))

app = FastAPI(title=paths.product_name(), docs_url="/api/docs", redoc_url=None)
app.mount("/static", StaticFiles(directory=str(HERE / "static")), name="static")


def _serializable_functions() -> list[dict]:
    out: list[dict] = []
    for fn in registry.FUNCTIONS:
        if getattr(fn, "hidden", False):
            continue
        if paths.lite() and fn.id not in registry.LITE_VISIBLE_IDS:
            continue
        out.append(
            {
                "id": fn.id,
                "title": fn.title,
                "description": fn.description,
                "background": fn.background,
                "group": fn.group,
                "icon": fn.icon,
                "has_file_field": fn.has_file_field,
                "has_loadable_select": fn.has_loadable_select,
                "has_discovery": fn.discovery is not None,
                "fields": [asdict(f) for f in fn.fields],
                "proceed_after_fail": (
                    asdict(fn.proceed_after_fail) if fn.proceed_after_fail else None
                ),
                "duplicate_upload_prompt": fn.duplicate_upload_prompt,
                "zip_overwrite_prompt": fn.zip_overwrite_prompt,
                "confirm_upload_prompt": fn.confirm_upload_prompt,
                "missing_schematic_prompt": fn.missing_schematic_prompt,
                "missing_bom_csv_prompt": fn.missing_bom_csv_prompt,
                "missing_draft_files_prompt": fn.missing_draft_files_prompt,
                "report_view_actions": fn.report_view_actions,
                "production_release_record": fn.production_release_record,
                "discovery_prefill": fn.discovery_prefill,
                "checkboxes_on_subrow": fn.checkboxes_on_subrow,
                "stack_text_select_fields": registry.stack_text_select_fields(fn),
                "run_actions": [
                    {"id": a.id, "label": a.label} for a in fn.run_actions
                ],
            }
        )
    return out


_GROUP_ORDER = ("Altium", "Arena PLM", "Rarely Used", "Altium MCP")
_GROUP_DISPLAY = {
    "Altium": "Altium Scripts",
    "Arena PLM": "Arena Scripts",
    "Rarely Used": "Rarely Used Scripts",
    "Altium MCP": "Altium MCP Scripts",
}


def _grouped_functions() -> list[tuple[str, list[dict]]]:
    grouped: dict[str, list[dict]] = {}
    for fn in _serializable_functions():
        grouped.setdefault(fn["group"], []).append(fn)
    ordered: list[tuple[str, list[dict]]] = []
    for key in _GROUP_ORDER:
        if key in grouped:
            fns = registry.sort_launcher_group(key, grouped.pop(key))
            ordered.append((_GROUP_DISPLAY.get(key, key), fns))
    for key, fns in grouped.items():
        ordered.append((_GROUP_DISPLAY.get(key, key), registry.sort_launcher_group(key, fns)))
    return ordered


def _arena_status() -> dict:
    # Workspace is set by the topbar dropdown, so we only check credentials here.
    return {
        "ARENA_EMAIL": bool(os.environ.get("ARENA_EMAIL")),
        "ARENA_PASSWORD": bool(os.environ.get("ARENA_PASSWORD")),
    }


def _workspaces() -> list[dict]:
    return [
        {"id": w.id, "label": w.label, "workspace_id": w.workspace_id}
        for w in registry.WORKSPACES
    ]


def _resolve_workspace_id(workspace_key: str | None) -> str | None:
    """Map a workspace selector id to its numeric workspace_id."""
    if not workspace_key:
        return None
    for w in registry.WORKSPACES:
        if w.id == workspace_key:
            return w.workspace_id
    return None


@app.get("/", response_class=HTMLResponse)
async def index(request: Request) -> HTMLResponse:
    return templates.TemplateResponse(
        request,
        "index.html",
        {
            "product_name": paths.product_name(),
            "groups": _grouped_functions(),
            "arena_status": _arena_status(),
            "workspaces": _workspaces(),
            "default_workspace": registry.DEFAULT_WORKSPACE_ID,
        },
    )


class RunRequest(BaseModel):
    inputs: dict[str, str] = {}
    workspace: str | None = None


class ProductionReleaseCheckedRequest(BaseModel):
    workspace: str | None = None
    part_number: str
    revision: str
    bypassed: bool = False


def _workspace_key(workspace_key: str | None) -> str | None:
    key = (workspace_key or "").strip() or registry.DEFAULT_WORKSPACE_ID
    if _resolve_workspace_id(key) is None:
        return None
    return key


def _clean_checked_token(value: str, limit: int) -> str:
    text = " ".join((value or "").split())
    if not text or len(text) > limit:
        return ""
    return text


@app.get("/api/production-release-checked")
def get_production_release_checked(workspace: str | None = None) -> JSONResponse:
    key = _workspace_key(workspace)
    if key is None:
        return JSONResponse(
            status_code=400,
            content={"ok": False, "error": "Unknown workspace."},
        )
    return JSONResponse(
        content={
            "ok": True,
            "entries": production_checked_db.list_recent(key),
        }
    )


@app.post("/api/production-release-checked")
def add_production_release_checked(body: ProductionReleaseCheckedRequest) -> JSONResponse:
    key = _workspace_key(body.workspace)
    if key is None:
        return JSONResponse(
            status_code=400,
            content={"ok": False, "error": "Unknown workspace."},
        )
    part_number = _clean_checked_token(body.part_number, 64)
    revision = _clean_checked_token(body.revision, 32)
    if not part_number or not revision:
        return JSONResponse(
            status_code=400,
            content={"ok": False, "error": "Part number and revision are required."},
        )
    entries = production_checked_db.upsert(
        key,
        part_number,
        revision,
        body.bypassed,
    )
    return JSONResponse(
        content={
            "ok": True,
            "entries": entries,
        }
    )


def _missing_required(spec: registry.FunctionSpec, values: dict[str, str]) -> list[str]:
    missing: list[str] = []
    for field in spec.fields:
        if field.required and not (values.get(field.name) or "").strip():
            missing.append(field.label)
    return missing


def _execute(
    spec: registry.FunctionSpec,
    values: dict[str, str],
    workspace_key: str | None,
    cleanup_paths: list[Path] | None = None,
) -> JSONResponse:
    """Validate, build the command, and either run or background it."""
    missing = _missing_required(spec, values)
    if missing:
        _cleanup(cleanup_paths)
        return JSONResponse(
            status_code=400,
            content={
                "ok": False,
                "error": "Missing required input(s): " + ", ".join(missing),
            },
        )

    try:
        argv = spec.build_command(values)
    except KeyError as e:
        _cleanup(cleanup_paths)
        return JSONResponse(
            status_code=400,
            content={"ok": False, "error": f"Missing input: {e.args[0]}"},
        )

    cwd = str(spec.cwd) if spec.cwd else None
    display_cmd = " ".join(_quote_for_display(a) for a in argv)

    env = dict(os.environ)
    workspace_id = _resolve_workspace_id(workspace_key)
    if workspace_id:
        env["ARENA_WORKSPACE_ID"] = workspace_id

    if spec.background:
        try:
            creationflags = 0
            if hasattr(subprocess, "DETACHED_PROCESS"):
                creationflags |= subprocess.DETACHED_PROCESS
            if hasattr(subprocess, "CREATE_NEW_PROCESS_GROUP"):
                creationflags |= subprocess.CREATE_NEW_PROCESS_GROUP
            subprocess.Popen(
                argv,
                cwd=cwd,
                env=env,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                stdin=subprocess.DEVNULL,
                close_fds=True,
                creationflags=creationflags,
            )
        except Exception as e:
            _cleanup(cleanup_paths)
            return JSONResponse(
                status_code=500,
                content={"ok": False, "error": str(e), "command": display_cmd},
            )
        # Background processes own their tempfile lifetime; we cannot safely delete
        # the file out from under them, so leave it for the OS temp sweep.
        return JSONResponse(
            content={
                "ok": True,
                "background": True,
                "command": display_cmd,
                "stdout": "Launched in background.",
                "stderr": "",
                "exit_code": None,
            }
        )

    try:
        result = subprocess.run(
            argv,
            cwd=cwd,
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=300,
        )
    except subprocess.TimeoutExpired:
        _cleanup(cleanup_paths)
        return JSONResponse(
            status_code=504,
            content={
                "ok": False,
                "error": "Timed out after 300 seconds.",
                "command": display_cmd,
            },
        )
    except Exception as e:
        _cleanup(cleanup_paths)
        return JSONResponse(
            status_code=500,
            content={"ok": False, "error": str(e), "command": display_cmd},
        )

    _cleanup(cleanup_paths)
    return JSONResponse(
        content={
            "ok": result.returncode == 0,
            "background": False,
            "command": display_cmd,
            "stdout": result.stdout,
            "stderr": result.stderr,
            "exit_code": result.returncode,
        }
    )


def _cleanup(paths: list[Path] | None) -> None:
    if not paths:
        return
    for p in paths:
        try:
            p.unlink(missing_ok=True)
            parent = p.parent
            if parent.exists() and parent.name.startswith("launcher_upload_"):
                shutil.rmtree(parent, ignore_errors=True)
        except Exception:
            pass


class DiscoverRequest(BaseModel):
    inputs: dict[str, str] = {}
    workspace: str | None = None


@app.post("/api/discover/{function_id}")
def discover_function(function_id: str, body: DiscoverRequest) -> JSONResponse:
    """Run a card's discovery script and return its parsed JSON output."""
    spec = registry.find(function_id)
    if spec is None:
        raise HTTPException(status_code=404, detail=f"Unknown function: {function_id}")
    if spec.discovery is None:
        return JSONResponse(
            status_code=400,
            content={"ok": False, "error": "This function has no discovery."},
        )
    values = {k: (v or "").strip() for k, v in body.inputs.items()}
    try:
        argv = spec.discovery.build_command(values)
    except KeyError as e:
        return JSONResponse(
            status_code=400,
            content={"ok": False, "error": f"Missing input: {e.args[0]}"},
        )

    env = dict(os.environ)
    workspace_id = _resolve_workspace_id(body.workspace)
    if workspace_id:
        env["ARENA_WORKSPACE_ID"] = workspace_id

    try:
        result = subprocess.run(
            argv, env=env, capture_output=True, text=True,
            encoding="utf-8", errors="replace", timeout=60,
        )
    except subprocess.TimeoutExpired:
        return JSONResponse(
            status_code=504,
            content={"ok": False, "error": "Discovery timed out after 60s."},
        )
    if result.returncode != 0:
        return JSONResponse(
            status_code=500,
            content={
                "ok": False,
                "error": (result.stderr or result.stdout or "Discovery script failed.").strip(),
                "exit_code": result.returncode,
            },
        )

    import json as _json
    try:
        parsed = _json.loads(result.stdout)
    except Exception as e:
        return JSONResponse(
            status_code=500,
            content={
                "ok": False,
                "error": f"Discovery output was not valid JSON: {e}",
                "stdout": result.stdout[:2000],
            },
        )
    return JSONResponse(content={"ok": True, "data": parsed})


@app.post("/api/run/{function_id}")
def run_function(function_id: str, body: RunRequest) -> JSONResponse:
    spec = registry.find(function_id)
    if spec is None:
        raise HTTPException(status_code=404, detail=f"Unknown function: {function_id}")
    if spec.has_file_field:
        return JSONResponse(
            status_code=400,
            content={
                "ok": False,
                "error": (
                    "This function expects file uploads. POST as multipart/form-data "
                    f"to /api/upload/{function_id} instead."
                ),
            },
        )
    values = {k: (v or "").strip() for k, v in body.inputs.items()}
    return _execute(spec, values, body.workspace)


@app.post("/api/upload/{function_id}")
async def upload_function(function_id: str, request: Request) -> JSONResponse:
    """Multipart entry point for cards that include file fields.

    Each non-file form field is read as a string. Each file field is streamed
    to a per-request temp directory, and its absolute path is substituted in as
    the field's value before build_command runs. Temp files are cleaned up
    after the (foreground) script completes.
    """
    spec = registry.find(function_id)
    if spec is None:
        raise HTTPException(status_code=404, detail=f"Unknown function: {function_id}")

    form = await request.form()
    workspace_key = form.get("__workspace") or None
    file_field_names = {f.name for f in spec.fields if f.kind == "file"}

    values: dict[str, str] = {}
    cleanup_paths: list[Path] = []
    upload_dir: Path | None = None

    for key, val in form.multi_items():
        if key == "__workspace":
            continue
        if key in file_field_names:
            # Duck-type for UploadFile: anything with a .file attr and .filename.
            filename = getattr(val, "filename", None)
            if not filename:
                continue
            if upload_dir is None:
                upload_dir = Path(tempfile.mkdtemp(prefix="launcher_upload_"))
            safe_name = Path(filename).name or "upload.bin"
            dest = upload_dir / safe_name
            file_obj = getattr(val, "file", None)
            if file_obj is None:
                continue
            with dest.open("wb") as fh:
                shutil.copyfileobj(file_obj, fh)
            cleanup_paths.append(dest)
            values[key] = str(dest)
        else:
            values[key] = (val if isinstance(val, str) else "").strip()

    return _execute(spec, values, workspace_key, cleanup_paths=cleanup_paths)


def _quote_for_display(s: str) -> str:
    if any(c.isspace() for c in s) or any(c in s for c in "\"'`$&|<>;"):
        escaped = s.replace('"', '\\"')
        return f'"{escaped}"'
    return s


def _stop_listeners(port: int) -> None:
    """Free the launcher port so a second double-click replaces the first."""
    if os.name != "nt":
        return
    try:
        listed = subprocess.run(
            ["netstat", "-ano", "-p", "tcp"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            check=False,
        )
    except Exception as exc:
        print(f"Could not check port {port}: {exc}")
        return
    pattern = re.compile(rf":{port}\s+.*LISTENING\s+(\d+)\s*$", re.IGNORECASE)
    pids: set[int] = set()
    for line in listed.stdout.splitlines():
        match = pattern.search(line.strip())
        if not match:
            continue
        pid = int(match.group(1))
        if pid and pid != os.getpid():
            pids.add(pid)
    for pid in pids:
        print(f"Stopping previous launcher (PID {pid})")
        subprocess.run(
            ["taskkill", "/PID", str(pid), "/F"],
            capture_output=True,
            check=False,
        )


def _open_browser_when_ready(url: str) -> None:
    import threading
    import time
    import urllib.request
    import webbrowser

    def _wait() -> None:
        for _ in range(80):
            try:
                urllib.request.urlopen(url, timeout=0.3)
                webbrowser.open(url)
                return
            except Exception:
                time.sleep(0.15)

    threading.Thread(target=_wait, daemon=True).start()


def main() -> None:
    import uvicorn

    host = os.environ.get("HOST", "127.0.0.1")
    port = int(os.environ.get("PORT", "8765"))
    if paths.frozen():
        scripts = paths.scripts_dir()
        if not scripts.is_dir():
            print(f"Missing scripts folder: {scripts}")
            print("Keep the scripts folder in the same folder as the executable.")
            raise SystemExit(1)
        _stop_listeners(port)
        open_host = "127.0.0.1" if host in ("0.0.0.0", "::") else host
        open_url = f"http://{open_host}:{port}"
        _open_browser_when_ready(open_url)
        print(f"{paths.product_name()}: {open_url}")
        print("Leave this window open while you use it. Close it to quit.")
        if not os.environ.get("ARENA_EMAIL"):
            print(f"Arena login is not set. Copy arena.env.example to {paths.arena_env_file().name} beside the executable.")
    uvicorn.run(app, host=host, port=port, log_level="info")


if __name__ == "__main__":
    main()
