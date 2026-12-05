"""Invoice Toolkit - local web app. Start with the 'Start' launcher; it opens http://127.0.0.1:8765."""
from __future__ import annotations

import json
import os
import subprocess
import sys
import threading
import traceback
import webbrowser
from datetime import date
from pathlib import Path

from flask import Flask, abort, jsonify, request, send_file, send_from_directory
from werkzeug.utils import secure_filename

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from engine import core  # noqa: E402
from engine.backends import BackendError, get_backend  # noqa: E402

def _home() -> Path:
    """Per-laptop data (settings, Python environment) lives outside the toolkit folder."""
    if os.environ.get("INVOICE_TOOLKIT_HOME"):
        return Path(os.environ["INVOICE_TOOLKIT_HOME"])
    if sys.platform == "win32":
        return Path(os.environ.get("LOCALAPPDATA", Path.home())) / "InvoiceToolkit"
    return Path.home() / ".invoice-toolkit"


SETTINGS = _home() / "settings.json"
PORT = int(os.environ.get("INVOICE_PORT", "8765"))
app = Flask(__name__, static_folder=None)
build_lock = threading.Lock()


# ------------------------------------------------------------------ settings / projects

def settings() -> dict:
    if SETTINGS.exists():
        return json.loads(SETTINGS.read_text(encoding="utf-8"))
    return {"folders": {}}


def save_settings(s: dict):
    SETTINGS.parent.mkdir(parents=True, exist_ok=True)
    SETTINGS.write_text(json.dumps(s, indent=2), encoding="utf-8")


def projects() -> dict[str, dict]:
    return {p.stem: core.load_project(p) for p in sorted((HERE / "projects").glob("*.yaml"))}


def project_and_root(pid: str):
    projs = projects()
    if pid not in projs:
        abort(404, f"Unknown project {pid}")
    cfg = projs[pid]
    folder = settings()["folders"].get(pid) or cfg.get("folder") or ""
    root = Path(os.path.expanduser(folder)) if folder else None
    return cfg, root


def part_by_key(cfg, key):
    for p in cfg["summary"]["parts"]:
        if p["key"] == key:
            return p
    abort(404, f"Unknown part {key}")


def jsonable(o):
    if isinstance(o, dict):
        return {k: jsonable(v) for k, v in o.items()}
    if isinstance(o, (list, tuple)):
        return [jsonable(v) for v in o]
    if isinstance(o, (date, Path)):
        return o.isoformat() if isinstance(o, date) else str(o)
    return o


def snapshot(pid: str, draft: dict | None = None) -> dict:
    cfg, root = project_and_root(pid)
    base = {"project": pid, "name": cfg["name"], "folder": str(root) if root else "",
            "sections": cfg["progress_report"]["sections"],
            "parts": [{"key": p["key"], "label": p["label"], "short": core.short(p), "sub": bool(p.get("inbox")),
                       "inbox": p.get("inbox")}
                      for p in cfg["summary"]["parts"]]}
    if not root or not root.is_dir():
        return {**base, "ready": False, "message": "Choose the project folder (the one with Invoice 1, Invoice 2, ...)."}
    st = core.read_state(cfg, root)
    if draft is None:
        draft = core.load_draft(cfg, root, st)
    else:
        draft["n"] = st.n
        core.save_draft(root, draft)
    calc = core.compute(cfg, root, st, draft)
    subs = {p["key"]: core.list_sub_files(root, p, draft.get("roles", {}).get(p["key"]))
            for p in cfg["summary"]["parts"] if p.get("inbox")}
    pending = None
    if st.pending:
        d = core.invoice_dirs(root)[st.n]
        rec = core.read_record(d) or {}
        final = core.find_one(d, cfg["names"]["final_pdf"].format(N=st.n, NN=f"{st.n:02d}"))
        pending = {"final": str(final.relative_to(root)) if final else None,
                   "generated_at": rec.get("generated_at"),
                   "pages": core.pdf_pages(final) if final else 0}
    return jsonable({**base, "ready": True, "n": st.n, "prev_src": st.prev_src, "pending": pending,
                     "last_to": st.last_to, "draft": draft, "subs": subs,
                     "preview": {k: calc[k] for k in ("rows", "totals", "errors", "warns", "notes")}})


# ------------------------------------------------------------------ routes

@app.get("/")
def index():
    return send_from_directory(HERE / "web", "index.html")


@app.get("/api/projects")
def api_projects():
    s = settings()
    out = []
    for pid, cfg in projects().items():
        folder = s["folders"].get(pid) or cfg.get("folder") or ""
        out.append({"id": pid, "name": cfg["name"], "folder": folder,
                    "folder_ok": bool(folder) and Path(os.path.expanduser(folder)).is_dir()})
    return jsonify(out)


@app.post("/api/folder")
def api_folder():
    body = request.get_json()
    folder = body.get("folder", "").strip().strip('"')
    if not Path(os.path.expanduser(folder)).is_dir():
        return jsonify({"error": f"Folder not found: {folder}"}), 400
    s = settings()
    s["folders"][body["project"]] = folder
    save_settings(s)
    return jsonify(snapshot(body["project"]))


@app.post("/api/browse")
def api_browse():
    """Native folder picker."""
    try:
        if sys.platform == "darwin":
            r = subprocess.run(["osascript", "-e",
                                'POSIX path of (choose folder with prompt "Choose the project invoice folder")'],
                               capture_output=True, text=True, timeout=300)
            path = r.stdout.strip()
        elif sys.platform == "win32":
            ps = ("Add-Type -AssemblyName System.Windows.Forms;"
                  "$f=New-Object System.Windows.Forms.FolderBrowserDialog;"
                  "$f.Description='Choose the project invoice folder';"
                  "if($f.ShowDialog() -eq 'OK'){$f.SelectedPath}")
            r = subprocess.run(["powershell", "-NoProfile", "-STA", "-Command", ps],
                               capture_output=True, text=True, timeout=300)
            path = r.stdout.strip()
        else:
            path = ""
    except Exception:
        path = ""
    return jsonify({"folder": path.rstrip("/\\") if path else ""})


@app.get("/api/state")
def api_state():
    return jsonify(snapshot(request.args["project"]))


@app.post("/api/draft")
def api_draft():
    body = request.get_json()
    return jsonify(snapshot(body["project"], body["draft"]))


@app.post("/api/upload")
def api_upload():
    pid, key = request.form["project"], request.form["part"]
    cfg, root = project_and_root(pid)
    part = part_by_key(cfg, key)
    dest = core.sub_folder(root, part)
    dest.mkdir(parents=True, exist_ok=True)
    for f in request.files.getlist("files"):
        name = secure_filename(f.filename) or "upload.pdf"
        name = name.replace("_", " ")
        if not name.lower().endswith(".pdf"):
            return jsonify({"error": f"{f.filename}: only PDF files can be attached."}), 400
        f.save(dest / name)
    return jsonify(snapshot(pid))


@app.post("/api/remove")
def api_remove():
    body = request.get_json()
    cfg, root = project_and_root(body["project"])
    part = part_by_key(cfg, body["part"])
    target = (core.sub_folder(root, part) / body["name"]).resolve()
    if core.sub_folder(root, part).resolve() not in target.parents:
        abort(400)
    target.unlink(missing_ok=True)
    return jsonify(snapshot(body["project"]))


@app.get("/api/file")
def api_file():
    cfg, root = project_and_root(request.args["project"])
    target = (root / request.args["path"]).resolve()
    if root.resolve() not in target.parents or not target.is_file():
        abort(404)
    return send_file(target)


@app.post("/api/open")
def api_open():
    body = request.get_json()
    cfg, root = project_and_root(body["project"])
    target = (root / body["path"]).resolve()
    if root.resolve() not in target.parents and target != root.resolve():
        abort(400)
    reveal = body.get("reveal")
    if sys.platform == "darwin":
        subprocess.Popen(["open", "-R", str(target)] if reveal else ["open", str(target)])
    elif sys.platform == "win32":
        if reveal:
            subprocess.Popen(["explorer", "/select,", str(target)])
        else:
            os.startfile(str(target))  # type: ignore[attr-defined]
    else:
        subprocess.Popen(["xdg-open", str(target if not reveal else target.parent)])
    return jsonify({"ok": True})


@app.post("/api/approve")
def api_approve():
    body = request.get_json()
    cfg, root = project_and_root(body["project"])
    try:
        n = core.approve(cfg, root)
    except Exception as e:
        return jsonify({"error": str(e)}), 400
    return jsonify({"approved": n, **snapshot(body["project"])})


@app.post("/api/reopen")
def api_reopen():
    body = request.get_json()
    cfg, root = project_and_root(body["project"])
    try:
        msg = core.reopen_last(cfg, root)
    except Exception as e:
        return jsonify({"error": str(e)}), 400
    return jsonify({"message": msg, **snapshot(body["project"])})


@app.get("/api/history")
def api_history():
    cfg, root = project_and_root(request.args["project"])
    return jsonify(jsonable(core.history(cfg, root)))


@app.post("/api/build")
def api_build():
    body = request.get_json()
    pid = body["project"]
    cfg, root = project_and_root(pid)
    if not build_lock.acquire(blocking=False):
        return jsonify({"ok": False, "errors": ["A build is already running."]}), 409
    backend = None
    try:
        st = core.read_state(cfg, root)
        draft = body.get("draft") or core.load_draft(cfg, root, st)
        draft["n"] = st.n
        core.save_draft(root, draft)
        calc = core.compute(cfg, root, st, draft)
        if calc["errors"]:
            return jsonify(jsonable({"ok": False, **{k: calc[k] for k in ("errors", "warns")}}))
        backend = get_backend()
        res = core.build(cfg, root, st, draft, backend)
        out = {k: res[k] for k in ("ok", "rows", "totals", "warns", "notes", "files", "pages")}
        out["final"] = str(Path(res["final"]).relative_to(root))
        out["backend"] = backend.name
        out["dates"] = {"invoice": f"{res['date']:%m/%d/%Y}",
                        "period": f"{res['period_from']:%m/%d/%Y} – {res['period_to']:%m/%d/%Y}"}
        return jsonify(jsonable(out))
    except (BackendError, core.VerifyError) as e:
        return jsonify({"ok": False, "errors": [str(e)]})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"ok": False, "errors": [f"Build failed: {e}"]})
    finally:
        if backend is not None and hasattr(backend, "close"):
            backend.close()
        build_lock.release()


def main():
    import logging
    import flask.cli
    logging.getLogger("werkzeug").setLevel(logging.ERROR)
    flask.cli.show_server_banner = lambda *a, **k: None
    url = f"http://127.0.0.1:{PORT}"
    if not os.environ.get("INVOICE_NO_BROWSER"):
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    print(f"\n  Invoice Toolkit is running at {url}\n  Keep this window open while you use it. Close it to stop.\n")
    app.run(host="127.0.0.1", port=PORT, debug=False)


if __name__ == "__main__":
    main()
