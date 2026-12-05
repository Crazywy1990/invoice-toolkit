"""Invoice engine: read the project's history, compute the next invoice, build the package."""
from __future__ import annotations

import glob
import json
import re
import shutil
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

import docx
import xlrd
import yaml
from pypdf import PdfReader, PdfWriter

from .report import build_report

INBOX = "_Next Invoice"
DRAFT = "draft.json"


# ------------------------------------------------------------------ helpers

def money(x: float) -> str:
    return "-" if abs(x) < 0.005 else f"${x:,.2f}"


def to_float(s) -> float | None:
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return float(s)
    s = str(s).strip().replace("$", "").replace(",", "")
    if s in ("", "-"):
        return None
    return float(s)


def cell_rc(ref: str) -> tuple[int, int]:
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref.upper())
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return int(m.group(2)) - 1, col - 1


def xls_values(path: Path, refs: list[str]) -> dict[str, float]:
    """Cached cell values of an .xls (what Excel last calculated)."""
    sh = xlrd.open_workbook(str(path)).sheet_by_index(0)
    out = {}
    for r in refs:
        row, col = cell_rc(r)
        v = sh.cell_value(row, col)
        out[r] = float(v) if isinstance(v, (int, float)) else 0.0
    return out


def pdf_text(path: Path, first: int | None = None, last: int | None = None, layout: bool = True) -> str:
    rd = PdfReader(str(path))
    pages = rd.pages[(first or 1) - 1:(last or len(rd.pages))]
    out = []
    for p in pages:
        t = ""
        if layout and not p.rotation:
            try:
                t = p.extract_text(extraction_mode="layout") or ""
            except Exception:
                t = ""
        out.append(t if t.strip() else (p.extract_text() or ""))
    return "\n".join(out)


def pdf_pages(path: Path) -> int:
    return len(PdfReader(str(path)).pages)


def parse_mdy(s: str) -> date:
    m, d, y = re.split(r"[-/]", s.strip())
    y = int(y)
    return date(y + 2000 if y < 100 else y, int(m), int(d))


def find_one(folder: Path, pattern: str) -> Path | None:
    hits = sorted(glob.glob(glob.escape(str(folder)) + "/" + pattern))
    return Path(hits[-1]) if hits else None


def invoice_dirs(root: Path) -> dict[int, Path]:
    out = {}
    if root.exists():
        for p in root.iterdir():
            m = re.fullmatch(r"Invoice (\d+)", p.name)
            if m and p.is_dir():
                out[int(m.group(1))] = p
    return out


def latest_file(dirs: dict[int, Path], below: int, pattern: str) -> Path | None:
    for k in sorted((k for k in dirs if k < below), reverse=True):
        f = find_one(dirs[k] / "Backup", pattern) or find_one(dirs[k], pattern)
        if f:
            return f
    return None


def pdf_invoice_totals(pdf: Path) -> list[float]:
    """Dollar amounts on 'total' lines of a text PDF; [] for scanned PDFs."""
    try:
        txt = pdf_text(pdf)
    except Exception:
        return []
    vals = []
    for line in txt.splitlines():
        if re.search(r"invoice total|total due|amount due|^\s*total\b", line, re.I):
            vals += [float(x.replace(",", "")) for x in re.findall(r"\$?\s*([\d,]+\.\d{2})", line)]
    return vals


def is_report_name(name: str) -> bool:
    return bool(re.search(r"progress|report|status", name, re.I))


# ------------------------------------------------------------------ project

def prime_part(cfg: dict) -> dict:
    """The firm's own row (amount typed in the form); the other rows are subconsultants."""
    return next(p for p in cfg["summary"]["parts"] if p.get("source") == "amount")


def short(part: dict) -> str:
    return part.get("short") or part["label"]


def prime_due_input(draft: dict):
    return draft.get("prime_due")

def load_project(path: Path) -> dict:
    cfg = yaml.safe_load(Path(path).read_text(encoding="utf-8"))
    cfg["_file"] = str(path)
    cfg["_id"] = Path(path).stem
    return cfg


def report_items_from_docx(path: Path, sections: list[str]) -> dict[str, list[str]]:
    norm = lambda s: re.sub(r"\s+", " ", s).strip().lower()
    names = {norm(s): s for s in sections}
    items, cur = {}, None
    for p in docx.Document(str(path)).paragraphs:
        t = p.text.strip()
        if not t or p._p.pPr is None or p._p.pPr.numPr is None:
            continue
        if norm(t) in names:
            cur = names[norm(t)]
            items[cur] = []
        elif cur:
            items[cur].append(t)
    return items


def report_items_from_pdf(path: Path, sections: list[str], page: int | None = None) -> dict[str, list[str]]:
    text = pdf_text(path, page, page)
    norm = lambda s: re.sub(r"\s+", " ", s).strip().lower()
    names = {norm(s): s for s in sections}
    items, cur = {}, None
    for line in text.splitlines():
        m = re.match(r"\s*(?:\d+|[a-z])\.\s+(.*\S)", line)
        if not m:
            continue
        t = m.group(1).strip()
        if norm(t) in names:
            cur = names[norm(t)]
            items[cur] = []
        elif cur:
            items[cur].append(t)
    return items


RECORD = "invoice_inputs.json"


def read_record(folder: Path) -> dict | None:
    f = folder / "Backup" / RECORD
    if f.exists():
        try:
            return json.loads(f.read_text(encoding="utf-8"))
        except Exception:
            return None
    return None


def write_record(folder: Path, rec: dict):
    (folder / "Backup" / RECORD).write_text(json.dumps(rec, indent=2), encoding="utf-8")


def invoice_status(folder: Path) -> str:
    """'draft' = generated, waiting for approval; 'approved'; 'past' = made before the toolkit."""
    rec = read_record(folder)
    if rec is None:
        return "past"
    return "approved" if rec.get("approved") else "draft"


@dataclass
class State:
    n: int
    previous: dict[str, float]
    fees: dict[str, float]
    last_to: date | None
    prev_src: str
    period_from: date | None
    period_to: date | None
    xls_template: Path | None
    report_template: Path | None
    last_items: dict[str, list[str]] = field(default_factory=dict)
    problems: list[str] = field(default_factory=list)
    pending: bool = False          # Invoice n has been generated but not approved yet


def read_state(cfg: dict, root: Path) -> State:
    S, names = cfg["summary"], cfg["names"]
    parts, col = S["parts"], S["columns"]
    sections = cfg["progress_report"]["sections"]
    problems = []
    dirs = invoice_dirs(root)
    pending = bool(dirs) and invoice_status(dirs[max(dirs)]) == "draft"
    if pending:                    # the draft is the invoice being worked on, not history
        n = max(dirs)
        dirs = {k: v for k, v in dirs.items() if k != n}
    else:
        n = max(dirs) + 1 if dirs else 1
    xls_tpl = latest_file(dirs, n, "*Summary Sheet.xls")
    rpt_tpl = latest_file(dirs, n, "*Progress Report*.docx")
    # first invoice of a new project: fall back to the starter templates named in the project file
    tpl_cfg = cfg.get("templates") or {}
    toolkit_root = Path(cfg["_file"]).resolve().parent.parent
    if not xls_tpl and tpl_cfg.get("summary_xls"):
        xls_tpl = toolkit_root / tpl_cfg["summary_xls"]
    if not rpt_tpl and tpl_cfg.get("progress_docx"):
        rpt_tpl = toolkit_root / tpl_cfg["progress_docx"]
    if not xls_tpl:
        problems.append("No past summary sheet (.xls) found to use as the template.")
    if not rpt_tpl:
        problems.append("No past progress report (.docx) found to use as the template.")

    previous = {p["key"]: 0.0 for p in parts}
    last_to, prev_src = None, "none (first invoice)"
    prev_dir = dirs.get(n - 1)
    if prev_dir:
        prev_xls = find_one(prev_dir / "Backup", "*Summary Sheet.xls")
        if prev_xls:
            refs = [f"{col['earned']}{p['row']}" for p in parts] + [S["cells"]["period_to"]]
            v = xls_values(prev_xls, refs)
            previous = {p["key"]: round(v[f"{col['earned']}{p['row']}"], 2) for p in parts}
            last_to = date(1899, 12, 30) + timedelta(days=int(v[S["cells"]["period_to"]]))
            prev_src = f"Invoice {n - 1} summary sheet ({prev_xls.name})"
        else:
            pdf = find_one(prev_dir, names["final_pdf"].format(N=n - 1, NN=f"{n - 1:02d}"))
            if pdf:
                text = pdf_text(pdf, 1, 1, layout=False)
                for p in parts:
                    line = next((l for l in text.splitlines() if l.strip().startswith(p["label"])), None)
                    if line and "%" in line:
                        # after "%": earned, previous, due (PDF text may split digits with spaces)
                        rest = re.sub(r"\s+", "", line.split("%", 1)[1])
                        toks = re.findall(r"\d{1,3}(?:,\d{3})*\.\d{2}|-", rest)
                        if toks and toks[0] != "-":
                            previous[p["key"]] = float(toks[0].replace(",", ""))
                    else:
                        problems.append(f"Couldn't read the {p['label']} row from {pdf.name}.")
                m = re.search(r"From:\s*([\d-]+)\s+To:\s*([\d-]+)", text)
                last_to = parse_mdy(m.group(2)) if m else None
                prev_src = f"Invoice {n - 1} PDF ({pdf.name})"
            else:
                problems.append(f"Can't find Invoice {n - 1}'s summary sheet or PDF.")

        # last report bullets
        d = find_one(prev_dir / "Backup", "*Progress Report*.docx")
        if d:
            last_items = report_items_from_docx(d, sections)
        elif (p := find_one(prev_dir / "Backup", "*Progress Report*.pdf")):
            last_items = report_items_from_pdf(p, sections)
        elif (p := find_one(prev_dir, names["final_pdf"].format(N=n - 1, NN=f"{n - 1:02d}"))):
            last_items = report_items_from_pdf(p, sections, 2)
        else:
            last_items = {}
    else:
        last_items = {}
    last_items = {k: [b for b in v if b.strip().upper() != "N/A"] for k, v in last_items.items()}
    pm = sections[0]
    if pm in last_items:
        last_items[pm] = [b for b in last_items[pm] if not re.match(r"Invoice\s+\d+\.?$", b)]

    fees = {p["key"]: 0.0 for p in parts}
    if xls_tpl:
        v = xls_values(xls_tpl, [f"{col['total_fee']}{p['row']}" for p in parts])
        fees = {p["key"]: round(v[f"{col['total_fee']}{p['row']}"], 2) for p in parts}

    days = cfg.get("period_days", 28)
    p_from = last_to + timedelta(days=1) if last_to else None
    p_to = p_from + timedelta(days=days - 1) if p_from else None
    return State(n, previous, fees, last_to, prev_src, p_from, p_to, xls_tpl, rpt_tpl, last_items, problems,
                 pending)


# ------------------------------------------------------------------ draft (form state on disk)

def inbox(root: Path) -> Path:
    return root / INBOX


def sub_folder(root: Path, part: dict) -> Path:
    return inbox(root) / part["inbox"]


def list_sub_files(root: Path, part: dict, roles: dict | None = None) -> list[dict]:
    """PDFs in a sub's upload folder. Role = 'invoice' or 'report' (guessed from the name unless set)."""
    f = sub_folder(root, part)
    if not f.exists():
        return []
    roles = roles or {}
    out = []
    for p in sorted(f.iterdir()):
        if p.suffix.lower() == ".pdf" and not p.name.startswith("."):
            role = roles.get(p.name) or ("report" if is_report_name(p.name) else "invoice")
            totals = pdf_invoice_totals(p) if role == "invoice" else []
            out.append({"name": p.name, "role": role, "pages": pdf_pages(p),
                        "detected_total": max(totals) if totals else None})
    # invoice(s) first, then progress report(s)
    return sorted(out, key=lambda x: (x["role"] != "invoice", x["name"]))


def load_draft(cfg: dict, root: Path, st: State) -> dict:
    f = inbox(root) / DRAFT
    if f.exists():
        d = json.loads(f.read_text(encoding="utf-8"))
        if d.get("n") == st.n:
            return d
    if st.pending:
        rec = read_record(invoice_dirs(root)[st.n]) or {}
        rec = {k: v for k, v in rec.items() if k not in ("sub_files", "approved", "approved_at", "generated_at")}
        if rec:
            return rec
    sections = cfg["progress_report"]["sections"]
    return {
        "n": st.n,
        "date": date.today().isoformat(),
        "prime_due": "",
        "period_from": st.period_from.isoformat() if st.period_from else "",
        "period_to": st.period_to.isoformat() if st.period_to else "",
        "items": {s: st.last_items.get(s, []) for s in sections},
        "sub_amounts": {},
        "roles": {},
    }


def save_draft(root: Path, draft: dict):
    inbox(root).mkdir(parents=True, exist_ok=True)
    (inbox(root) / DRAFT).write_text(json.dumps(draft, indent=2), encoding="utf-8")


# ------------------------------------------------------------------ compute (no side effects)

def compute(cfg: dict, root: Path, st: State, draft: dict) -> dict:
    S = cfg["summary"]
    parts = S["parts"]
    errors, warns, notes = list(st.problems), [], []

    try:
        inv_date = date.fromisoformat(draft.get("date") or "")
    except ValueError:
        inv_date = None
        errors.append("Enter the invoice date.")
    try:
        p_from = date.fromisoformat(draft["period_from"])
        p_to = date.fromisoformat(draft["period_to"])
        if p_to < p_from:
            errors.append("Period end is before period start.")
        if st.last_to and p_from <= st.last_to:
            errors.append(f"Period starts {p_from:%m/%d/%y} but Invoice {st.n - 1} ended {st.last_to:%m/%d/%y}.")
    except (KeyError, ValueError):
        p_from = p_to = None
        errors.append("Enter the service period.")

    due = {p["key"]: 0.0 for p in parts}
    prime = prime_part(cfg)
    raw = prime_due_input(draft)
    try:
        due[prime["key"]] = round(to_float(raw) or 0.0, 2)
    except ValueError:
        errors.append(f"{short(prime)} amount is not a number.")
    if not to_float(raw or None):
        warns.append(f"{short(prime)} due is blank; {short(prime)} shows \"-\".")

    attach_plan = {}
    for p in parts:
        if not p.get("inbox"):
            continue
        k = p["key"]
        files = list_sub_files(root, p, draft.get("roles", {}).get(k))
        invs = [f for f in files if f["role"] == "invoice"]
        rpts = [f for f in files if f["role"] == "report"]
        try:
            typed = to_float(draft.get("sub_amounts", {}).get(k))
        except ValueError:
            typed = None
            errors.append(f"{p['label']}: amount is not a number.")
        if not files:
            if typed:
                errors.append(f"{p['label']}: amount entered but no invoice uploaded.")
            continue
        if not invs:
            errors.append(f"{p['label']}: upload the sub's invoice (only a progress report is there).")
            continue
        if not rpts:
            warns.append(f"{p['label']}: no progress report uploaded.")
        detected = [f["detected_total"] for f in invs if f["detected_total"]]
        if detected:
            tot = max(detected)
            if typed is not None and abs(typed - tot) > 0.005:
                errors.append(f"{p['label']}: amount entered {money(typed)} doesn't match the invoice total "
                              f"{money(tot)}.")
            amt = typed if typed is not None else tot
            notes.append(f"{p['label']}: invoice total {money(tot)} read from the PDF.")
        elif typed is None:
            errors.append(f"{p['label']}: type the invoice total (the PDF is a scan, so it can't be read).")
            continue
        else:
            amt = typed
        due[k] = round(amt, 2)
        attach_plan[k] = [f["name"] for f in invs] + [f["name"] for f in rpts]

    rows, tot = [], dict(fee=0.0, prev=0.0, due=0.0, earned=0.0)
    for p in parts:
        k = p["key"]
        fee, prev, du = st.fees[k], st.previous[k], due[k]
        earned = round(prev + du, 2)
        pct = earned / fee * 100 if fee else 0.0
        rows.append(dict(key=k, label=p["label"], fee=fee, previous=prev, due=du, earned=earned, pct=pct))
        for a, b in (("fee", fee), ("prev", prev), ("due", du), ("earned", earned)):
            tot[a] += b
        if earned > fee + 0.005:
            errors.append(f"{p['label']}: earned {money(earned)} would exceed the total fee {money(fee)}.")
        elif fee and pct >= 90:
            warns.append(f"{p['label']} is at {pct:.1f}% of its fee.")
        if du < 0:
            errors.append(f"{p['label']}: amount due is negative.")
    tot["pct"] = tot["earned"] / tot["fee"] * 100 if tot["fee"] else 0.0
    if tot["due"] == 0:
        warns.append("Nothing is billed on this invoice.")
    out_dir = root / cfg["names"]["invoice_folder"].format(N=st.n, NN=f"{st.n:02d}")
    if out_dir.exists() and not st.pending:
        errors.append(f"{out_dir.name} already exists in the project folder.")
    return dict(n=st.n, date=inv_date, period_from=p_from, period_to=p_to, due=due, rows=rows, totals=tot,
                errors=errors, warns=warns, notes=notes, attach_plan=attach_plan, out_dir=out_dir)


# ------------------------------------------------------------------ verification

class VerifyError(RuntimeError):
    pass


def verify_dates(cfg, xls_out: Path, rpt_docx: Path, ctx: dict, inv_date: date, p_from: date, p_to: date):
    """The sheet and the report must carry exactly the dates entered in the form."""
    S, PR = cfg["summary"], cfg["progress_report"]
    serial = lambda d: float((d - date(1899, 12, 30)).days)
    cells = S["cells"]
    got = xls_values(xls_out, [cells["date"], cells["period_from"], cells["period_to"]])
    want = {cells["date"]: (inv_date, "Date"), cells["period_from"]: (p_from, "From"),
            cells["period_to"]: (p_to, "To")}
    bad = []
    for ref, (d, label) in want.items():
        if abs(got[ref] - serial(d)) > 0.5:
            shown = date(1899, 12, 30) + timedelta(days=int(got[ref])) if got[ref] else None
            bad.append(f"Summary sheet {label} ({ref}) is {shown:%m/%d/%Y} but you entered {d:%m/%d/%Y}."
                       if shown else f"Summary sheet {label} ({ref}) is empty.")
    tbl = docx.Document(str(rpt_docx)).tables[0]
    for h in PR["header"]:
        r, c = h["cell"]
        expect = h["value"].format(**ctx)
        if "{" in h["value"] and expect not in tbl.rows[r].cells[c].text:
            bad.append(f"Progress report '{h['label'].strip()}' should read {expect}.")
    if bad:
        raise VerifyError("Dates don't match what you entered, so nothing was saved: " + " ".join(bad))


# ------------------------------------------------------------------ build

def build(cfg: dict, root: Path, st: State, draft: dict, backend, log=print) -> dict:
    c = compute(cfg, root, st, draft)
    if c["errors"]:
        return {"ok": False, **c}
    S, PR, names = cfg["summary"], cfg["progress_report"], cfg["names"]
    parts, col = S["parts"], S["columns"]
    n, p_from, p_to, inv_date = c["n"], c["period_from"], c["period_to"], c["date"]
    ctx = dict(N=n, NN=f"{n:02d}",
               from_short=f"{p_from.day}{p_from:%b%y}", to_short=f"{p_to.day}{p_to:%b%y}",
               from_mdy=f"{p_from:%m/%d/%y}", to_mdy=f"{p_to:%m/%d/%y}", date_mdy4=f"{inv_date:%m/%d/%Y}")

    values = {S["cells"]["date"]: inv_date, S["cells"]["period_from"]: p_from, S["cells"]["period_to"]: p_to}
    for cell in S["cells"]["invoice_no"]:
        values[cell] = n
    values.update(S.get("fixed") or {})
    for p in parts:
        r = p["row"]
        values[f"{col['previous']}{r}"] = st.previous[p["key"]]
        values[f"{col['due']}{r}"] = c["due"][p["key"]]
        values[f"{col['earned']}{r}"] = f"={col['previous']}{r}+{col['due']}{r}"
        values[f"{col['percent']}{r}"] = f"={col['earned']}{r}/{col['total_fee']}{r}"

    out_dir = c["out_dir"]
    if st.pending and out_dir.exists():          # regenerate: replace the unapproved draft
        shutil.rmtree(out_dir)
    backup = out_dir / "Backup"
    backup.mkdir(parents=True, exist_ok=True)
    try:
        log("Filling the summary sheet...")
        xls_out = backup / names["summary_xls"].format(**ctx)
        sum_pdf = backup / (xls_out.stem + ".pdf")
        backend.fill_xls(st.xls_template, xls_out, sum_pdf, values)

        log("Writing the progress report...")
        items = {k: [b.strip() for b in v if b.strip()] for k, v in draft.get("items", {}).items()}
        pm = PR["sections"][0]
        items[pm] = [b for b in items.get(pm, []) if not re.match(r"Invoice\s+\d+\.?$", b)]
        items[pm].insert(0, f"Invoice {ctx['NN']}.")
        rpt_docx = backup / names["progress_docx"].format(**ctx)
        build_report(st.report_template, rpt_docx, PR["header"], PR["sections"], items, ctx,
                     PR.get("header_col_widths"))
        rpt_pdf = backup / (rpt_docx.stem + ".pdf")
        backend.doc_to_pdf(rpt_docx, rpt_pdf)

        log("Checking the dates in the generated files...")
        verify_dates(cfg, xls_out, rpt_docx, ctx, inv_date, p_from, p_to)

        log("Combining the invoice PDF...")
        attach = [sum_pdf, rpt_pdf]
        moved = []
        for p in parts:
            for fname in c["attach_plan"].get(p["key"], []):
                src = sub_folder(root, p) / fname
                dst = backup / (fname if fname.startswith(p["inbox"]) else f"{p['inbox']} - {fname}")
                shutil.copy2(src, dst)
                attach.append(dst)
                moved.append(src)
        final = out_dir / names["final_pdf"].format(**ctx)
        w = PdfWriter()
        for f in attach:
            for page in PdfReader(str(f)).pages:
                w.add_page(page)
        with final.open("wb") as fh:
            w.write(fh)
    except Exception:
        # leave nothing half-built behind
        shutil.rmtree(out_dir, ignore_errors=True)
        raise

    # keep the inputs with the invoice; it stays a draft until approved
    from datetime import datetime
    record = dict(draft, n=n, sub_files={k: v for k, v in c["attach_plan"].items()},
                  approved=False, generated_at=datetime.now().isoformat(timespec="seconds"))
    write_record(out_dir, record)
    save_draft(root, dict(draft, n=n))
    return {"ok": True, **c, "final": final,
            "files": [str(f.relative_to(root)) for f in [final] + sorted(backup.iterdir())],
            "pages": [(f.name, pdf_pages(f)) for f in attach]}


# ------------------------------------------------------------------ approve / reopen / history

def approve(cfg: dict, root: Path) -> int:
    from datetime import datetime
    dirs = invoice_dirs(root)
    if not dirs or invoice_status(dirs[max(dirs)]) != "draft":
        raise ValueError("There is no generated invoice waiting for approval.")
    n = max(dirs)
    rec = read_record(dirs[n])
    rec["approved"], rec["approved_at"] = True, datetime.now().isoformat(timespec="seconds")
    write_record(dirs[n], rec)
    for p in cfg["summary"]["parts"]:            # sub PDFs are now saved in Backup
        for name in rec.get("sub_files", {}).get(p["key"], []):
            (sub_folder(root, p) / name).unlink(missing_ok=True)
    (inbox(root) / DRAFT).unlink(missing_ok=True)
    return n


def reopen_last(cfg: dict, root: Path) -> str:
    """Turn the latest approved invoice back into a draft (inputs return to the form)."""
    dirs = invoice_dirs(root)
    if not dirs:
        raise ValueError("There is no invoice to reopen.")
    n = max(dirs)
    status = invoice_status(dirs[n])
    if status == "draft":
        return f"Invoice {n} is already open as a draft."
    if status == "past":                         # made before the toolkit: no saved inputs
        aside = redo_last(cfg, root)
        return (f"Invoice {n} was made before the toolkit, so its inputs weren't saved. Its folder was renamed "
                f"to '{aside}' (nothing deleted). Enter its inputs and generate it again.")
    rec = read_record(dirs[n])
    for p in cfg["summary"]["parts"]:
        for name in rec.get("sub_files", {}).get(p["key"], []):
            saved = dirs[n] / "Backup" / (name if name.startswith(p["inbox"]) else f"{p['inbox']} - {name}")
            if saved.exists():
                sub_folder(root, p).mkdir(parents=True, exist_ok=True)
                shutil.copy2(saved, sub_folder(root, p) / name)
    rec["approved"] = False
    rec.pop("approved_at", None)
    write_record(dirs[n], rec)
    draft = {k: v for k, v in rec.items() if k not in ("sub_files", "approved", "generated_at")}
    save_draft(root, draft)
    return f"Invoice {n} reopened as a draft."


def history(cfg: dict, root: Path) -> list[dict]:
    S, names = cfg["summary"], cfg["names"]
    parts, col, cells = S["parts"], S["columns"], S["cells"]
    out = []
    dirs = invoice_dirs(root)
    for n in sorted(dirs, reverse=True):
        d = dirs[n]
        final = find_one(d, names["final_pdf"].format(N=n, NN=f"{n:02d}"))
        xls = find_one(d / "Backup", "*Summary Sheet.xls")
        item = {"n": n, "status": invoice_status(d), "folder": d.name,
                "final": str(final.relative_to(root)) if final else None,
                "latest": n == max(dirs), "rows": None, "date": None, "period": None}
        if xls:
            refs = [cells["date"], cells["period_from"], cells["period_to"]]
            for p in parts:
                refs += [f"{col['previous']}{p['row']}", f"{col['due']}{p['row']}", f"{col['earned']}{p['row']}",
                         f"{col['total_fee']}{p['row']}"]
            v = xls_values(xls, refs)
            fmt_d = lambda x: f"{date(1899, 12, 30) + timedelta(days=int(x)):%m/%d/%Y}" if x else ""
            item["date"] = fmt_d(v[cells["date"]])
            item["period"] = f"{fmt_d(v[cells['period_from']])} – {fmt_d(v[cells['period_to']])}"
            item["rows"] = [{"label": p["label"], "previous": v[f"{col['previous']}{p['row']}"],
                             "due": v[f"{col['due']}{p['row']}"], "earned": v[f"{col['earned']}{p['row']}"],
                             "fee": v[f"{col['total_fee']}{p['row']}"]} for p in parts]
            item["due_total"] = round(sum(r["due"] for r in item["rows"]), 2)
        rec = read_record(d)
        if rec:
            item["items"] = rec.get("items")
            item["sub_files"] = rec.get("sub_files")
            item["approved_at"] = rec.get("approved_at")
        out.append(item)
    return out


# ------------------------------------------------------------------ redo the last invoice

def redo_last(cfg: dict, root: Path) -> str:
    """Set the last Invoice N folder aside and bring its inputs back into the form."""
    from datetime import datetime
    dirs = invoice_dirs(root)
    if not dirs:
        raise ValueError("There is no invoice to redo.")
    n = max(dirs)
    src = dirs[n]
    aside = root / f"_Replaced Invoice {n} ({datetime.now():%Y-%m-%d %H%M%S})"
    rec_file = src / "Backup" / "invoice_inputs.json"
    rec = json.loads(rec_file.read_text(encoding="utf-8")) if rec_file.exists() else None
    src.rename(aside)
    inbox(root).mkdir(parents=True, exist_ok=True)
    if rec:
        for p in cfg["summary"]["parts"]:
            for name in rec.get("sub_files", {}).get(p["key"], []):
                saved = aside / "Backup" / (name if name.startswith(p["inbox"]) else f"{p['inbox']} - {name}")
                if saved.exists():
                    sub_folder(root, p).mkdir(parents=True, exist_ok=True)
                    shutil.copy2(saved, sub_folder(root, p) / name)
        rec.pop("sub_files", None)
        rec["n"] = n
        save_draft(root, rec)
    else:
        (inbox(root) / DRAFT).unlink(missing_ok=True)
    return aside.name
