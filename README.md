# Invoice Toolkit

**A local web app that builds a consulting project's monthly invoice package (summary sheet, progress report, and subconsultant backup) in minutes instead of an afternoon, with checks that catch billing errors before the client does.**

I built this as the project manager of an active municipal design project, where every month I had to:

1. copy last month's Excel summary sheet and carry the "fee earned" figures forward as "previous billings",
2. type this period's amounts for our firm and each subconsultant,
3. edit a Word progress report (header, dates, numbered task sections),
4. export both to PDF, then append each billing sub's invoice and progress report in the right order,
5. check that every number matches the sub invoices and nothing overbills a contract.

The toolkit does steps 1–5 from one form, using the laptop's own Excel and Word so the output is identical to the hand-made version, signature image included.

> Everything in this repo is fictional: the demo project, people, amounts and documents. No real company, client or project data is included; firms appear only as generic labels (Prime Consultant, Subconsultant A/B, Client).

![Form and draft review](docs/screenshots/form-and-draft-review.png)

## What it does

| | |
|---|---|
| **One form per invoice** | Invoice date, service period, the firm's amount, drag-and-drop sub PDFs, and the 8 progress-report sections, pre-filled with last month's bullets. |
| **Carry-forward accounting** | Previous billings are read from the last approved invoice's sheet, never retyped. Earned = Previous + Due, and % = Earned / Fee, both written as formulas. |
| **Sub-invoice reconciliation** | Text PDFs: the invoice total is parsed automatically. Scanned PDFs: the PM types the total next to a preview. A mismatch blocks generation. No files means the row shows "-" and nothing is appended. |
| **Guardrails** | Blocks overbilling a contract, negative amounts, overlapping periods and missing invoices. Warns at 90% of a fee. After Excel/Word render, it **re-reads the generated files** to verify every date matches the form. |
| **Draft → approve workflow** | Generate makes a *draft* that can be regenerated freely. Only **Approve** locks it in and advances the invoice number. The latest invoice can be reopened. Older ones are read-only, since every later invoice depends on them. |
| **Invoice history** | Status, period, totals, attached sub files and report bullets for every past invoice, with one-click PDF access. |
| **Faithful output** | Fills the client's own Excel form and the firm's Word report template, so the layout, fonts and signature stay intact. Merges summary → report → each sub's invoice + report into one PDF. |
| **Portable** | Double-click launchers for macOS and Windows bootstrap a private Python environment. Data never leaves the laptop. |

<table><tr>
<td><img src="docs/screenshots/output-page1-summary.png" alt="Generated summary sheet"></td>
<td><img src="docs/screenshots/output-page2-progress-report.png" alt="Generated progress report"></td>
</tr><tr><td align="center">Page 1: invoice summary sheet</td><td align="center">Page 2: progress report</td></tr></table>

![Invoices list](docs/screenshots/invoices-list.png)

## Architecture

```mermaid
flowchart LR
  UI["Browser form<br/>(web/index.html)"] -- JSON --> API["Flask app<br/>(app.py, localhost only)"]
  API --> ENG["engine/core.py<br/>state · compute · checks · build"]
  ENG -->|read past invoices| FS[("Project folder<br/>Invoice 1..N / Backup")]
  ENG --> RPT["engine/report.py<br/>Word template filling"]
  ENG --> BK{"engine/backends.py"}
  BK -->|macOS / Windows| OFF["Excel + Word<br/>(xlwings, docx2pdf / COM)"]
  BK -->|fallback| LO["LibreOffice (UNO)"]
  ENG -->|pypdf| PDF["Combined invoice PDF"]
```

- **Project folder = database.** Each `Invoice N/` holds the final PDF, a `Backup/` with the editable sources, and `invoice_inputs.json` (the form inputs and approval state). There's no separate store to drift out of sync, and the folder is readable without the tool.
- **Projects are configuration.** `projects/*.yaml` maps the client form's cells, the rows (firm and subs), the report header and sections, and file naming. A new client form is a new YAML file, not new code.
- **Office automation, carefully.**
  - Dates are written as Excel serials, so no time-zone conversion can shift a day.
  - On macOS, the PDFs are rendered inside Excel/Word's sandbox container and moved out. Sandboxed Office can't create files in iCloud folders.
  - The tool never quits an Excel or Word session the user already had open.
- **Fail closed.** Any error (including a post-render date mismatch) removes the partial invoice folder. A half-built package never looks finished.

## Quick start

Requirements: Python 3.10+, and Microsoft Excel + Word (or LibreOffice).

```bash
git clone https://github.com/Crazywy1990/invoice-toolkit.git
```

- **macOS:** double-click `Start Invoice Toolkit (Mac).command`. If Gatekeeper blocks it, run `xattr -dr com.apple.quarantine <folder>`.
- **Windows:** double-click `Start Invoice Toolkit (Windows).bat`.

The first run creates a virtual environment in `~/.invoice-toolkit` (or `%LOCALAPPDATA%\InvoiceToolkit`) and opens `http://127.0.0.1:8765`.

**Demo:** choose `examples/Oak Hollow Alley Invoices` as the project folder. Invoices 1–2 are already approved. Follow [`examples/sample-inputs/Invoice 3`](examples/sample-inputs/Invoice%203/README.md) to make Invoice 3, with one scanned and one text-based sub invoice.

## Adding a project

Copy `projects/oak_hollow.yaml`:

```yaml
summary:
  cells:   {date: O6, invoice_no: [K10], period_from: O10, period_to: Q10}
  fixed:   {C10: "Jordan Ellis, P.E."}            # same text on every invoice
  columns: {total_fee: I, percent: K, earned: M, previous: O, due: Q}
  parts:
    - {key: prime,  row: 16, label: "Prime Consultant", source: amount}
    - {key: survey, row: 18, label: "Subconsultant A (Survey)", source: sub_invoice, inbox: "Sub A - Survey"}
progress_report:
  header:   [{cell: [1, 0], label: "Progress Report Period", value: "{from_mdy}-{to_mdy}"}, ...]
  sections: [Project Management, Public Involvement, ...]
templates:            # only needed for invoice #1
  summary_xls: templates/oak_hollow/Summary Sheet template.xls
  progress_docx: templates/oak_hollow/Progress Report template.docx
```

## Tests

```bash
pip install -r requirements.txt pytest
pytest -q
```

The tests cover carry-forward state, PDF total extraction, reconciliation, the blocking checks and invoice history, all run against the demo project.

## Project layout

```
app.py                 local web server + API
engine/core.py         state, computation, checks, build, approve/reopen, history
engine/report.py       progress-report generation from a Word template
engine/backends.py     Excel/Word (xlwings, docx2pdf) and LibreOffice backends
web/index.html         single-page form (vanilla JS)
projects/*.yaml        per-project configuration
templates/             starter templates for a project's first invoice
examples/              fictional demo project + sample inputs
tests/                 engine tests
```

## Acknowledgements

Built with [Claude Code](https://claude.com/claude-code) as an AI pair programmer.

## License

MIT
