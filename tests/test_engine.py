"""Engine tests on the bundled demo project (no Excel/Word needed)."""
import shutil
import sys
from datetime import date
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from engine import core  # noqa: E402

EXAMPLE = ROOT / "examples" / "Oak Hollow Alley Invoices"
INPUTS = ROOT / "examples" / "sample-inputs" / "Invoice 3"


@pytest.fixture
def project(tmp_path):
    cfg = core.load_project(ROOT / "projects" / "oak_hollow.yaml")
    root = tmp_path / "invoices"
    shutil.copytree(EXAMPLE, root)
    return cfg, root


def drop_subs(cfg, root):
    for part in cfg["summary"]["parts"]:
        if part.get("inbox"):
            dst = core.sub_folder(root, part)
            dst.mkdir(parents=True, exist_ok=True)
            for f in (INPUTS / part["inbox"]).glob("*.pdf"):
                shutil.copy2(f, dst / f.name)


def draft_for(cfg, root, st, **kw):
    d = core.load_draft(cfg, root, st)
    d.update({"date": "2026-04-03", "prime_due": "16,310.25", **kw})
    return d


def test_state_carries_previous_billings(project):
    cfg, root = project
    st = core.read_state(cfg, root)
    assert st.n == 3
    assert st.previous == {"prime": 40565.50, "survey": 7450.00, "geotech": 6980.00}
    assert (st.period_from, st.period_to) == (date(2026, 2, 28), date(2026, 3, 27))
    assert st.last_items["Project Management"]          # last invoice's bullets pre-fill the form


def test_text_pdf_total_is_read_and_scan_needs_typing(project):
    cfg, root = project
    drop_subs(cfg, root)
    st = core.read_state(cfg, root)
    c = core.compute(cfg, root, st, draft_for(cfg, root, st))
    assert any("scan" in e for e in c["errors"])           # Sub A invoice is image-only
    c = core.compute(cfg, root, st, draft_for(cfg, root, st, sub_amounts={"survey": "5300"}))
    assert c["errors"] == []
    assert c["due"] == {"prime": 16310.25, "survey": 5300.00, "geotech": 4215.75}
    assert round(c["totals"]["due"], 2) == 25826.00


def test_typed_amount_must_match_pdf(project):
    cfg, root = project
    drop_subs(cfg, root)
    st = core.read_state(cfg, root)
    c = core.compute(cfg, root, st, draft_for(cfg, root, st, sub_amounts={"survey": "5300", "geotech": "4000"}))
    assert any("doesn't match" in e for e in c["errors"])


def test_overlapping_period_and_overbilling_are_blocked(project):
    cfg, root = project
    st = core.read_state(cfg, root)
    d = draft_for(cfg, root, st, period_from="2026-02-20", prime_due="999999")
    errs = " ".join(core.compute(cfg, root, st, d)["errors"])
    assert "Period starts" in errs and "exceed the total fee" in errs


def test_no_sub_files_means_dash(project):
    cfg, root = project
    st = core.read_state(cfg, root)
    c = core.compute(cfg, root, st, draft_for(cfg, root, st))
    assert c["due"]["survey"] == 0 and c["due"]["geotech"] == 0
    assert core.money(0) == "-"


def test_history_lists_approved_invoices(project):
    cfg, root = project
    h = core.history(cfg, root)
    assert [x["n"] for x in h] == [2, 1]
    assert all(x["status"] == "approved" for x in h)
    assert h[0]["due_total"] == 25905.50
