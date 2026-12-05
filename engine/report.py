"""Build the monthly progress report from the previous report (.docx) used as template."""
from __future__ import annotations

import copy
from pathlib import Path

import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _num_id(p) -> int | None:
    ppr = p.pPr
    if ppr is None or ppr.numPr is None or ppr.numPr.numId is None:
        return None
    return int(ppr.numPr.numId.val)


def _set_text(p, text: str):
    """Replace paragraph text, keeping the first run's formatting."""
    runs = p.findall(f"{W}r")
    if not runs:
        r = OxmlElement("w:r")
        p.append(r)
        runs = [r]
    first = runs[0]
    for r in runs[1:]:
        p.remove(r)
    for child in list(first):
        if child.tag in (f"{W}t", f"{W}tab", f"{W}br"):
            first.remove(child)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    first.append(t)


def _set_num_id(p, num_id: int):
    p.pPr.numPr.numId.val = num_id


def _new_restarting_num(document, like_num_id: int) -> int:
    """Create a new list instance sharing the same look as like_num_id, restarting at 1 (a.)."""
    numbering = document.part.numbering_part.element
    src = None
    for n in numbering.findall(f"{W}num"):
        if int(n.get(qn("w:numId"))) == like_num_id:
            src = n
            break
    abstract = src.find(f"{W}abstractNumId").get(qn("w:val"))
    new_id = max(int(n.get(qn("w:numId"))) for n in numbering.findall(f"{W}num")) + 1
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(new_id))
    a = OxmlElement("w:abstractNumId")
    a.set(qn("w:val"), abstract)
    num.append(a)
    ov = OxmlElement("w:lvlOverride")
    ov.set(qn("w:ilvl"), "0")
    so = OxmlElement("w:startOverride")
    so.set(qn("w:val"), "1")
    ov.append(so)
    num.append(ov)
    numbering.append(num)
    return new_id


def _simplify_footer_fields(document):
    """Corporate letter templates often put nested IF/FILENAME fields in the footer, which only Word
    evaluates as intended. Keep fields that start with PAGE (as a plain page number) and drop the
    rest (IF ... FILENAME, IF PAGE = 1 "" "...", etc.), which print nothing on a one-page report."""
    for section in document.sections:
        for footer in (section.footer, section.first_page_footer, section.even_page_footer):
            for p in footer._element.iter(f"{W}p"):
                runs = p.findall(f"{W}r")
                if not any(r.find(f"{W}fldChar") is not None for r in runs) and p.find(f"{W}fldSimple") is None:
                    continue
                toks = [(x.text or "").strip().lower() for x in p.iter(f"{W}instrText") if (x.text or "").strip()]
                toks += [(fs.get(qn("w:instr")) or "").strip().lower() for fs in p.iter(f"{W}fldSimple")]
                starts_with_page = bool(toks) and toks[0].split()[0] == "page"
                depth, keep_rpr = 0, None
                for r in runs:
                    fc = r.find(f"{W}fldChar")
                    in_field = depth > 0 or fc is not None
                    if fc is not None:
                        t = fc.get(qn("w:fldCharType"))
                        depth += 1 if t == "begin" else -1 if t == "end" else 0
                    if in_field:
                        if keep_rpr is None and r.find(f"{W}rPr") is not None:
                            keep_rpr = copy.deepcopy(r.find(f"{W}rPr"))
                        p.remove(r)
                for fs in list(p.iter(f"{W}fldSimple")):
                    fs.getparent().remove(fs)
                if not starts_with_page:
                    continue
                r = OxmlElement("w:r")
                if keep_rpr is not None:
                    r.append(keep_rpr)
                t = OxmlElement("w:t")
                t.text = "1"
                r.append(t)
                fld = OxmlElement("w:fldSimple")
                fld.set(qn("w:instr"), " PAGE ")
                fld.append(r)
                p.append(fld)


def _set_col_widths(tbl, widths: list[int]):
    """Twips for the first len(widths) grid columns (keeps LibreOffice from wrapping labels)."""
    grid = tbl._tbl.tblGrid.findall(f"{W}gridCol")
    old = [int(g.get(qn("w:w"))) for g in grid]
    for g, w in zip(grid, widths):
        g.set(qn("w:w"), str(w))
    for tc in tbl._tbl.iter(f"{W}tc"):
        tcw = tc.tcPr.find(f"{W}tcW") if tc.tcPr is not None else None
        if tcw is not None and tcw.get(qn("w:w")) and int(tcw.get(qn("w:w"))) in old[:len(widths)]:
            tcw.set(qn("w:w"), str(widths[old.index(int(tcw.get(qn("w:w"))))]))


def build_report(template: Path, out: Path, header: list[dict], sections: list[str],
                 items: dict[str, list[str]], ctx: dict, col_widths: list[int] | None = None):
    d = docx.Document(str(template))
    if col_widths:
        _set_col_widths(d.tables[0], col_widths)

    # ---- header table
    tbl = d.tables[0]
    for h in header:
        r, c = h["cell"]
        cell = tbl.rows[r].cells[c]
        paras = cell.paragraphs
        value = h["value"].format(**ctx)
        if len(paras) >= 2:
            _set_text(paras[-1]._p, value)
        else:  # label and value in one paragraph separated by a line break
            _set_text(paras[0]._p, f"{h['label']}\n{value}")

    # ---- body: collect numbered paragraphs (old content) and pick templates
    body = d.element.body
    numbered = [p for p in body.iterchildren(f"{W}p") if _num_id(p)]
    heading_tpl = next(p for p in numbered if d.styles and p.pPr.pStyle is not None
                       and "ListParagraph" in p.pPr.pStyle.val.replace(" ", ""))
    heading_num = _num_id(heading_tpl)
    idx = numbered.index(heading_tpl)
    bullet_tpl = numbered[idx + 1]
    bullet_like = _num_id(bullet_tpl)
    anchor = heading_tpl.getprevious()
    heading_tpl, bullet_tpl = copy.deepcopy(heading_tpl), copy.deepcopy(bullet_tpl)
    for p in numbered:
        body.remove(p)

    insert_after = anchor
    for sec in sections:
        h = copy.deepcopy(heading_tpl)
        _set_text(h, sec)
        _set_num_id(h, heading_num)        # all headings in ONE list -> 1..8
        insert_after.addnext(h)
        insert_after = h
        bullets = items.get(sec) or ["N/A"]
        nid = _new_restarting_num(d, bullet_like)  # a., b., c. restart per section
        for b in bullets:
            bp = copy.deepcopy(bullet_tpl)
            _set_text(bp, b)
            _set_num_id(bp, nid)
            insert_after.addnext(bp)
            insert_after = bp

    _simplify_footer_fields(d)
    out.parent.mkdir(parents=True, exist_ok=True)
    d.save(str(out))
