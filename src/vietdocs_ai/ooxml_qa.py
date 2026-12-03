"""Portable OOXML Template-First patcher, NĐ 30/2020 .docx builder, and visual QA.

Zero hardcoded workspace paths or external paid dependencies: works purely with Python
stdlib XML/ZIP, optionally calling LibreOffice / WordCraft / pdftoppm / Pillow+NumPy
or MS Word COM (win32com) when present on the host.
"""

from __future__ import annotations

import argparse
import copy
import json
import os
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NS = {"w": W_NS}

for _prefix, _uri in (
    ("w", W_NS),
    ("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"),
    ("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"),
    ("a", "http://schemas.openxmlformats.org/drawingml/2006/main"),
    ("pic", "http://schemas.openxmlformats.org/drawingml/2006/picture"),
    ("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006"),
    ("w14", "http://schemas.microsoft.com/office/word/2010/wordml"),
    ("w15", "http://schemas.microsoft.com/office/word/2012/wordml"),
):
    ET.register_namespace(_prefix, _uri)


def wtag(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def get_tmp_root() -> Path:
    custom = os.environ.get("VIETDOCS_TMP_DIR")
    p = Path(custom) if custom else Path(tempfile.gettempdir())
    p.mkdir(parents=True, exist_ok=True)
    return p


def read_document_xml(docx_path: Path) -> ET.Element:
    with zipfile.ZipFile(docx_path, "r") as zf:
        return ET.fromstring(zf.read("word/document.xml"))


def read_docx_text(docx_path: Path, max_chars: int = 8000) -> dict[str, Any]:
    """Read structured plain text from paragraphs and tables of a .docx file."""
    root = read_document_xml(docx_path)
    lines: list[str] = []
    body = root.find("w:body", NS)
    if body is not None:
        for child in body:
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "p":
                txt = "".join(t.text or "" for t in child.findall(".//w:t", NS)).strip()
                if txt:
                    lines.append(txt)
            elif tag == "tbl":
                lines.append("[BẢNG]")
                for tr in child.findall("./w:tr", NS):
                    row_cells = [
                        " / ".join(
                            "".join(t.text or "" for t in p.findall(".//w:t", NS)).strip()
                            for p in tc.findall("./w:p", NS)
                            if "".join(t.text or "" for t in p.findall(".//w:t", NS)).strip()
                        )
                        for tc in tr.findall("./w:tc", NS)
                    ]
                    lines.append(" | ".join(row_cells))
    full = "\n".join(lines)
    truncated = len(full) > max_chars
    return {
        "docx": str(docx_path),
        "total_chars": len(full),
        "truncated": truncated,
        "text": full[:max_chars],
    }


def _int_attr(elem: ET.Element | None, attr_name: str, default: int = 0) -> int:
    if elem is None:
        return default
    val = elem.get(wtag(attr_name)) or elem.get(attr_name)
    try:
        return int(val) if val is not None else default
    except ValueError:
        return default


def _cell_vmerge(tc: ET.Element) -> str:
    tc_pr = tc.find("w:tcPr", NS)
    if tc_pr is None:
        return ""
    vm = tc_pr.find("w:vMerge", NS)
    if vm is None:
        return ""
    return vm.get(wtag("val")) or "continue"


def _cell_grid_span(tc: ET.Element) -> int:
    tc_pr = tc.find("w:tcPr", NS)
    if tc_pr is None:
        return 1
    return max(1, _int_attr(tc_pr.find("w:gridSpan", NS), "val", 1))


def _cell_tcw(tc: ET.Element) -> tuple[str, str]:
    tc_pr = tc.find("w:tcPr", NS)
    if tc_pr is None:
        return ("", "")
    tcw = tc_pr.find("w:tcW", NS)
    if tcw is None:
        return ("", "")
    return (tcw.get(wtag("w"), ""), tcw.get(wtag("type"), ""))


def _row_grid_padding(tr: ET.Element) -> tuple[int, int]:
    tr_pr = tr.find("./w:trPr", NS)
    if tr_pr is None:
        return (0, 0)
    gb = _int_attr(tr_pr.find("./w:gridBefore", NS), "val", 0)
    ga = _int_attr(tr_pr.find("./w:gridAfter", NS), "val", 0)
    return (max(0, gb), max(0, ga))


def extract_table_signatures(root: ET.Element) -> list[dict[str, Any]]:
    """Extract lossless structural signatures for every <w:tbl> including ECMA-376 grid padding."""
    tables: list[dict[str, Any]] = []
    for t_idx, tbl in enumerate(root.findall(".//w:tbl", NS)):
        grid_cols = [_int_attr(gc, "w", 0) for gc in tbl.findall("./w:tblGrid/w:gridCol", NS)]
        total_dxa = sum(grid_cols)
        grid_pct = [round((w * 100.0 / total_dxa), 2) if total_dxa else 0.0 for w in grid_cols]
        rows_sig: list[dict[str, Any]] = []
        bad_span_rows: list[int] = []
        vmerge_count = 0
        gridspan_count = 0
        for r_idx, tr in enumerate(tbl.findall("./w:tr", NS)):
            tcs = tr.findall("./w:tc", NS)
            gb, ga = _row_grid_padding(tr)
            col_sum = gb + ga
            cells_sig = []
            for tc in tcs:
                gs = _cell_grid_span(tc)
                vm = _cell_vmerge(tc)
                tcw = _cell_tcw(tc)
                if gs > 1:
                    gridspan_count += 1
                if vm:
                    vmerge_count += 1
                col_sum += gs
                cells_sig.append({"gs": gs, "vm": vm, "tcw": tcw})
            if grid_cols and col_sum != len(grid_cols):
                bad_span_rows.append(r_idx)
            rows_sig.append({"cells": cells_sig, "grid_sum": col_sum})
        tables.append(
            {
                "table_index": t_idx,
                "rows": len(rows_sig),
                "grid_cols": len(grid_cols),
                "grid_dxa": grid_cols,
                "grid_pct": grid_pct,
                "total_dxa": total_dxa,
                "vmerge_cells": vmerge_count,
                "gridspan_cells": gridspan_count,
                "bad_span_rows": bad_span_rows,
                "row_sigs": rows_sig,
            }
        )
    return tables


def compare_table_structures(orig_root: ET.Element, out_root: ET.Element) -> dict[str, Any]:
    """Compare gridCol, tcW, vMerge, and gridSpan counts between two OOXML documents."""
    orig_sigs = extract_table_signatures(orig_root)
    out_sigs = extract_table_signatures(out_root)
    grid_diffs = tcw_diffs = vmerge_diffs = gridspan_diffs = 0
    details: list[str] = []

    if len(orig_sigs) != len(out_sigs):
        details.append(f"table_count mismatch: {len(orig_sigs)} != {len(out_sigs)}")
    for idx, (ot, nt) in enumerate(zip(orig_sigs, out_sigs)):
        if ot["grid_dxa"] != nt["grid_dxa"]:
            grid_diffs += 1
            details.append(f"T{idx} tblGrid changed")
        for orow, nrow in zip(ot["row_sigs"], nt["row_sigs"]):
            for oc, nc in zip(orow["cells"], nrow["cells"]):
                if oc["tcw"] != nc["tcw"]:
                    tcw_diffs += 1
                if oc["vm"] != nc["vm"]:
                    vmerge_diffs += 1
                if oc["gs"] != nc["gs"]:
                    gridspan_diffs += 1

    return {
        "tables": len(out_sigs),
        "grid_diffs": grid_diffs,
        "tcw_diffs": tcw_diffs,
        "vmerge_diffs": vmerge_diffs,
        "gridspan_diffs": gridspan_diffs,
        "bad_span_tables": [t["table_index"] for t in out_sigs if t["bad_span_rows"]],
        "details": details,
    }


def _set_paragraph_text(p: ET.Element, text: str, template_rpr: ET.Element | None) -> None:
    p_pr = p.find("w:pPr", NS)
    first_r = p.find("w:r", NS)
    r_pr = (
        copy.deepcopy(first_r.find("w:rPr", NS))
        if first_r is not None and first_r.find("w:rPr", NS) is not None
        else copy.deepcopy(template_rpr)
    )
    for child in list(p):
        if child is not p_pr:
            p.remove(child)

    run = ET.Element(wtag("r"))
    if r_pr is not None:
        run.append(r_pr)
    parts = text.replace("\r\n", "\n").split("\n")
    for idx, seg in enumerate(parts):
        if idx > 0:
            run.append(ET.Element(wtag("br")))
        wt = ET.Element(wtag("t"))
        if seg.startswith(" ") or seg.endswith(" ") or "  " in seg:
            wt.set(f"{{{XML_NS}}}space", "preserve")
        wt.text = seg
        run.append(wt)
    p.append(run)


def _replace_cell_lines(tc: ET.Element, lines: list[str], template_para_idx: int = -1) -> None:
    paras = tc.findall("./w:p", NS)
    if not paras:
        paras = [ET.SubElement(tc, wtag("p"))]

    tmpl_p = paras[template_para_idx] if -len(paras) <= template_para_idx < len(paras) else paras[-1]
    tmpl_ppr = tmpl_p.find("w:pPr", NS)
    tmpl_r = tmpl_p.find("w:r", NS)
    tmpl_rpr = tmpl_r.find("w:rPr", NS) if tmpl_r is not None else None
    lines = lines or [""]

    for idx, text in enumerate(lines):
        if idx < len(paras):
            _set_paragraph_text(paras[idx], text, tmpl_rpr)
        else:
            new_p = ET.Element(wtag("p"))
            if tmpl_ppr is not None:
                new_p.append(copy.deepcopy(tmpl_ppr))
            _set_paragraph_text(new_p, text, tmpl_rpr)
            tc.append(new_p)

    for extra_p in paras[len(lines):]:
        tc.remove(extra_p)


def _replace_placeholders_in_para(p: ET.Element, replacements: dict[str, str]) -> int:
    runs = p.findall("./w:r", NS)
    if not runs:
        return 0
    full_text = "".join("".join(t.text or "" for t in r.findall("w:t", NS)) for r in runs)
    updated = full_text
    hits = 0
    for needle, repl in replacements.items():
        if needle in updated:
            hits += updated.count(needle)
            updated = updated.replace(needle, repl)
    if hits == 0:
        return 0
    _set_paragraph_text(p, updated, runs[0].find("w:rPr", NS))
    return hits


def patch_docx(template_path: Path, spec: dict[str, Any], out_path: Path) -> dict[str, Any]:
    """Patch OOXML table cells/placeholders in place while asserting zero layout drift."""
    with zipfile.ZipFile(template_path, "r") as zf:
        entries = [(info, zf.read(info.filename)) for info in zf.infolist()]

    doc_raw = dict((i.filename, d) for i, d in entries)["word/document.xml"]
    orig_root = ET.fromstring(doc_raw)
    root = ET.fromstring(doc_raw)
    tables = root.findall(".//w:tbl", NS)

    cell_ops = 0
    for op in spec.get("cells", []):
        ti, ri, ci = int(op["table"]), int(op["row"]), int(op["col"])
        if ti >= len(tables):
            raise IndexError(f"Table index {ti} out of range ({len(tables)} tables)")
        trs = tables[ti].findall("./w:tr", NS)
        if ri >= len(trs):
            raise IndexError(f"Row index {ri} out of range in table {ti}")
        tcs = trs[ri].findall("./w:tc", NS)
        if ci >= len(tcs):
            raise IndexError(f"Cell index {ci} out of range in T{ti}R{ri}")
        lines = [str(x) for x in op.get("lines", [])]
        _replace_cell_lines(tcs[ci], lines, int(op.get("template_para_idx", -1)))
        cell_ops += 1

    replacements = {str(k): str(v) for k, v in spec.get("replacements", {}).items()}
    placeholder_hits = 0
    if replacements:
        for p in root.findall(".//w:p", NS):
            placeholder_hits += _replace_placeholders_in_para(p, replacements)

    forbidden = [str(x) for x in spec.get("forbidden_terms", [])]
    leaks: list[str] = []
    if forbidden:
        all_text = "".join(t.text or "" for t in root.findall(".//w:t", NS)).lower()
        leaks = [term for term in forbidden if term.lower() in all_text]

    struct_diff = compare_table_structures(orig_root, root)
    new_xml = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for info, data in entries:
            payload = new_xml if info.filename == "word/document.xml" else data
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = info.compress_type
            zi.external_attr = info.external_attr
            zout.writestr(zi, payload)

    ok = (
        struct_diff["grid_diffs"] == 0
        and struct_diff["tcw_diffs"] == 0
        and struct_diff["vmerge_diffs"] == 0
        and struct_diff["gridspan_diffs"] == 0
        and not struct_diff["bad_span_tables"]
        and not leaks
    )
    return {
        "status": "PASS" if ok else "FAIL",
        "out_docx": str(out_path),
        "bytes": out_path.stat().st_size,
        "cell_ops": cell_ops,
        "placeholder_hits": placeholder_hits,
        "stale_leaks": leaks,
        **struct_diff,
    }


def _make_run_elem(text: str, *, bold: bool = False, size_pt: int = 13, font: str = "Times New Roman") -> ET.Element:
    r = ET.Element(wtag("r"))
    rpr = ET.SubElement(r, wtag("rPr"))
    rf = ET.SubElement(rpr, wtag("rFonts"))
    rf.set(wtag("ascii"), font)
    rf.set(wtag("hAnsi"), font)
    rf.set(wtag("cs"), font)
    if bold:
        ET.SubElement(rpr, wtag("b"))
    sz = ET.SubElement(rpr, wtag("sz"))
    sz.set(wtag("val"), str(size_pt * 2))
    szcs = ET.SubElement(rpr, wtag("szCs"))
    szcs.set(wtag("val"), str(size_pt * 2))
    wt = ET.SubElement(r, wtag("t"))
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        wt.set(f"{{{XML_NS}}}space", "preserve")
    wt.text = text
    return r


def _make_para_elem(
    text: str,
    *,
    align: str = "both",
    bold: bool = False,
    size_pt: int = 13,
    space_after_pt: int = 6,
    line_mult: float = 1.25,
) -> ET.Element:
    p = ET.Element(wtag("p"))
    ppr = ET.SubElement(p, wtag("pPr"))
    jc = ET.SubElement(ppr, wtag("jc"))
    jc.set(wtag("val"), align)
    sp = ET.SubElement(ppr, wtag("spacing"))
    sp.set(wtag("after"), str(int(space_after_pt * 20)))
    sp.set(wtag("line"), str(int(line_mult * 240)))
    sp.set(wtag("lineRule"), "auto")
    p.append(_make_run_elem(text, bold=bold, size_pt=size_pt))
    return p


def create_vn_docx(
    out_path: Path,
    *,
    title: str,
    paragraphs: list[str],
    official_header: bool = True,
    table_rows: list[list[str]] | None = None,
    landscape: bool = False,
) -> dict[str, Any]:
    """Create a standalone A4 Nghị định 30/2020/NĐ-CP compliant .docx using zero external packages."""
    doc = ET.Element(wtag("document"))
    body = ET.SubElement(doc, wtag("body"))

    # A4 portrait: 11906 x 16838 dxa; margins top/bottom 20mm (1134), left 30mm (1701), right 15mm (851)
    pg_w, pg_h = (16838, 11906) if landscape else (11906, 16838)
    m_top, m_bot, m_left, m_right = (851, 851, 1134, 851) if landscape else (1134, 1134, 1701, 851)
    content_w = pg_w - m_left - m_right

    if official_header:
        hdr_tbl = ET.SubElement(body, wtag("tbl"))
        tbl_pr = ET.SubElement(hdr_tbl, wtag("tblPr"))
        tw = ET.SubElement(tbl_pr, wtag("tblW"))
        tw.set(wtag("w"), str(content_w))
        tw.set(wtag("type"), "dxa")
        grid = ET.SubElement(hdr_tbl, wtag("tblGrid"))
        c1_w = int(content_w * 0.40)
        c2_w = content_w - c1_w
        for cw in (c1_w, c2_w):
            gc = ET.SubElement(grid, wtag("gridCol"))
            gc.set(wtag("w"), str(cw))
        tr = ET.SubElement(hdr_tbl, wtag("tr"))
        for cw, lines in (
            (c1_w, [("CƠ QUAN CHỦ QUẢN", False, 12), ("ĐƠN VỊ BAN HÀNH", True, 12)]),
            (c2_w, [("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", True, 12), ("Độc lập - Tự do - Hạnh phúc", True, 13)]),
        ):
            tc = ET.SubElement(tr, wtag("tc"))
            tcpr = ET.SubElement(tc, wtag("tcPr"))
            tcw = ET.SubElement(tcpr, wtag("tcW"))
            tcw.set(wtag("w"), str(cw))
            tcw.set(wtag("type"), "dxa")
            for txt, bld, spt in lines:
                tc.append(_make_para_elem(txt, align="center", bold=bld, size_pt=spt, space_after_pt=2, line_mult=1.15))

    if title.strip():
        body.append(_make_para_elem(title.strip(), align="center", bold=True, size_pt=14, space_after_pt=10))

    for para in paragraphs:
        body.append(_make_para_elem(str(para), align="both", bold=False, size_pt=13, space_after_pt=6))

    if table_rows:
        ncols = max(len(r) for r in table_rows)
        if ncols > 0:
            tbl = ET.SubElement(body, wtag("tbl"))
            tbl_pr = ET.SubElement(tbl, wtag("tblPr"))
            tw = ET.SubElement(tbl_pr, wtag("tblW"))
            tw.set(wtag("w"), str(content_w))
            tw.set(wtag("type"), "dxa")
            borders = ET.SubElement(tbl_pr, wtag("tblBorders"))
            for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
                b = ET.SubElement(borders, wtag(side))
                b.set(wtag("val"), "single")
                b.set(wtag("sz"), "4")
                b.set(wtag("space"), "0")
                b.set(wtag("color"), "000000")
            grid = ET.SubElement(tbl, wtag("tblGrid"))
            col_w = content_w // ncols
            col_widths = [col_w] * (ncols - 1) + [content_w - col_w * (ncols - 1)]
            for cw in col_widths:
                gc = ET.SubElement(grid, wtag("gridCol"))
                gc.set(wtag("w"), str(cw))
            for r_idx, row in enumerate(table_rows):
                tr = ET.SubElement(tbl, wtag("tr"))
                if r_idx == 0:
                    tr_pr = ET.SubElement(tr, wtag("trPr"))
                    ET.SubElement(tr_pr, wtag("tblHeader"))
                for c_idx in range(ncols):
                    val = str(row[c_idx]) if c_idx < len(row) else ""
                    tc = ET.SubElement(tr, wtag("tc"))
                    tcpr = ET.SubElement(tc, wtag("tcPr"))
                    tcw = ET.SubElement(tcpr, wtag("tcW"))
                    tcw.set(wtag("w"), str(col_widths[c_idx]))
                    tcw.set(wtag("type"), "dxa")
                    tc.append(_make_para_elem(val, align="center" if r_idx == 0 else "left", bold=(r_idx == 0), size_pt=12, space_after_pt=3))

    sect = ET.SubElement(body, wtag("sectPr"))
    pgsz = ET.SubElement(sect, wtag("pgSz"))
    pgsz.set(wtag("w"), str(pg_w))
    pgsz.set(wtag("h"), str(pg_h))
    if landscape:
        pgsz.set(wtag("orient"), "landscape")
    pgmar = ET.SubElement(sect, wtag("pgMar"))
    pgmar.set(wtag("top"), str(m_top))
    pgmar.set(wtag("bottom"), str(m_bot))
    pgmar.set(wtag("left"), str(m_left))
    pgmar.set(wtag("right"), str(m_right))

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types.encode("utf-8"))
        zf.writestr("_rels/.rels", rels.encode("utf-8"))
        zf.writestr("word/document.xml", ET.tostring(doc, encoding="utf-8", xml_declaration=True))

    sigs = extract_table_signatures(doc)
    return {
        "status": "PASS",
        "out_docx": str(out_path),
        "bytes": out_path.stat().st_size,
        "paper": "A4-landscape" if landscape else "A4-portrait",
        "tables": len(sigs),
        "paragraphs": len(paragraphs),
    }


def _word_com_available() -> bool:
    try:
        import win32com.client  # type: ignore  # noqa: F401
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"):
            return True
    except Exception:
        return False


def _export_pdf_via_word_com(docx_path: Path, pdf_path: Path) -> dict[str, Any]:
    import win32com.client  # type: ignore

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    doc = None
    try:
        doc = word.Documents.Open(str(docx_path.resolve()), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False)
        doc.Repaginate()
        pages = int(doc.ComputeStatistics(2))
        doc.ExportAsFixedFormat(OutputFileName=str(pdf_path.resolve()), ExportFormat=17, OpenAfterExport=False, OptimizeFor=0)
        return {"engine": "ms-word-com", "pages": pages}
    finally:
        if doc is not None:
            doc.Close(SaveChanges=False)
        word.Quit(SaveChanges=False)


def _run_subprocess(args: list[str], timeout_sec: int = 240) -> subprocess.CompletedProcess[str]:
    return subprocess.run(args, stdin=subprocess.DEVNULL, capture_output=True, text=True, check=False, timeout=timeout_sec)


def _export_pdf_libreoffice(docx_path: Path, out_pdf: Path, work_dir: Path, subdir: str = "lo_out") -> dict[str, Any]:
    staged_in = work_dir / f"{subdir}_{docx_path.name}"
    shutil.copy2(docx_path, staged_in)
    pdf_dir = work_dir / subdir
    pdf_dir.mkdir(parents=True, exist_ok=True)

    wrapper = os.environ.get("VIETDOCS_LIBREOFFICE_CMD")
    if wrapper and Path(wrapper).exists():
        res = _run_subprocess([wrapper, "pdf", str(staged_in), str(pdf_dir)])
    else:
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            raise RuntimeError("No LibreOffice binary found (set VIETDOCS_LIBREOFFICE_CMD or install soffice on PATH).")
        prof_dir = work_dir / f"lo_prof_{subdir}"
        prof_dir.mkdir(parents=True, exist_ok=True)
        res = _run_subprocess(
            [
                soffice,
                "--headless",
                "--invisible",
                "--nodefault",
                "--nolockcheck",
                "--nologo",
                "--norestore",
                f"-env:UserInstallation={prof_dir.as_uri()}",
                "--convert-to",
                "pdf",
                "--outdir",
                str(pdf_dir),
                str(staged_in),
            ]
        )

    produced = pdf_dir / f"{staged_in.stem}.pdf"
    if res.returncode != 0 or not produced.exists():
        raise RuntimeError(f"LibreOffice PDF export failed (rc={res.returncode}): {res.stderr or res.stdout}")
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(produced, out_pdf)
    return {"engine": "libreoffice"}


def _render_pdf_pages(pdf_path: Path, png_dir: Path, pages_arg: str, width: int = 1240) -> list[Path]:
    png_dir.mkdir(parents=True, exist_ok=True)
    pdf_anh = os.environ.get("VIETDOCS_PDF_ANH_CMD")
    if pdf_anh and Path(pdf_anh).exists():
        page_flags = ["-All"] if pages_arg.lower() == "all" else ["-Page", pages_arg]
        res = _run_subprocess([pdf_anh, str(pdf_path), *page_flags, "-Width", str(width), "-Out", str(png_dir)])
        if res.returncode != 0:
            raise RuntimeError(f"pdf-anh failed (rc={res.returncode}): {res.stderr or res.stdout}")
    else:
        pdftoppm = shutil.which("pdftoppm")
        if not pdftoppm:
            return []
        res = _run_subprocess([pdftoppm, "-png", "-r", "120", str(pdf_path), str(png_dir / pdf_path.stem)])
        if res.returncode != 0:
            raise RuntimeError(f"pdftoppm failed (rc={res.returncode}): {res.stderr or res.stdout}")
    return sorted(png_dir.glob("*.png"), key=lambda p: p.name)


def _analyze_rendered_pngs(pngs: list[Path], baseline_pngs: list[Path] | None = None) -> dict[str, Any]:
    if not pngs:
        return {"rendered_pages": 0, "note": "No PDF-to-PNG renderer available on host."}
    try:
        import numpy as np  # type: ignore
        from PIL import Image  # type: ignore
    except ImportError:
        return {"rendered_pages": len(pngs), "note": "Install vietdocs-ai[qa] (Pillow+NumPy) for ink/diff analysis."}

    blank_pages: list[str] = []
    ink_ratios: list[dict[str, Any]] = []
    for p in pngs:
        arr = np.asarray(Image.open(p).convert("L"))
        ink = float((arr < 245).mean())
        ink_ratios.append({"page": p.name, "ink_ratio": round(ink, 5)})
        if ink < 0.004:
            blank_pages.append(p.name)

    diff_stats: list[dict[str, Any]] = []
    if baseline_pngs:
        for bp, npg in zip(baseline_pngs, pngs):
            a = np.asarray(Image.open(bp).convert("L"), dtype=np.int16)
            b = np.asarray(Image.open(npg).convert("L"), dtype=np.int16)
            if a.shape != b.shape:
                diff_stats.append({"page": npg.name, "size_mismatch": True})
            else:
                diff_stats.append({"page": npg.name, "mae_0_255": round(float(np.mean(np.abs(a - b))), 2)})

    return {
        "rendered_pages": len(pngs),
        "blank_or_near_blank_pages": blank_pages,
        "ink_samples": ink_ratios[:8],
        "baseline_diff": diff_stats[:8],
    }


def verify_docx(
    docx_path: Path,
    baseline_path: Path | None = None,
    pdf_out: Path | None = None,
    png_dir: Path | None = None,
    pages_arg: str = "1",
    use_word: str = "auto",
) -> dict[str, Any]:
    """Verify OOXML invariants, export PDF, render PNGs, and run visual QA."""
    out_root = read_document_xml(docx_path)
    sigs = extract_table_signatures(out_root)
    bad_tables = [t["table_index"] for t in sigs if t["bad_span_rows"]]

    with tempfile.TemporaryDirectory(prefix="ooxml_qa_", dir=get_tmp_root()) as td:
        tdir = Path(td)
        target_pdf = pdf_out or (tdir / f"{docx_path.stem}.pdf")
        target_png_dir = png_dir or (tdir / "pages")

        word_ready = _word_com_available()
        if use_word == "require" and not word_ready:
            raise RuntimeError("MS Word COM (Word.Application) requested but Office/Word is not installed.")
        if (use_word == "require") or (use_word == "auto" and word_ready):
            export_meta = _export_pdf_via_word_com(docx_path, target_pdf)
        else:
            export_meta = _export_pdf_libreoffice(docx_path, target_pdf, tdir, subdir="lo_out")

        pngs = _render_pdf_pages(target_pdf, target_png_dir, pages_arg)
        base_pngs: list[Path] | None = None
        struct_diff: dict[str, Any] | None = None
        if baseline_path is not None:
            struct_diff = compare_table_structures(read_document_xml(baseline_path), out_root)
            base_pdf = tdir / "baseline.pdf"
            _export_pdf_libreoffice(baseline_path, base_pdf, tdir, subdir="lo_base")
            base_pngs = _render_pdf_pages(base_pdf, tdir / "base_pages", pages_arg)

        visual = _analyze_rendered_pngs(pngs, base_pngs)
        status = "PASS"
        if bad_tables or (struct_diff and (struct_diff["grid_diffs"] or struct_diff["vmerge_diffs"] or struct_diff["gridspan_diffs"])):
            status = "FAIL"
        elif visual.get("blank_or_near_blank_pages"):
            status = "WARN"

        return {
            "status": status,
            "docx": str(docx_path),
            "ms_word_installed": word_ready,
            "export": export_meta,
            "pdf": str(target_pdf) if pdf_out else None,
            "png_dir": str(target_png_dir) if png_dir else None,
            "tables_summary": [
                {
                    "table": t["table_index"],
                    "rows": t["rows"],
                    "grid_cols": t["grid_cols"],
                    "grid_pct": t["grid_pct"],
                    "vmerge_cells": t["vmerge_cells"],
                    "bad_span_rows": t["bad_span_rows"],
                }
                for t in sigs
            ],
            "struct_diff": struct_diff,
            "visual_qa": visual,
        }


def _build_synthetic_docx(target: Path) -> None:
    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
    document = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>{{</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>TITLE</w:t></w:r><w:r><w:t>}}</w:t></w:r></w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9000" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>
          <w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>
          <w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>
          <w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>
          <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>
          <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="4500"/><w:gridCol w:w="3000"/></w:tblGrid>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>Khu vuc</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Header gop</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/><w:vMerge/></w:tcPr><w:p/></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:color w:val="EE0000"/></w:rPr><w:t>OLD_CELL</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Cot 3</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
  </w:body>
</w:document>"""
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types.encode("utf-8"))
        zf.writestr("_rels/.rels", rels.encode("utf-8"))
        zf.writestr("word/document.xml", document.encode("utf-8"))


def run_selftest(*, skip_pdf: bool = False) -> dict[str, Any]:
    """Run deterministic self-test (set skip_pdf=True for instant structural CI check)."""
    with tempfile.TemporaryDirectory(prefix="ooxml_qa_self_", dir=get_tmp_root()) as td:
        tdir = Path(td)
        orig = tdir / "orig.docx"
        out = tdir / "patched.docx"
        created = tdir / "created.docx"
        _build_synthetic_docx(orig)

        spec = {
            "cells": [{"table": 0, "row": 1, "col": 1, "lines": ["Ke hoach moi", "Dong thu hai"]}],
            "replacements": {"{{TITLE}}": "Giao an Tieng Viet"},
            "forbidden_terms": ["OLD_CELL"],
        }
        patch_res = patch_docx(orig, spec, out)
        patched_xml = read_document_xml(out)
        color_kept = any(c.get(wtag("val")) == "EE0000" for c in patched_xml.findall(".//w:tbl//w:color", NS))
        all_txt = "".join(t.text or "" for t in patched_xml.findall(".//w:t", NS))
        split_ok = "Giao an Tieng Viet" in all_txt and "{{TITLE}}" not in all_txt

        create_res = create_vn_docx(
            created,
            title="THÔNG BÁO MẪU",
            paragraphs=["Kính gửi các đơn vị liên quan."],
            table_rows=[["STT", "Nội dung"], ["1", "Kiểm thử"]],
        )
        ver_res: dict[str, Any] | None = None
        if not skip_pdf:
            ver_res = verify_docx(out, None, None, None, "1", "off")

        passed = (
            patch_res["status"] == "PASS"
            and patch_res["grid_diffs"] == 0
            and color_kept
            and split_ok
            and create_res["status"] == "PASS"
            and (skip_pdf or (ver_res is not None and ver_res["status"] == "PASS"))
        )
        return {
            "selftest": "PASS" if passed else "FAIL",
            "color_EE0000_preserved": color_kept,
            "split_run_replaced": split_ok,
            "patch": patch_res,
            "create": create_res,
            "verify": ver_res,
        }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="vietdocs-ooxml", description="VietDocs OOXML template-first patcher & visual QA.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_ins = sub.add_parser("inspect")
    p_ins.add_argument("docx", type=Path)

    p_pat = sub.add_parser("patch")
    p_pat.add_argument("template", type=Path)
    p_pat.add_argument("spec", type=Path)
    p_pat.add_argument("out", type=Path)

    p_ver = sub.add_parser("verify")
    p_ver.add_argument("docx", type=Path)
    p_ver.add_argument("--baseline", type=Path, default=None)
    p_ver.add_argument("--pdf-out", type=Path, default=None)
    p_ver.add_argument("--png-dir", type=Path, default=None)
    p_ver.add_argument("--pages", default="1")
    p_ver.add_argument("--use-word", choices=("auto", "off", "require"), default="auto")

    p_self = sub.add_parser("selftest")
    p_self.add_argument("--fast", action="store_true", help="Run structural checks without slow LibreOffice PDF step.")

    args = parser.parse_args(argv)
    if args.cmd == "inspect":
        sigs = extract_table_signatures(read_document_xml(args.docx))
        out = [
            {
                "table": t["table_index"],
                "rows": t["rows"],
                "grid_cols": t["grid_cols"],
                "grid_dxa": t["grid_dxa"],
                "grid_pct": t["grid_pct"],
                "vmerge_cells": t["vmerge_cells"],
                "gridspan_cells": t["gridspan_cells"],
                "bad_span_rows": t["bad_span_rows"],
            }
            for t in sigs
        ]
        print(json.dumps({"docx": str(args.docx), "tables": out}, ensure_ascii=False, indent=2))
        return 0 if not any(t["bad_span_rows"] for t in out) else 1
    if args.cmd == "patch":
        res = patch_docx(args.template, json.loads(args.spec.read_text(encoding="utf-8")), args.out)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["status"] == "PASS" else 1
    if args.cmd == "verify":
        res = verify_docx(args.docx, args.baseline, args.pdf_out, args.png_dir, args.pages, args.use_word)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["status"] in ("PASS", "WARN") else 1
    if args.cmd == "selftest":
        res = run_selftest(skip_pdf=args.fast)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["selftest"] == "PASS" else 1
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
