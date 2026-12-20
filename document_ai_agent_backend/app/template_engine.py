from __future__ import annotations

import logging
import re
from copy import copy
from pathlib import Path
from typing import Any, Optional
from xml.sax.saxutils import escape

import fitz  # PyMuPDF
import pdfplumber
from docx import Document
from docx.shared import Pt as DocxPt
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from pptx import Presentation
from reportlab.lib import colors as rl_colors
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch as rl_inch
from reportlab.platypus import HRFlowable, ListFlowable, ListItem, Paragraph, SimpleDocTemplate

from app.file_utils import allocate_path, safe_stem
from app.tools import _NumberedPDFCanvas

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Shared Helpers
# ---------------------------------------------------------------------------

def detect_template_format(filename: str) -> str:
    """Extract and validate supported template format from filename."""
    ext = Path(filename or "").suffix.lower().lstrip(".")
    if ext not in {"pptx", "pdf", "docx", "xlsx"}:
        raise ValueError(
            f"Unsupported template format '.{ext or 'unknown'}'. Supported formats: PPTX, PDF, DOCX, XLSX."
        )
    return ext


def _replace_text_in_paragraph_runs(paragraph: Any, find_text: str, replace_text: str) -> int:
    """
    Replace `find_text` inside a python-pptx or python-docx paragraph while
    preserving run-level font styling (font name, size, color, bold, italic).
    Returns number of replacements made.
    """
    if not find_text or find_text not in (paragraph.text or ""):
        return 0

    runs = list(paragraph.runs)
    if not runs:
        paragraph.text = (paragraph.text or "").replace(find_text, replace_text)
        return 1

    # Fast path: match completely inside individual run(s) -> 100% run styling preserved
    replaced_in_run = False
    count = 0
    for run in runs:
        if find_text in (run.text or ""):
            occurrences = run.text.count(find_text)
            run.text = run.text.replace(find_text, replace_text)
            count += occurrences
            replaced_in_run = True

    if replaced_in_run:
        return count

    # Fallback: match spans across multiple runs -> put updated text on runs[0] to keep primary style
    full_text = paragraph.text
    occurrences = full_text.count(find_text)
    updated_text = full_text.replace(find_text, replace_text)
    runs[0].text = updated_text
    for extra_run in runs[1:]:
        extra_run.text = ""
    return occurrences


def _set_paragraph_text_preserve_style(paragraph: Any, new_text: str) -> None:
    """Replace full text of a paragraph while retaining runs[0] character formatting."""
    runs = list(paragraph.runs)
    if runs:
        runs[0].text = new_text
        for r in runs[1:]:
            r.text = ""
    else:
        paragraph.text = new_text


def _coerce_excel_value(val: Any) -> Any:
    """Convert numeric strings to int/float so Excel formulas keep working."""
    if isinstance(val, (int, float)) or val is None:
        return val
    s = str(val).strip()
    if s.startswith("="):
        return s
    if re.fullmatch(r"-?\d+", s):
        try:
            return int(s)
        except ValueError:
            return s
    if re.fullmatch(r"-?\d+\.\d+", s):
        try:
            return float(s)
        except ValueError:
            return s
    return val


def _copy_cell_style(src: Any, dst: Any) -> None:
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format


# ---------------------------------------------------------------------------
# EXTRACTION & PREVIEW
# ---------------------------------------------------------------------------

def _analyze_pptx(path: Path) -> tuple[dict[str, Any], dict[str, Any]]:
    prs = Presentation(str(path))
    slides_info: list[dict[str, Any]] = []
    total_tables = 0
    total_images = 0

    for idx, slide in enumerate(prs.slides, start=1):
        title_text = ""
        if slide.shapes.title and slide.shapes.title.has_text_frame:
            title_text = slide.shapes.title.text_frame.text.strip()

        texts: list[dict[str, Any]] = []
        tables: list[dict[str, Any]] = []
        slide_images = 0

        for shape in slide.shapes:
            if shape.has_text_frame:
                txt = shape.text_frame.text.strip()
                if txt:
                    texts.append(
                        {
                            "shape_id": shape.shape_id,
                            "shape_name": shape.name,
                            "text": txt[:1500],
                        }
                    )
            if shape.has_table:
                total_tables += 1
                tbl = shape.table
                rows_data = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
                tables.append(
                    {
                        "table_index": len(tables),
                        "rows": len(tbl.rows),
                        "cols": len(tbl.columns),
                        "preview_rows": rows_data[:8],
                    }
                )
            if shape.shape_type == 13:  # MSO_SHAPE_TYPE.PICTURE
                slide_images += 1
                total_images += 1

        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()

        slides_info.append(
            {
                "slide_index": idx,
                "layout": slide.slide_layout.name if slide.slide_layout else "Custom",
                "title": title_text or f"Slide {idx}",
                "text_shapes": texts,
                "tables": tables,
                "image_count": slide_images,
                "notes": notes[:500] if notes else "",
            }
        )

    preview = {
        "slide_count": len(prs.slides),
        "table_count": total_tables,
        "image_count": total_images,
        "layouts_used": sorted({s["layout"] for s in slides_info}),
        "items": [
            {
                "label": f"Slide {s['slide_index']}: {s['title']}",
                "snippet": " | ".join(t["text"] for t in s["text_shapes"])[:220],
            }
            for s in slides_info
        ],
    }
    extracted = {"format": "pptx", "slide_count": len(prs.slides), "slides": slides_info}
    return preview, extracted


def _try_ocr_page(page: fitz.Page) -> Optional[str]:
    """Attempt optional OCR on a scanned PDF page if pytesseract + Tesseract are installed."""
    try:
        from io import BytesIO
        from PIL import Image
        import pytesseract

        pix = page.get_pixmap(dpi=200)
        img = Image.open(BytesIO(pix.tobytes("png")))
        text = pytesseract.image_to_string(img)
        return text.strip()
    except Exception:
        return None


def _analyze_pdf(path: Path) -> tuple[dict[str, Any], dict[str, Any]]:
    doc = fitz.open(str(path))
    pages_info: list[dict[str, Any]] = []
    total_images = 0
    total_chars = 0
    is_scanned = False
    ocr_used = False
    ocr_unavailable = False

    # Extract tables with pdfplumber when available
    plumber_tables_by_page: dict[int, list[list[list[str]]]] = {}
    try:
        with pdfplumber.open(str(path)) as pdf_p:
            for p_idx, p_page in enumerate(pdf_p.pages, start=1):
                extracted_tbls = p_page.extract_tables() or []
                if extracted_tbls:
                    plumber_tables_by_page[p_idx] = [
                        [[cell or "" for cell in row] for row in tbl[:10]]
                        for tbl in extracted_tbls[:5]
                    ]
    except Exception as exc:
        logger.debug("pdfplumber table inspection skipped: %s", exc)

    for page_idx, page in enumerate(doc, start=1):
        raw_text = (page.get_text("text") or "").strip()
        img_count = len(page.get_images(full=True))
        total_images += img_count
        total_chars += len(raw_text)

        text_dict = page.get_text("dict")
        fonts: set[str] = set()
        for block in text_dict.get("blocks", []):
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    if span.get("font"):
                        fonts.add(span["font"])

        page_text = raw_text
        if len(raw_text) < 25 and img_count > 0:
            is_scanned = True
            ocr_text = _try_ocr_page(page)
            if ocr_text:
                page_text = ocr_text
                ocr_used = True
            else:
                ocr_unavailable = True

        pages_info.append(
            {
                "page_index": page_idx,
                "text": page_text[:3000],
                "fonts": sorted(fonts)[:10],
                "image_count": img_count,
                "tables": plumber_tables_by_page.get(page_idx, []),
            }
        )

    total_tables = sum(len(p["tables"]) for p in pages_info)
    limitation_hint = None
    if is_scanned and ocr_unavailable:
        limitation_hint = (
            "This PDF appears to be scanned (image-based), and local Tesseract OCR is not installed. "
            "Modifications will rebuild a new editable PDF using your instructions."
        )
    elif is_scanned and ocr_used:
        limitation_hint = "Scanned PDF detected; text was extracted via OCR."

    preview = {
        "page_count": len(doc),
        "table_count": total_tables,
        "image_count": total_images,
        "is_scanned": is_scanned,
        "ocr_used": ocr_used,
        "limitation_hint": limitation_hint,
        "items": [
            {
                "label": f"Page {p['page_index']}",
                "snippet": (p["text"][:220] or "[Image/Scanned page with no embedded text]"),
            }
            for p in pages_info
        ],
    }
    extracted = {
        "format": "pdf",
        "page_count": len(doc),
        "is_scanned": is_scanned,
        "pages": pages_info,
    }
    doc.close()
    return preview, extracted


def _analyze_docx(path: Path) -> tuple[dict[str, Any], dict[str, Any]]:
    doc = Document(str(path))
    paragraphs_info: list[dict[str, Any]] = []

    for idx, para in enumerate(doc.paragraphs):
        txt = para.text.strip()
        if txt:
            paragraphs_info.append(
                {
                    "paragraph_index": idx,
                    "style": para.style.name if para.style else "Normal",
                    "text": txt[:1500],
                }
            )

    tables_info: list[dict[str, Any]] = []
    for t_idx, tbl in enumerate(doc.tables):
        rows_data = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
        tables_info.append(
            {
                "table_index": t_idx,
                "rows": len(tbl.rows),
                "cols": len(tbl.columns),
                "preview_rows": rows_data[:10],
            }
        )

    headers_text = [
        p.text.strip()
        for sec in doc.sections
        for p in sec.header.paragraphs
        if p.text.strip()
    ]
    footers_text = [
        p.text.strip()
        for sec in doc.sections
        for p in sec.footer.paragraphs
        if p.text.strip()
    ]
    image_count = len(doc.inline_shapes)

    preview = {
        "paragraph_count": len(paragraphs_info),
        "section_count": len(doc.sections),
        "table_count": len(tables_info),
        "image_count": image_count,
        "has_headers": bool(headers_text),
        "has_footers": bool(footers_text),
        "items": [
            {
                "label": f"[{p['style']}]",
                "snippet": p["text"][:220],
            }
            for p in paragraphs_info[:15]
        ],
    }
    extracted = {
        "format": "docx",
        "headers": headers_text,
        "footers": footers_text,
        "paragraphs": paragraphs_info[:120],
        "tables": tables_info,
        "image_count": image_count,
    }
    return preview, extracted


def _analyze_xlsx(path: Path) -> tuple[dict[str, Any], dict[str, Any]]:
    wb_formulas = load_workbook(str(path), data_only=False)
    wb_values = load_workbook(str(path), data_only=True)

    sheets_info: list[dict[str, Any]] = []
    total_formulas = 0
    total_charts = 0

    for name in wb_formulas.sheetnames:
        ws_f = wb_formulas[name]
        ws_v = wb_values[name]

        chart_count = len(getattr(ws_f, "_charts", []))
        total_charts += chart_count
        merged = [str(rng) for rng in ws_f.merged_cells.ranges]

        max_preview_rows = min(ws_f.max_row, 25)
        max_preview_cols = min(ws_f.max_column, 15)

        rows_preview: list[dict[str, Any]] = []
        formula_cells: list[dict[str, str]] = []

        for r in range(1, max_preview_rows + 1):
            row_cells: dict[str, Any] = {}
            for c in range(1, max_preview_cols + 1):
                coord = f"{get_column_letter(c)}{r}"
                raw_val = ws_f.cell(row=r, column=c).value
                eval_val = ws_v.cell(row=r, column=c).value
                if isinstance(raw_val, str) and raw_val.startswith("="):
                    total_formulas += 1
                    formula_cells.append({"cell": coord, "formula": raw_val, "value": str(eval_val)})
                    row_cells[coord] = f"{eval_val} (formula: {raw_val})"
                elif raw_val is not None:
                    row_cells[coord] = raw_val
            if row_cells:
                rows_preview.append({"row": r, "cells": row_cells})

        sheets_info.append(
            {
                "name": name,
                "max_row": ws_f.max_row,
                "max_column": ws_f.max_column,
                "merged_cells": merged[:20],
                "chart_count": chart_count,
                "formula_cells": formula_cells[:30],
                "rows_preview": rows_preview,
            }
        )

    preview = {
        "sheet_count": len(wb_formulas.sheetnames),
        "sheet_names": list(wb_formulas.sheetnames),
        "formula_count": total_formulas,
        "chart_count": total_charts,
        "items": [
            {
                "label": f"Sheet: {s['name']} ({s['max_row']} rows × {s['max_column']} cols)",
                "snippet": (
                    ", ".join(f"{k}: {v}" for k, v in s["rows_preview"][0]["cells"].items())[:220]
                    if s["rows_preview"]
                    else "Empty sheet"
                ),
            }
            for s in sheets_info
        ],
    }
    extracted = {
        "format": "xlsx",
        "sheet_names": list(wb_formulas.sheetnames),
        "sheets": sheets_info,
    }
    wb_formulas.close()
    wb_values.close()
    return preview, extracted


def analyze_template_file(file_path: Path, original_filename: str) -> dict[str, Any]:
    """Extract structure and preview metadata from an uploaded template file."""
    fmt = detect_template_format(original_filename)
    size_bytes = file_path.stat().st_size

    if fmt == "pptx":
        preview, extracted = _analyze_pptx(file_path)
    elif fmt == "pdf":
        preview, extracted = _analyze_pdf(file_path)
    elif fmt == "docx":
        preview, extracted = _analyze_docx(file_path)
    elif fmt == "xlsx":
        preview, extracted = _analyze_xlsx(file_path)
    else:
        raise ValueError(f"Unsupported format: {fmt}")

    return {
        "status": "success",
        "filename": original_filename,
        "format": fmt,
        "size_bytes": size_bytes,
        "preview": preview,
        "extracted_content": extracted,
    }


# ---------------------------------------------------------------------------
# DETERMINISTIC FORMAT-PRESERVING MODIFICATION
# ---------------------------------------------------------------------------

def _modify_pptx(src_path: Path, dst_path: Path, ops: dict[str, Any]) -> tuple[list[str], Optional[str]]:
    prs = Presentation(str(src_path))
    changes: list[str] = []

    # 1. Text replacements
    for rep in ops.get("text_replacements") or []:
        find_t = str(rep.get("find") or "")
        repl_t = str(rep.get("replace") or "")
        if not find_t:
            continue
        target_slide = rep.get("slide_index")
        target_shape_id = rep.get("shape_id")
        hits = 0

        for s_idx, slide in enumerate(prs.slides, start=1):
            if target_slide and int(target_slide) != s_idx:
                continue
            for shape in slide.shapes:
                if target_shape_id is not None and shape.shape_id != int(target_shape_id):
                    continue
                if shape.has_text_frame:
                    for para in shape.text_frame.paragraphs:
                        hits += _replace_text_in_paragraph_runs(para, find_t, repl_t)
                if shape.has_table:
                    for row in shape.table.rows:
                        for cell in row.cells:
                            for para in cell.text_frame.paragraphs:
                                hits += _replace_text_in_paragraph_runs(para, find_t, repl_t)
        if hits:
            changes.append(f"Replaced '{find_t[:40]}' -> '{repl_t[:40]}' ({hits} occurrence(s)).")

    # 2. Slide updates
    for su in ops.get("slide_updates") or []:
        s_idx = int(su.get("slide_index") or 0)
        if not (1 <= s_idx <= len(prs.slides)):
            continue
        slide = prs.slides[s_idx - 1]
        new_title = su.get("new_title")
        if new_title is not None and slide.shapes.title and slide.shapes.title.has_text_frame:
            t_paras = slide.shapes.title.text_frame.paragraphs
            if t_paras:
                _set_paragraph_text_preserve_style(t_paras[0], str(new_title))
                changes.append(f"Updated Slide {s_idx} title.")

        new_bullets = su.get("new_bullets") or su.get("replace_body_paragraphs")
        append_bullets = su.get("append_bullets")
        if new_bullets or append_bullets:
            body_shape = None
            for shape in slide.shapes:
                if shape == slide.shapes.title:
                    continue
                if shape.has_text_frame:
                    body_shape = shape
                    break
            if body_shape is not None:
                tf = body_shape.text_frame
                if new_bullets and isinstance(new_bullets, list):
                    # Preserve first paragraph's font formatting
                    base_font = None
                    if tf.paragraphs and tf.paragraphs[0].runs:
                        base_font = tf.paragraphs[0].runs[0].font
                    for p_i, line in enumerate(new_bullets):
                        if p_i < len(tf.paragraphs):
                            _set_paragraph_text_preserve_style(tf.paragraphs[p_i], str(line))
                        else:
                            np = tf.add_paragraph()
                            r = np.add_run()
                            r.text = str(line)
                            if base_font is not None:
                                if base_font.name:
                                    r.font.name = base_font.name
                                if base_font.size:
                                    r.font.size = base_font.size
                                if base_font.color and base_font.color.type:
                                    try:
                                        r.font.color.rgb = base_font.color.rgb
                                    except Exception:
                                        pass
                    # Trim leftover old paragraphs if shorter
                    while len(tf.paragraphs) > len(new_bullets):
                        last_p = tf.paragraphs[-1]._p
                        last_p.getparent().remove(last_p)
                    changes.append(f"Updated Slide {s_idx} body content.")
                elif append_bullets and isinstance(append_bullets, list):
                    for line in append_bullets:
                        np = tf.add_paragraph()
                        np.text = str(line)
                    changes.append(f"Appended {len(append_bullets)} item(s) to Slide {s_idx}.")

    # 3. Table updates on slides
    for tu in ops.get("table_updates") or []:
        s_idx = int(tu.get("slide_index") or 0)
        t_idx = int(tu.get("table_index") or 0)
        if not (1 <= s_idx <= len(prs.slides)):
            continue
        slide = prs.slides[s_idx - 1]
        tables = [sh.table for sh in slide.shapes if sh.has_table]
        if not (0 <= t_idx < len(tables)):
            continue
        tbl = tables[t_idx]
        updated_cells = 0
        for cu in tu.get("cell_updates") or []:
            r = int(cu.get("row", -1))
            c = int(cu.get("col", -1))
            if 0 <= r < len(tbl.rows) and 0 <= c < len(tbl.columns):
                cell = tbl.cell(r, c)
                if cell.text_frame.paragraphs:
                    _set_paragraph_text_preserve_style(cell.text_frame.paragraphs[0], str(cu.get("value", "")))
                else:
                    cell.text = str(cu.get("value", ""))
                updated_cells += 1
        if updated_cells:
            changes.append(f"Updated {updated_cells} table cell(s) on Slide {s_idx}.")

    # 4. Delete slides (reverse order)
    del_indices = sorted(
        {int(i) for i in (ops.get("delete_slides") or []) if 1 <= int(i) <= len(prs.slides)},
        reverse=True,
    )
    for s_idx in del_indices:
        if len(prs.slides) <= 1:
            break
        r_id = prs.slides._sldIdLst[s_idx - 1].rId
        prs.part.drop_rel(r_id)
        del prs.slides._sldIdLst[s_idx - 1]
        changes.append(f"Removed Slide {s_idx}.")

    # 5. Add slides inheriting existing template layout
    for add_s in ops.get("add_slides") or []:
        clone_idx = int(add_s.get("clone_layout_from_slide") or 2)
        if 1 <= clone_idx <= len(prs.slides):
            layout = prs.slides[clone_idx - 1].slide_layout
        elif len(prs.slide_layouts) > 1:
            layout = prs.slide_layouts[1]
        else:
            layout = prs.slide_layouts[0]

        new_slide = prs.slides.add_slide(layout)
        if new_slide.shapes.title:
            new_slide.shapes.title.text = str(add_s.get("title") or "New Slide")

        body_lines = list(add_s.get("paragraphs") or []) + list(add_s.get("bullets") or [])
        body_placeholder = None
        for ph in new_slide.placeholders:
            if ph != new_slide.shapes.title and ph.has_text_frame:
                body_placeholder = ph
                break
        if body_placeholder is not None and body_lines:
            tf = body_placeholder.text_frame
            tf.clear()
            for i, line in enumerate(body_lines):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.text = str(line)
        changes.append(f"Added new slide '{add_s.get('title') or 'New Slide'}' using template layout.")

    prs.save(str(dst_path))
    return changes, None


def _modify_docx(src_path: Path, dst_path: Path, ops: dict[str, Any]) -> tuple[list[str], Optional[str]]:
    doc = Document(str(src_path))
    changes: list[str] = []

    # 1. Text replacements across body, tables, headers, footers
    for rep in ops.get("text_replacements") or []:
        find_t = str(rep.get("find") or "")
        repl_t = str(rep.get("replace") or "")
        scope = str(rep.get("scope") or "all").lower()
        if not find_t:
            continue
        hits = 0

        if scope in {"all", "body"}:
            for p in doc.paragraphs:
                hits += _replace_text_in_paragraph_runs(p, find_t, repl_t)
            for tbl in doc.tables:
                for row in tbl.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            hits += _replace_text_in_paragraph_runs(p, find_t, repl_t)

        if scope in {"all", "headers"}:
            for sec in doc.sections:
                for p in sec.header.paragraphs:
                    hits += _replace_text_in_paragraph_runs(p, find_t, repl_t)
                for tbl in sec.header.tables:
                    for row in tbl.rows:
                        for cell in row.cells:
                            for p in cell.paragraphs:
                                hits += _replace_text_in_paragraph_runs(p, find_t, repl_t)

        if scope in {"all", "footers"}:
            for sec in doc.sections:
                for p in sec.footer.paragraphs:
                    hits += _replace_text_in_paragraph_runs(p, find_t, repl_t)
                for tbl in sec.footer.tables:
                    for row in tbl.rows:
                        for cell in row.cells:
                            for p in cell.paragraphs:
                                hits += _replace_text_in_paragraph_runs(p, find_t, repl_t)

        if hits:
            changes.append(f"Replaced '{find_t[:40]}' -> '{repl_t[:40]}' ({hits} occurrence(s)).")

    # 2. Header / Footer direct updates
    hf = ops.get("header_footer_updates") or {}
    if hf.get("header_text") is not None:
        for sec in doc.sections:
            if sec.header.paragraphs:
                _set_paragraph_text_preserve_style(sec.header.paragraphs[0], str(hf["header_text"]))
            else:
                sec.header.add_paragraph(str(hf["header_text"]))
        changes.append("Updated document header.")
    if hf.get("footer_text") is not None:
        for sec in doc.sections:
            if sec.footer.paragraphs:
                _set_paragraph_text_preserve_style(sec.footer.paragraphs[0], str(hf["footer_text"]))
            else:
                sec.footer.add_paragraph(str(hf["footer_text"]))
        changes.append("Updated document footer.")

    # 3. Direct paragraph updates
    for pu in ops.get("paragraph_updates") or []:
        p_idx = int(pu.get("paragraph_index", -1))
        if 0 <= p_idx < len(doc.paragraphs):
            _set_paragraph_text_preserve_style(doc.paragraphs[p_idx], str(pu.get("new_text") or ""))
            changes.append(f"Updated paragraph #{p_idx}.")

    # 4. Table updates
    for tu in ops.get("table_updates") or []:
        t_idx = int(tu.get("table_index", 0))
        if not (0 <= t_idx < len(doc.tables)):
            continue
        tbl = doc.tables[t_idx]
        updated = 0
        for cu in tu.get("cell_updates") or []:
            r = int(cu.get("row", -1))
            c = int(cu.get("col", -1))
            if 0 <= r < len(tbl.rows) and 0 <= c < len(tbl.columns):
                cell = tbl.cell(r, c)
                if cell.paragraphs:
                    _set_paragraph_text_preserve_style(cell.paragraphs[0], str(cu.get("value", "")))
                else:
                    cell.text = str(cu.get("value", ""))
                updated += 1
        appended = 0
        for new_row_vals in tu.get("append_rows") or []:
            new_row = tbl.add_row()
            for c_idx, val in enumerate(list(new_row_vals)[: len(tbl.columns)]):
                if new_row.cells[c_idx].paragraphs:
                    _set_paragraph_text_preserve_style(new_row.cells[c_idx].paragraphs[0], str(val))
                else:
                    new_row.cells[c_idx].text = str(val)
            appended += 1
        if updated or appended:
            changes.append(f"Updated table #{t_idx} ({updated} cell(s) modified, {appended} row(s) added).")

    # 5. Insert sections after target paragraph (or at end)
    # Track anchor paragraphs before inserting so indices stay consistent
    anchored_inserts: list[tuple[Optional[Any], dict[str, Any]]] = []
    for sec_ins in ops.get("insert_sections") or []:
        after_idx = sec_ins.get("after_paragraph_index")
        anchor = None
        if after_idx is not None and 0 <= int(after_idx) < len(doc.paragraphs):
            anchor = doc.paragraphs[int(after_idx)]
        anchored_inserts.append((anchor, sec_ins))

    for anchor, sec_ins in anchored_inserts:
        cursor = anchor
        heading = str(sec_ins.get("heading") or "").strip()
        level = int(sec_ins.get("heading_level") or 2)
        if heading:
            try:
                hp = doc.add_heading(heading, level=max(1, min(level, 4)))
            except Exception:
                hp = doc.add_paragraph(heading)
                if hp.runs:
                    hp.runs[0].bold = True
                    hp.runs[0].font.size = DocxPt(14)
            if cursor is not None:
                cursor._p.addnext(hp._p)
                cursor = hp

        for para_txt in sec_ins.get("paragraphs") or []:
            np = doc.add_paragraph(str(para_txt))
            if cursor is not None:
                cursor._p.addnext(np._p)
                cursor = np

        for bullet_txt in sec_ins.get("bullets") or []:
            try:
                bp = doc.add_paragraph(str(bullet_txt), style="List Bullet")
            except Exception:
                bp = doc.add_paragraph(f"• {bullet_txt}")
            if cursor is not None:
                cursor._p.addnext(bp._p)
                cursor = bp

        changes.append(f"Added section '{heading or 'New Content'}'.")

    # 6. Remove requested paragraphs (reverse order)
    rem_indices = sorted(
        {int(i) for i in (ops.get("remove_paragraph_indices") or []) if 0 <= int(i) < len(doc.paragraphs)},
        reverse=True,
    )
    for p_idx in rem_indices:
        p_elem = doc.paragraphs[p_idx]._element
        parent = p_elem.getparent()
        if parent is not None:
            parent.remove(p_elem)
            changes.append(f"Removed paragraph #{p_idx}.")

    doc.save(str(dst_path))
    return changes, None


def _modify_xlsx(src_path: Path, dst_path: Path, ops: dict[str, Any]) -> tuple[list[str], Optional[str]]:
    wb = load_workbook(str(src_path), data_only=False)
    changes: list[str] = []
    notes: list[str] = []

    # 1. Rename sheets
    for rn in ops.get("rename_sheets") or []:
        old_n = str(rn.get("old_name") or "")
        new_n = re.sub(r"[\\/*?:\[\]]", "_", str(rn.get("new_name") or ""))[:31].strip()
        if old_n in wb.sheetnames and new_n and new_n not in wb.sheetnames:
            wb[old_n].title = new_n
            changes.append(f"Renamed sheet '{old_n}' -> '{new_n}'.")

    # 2. Add sheets
    for add_sh in ops.get("add_sheets") or []:
        sh_name = re.sub(r"[\\/*?:\[\]]", "_", str(add_sh.get("name") or "NewSheet"))[:31].strip()
        if sh_name and sh_name not in wb.sheetnames:
            ws = wb.create_sheet(title=sh_name)
            headers = add_sh.get("headers") or []
            for c_idx, h in enumerate(headers, start=1):
                ws.cell(row=1, column=c_idx, value=str(h))
            for r_offset, row_vals in enumerate(add_sh.get("rows") or [], start=2):
                for c_idx, val in enumerate(list(row_vals), start=1):
                    ws.cell(row=r_offset, column=c_idx, value=_coerce_excel_value(val))
            changes.append(f"Added worksheet '{sh_name}'.")

    # 3. Cell updates (with formula protection!)
    for cu in ops.get("cell_updates") or []:
        sh_name = cu.get("sheet") or wb.sheetnames[0]
        coord = str(cu.get("cell") or "").strip().upper()
        if sh_name not in wb.sheetnames or not re.fullmatch(r"[A-Z]{1,3}\d+", coord):
            continue
        ws = wb[sh_name]
        existing = ws[coord].value
        allow_formula_overwrite = bool(cu.get("allow_formula_overwrite", False))
        if isinstance(existing, str) and existing.startswith("=") and not allow_formula_overwrite:
            notes.append(f"Preserved existing formula '{existing}' in {sh_name}!{coord}.")
            continue
        ws[coord].value = _coerce_excel_value(cu.get("value"))
        changes.append(f"Updated {sh_name}!{coord} to '{cu.get('value')}'.")

    # 4. Text replacements (skipping formula cells)
    for rep in ops.get("text_replacements") or []:
        find_t = str(rep.get("find") or "")
        repl_t = str(rep.get("replace") or "")
        target_sheet = rep.get("sheet")
        if not find_t:
            continue
        hits = 0
        for sh_name in wb.sheetnames:
            if target_sheet and sh_name != target_sheet:
                continue
            ws = wb[sh_name]
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and not cell.value.startswith("=") and find_t in cell.value:
                        cell.value = cell.value.replace(find_t, repl_t)
                        hits += 1
        if hits:
            changes.append(f"Replaced '{find_t[:35]}' -> '{repl_t[:35]}' in {hits} cell(s).")

    # 5. Append or insert rows preserving styles
    for ar in ops.get("append_rows") or []:
        sh_name = ar.get("sheet") or wb.sheetnames[0]
        if sh_name not in wb.sheetnames:
            continue
        ws = wb[sh_name]
        rows_to_add = ar.get("rows") or []
        if not rows_to_add:
            continue

        insert_before = ar.get("insert_before_row")
        if insert_before and int(insert_before) > 1:
            start_row = int(insert_before)
            ws.insert_rows(start_row, amount=len(rows_to_add))
            style_ref_row = max(1, start_row - 1)
        else:
            start_row = ws.max_row + 1
            style_ref_row = max(1, ws.max_row)

        for offset, row_vals in enumerate(rows_to_add):
            r_idx = start_row + offset
            for c_idx, val in enumerate(list(row_vals), start=1):
                dst_cell = ws.cell(row=r_idx, column=c_idx, value=_coerce_excel_value(val))
                src_cell = ws.cell(row=style_ref_row, column=c_idx)
                _copy_cell_style(src_cell, dst_cell)
        changes.append(f"Added {len(rows_to_add)} row(s) to '{sh_name}'.")

    # 6. Delete rows
    for dr in ops.get("delete_rows") or []:
        sh_name = dr.get("sheet") or wb.sheetnames[0]
        row_idx = int(dr.get("row_index") or 0)
        count = int(dr.get("count") or 1)
        if sh_name in wb.sheetnames and 1 <= row_idx <= wb[sh_name].max_row:
            wb[sh_name].delete_rows(row_idx, amount=max(1, count))
            changes.append(f"Deleted {count} row(s) starting at row {row_idx} in '{sh_name}'.")

    # 7. Delete sheets
    for sh_name in ops.get("delete_sheets") or []:
        if sh_name in wb.sheetnames and len(wb.sheetnames) > 1:
            del wb[sh_name]
            changes.append(f"Removed worksheet '{sh_name}'.")

    wb.save(str(dst_path))
    wb.close()
    return changes, (" ".join(notes) if notes else None)


def _sample_span_style(page: fitz.Page, target_rect: fitz.Rect) -> tuple[float, tuple[float, float, float]]:
    """Inspect font size and RGB color of text inside target_rect on a PDF page."""
    try:
        tdict = page.get_text("dict")
        for block in tdict.get("blocks", []):
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    srect = fitz.Rect(span["bbox"])
                    if srect.intersects(target_rect):
                        size = float(span.get("size") or 11.0)
                        c_int = int(span.get("color") or 0)
                        r = ((c_int >> 16) & 255) / 255.0
                        g = ((c_int >> 8) & 255) / 255.0
                        b = (c_int & 255) / 255.0
                        return size, (r, g, b)
    except Exception:
        pass
    return 11.0, (0.06, 0.09, 0.16)


def _rebuild_pdf_from_sections(dst_path: Path, rebuild_spec: dict[str, Any]) -> None:
    """Rebuild a clean PDF via ReportLab when scanned OCR or major reflow prevents in-place edit."""
    clean_title = str(rebuild_spec.get("title") or "Updated Document").strip()
    subtitle = str(rebuild_spec.get("subtitle") or "").strip()
    sections = rebuild_spec.get("sections") or []

    doc = SimpleDocTemplate(
        str(dst_path),
        pagesize=LETTER,
        leftMargin=0.85 * rl_inch,
        rightMargin=0.85 * rl_inch,
        topMargin=0.85 * rl_inch,
        bottomMargin=0.85 * rl_inch,
        title=clean_title,
        author="CraftAI",
    )
    styles = getSampleStyleSheet()
    title_st = ParagraphStyle("TplTitle", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=22, leading=28, spaceAfter=8, alignment=0)
    sub_st = ParagraphStyle("TplSub", parent=styles["Normal"], fontName="Helvetica", fontSize=12, leading=17, textColor=rl_colors.HexColor("#0369A1"), spaceAfter=12)
    h_st = ParagraphStyle("TplH", parent=styles["Heading2"], fontName="Helvetica-Bold", fontSize=14, leading=19, spaceBefore=12, spaceAfter=6, keepWithNext=True)
    b_st = ParagraphStyle("TplBody", parent=styles["Normal"], fontName="Helvetica", fontSize=10.5, leading=15.5, spaceAfter=7)

    story: list[Any] = [Paragraph(escape(clean_title), title_st)]
    if subtitle:
        story.append(Paragraph(escape(subtitle), sub_st))
    story.append(HRFlowable(width="100%", thickness=1.5, color=rl_colors.HexColor("#4F46E5"), spaceAfter=14))

    for sec in sections:
        if not isinstance(sec, dict):
            continue
        heading = str(sec.get("heading") or "").strip()
        if heading:
            story.append(Paragraph(escape(heading), h_st))
        for para in sec.get("paragraphs") or []:
            story.append(Paragraph(escape(str(para)), b_st))
        bullets = sec.get("bullets") or []
        if bullets:
            story.append(ListFlowable([ListItem(Paragraph(escape(str(b)), b_st)) for b in bullets], bulletType="bullet", leftIndent=16, spaceAfter=8))

    doc.build(story, canvasmaker=lambda *a, **kw: _NumberedPDFCanvas(*a, doc_title=clean_title, **kw))


def _modify_pdf(src_path: Path, dst_path: Path, ops: dict[str, Any], extracted: dict[str, Any]) -> tuple[list[str], Optional[str]]:
    changes: list[str] = []
    notes: list[str] = []

    rebuild_spec = ops.get("pdf_section_rebuild")
    is_scanned = bool(extracted.get("is_scanned", False))

    # If major structural rebuild requested OR scanned PDF cannot be vector-edited in-place:
    if isinstance(rebuild_spec, dict) and rebuild_spec.get("sections"):
        _rebuild_pdf_from_sections(dst_path, rebuild_spec)
        changes.append("Generated updated PDF structure incorporating your requested sections.")
        reason = (
            "The uploaded PDF was scanned (image-based), so an editable PDF was rebuilt from the extracted content."
            if is_scanned
            else "Major structural additions/rewrites required rebuilding the PDF layout rather than exact in-place vector editing."
        )
        return changes, reason

    # Targeted in-place PDF editing via PyMuPDF (preserves original layout, images, logos, tables)
    doc = fitz.open(str(src_path))
    replacements = ops.get("text_replacements") or []
    overflow_count = 0

    for rep in replacements:
        find_t = str(rep.get("find") or "").strip()
        repl_t = str(rep.get("replace") or "")
        target_page = rep.get("page_index")
        if not find_t:
            continue

        pending_inserts: list[tuple[fitz.Page, fitz.Rect, float, tuple[float, float, float]]] = []
        for p_idx, page in enumerate(doc, start=1):
            if target_page and int(target_page) != p_idx:
                continue
            rects = page.search_for(find_t)
            if not rects:
                continue
            for rect in rects:
                font_size, color_rgb = _sample_span_style(page, rect)
                page.add_redact_annot(rect, fill=(1, 1, 1))
                pending_inserts.append((page, rect, font_size, color_rgb))

        # Apply redactions per affected page, then insert updated text
        applied_pages: set[int] = set()
        for page, _rect, _fs, _col in pending_inserts:
            if page.number not in applied_pages:
                page.apply_redactions()
                applied_pages.add(page.number)

        for page, rect, font_size, color_rgb in pending_inserts:
            # Give a tiny horizontal breathing room if replacement is slightly longer
            write_rect = fitz.Rect(rect.x0, rect.y0 - 1, max(rect.x1 + 120, page.rect.width - 36), rect.y1 + 6)
            rc = page.insert_textbox(
                write_rect,
                repl_t,
                fontsize=font_size,
                fontname="helv",
                color=color_rgb,
                align=0,
            )
            if rc < 0:
                overflow_count += 1
        if pending_inserts:
            changes.append(f"Replaced '{find_t[:40]}' -> '{repl_t[:40]}' ({len(pending_inserts)} occurrence(s)) in-place.")

    # Optional appended pages
    for add_p in ops.get("add_pages") or []:
        page = doc.new_page(width=612, height=792)
        y = 60
        heading = str(add_p.get("heading") or "").strip()
        if heading:
            page.insert_text((54, y), heading, fontsize=16, fontname="helv", color=(0.06, 0.09, 0.16))
            y += 28
        body_text = "\n\n".join(str(p) for p in (add_p.get("paragraphs") or []))
        if body_text:
            page.insert_textbox(fitz.Rect(54, y, 558, 740), body_text, fontsize=11, fontname="helv", color=(0.12, 0.16, 0.23))
        changes.append(f"Appended new PDF page '{heading or 'Additional Page'}'.")

    if is_scanned and not changes:
        notes.append(
            "This PDF appears to be scanned (image-only), so in-place text search could not match text blocks."
        )
    elif overflow_count > 0:
        notes.append(
            "Some replacement text was longer than the original PDF text box; review alignment in the downloaded file."
        )
    elif not changes:
        notes.append(
            "PDF uses fixed vector positioning; no exact text matches were found for in-place replacement."
        )

    doc.save(str(dst_path), garbage=4, deflate=True)
    doc.close()
    return changes, (" ".join(notes) if notes else None)


def apply_template_modifications(
    src_path: Path,
    original_filename: str,
    extracted: dict[str, Any],
    change_plan: dict[str, Any],
) -> dict[str, Any]:
    """Apply planned edits to a fresh copy of the uploaded template inside GENERATED_DIR."""
    fmt = detect_template_format(original_filename)
    orig_stem = safe_stem(Path(original_filename).stem, default="template")
    file_id, display_filename, dst_path = allocate_path(f"{orig_stem}_updated", fmt)

    ops = change_plan.get("operations") or {}
    if fmt == "pptx":
        changes, limitation = _modify_pptx(src_path, dst_path, ops)
    elif fmt == "docx":
        changes, limitation = _modify_docx(src_path, dst_path, ops)
    elif fmt == "xlsx":
        changes, limitation = _modify_xlsx(src_path, dst_path, ops)
    elif fmt == "pdf":
        changes, limitation = _modify_pdf(src_path, dst_path, ops, extracted)
    else:
        raise ValueError(f"Unsupported format: {fmt}")

    if not dst_path.exists() or dst_path.stat().st_size <= 0:
        raise RuntimeError("Updated template output file was not created or is empty.")

    if not changes:
        changes.append(str(change_plan.get("summary") or "Processed template and saved updated copy."))

    return {
        "file_id": file_id,
        "updated_filename": display_filename,
        "stored_filename": dst_path.name,
        "format": fmt,
        "changes_applied": changes,
        "limitation_note": limitation,
    }