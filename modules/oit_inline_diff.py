from __future__ import annotations

import difflib
import html
import io
import re
from copy import copy
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.utils import get_column_letter

FILL_CHANGED = PatternFill("solid", fgColor="FFF2CC")
FILL_ADDED = PatternFill("solid", fgColor="C6EFCE")
FILL_REMOVED = PatternFill("solid", fgColor="FFC7CE")
FILL_HEADER = PatternFill("solid", fgColor="1F4E78")
FONT_HEADER = Font(color="FFFFFF", bold=True)
FONT_REMOVED = Font(color="C00000", bold=True, strike=True)

def printable(value):
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.isoformat(sep=" ") if isinstance(value, datetime) else value.isoformat()
    return str(value)

def comparable(value):
    """Normalize blanks while preserving real data types for comparison."""
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, date):
        return value.isoformat()
    return value

def safe_sheet_name(name, used):
    base = (name[:25] + "_DIFF")[:31]
    candidate = base
    n = 1
    while candidate in used:
        suffix = f"_{n}"
        candidate = base[:31-len(suffix)] + suffix
        n += 1
    return candidate

def copy_sheet_layout(src, dst):
    for key, dim in src.column_dimensions.items():
        dst.column_dimensions[key].width = dim.width
        dst.column_dimensions[key].hidden = dim.hidden
    for key, dim in src.row_dimensions.items():
        dst.row_dimensions[key].height = dim.height
        dst.row_dimensions[key].hidden = dim.hidden
    dst.freeze_panes = src.freeze_panes
    if src.auto_filter and src.auto_filter.ref:
        dst.auto_filter.ref = src.auto_filter.ref

def add_summary_sheet(wb, records, new_name, old_name):
    title = "Diff_Summary"
    if title in wb.sheetnames:
        del wb[title]
    ws = wb.create_sheet(title, 0)
    headers = ["Status", "Sheet", "Cell", "Row", "Column", "Column Header", "OLD value", "NEW value"]
    ws.append(["Excel color-diff report"])
    ws.append([f"NEW: {new_name}"])
    ws.append([f"OLD: {old_name}"])
    ws.append([])
    ws.append(headers)
    for cell in ws[5]:
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER
        cell.alignment = Alignment(horizontal="center")
    for r in records:
        ws.append([r["status"], r["sheet"], r["cell"], r["row"], r["column"], r["header"], r["old"], r["new"]])
        fill = FILL_CHANGED if r["status"] == "CHANGED" else FILL_ADDED if r["status"] == "ADDED" else FILL_REMOVED
        for cell in ws.iter_rows(min_row=ws._current_row, max_row=ws._current_row, min_col=1, max_col=8).__next__():
            cell.fill = copy(fill)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        if r["status"] == "REMOVED":
            ws.cell(ws._current_row, 7).font = copy(FONT_REMOVED)
    widths = [12, 22, 10, 9, 9, 30, 45, 45]
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A6"
    ws.auto_filter.ref = f"A5:H{max(5, ws.max_row)}"

def make_html(records, new_file, old_file, output_file=None, tables=None):
    """NEW-table-first HTML; row status filters and per-column text filters."""
    tables = tables or []
    counts = {k: sum(x["status"] == k for x in records) for k in ("CHANGED", "ADDED", "REMOVED")}
    blocks = []
    for table_index, table in enumerate(tables):
        headers = table["headers"]
        headings = "".join(f"<th><span>{html.escape(str(h))}</span><input class='colfilter' data-col='{i}' aria-label='Filter {html.escape(str(h), quote=True)}' placeholder='Filter...'></th>" for i,h in enumerate(headers))
        rendered = []
        for row in table["rows"]:
            cells=[]
            for c in row["cells"]:
                content = c["html"]
                cls = c.get("class", "")
                title = f' title="{html.escape(c.get("title", ""), quote=True)}"' if c.get("title") else ""
                cells.append(f'<td class="{cls}"{title}>{content}</td>')
            rendered.append(f'<tr data-status="{row["status"]}" class="{row["status"].lower()}"><td class="rowstatus">{row["status"]}</td>{"".join(cells)}</tr>')
        blocks.append(f'<section class="card sheet" data-sheet="{html.escape(table["sheet"], quote=True)}"><h2>{html.escape(table["sheet"])}</h2><div class="scroll"><table><thead><tr><th>Status</th>{headings}</tr></thead><tbody>{"".join(rendered)}</tbody></table></div></section>')
    doc = """<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>NEW-based Excel Diff</title>
<style>
body{font-family:Arial,sans-serif;margin:18px;background:#f5f7fa;color:#172033}.card{background:white;border-radius:10px;padding:16px;box-shadow:0 2px 10px #0001;margin-bottom:15px}h1{color:#1f4e78;margin:0 0 10px}h2{font-size:18px;color:#1f4e78}.files{overflow-wrap:anywhere;line-height:1.6}.stats,.controls{display:flex;flex-wrap:wrap;gap:9px;margin:12px 0}.chip{border:1px solid #aab4c3;border-radius:7px;padding:9px 14px;cursor:pointer;background:white;font-weight:bold}.chip.active{outline:3px solid #2874bc}.chip[data-status=CHANGED]{background:#fff2cc}.chip[data-status=ADDED]{background:#c6efce}.chip[data-status=REMOVED]{background:#ffc7ce}.scroll{overflow:auto;max-height:75vh}table{border-collapse:collapse;min-width:100%;font-size:12px}th{position:sticky;top:0;background:#1f4e78;color:white;text-align:left;min-width:100px;padding:7px;z-index:1}th span{display:block;margin-bottom:6px}th input{box-sizing:border-box;width:100%;min-width:85px;padding:6px;border:1px solid #aab4c3;border-radius:4px}td{border:1px solid #d8dee8;padding:7px;vertical-align:top;white-space:pre-wrap;overflow-wrap:anywhere;max-width:370px}td.changed{background:#fff2cc}td.added{background:#c6efce}td.removed{background:#ffc7ce}tr.added{background:#eefaf0}tr.removed{background:#fff1f1}td.rowstatus{font-weight:bold;position:sticky;left:0;background:#eef2f8}ins{background:#9ff4df;color:#0000ff;font-weight:bold;text-decoration:none}del{background:#ffc7ce;color:#c00000;font-weight:bold;text-decoration:line-through}.note{color:#50627c;font-size:13px}#visible{font-weight:bold}
</style></head><body>"""
    doc += f'<div class="card"><h1>NEW-based Excel Color Diff</h1><div class="files"><b>NEW:</b> {html.escape(new_file.name)}<br><b>OLD:</b> {html.escape(old_file.name)}</div><p class="note">Rows match by Feature ID when available. Table follows NEW row order; removed IDs appear at the end. Highlighted cells show original inline differences. Click a status or filter any column.</p></div>'
    doc += '<div class="card"><div class="controls">'
    for status,label in [("ALL","All"),("CHANGED","Changed"),("ADDED","Added"),("REMOVED","Removed")]:
        count = sum(1 for t in tables for r in t["rows"] if r["status"] == status) if status != "ALL" else sum(len(t["rows"]) for t in tables)
        doc += f'<button type="button" class="chip {"active" if status=="ALL" else ""}" data-status="{status}">{label} ({count})</button>'
    doc += '</div><label>Search all columns <input id="q" placeholder="Search table..." style="padding:8px"></label> &nbsp; <span id="visible" aria-live="polite"></span></div>'
    doc += ''.join(blocks)
    doc += """<script>
let selected='ALL';const q=document.getElementById('q');function apply(){let visible=0;document.querySelectorAll('.sheet').forEach(section=>{let filters=[...section.querySelectorAll('.colfilter')].map(i=>i.value.trim().toLowerCase());section.querySelectorAll('tbody tr').forEach(row=>{let cols=[...row.cells].slice(1);let statusOK=selected==='ALL'||row.dataset.status===selected;let textOK=row.textContent.toLowerCase().includes(q.value.trim().toLowerCase());let colOK=filters.every((f,i)=>!f||(cols[i]&&cols[i].textContent.toLowerCase().includes(f)));let show=statusOK&&textOK&&colOK;row.hidden=!show;if(show)visible++})});document.getElementById('visible').textContent=visible+' rows visible'}document.querySelectorAll('.chip').forEach(b=>b.addEventListener('click',()=>{selected=b.dataset.status;document.querySelectorAll('.chip').forEach(x=>x.classList.toggle('active',x===b));apply()}));document.querySelectorAll('.colfilter').forEach(x=>x.addEventListener('input',apply));q.addEventListener('input',apply);apply();
</script></body></html>"""
    if output_file is not None:
        output_file.write_text(doc, encoding='utf-8')
    return doc

def _tokens(text):
    """Split into words, punctuation and whitespace so inline changes stay readable."""
    return re.findall(r"\s+|[A-Za-z0-9_.]+|[^\w\s]", str(text))

def make_rich_diff(old_value, new_value):
    """Return Excel rich text showing OLD deletions and NEW insertions in one sentence.

    Unchanged = normal black
    Added     = green + light-green highlight
    Removed   = red + strikethrough + light-red highlight
    """
    old_t = _tokens(printable(old_value))
    new_t = _tokens(printable(new_value))
    sm = difflib.SequenceMatcher(a=old_t, b=new_t, autojunk=False)
    rich = CellRichText()
    normal = InlineFont(color="000000")
    added = InlineFont(color="0000FF", b=True)
    removed = InlineFont(color="C00000", b=True, strike=True)

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            text = "".join(new_t[j1:j2])
            if text: rich.append(TextBlock(normal, text))
        elif tag == "insert":
            text = "".join(new_t[j1:j2])
            if text: rich.append(TextBlock(added, text))
        elif tag == "delete":
            text = "".join(old_t[i1:i2])
            if text: rich.append(TextBlock(removed, text))
        elif tag == "replace":
            old_text = "".join(old_t[i1:i2])
            new_text = "".join(new_t[j1:j2])
            if old_text: rich.append(TextBlock(removed, old_text))
            if new_text: rich.append(TextBlock(added, new_text))
    return rich

def make_html_inline_diff(old_value, new_value):
    old_t = _tokens(printable(old_value)); new_t = _tokens(printable(new_value))
    sm = difflib.SequenceMatcher(a=old_t, b=new_t, autojunk=False)
    parts=[]
    for tag,i1,i2,j1,j2 in sm.get_opcodes():
        old_text=html.escape("".join(old_t[i1:i2])); new_text=html.escape("".join(new_t[j1:j2]))
        if tag=='equal': parts.append(new_text)
        elif tag=='insert': parts.append(f"<ins>{new_text}</ins>")
        elif tag=='delete': parts.append(f"<del>{old_text}</del>")
        else:
            if old_text: parts.append(f"<del>{old_text}</del>")
            if new_text: parts.append(f"<ins>{new_text}</ins>")
    return "".join(parts)


def compare_oit_workbooks(new_bytes: bytes, old_bytes: bytes, new_name: str, old_name: str, progress_callback=None):
    """Compare uploaded NEW/OLD OIT workbooks using Feature ID matching.

    Returns (Excel workbook bytes, HTML report string, difference records, counts).
    The NEW workbook is the layout base. Matched sheets use Feature ID when both
    workbooks contain a Feature ID header in the first 12 rows; otherwise rows
    are compared by position, matching the supplied desktop patch.
    """
    if progress_callback:
        progress_callback(3, "Loading NEW OIT workbook...")
    keep_vba_new = Path(new_name).suffix.lower() == ".xlsm"
    keep_vba_old = Path(old_name).suffix.lower() == ".xlsm"
    new_wb = load_workbook(io.BytesIO(new_bytes), data_only=False, keep_vba=keep_vba_new)
    if progress_callback:
        progress_callback(8, "Loading OLD OIT workbook...")
    old_wb = load_workbook(io.BytesIO(old_bytes), data_only=False, keep_vba=keep_vba_old)

    try:
        sheet_names = list(dict.fromkeys(new_wb.sheetnames + old_wb.sheetnames))
        records = []
        tables = []

        def find_feature_col(ws):
            if ws is None:
                return None
            for row_num in range(1, min(ws.max_row, 12) + 1):
                for col_num in range(1, ws.max_column + 1):
                    if str(ws.cell(row_num, col_num).value or "").strip().casefold() == "feature id":
                        return row_num, col_num
            return None

        def mark_cell(new_cell, old_cell, old_value, new_value, status):
            fill = FILL_CHANGED if status == "CHANGED" else FILL_ADDED if status == "ADDED" else FILL_REMOVED
            if new_cell is None:
                return
            new_cell.fill = copy(fill)
            if status == "CHANGED" and isinstance(old_value, str) and isinstance(new_value, str):
                new_cell.value = make_rich_diff(old_value, new_value)
                align = copy(new_cell.alignment)
                new_cell.alignment = Alignment(
                    horizontal=align.horizontal,
                    vertical=align.vertical or "top",
                    wrap_text=True,
                )
            elif status in ("CHANGED", "ADDED"):
                font = copy(new_cell.font)
                font.color = "0000FF"
                font.bold = True
                new_cell.font = font
            elif status == "REMOVED" and old_cell is not None:
                new_cell.value = old_value
                font = copy(old_cell.font)
                font.color = "C00000"
                font.bold = True
                font.strike = True
                new_cell.font = font

        def html_cell(new_value, old_value, status):
            if status == "CHANGED":
                return make_html_inline_diff(old_value, new_value)
            if status == "ADDED":
                return "<ins>" + html.escape(printable(new_value)) + "</ins>"
            if status == "REMOVED":
                return "<del>" + html.escape(printable(old_value)) + "</del>"
            return html.escape(printable(new_value))

        total = sum(
            (new_wb[name].max_row if name in new_wb.sheetnames else old_wb[name].max_row)
            * (new_wb[name].max_column if name in new_wb.sheetnames else old_wb[name].max_column)
            for name in sheet_names
        )
        processed = 0

        for sheet_name in sheet_names:
            nws = new_wb[sheet_name] if sheet_name in new_wb.sheetnames else None
            ows = old_wb[sheet_name] if sheet_name in old_wb.sheetnames else None
            if nws is None:
                for row in ows:
                    for cell in row:
                        if comparable(cell.value) != "":
                            records.append(dict(
                                status="REMOVED", sheet=sheet_name, cell=cell.coordinate,
                                row=cell.row, column=cell.column, header="",
                                old=printable(cell.value), new=""
                            ))
                continue

            nf = find_feature_col(nws)
            of = find_feature_col(ows)
            use_ids = nf is not None and of is not None
            header_row = nf[0] if use_ids else (2 if nws.max_row >= 2 else 1)
            max_col = nws.max_column
            headers = [
                printable(nws.cell(header_row, col).value) or get_column_letter(col)
                for col in range(1, max_col + 1)
            ]
            table = {"sheet": sheet_name, "headers": headers, "rows": []}
            tables.append(table)

            old_index = {}
            if use_ids:
                for row_num in range(of[0] + 1, ows.max_row + 1):
                    feature_key = printable(ows.cell(row_num, of[1]).value).strip().casefold()
                    if feature_key:
                        if feature_key in old_index:
                            raise ValueError(f"Duplicate OLD Feature ID {feature_key} in {sheet_name}")
                        old_index[feature_key] = row_num

            seen = set()
            for row_num in range(1, nws.max_row + 1):
                if row_num <= header_row:
                    table["rows"].append({
                        "status": "UNCHANGED",
                        "cells": [{"html": html.escape(printable(nws.cell(row_num, col).value))}
                                  for col in range(1, max_col + 1)]
                    })
                    continue

                feature_key = printable(nws.cell(row_num, nf[1]).value).strip().casefold() if use_ids else ""
                if use_ids and not feature_key:
                    table["rows"].append({
                        "status": "UNCHANGED",
                        "cells": [{"html": html.escape(printable(nws.cell(row_num, col).value))}
                                  for col in range(1, max_col + 1)]
                    })
                    continue

                if use_ids:
                    if feature_key in seen:
                        raise ValueError(f"Duplicate NEW Feature ID {feature_key} in {sheet_name}")
                    seen.add(feature_key)
                    old_row = old_index.get(feature_key)
                else:
                    old_row = row_num if ows is not None and row_num <= ows.max_row else None

                row_status = "UNCHANGED"
                cells = []
                for col in range(1, max_col + 1):
                    new_cell = nws.cell(row_num, col)
                    old_cell = ows.cell(old_row, col) if ows is not None and old_row is not None and col <= ows.max_column else None
                    new_value = new_cell.value
                    old_value = old_cell.value if old_cell else None
                    status = None

                    if use_ids and old_row is None:
                        status = "ADDED"
                    elif comparable(new_value) != comparable(old_value):
                        if comparable(old_value) == "":
                            status = "ADDED"
                        elif comparable(new_value) == "":
                            status = "REMOVED"
                        else:
                            status = "CHANGED"

                    if status:
                        if row_status == "UNCHANGED":
                            row_status = "CHANGED" if old_row is not None else "ADDED"
                        mark_cell(new_cell, old_cell, old_value, new_value, status)
                        records.append({
                            "status": status, "sheet": sheet_name, "cell": new_cell.coordinate,
                            "row": row_num, "column": col, "header": headers[col - 1],
                            "old": printable(old_value), "new": printable(new_value)
                        })

                    cells.append({
                        "html": html_cell(new_value, old_value, status),
                        "class": (status or "").lower(),
                        "title": ("OLD: " + printable(old_value)) if status else ""
                    })

                    processed += 1
                    if progress_callback and (processed % max(1, total // 100) == 0 or processed == total):
                        pct = 10 + int(processed / max(1, total) * 70)
                        progress_callback(min(80, pct), f"Comparing workbook cells: {processed:,} / {total:,}")

                if use_ids and old_row is None:
                    row_status = "ADDED"
                table["rows"].append({"status": row_status, "cells": cells})

            if use_ids:
                for feature_key, old_row in old_index.items():
                    if feature_key in seen:
                        continue
                    cells = []
                    for col in range(1, max_col + 1):
                        old_value = ows.cell(old_row, col).value if col <= ows.max_column else None
                        cells.append({"html": html_cell(None, old_value, "REMOVED"), "class": "removed"})
                        if comparable(old_value) != "":
                            records.append({
                                "status": "REMOVED", "sheet": sheet_name,
                                "cell": f"{get_column_letter(col)}{old_row}", "row": old_row,
                                "column": col, "header": headers[col - 1],
                                "old": printable(old_value), "new": ""
                            })
                    table["rows"].append({"status": "REMOVED", "cells": cells})
            elif ows is not None and ows.max_row > nws.max_row:
                for row_num in range(nws.max_row + 1, ows.max_row + 1):
                    cells = []
                    for col in range(1, max_col + 1):
                        old_value = ows.cell(row_num, col).value if col <= ows.max_column else None
                        cells.append({"html": html_cell(None, old_value, "REMOVED"), "class": "removed"})
                        if comparable(old_value) != "":
                            records.append({
                                "status": "REMOVED", "sheet": sheet_name,
                                "cell": f"{get_column_letter(col)}{row_num}", "row": row_num,
                                "column": col, "header": headers[col - 1],
                                "old": printable(old_value), "new": ""
                            })
                    table["rows"].append({"status": "REMOVED", "cells": cells})

        if progress_callback:
            progress_callback(84, "Adding Diff_Summary worksheet...")
        add_summary_sheet(new_wb, records, new_name, old_name)

        if progress_callback:
            progress_callback(90, "Generating HTML diff report...")
        html_report = make_html(records, Path(new_name), Path(old_name), tables=tables)

        if progress_callback:
            progress_callback(94, "Saving Excel diff workbook...")
        excel_buffer = io.BytesIO()
        new_wb.save(excel_buffer)
        counts = {status: sum(record["status"] == status for record in records)
                  for status in ("CHANGED", "ADDED", "REMOVED")}
        if progress_callback:
            progress_callback(100, "OIT comparison completed.")
        return excel_buffer.getvalue(), html_report, records, counts
    finally:
        new_wb.close()
        old_wb.close()
