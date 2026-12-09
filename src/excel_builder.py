"""Excel workbook generator built on the clean accounting template."""

from __future__ import annotations

import calendar
import io
from copy import copy
from datetime import datetime
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Color, Font, PatternFill
from openpyxl.worksheet.views import Selection

from src.processor import ProcessResult

DEFAULT_TEMPLATE_PATH = Path(__file__).resolve().parent.parent / "templates" / "template.xlsx"

DETAIL_FONT = Font(name="游ゴシック", size=11)
DETAIL_ALIGN_CENTER_V = Alignment(vertical="center")
FILL_EVEN = PatternFill(
    fill_type="solid",
    fgColor=Color(theme=7, tint=0.7999816888943144),
)
FILL_ODD = PatternFill(
    fill_type="solid",
    fgColor=Color(theme=8, tint=0.7999816888943144),
)


def _format_reiwa_range(year: int, month: int) -> str:
    """Format the Japanese era date range heading for the Sales List section."""
    reiwa_year = year - 2018
    last_day = calendar.monthrange(year, month)[1]
    return f"伝票日付:令和{reiwa_year:2d}年{month:2d}月 1日～令和{reiwa_year:2d}年{month:2d}月{last_day:2d}日"


def build_excel_bytes(
    result: ProcessResult,
    template_path: Optional[Path] = None,
) -> bytes:
    """Generate the monthly Excel workbook bytes from a validated ProcessResult."""
    if not result.can_export:
        raise ValueError("検証エラーまたは未対応取引が含まれているため、Excelを生成できません。")

    tpl_path = template_path or DEFAULT_TEMPLATE_PATH
    wb = openpyxl.load_workbook(tpl_path, data_only=False)
    ws = wb[wb.sheetnames[0]]

    year = result.target_year
    month = result.target_month
    ws.title = f"{year}年{month}月"
    ws["O1"].value = float(result.rate)

    # Snapshot the bottom section (rows 3..11 in the clean template)
    tpl_bottom_start = 3
    num_bottom_rows = 9
    bottom_snapshot = []
    for offset in range(num_bottom_rows):
        row_cells = []
        for col in range(1, 18):
            c = ws.cell(tpl_bottom_start + offset, col)
            row_cells.append(
                (c.value, copy(c.font), copy(c.fill), copy(c.border), copy(c.alignment), c.number_format)
            )
        bottom_snapshot.append(row_cells)

    # Clear rows 2..max_row and row_dimensions before writing dynamic detail rows and shifted bottom section
    ws.row_dimensions.clear()
    for r in range(2, ws.max_row + 1):
        for c in range(1, 18):
            cell = ws.cell(r, c)
            cell.value = None
            cell.fill = PatternFill(fill_type=None)
            cell.border = Border()
            cell.alignment = Alignment()
            cell.number_format = "General"

    n_items = len(result.output_items)
    # Write upper detail rows (rows 2 .. 1 + n_items)
    for idx, item in enumerate(result.output_items):
        r = 2 + idx
        row_fill = FILL_EVEN if item.settlement_group_index % 2 == 0 else FILL_ODD

        for col in range(1, 18):
            c = ws.cell(r, col)
            c.font = copy(DETAIL_FONT)
            c.fill = copy(row_fill)
            if col <= 9 or col in (15, 16):
                c.alignment = copy(DETAIL_ALIGN_CENTER_V)

        ws.cell(r, 1, datetime(item.release_date.year, item.release_date.month, item.release_date.day)).number_format = "mm-dd-yy"
        ws.cell(r, 2, item.transaction_type_jp)
        order_cell = ws.cell(r, 3, str(item.order_id))
        order_cell.number_format = "@"
        ws.cell(r, 4, item.description)
        ws.cell(r, 5, float(item.product_sales))
        ws.cell(r, 6, float(item.promotional_rebates))
        ws.cell(r, 7, float(item.amazon_fees))
        ws.cell(r, 8, float(item.other))
        ws.cell(r, 9, float(item.total_usd))

        if item.j_subtotal_range is not None:
            s_idx, e_idx = item.j_subtotal_range
            sr, er = 2 + s_idx, 2 + e_idx
            j_cell = ws.cell(r, 10, f"=SUM(E{sr})" if sr == er else f"=SUM(E{sr}:E{er})")
            j_cell.alignment = copy(DETAIL_ALIGN_CENTER_V)

        ws.cell(r, 15, f"=E{r}*$O$1")
        ws.cell(r, 16, f"=ROUND(O{r},0)")

        if item.q_subtotal_range is not None:
            s_idx, e_idx = item.q_subtotal_range
            sr, er = 2 + s_idx, 2 + e_idx
            q_cell = ws.cell(r, 17, f"=SUM(P{sr})" if sr == er else f"=SUM(P{sr}:P{er})")
            q_cell.alignment = copy(DETAIL_ALIGN_CENTER_V)

    # Upper summary row (row 2 + n_items)
    upper_total_row = 2 + n_items
    if n_items == 0:
        no_item_cell = ws.cell(2, 1, "当月の対象明細なし")
        no_item_cell.font = copy(DETAIL_FONT)
        o_tot = ws.cell(upper_total_row, 15, 0)
        p_tot = ws.cell(upper_total_row, 16, 0)
    else:
        last_detail_row = 1 + n_items
        o_tot = ws.cell(upper_total_row, 15, f"=SUM(O2:O{last_detail_row})")
        p_tot = ws.cell(upper_total_row, 16, f"=SUM(P2:P{last_detail_row})")

    o_tot.font = Font(name="游ゴシック", size=11, bold=True)
    o_tot.alignment = copy(DETAIL_ALIGN_CENTER_V)
    o_tot.number_format = "#,##0_);[Red](#,##0)"

    p_tot.font = Font(name="游ゴシック", size=11, bold=True)
    p_tot.alignment = copy(DETAIL_ALIGN_CENTER_V)
    p_tot.number_format = "#,##0_);[Red](#,##0)"

    # Write shifted bottom section (starting at row 3 + n_items)
    bottom_start = 3 + n_items
    for offset, row_cells in enumerate(bottom_snapshot):
        r = bottom_start + offset
        for col, (val, font, fill, border, align, nf) in enumerate(row_cells, start=1):
            dst = ws.cell(r, col)
            dst.value = val
            dst.font = font
            dst.fill = fill
            dst.border = border
            dst.alignment = align
            dst.number_format = nf

    # Update bottom section dynamic headings (with year-boundary handling)
    prev_month = 12 if month == 1 else month - 1
    next_month = 1 if month == 12 else month + 1

    ws.cell(bottom_start + 1, 1).value = _format_reiwa_range(year, month)
    ws.cell(bottom_start + 1, 12).value = f"{prev_month}月分売上{month}月入金"
    ws.cell(bottom_start + 1, 13).value = f"{month}月売上{month}月{next_month}月入金"
    ws.cell(bottom_start + 3, 16).value = f"{month}月分売上{next_month}月入金"

    # Update bottom section dynamic formulas
    first_dep_row = bottom_start + 2
    last_dep_row = bottom_start + 7
    dep_total_row = bottom_start + 8

    for r in range(first_dep_row, last_dep_row + 1):
        ws.cell(r, 14).value = f'=IF(AND(L{r}="",M{r}=""),"",SUM(L{r}:M{r}))'

    ws.cell(dep_total_row, 11).value = f'=IF(COUNT(K{first_dep_row}:K{last_dep_row})=0,"",SUM(K{first_dep_row}:K{last_dep_row}))'
    ws.cell(dep_total_row, 12).value = f'=IF(COUNT(L{first_dep_row}:L{last_dep_row})=0,"",SUM(L{first_dep_row}:L{last_dep_row}))'
    ws.cell(dep_total_row, 13).value = f'=IF(COUNT(M{first_dep_row}:M{last_dep_row})=0,"",SUM(M{first_dep_row}:M{last_dep_row}))'
    ws.cell(dep_total_row, 14).value = f'=IF(AND(L{dep_total_row}="",M{dep_total_row}=""),"",SUM(L{dep_total_row}:M{dep_total_row}))'

    # Ensure gridlines are visible and reset scroll/selection to A1
    sv = ws.views.sheetView[0]
    sv.showGridLines = True
    sv.topLeftCell = "A1"
    sv.selection = [Selection(activeCell="A1", sqref="A1")]

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
