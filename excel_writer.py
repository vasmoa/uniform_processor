from copy import copy
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows

from constants import OUTPUT_SHEET_NAMES, PRINT_SHEET_NAMES

RED_FILL    = PatternFill(start_color="ff4747", end_color="ff4747", fill_type="solid")
ORANGE_FILL = PatternFill(start_color="ffb447", end_color="ffb447", fill_type="solid")
SARABUN_TITLE = Font(name="TH Sarabun New", size=20, bold=True)


def write_print_workbook(
    sheet_dfs: list[pd.DataFrame],
    output_path: Path,
    template_path: Path,
    file_stem: str,
) -> None:
    """สร้างไฟล์ print/ โดย copy style จาก template แล้ว highlight แถวหญิงเป็นสีม่วง"""
    with pd.ExcelWriter(str(output_path), engine="openpyxl") as writer:
        for name, df in zip(PRINT_SHEET_NAMES, sheet_dfs):
            df.to_excel(writer, sheet_name=name, index=False)

    template_wb = load_workbook(template_path)
    target_wb   = load_workbook(output_path)

    for sheet_name in PRINT_SHEET_NAMES:
        if sheet_name not in template_wb.sheetnames:
            print(f"❌ Template ไม่มีชีทชื่อ '{sheet_name}'")
            continue
        _apply_template_styles(
            ws_template=template_wb[sheet_name],
            ws_target=target_wb[sheet_name],
        )

    _remove_gender_column(target_wb)
    _insert_title_row(target_wb, file_stem)
    target_wb.save(output_path)


def write_output_workbook(
    sheet_dfs: list[pd.DataFrame],
    output_path: Path,
    ws_tmpl,
    dup_mask_name: pd.Series,
    dup_mask_order: pd.Series,
) -> None:
    """สร้างไฟล์ output/ พร้อม highlight แถวที่ข้อมูลซ้ำ"""
    wb = Workbook()
    wb.remove(wb.active)

    for sheet_name, df in zip(OUTPUT_SHEET_NAMES, sheet_dfs):
        ws = wb.create_sheet(title=sheet_name)
        _copy_column_widths(ws_tmpl, ws)
        _write_df_with_font(df, ws, ws_tmpl)

    wb.save(output_path)
    _highlight_duplicates(wb, dup_mask_order, ORANGE_FILL)
    _highlight_duplicates(wb, dup_mask_name,  RED_FILL)
    wb.save(output_path)


# ── helpers ──────────────────────────────────────────────────────────────────

def _apply_template_styles(ws_template, ws_target) -> None:
    for col_letter, dim in ws_template.column_dimensions.items():
        ws_target.column_dimensions[col_letter].width = dim.width

    for row in ws_target.iter_rows():
        values    = [str(cell.value) for cell in row]
        is_female = "หญิง" in values and row[0].row > 1

        for cell in row:
            src = ws_template.cell(row=cell.row, column=cell.column)
            if src.has_style:
                cell.font      = copy(src.font)
                cell.fill      = copy(src.fill)
                cell.border    = copy(src.border)
                cell.alignment = copy(src.alignment)

            if is_female:
                cell.font = Font(
                    name=cell.font.name,
                    size=cell.font.size,
                    bold=cell.font.bold,
                    italic=cell.font.italic,
                    color="800080",
                )


def _remove_gender_column(wb: Workbook) -> None:
    for sheet in wb.worksheets:
        for col in sheet.iter_cols(min_row=1, max_row=1):
            if col[0].value == "เพศ":
                sheet.delete_cols(col[0].column)
                break


def _insert_title_row(wb: Workbook, title: str) -> None:
    for sheet in wb.worksheets:
        sheet.insert_rows(1)
        cell       = sheet.cell(row=1, column=2, value=title)
        cell.font  = SARABUN_TITLE


def _copy_column_widths(ws_src, ws_dst) -> None:
    for col, dim in ws_src.column_dimensions.items():
        ws_dst.column_dimensions[col].width = dim.width


def _write_df_with_font(df: pd.DataFrame, ws, ws_tmpl) -> None:
    for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
        for c_idx, value in enumerate(row, 1):
            cell     = ws.cell(row=r_idx, column=c_idx, value=value)
            src_font = ws_tmpl.cell(row=1, column=c_idx).font
            if src_font:
                cell.font = Font(
                    name=src_font.name,
                    size=src_font.size,
                    bold=src_font.bold,
                    italic=src_font.italic,
                )


def _highlight_duplicates(wb: Workbook, mask: pd.Series, fill: PatternFill) -> None:
    ws = wb["ข้อมูลดิบ"]
    for idx, is_dup in enumerate(mask, start=2):
        if is_dup:
            for col in range(1, ws.max_column + 1):
                ws.cell(row=idx, column=col).fill = fill
