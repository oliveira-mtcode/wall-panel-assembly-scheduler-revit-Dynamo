#!/usr/bin/env python
# -*- coding: utf-8 -*-

from __future__ import print_function

import os

try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except Exception:
    openpyxl = None

from .config import ensure_directory


def apply_excel_formatting(ws, header_row_idx, data_row_start, color_rules, group_col_indices, auto_fit=True):
    bold_font = Font(bold=True)
    header_fill = PatternFill(start_color='FFE5E5E5', end_color='FFE5E5E5', fill_type='solid')
    thin = Side(border_style='thin', color='FFBFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[header_row_idx]:
        cell.font = bold_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws.freeze_panes = ws['A{0}'.format(data_row_start)]
    ws.auto_filter.ref = ws.dimensions

    if auto_fit:
        for col in ws.columns:
            max_length = 10
            column = get_column_letter(col[0].column if hasattr(col[0], 'column') else col[0].col_idx)
            for cell in col:
                try:
                    if cell.value:
                        max_length = max(max_length, len(str(cell.value)))
                except Exception:
                    pass
            ws.column_dimensions[column].width = min(60, max_length + 2)

    if color_rules and group_col_indices:
        start = data_row_start
        end = ws.max_row
        for r in range(start, end + 1):
            group_values = []
            for idx in group_col_indices:
                group_values.append(str(ws.cell(row=r, column=idx).value))
            group_key = '|'.join(group_values)
            rgb = color_rules.get(group_key)
            if rgb:
                fill = PatternFill(start_color=rgb, end_color=rgb, fill_type='solid')
                for c in range(1, ws.max_column + 1):
                    ws.cell(row=r, column=c).fill = fill


def export_bom_to_excel(output_path, sheet_name, rows, headers, group_by_keys, color_rules, wb=None):
    if openpyxl is None:
        raise ImportError('openpyxl is required for Excel export.')

    if wb is None:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
    else:
        ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.create_sheet(sheet_name)

    ws.append(headers)
    header_row_idx = 1
    data_row_start = 2

    for r in rows:
        ws.append([r.get(h, '') for h in headers])

    group_col_indices = []
    for key in group_by_keys:
        if key in headers:
            group_col_indices.append(headers.index(key) + 1)

    apply_excel_formatting(ws, header_row_idx, data_row_start, color_rules, group_col_indices)

    ensure_directory(os.path.dirname(output_path))
    wb.save(output_path)
    return output_path




