#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
Wall Panel Assembly Scheduler (Dynamo Python)

Purpose
  - Automate extraction, parameter collection, geometry analysis, grouping, and BOM export for modular wall panel assemblies in Autodesk Revit.

Environment
  - Run inside Dynamo's Python node (IronPython 2.7) or CPython3 engine (Dynamo 3.0+ with CPython3). This script attempts to be engine-agnostic where possible.

Excel
  - Uses openpyxl for creating and formatting the BOM. Ensure openpyxl is available to the Python engine (see README).

Configuration
  - See config/wall_panel_bom_config.json for parameter mapping, filters, grouping, and color rules.

Notes
  - This script is intentionally verbose and modular for maintainability in production.
  - It prioritizes robust fallbacks for area computation and parameter reads.
"""

from __future__ import print_function

import os
import json
import math
import datetime

# Dynamo / Revit context imports
try:
    import clr
    clr.AddReference("RevitServices")
    from RevitServices.Persistence import DocumentManager
    from RevitServices.Transactions import TransactionManager

    clr.AddReference("RevitNodes")
    import Revit
    clr.ImportExtensions(Revit.Elements)

    clr.AddReference("Autodesk.RevitAPI")
    import Autodesk
    from Autodesk.Revit.DB import (
        FilteredElementCollector,
        BuiltInCategory,
        BuiltInParameter,
        ElementCategoryFilter,
        Wall,
        WallType,
        FamilyInstance,
        Category,
        XYZ,
        UnitUtils,
        DisplayUnitType,
        UnitType,
        Element,
        Options,
        HostObjectUtils,
        ElementId,
    )
except Exception as e:
    # Allows linting/testing outside Dynamo; script will not run functional logic without Revit
    DocumentManager = None
    TransactionManager = None
    Autodesk = None
    BuiltInCategory = None
    BuiltInParameter = None
    FilteredElementCollector = None
    Wall = None
    FamilyInstance = None
    Revit = None
    Element = None
    Options = None
    HostObjectUtils = None


# Excel dependency
try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except Exception as e:
    openpyxl = None


def _get_active_document():
    if DocumentManager is None:
        return None
    return DocumentManager.Instance.CurrentDBDocument


def _feet_to_square_meters(area_ft2):
    # 1 ft^2 = 0.09290304 m^2
    return area_ft2 * 0.09290304


def _safe_get_param_value(element, param_name_or_bip):
    """Try retrieving a parameter by name first, then by BuiltInParameter enum if given."""
    if element is None:
        return None
    # Try by name
    if isinstance(param_name_or_bip, str):
        p = element.LookupParameter(param_name_or_bip)
        if p and p.HasValue:
            try:
                return p.AsString() if p.StorageType.ToString() == 'String' else (p.AsDouble() if p.StorageType.ToString() == 'Double' else p.AsInteger())
            except Exception:
                try:
                    return p.AsValueString()
                except Exception:
                    return None
        return None
    # Try by BuiltInParameter
    try:
        p = element.get_Parameter(param_name_or_bip)
        if p and p.HasValue:
            try:
                return p.AsString() if p.StorageType.ToString() == 'String' else (p.AsDouble() if p.StorageType.ToString() == 'Double' else p.AsInteger())
            except Exception:
                try:
                    return p.AsValueString()
                except Exception:
                    return None
    except Exception:
        return None
    return None


def _get_wall_net_area_sqft(doc, wall):
    """
    Compute wall net area in ft^2.
    Strategy:
      1) Use BuiltInParameter.HOST_AREA_COMPUTED if available (net of openings for walls in most cases).
      2) Fallback: length * unconnected height - sum(opening widths * heights) for inserts that cut openings (doors/windows and cutting families).
    """
    # 1) Preferred: Revit's computed net area
    try:
        area_param = wall.get_Parameter(BuiltInParameter.HOST_AREA_COMPUTED)
        if area_param and area_param.HasValue:
            area_ft2 = area_param.AsDouble()
            if area_ft2 and area_ft2 > 0:
                return area_ft2
    except Exception:
        pass

    # 2) Fallback approach
    length = _safe_get_param_value(wall, BuiltInParameter.CURVE_ELEM_LENGTH)
    # Unconnected Height for instance
    height = _safe_get_param_value(wall, BuiltInParameter.WALL_USER_HEIGHT_PARAM)
    # If instance height is None or 0, try wall type layer height via WALL_HEIGHT_TYPE? Typically instance height is set.
    if not height or height <= 0:
        height = _safe_get_param_value(wall, 'Unconnected Height')

    if not length or not height:
        return 0.0

    gross_area_ft2 = float(length) * float(height)

    # Subtract inserts that cut openings
    try:
        insert_ids = wall.FindInserts(True, True, True, True)
    except Exception:
        insert_ids = []

    opening_area_ft2 = 0.0
    for ins_id in insert_ids:
        try:
            ins = doc.GetElement(ins_id)
            if isinstance(ins, FamilyInstance):
                # Only count if cuts host
                if hasattr(ins, 'CutsHost'):
                    cuts = ins.CutsHost
                    if not cuts:
                        continue
                # Try width/height parameters
                w = _safe_get_param_value(ins, 'Width')
                h = _safe_get_param_value(ins, 'Height')
                if w and h and float(w) > 0 and float(h) > 0:
                    opening_area_ft2 += float(w) * float(h)
                else:
                    # Fallback: rough width/height
                    rw = _safe_get_param_value(ins, 'Rough Width')
                    rh = _safe_get_param_value(ins, 'Rough Height')
                    if rw and rh and float(rw) > 0 and float(rh) > 0:
                        opening_area_ft2 += float(rw) * float(rh)
        except Exception:
            continue

    net_area_ft2 = max(0.0, gross_area_ft2 - opening_area_ft2)
    return net_area_ft2


def _collect_modular_walls(doc, config):
    """Collect walls that match the configured modular filter rule(s)."""
    walls = list(FilteredElementCollector(doc).OfClass(Wall))
    rules = config.get('modular_wall_filter', {})

    # If no filter provided, return all walls
    if not rules:
        return [w for w in walls if not w.WallType is None]

    filtered = []
    for w in walls:
        include = True
        for rule in rules.get('rules', []):
            target = rule.get('target', 'type')  # 'type' or 'instance'
            param = rule.get('parameter')
            operator_ = rule.get('operator', 'equals')
            value = rule.get('value')

            elem = w
            if target == 'type':
                try:
                    elem = doc.GetElement(w.GetTypeId())
                except Exception:
                    elem = w

            actual = _safe_get_param_value(elem, param)
            if actual is None:
                include = False
                break

            # Normalize string comparison
            if isinstance(actual, str) and isinstance(value, str):
                a = actual.strip().lower()
                v = value.strip().lower()
                if operator_ == 'equals' and not (a == v):
                    include = False
                elif operator_ == 'contains' and (v not in a):
                    include = False
                elif operator_ == 'startswith' and not a.startswith(v):
                    include = False
            else:
                try:
                    if operator_ == 'equals' and not (actual == value):
                        include = False
                except Exception:
                    include = False
            if not include:
                break

        if include:
            filtered.append(w)

    return filtered


def _get_wall_parameter_bundle(doc, wall, config):
    """Extract custom parameters as configured; resolve from instance first, then type."""
    param_map = config.get('parameter_map', {})
    bundle = {}

    wall_type = None
    try:
        wall_type = doc.GetElement(wall.GetTypeId())
    except Exception:
        pass

    for key, param_name in param_map.items():
        val = _safe_get_param_value(wall, param_name)
        if (val is None or val == '') and wall_type is not None:
            val = _safe_get_param_value(wall_type, param_name)
        bundle[key] = val

    return bundle


def _estimate_panel_and_hardware_counts(wall, config, net_area_ft2, doc):
    """
    Estimate counts based on configuration rules:
      - panels: by length / module_length_ft (ceil), or by parameter if provided
      - connectors: panels - 1 (for vertical joints), adjustable via factor/adders
      - joint accessories: rule-based multiplier of connectors or panels
    """
    rules = config.get('panel_hardware_rules', {})

    # Prefer explicit instance parameter for panel count
    panel_count_param = rules.get('panel_count_parameter')
    if panel_count_param:
        val = _safe_get_param_value(wall, panel_count_param)
        if isinstance(val, (int, float)) and val:
            panel_count = int(max(0, round(val)))
        else:
            # continue to derived
            panel_count = None
    else:
        panel_count = None

    if panel_count is None:
        length = _safe_get_param_value(wall, BuiltInParameter.CURVE_ELEM_LENGTH) or 0.0
        module_length_ft = float(rules.get('module_length_ft', 4.0))
        if module_length_ft <= 0:
            module_length_ft = 4.0
        panel_count = int(max(1, int(math.ceil(float(length) / module_length_ft))))

    # Connectors per vertical joint between panels
    connectors_per_joint = float(rules.get('connectors_per_joint', 2.0))
    connector_count = int(max(0, round((panel_count - 1) * connectors_per_joint)))

    # Joint accessories as ratio of connectors or panels
    joint_accessory_rule = rules.get('joint_accessory_rule', 'per_connector')
    joint_accessories_per = float(rules.get('joint_accessories_per', 1.0))
    if joint_accessory_rule == 'per_panel':
        joint_accessory_count = int(max(0, round(panel_count * joint_accessories_per)))
    else:
        joint_accessory_count = int(max(0, round(connector_count * joint_accessories_per)))

    return {
        'panel_count': panel_count,
        'connector_count': connector_count,
        'joint_accessory_count': joint_accessory_count,
    }


def _group_key_from_bundle(bundle, group_by_keys):
    parts = []
    for key in group_by_keys:
        parts.append(str(bundle.get(key, '')))
    return tuple(parts)


def _load_config(config_path):
    if not os.path.exists(config_path):
        raise IOError('Config not found: {0}'.format(config_path))
    with open(config_path, 'r') as fp:
        return json.load(fp)


def _ensure_directory(dir_path):
    if not os.path.exists(dir_path):
        os.makedirs(dir_path)


def _expand_path_variables(path_value):
    """Expand ${DOCUMENTS} and ${DATETIME} variables in config paths and file names."""
    if not isinstance(path_value, str):
        return path_value
    documents = os.path.join(os.path.expanduser('~'), 'Documents')
    now_token = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    expanded = path_value.replace('${DOCUMENTS}', documents).replace('${DATETIME}', now_token)
    return os.path.expandvars(expanded)


def _apply_excel_formatting(ws, header_row_idx, data_row_start, color_rules, group_col_indices, auto_fit=True):
    bold_font = Font(bold=True)
    header_fill = PatternFill(start_color='FFE5E5E5', end_color='FFE5E5E5', fill_type='solid')
    thin = Side(border_style='thin', color='FFBFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Header style
    for cell in ws[header_row_idx]:
        cell.font = bold_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Freeze header row
    ws.freeze_panes = ws['A{0}'.format(data_row_start)]

    # Auto filter
    ws.auto_filter.ref = ws.dimensions

    # Column widths (simple heuristic)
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

    # Color rows by group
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


def _export_bom_to_excel(output_path, sheet_name, rows, headers, group_by_keys, color_rules, wb=None):
    if openpyxl is None:
        raise ImportError('openpyxl is required for Excel export.')

    # Use provided workbook (template) or create a new one
    if wb is None:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
    else:
        ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.create_sheet(sheet_name)

    # Write headers
    ws.append(headers)
    header_row_idx = 1
    data_row_start = 2

    # Write rows
    for r in rows:
        ws.append([r.get(h, '') for h in headers])

    # Map group_by_keys to column indices (1-based)
    group_col_indices = []
    for key in group_by_keys:
        if key in headers:
            group_col_indices.append(headers.index(key) + 1)

    _apply_excel_formatting(ws, header_row_idx, data_row_start, color_rules, group_col_indices)

    _ensure_directory(os.path.dirname(output_path))
    wb.save(output_path)
    return output_path


def run(config_path=None):
    """Main entry point when executed inside Dynamo."""
    doc = _get_active_document()
    if doc is None:
        return {
            'ok': False,
            'message': 'No active Revit document context. Run inside Dynamo in Revit.',
        }

    # Load config
    if config_path is None:
        # Default relative to script location
        base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        config_path = os.path.join(base_dir, 'config', 'wall_panel_bom_config.json')

    try:
        config = _load_config(config_path)
    except Exception as e:
        return {'ok': False, 'message': 'Config load failed: {0}'.format(e)}

    # Collect walls
    walls = _collect_modular_walls(doc, config)

    # Prepare rows
    group_by_keys = config.get('group_by', ['panel_type', 'finish_type'])
    headers = [
        'element_id', 'element_mark', 'panel_type', 'fire_rating', 'acoustic_performance',
        'finish_type', 'company_metadata', 'level', 'length_ft', 'height_ft', 'net_area_ft2',
        'net_area_m2', 'panel_count', 'connector_count', 'joint_accessory_count',
    ]

    rows = []
    for w in walls:
        try:
            bundle = _get_wall_parameter_bundle(doc, w, config)
            net_area_ft2 = _get_wall_net_area_sqft(doc, w)
            counts = _estimate_panel_and_hardware_counts(w, config, net_area_ft2, doc)

            # Common fields
            element_id = int(w.Id.IntegerValue)
            element_mark = _safe_get_param_value(w, 'Mark') or ''
            panel_type = bundle.get('panel_type') or _safe_get_param_value(doc.GetElement(w.GetTypeId()), 'Type Mark') or ''
            fire_rating = bundle.get('fire_rating') or ''
            acoustic = bundle.get('acoustic_performance') or ''
            finish_type = bundle.get('finish_type') or ''
            company_meta = bundle.get('company_metadata') or ''
            level_name = ''
            try:
                level_param = w.get_Parameter(BuiltInParameter.LEVEL_PARAM)
                if level_param and level_param.HasValue:
                    level_elem = doc.GetElement(level_param.AsElementId())
                    level_name = level_elem.Name if level_elem else ''
            except Exception:
                pass

            length_ft = _safe_get_param_value(w, BuiltInParameter.CURVE_ELEM_LENGTH) or 0.0
            height_ft = _safe_get_param_value(w, BuiltInParameter.WALL_USER_HEIGHT_PARAM) or (_safe_get_param_value(w, 'Unconnected Height') or 0.0)

            row = {
                'element_id': element_id,
                'element_mark': element_mark,
                'panel_type': panel_type,
                'fire_rating': fire_rating,
                'acoustic_performance': acoustic,
                'finish_type': finish_type,
                'company_metadata': company_meta,
                'level': level_name,
                'length_ft': round(float(length_ft), 3) if length_ft else 0.0,
                'height_ft': round(float(height_ft), 3) if height_ft else 0.0,
                'net_area_ft2': round(float(net_area_ft2), 3),
                'net_area_m2': round(_feet_to_square_meters(float(net_area_ft2)), 3),
                'panel_count': counts['panel_count'],
                'connector_count': counts['connector_count'],
                'joint_accessory_count': counts['joint_accessory_count'],
            }
            rows.append(row)
        except Exception as e:
            # Skip problematic walls but continue
            continue

    # Optional grouping/aggregation for procurement
    # We will export itemized rows, and optionally also aggregated rows if configured
    export_mode = config.get('export', {}).get('mode', 'itemized')  # 'itemized' | 'grouped' | 'both'
    excel_cfg = config.get('excel', {})
    sheet_item = excel_cfg.get('sheet_itemized', 'BOM_Itemized')
    sheet_grouped = excel_cfg.get('sheet_grouped', 'BOM_Grouped')
    out_dir = _expand_path_variables(excel_cfg.get('output_dir', os.path.join(os.path.expanduser('~'), 'Documents', 'WallPanelBOM')))
    file_name = _expand_path_variables(excel_cfg.get('file_name', 'WallPanel_BOM_${DATETIME}.xlsx'))
    output_path = os.path.join(out_dir, file_name)

    color_rules = excel_cfg.get('color_rules', {})  # map of group_key -> RGB like 'FFFFE699'

    # Create or load workbook (template support)
    template_cfg = excel_cfg.get('template', {})
    use_template = bool(template_cfg.get('enabled', False))
    template_path = _expand_path_variables(template_cfg.get('path', '')) if use_template else ''
    wb = None
    if use_template and template_path:
        try:
            if not os.path.exists(template_path):
                # Auto-generate a minimal template if missing
                _ensure_directory(os.path.dirname(template_path))
                wb = Workbook()
                # Create expected sheets if provided
                sheet_map = template_cfg.get('sheet_mappings', {})
                item_sheet = sheet_map.get('itemized', sheet_item)
                group_sheet = sheet_map.get('grouped', sheet_grouped)
                ws0 = wb.active
                ws0.title = item_sheet
                if group_sheet != item_sheet:
                    wb.create_sheet(group_sheet)
                wb.save(template_path)
            wb = openpyxl.load_workbook(template_path)
        except Exception:
            wb = Workbook()

    # Create workbook and populate as per mode
    if export_mode in ('itemized', 'both'):
        _export_bom_to_excel(output_path, sheet_item, rows, headers, group_by_keys, color_rules, wb=wb)

    if export_mode in ('grouped', 'both'):
        # Aggregate by group_by_keys
        grouped = {}
        for row in rows:
            key = tuple([row.get(k, '') for k in group_by_keys])
            if key not in grouped:
                grouped[key] = {
                    'panel_count': 0,
                    'connector_count': 0,
                    'joint_accessory_count': 0,
                    'net_area_ft2': 0.0,
                    'net_area_m2': 0.0,
                    'any_element_id': row.get('element_id'),
                }
            grouped[key]['panel_count'] += int(row.get('panel_count', 0))
            grouped[key]['connector_count'] += int(row.get('connector_count', 0))
            grouped[key]['joint_accessory_count'] += int(row.get('joint_accessory_count', 0))
            grouped[key]['net_area_ft2'] += float(row.get('net_area_ft2', 0.0))
            grouped[key]['net_area_m2'] += float(row.get('net_area_m2', 0.0))

        grouped_headers = list(group_by_keys) + [
            'total_panel_count', 'total_connector_count', 'total_joint_accessory_count', 'total_area_ft2', 'total_area_m2'
        ]
        grouped_rows = []
        for key, agg in grouped.items():
            g_row = {}
            for idx, gk in enumerate(group_by_keys):
                g_row[gk] = key[idx]
            g_row['total_panel_count'] = agg['panel_count']
            g_row['total_connector_count'] = agg['connector_count']
            g_row['total_joint_accessory_count'] = agg['joint_accessory_count']
            g_row['total_area_ft2'] = round(agg['net_area_ft2'], 3)
            g_row['total_area_m2'] = round(agg['net_area_m2'], 3)
            grouped_rows.append(g_row)

        if export_mode == 'both':
            # Append grouped as another sheet in same workbook
            wb2 = openpyxl.load_workbook(output_path) if wb is None else wb
            ws = wb2[sheet_grouped] if sheet_grouped in wb2.sheetnames else wb2.create_sheet(sheet_grouped)
            # Clear existing content
            ws.delete_rows(1, ws.max_row)
            ws.append(grouped_headers)
            for r in grouped_rows:
                ws.append([r.get(h, '') for h in grouped_headers])
            _apply_excel_formatting(ws, 1, 2, color_rules, [grouped_headers.index(k) + 1 for k in group_by_keys])
            _ensure_directory(os.path.dirname(output_path))
            wb2.save(output_path)
        else:
            _export_bom_to_excel(output_path, sheet_grouped, grouped_rows, grouped_headers, group_by_keys, color_rules, wb=wb)

    return {
        'ok': True,
        'message': 'Exported BOM to {0}'.format(output_path),
        'output_path': output_path,
        'counts': {
            'walls_processed': len(rows),
        }
    }


if __name__ == '__main__':
    # Allow basic test outside Dynamo (will not run Revit-dependent parts)
    result = run()
    print(result)




