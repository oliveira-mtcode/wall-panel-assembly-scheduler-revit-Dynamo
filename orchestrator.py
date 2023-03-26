#!/usr/bin/env python
# -*- coding: utf-8 -*-

from __future__ import print_function

import os
import datetime

from .config import load_config, expand_path_variables
from .revit_utils import get_active_document, collect_walls, safe_get_param_value, get_builtins
from .geometry_counts import get_wall_net_area_sqft, estimate_panel_and_hardware_counts, feet2_to_m2
from .excel_export import export_bom_to_excel


def _collect_modular_walls(doc, config):
    walls = collect_walls(doc)
    rules = config.get('modular_wall_filter', {})
    if not rules:
        return walls

    filtered = []
    for w in walls:
        include = True
        for rule in rules.get('rules', []):
            target = rule.get('target', 'type')
            param = rule.get('parameter')
            operator_ = rule.get('operator', 'equals')
            value = rule.get('value')

            elem = w
            if target == 'type':
                try:
                    elem = doc.GetElement(w.GetTypeId())
                except Exception:
                    elem = w

            actual = safe_get_param_value(elem, param)
            if actual is None:
                include = False
                break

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
    param_map = config.get('parameter_map', {})
    bundle = {}
    wall_type = None
    try:
        wall_type = doc.GetElement(wall.GetTypeId())
    except Exception:
        pass

    for key, param_name in param_map.items():
        val = safe_get_param_value(wall, param_name)
        if (val is None or val == '') and wall_type is not None:
            val = safe_get_param_value(wall_type, param_name)
        bundle[key] = val
    return bundle


def run(config_path=None):
    doc = get_active_document()
    if doc is None:
        return {
            'ok': False,
            'message': 'No active Revit document context. Run inside Dynamo in Revit.',
        }

    if config_path is None:
        base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        config_path = os.path.join(base_dir, 'config', 'wall_panel_bom_config.json')

    try:
        config = load_config(config_path)
    except Exception as e:
        return {'ok': False, 'message': 'Config load failed: {0}'.format(e)}

    walls = _collect_modular_walls(doc, config)

    group_by_keys = config.get('group_by', ['panel_type', 'finish_type'])
    headers = [
        'element_id', 'element_mark', 'panel_type', 'fire_rating', 'acoustic_performance',
        'finish_type', 'company_metadata', 'level', 'length_ft', 'height_ft', 'net_area_ft2',
        'net_area_m2', 'panel_count', 'connector_count', 'joint_accessory_count',
    ]

    rows = []
    bip = get_builtins()
    for w in walls:
        try:
            bundle = _get_wall_parameter_bundle(doc, w, config)
            net_area_ft2 = get_wall_net_area_sqft(doc, w)
            counts = estimate_panel_and_hardware_counts(w, config, net_area_ft2, doc)

            element_id = int(w.Id.IntegerValue)
            element_mark = safe_get_param_value(w, 'Mark') or ''
            panel_type = bundle.get('panel_type') or safe_get_param_value(doc.GetElement(w.GetTypeId()), 'Type Mark') or ''
            fire_rating = bundle.get('fire_rating') or ''
            acoustic = bundle.get('acoustic_performance') or ''
            finish_type = bundle.get('finish_type') or ''
            company_meta = bundle.get('company_metadata') or ''
            level_name = ''
            try:
                level_param = w.get_Parameter(bip.LEVEL_PARAM)
                if level_param and level_param.HasValue:
                    level_elem = doc.GetElement(level_param.AsElementId())
                    level_name = level_elem.Name if level_elem else ''
            except Exception:
                pass

            length_ft = safe_get_param_value(w, bip.CURVE_ELEM_LENGTH) or 0.0
            height_ft = safe_get_param_value(w, bip.WALL_USER_HEIGHT_PARAM) or (safe_get_param_value(w, 'Unconnected Height') or 0.0)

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
                'net_area_m2': round(feet2_to_m2(float(net_area_ft2)), 3),
                'panel_count': counts['panel_count'],
                'connector_count': counts['connector_count'],
                'joint_accessory_count': counts['joint_accessory_count'],
            }
            rows.append(row)
        except Exception:
            continue

    export_mode = config.get('export', {}).get('mode', 'itemized')
    excel_cfg = config.get('excel', {})
    sheet_item = excel_cfg.get('sheet_itemized', 'BOM_Itemized')
    sheet_grouped = excel_cfg.get('sheet_grouped', 'BOM_Grouped')
    out_dir = expand_path_variables(excel_cfg.get('output_dir', os.path.join(os.path.expanduser('~'), 'Documents', 'WallPanelBOM')))
    file_name = expand_path_variables(excel_cfg.get('file_name', 'WallPanel_BOM_${DATETIME}.xlsx'))
    output_path = os.path.join(out_dir, file_name)

    color_rules = excel_cfg.get('color_rules', {})
    template_cfg = excel_cfg.get('template', {})
    use_template = bool(template_cfg.get('enabled', False))
    template_path = expand_path_variables(template_cfg.get('path', '')) if use_template else ''
    wb = None
    if use_template and template_path:
        try:
            import openpyxl
            from openpyxl import Workbook
            if not os.path.exists(template_path):
                from .config import ensure_directory
                ensure_directory(os.path.dirname(template_path))
                wb = Workbook()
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
            wb = None

    if export_mode in ('itemized', 'both'):
        export_bom_to_excel(output_path, sheet_item, rows, headers, group_by_keys, color_rules, wb=wb)

    if export_mode in ('grouped', 'both'):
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
            try:
                import openpyxl
                wb2 = openpyxl.load_workbook(output_path) if wb is None else wb
                ws = wb2[sheet_grouped] if sheet_grouped in wb2.sheetnames else wb2.create_sheet(sheet_grouped)
                ws.delete_rows(1, ws.max_row)
                ws.append(grouped_headers)
                for r in grouped_rows:
                    ws.append([r.get(h, '') for h in grouped_headers])
                from .excel_export import apply_excel_formatting
                apply_excel_formatting(ws, 1, 2, color_rules, [grouped_headers.index(k) + 1 for k in group_by_keys])
                from .config import ensure_directory
                ensure_directory(os.path.dirname(output_path))
                wb2.save(output_path)
            except Exception:
                export_bom_to_excel(output_path, sheet_grouped, grouped_rows, grouped_headers, group_by_keys, color_rules, wb=wb)
        else:
            export_bom_to_excel(output_path, sheet_grouped, grouped_rows, grouped_headers, group_by_keys, color_rules, wb=wb)

    return {
        'ok': True,
        'message': 'Exported BOM to {0}'.format(output_path),
        'output_path': output_path,
        'counts': {
            'walls_processed': len(rows),
        }
    }




