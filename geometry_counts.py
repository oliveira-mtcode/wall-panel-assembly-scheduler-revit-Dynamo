#!/usr/bin/env python
# -*- coding: utf-8 -*-

from __future__ import print_function

import math

from .revit_utils import safe_get_param_value, is_family_instance, get_builtins


def feet2_to_m2(area_ft2):
    return area_ft2 * 0.09290304


def get_wall_net_area_sqft(doc, wall):
    bip = get_builtins()

    # Preferred: Revit computed area
    try:
        area_param = wall.get_Parameter(bip.HOST_AREA_COMPUTED)
        if area_param and area_param.HasValue:
            area_ft2 = area_param.AsDouble()
            if area_ft2 and area_ft2 > 0:
                return area_ft2
    except Exception:
        pass

    # Fallback: length * height - openings
    length = safe_get_param_value(wall, bip.CURVE_ELEM_LENGTH)
    height = safe_get_param_value(wall, bip.WALL_USER_HEIGHT_PARAM)
    if not height or height <= 0:
        height = safe_get_param_value(wall, 'Unconnected Height')
    if not length or not height:
        return 0.0

    gross_area_ft2 = float(length) * float(height)

    try:
        insert_ids = wall.FindInserts(True, True, True, True)
    except Exception:
        insert_ids = []

    opening_area_ft2 = 0.0
    for ins_id in insert_ids:
        try:
            ins = doc.GetElement(ins_id)
            if is_family_instance(ins):
                if hasattr(ins, 'CutsHost') and not ins.CutsHost:
                    continue
                w = safe_get_param_value(ins, 'Width')
                h = safe_get_param_value(ins, 'Height')
                if w and h and float(w) > 0 and float(h) > 0:
                    opening_area_ft2 += float(w) * float(h)
                else:
                    rw = safe_get_param_value(ins, 'Rough Width')
                    rh = safe_get_param_value(ins, 'Rough Height')
                    if rw and rh and float(rw) > 0 and float(rh) > 0:
                        opening_area_ft2 += float(rw) * float(rh)
        except Exception:
            continue

    net_area_ft2 = max(0.0, gross_area_ft2 - opening_area_ft2)
    return net_area_ft2


def estimate_panel_and_hardware_counts(wall, config, net_area_ft2, doc):
    rules = config.get('panel_hardware_rules', {})
    panel_count_param = rules.get('panel_count_parameter')

    panel_count = None
    if panel_count_param:
        val = safe_get_param_value(wall, panel_count_param)
        if isinstance(val, (int, float)) and val:
            panel_count = int(max(0, round(val)))

    if panel_count is None:
        bip = get_builtins()
        length = safe_get_param_value(wall, bip.CURVE_ELEM_LENGTH) or 0.0
        module_length_ft = float(rules.get('module_length_ft', 4.0))
        if module_length_ft <= 0:
            module_length_ft = 4.0
        panel_count = int(max(1, int(math.ceil(float(length) / module_length_ft))))

    connectors_per_joint = float(rules.get('connectors_per_joint', 2.0))
    connector_count = int(max(0, round((panel_count - 1) * connectors_per_joint)))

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





