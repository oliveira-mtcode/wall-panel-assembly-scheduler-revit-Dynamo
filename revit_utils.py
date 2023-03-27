#!/usr/bin/env python
# -*- coding: utf-8 -*-

from __future__ import print_function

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
        Wall,
        FamilyInstance,
        Element,
    )
except Exception:
    DocumentManager = None
    TransactionManager = None
    Autodesk = None
    BuiltInCategory = None
    BuiltInParameter = None
    FilteredElementCollector = None
    Wall = None
    FamilyInstance = None
    Element = None
    Revit = None


def get_active_document():
    if DocumentManager is None:
        return None
    return DocumentManager.Instance.CurrentDBDocument


def safe_get_param_value(element, param_name_or_bip):
    if element is None:
        return None
    try:
        # By name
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
        # BuiltInParameter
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


def collect_walls(doc):
    return list(FilteredElementCollector(doc).OfClass(Wall)) if doc else []


def get_builtins():
    return BuiltInParameter


def is_family_instance(obj):
    return isinstance(obj, FamilyInstance)




