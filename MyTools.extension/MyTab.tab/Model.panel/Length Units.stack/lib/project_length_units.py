# -*- coding: utf-8 -*-
from pyrevit import DB, forms, revit


def toggle_length_units(doc, first_unit, second_unit, title):
    if doc.IsReadOnly:
        forms.alert(u"目前專案為唯讀，無法切換長度單位。", title=title)
        return

    length = DB.SpecTypeId.Length
    units = doc.GetUnits()
    current_unit = units.GetFormatOptions(length).GetUnitTypeId()
    target_unit = second_unit if current_unit == first_unit else first_unit

    if target_unit == DB.UnitTypeId.Millimeters:
        options = DB.FormatOptions(target_unit, DB.SymbolTypeId.Mm)
        options.Accuracy = 1.0
    else:
        if target_unit == DB.UnitTypeId.Meters:
            options = DB.FormatOptions(target_unit, DB.SymbolTypeId.Meter)
            options.Accuracy = 0.001
        else:
            options = DB.FormatOptions(target_unit, DB.SymbolTypeId.Cm)
            options.Accuracy = 0.1
        options.SuppressTrailingZeros = False
        options.SuppressLeadingZeros = False

    units.SetFormatOptions(length, options)
    with revit.Transaction("Toggle Project Length Units", doc=doc):
        doc.SetUnits(units)
