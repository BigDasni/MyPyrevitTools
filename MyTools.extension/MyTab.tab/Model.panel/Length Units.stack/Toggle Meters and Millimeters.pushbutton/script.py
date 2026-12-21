# -*- coding: utf-8 -*-
from pyrevit import DB, revit
from project_length_units import toggle_length_units


if __name__ == "__main__":
    toggle_length_units(
        revit.doc, DB.UnitTypeId.Meters, DB.UnitTypeId.Millimeters, u"m ↔ mm"
    )
