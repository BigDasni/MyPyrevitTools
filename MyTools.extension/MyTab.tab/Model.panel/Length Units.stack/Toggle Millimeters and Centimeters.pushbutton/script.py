# -*- coding: utf-8 -*-
from pyrevit import DB, revit
from project_length_units import toggle_length_units


if __name__ == "__main__":
    toggle_length_units(
        revit.doc, DB.UnitTypeId.Millimeters, DB.UnitTypeId.Centimeters, u"mm ↔ cm"
    )
