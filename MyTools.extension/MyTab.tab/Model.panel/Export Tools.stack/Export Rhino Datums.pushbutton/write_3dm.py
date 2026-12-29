"""Write a 3DM from Revit datum coordinates using standalone openNURBS."""
import json
import os
from pathlib import Path
import sys
import uuid

sys.path.insert(0, str(Path(__file__).with_name("vendor")))
import rhino3dm as r


GRID_PATH = "Revit 建模::Grid"
LEVEL_PATH = "Revit 建模::標高點"
REFERENCE_PATH = "Revit 建模::參考底圖"


def output_layers(model):
    layers = {layer.FullPath: layer.Index for layer in model.Layers}
    paths = (GRID_PATH, LEVEL_PATH, REFERENCE_PATH)
    for path in paths:
        if path not in layers:
            raise ValueError("請選用 R03 範本，缺少圖層 {}".format(path))
    return tuple(layers[path] for path in paths)


def add_datum(model, layer, name, uid, points, scale, elevation=None, reference=None):
    pts = [r.Point3d(x * scale, y * scale, z * scale) for x, y, z in points]
    attributes = r.ObjectAttributes()
    attributes.Name = name
    attributes.LayerIndex = layer
    attributes.SetUserString("Revit.UniqueId", uid)
    if elevation is not None:
        attributes.SetUserString("Revit.ProjectElevation_mm",
                                 "{:.6f}".format(elevation * 304.8))
        attributes.SetUserString("Revit.DatumKind", "Level")
        if not model.Objects.AddPoint(pts[0], attributes).int:
            raise OSError("無法寫入標高點：{}".format(name))
        attributes.LayerIndex = reference
        attributes.SetUserString("Revit.DatumKind", "LevelOutline")
        geometry = r.PolylineCurve(pts)
    elif len(pts) == 2:
        geometry = r.LineCurve(*pts)
    else:
        # Revit sends sampled arcs for the footprint. Recover the true arc.
        arc = r.Arc(pts[0], pts[len(pts) // 2], pts[-1])
        if not arc.IsValid:
            raise ValueError("無效的弧形軸線：{}".format(name))
        geometry = r.ArcCurve.CreateFromArc(arc)
    if geometry is None or not geometry.IsValid:
        raise ValueError("無效曲線：{}".format(name))
    if not model.Objects.AddCurve(geometry, attributes).int:
        raise OSError("無法寫入曲線：{}".format(name))


def write_model(job):
    template = Path(job["template"])
    destination = Path(job["destination"])
    if template.resolve() == destination.resolve():
        raise ValueError("請另存新檔，避免覆寫 Rhino 範本。")
    model = r.File3dm.Read(str(template))
    if model is None:
        raise OSError("無法讀取 Rhino 範本：{}".format(template))

    units = model.Settings.ModelUnitSystem
    if units in (getattr(r.UnitSystem, "None"), r.UnitSystem.CustomUnits, r.UnitSystem.Unset):
        raise ValueError("請先在 Rhino 範本設定標準模型單位。")
    scale = r.UnitSystem.UnitScale(r.UnitSystem.Feet, units)

    grid_layer, level_layer, reference = output_layers(model)
    targets = (grid_layer, level_layer)
    old_ids = [item.Attributes.Id for item in model.Objects
               if item.Attributes.LayerIndex in targets or
               (item.Attributes.LayerIndex == reference and
                item.Attributes.GetUserString("Revit.DatumKind") == "LevelOutline")]
    for object_id in old_ids:
        model.Objects.Delete(object_id)
    if any(item.Attributes.LayerIndex in targets for item in model.Objects):
        raise OSError("無法在匯出副本移除舊的 Grid／Level 幾何。")

    for name, uid, points in job["grids"]:
        add_datum(model, grid_layer, name, uid, points, scale)
    for name, uid, z, points in job["levels"]:
        add_datum(model, level_layer, name, uid, points, scale, elevation=z, reference=reference)

    temporary = destination.with_name(uuid.uuid4().hex + ".3dm")
    try:
        if not model.Write(str(temporary), 8):
            raise OSError("無法寫入 3DM。")
        os.replace(temporary, destination)
    finally:
        temporary.unlink(missing_ok=True)


if __name__ == "__main__":
    sys.stderr.reconfigure(encoding="utf-8")
    try:
        with open(sys.argv[1], encoding="utf-8") as stream:
            write_model(json.load(stream))
    except (OSError, ValueError) as error:
        sys.exit(str(error))
