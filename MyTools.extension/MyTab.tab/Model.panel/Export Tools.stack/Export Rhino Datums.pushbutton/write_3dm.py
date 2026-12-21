"""Write a 3DM from Revit datum coordinates using standalone openNURBS."""
import json
import os
from pathlib import Path
import sys
import uuid

sys.path.insert(0, str(Path(__file__).with_name("vendor")))
import rhino3dm as r


GRID_PATH = "Revit 建模::Grid"
LEVEL_PATH = "Revit 建模::Level"


def output_layers(model):
    layers = {layer.FullPath: layer for layer in model.Layers}
    grid = layers.get(GRID_PATH)
    if grid is None:
        raise ValueError("範本缺少圖層 {}".format(GRID_PATH))
    level = layers.get(LEVEL_PATH)
    if level is not None:
        return grid.Index, level.Index

    level = r.Layer()
    level.Name = "Level"
    level.ParentLayerId = grid.ParentLayerId
    level.Color = (70, 130, 180, 255)
    level_index = model.Layers.Add(level)
    if level_index < 0:
        raise OSError("無法新增圖層 {}".format(LEVEL_PATH))
    return grid.Index, level_index


def add_polyline(model, layer, name, uid, points, scale, elevation=None):
    geometry = r.PolylineCurve([r.Point3d(x * scale, y * scale, z * scale)
                                for x, y, z in points])
    if not geometry.IsValid:
        raise ValueError("多段線幾何無效：{}".format(name))

    attributes = r.ObjectAttributes()
    attributes.Name = name
    attributes.LayerIndex = layer
    attributes.SetUserString("Revit.UniqueId", uid)
    if elevation is not None:
        attributes.SetUserString("Revit.ProjectElevation_mm",
                                 "{:.6f}".format(elevation * 304.8))
    if not model.Objects.AddCurve(geometry, attributes).int:
        raise OSError("無法寫入多段線：{}".format(name))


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

    grid_layer, level_layer = output_layers(model)
    targets = (grid_layer, level_layer)
    old_ids = [item.Attributes.Id for item in model.Objects
               if item.Attributes.LayerIndex in targets]
    for object_id in old_ids:
        model.Objects.Delete(object_id)
    if any(item.Attributes.LayerIndex in targets for item in model.Objects):
        raise OSError("無法在匯出副本移除舊的 Grid／Level 幾何。")

    for name, uid, points in job["grids"]:
        add_polyline(model, grid_layer, name, uid, points, scale)
    for name, uid, z, points in job["levels"]:
        add_polyline(model, level_layer, name, uid, points, scale, elevation=z)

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
