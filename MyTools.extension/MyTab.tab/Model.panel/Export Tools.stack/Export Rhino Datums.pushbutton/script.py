# -*- coding: utf-8 -*-
from __future__ import division

import json
import math
import os
import traceback

from pyrevit import DB, forms, revit, script
from System import Environment
from System.Diagnostics import Process, ProcessStartInfo
from System.IO import File, Path
from System.Text import Encoding

__title__ = "Export Rhino\nDatums"
__doc__ = u"依 Rhino 範本匯出目前 Revit 模型的 Grid 和 Level。"

TEMPLATE = r"D:\mywork\Project-data\Modeling\Template_Grid and Layers set up\Rhino-Revit_Template_R03.3dm"
FEET_TO_MM = 304.8
ARC_TOLERANCE_FT = 1.0 / FEET_TO_MM
SHARED = u"共享座標（真北與測量座標）"
INTERNAL = u"內部座標（Internal Origin）"


def grid_points(curve):
    if isinstance(curve, DB.Line):
        points = [curve.GetEndPoint(0), curve.GetEndPoint(1)]
    elif isinstance(curve, DB.Arc):
        angle = curve.Length / curve.Radius
        # Chord sagitta <= 1 mm. Use asin to avoid cancellation at large radii.
        half_angle = 2.0 * math.asin(math.sqrt(
            min(ARC_TOLERANCE_FT / (2.0 * curve.Radius), 0.5)))
        segments = max(2, int(math.ceil(angle / (2.0 * half_angle))))
        points = [curve.Evaluate(i / segments, True) for i in range(segments + 1)]
    else:
        raise ValueError(u"無法處理 Grid 曲線型態 {}".format(curve.GetType().Name))
    return [(point.X, point.Y, 0.0) for point in points]


def collect_grids(doc):
    groups_by_segment = {}
    parents = DB.FilteredElementCollector(doc).OfClass(DB.MultiSegmentGrid)
    for parent in parents:
        for index, segment_id in enumerate(parent.GetGridIds(), 1):
            groups_by_segment[segment_id] = (parent.Name, index)

    grids = []
    for grid in DB.FilteredElementCollector(doc).OfClass(DB.Grid):
        name = grid.Name
        if grid.Id in groups_by_segment:
            parent_name, index = groups_by_segment[grid.Id]
            name = u"{} [{}]".format(parent_name, index)
        try:
            points = grid_points(grid.Curve)
        except Exception as error:
            raise ValueError(u"Grid {} 無法匯出：{}".format(name, error))
        grids.append((name, grid.UniqueId, points))
    return sorted(grids, key=lambda item: (item[0], item[1]))


def level_outline(grids):
    points = [point for name, uid, axis in grids for point in axis]
    if not points:
        # No grid footprint: a 10 m square centered on the internal origin.
        half = 5000.0 / FEET_TO_MM
        return [(-half, -half), (half, -half), (half, half),
                (-half, half), (-half, -half)]
    margin = 1000.0 / FEET_TO_MM
    x0 = min(point[0] for point in points) - margin
    x1 = max(point[0] for point in points) + margin
    y0 = min(point[1] for point in points) - margin
    y1 = max(point[1] for point in points) + margin
    return [(x0, y0), (x1, y0), (x1, y1), (x0, y1), (x0, y0)]


def export_geometry(grids, levels, location):
    def coordinates(point):
        if location is None:
            return point
        position = location.GetProjectPosition(DB.XYZ(*point))
        return (position.EastWest, position.NorthSouth, position.Elevation)

    outline = level_outline(grids)
    axes = [(name, uid, [coordinates(point) for point in points])
            for name, uid, points in grids]
    outlines = []
    for level in levels:
        z = level.ProjectElevation
        points = [coordinates((x, y, z)) for x, y in outline]
        outlines.append((level.Name, level.UniqueId, z, points))
    return axes, outlines


def write_model(template, destination, grids, levels):
    profile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)
    local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)
    candidates = (
        os.path.join(profile, ".rhinocode", "py39-rh8", "python.exe"),
        os.path.join(local, "Programs", "Python", "Python39", "python.exe"),
    )
    python = next((path for path in candidates if File.Exists(path)), None)
    if python is None:
        raise IOError(u"找不到 64 位元 Python 3.9。此工具可使用 Rhino 8 的 Python 或使用者安裝的 Python 3.9。")

    writer = os.path.join(os.path.dirname(os.path.abspath(__file__)), "write_3dm.py")
    payload = {
        "template": template,
        "destination": destination,
        "grids": grids,
        "levels": levels,
    }
    job_path = Path.GetTempFileName()
    try:
        File.WriteAllText(job_path, json.dumps(payload, ensure_ascii=True), Encoding.ASCII)
        start = ProcessStartInfo()
        start.FileName = python
        start.Arguments = u'-I -B "{}" "{}"'.format(writer, job_path)
        start.UseShellExecute = False
        start.CreateNoWindow = True
        start.RedirectStandardError = True
        start.StandardErrorEncoding = Encoding.UTF8
        process = Process.Start(start)
        try:
            error = process.StandardError.ReadToEnd().strip()
            process.WaitForExit()
            if process.ExitCode != 0:
                raise IOError(error or u"3DM 寫入程式未能完成。")
        finally:
            process.Dispose()
    finally:
        File.Delete(job_path)


def main():
    doc = revit.doc
    if doc is None or doc.IsFamilyDocument:
        forms.alert(u"請先開啟 Revit 專案。")
        return
    template = TEMPLATE
    if not os.path.isfile(template):
        template = forms.pick_file(file_ext="3dm", title=u"選擇 Rhino Grid／Level 範本")
        if not template:
            return
    coordinate_system = forms.CommandSwitchWindow.show(
        [SHARED, INTERNAL], message=u"選擇 3DM 匯出的座標系統")
    if coordinate_system is None:
        return
    location = doc.ActiveProjectLocation if coordinate_system == SHARED else None
    if coordinate_system == SHARED and location is None:
        forms.alert(u"無法取得目前專案的共享座標位置。")
        return
    suffix = "_Grid_Level_Shared.3dm" if location is not None else "_Grid_Level.3dm"
    destination = forms.save_file(file_ext="3dm", title=u"另存 Rhino Grid 和 Level",
                                  default_name=doc.Title + suffix)
    if not destination:
        return
    if os.path.normcase(os.path.abspath(template)) == os.path.normcase(os.path.abspath(destination)):
        forms.alert(u"請另存新檔，避免覆寫 Rhino 範本。")
        return

    grids = collect_grids(doc)
    levels = sorted(DB.FilteredElementCollector(doc).OfClass(DB.Level),
                    key=lambda level: (level.ProjectElevation, level.Name))
    if not grids and not levels:
        forms.alert(u"目前專案沒有 Grid 或 Level。")
        return
    axes, outlines = export_geometry(grids, levels, location)
    write_model(template, destination, axes, outlines)
    forms.alert(u"已匯出 {} 條 Grid 軸線、{} 個標高點及對應參考外框。\n{}\n\n{}"
                .format(len(axes), len(outlines), coordinate_system, destination))


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        script.get_logger().debug(traceback.format_exc())
        forms.alert(u"匯出失敗：{}".format(error), warn_icon=True)
