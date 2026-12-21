# Export Rhino Datums

將整個 `Export Rhino Datums.pushbutton` 資料夾放進現有的 `MyTools.extension\MyTab.tab\Model.panel`，再由 pyRevit 執行 Reload。按 **MyTab → Model → Export Rhino Datums**，選擇座標系統及輸出路徑。匯出完成後可在 Rhino 開啟 3DM。

匯出使用 Rhino 8 已安裝的 Python 3.9，或 Windows 使用者安裝的標準 64 位元 Python 3.9。套件自帶 `rhino3dm`，不必啟動 Rhino、Rhino.Inside 或 Grasshopper。

預設從 `D:\mywork\Project-data\Modeling\Template_Grid and Layers set up\Rhino-Revit_Template.3dm` 開啟範本副本。找不到才請你選檔。輸出保留範本單位、圖層與其他圖層上的物件。Grid 和 Level 圖層內原有的物件會在輸出副本換成這次匯出的多段線。

- **Grid** 寫入 `Revit 建模::Grid`，保留軸號及 Revit UniqueId。取內部 Z=0 的平面軸線，再轉到所選座標系統。直線 Grid 為兩點多段線。弧形 Grid 折線化，弦高誤差上限 1 mm。多段 Grid 分段匯出，物件名稱帶段號。
- **Level** 寫入 `Revit 建模::Level`。範本若無此圖層，會新增藍色子圖層。每個 Level 使用相同的 XY 外框，以 Grid 範圍向外加 1 m，Z 採 Revit ProjectElevation。無 Grid 時用以原點為中心的 10 m × 10 m 外框。
- 讀取目前專案的 Grid 和 Level。連結模型與圖面專屬的 2D 軸線長度不在匯出範圍。匯出過程只讀取 Revit 模型。

**共享座標**採目前啟用的 Revit 專案位置。3DM 的 X 對應東向、Y 對應北向、Z 對應共享標高，套用專案北到真北的旋轉。**內部座標**保留 Revit Internal Origin，適合用回現有 Rhino→Revit GH。兩種座標都會把 Revit API 的英尺換算為 3DM 範本單位。預設範本用公尺。

現有的 Rhino→Revit GH 可把直線 Grid 多段線當成直線幾何辨識。弧形 Grid 在這份 3DM 內是折線，原 GH 的直線／真圓弧篩選會跳過這類物件。

## 在 Rhino 建量體後送回 Revit

1. 從 Revit 匯出 Grid 和 Level 時，選 **內部座標（Internal Origin）**。Rhino.Inside 將 Rhino 世界原點對到 Revit 的 Internal Origin，兩邊的 X、Y、Z 軸方向一致。
2. 用匯出的 3DM 建量體，依 Grid 和 Level 定位。保留幾何的世界座標。預設範本的單位是公尺，Revit 的 6000 mm 對應 Rhino 的 6 m。
3. 在同一個 Revit 專案啟動 Rhino.Inside，開啟建好量體的 3DM。在 Grasshopper 引用量體幾何，例如用 `Brep` 參數，再接 `Add DirectShape (Geometry)` 寫入 Revit。
4. 第一次先送一個量體。在 Revit 用平面視圖核對 Grid 交點，再用立面或剖面核對 Level 標高。DirectShape 適合放回量體幾何作為設計參考。

**如果已經用共享座標建模**，把量體送回前，先依匯出時的 Revit 專案位置做反向轉換，將真北旋轉、平面位移和標高偏移還原到內部座標。上述 GH 接法會直接使用輸入幾何的座標，需在接入 DirectShape 前完成轉換。

[Rhino.Inside 原點與軸向說明](https://discourse.mcneel.com/t/shared-coordinate-system/112372/3) · [Rhino.Inside DirectShape 指南](https://www.rhino3d.com/inside/revit/1.0/guides/revit-directshapes)
