# MyPyrevitTools (MyTab)

This repository contains multiple custom pyRevit tools, primarily divided into eight main panels: **GreenBuilding**, **Data**, **Views edit**, **Sheet**, **Rooms**, **Model**, **Line Work**, and **Site**. These panels provide functionalities for calculating window areas for green building daily energy saving indicators, bidirectional export and import of Revit parameters with external CSV spreadsheets, batch editing view data, batch management of sheet title blocks, automatic creation of spatial boundaries, exporting painted model face boundaries for Rhino/D5 workflows, line geometry tools for closing open corners, and setting TW97 shared coordinates.

此資料夾包含多個自訂的 pyRevit 工具，主要分為八大面板：**GreenBuilding**、**Data**、**Views edit**、**Sheet**、**Rooms**、**Model**、**Line Work** 與 **Site**，分別提供綠建築日常節能指標檢核的開窗面積計算、Revit 參數與外部 CSV 表單的雙向匯出與匯入回寫功能、視圖資料批次編輯、圖紙圖框批次管理、空間邊界自動建立、模型 Paint / Split Face 邊界匯出，線段幾何工具（閉合開口轉角），以及 TW97 共享座標設定。

## 🛠️ 工具清單與功能說明 / Tool List and Features

### 1. WindowOrientation (外殼等價開窗面積計算 / Equivalent Window Area Calculation)
- **位置 / Location**: `MyTab` tab -> `GreenBuilding` panel
- **功能描述 / Description**:
  Automatically collects windows and curtain walls in the model, and calculates the corresponding azimuth angle and solar radiation correction factor (fk) based on regional climate, True North, or Project North. It calculates the "Envelope Equivalent Window Area (ΣAgi*fk*Ki)" for each window and exports it as a CSV report for Taiwan's Green Building Daily Energy Saving Indicator (Req) review.
  自動收集模型中的窗戶（Windows）與幕牆（Curtain Wall, DW），並依地區氣候、真北或專案北的方向，計算出對應的方位角及日射修正係數（fk）。最終計算出各窗戶的「外殼等價開窗面積（ΣAgi*fk*Ki）」，並匯出為 CSV 報表，方便進行台灣綠建築日常節能指標 (Req) 之檢核計算。
- **特色亮點 / Key Features**:
  - **Built-in Climate Data (內建氣候區數據)**: Supports region selection to automatically apply the corresponding solar radiation correction factor.
  - **Orientation Switch (方位切換)**: Choose between "True North" or "Project North" for accurate 16-direction window judgment.
  - **Curtain Wall Support (支援幕牆)**: Target windows, curtain walls, or both for calculation.
  - **Automated Reporting (自動輸出報表)**: Generates summary (`Req_D1_rows.csv`) and detailed (`Req_instances.csv`) reports.

---

### Data 面板工具 (CSV 資料匯出/匯入) / Data Panel Tools (CSV Export/Import)

#### 2. Import Sheet CSV (自 CSV 批次回寫圖框參數 / Batch Update Titleblock Parameters from CSV)
- **位置 / Location**: `MyTab` tab -> `Data` panel -> `CSVTools` stack
- **功能描述 / Description**:
  Updates parameters for Revit Sheets and Titleblocks from an external CSV file using a Unique Identifier for matching. It syncs the data back to the Revit project without relying on native Revit schedules.
  將外部編輯好的 CSV 表單資料，透過指定的**獨特碼 (Unique Identifier)** 進行比對，將整批資料回寫同步至 Revit 專案的「圖紙 (Views Sheet)」以及「圖紙上的圖框實體 (Title Block)」內部參數。
- **特色亮點 / Key Features**:
  - **Custom Unique Key (自訂辨識鍵值)**: Flexibly assign any CSV column as the matching key.
  - **High Encoding Compatibility (高相容性編碼讀取)**: Supports UTF-8, UTF-8-sig, and CP950/Big5 natively.
  - **Flexible Mapping (彈性對應建置)**: Users can map CSV columns to Revit parameters directly from the UI.
  - **Smart Parameter Mapping & Caching (智慧參數對應與快取)**: Caches one-time user inputs for unmatched CSV headers for future use.
  - **Safe Transaction (安全防護機制)**: Built-in rollback functionality to prevent data corruption on errors.

#### 3. Export Room CSV (匯出房間參數至 CSV / Export Room Parameters to CSV)
- **位置 / Location**: `MyTab` tab -> `Data` panel -> `CSVTools` stack
- **功能描述 / Description**:
  Collects placed Rooms in the model, allows users to select parameters to export (number, name, area, finishes, etc.), and generates a UTF-8 CSV file for easy editing in Excel.
  自動收集模型中已放置的房間 (Rooms)，讓使用者勾選欲匯出的參數，並將資料整理匯出為 CSV。
- **特色亮點 / Key Features**:
  - **Auto Unit Conversion (自動轉換 Revit 單位)**: Retrieves formatted values shown in Revit UI instead of raw internal units.
  - **Smart Pre-selection (智慧預選)**: Memorizes and pre-selects commonly used room parameter fields.

#### 4. Import Room CSV (自 CSV 批次回寫房間參數 / Batch Update Room Parameters from CSV)
- **位置 / Location**: `MyTab` tab -> `Data` panel -> `CSVTools` stack
- **功能描述 / Description**:
  Reads externally modified room CSV files and updates room parameters (department, name, finishes, etc.) in Revit using a specified matching key (default is room number).
  讀取外部修改好的房間 CSV 檔案，使用指定的「對應鍵」將修改後的資料回寫至 Revit 的房間參數中。
- **特色亮點 / Key Features**:
  - **Unit System Parsing (支援單位系統解析)**: Parses strings with units via Revit's UnitUtils to ensure correct internal values.
  - **Read-Only Protection (避免唯讀屬性錯誤)**: Safely ignores read-only properties (like Area) to ensure smooth execution.

---

### Views edit Panel Tools (View CSV Export/Import)

> Tools in this panel are displayed as a vertical stack in the Revit Ribbon.

#### Export views CSV
- **Location**: `MyTab` tab -> `Views edit` panel -> `Views` stack
- **Description**:
  Exports project view data to a UTF-8 CSV file for editing in Excel. The exported CSV includes `ElementId`, `UniqueId`, `View Type`, and `Current View Name` as reference columns, then appends user-selected view parameters.
- **Key Features**:
  - **Stable matching columns**: Includes both `UniqueId` and `ElementId` so edited rows can be matched back to the original Revit views during import.
  - **Editable parameter selection**: Lets users choose which view parameters to export.
  - **View-focused collection**: Excludes sheets, view templates, and internal browser views while keeping normal project views and schedule views.
  - **Excel-friendly CSV**: Writes UTF-8 with BOM for smoother Traditional Chinese and mixed-language editing in Excel.

#### Import views CSV
- **Location**: `MyTab` tab -> `Views edit` panel -> `Views` stack
- **Description**:
  Imports edited view CSV files back into Revit. The tool matches rows by `UniqueId` first and falls back to `ElementId`, then lets users select which CSV columns should be written back.
- **Key Features**:
  - **Safe view matching**: Uses `UniqueId` first, with `ElementId` as a fallback.
  - **Column-level control**: Lets users choose which columns to import, avoiding accidental edits.
  - **View name updates**: Supports renaming views through the `View Name` column.
  - **Protected reference columns**: Keeps `ElementId`, `UniqueId`, `View Type`, and `Current View Name` as read-only reference columns during import.

---

### Sheet 面板工具 (圖紙/圖框管理) / Sheet Panel Tools (Sheet/Titleblock Management)

> 此面板的工具以垂直疊排 (Stack) 方式顯示於 Revit Ribbon。
> Tools in this panel are displayed as a vertical stack in the Revit Ribbon.

#### 5. Change TitleBlock (批次更換圖框 / Batch Change TitleBlock)
- **位置 / Location**: `MyTab` tab -> `Sheet` panel -> `SheetTools` stack
- **功能描述 / Description**:
  Batch change the TitleBlock Type for selected sheets. Uses `ChangeTypeId()` to preserve TitleBlock position and shared parameter values.
  批次更換所選圖紙的圖框類型 (TitleBlock Type)。使用 `ChangeTypeId()` 保留圖框位置與共用參數值。
- **特色亮點 / Key Features**:
  - **Multi-select Sheets (多選圖紙)**: Built-in sheet selector supporting multi-selection and filtering.
  - **Pre-execution Preview (執行前預覽)**: Lists the current TitleBlock status of each sheet before execution.
  - **Safe Replacement (安全替換)**: Preserves element positions and parameters using `ChangeTypeId()`.
  - **Smart Skip (智慧跳過)**: Skips sheets that already have the target TitleBlock applied.

#### 7. Sync Viewport Pos (同步視圖位置 / Sync Viewport Position)
- **位置 / Location**: `MyTab` tab -> `Sheet` panel -> `SheetTools` stack
- **功能描述 / Description**:
  Uses a selected Viewport on the active sheet as the position reference, then batch-applies its XY center coordinate to matching Viewports on other selected sheets. Supports keyword search for filtering view names.
  以目前圖紙上選取的視圖 (Viewport) 位置為基準，批次將其 XY 中心座標套用至其他圖紙上的對應視圖。支援輸入關鍵字搜尋視圖名稱，適用於「YY Plan」、「XX Section」等命名規則的大量視圖對位。
- **特色亮點 / Key Features**:
  - **Keyword Filter (關鍵字搜尋)**: Filter viewports by name keyword (e.g. "plan", "section") across all target sheets.
  - **Multi-sheet Apply (多圖紙批次套用)**: Select multiple target sheets from a list dialog.
  - **Ambiguity Handling (多重匹配處理)**: When multiple viewports match the keyword on a sheet, prompts the user to choose the correct one.
  - **XY-only Sync (僅同步 XY)**: Preserves each viewport's Z value; only overrides X and Y position.
  - **Result Report (執行結果報告)**: Shows a summary of successfully updated sheets and skipped sheets after completion.

---

### Site 面板工具 (共享座標設定) / Site Panel Tools (Shared Coordinates)

#### 6. Set TW97 Shared Coordinates (設定 TW97 共享座標 / Set TW97 Shared Coordinates)
- **位置 / Location**: `MyTab` tab -> `Site` panel
- **功能描述 / Description**:
  Sets the TW97 shared coordinates (Easting/X, Northing/Y, Elevation/Z, and True North angle) for the Revit project. Coordinates are input in meters and automatically converted to Revit's internal units (feet and radians), aligning the project position with the Internal Origin.
  透過輸入台灣 TWD97 二度分帶座標系統（X=Easting, Y=Northing）、高程（Elevation/Z）與真北旋轉角度，設定 Revit 專案的共享座標。輸入單位為公尺，系統會自動轉換為 Revit 內部單位（feet 與弧度），並以 Internal Origin（內部原點）作為對應參考基準。
- **特色亮點 / Key Features**:
  - **DMS Angle Input (DMS 角度輸入)**: Allows entering the Angle from Project North to True North in Degrees-Minutes-Seconds (DMS) format, matching Revit's native Location and Site dialog.
  - **East/West Direction Dropdown (東西向下拉選單)**: Offers East/West selection for angle direction compatibility.
  - **Safe Transaction (安全交易機制)**: Wrapped in a Revit API Transaction to ensure database integrity.

### Rooms 面板工具 (空間邊界/尺度設定) / Rooms Panel Tools (Space Boundaries/Dimensions)

> 此面板的工具以垂直疊排 (Stack) 方式顯示於 Revit Ribbon。
> Tools in this panel are displayed as a vertical stack in the Revit Ribbon.

#### 8. Boundary create (自動建立房間邊界與標註 / Auto-create Room Boundaries and Dimensions)
- **位置 / Location**: `MyTab` tab -> `Rooms` panel -> `Rooms` stack
- **功能描述 / Description**:
  Automatically selects Rooms in Revit and generates Detail Curves, Area Boundary Lines, and Length Dimensions in target plan views (like Area Plans) based on user requirements.
  自動選取 Revit 內的房間（Rooms），並依據需求在指定的目標平面視圖中建立對應的細部線、面積邊界線以及長度標註。
- **特色亮點 / Key Features**:
  - **Multi-functional Creation (多功能建立)**: Converts room geometry boundaries to detail or area boundary lines.
  - **Cross-view Processing (跨視圖處理)**: Supports different Levels and Target Views (prioritizing Area Plans).
  - **Error Handling & Prevention (預設防呆與錯誤處理)**: Accurately grabs boundaries via Revit API with duplicate dimension prevention.

#### 9. Place Room by (對齊放置房間 / Place Rooms By Reference)
- **位置 / Location**: `MyTab` tab -> `Rooms` panel -> `Rooms` stack
- **功能描述 / Description**:
  Batch places new rooms on target levels at the exact same XY coordinates as selected rooms from a reference level. Automatically copies Name, Department, and Comments, and applies flexible room numbering rules (e.g., smart first-digit substitution for floors).
  在不同的相似目標樓層中，依據所選參考樓層的房間配置，在相同的平面 XY 坐標處自動對齊放置房間。同時複製房間的名稱、部門、註解，並提供彈性的房號變更規則（如智能替換首字，101 變 201）。
- **特色亮點 / Key Features**:
  - **Smart Renumbering (智能房號規則)**: Supports "Smart first-digit substitution" (e.g., 101 -> 201 on 2F), "Keep same", and "Add prefix" options.
  - **Parameter Synchronization (參數同步複製)**: Automatically copies Name, Department, and Comments parameters.
  - **Skip Non-enclosed Regions (防呆跳過非封閉區)**: Gracefully skips coordinates that are not enclosed, summarizing them in a final execution report without crashing.

---

### Model 面板工具 (模型幾何匯出) / Model Panel Tools (Model Geometry Export)

#### 10. Export Painted Faces (匯出 Split Face / Paint 邊界給 Rhino)
- **位置 / Location**: `MyTab` tab -> `Model` panel
- **功能描述 / Description**:
  Exports Revit faces that were split with Split Face and assigned materials with Paint into Rhino-friendly boundary files. The recommended output is DXF boundary curves for editing and rebuilding clean planar surfaces in Rhino; optional OBJ/MTL export is also available as a triangulated visual/material reference.
  將 Revit 中使用 Split Face 分割並以 Paint 指定材質的面匯出為 Rhino 友善的邊界檔案。建議使用 DXF 邊界曲線做後續編輯與重建乾淨平面；OBJ/MTL 則可作為三角網格的視覺與材質參考。
- **主要功能 / Key Features**:
  - **DXF boundary export**: Writes each painted face or Split Face region as closed 3D polyline boundary loops, using millimeter coordinates.
  - **Split Face region support**: Reads `Face.HasRegions` and `Face.GetRegions()` so split-and-painted regions export separately instead of one large host face.
  - **Material layers**: Places each Paint material on its own DXF layer with an ASCII-safe layer key, while the summary CSV preserves the original Revit material name.
  - **OBJ reference export**: Optionally exports triangulated OBJ mesh plus MTL material data for visual checking, not primary Rhino editing.
  - **Export scopes**: Supports selected elements, visible elements in the active view, or the entire model.
  - **Rhino workflow**: Import DXF, select loops by material layer, then use `Join` and `PlanarSrf` to rebuild editable planar surfaces for downstream SketchUp / D5 render workflows.

---

### Line Work 面板工具 (線段幾何工具) / Line Work Panel Tools (Line Geometry)

#### 11. Chamfer Lines (延伸線段至交點封閉轉角 / Extend Lines to Intersection)
- **位置 / Location**: `MyTab` tab -> `Line Work` panel
- **功能描述 / Description**:
  Selects multiple line segments (Detail Lines, Room Separation Lines, or Area Boundary Lines) and automatically extends each line's near-endpoint to the mathematical intersection with its neighbouring line, closing open corners cleanly in a single transaction.
  選取多條線段（Detail Lines、Room Separation Lines、Area Boundary Lines），自動計算相鄰線段的延伸交點，並將各線端點移動到該交點，以一次 Transaction 完成所有開口轉角的封閉。
- **特色亮點 / Key Features**:
  - **Multi-type Support (多線型支援)**: Works with Detail Lines, Room Boundary, and Area Boundary lines in one operation.
  - **Interactive or Pre-select (互動式或預選)**: Pre-select lines before running, or pick interactively after launching the tool.
  - **Adjustable Gap Threshold (可調整端點偵測閾值)**: User inputs the gap-detection distance (default 100 mm) each run.
  - **Exact Intersection (精確數學交點)**: Uses 2-D parametric line intersection; parallel lines are automatically skipped with a report.
  - **Safe Undo (單一 Transaction / Undo 安全)**: All changes are wrapped in one transaction — a single Ctrl+Z restores everything.

---

## 📥 安裝與路徑設定 / Installation and Path Configuration
The tools are packaged as a `MyTools.extension` extension. Add the path of this folder via the pyRevit Settings Manager (Settings -> Custom Extension Directories) and Reload to show the `MyTab` tab in the top menu.
工具已經封裝為 `MyTools.extension` 擴充套件格式。可以透過 pyRevit 設定管理員將此資料夾的路徑加入，並重新載入 (Reload) 以在上方選單列顯示 `MyTab` 標籤。
