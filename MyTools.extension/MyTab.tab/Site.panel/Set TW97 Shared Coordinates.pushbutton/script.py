# -*- coding: utf-8 -*-
"""
Set TW97 Shared Coordinates
============================
透過 Revit ProjectLocation API 設定專案的 Shared Coordinates（共享座標），
以台灣 TWD97 二度分帶座標系統（X=Easting, Y=Northing）為輸入來源。

工作邏輯：
  1. 在作用中的工作平面上鎖點選取已知測量點
  2. 將公尺單位的座標轉換為 Revit 內部單位 feet
  3. 角度以 DMS（度/分/秒）+ East/West 方向輸入，與 Revit Site 對話框格式一致
  4. 呼叫 ProjectLocation.SetProjectPosition() 將輸入座標指定給選取點

注意：本工具僅修改座標設定，不移動任何模型幾何。

角度對應規則（與 Revit Site 對話框一致）：
  Revit UI「Angle from Project North to True North」
    West → angle_rad = -abs(angle_rad)   ← Project North 在 True North 東側
    East → angle_rad = +abs(angle_rad)   ← Project North 在 True North 西側

Author  : CP
Version : 1.2
Revit   : 2024
pyRevit : 4.8+
"""

import math
import clr

# ── Revit API ──────────────────────────────────────────────────────────────
clr.AddReference("RevitAPI")
clr.AddReference("RevitAPIUI")
from Autodesk.Revit.DB import (
    Transaction,
    TransactionStatus,
    ProjectPosition,
    XYZ,
)
from Autodesk.Revit.Exceptions import InvalidOperationException, OperationCanceledException
from Autodesk.Revit.UI.Selection import ObjectSnapTypes

# ── Windows Forms（多欄位輸入用）──────────────────────────────────────────
clr.AddReference("System.Windows.Forms")
clr.AddReference("System.Drawing")
import System.Windows.Forms as WinForms
import System.Drawing as Drawing

# ── Revit 文件 ─────────────────────────────────────────────────────────────
uidoc = __revit__.ActiveUIDocument
doc = uidoc.Document


# ═══════════════════════════════════════════════════════════════════════════
#  常數
# ═══════════════════════════════════════════════════════════════════════════

METERS_TO_FEET = 3.28083989501312   # 1 公尺 = 3.28083... feet


# ═══════════════════════════════════════════════════════════════════════════
#  輔助函式
# ═══════════════════════════════════════════════════════════════════════════

def m_to_ft(value_m):
    """將公尺轉換為 Revit 內部單位（feet）。"""
    return value_m * METERS_TO_FEET


def dms_to_decimal(deg, minutes, sec):
    """將度分秒（DMS）轉換為十進位角度（decimal degrees）。"""
    return abs(deg) + abs(minutes) / 60.0 + abs(sec) / 3600.0


def parse_float(text, default=0.0, field_name=u"欄位"):
    """
    將字串解析為浮點數。
    - 空白時回傳 default
    - 非數字時拋出 ValueError（含欄位名稱）
    """
    text = text.strip()
    if text == "":
        return default
    try:
        value = float(text)
    except ValueError:
        raise ValueError(u"「{}」輸入不合法，請輸入數字：{}".format(field_name, text))
    if math.isnan(value) or math.isinf(value):
        raise ValueError(u"「{}」請輸入有限數值。".format(field_name))
    return value


def parse_int(text, default=0, field_name=u"欄位"):
    """
    將字串解析為整數（0–59 範圍）。
    - 空白時回傳 default
    - 非整數時拋出 ValueError
    """
    text = text.strip()
    if text == "":
        return default
    try:
        val = int(text)
    except ValueError:
        raise ValueError(u"「{}」請輸入整數（0–59）：{}".format(field_name, text))
    if val < 0 or val > 59:
        raise ValueError(u"「{}」必須在 0–59 之間，目前輸入：{}".format(field_name, val))
    return val


# ═══════════════════════════════════════════════════════════════════════════
#  輸入視窗（Windows Forms）
# ═══════════════════════════════════════════════════════════════════════════

# 版面常數
_PAD        = 20          # 左邊距
_LBL_W      = 180         # 標籤欄寬
_FIELD_X    = _PAD + _LBL_W  # 輸入欄起始 X
_FORM_W     = 520         # 視窗寬度
_ROW_H      = 34          # 列高
_FONT       = Drawing.Font("Segoe UI", 9)


def _label(text, x, y, w=_LBL_W, h=22):
    """建立並回傳一個 Label 控件。"""
    lbl = WinForms.Label()
    lbl.Text = text
    lbl.Location = Drawing.Point(x, y + 3)
    lbl.Width = w
    lbl.Height = h
    lbl.Font = _FONT
    return lbl


def _textbox(x, y, w=100, text=""):
    """建立並回傳一個 TextBox 控件。"""
    tb = WinForms.TextBox()
    tb.Location = Drawing.Point(x, y)
    tb.Width = w
    tb.Text = text
    tb.Font = _FONT
    return tb


class TW97InputForm(WinForms.Form):
    """
    多欄位輸入表單，角度格式與 Revit Location and Site 對話框一致：
      度（°）  分（'）  秒（"）  方向（East / West）
    """

    def __init__(self, control_point):
        self.Text = "Set TW97 Shared Coordinates"
        self.Width = _FORM_W
        self.AutoSize = True
        self.AutoSizeMode = WinForms.AutoSizeMode.GrowAndShrink
        self.StartPosition = WinForms.FormStartPosition.CenterScreen
        self.FormBorderStyle = WinForms.FormBorderStyle.FixedDialog
        self.MaximizeBox = False
        self.MinimizeBox = False
        self.Padding = WinForms.Padding(0, 0, 0, 12)

        # 表單顯示後重設所有 TextBox 游標到最左側，避免文字被右切
        self.Shown += self._on_shown

        self._controls = []  # 暫存，最後一次 Add
        y = 16
        self._controls.append(_label(
            u"已選模型點（內部座標，m）  X {:.3f}    Y {:.3f}    Z {:.3f}".format(
                control_point.X / METERS_TO_FEET,
                control_point.Y / METERS_TO_FEET,
                control_point.Z / METERS_TO_FEET),
            _PAD, y, w=_FORM_W - _PAD * 2 - 16))
        y += _ROW_H

        # ── Easting ──────────────────────────────────────────────────────
        y = self._add_coord_row(y,
            label=u"TW97 Easting / X (m)",
            attr="txt_easting")

        # ── Northing ─────────────────────────────────────────────────────
        y = self._add_coord_row(y,
            label=u"TW97 Northing / Y (m)",
            attr="txt_northing")

        # ── Elevation ────────────────────────────────────────────────────
        y = self._add_coord_row(y,
            label=u"Elevation / Z (m)",
            attr="txt_elevation")

        # ── 分隔線 ────────────────────────────────────────────────────────
        sep = WinForms.Label()
        sep.BorderStyle = WinForms.BorderStyle.Fixed3D
        sep.Location = Drawing.Point(_PAD, y + 4)
        sep.Width = _FORM_W - _PAD * 2 - 16
        sep.Height = 2
        self._controls.append(sep)
        y += 18

        # ── Angle from Project North to True North（DMS + East/West）────
        lbl_section = _label(
            u"Angle from Project North to True North :",
            _PAD, y, w=_FORM_W - _PAD * 2 - 16)
        lbl_section.Font = Drawing.Font("Segoe UI", 9, Drawing.FontStyle.Bold)
        self._controls.append(lbl_section)
        y += _ROW_H - 4

        self.chk_keep_angle = WinForms.CheckBox()
        self.chk_keep_angle.Text = u"沿用目前的專案北／真北角度"
        self.chk_keep_angle.Location = Drawing.Point(_PAD, y)
        self.chk_keep_angle.AutoSize = True
        self.chk_keep_angle.Font = _FONT
        self.chk_keep_angle.Checked = True
        self._controls.append(self.chk_keep_angle)
        y += _ROW_H

        # DMS 欄位
        x = _FIELD_X

        # Degrees（最多 3 位，如 180）
        self.txt_deg = _textbox(x, y, w=58, text="0")
        self._controls.append(self.txt_deg)
        x += 62
        self._controls.append(_label(u"°", x - 8, y, w=16))

        # Minutes（0–59）
        self.txt_min = _textbox(x, y, w=50, text="0")
        self._controls.append(self.txt_min)
        x += 54
        self._controls.append(_label(u"'", x - 8, y, w=16))

        # Seconds（0–59.99）
        self.txt_sec = _textbox(x, y, w=62, text="0")
        self._controls.append(self.txt_sec)
        x += 66
        self._controls.append(_label(u'"', x - 8, y, w=16))

        # Direction ComboBox（East / West，與 Revit UI 一致）
        self.cmb_dir = WinForms.ComboBox()
        self.cmb_dir.Location = Drawing.Point(x, y)
        self.cmb_dir.Width = 80
        self.cmb_dir.Font = _FONT
        self.cmb_dir.DropDownStyle = WinForms.ComboBoxStyle.DropDownList
        self.cmb_dir.Items.Add("West")
        self.cmb_dir.Items.Add("East")
        self.cmb_dir.SelectedIndex = 0
        self._controls.append(self.cmb_dir)
        self.chk_keep_angle.CheckedChanged += self._on_keep_angle_changed
        self._on_keep_angle_changed(None, None)
        y += _ROW_H + 4

        # ── 提示文字 ──────────────────────────────────────────────────────
        lbl_hint = WinForms.Label()
        lbl_hint.Text = (
            u"輸入所選測量點的 TWD97 東距、北距與高程，單位為公尺。\n"
            u"點選位置以目前工作平面為準，請確認它通過測量點。"
        )
        lbl_hint.Location = Drawing.Point(_PAD, y)
        lbl_hint.Width = _FORM_W - _PAD * 2 - 16
        lbl_hint.Height = 52
        lbl_hint.Font = Drawing.Font("Segoe UI", 8)
        lbl_hint.ForeColor = Drawing.Color.Gray
        self._controls.append(lbl_hint)
        y += 58

        # ── OK / Cancel 按鈕 ──────────────────────────────────────────────
        btn_ok = WinForms.Button()
        btn_ok.Text = u"確定（Apply）"
        btn_ok.Location = Drawing.Point(_PAD, y)
        btn_ok.Width = 120
        btn_ok.Font = _FONT
        btn_ok.DialogResult = WinForms.DialogResult.OK
        self._controls.append(btn_ok)
        self.AcceptButton = btn_ok

        btn_cancel = WinForms.Button()
        btn_cancel.Text = u"取消"
        btn_cancel.Location = Drawing.Point(_PAD + 132, y)
        btn_cancel.Width = 80
        btn_cancel.Font = _FONT
        btn_cancel.DialogResult = WinForms.DialogResult.Cancel
        self._controls.append(btn_cancel)
        self.CancelButton = btn_cancel
        y += 38

        # 設定視窗高度（AutoSize GrowOnly 有時不可靠，手動補一下）
        self.ClientSize = Drawing.Size(_FORM_W - 16, y)

        # 一次加入全部控件
        for c in self._controls:
            self.Controls.Add(c)

    # ── Shown 事件：重設所有 TextBox 游標到最左 ──────────────────────────
    def _on_shown(self, sender, e):
        """表單顯示後把每個 TextBox 的游標移到最左側，避免預設值被右截。"""
        for tb in [self.txt_easting, self.txt_northing, self.txt_elevation,
                   self.txt_deg, self.txt_min, self.txt_sec]:
            tb.SelectionStart = 0
            tb.SelectionLength = 0

    def _on_keep_angle_changed(self, sender, e):
        for field in (self.txt_deg, self.txt_min, self.txt_sec, self.cmb_dir):
            field.Enabled = not self.chk_keep_angle.Checked

    # ── 座標列輔助 ────────────────────────────────────────────────────────
    def _add_coord_row(self, y, label, attr):
        """加入一列「標籤 + TextBox」，回傳下一列的 y。"""
        self._controls.append(_label(label, _PAD, y))
        tb = _textbox(_FIELD_X, y, w=160)
        setattr(self, attr, tb)
        self._controls.append(tb)
        return y + _ROW_H

    # ── 讀取結果 ──────────────────────────────────────────────────────────
    @property
    def direction_west(self):
        """True → West；False → East"""
        return self.cmb_dir.SelectedItem == "West"


# ═══════════════════════════════════════════════════════════════════════════
#  輸入驗證
# ═══════════════════════════════════════════════════════════════════════════

def validate_inputs(form, current_angle):
    """
    從表單讀取並驗證所有使用者輸入。
    回傳東距、北距、高程（公尺）及真北角度（弧度）。
    若驗證失敗則拋出 ValueError。
    """
    # 座標欄位
    if form.txt_easting.Text.strip() == "":
        raise ValueError(u"TW97 Easting 不可為空白，請輸入數字。")
    if form.txt_northing.Text.strip() == "":
        raise ValueError(u"TW97 Northing 不可為空白，請輸入數字。")
    if form.txt_elevation.Text.strip() == "":
        raise ValueError(u"Elevation 不可為空白，請輸入數字（高程為零時請填 0）。")

    easting_m   = parse_float(form.txt_easting.Text,   field_name=u"TW97 Easting")
    northing_m  = parse_float(form.txt_northing.Text,  field_name=u"TW97 Northing")
    elevation_m = parse_float(form.txt_elevation.Text, field_name=u"Elevation")

    if form.chk_keep_angle.Checked:
        return easting_m, northing_m, elevation_m, current_angle

    # 角度 DMS
    deg_val = parse_float(form.txt_deg.Text, default=0.0, field_name=u"角度（度）")
    min_val = parse_int(form.txt_min.Text,   default=0,   field_name=u"角度（分）")
    sec_val = parse_float(form.txt_sec.Text, default=0.0, field_name=u"角度（秒）")

    if deg_val < 0:
        raise ValueError(u"角度（度）不可為負數，方向請用 East / West 選擇。")
    if sec_val < 0 or sec_val >= 60:
        raise ValueError(u"角度（秒）必須在 0–59.99 之間。")

    angle_decimal = dms_to_decimal(deg_val, min_val, sec_val)
    if angle_decimal > 180:
        raise ValueError(u"專案北／真北角度不可超過 180°。")
    angle_rad = math.radians(angle_decimal)
    if form.direction_west:
        angle_rad = -angle_rad
    return easting_m, northing_m, elevation_m, angle_rad


# ═══════════════════════════════════════════════════════════════════════════
#  座標寫入
# ═══════════════════════════════════════════════════════════════════════════

def position_in_meters(position):
    return (position.EastWest / METERS_TO_FEET,
            position.NorthSouth / METERS_TO_FEET,
            position.Elevation / METERS_TO_FEET)


def apply_project_position(project_location, control_point, easting_m, northing_m,
                           elevation_m, angle_rad):
    """將輸入座標指定給選取點，並向 Revit 核對讀回值後提交。"""
    requested = (easting_m, northing_m, elevation_m)
    position = ProjectPosition(m_to_ft(easting_m), m_to_ft(northing_m),
                               m_to_ft(elevation_m), angle_rad)

    with Transaction(doc, "Set TW97 Shared Coordinates") as transaction:
        transaction.Start()
        try:
            project_location.SetProjectPosition(control_point, position)
            doc.Regenerate()
            actual = project_location.GetProjectPosition(control_point)
            if any(abs(value - target) > 0.0005
                   for value, target in zip(position_in_meters(actual), requested)):
                raise ValueError(u"選取點的共享座標讀回值與輸入值不符。")
            origin = project_location.GetProjectPosition(XYZ.Zero)
        except Exception:
            transaction.RollBack()
            raise
        if transaction.Commit() != TransactionStatus.Committed:
            raise ValueError(u"Revit 未完成共享座標的提交。")

    return actual, origin


# ═══════════════════════════════════════════════════════════════════════════
#  完成確認訊息
# ═══════════════════════════════════════════════════════════════════════════

def decimal_to_dms_str(decimal_deg):
    """將十進位角度轉回 D° M' S" 字串，方便確認訊息顯示。"""
    total_sec = round(abs(decimal_deg) * 3600, 2)
    d = int(total_sec // 3600)
    m = int((total_sec % 3600) // 60)
    s = total_sec % 60
    return u'{}° {}\' {:.2f}"'.format(d, m, s)


def show_result(actual, origin, location_name):
    """跳出執行結果確認視窗。"""
    angle_deg = (math.degrees(actual.Angle) + 180.0) % 360.0 - 180.0
    direction = "West" if angle_deg < 0 else "East"
    dms_str = decimal_to_dms_str(angle_deg)
    msg = (
        u"共享座標設定完成（{}）\n\n".format(location_name)
        + u"所選測量點（Revit 讀回值）\n"
        + u"  E {:.3f} m    N {:.3f} m    Z {:.3f} m\n\n".format(
            *position_in_meters(actual))
        + u"Internal Origin（共享座標）\n"
        + u"  E {:.3f} m    N {:.3f} m    Z {:.3f} m\n\n".format(
            *position_in_meters(origin))
        + u"專案北／真北角度  {} {}".format(dms_str, direction))
    WinForms.MessageBox.Show(
        msg,
        "Set TW97 Shared Coordinates",
        WinForms.MessageBoxButtons.OK,
        WinForms.MessageBoxIcon.Information
    )


# ═══════════════════════════════════════════════════════════════════════════
#  主程式
# ═══════════════════════════════════════════════════════════════════════════

def main():
    snaps = (ObjectSnapTypes.Endpoints | ObjectSnapTypes.Intersections |
             ObjectSnapTypes.Midpoints | ObjectSnapTypes.Points)
    try:
        control_point = uidoc.Selection.PickPoint(
            snaps, u"請在目前工作平面鎖點選取已知測量點（Esc 取消）。")
    except OperationCanceledException:
        return
    except InvalidOperationException:
        WinForms.MessageBox.Show(
            u"目前視圖無法在工作平面上選點。請切換到模型視圖，"
            u"並設定通過測量點的工作平面後重試。",
            u"無法選取測量點",
            WinForms.MessageBoxButtons.OK,
            WinForms.MessageBoxIcon.Warning)
        return

    project_location = doc.ActiveProjectLocation
    current_angle = project_location.GetProjectPosition(XYZ.Zero).Angle
    form = TW97InputForm(control_point)
    try:
        while form.ShowDialog() == WinForms.DialogResult.OK:
            try:
                inputs = validate_inputs(form, current_angle)
                break
            except ValueError as ex:
                WinForms.MessageBox.Show(
                    ex.args[0], u"輸入錯誤", WinForms.MessageBoxButtons.OK,
                    WinForms.MessageBoxIcon.Error)
        else:
            return
    finally:
        form.Dispose()

    try:
        actual, origin = apply_project_position(project_location, control_point, *inputs)
    except Exception as ex:
        WinForms.MessageBox.Show(
            u"寫入 Revit 時發生錯誤：\n{}".format(ex),
            u"執行錯誤",
            WinForms.MessageBoxButtons.OK,
            WinForms.MessageBoxIcon.Error
        )
        return

    show_result(actual, origin, project_location.Name)


if __name__ == "__main__":
    main()
