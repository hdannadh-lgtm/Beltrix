import sys
import os
import json
import math
import ctypes
from ctypes import wintypes
import winreg

from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QGridLayout, QTabWidget, QLabel, QLineEdit, QPushButton, QCheckBox,
    QComboBox, QFrame, QSystemTrayIcon, QMenu, QFileDialog, QMessageBox,
    QKeySequenceEdit, QSizePolicy
)
from PySide6.QtCore import Qt, QAbstractNativeEventFilter, QTimer, QPointF, QSize
from PySide6.QtGui import (
    QIcon, QPixmap, QPainter, QColor, QFont, QDoubleValidator,
    QIntValidator, QTextDocument, QAction, QPen, QKeySequence, QPolygonF
)
from PySide6.QtPrintSupport import QPrinter
import openpyxl

# ==================== 基础信息与常量 ====================
APP_NAME = "Beltrix"
APP_VERSION = "v1.0.0"
APP_AUTHOR = "hdannadH"
APP_EMAIL = "sml846932957@hotmail.com"
APP_WECHAT = "hdannadH"
APP_URL = "https://github.com/hdannadH/Beltrix"

GATES_TEETH = [
    108, 111, 113, 115, 118, 120, 122, 125, 128, 130, 132,
    137, 143, 151, 158, 160, 166, 168, 174, 177, 178, 181, 183
]

NAVY = "#102538"
YELLOW = "#E5C52F"

BASE_HEIGHT = 488
HELP_EXTRA_HEIGHT = 82

LANG = {
    "zh": {
        "tab_rc": "中心距计算 (RC)",
        "tab_belt": "皮带长度推荐",
        "tab_set": "设置",
        "pitch": "皮带截距 (mm)",
        "front_t": "前带轮齿数 (F)",
        "rear_t": "后带轮齿数 (R)",
        "belt_t": "皮带齿数 (T)",
        "min_rc": "最小中心距 (mm)",
        "max_rc": "最大中心距 (mm)",
        "gates_only": "仅看 Gates 标准齿数",
        "btn_clear": "清空",
        "btn_shot": "一键截图",
        "btn_xlsx": "导出 Excel",
        "btn_pdf": "导出 PDF",
        "copied": "✓ 截图已复制到剪贴板",
        "sec_input": "参数输入",
        "sec_result": "计算结果",
        "sec_rec": "推荐皮带方案 (Top 4)",
        "res_rc": "计算中心距 (mm)",
        "res_min": "最小安装中心距 (-10 mm)",
        "res_ten": "张紧调节中心距 (+2 mm)",
        "res_d1": "前轮节圆直径",
        "res_d2": "后轮节圆直径",
        "res_lp": "皮带节线长度",
        "tag_best": "★ 最优推荐",
        "tag_ok": "✓ 可用",
        "tag_warn": "⚠ 边界参考",
        "help_show": "▸ 展开使用说明",
        "help_hide": "▾ 收起使用说明",
        "help_rc": "1. 输入前后齿数与皮带齿数，结果实时自动计算。\n2. 最小安装 = 中心距 - 10 mm（确保皮带可套入）；张紧调节 = 中心距 + 2 mm（张紧后位置）。\n3. 适用于无张紧轮的开式皮带传动系统。",
        "help_belt": "1. 输入前后齿数及车架后下叉可调中心距范围，系统自动给出最匹配的 4 个方案。\n2. 筛选逻辑：安装需满足(中心距-10 ≥ 最小中心距)，张紧需满足(中心距+2 ≤ 最大中心距)，张紧后居中或略靠后为最优。\n3. 勾选“仅看 Gates 标准齿数”可只从标准规格中推荐。",
        "set_autostart": "开机自动启动",
        "set_startmin": "启动时最小化到系统托盘",
        "set_ontop": "窗口始终置顶锁定",
        "set_hotkey": "预设快捷键",
        "set_custom_hk": "自定义快捷键",
        "btn_apply": "应用",
        "hk_applied": "✓ 快捷键已更新",
        "hk_invalid": "请至少包含 Ctrl/Alt/Shift + 一个按键",
        "set_lang": "界面语言 / Language",
        "about_title": "关于软件",
        "tray_show": "显示 / 隐藏 Beltrix",
        "tray_quit": "退出程序",
        "export_ok": "导出成功！",
        "tip_pin": "窗口置顶锁定",
        "tip_theme": "切换深色 / 浅色模式",
    },
    "en": {
        "tab_rc": "Center Distance",
        "tab_belt": "Belt Length",
        "tab_set": "Settings",
        "pitch": "Belt Pitch (mm)",
        "front_t": "Front Sprocket (F)",
        "rear_t": "Rear Sprocket (R)",
        "belt_t": "Belt Size (T)",
        "min_rc": "Min RC (mm)",
        "max_rc": "Max RC (mm)",
        "gates_only": "Gates Standard Teeth Only",
        "btn_clear": "Clear",
        "btn_shot": "Screenshot",
        "btn_xlsx": "Export Excel",
        "btn_pdf": "Export PDF",
        "copied": "✓ Screenshot copied to clipboard",
        "sec_input": "Components",
        "sec_result": "Results",
        "sec_rec": "Recommended Belts (Top 4)",
        "res_rc": "CENTER DISTANCE (MM)",
        "res_min": "MIN INSTALL RC (-10 MM)",
        "res_ten": "TENSIONED RC (+2 MM)",
        "res_d1": "Front Pitch Ø",
        "res_d2": "Rear Pitch Ø",
        "res_lp": "Belt Pitch Length",
        "tag_best": "★ BEST MATCH",
        "tag_ok": "✓ FITS",
        "tag_warn": "⚠ BORDERLINE",
        "help_show": "▸ Usage Notes",
        "help_hide": "▾ Hide Notes",
        "help_rc": "1. Enter sprocket and belt teeth for real-time center distance calculation.\n2. Min Install = RC - 10 mm (for belt installation); Tensioned = RC + 2 mm.\n3. Designed for open belt drive systems without tensioner pulleys.",
        "help_belt": "1. Enter sprocket teeth and frame RC adjustment range to get top 4 belt recommendations.\n2. Criteria: Install (RC-10 ≥ Min RC), Tensioned (RC+2 ≤ Max RC). Best match places tensioned RC at center or slightly rear.\n3. Check 'Gates Standard Teeth Only' to filter by standard Gates CDX sizes.",
        "set_autostart": "Launch on Windows startup",
        "set_startmin": "Start minimized to system tray",
        "set_ontop": "Always on top (Pin window)",
        "set_hotkey": "Preset Hotkey",
        "set_custom_hk": "Custom Hotkey",
        "btn_apply": "Apply",
        "hk_applied": "✓ Hotkey updated",
        "hk_invalid": "Use Ctrl/Alt/Shift + a key",
        "set_lang": "Language / 界面语言",
        "about_title": "About",
        "tray_show": "Show / Hide Beltrix",
        "tray_quit": "Quit",
        "export_ok": "Exported successfully!",
        "tip_pin": "Pin Window on Top",
        "tip_theme": "Toggle Dark / Light Mode",
    }
}

PRESET_HOTKEYS = {
    "Alt+B": (0x0001, 0x42),
    "Alt+Q": (0x0001, 0x51),
    "Ctrl+Alt+B": (0x0003, 0x42),
    "Ctrl+Shift+B": (0x0006, 0x42),
}


def get_app_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def parse_hotkey_string(seq_str):
    parts = [p.strip().upper() for p in seq_str.replace(" ", "").split("+") if p.strip()]
    mod, vk = 0, 0
    for p in parts:
        if p == "ALT":
            mod |= 0x0001
        elif p in ("CTRL", "CONTROL"):
            mod |= 0x0002
        elif p == "SHIFT":
            mod |= 0x0004
        elif p in ("META", "WIN"):
            mod |= 0x0008
        elif len(p) == 1 and ("A" <= p <= "Z" or "0" <= p <= "9"):
            vk = ord(p)
        elif p.startswith("F") and p[1:].isdigit():
            fn = int(p[1:])
            if 1 <= fn <= 12:
                vk = 0x70 + (fn - 1)
    if mod == 0 or vk == 0:
        return None
    return mod, vk


def calc_center_distance(n1, n2, teeth, pitch):
    d1 = n1 * pitch / math.pi
    d2 = n2 * pitch / math.pi
    lp = teeth * pitch
    b = lp - (math.pi / 2.0) * (d1 + d2)
    disc = b * b - 2.0 * (d1 - d2) ** 2
    if disc < 0 or b <= 0:
        return None
    rc = 0.25 * (b + math.sqrt(disc))
    return {
        "d1": d1, "d2": d2, "lp": lp, "rc": rc,
        "min_install": rc - 10.0, "tension": rc + 2.0,
    }


def recommend_belts(n1, n2, c_min, c_max, pitch, gates_only=False):
    c_mid = (c_min + c_max) / 2.0
    est = round(2 * c_mid / pitch + (n1 + n2) / 2.0 + (pitch * (n1 - n2) ** 2) / (4 * (math.pi ** 2) * max(c_mid, 1)))
    candidates = GATES_TEETH if gates_only else list(range(max(20, est - 15), est + 16))
    c_ideal_tension = c_min + 0.58 * (c_max - c_min)

    valid_list, invalid_list = [], []
    for t in candidates:
        res = calc_center_distance(n1, n2, t, pitch)
        if not res:
            continue
        rc, c_inst, c_tens = res["rc"], res["min_install"], res["tension"]
        inst_deficit = max(0.0, c_min - c_inst)
        tens_excess = max(0.0, c_tens - c_max)
        item = {
            "teeth": t, "rc": rc, "min_install": c_inst, "tension": c_tens,
            "inst_deficit": inst_deficit, "tens_excess": tens_excess
        }
        if inst_deficit == 0.0 and tens_excess == 0.0:
            item["score"] = abs(c_tens - c_ideal_tension)
            item["status"] = "ok"
            valid_list.append(item)
        else:
            item["score"] = inst_deficit + tens_excess
            item["status"] = "warn"
            invalid_list.append(item)

    valid_list.sort(key=lambda x: x["score"])
    if valid_list:
        valid_list[0]["status"] = "best"
    invalid_list.sort(key=lambda x: x["score"])
    return (valid_list + invalid_list)[:4]


# ==================== 矢量图标与自定义控件 ====================
class ArrowComboBox(QComboBox):
    """自定义下拉框：矢量绘制高清黄色向下箭头"""
    def paintEvent(self, event):
        super().paintEvent(event)
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        cx = self.width() - 13.0
        cy = self.height() / 2.0
        tri = QPolygonF([
            QPointF(cx - 4.5, cy - 2.2),
            QPointF(cx + 4.5, cy - 2.2),
            QPointF(cx, cy + 3.2),
        ])
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor(YELLOW))
        p.drawPolygon(tri)
        p.end()


def create_app_icon():
    pix = QPixmap(64, 64)
    pix.fill(Qt.GlobalColor.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setBrush(QColor(NAVY))
    p.setPen(Qt.PenStyle.NoPen)
    p.drawRoundedRect(2, 2, 60, 60, 14, 14)
    p.setPen(QColor(YELLOW))
    p.setFont(QFont("Segoe UI", 36, QFont.Weight.Black))
    p.drawText(pix.rect(), Qt.AlignmentFlag.AlignCenter, "B")
    p.end()
    return QIcon(pix)


def create_bike_pixmap(width=28, height=20, color="#FFFFFF"):
    pix = QPixmap(width, height)
    pix.fill(Qt.GlobalColor.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    pen = QPen(QColor(color), 1.8, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
    p.setPen(pen)
    p.drawEllipse(QPointF(6.0, 13.5), 4.2, 4.2)
    p.drawEllipse(QPointF(22.0, 13.5), 4.2, 4.2)
    p.drawLine(QPointF(6.0, 13.5), QPointF(13.0, 13.5))
    p.drawLine(QPointF(6.0, 13.5), QPointF(10.8, 6.5))
    p.drawLine(QPointF(13.0, 13.5), QPointF(10.8, 6.5))
    p.drawLine(QPointF(10.8, 6.5), QPointF(18.8, 6.5))
    p.drawLine(QPointF(13.0, 13.5), QPointF(18.8, 6.5))
    p.drawLine(QPointF(22.0, 13.5), QPointF(18.2, 4.2))
    p.drawLine(QPointF(9.0, 5.2), QPointF(12.2, 5.2))
    p.drawLine(QPointF(18.2, 4.2), QPointF(21.0, 4.2))
    p.end()
    return pix


def create_pin_icon(pinned=False):
    pix = QPixmap(18, 18)
    pix.fill(Qt.GlobalColor.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    color = QColor(YELLOW if pinned else "#CBD5E1")
    p.setPen(QPen(color, 1.4, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
    if pinned:
        p.setBrush(color)
    p.drawLine(QPointF(5.5, 3.0), QPointF(12.5, 3.0))
    body = QPolygonF([QPointF(6.5, 3.0), QPointF(11.5, 3.0), QPointF(11.5, 9.0), QPointF(13.5, 11.0), QPointF(4.5, 11.0), QPointF(6.5, 9.0)])
    p.drawPolygon(body)
    p.drawLine(QPointF(9.0, 11.0), QPointF(9.0, 15.8))
    p.end()
    return QIcon(pix)


def create_theme_icon(is_dark=False):
    pix = QPixmap(18, 18)
    pix.fill(Qt.GlobalColor.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    if is_dark:
        color = QColor(YELLOW)
        p.setPen(QPen(color, 1.5, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
        p.setBrush(color)
        p.drawEllipse(QPointF(9.0, 9.0), 3.3, 3.3)
        for angle in range(0, 360, 45):
            rad = math.radians(angle)
            p.drawLine(QPointF(9.0 + 5.3 * math.cos(rad), 9.0 + 5.3 * math.sin(rad)),
                       QPointF(9.0 + 7.2 * math.cos(rad), 9.0 + 7.2 * math.sin(rad)))
    else:
        color = QColor("#CBD5E1")
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(color)
        p.drawEllipse(QPointF(9.0, 9.0), 5.8, 5.8)
        p.setCompositionMode(QPainter.CompositionMode.CompositionMode_Clear)
        p.drawEllipse(QPointF(11.8, 6.8), 4.8, 4.8)
    p.end()
    return QIcon(pix)


class HeaderBar(QFrame):
    def __init__(self, parent_window):
        super().__init__(parent_window)
        self.parent_window = parent_window
        self._drag_pos = None

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._drag_pos = event.globalPosition().toPoint() - self.parent_window.frameGeometry().topLeft()
            event.accept()

    def mouseMoveEvent(self, event):
        if self._drag_pos is not None and event.buttons() == Qt.MouseButton.LeftButton:
            self.parent_window.move(event.globalPosition().toPoint() - self._drag_pos)
            event.accept()

    def mouseReleaseEvent(self, event):
        self._drag_pos = None


class HotkeyFilter(QAbstractNativeEventFilter):
    def __init__(self, callback):
        super().__init__()
        self.callback = callback

    def nativeEventFilter(self, eventType, message):
        if eventType == b"windows_generic_MSG":
            msg = wintypes.MSG.from_address(int(message))
            if msg.message == 0x0312 and msg.wParam == 1:
                self.callback()
                return True, 0
        return False, 0


class BeltrixApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.config_path = os.path.join(get_app_dir(), "beltrix_config.json")
        self.config = self.load_config()
        self.lang = self.config.get("lang", "zh")
        self.dark_mode = self.config.get("dark_mode", False)
        self.pitch = float(self.config.get("pitch", 11.0))
        self.last_rc_data = None
        self.last_belt_data = []

        self.setWindowTitle(f"{APP_NAME} {APP_VERSION}")
        self.setWindowIcon(create_app_icon())
        self.setWindowFlags(Qt.WindowType.FramelessWindowHint | Qt.WindowType.Window)
        self.setFixedSize(760, BASE_HEIGHT)

        self.init_ui()
        self.apply_styles()
        self.init_tray()
        self.apply_settings_on_start()
        self.retranslate_ui()
        self.update_rc_calc()
        self.update_belt_calc()

    def load_config(self):
        default = {
            "lang": "zh",
            "dark_mode": False,
            "pitch": 11.0,
            "autostart": False,
            "start_min": False,
            "always_on_top": False,
            "hotkey": "Alt+B"
        }
        if os.path.exists(self.config_path):
            try:
                with open(self.config_path, "r", encoding="utf-8") as f:
                    default.update(json.load(f))
            except Exception:
                pass
        return default

    def save_config(self):
        try:
            with open(self.config_path, "w", encoding="utf-8") as f:
                json.dump(self.config, f, indent=2, ensure_ascii=False)
        except Exception:
            pass

    def init_ui(self):
        outer = QFrame()
        outer.setObjectName("MainFrame")
        self.setCentralWidget(outer)
        main_lay = QVBoxLayout(outer)
        main_lay.setContentsMargins(0, 0, 0, 0)
        main_lay.setSpacing(0)

        # ---- 一体化深海军蓝标题栏（无白边） ----
        header = HeaderBar(self)
        header.setObjectName("HeaderBar")
        header.setFixedHeight(44)
        h_lay = QHBoxLayout(header)
        h_lay.setContentsMargins(14, 0, 6, 0)
        h_lay.setSpacing(6)

        logo_lbl = QLabel()
        logo_lbl.setPixmap(create_bike_pixmap(28, 20, "#FFFFFF"))

        title_lbl = QLabel(APP_NAME)
        title_lbl.setObjectName("AppTitle")

        ver_lbl = QLabel(APP_VERSION)
        ver_lbl.setObjectName("VerBadge")
        ver_lbl.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)

        self.toast_lbl = QLabel("")
        self.toast_lbl.setObjectName("ToastLbl")

        self.btn_lang = QPushButton("EN/中")
        self.btn_lang.setObjectName("HeaderBtn")
        self.btn_lang.setFixedHeight(26)
        self.btn_lang.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_lang.clicked.connect(self.toggle_lang)

        self.btn_theme = QPushButton()
        self.btn_theme.setObjectName("HeaderIconBtn")
        self.btn_theme.setFixedSize(28, 26)
        self.btn_theme.setIconSize(QSize(16, 16))
        self.btn_theme.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_theme.clicked.connect(self.toggle_theme)

        self.btn_pin = QPushButton()
        self.btn_pin.setObjectName("HeaderIconBtn")
        self.btn_pin.setCheckable(True)
        self.btn_pin.setFixedSize(28, 26)
        self.btn_pin.setIconSize(QSize(16, 16))
        self.btn_pin.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_pin.clicked.connect(self.toggle_pin_from_header)

        sep = QFrame()
        sep.setFixedSize(1, 16)
        sep.setStyleSheet("background: rgba(255,255,255,0.18); margin: 0 2px;")

        self.btn_min = QPushButton("—")
        self.btn_min.setObjectName("WinCtrlBtn")
        self.btn_min.setFixedSize(32, 28)
        self.btn_min.clicked.connect(self.showMinimized)

        self.btn_close = QPushButton("✕")
        self.btn_close.setObjectName("WinCloseBtn")
        self.btn_close.setFixedSize(32, 28)
        self.btn_close.clicked.connect(self.hide)

        h_lay.addWidget(logo_lbl)
        h_lay.addWidget(title_lbl)
        h_lay.addWidget(ver_lbl)
        h_lay.addStretch()
        h_lay.addWidget(self.toast_lbl)
        h_lay.addWidget(self.btn_lang)
        h_lay.addWidget(self.btn_theme)
        h_lay.addWidget(self.btn_pin)
        h_lay.addWidget(sep)
        h_lay.addWidget(self.btn_min)
        h_lay.addWidget(self.btn_close)
        main_lay.addWidget(header)

        # ---- 主标签页 ----
        self.tabs = QTabWidget()
        self.tabs.setObjectName("MainTabs")
        self.tabs.currentChanged.connect(self.on_tab_changed)
        main_lay.addWidget(self.tabs)

        self.build_tab_rc()
        self.build_tab_belt()
        self.build_tab_settings()

    def build_tab_rc(self):
        page = QWidget()
        v_lay = QVBoxLayout(page)
        v_lay.setContentsMargins(16, 14, 16, 10)
        v_lay.setSpacing(10)

        body_wrap = QWidget()
        body_wrap.setFixedHeight(352)
        body = QHBoxLayout(body_wrap)
        body.setContentsMargins(0, 0, 0, 0)
        body.setSpacing(14)

        left_card = QFrame()
        left_card.setObjectName("Card")
        left_card.setFixedWidth(250)
        l_lay = QVBoxLayout(left_card)
        l_lay.setContentsMargins(0, 0, 0, 12)
        l_lay.setSpacing(0)

        self.rc_in_title = QLabel()
        self.rc_in_title.setObjectName("CardHeader")
        l_lay.addWidget(self.rc_in_title)

        form = QWidget()
        form.setObjectName("TransparentBox")
        f_lay = QVBoxLayout(form)
        f_lay.setContentsMargins(12, 10, 12, 0)
        f_lay.setSpacing(5)

        self.lbl_pitch1 = QLabel()
        self.in_pitch1 = QLineEdit(str(self.pitch))
        self.in_pitch1.setValidator(QDoubleValidator(1.0, 50.0, 2))
        self.in_pitch1.textEdited.connect(lambda txt: self.sync_pitch(txt, 1))

        self.lbl_n1_1 = QLabel()
        self.in_n1_1 = QLineEdit("60")
        self.in_n1_1.setValidator(QIntValidator(10, 200))
        self.in_n1_1.textChanged.connect(self.update_rc_calc)

        self.lbl_n2_1 = QLabel()
        self.in_n2_1 = QLineEdit("21")
        self.in_n2_1.setValidator(QIntValidator(10, 200))
        self.in_n2_1.textChanged.connect(self.update_rc_calc)

        self.lbl_belt1 = QLabel()
        self.in_belt1 = QLineEdit("125")
        self.in_belt1.setValidator(QIntValidator(30, 400))
        self.in_belt1.textChanged.connect(self.update_rc_calc)

        self.btn_clear1 = QPushButton()
        self.btn_clear1.setObjectName("SecondaryBtn")
        self.btn_clear1.clicked.connect(self.clear_rc)

        for w in [self.lbl_pitch1, self.in_pitch1, self.lbl_n1_1, self.in_n1_1,
                  self.lbl_n2_1, self.in_n2_1, self.lbl_belt1, self.in_belt1]:
            f_lay.addWidget(w)
        f_lay.addSpacing(6)
        f_lay.addWidget(self.btn_clear1)
        f_lay.addStretch()
        l_lay.addWidget(form)
        body.addWidget(left_card)

        right_card = QFrame()
        right_card.setObjectName("Card")
        r_lay = QVBoxLayout(right_card)
        r_lay.setContentsMargins(0, 0, 0, 12)
        r_lay.setSpacing(0)

        self.rc_res_title = QLabel()
        self.rc_res_title.setObjectName("CardHeader")
        r_lay.addWidget(self.rc_res_title)

        res_body = QWidget()
        res_body.setObjectName("TransparentBox")
        rb_lay = QVBoxLayout(res_body)
        rb_lay.setContentsMargins(14, 12, 14, 0)
        rb_lay.setSpacing(8)

        self.row_rc_box, self.row_rc_lbl, self.val_rc = self._make_result_row(highlight=True)
        self.row_min_box, self.row_min_lbl, self.val_min = self._make_result_row()
        self.row_ten_box, self.row_ten_lbl, self.val_ten = self._make_result_row()

        rb_lay.addWidget(self.row_rc_box)
        rb_lay.addWidget(self.row_min_box)
        rb_lay.addWidget(self.row_ten_box)

        sub_grid = QGridLayout()
        sub_grid.setSpacing(6)
        self.lbl_d1 = QLabel(); self.val_d1 = QLabel("-")
        self.lbl_d2 = QLabel(); self.val_d2 = QLabel("-")
        self.lbl_lp = QLabel(); self.val_lp = QLabel("-")
        for lbl, val in [(self.lbl_d1, self.val_d1), (self.lbl_d2, self.val_d2), (self.lbl_lp, self.val_lp)]:
            lbl.setObjectName("MutedLbl")
            val.setObjectName("SubVal")
        sub_grid.addWidget(self.lbl_d1, 0, 0); sub_grid.addWidget(self.val_d1, 1, 0)
        sub_grid.addWidget(self.lbl_d2, 0, 1); sub_grid.addWidget(self.val_d2, 1, 1)
        sub_grid.addWidget(self.lbl_lp, 0, 2); sub_grid.addWidget(self.val_lp, 1, 2)
        rb_lay.addSpacing(4)
        rb_lay.addLayout(sub_grid)
        rb_lay.addStretch()

        act_lay = QHBoxLayout()
        act_lay.setSpacing(8)
        self.btn_shot1 = QPushButton()
        self.btn_shot1.setObjectName("PrimaryBtn")
        self.btn_shot1.clicked.connect(self.take_screenshot)
        self.btn_xlsx1 = QPushButton()
        self.btn_xlsx1.setObjectName("OutlineBtn")
        self.btn_xlsx1.clicked.connect(lambda: self.export_excel("rc"))
        self.btn_pdf1 = QPushButton()
        self.btn_pdf1.setObjectName("OutlineBtn")
        self.btn_pdf1.clicked.connect(lambda: self.export_pdf("rc"))

        act_lay.addWidget(self.btn_shot1)
        act_lay.addWidget(self.btn_xlsx1)
        act_lay.addWidget(self.btn_pdf1)
        rb_lay.addLayout(act_lay)

        r_lay.addWidget(res_body)
        body.addWidget(right_card, 1)
        v_lay.addWidget(body_wrap)

        self.btn_help1 = QPushButton()
        self.btn_help1.setObjectName("HelpToggle")
        self.btn_help1.setCheckable(True)
        self.btn_help1.clicked.connect(lambda c: self.toggle_help(1, c))
        self.lbl_help1 = QLabel()
        self.lbl_help1.setObjectName("HelpText")
        self.lbl_help1.setWordWrap(True)
        self.lbl_help1.setFixedHeight(HELP_EXTRA_HEIGHT - 8)
        self.lbl_help1.setVisible(False)
        v_lay.addWidget(self.btn_help1)
        v_lay.addWidget(self.lbl_help1)
        v_lay.addStretch()

        self.tabs.addTab(page, "")

    def build_tab_belt(self):
        page = QWidget()
        v_lay = QVBoxLayout(page)
        v_lay.setContentsMargins(16, 14, 16, 10)
        v_lay.setSpacing(10)

        body_wrap = QWidget()
        body_wrap.setFixedHeight(352)
        body = QHBoxLayout(body_wrap)
        body.setContentsMargins(0, 0, 0, 0)
        body.setSpacing(14)

        left_card = QFrame()
        left_card.setObjectName("Card")
        left_card.setFixedWidth(250)
        l_lay = QVBoxLayout(left_card)
        l_lay.setContentsMargins(0, 0, 0, 12)
        l_lay.setSpacing(0)

        self.belt_in_title = QLabel()
        self.belt_in_title.setObjectName("CardHeader")
        l_lay.addWidget(self.belt_in_title)

        form = QWidget()
        form.setObjectName("TransparentBox")
        f_lay = QVBoxLayout(form)
        f_lay.setContentsMargins(12, 10, 12, 0)
        f_lay.setSpacing(5)

        self.lbl_pitch2 = QLabel()
        self.in_pitch2 = QLineEdit(str(self.pitch))
        self.in_pitch2.setValidator(QDoubleValidator(1.0, 50.0, 2))
        self.in_pitch2.textEdited.connect(lambda txt: self.sync_pitch(txt, 2))

        self.lbl_n1_2 = QLabel()
        self.in_n1_2 = QLineEdit("60")
        self.in_n1_2.setValidator(QIntValidator(10, 200))
        self.in_n1_2.textChanged.connect(self.update_belt_calc)

        self.lbl_n2_2 = QLabel()
        self.in_n2_2 = QLineEdit("21")
        self.in_n2_2.setValidator(QIntValidator(10, 200))
        self.in_n2_2.textChanged.connect(self.update_belt_calc)

        rc_row = QHBoxLayout()
        rc_row.setSpacing(6)
        min_box = QVBoxLayout(); min_box.setSpacing(2)
        self.lbl_min_rc = QLabel()
        self.in_min_rc = QLineEdit("440")
        self.in_min_rc.setValidator(QDoubleValidator(100.0, 1500.0, 2))
        self.in_min_rc.textChanged.connect(self.update_belt_calc)
        min_box.addWidget(self.lbl_min_rc); min_box.addWidget(self.in_min_rc)

        max_box = QVBoxLayout(); max_box.setSpacing(2)
        self.lbl_max_rc = QLabel()
        self.in_max_rc = QLineEdit("465")
        self.in_max_rc.setValidator(QDoubleValidator(100.0, 1500.0, 2))
        self.in_max_rc.textChanged.connect(self.update_belt_calc)
        max_box.addWidget(self.lbl_max_rc); max_box.addWidget(self.in_max_rc)

        rc_row.addLayout(min_box)
        rc_row.addLayout(max_box)

        self.chk_gates = QCheckBox()
        self.chk_gates.stateChanged.connect(self.update_belt_calc)

        for w in [self.lbl_pitch2, self.in_pitch2, self.lbl_n1_2, self.in_n1_2,
                  self.lbl_n2_2, self.in_n2_2]:
            f_lay.addWidget(w)
        f_lay.addLayout(rc_row)
        f_lay.addSpacing(8)
        f_lay.addWidget(self.chk_gates)
        f_lay.addStretch()
        l_lay.addWidget(form)
        body.addWidget(left_card)

        right_card = QFrame()
        right_card.setObjectName("Card")
        r_lay = QVBoxLayout(right_card)
        r_lay.setContentsMargins(0, 0, 0, 12)
        r_lay.setSpacing(0)

        self.belt_res_title = QLabel()
        self.belt_res_title.setObjectName("CardHeader")
        r_lay.addWidget(self.belt_res_title)

        res_body = QWidget()
        res_body.setObjectName("TransparentBox")
        rb_lay = QVBoxLayout(res_body)
        rb_lay.setContentsMargins(12, 10, 12, 0)
        rb_lay.setSpacing(7)

        self.rec_cards = []
        for _ in range(4):
            c = QFrame()
            c.setObjectName("RecRow")
            c_lay = QHBoxLayout(c)
            c_lay.setContentsMargins(10, 7, 10, 7)
            lbl_t = QLabel("-")
            lbl_t.setObjectName("RecTeeth")
            lbl_t.setFixedWidth(64)
            lbl_info = QLabel("-")
            lbl_info.setObjectName("RecInfo")
            lbl_tag = QLabel("")
            lbl_tag.setObjectName("RecTag")
            lbl_tag.setAlignment(Qt.AlignmentFlag.AlignCenter)
            c_lay.addWidget(lbl_t)
            c_lay.addWidget(lbl_info, 1)
            c_lay.addWidget(lbl_tag)
            rb_lay.addWidget(c)
            self.rec_cards.append((c, lbl_t, lbl_info, lbl_tag))

        rb_lay.addStretch()

        act_lay = QHBoxLayout()
        act_lay.setSpacing(8)
        self.btn_shot2 = QPushButton()
        self.btn_shot2.setObjectName("PrimaryBtn")
        self.btn_shot2.clicked.connect(self.take_screenshot)
        self.btn_xlsx2 = QPushButton()
        self.btn_xlsx2.setObjectName("OutlineBtn")
        self.btn_xlsx2.clicked.connect(lambda: self.export_excel("belt"))
        self.btn_pdf2 = QPushButton()
        self.btn_pdf2.setObjectName("OutlineBtn")
        self.btn_pdf2.clicked.connect(lambda: self.export_pdf("belt"))
        act_lay.addWidget(self.btn_shot2)
        act_lay.addWidget(self.btn_xlsx2)
        act_lay.addWidget(self.btn_pdf2)
        rb_lay.addLayout(act_lay)

        r_lay.addWidget(res_body)
        body.addWidget(right_card, 1)
        v_lay.addWidget(body_wrap)

        self.btn_help2 = QPushButton()
        self.btn_help2.setObjectName("HelpToggle")
        self.btn_help2.setCheckable(True)
        self.btn_help2.clicked.connect(lambda c: self.toggle_help(2, c))
        self.lbl_help2 = QLabel()
        self.lbl_help2.setObjectName("HelpText")
        self.lbl_help2.setWordWrap(True)
        self.lbl_help2.setFixedHeight(HELP_EXTRA_HEIGHT - 8)
        self.lbl_help2.setVisible(False)
        v_lay.addWidget(self.btn_help2)
        v_lay.addWidget(self.lbl_help2)
        v_lay.addStretch()

        self.tabs.addTab(page, "")

    def build_tab_settings(self):
        page = QWidget()
        h_lay = QHBoxLayout(page)
        h_lay.setContentsMargins(16, 14, 16, 14)
        h_lay.setSpacing(14)

        set_card = QFrame()
        set_card.setObjectName("Card")
        s_lay = QVBoxLayout(set_card)
        s_lay.setContentsMargins(16, 14, 16, 14)
        s_lay.setSpacing(12)

        self.chk_autostart = QCheckBox()
        self.chk_autostart.setChecked(self.config.get("autostart", False))
        self.chk_autostart.stateChanged.connect(self.on_autostart_changed)

        self.chk_startmin = QCheckBox()
        self.chk_startmin.setChecked(self.config.get("start_min", False))
        self.chk_startmin.stateChanged.connect(self.on_startmin_changed)

        self.chk_ontop = QCheckBox()
        self.chk_ontop.setChecked(self.config.get("always_on_top", False))
        self.chk_ontop.stateChanged.connect(self.on_ontop_changed)

        hk_row = QHBoxLayout()
        self.lbl_hotkey = QLabel()
        self.cmb_hotkey = ArrowComboBox()
        self.cmb_hotkey.addItems(list(PRESET_HOTKEYS.keys()))
        saved_hk = self.config.get("hotkey", "Alt+B")
        if saved_hk in PRESET_HOTKEYS:
            self.cmb_hotkey.setCurrentText(saved_hk)
        self.cmb_hotkey.currentTextChanged.connect(self.on_preset_hotkey_changed)
        hk_row.addWidget(self.lbl_hotkey)
        hk_row.addWidget(self.cmb_hotkey, 1)

        chk_row = QHBoxLayout()
        self.lbl_custom_hk = QLabel()
        self.key_edit = QKeySequenceEdit(QKeySequence(saved_hk))
        self.key_edit.setMaximumSequenceLength(1)
        self.btn_apply_hk = QPushButton()
        self.btn_apply_hk.setObjectName("OutlineBtn")
        self.btn_apply_hk.setFixedWidth(68)
        self.btn_apply_hk.clicked.connect(self.on_custom_hotkey_apply)
        chk_row.addWidget(self.lbl_custom_hk)
        chk_row.addWidget(self.key_edit, 1)
        chk_row.addWidget(self.btn_apply_hk)

        lang_row = QHBoxLayout()
        self.lbl_lang_set = QLabel()
        self.cmb_lang = ArrowComboBox()
        self.cmb_lang.addItems(["中文", "English"])
        self.cmb_lang.setCurrentIndex(0 if self.lang == "zh" else 1)
        self.cmb_lang.currentIndexChanged.connect(self.on_lang_combo)
        lang_row.addWidget(self.lbl_lang_set)
        lang_row.addWidget(self.cmb_lang, 1)

        s_lay.addWidget(self.chk_autostart)
        s_lay.addWidget(self.chk_startmin)
        s_lay.addWidget(self.chk_ontop)
        s_lay.addLayout(hk_row)
        s_lay.addLayout(chk_row)
        s_lay.addLayout(lang_row)
        s_lay.addStretch()

        about_card = QFrame()
        about_card.setObjectName("Card")
        about_card.setFixedWidth(260)
        a_lay = QVBoxLayout(about_card)
        a_lay.setContentsMargins(16, 14, 16, 14)
        a_lay.setSpacing(8)

        self.lbl_about_title = QLabel()
        self.lbl_about_title.setObjectName("AboutTitle")
        lbl_name = QLabel(f"<b>{APP_NAME}</b>  ({APP_VERSION})")
        lbl_author = QLabel(f"Author: {APP_AUTHOR}")
        lbl_email = QLabel(f"Email: {APP_EMAIL}")
        lbl_email.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        lbl_wechat = QLabel(f"Wechat: {APP_WECHAT}")
        lbl_wechat.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.lbl_url = QLabel()
        self.lbl_url.setOpenExternalLinks(True)
        self.lbl_url.setWordWrap(True)

        for w in [self.lbl_about_title, lbl_name, lbl_author, lbl_email, lbl_wechat, self.lbl_url]:
            a_lay.addWidget(w)
        a_lay.addStretch()

        h_lay.addWidget(set_card, 1)
        h_lay.addWidget(about_card)
        self.tabs.addTab(page, "")

    def _make_result_row(self, highlight=False):
        box = QFrame()
        box.setObjectName("ResultRowHighlight" if highlight else "ResultRow")
        lay = QHBoxLayout(box)
        lay.setContentsMargins(12, 8, 12, 8)
        lbl = QLabel()
        lbl.setObjectName("ResLabelHighlight" if highlight else "ResLabel")
        val = QLabel("-")
        val.setObjectName("ResValHighlight" if highlight else "ResVal")
        val.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        lay.addWidget(lbl)
        lay.addWidget(val)
        return box, lbl, val

    # ==================== 核心计算与同步 ====================
    def sync_pitch(self, txt, src):
        try:
            v = float(txt)
            if v > 0:
                self.pitch = v
                self.config["pitch"] = v
                self.save_config()
        except ValueError:
            return
        target = self.in_pitch2 if src == 1 else self.in_pitch1
        target.blockSignals(True)
        target.setText(txt)
        target.blockSignals(False)
        self.update_rc_calc()
        self.update_belt_calc()

    def update_rc_calc(self):
        try:
            n1 = int(self.in_n1_1.text())
            n2 = int(self.in_n2_1.text())
            bt = int(self.in_belt1.text())
            res = calc_center_distance(n1, n2, bt, self.pitch)
        except ValueError:
            res = None

        self.last_rc_data = None
        if not res:
            for w in [self.val_rc, self.val_min, self.val_ten, self.val_d1, self.val_d2, self.val_lp]:
                w.setText("--")
            return

        self.last_rc_data = {"n1": n1, "n2": n2, "belt": bt, "pitch": self.pitch, **res}
        self.val_rc.setText(f"{res['rc']:.2f}")
        self.val_min.setText(f"{res['min_install']:.2f}")
        self.val_ten.setText(f"{res['tension']:.2f}")
        self.val_d1.setText(f"{res['d1']:.2f} mm")
        self.val_d2.setText(f"{res['d2']:.2f} mm")
        self.val_lp.setText(f"{res['lp']:.1f} mm")

    def clear_rc(self):
        self.in_n1_1.clear()
        self.in_n2_1.clear()
        self.in_belt1.clear()

    def update_belt_calc(self):
        t = LANG[self.lang]
        try:
            n1 = int(self.in_n1_2.text())
            n2 = int(self.in_n2_2.text())
            c_min = float(self.in_min_rc.text())
            c_max = float(self.in_max_rc.text())
            if c_max <= c_min:
                raise ValueError("range")
            recs = recommend_belts(n1, n2, c_min, c_max, self.pitch, self.chk_gates.isChecked())
        except ValueError:
            recs = []

        self.last_belt_data = recs
        card_bg = "#1A2D42" if self.dark_mode else "#FFFFFF"
        warn_bg = "#132233" if self.dark_mode else "#F8FAFC"
        border_c = "#2B435E" if self.dark_mode else "#D1D8E0"

        for i, (card, lbl_t, lbl_info, lbl_tag) in enumerate(self.rec_cards):
            if i < len(recs):
                r = recs[i]
                lbl_t.setText(f"{r['teeth']} T")
                if r["status"] in ("best", "ok"):
                    info = f"RC: {r['rc']:.2f}  |  Install: {r['min_install']:.1f}  |  Tension: {r['tension']:.1f}"
                else:
                    notes = []
                    if r["inst_deficit"] > 0:
                        notes.append(f"安装差 {r['inst_deficit']:.1f}mm" if self.lang == "zh" else f"Install -{r['inst_deficit']:.1f}")
                    if r["tens_excess"] > 0:
                        notes.append(f"张紧超 {r['tens_excess']:.1f}mm" if self.lang == "zh" else f"Tension +{r['tens_excess']:.1f}")
                    info = f"RC: {r['rc']:.2f}  ({', '.join(notes)})"
                lbl_info.setText(info)

                if r["status"] == "best":
                    lbl_tag.setText(t["tag_best"])
                    lbl_tag.setStyleSheet(f"background:{YELLOW}; color:{NAVY}; font-weight:bold; border-radius:4px; padding:2px 6px; font-size:11px;")
                    card.setStyleSheet(f"QFrame#RecRow {{ background:{card_bg}; border: 2px solid {YELLOW}; border-radius:6px; }}")
                elif r["status"] == "ok":
                    lbl_tag.setText(t["tag_ok"])
                    lbl_tag.setStyleSheet("background:#DCFCE7; color:#166534; font-weight:bold; border-radius:4px; padding:2px 6px; font-size:11px;")
                    card.setStyleSheet(f"QFrame#RecRow {{ background:{card_bg}; border: 1px solid {border_c}; border-radius:6px; }}")
                else:
                    lbl_tag.setText(t["tag_warn"])
                    lbl_tag.setStyleSheet("background:#334155; color:#CBD5E1; border-radius:4px; padding:2px 6px; font-size:11px;" if self.dark_mode else "background:#F1F5F9; color:#64748B; border-radius:4px; padding:2px 6px; font-size:11px;")
                    card.setStyleSheet(f"QFrame#RecRow {{ background:{warn_bg}; border: 1px solid {border_c}; border-radius:6px; }}")
            else:
                lbl_t.setText("--")
                lbl_info.setText("")
                lbl_tag.setText("")
                lbl_tag.setStyleSheet("background:transparent;")
                card.setStyleSheet(f"QFrame#RecRow {{ background:{card_bg}; border: 1px solid {border_c}; border-radius:6px; }}")

    # ==================== 截图与导出 ====================
    def show_toast(self, msg):
        self.toast_lbl.setText(msg)
        QTimer.singleShot(2500, lambda: self.toast_lbl.setText(""))

    def take_screenshot(self):
        pix = self.grab()
        QApplication.clipboard().setPixmap(pix)
        self.show_toast(LANG[self.lang]["copied"])

    def export_excel(self, mode):
        path, _ = QFileDialog.getSaveFileName(self, "Save Excel", f"Beltrix_{mode}.xlsx", "Excel Files (*.xlsx)")
        if not path:
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Beltrix Report"
        if mode == "rc" and self.last_rc_data:
            d = self.last_rc_data
            ws.append(["Beltrix - Center Distance Report"])
            ws.append(["Pitch (mm)", d["pitch"]])
            ws.append(["Front Sprocket (F)", d["n1"]])
            ws.append(["Rear Sprocket (R)", d["n2"]])
            ws.append(["Belt Size (T)", d["belt"]])
            ws.append(["Calculated Center Distance (mm)", round(d["rc"], 2)])
            ws.append(["Min Install Center Distance (mm)", round(d["min_install"], 2)])
            ws.append(["Tensioned Center Distance (mm)", round(d["tension"], 2)])
        elif mode == "belt" and self.last_belt_data:
            ws.append(["Beltrix - Belt Length Recommendations"])
            ws.append(["Teeth (T)", "Center Distance (mm)", "Min Install (mm)", "Tensioned (mm)", "Status"])
            for r in self.last_belt_data:
                ws.append([r["teeth"], round(r["rc"], 2), round(r["min_install"], 2), round(r["tension"], 2), r["status"]])
        wb.save(path)
        QMessageBox.information(self, APP_NAME, LANG[self.lang]["export_ok"])

    def export_pdf(self, mode):
        path, _ = QFileDialog.getSaveFileName(self, "Save PDF", f"Beltrix_{mode}.pdf", "PDF Files (*.pdf)")
        if not path:
            return
        html = f"<h2 style='color:{NAVY};'>{APP_NAME} Report ({APP_VERSION})</h2><hr>"
        if mode == "rc" and self.last_rc_data:
            d = self.last_rc_data
            html += f"""
            <table border='1' cellspacing='0' cellpadding='6' width='100%'>
              <tr><td><b>Pitch</b></td><td>{d['pitch']} mm</td></tr>
              <tr><td><b>F / R / T</b></td><td>{d['n1']}T / {d['n2']}T / {d['belt']}T</td></tr>
              <tr><td><b>Center Distance</b></td><td><b>{d['rc']:.2f} mm</b></td></tr>
              <tr><td><b>Min Install (-10mm)</b></td><td>{d['min_install']:.2f} mm</td></tr>
              <tr><td><b>Tensioned (+2mm)</b></td><td>{d['tension']:.2f} mm</td></tr>
            </table>"""
        elif mode == "belt" and self.last_belt_data:
            rows = "".join([
                f"<tr><td>{r['teeth']}T</td><td>{r['rc']:.2f}</td><td>{r['min_install']:.2f}</td><td>{r['tension']:.2f}</td><td>{r['status']}</td></tr>"
                for r in self.last_belt_data
            ])
            html += f"""
            <table border='1' cellspacing='0' cellpadding='6' width='100%'>
              <tr style='background:{NAVY}; color:white;'><th>Belt</th><th>RC (mm)</th><th>Install</th><th>Tensioned</th><th>Status</th></tr>
              {rows}
            </table>"""
        doc = QTextDocument()
        doc.setHtml(html)
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        printer.setOutputFileName(path)
        doc.print_(printer)
        QMessageBox.information(self, APP_NAME, LANG[self.lang]["export_ok"])

    # ==================== 系统托盘、快捷键与设置 ====================
    def init_tray(self):
        self.tray = QSystemTrayIcon(create_app_icon(), self)
        menu = QMenu()
        self.act_show = QAction(self)
        self.act_show.triggered.connect(self.toggle_window)
        self.act_quit = QAction(self)
        self.act_quit.triggered.connect(self.quit_app)
        menu.addAction(self.act_show)
        menu.addSeparator()
        menu.addAction(self.act_quit)
        self.tray.setContextMenu(menu)
        self.tray.activated.connect(lambda r: self.toggle_window() if r == QSystemTrayIcon.ActivationReason.Trigger else None)
        self.tray.show()

    def register_global_hotkey(self, hk_str):
        parsed = parse_hotkey_string(hk_str)
        if not parsed:
            return False
        mod, vk = parsed
        user32 = ctypes.windll.user32
        user32.UnregisterHotKey(None, 1)
        return bool(user32.RegisterHotKey(None, 1, mod, vk))

    def apply_settings_on_start(self):
        self.hotkey_filter = HotkeyFilter(self.toggle_window)
        QApplication.instance().installNativeEventFilter(self.hotkey_filter)
        self.register_global_hotkey(self.config.get("hotkey", "Alt+B"))
        on_top = self.config.get("always_on_top", False)
        self.btn_pin.setChecked(on_top)
        self.btn_pin.setIcon(create_pin_icon(on_top))
        self.btn_theme.setIcon(create_theme_icon(self.dark_mode))
        QTimer.singleShot(50, lambda: self.set_window_on_top(on_top))

    def toggle_window(self):
        if self.isVisible() and not self.isMinimized():
            self.hide()
        else:
            self.showNormal()
            self.activateWindow()
            self.raise_()

    def closeEvent(self, event):
        event.ignore()
        self.hide()

    def quit_app(self):
        ctypes.windll.user32.UnregisterHotKey(None, 1)
        self.tray.hide()
        QApplication.quit()

    def set_window_on_top(self, enabled):
        hwnd = int(self.winId())
        ctypes.windll.user32.SetWindowPos(
            hwnd, -1 if enabled else -2, 0, 0, 0, 0, 0x0002 | 0x0001 | 0x0010
        )

    def toggle_pin_from_header(self, checked):
        self.chk_ontop.blockSignals(True)
        self.chk_ontop.setChecked(checked)
        self.chk_ontop.blockSignals(False)
        self.btn_pin.setIcon(create_pin_icon(checked))
        self.config["always_on_top"] = checked
        self.save_config()
        self.set_window_on_top(checked)

    def on_ontop_changed(self, state):
        checked = state == Qt.CheckState.Checked.value
        self.btn_pin.setChecked(checked)
        self.btn_pin.setIcon(create_pin_icon(checked))
        self.config["always_on_top"] = checked
        self.save_config()
        self.set_window_on_top(checked)

    def toggle_theme(self):
        self.dark_mode = not self.dark_mode
        self.config["dark_mode"] = self.dark_mode
        self.save_config()
        self.btn_theme.setIcon(create_theme_icon(self.dark_mode))
        self.apply_styles()
        self.update_belt_calc()

    def on_startmin_changed(self, state):
        self.config["start_min"] = (state == Qt.CheckState.Checked.value)
        self.save_config()

    def on_preset_hotkey_changed(self, text):
        self.config["hotkey"] = text
        self.save_config()
        self.key_edit.setKeySequence(QKeySequence(text))
        self.register_global_hotkey(text)

    def on_custom_hotkey_apply(self):
        seq = self.key_edit.keySequence().toString()
        if not seq or not parse_hotkey_string(seq):
            QMessageBox.warning(self, APP_NAME, LANG[self.lang]["hk_invalid"])
            return
        self.config["hotkey"] = seq
        self.save_config()
        self.register_global_hotkey(seq)
        self.show_toast(f"{LANG[self.lang]['hk_applied']}: {seq}")

    def on_autostart_changed(self, state):
        enabled = (state == Qt.CheckState.Checked.value)
        self.config["autostart"] = enabled
        self.save_config()
        try:
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Run", 0, winreg.KEY_SET_VALUE)
            if enabled:
                exe = f'"{sys.executable}"' if getattr(sys, 'frozen', False) else f'"{sys.executable}" "{os.path.abspath(__file__)}"'
                winreg.SetValueEx(key, APP_NAME, 0, winreg.REG_SZ, exe)
            else:
                try:
                    winreg.DeleteValue(key, APP_NAME)
                except FileNotFoundError:
                    pass
            winreg.CloseKey(key)
        except Exception:
            pass

    def on_tab_changed(self, idx):
        if idx == 0:
            self.setFixedHeight(BASE_HEIGHT + (HELP_EXTRA_HEIGHT if self.btn_help1.isChecked() else 0))
        elif idx == 1:
            self.setFixedHeight(BASE_HEIGHT + (HELP_EXTRA_HEIGHT if self.btn_help2.isChecked() else 0))
        else:
            self.setFixedHeight(BASE_HEIGHT)

    def toggle_help(self, idx, checked):
        t = LANG[self.lang]
        if idx == 1:
            self.lbl_help1.setVisible(checked)
            self.btn_help1.setText(t["help_hide"] if checked else t["help_show"])
        else:
            self.lbl_help2.setVisible(checked)
            self.btn_help2.setText(t["help_hide"] if checked else t["help_show"])
        self.setFixedHeight(BASE_HEIGHT + (HELP_EXTRA_HEIGHT if checked else 0))

    def toggle_lang(self):
        self.lang = "en" if self.lang == "zh" else "zh"
        self.cmb_lang.blockSignals(True)
        self.cmb_lang.setCurrentIndex(0 if self.lang == "zh" else 1)
        self.cmb_lang.blockSignals(False)
        self.config["lang"] = self.lang
        self.save_config()
        self.retranslate_ui()
        self.update_belt_calc()

    def on_lang_combo(self, idx):
        self.lang = "zh" if idx == 0 else "en"
        self.config["lang"] = self.lang
        self.save_config()
        self.retranslate_ui()
        self.update_belt_calc()

    def retranslate_ui(self):
        t = LANG[self.lang]
        self.tabs.setTabText(0, t["tab_rc"])
        self.tabs.setTabText(1, t["tab_belt"])
        self.tabs.setTabText(2, t["tab_set"])
        self.rc_in_title.setText(t["sec_input"])
        self.rc_res_title.setText(t["sec_result"])
        self.belt_in_title.setText(t["sec_input"])
        self.belt_res_title.setText(t["sec_rec"])
        self.lbl_pitch1.setText(t["pitch"])
        self.lbl_pitch2.setText(t["pitch"])
        self.lbl_n1_1.setText(t["front_t"])
        self.lbl_n2_1.setText(t["rear_t"])
        self.lbl_belt1.setText(t["belt_t"])
        self.lbl_n1_2.setText(t["front_t"])
        self.lbl_n2_2.setText(t["rear_t"])
        self.lbl_min_rc.setText(t["min_rc"])
        self.lbl_max_rc.setText(t["max_rc"])
        self.chk_gates.setText(t["gates_only"])
        self.btn_clear1.setText(t["btn_clear"])
        self.row_rc_lbl.setText(t["res_rc"])
        self.row_min_lbl.setText(t["res_min"])
        self.row_ten_lbl.setText(t["res_ten"])
        self.lbl_d1.setText(t["res_d1"])
        self.lbl_d2.setText(t["res_d2"])
        self.lbl_lp.setText(t["res_lp"])
        for b in (self.btn_shot1, self.btn_shot2): b.setText(t["btn_shot"])
        for b in (self.btn_xlsx1, self.btn_xlsx2): b.setText(t["btn_xlsx"])
        for b in (self.btn_pdf1, self.btn_pdf2): b.setText(t["btn_pdf"])
        self.btn_help1.setText(t["help_hide"] if self.btn_help1.isChecked() else t["help_show"])
        self.lbl_help1.setText(t["help_rc"])
        self.btn_help2.setText(t["help_hide"] if self.btn_help2.isChecked() else t["help_show"])
        self.lbl_help2.setText(t["help_belt"])
        self.chk_autostart.setText(t["set_autostart"])
        self.chk_startmin.setText(t["set_startmin"])
        self.chk_ontop.setText(t["set_ontop"])
        self.lbl_hotkey.setText(t["set_hotkey"])
        self.lbl_custom_hk.setText(t["set_custom_hk"])
        self.btn_apply_hk.setText(t["btn_apply"])
        self.lbl_lang_set.setText(t["set_lang"])
        self.lbl_about_title.setText(t["about_title"])
        self.act_show.setText(t["tray_show"])
        self.act_quit.setText(t["tray_quit"])
        self.btn_pin.setToolTip(t["tip_pin"])
        self.btn_theme.setToolTip(t["tip_theme"])

    def apply_styles(self):
        if self.dark_mode:
            bg = "#0C1622"
            card = "#132233"
            card_hdr = "#0A131E"
            border = "#243B53"
            input_bg = "#0E1A27"
            row_bg = "#1A2D42"
            text = "#F1F5F9"
            muted = "#94A3B8"
            tab_bg = "#162638"
            tab_sel = "#132233"
            accent_txt = YELLOW
            sec_btn_bg = "#243B53"
            sec_btn_hov = "#334E68"
            out_btn_bg = "#132233"
            out_btn_txt = "#E2E8F0"
            out_btn_bd = "#486581"
            link_col = YELLOW
        else:
            bg = "#F2F4F6"
            card = "#FFFFFF"
            card_hdr = NAVY
            border = "#D1D8E0"
            input_bg = "#FFFFFF"
            row_bg = "#F2F4F6"
            text = "#1E293B"
            muted = "#64748B"
            tab_bg = "#E2E8F0"
            tab_sel = "#FFFFFF"
            accent_txt = NAVY
            sec_btn_bg = "#E2E8F0"
            sec_btn_hov = "#CBD5E1"
            out_btn_bg = "#FFFFFF"
            out_btn_txt = NAVY
            out_btn_bd = NAVY
            link_col = NAVY

        self.lbl_url.setText(f'<a href="{APP_URL}" style="color:{link_col};">{APP_URL}</a>')

        self.setStyleSheet(f"""
            QMainWindow, QWidget {{ background-color: {bg}; font-family: "Segoe UI", "Microsoft YaHei"; color: {text}; font-size: 13px; }}
            QFrame#MainFrame {{ background-color: {bg}; border: 1px solid {NAVY if not self.dark_mode else '#2B435E'}; }}
            QWidget#TransparentBox, QLabel, QCheckBox {{ background: transparent; color: {text}; }}

            QFrame#HeaderBar {{ background-color: {NAVY}; border: none; }}
            QLabel#AppTitle {{ color: #FFFFFF; font-size: 15px; font-weight: bold; }}
            QLabel#VerBadge {{ color: {NAVY}; background-color: {YELLOW}; font-size: 10px; font-weight: bold; border-radius: 3px; padding: 2px 6px; }}
            QLabel#ToastLbl {{ color: {YELLOW}; font-size: 12px; font-weight: bold; margin-right: 6px; }}
            QPushButton#HeaderBtn {{ background: rgba(255,255,255,0.12); color: #FFFFFF; border: none; border-radius: 4px; padding: 0 8px; font-size: 11px; font-weight: bold; }}
            QPushButton#HeaderBtn:hover {{ background: rgba(255,255,255,0.22); }}
            QPushButton#HeaderIconBtn {{ background: transparent; border: none; border-radius: 4px; }}
            QPushButton#HeaderIconBtn:hover {{ background: rgba(255,255,255,0.14); }}
            QPushButton#WinCtrlBtn, QPushButton#WinCloseBtn {{ background: transparent; color: #CBD5E1; border: none; border-radius: 4px; font-size: 13px; }}
            QPushButton#WinCtrlBtn:hover {{ background: rgba(255,255,255,0.14); color: #FFFFFF; }}
            QPushButton#WinCloseBtn:hover {{ background: #E11D48; color: #FFFFFF; }}

            QTabWidget::pane {{ border: none; background: {bg}; }}
            QTabBar::tab {{ background: {tab_bg}; color: {muted}; padding: 8px 18px; font-weight: bold; border-top-left-radius: 4px; border-top-right-radius: 4px; margin-right: 2px; }}
            QTabBar::tab:selected {{ background: {tab_sel}; color: {accent_txt}; border-bottom: 3px solid {YELLOW}; }}

            QFrame#Card {{ background-color: {card}; border: 1px solid {border}; border-radius: 6px; }}
            QLabel#CardHeader {{ background-color: {card_hdr}; color: #FFFFFF; font-weight: bold; padding: 7px 12px; border-top-left-radius: 5px; border-top-right-radius: 5px; }}
            QLabel#AboutTitle {{ font-size: 15px; font-weight: bold; color: {accent_txt}; }}

            QLineEdit, QKeySequenceEdit {{ background: {input_bg}; color: {text}; border: 1px solid {border}; border-radius: 4px; padding: 4px 8px; font-size: 13px; }}
            QLineEdit:focus, QKeySequenceEdit:focus {{ border: 1.5px solid {YELLOW if self.dark_mode else NAVY}; }}

            QComboBox {{ background: {input_bg}; color: {text}; border: 1px solid {border}; border-radius: 4px; padding: 4px 28px 4px 8px; font-size: 13px; }}
            QComboBox:hover {{ border: 1px solid {NAVY if not self.dark_mode else YELLOW}; }}
            QComboBox::drop-down {{ subcontrol-origin: padding; subcontrol-position: top right; width: 26px; background-color: {NAVY}; border: none; border-top-right-radius: 3px; border-bottom-right-radius: 3px; }}
            QComboBox::down-arrow {{ image: none; width: 0px; height: 0px; }}
            QComboBox QAbstractItemView {{ background: {card}; color: {text}; border: 1px solid {border}; selection-background-color: {NAVY}; selection-color: {YELLOW}; outline: none; }}

            QFrame#ResultRowHighlight {{ background: {row_bg}; border-left: 4px solid {YELLOW}; border-radius: 4px; }}
            QFrame#ResultRow {{ background: {row_bg}; border: 1px solid {border}; border-radius: 4px; }}
            QLabel#ResLabelHighlight {{ font-weight: bold; color: {accent_txt}; }}
            QLabel#ResValHighlight {{ font-size: 20px; font-weight: bold; color: {accent_txt}; }}
            QLabel#ResLabel {{ color: {muted}; font-weight: bold; font-size: 12px; }}
            QLabel#ResVal {{ font-size: 15px; font-weight: bold; color: {text}; }}
            QLabel#MutedLbl {{ color: {muted}; font-size: 11px; }}
            QLabel#SubVal {{ font-weight: bold; color: {text}; font-size: 13px; }}

            QLabel#RecTeeth {{ font-size: 16px; font-weight: bold; color: {accent_txt}; }}
            QLabel#RecInfo {{ font-size: 12px; color: {text}; }}

            QPushButton#PrimaryBtn {{ background-color: {NAVY if not self.dark_mode else YELLOW}; color: {'#FFFFFF' if not self.dark_mode else NAVY}; border: none; border-radius: 4px; padding: 7px 12px; font-weight: bold; }}
            QPushButton#PrimaryBtn:hover {{ background-color: {'#1B3B58' if not self.dark_mode else '#F0D44A'}; }}
            QPushButton#OutlineBtn {{ background-color: {out_btn_bg}; color: {out_btn_txt}; border: 1px solid {out_btn_bd}; border-radius: 4px; padding: 6px 10px; font-weight: bold; }}
            QPushButton#OutlineBtn:hover {{ background-color: {sec_btn_bg}; }}
            QPushButton#SecondaryBtn {{ background-color: {sec_btn_bg}; color: {text}; border: none; border-radius: 4px; padding: 6px; font-weight: bold; }}
            QPushButton#SecondaryBtn:hover {{ background-color: {sec_btn_hov}; }}

            QPushButton#HelpToggle {{ text-align: left; border: none; background: transparent; color: {muted}; font-size: 12px; padding: 2px; }}
            QPushButton#HelpToggle:hover {{ color: {accent_txt}; }}
            QLabel#HelpText {{ background: {card}; border: 1px solid {border}; border-radius: 4px; padding: 8px 10px; color: {muted}; font-size: 12px; }}
        """)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)
    win = BeltrixApp()
    if not win.config.get("start_min", False):
        win.show()
    sys.exit(app.exec())
