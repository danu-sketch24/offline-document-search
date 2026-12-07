# ============================================================
# styles.py - การจัดการหน้าตาและธีม
# รวม CSS / QSS Theme, ฟอนต์, พาเลทสี และ Custom Widgets
# ============================================================

from PySide6.QtCore import Qt, QRect
from PySide6.QtGui import QColor, QFont, QPainter
from PySide6.QtWidgets import QAbstractButton


# ============================================================
# Constants – สี, ค่าคงที่ UI
# ============================================================

ACCENT = "#10A7E8"
ACCENT_HOVER = "#0B91CA"
DANGER = "#E24848"

FILE_COLORS = {
    ".pdf": ("PDF", "#E53935"),
    ".docx": ("WORD", "#159BD3"),
    ".xlsx": ("EXCEL", "#20B15A"),
    ".pptx": ("PPT", "#E96B2D"),
    ".png": ("IMAGE", "#8A5CF5"),
    ".jpg": ("IMAGE", "#8A5CF5"),
    ".jpeg": ("IMAGE", "#8A5CF5"),
}

FONT_FAMILY = "Kanit"
SETTINGS_WIDTH = 370

RESULT_COL_WIDTHS = {
    0: 64,
    2: 70,
    3: 150,
    4: 300,
    5: 150,
}


# ============================================================
# Font helper
# ============================================================

def app_font(size: int, bold: bool = False) -> QFont:
    font = QFont(FONT_FAMILY, size)
    font.setBold(bold)
    return font


# ============================================================
# Custom Widgets
# ============================================================

class ToggleSwitch(QAbstractButton):
    """สวิตช์แบบ Modern สำหรับแทน CTkSwitch"""

    def __init__(self, parent=None):
        super().__init__(parent)

        self.setCheckable(True)
        self.setFixedSize(42, 22)
        self.setCursor(Qt.CursorShape.PointingHandCursor)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        if not self.isEnabled():
            background = QColor("#5E6673")
        elif self.isChecked():
            background = QColor(ACCENT)
        else:
            background = QColor("#667085")

        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(background)
        painter.drawRoundedRect(self.rect(), 11, 11)

        knob_size = 16
        knob_y = 3

        if self.isChecked():
            knob_x = self.width() - knob_size - 3
        else:
            knob_x = 3

        painter.setBrush(QColor("#FFFFFF"))
        painter.drawEllipse(
            QRect(
                knob_x,
                knob_y,
                knob_size,
                knob_size,
            )
        )


# ============================================================
# Theme colors
# ============================================================

def theme_colors(dark_mode: bool = True) -> dict:
    if dark_mode:
        return {
            "app": "#121417",
            "left": "#181B20",
            "right": "#1D2127",
            "surface": "#23272E",
            "surface2": "#292E36",
            "hover": "#313740",
            "input": "#191C21",
            "border": "#343A43",
            "divider": "#2A2F36",
            "text": "#F7F8FA",
            "secondary": "#B2BAC6",
            "muted": "#7D8795",
        }

    return {
        "app": "#F2F4F7",
        "left": "#F8FAFC",
        "right": "#EEF1F5",
        "surface": "#FFFFFF",
        "surface2": "#F2F4F7",
        "hover": "#E9EDF2",
        "input": "#FFFFFF",
        "border": "#DDE2E8",
        "divider": "#D9DEE5",
        "text": "#101828",
        "secondary": "#475467",
        "muted": "#667085",
    }


# ============================================================
# Stylesheet generator
# ============================================================

def get_stylesheet(dark_mode: bool = True) -> str:
    """
    คืนค่า QSS Stylesheet ทั้งหมดตาม dark_mode
    ตัดโค้ด CSS ยาว ๆ ออกจาก main.py ได้กว่า 150 บรรทัด
    """
    colors = theme_colors(dark_mode)

    return f"""
        QWidget {{
            font-family: "{FONT_FAMILY}";
            color: {colors["text"]};
        }}

        QWidget#central {{
            background-color: {colors["app"]};
        }}

        QFrame#leftPanel {{
            background-color: {colors["left"]};
        }}

        QFrame#settingsOverlay {{
            background-color: {colors["right"]};
            border-left: 1px solid {colors["border"]};
        }}

        QFrame#surface,
        QFrame#searchBox,
        QFrame#resultCard,
        QFrame#settingsCard {{
            background-color: {colors["surface"]};
            border: 1px solid {colors["border"]};
            border-radius: 10px;
        }}

        QFrame#secondarySurface,
        QFrame#resultsHeader {{
            background-color: {colors["surface2"]};
            border-radius: 8px;
        }}

        QLabel {{
            color: {colors["text"]};
            background: transparent;
        }}

        QLabel[role="secondary"] {{
            color: {colors["secondary"]};
        }}

        QLabel[role="muted"] {{
            color: {colors["muted"]};
        }}

        QLabel[role="accent"] {{
            color: {ACCENT};
        }}

        QLabel:disabled {{
            color: {colors["muted"]};
        }}

        QLineEdit {{
            min-height: 48px;
            background-color: {colors["input"]};
            color: {colors["text"]};
            border: none;
            border-radius: 9px;
            padding-left: 14px;
            padding-right: 14px;
            font-size: 15px;
        }}

        QPushButton {{
            min-height: 30px;
            background-color: {colors["surface"]};
            color: {colors["text"]};
            border: 1px solid {colors["border"]};
            border-radius: 7px;
            padding-left: 10px;
            padding-right: 10px;
        }}

        QPushButton:hover {{
            background-color: {colors["hover"]};
        }}

        QPushButton#primaryButton {{
            background-color: {ACCENT};
            color: white;
            border: none;
            font-weight: 600;
        }}

        QPushButton#primaryButton:hover {{
            background-color: {ACCENT_HOVER};
        }}

        QPushButton#dangerButton {{
            background-color: {DANGER};
            color: white;
            border: none;
            font-weight: 600;
        }}

        QPushButton#iconButton {{
            background-color: transparent;
        }}

        QPushButton#iconButton:hover {{
            background-color: {colors["hover"]};
        }}

        QPushButton#flatButton {{
            background-color: transparent;
        }}

        QPushButton#flatButton:hover {{
            background-color: {colors["hover"]};
        }}

        QPushButton:disabled {{
            color: {colors["muted"]};
            background-color: {colors["surface2"]};
        }}

        QComboBox {{
            min-height: 34px;
            background-color: {colors["surface"]};
            color: {colors["text"]};
            border: 1px solid {colors["border"]};
            border-radius: 7px;
            padding-left: 10px;
            padding-right: 8px;
        }}

        QComboBox QAbstractItemView {{
            background-color: {colors["surface"]};
            color: {colors["text"]};
            selection-background-color: {colors["hover"]};
            border: 1px solid {colors["border"]};
        }}

        QCheckBox {{
            color: {colors["text"]};
            spacing: 7px;
        }}

        QCheckBox:disabled {{
            color: {colors["muted"]};
        }}

        QProgressBar {{
            min-height: 6px;
            max-height: 6px;
            background-color: {colors["divider"]};
            border: none;
            border-radius: 3px;
        }}

        QProgressBar::chunk {{
            background-color: {ACCENT};
            border-radius: 3px;
        }}

        QScrollArea {{
            background: transparent;
            border: none;
        }}

        QScrollBar:vertical {{
            background: transparent;
            width: 10px;
            margin: 2px;
        }}

        QScrollBar::handle:vertical {{
            background: {colors["muted"]};
            border-radius: 4px;
            min-height: 30px;
        }}

        QScrollBar::add-line:vertical,
        QScrollBar::sub-line:vertical {{
            height: 0;
        }}

        QDialog {{
            background-color: {colors["app"]};
        }}
    """
