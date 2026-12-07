# ============================================================
# main.py - หน้าต่างหลักสำหรับควบคุม UI
# ประกอบ Layout, แสดงผลลัพธ์, และเชื่อม Signal/Slot
# ============================================================

import threading
from pathlib import Path

from PySide6.QtCore import Qt, QSize
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from styles import (
    ACCENT,
    FILE_COLORS,
    RESULT_COL_WIDTHS,
    SETTINGS_WIDTH,
    ToggleSwitch,
    app_font,
    get_stylesheet,
)

from search_engine import (
    ALGORITHMS,
    TYPE_EXTENSIONS,
    WorkerSignals,
    search_worker,
)

from office_launcher import (
    open_at_location,
    open_file_location,
    open_normally,
)

# ============================================================
# Path constants
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
ASSETS_DIR = BASE_DIR / "assets"
SETTING_ICON_PATH = ASSETS_DIR / "setting.png"


# ============================================================
# Main Window
# ============================================================

class App(QMainWindow):
    def __init__(self):
        super().__init__()

        self.setWindowTitle("Document Search - Offline")
        self.resize(1320, 820)
        self.setMinimumSize(1100, 700)

        # ---------------- Runtime state ----------------
        self.current_folder = ""
        self.current_keyword = ""

        self.found_files = []
        self.filtered_files = []

        self.is_searching = False

        self.cancel_event = threading.Event()

        self.settings_visible = False
        self.settings_locked = False

        self.search_setting_widgets = []

        self.dark_mode = True

        # ---------------- Worker signals ----------------
        self.worker_signals = WorkerSignals()

        self.worker_signals.prepared.connect(self._on_worker_prepared)
        self.worker_signals.progress.connect(self._on_worker_progress)
        self.worker_signals.ocr_loading.connect(self._on_ocr_loading)
        self.worker_signals.done.connect(self._finish_search)
        self.worker_signals.fatal.connect(self._on_worker_fatal)

        # ---------------- Build UI ----------------
        self._build_layout()
        self._build_left_panel()
        self._build_right_panel()

        self._apply_theme()
        self._sync_ocr_controls()

        self.show_empty_state("ยังไม่มีผลลัพธ์")

        self._center_window()

    # ========================================================
    # Window / Theme
    # ========================================================

    def _build_layout(self):
        self.central_widget = QWidget()
        self.central_widget.setObjectName("central")

        self.setCentralWidget(self.central_widget)

        self.root_layout = QVBoxLayout(self.central_widget)
        self.root_layout.setContentsMargins(0, 0, 0, 0)
        self.root_layout.setSpacing(0)

    def _center_window(self):
        screen = QApplication.primaryScreen()
        if screen is None:
            return

        screen_geometry = screen.availableGeometry()
        frame_geometry = self.frameGeometry()
        frame_geometry.moveCenter(screen_geometry.center())
        self.move(frame_geometry.topLeft())

    def _apply_theme(self):
        QApplication.instance().setStyleSheet(get_stylesheet(self.dark_mode))
        if hasattr(self, "results_header"):
            self.render_results()
        if getattr(self, "settings_visible", False):
            self._position_settings_overlay()
            self.settings_overlay.raise_()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._position_settings_overlay()
        if getattr(self, "settings_visible", False):
            self.settings_overlay.raise_()

    def toggle_theme(self, checked):
        self.dark_mode = bool(checked)
        self._apply_theme()

    # ========================================================
    # Left panel
    # ========================================================

    def _build_left_panel(self):
        self.left_panel = QFrame()
        self.left_panel.setObjectName("leftPanel")

        self.root_layout.addWidget(self.left_panel)

        self.left_layout = QVBoxLayout(self.left_panel)
        self.left_layout.setContentsMargins(32, 20, 28, 24)
        self.left_layout.setSpacing(12)

        self._build_left_header()
        self._build_search_box()
        self._build_progress_area()
        self._build_result_toolbar()
        self._build_results_area()

    def _build_left_header(self):
        header = QFrame()

        layout = QGridLayout(header)
        layout.setContentsMargins(6, 0, 0, 4)

        layout.setColumnStretch(0, 1)
        layout.setColumnStretch(1, 0)
        layout.setColumnStretch(2, 1)

        spacer = QWidget()
        spacer.setFixedWidth(46)

        layout.addWidget(spacer, 0, 0, alignment=Qt.AlignmentFlag.AlignLeft)

        title = QLabel("Search your Documents")
        title.setFont(app_font(29, True))

        layout.addWidget(title, 0, 1, alignment=Qt.AlignmentFlag.AlignCenter)

        self.settings_toggle_button = QPushButton()
        self.settings_toggle_button.setObjectName("iconButton")
        self.settings_toggle_button.setFixedSize(46, 42)
        self.settings_toggle_button.setCursor(Qt.CursorShape.PointingHandCursor)

        if SETTING_ICON_PATH.exists():
            self.settings_toggle_button.setIcon(QIcon(str(SETTING_ICON_PATH)))
            self.settings_toggle_button.setIconSize(QSize(22, 22))
        else:
            self.settings_toggle_button.setText("⚙")
            self.settings_toggle_button.setFont(app_font(19, True))

        self.settings_toggle_button.clicked.connect(self.toggle_settings_panel)

        layout.addWidget(
            self.settings_toggle_button, 0, 2, alignment=Qt.AlignmentFlag.AlignRight
        )

        self.left_layout.addWidget(header)

    def _build_search_box(self):
        wrapper = QFrame()
        wrapper.setObjectName("searchBox")

        layout = QHBoxLayout(wrapper)
        layout.setContentsMargins(9, 9, 9, 9)
        layout.setSpacing(8)

        self.search_entry = QLineEdit()
        self.search_entry.setPlaceholderText(
            "พิมพ์คำที่ต้องการค้นหา เช่น คำศัพท์ ประโยค หรือคั่นหลายคำด้วย ,"
        )
        self.search_entry.setFont(app_font(16))
        self.search_entry.returnPressed.connect(self.on_search_clicked)

        layout.addWidget(self.search_entry, 1)

        self.search_button = QPushButton("ค้นหา")
        self.search_button.setObjectName("primaryButton")
        self.search_button.setFixedSize(118, 54)
        self.search_button.setFont(app_font(16, True))
        self.search_button.clicked.connect(self.on_search_clicked)

        layout.addWidget(self.search_button)

        self.left_layout.addWidget(wrapper)

    def _build_progress_area(self):
        area = QFrame()
        layout = QVBoxLayout(area)
        layout.setContentsMargins(6, 0, 0, 0)
        layout.setSpacing(7)

        top = QHBoxLayout()

        self.progress_status_label = QLabel("พร้อมค้นหาแล้ว")
        self.progress_status_label.setProperty("role", "secondary")
        self.progress_status_label.setFont(app_font(14, True))

        self.progress_count_label = QLabel("0 / 0 ไฟล์")
        self.progress_count_label.setProperty("role", "secondary")
        self.progress_count_label.setFont(app_font(14, True))

        top.addWidget(self.progress_status_label)
        top.addStretch()
        top.addWidget(self.progress_count_label)

        layout.addLayout(top)

        self.search_progress = QProgressBar()
        self.search_progress.setRange(0, 1000)
        self.search_progress.setValue(0)
        self.search_progress.setTextVisible(False)

        layout.addWidget(self.search_progress)

        self.left_layout.addWidget(area)

    def _build_result_toolbar(self):
        toolbar = QFrame()

        layout = QHBoxLayout(toolbar)
        layout.setContentsMargins(6, 0, 0, 0)

        self.result_count_label = QLabel("พบ 0 รายการ")
        self.result_count_label.setFont(app_font(16, True))

        layout.addWidget(self.result_count_label)
        layout.addStretch()

        sort_label = QLabel("เรียงตาม :")
        sort_label.setProperty("role", "muted")
        sort_label.setFont(app_font(13))

        layout.addWidget(sort_label)

        self.sort_menu = QComboBox()
        self.sort_menu.addItems(
            [
                "พบมากที่สุด",
                "พบน้อยที่สุด",
                "ชื่อไฟล์ A-Z",
                "ชื่อไฟล์ Z-A",
                "แก้ไขล่าสุด",
            ]
        )
        self.sort_menu.setFixedWidth(150)
        self.sort_menu.currentTextChanged.connect(lambda _value: self.render_results())

        layout.addWidget(self.sort_menu)

        self.result_type_menu = QComboBox()
        self.result_type_menu.addItems(
            [
                "ทั้งหมด",
                "Word",
                "PDF",
                "PowerPoint",
                "Excel",
                "รูปภาพ",
            ]
        )
        self.result_type_menu.setFixedWidth(120)
        self.result_type_menu.currentTextChanged.connect(
            lambda _value: self.render_results()
        )

        layout.addWidget(self.result_type_menu)

        self.left_layout.addWidget(toolbar)

    # ========================================================
    # Result area
    # ========================================================

    def _configure_result_columns(self, layout: QGridLayout):
        layout.setColumnMinimumWidth(0, RESULT_COL_WIDTHS[0])
        layout.setColumnMinimumWidth(2, RESULT_COL_WIDTHS[2])
        layout.setColumnMinimumWidth(3, RESULT_COL_WIDTHS[3])
        layout.setColumnMinimumWidth(4, RESULT_COL_WIDTHS[4])
        layout.setColumnMinimumWidth(5, RESULT_COL_WIDTHS[5])

        layout.setColumnStretch(0, 0)
        layout.setColumnStretch(1, 1)
        layout.setColumnStretch(2, 0)
        layout.setColumnStretch(3, 0)
        layout.setColumnStretch(4, 0)
        layout.setColumnStretch(5, 0)

    def _build_results_area(self):
        self.results_section = QFrame()

        section_layout = QVBoxLayout(self.results_section)
        section_layout.setContentsMargins(0, 0, 0, 0)
        section_layout.setSpacing(5)

        self.results_header = QFrame()
        self.results_header.setObjectName("resultsHeader")

        header_layout = QGridLayout(self.results_header)
        header_layout.setContentsMargins(10, 5, 29, 5)
        header_layout.setHorizontalSpacing(10)

        self._configure_result_columns(header_layout)

        headers = [
            ("ประเภท", 0),
            ("ชื่อไฟล์", 1),
            ("พบ", 2),
            ("ตำแหน่ง", 3),
            ("ขนาด / วันที่", 4),
            ("", 5),
        ]

        for text, column in headers:
            label = QLabel(text)
            label.setProperty("role", "muted")
            label.setFont(app_font(12, True))
            header_layout.addWidget(label, 0, column)

        section_layout.addWidget(self.results_header)

        self.results_scroll = QScrollArea()
        self.results_scroll.setWidgetResizable(True)
        self.results_scroll.setVerticalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOn
        )

        self.results_container = QWidget()

        self.results_layout = QVBoxLayout(self.results_container)
        self.results_layout.setContentsMargins(0, 0, 5, 0)
        self.results_layout.setSpacing(6)
        self.results_layout.setAlignment(Qt.AlignmentFlag.AlignTop)

        self.results_scroll.setWidget(self.results_container)

        section_layout.addWidget(self.results_scroll, 1)

        self.left_layout.addWidget(self.results_section, 1)

    def clear_results(self):
        while self.results_layout.count():
            item = self.results_layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()

    def show_empty_state(
        self,
        title,
        subtitle="เลือกโฟลเดอร์ กำหนดตัวเลือก แล้วเริ่มค้นหาคำ",
    ):
        self.clear_results()

        empty = QFrame()
        layout = QVBoxLayout(empty)
        layout.setContentsMargins(0, 80, 0, 80)

        title_label = QLabel(title)
        title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title_label.setFont(app_font(19, True))

        subtitle_label = QLabel(subtitle)
        subtitle_label.setProperty("role", "muted")
        subtitle_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        subtitle_label.setFont(app_font(13))

        layout.addWidget(title_label)
        layout.addWidget(subtitle_label)

        self.results_layout.addWidget(empty)

    # ========================================================
    # Settings overlay (right panel)
    # ========================================================

    def _build_right_panel(self):
        self.settings_overlay = QFrame(self.central_widget)
        self.settings_overlay.setObjectName("settingsOverlay")
        self.settings_overlay.setFixedWidth(SETTINGS_WIDTH)

        overlay_layout = QVBoxLayout(self.settings_overlay)
        overlay_layout.setContentsMargins(0, 0, 0, 0)

        self.settings_scroll = QScrollArea()
        self.settings_scroll.setWidgetResizable(True)
        self.settings_scroll.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOff
        )

        self.settings_content = QWidget()
        self.settings_content.setMaximumWidth(SETTINGS_WIDTH - 2)

        self.settings_layout = QVBoxLayout(self.settings_content)
        self.settings_layout.setContentsMargins(14, 16, 14, 16)
        self.settings_layout.setSpacing(8)

        self.settings_scroll.setWidget(self.settings_content)

        overlay_layout.addWidget(self.settings_scroll)

        self._settings_title()
        self._folder_section()
        self._file_type_section()
        self._search_option_section()
        self._algorithm_section()
        self._theme_section()

        self.settings_layout.addStretch()

        self.settings_overlay.hide()

    def _settings_title(self):
        header = QFrame()
        layout = QHBoxLayout(header)
        layout.setContentsMargins(4, 0, 0, 4)

        title = QLabel("ตั้งค่าการค้นหา")
        title.setFont(app_font(20, True))

        layout.addWidget(title)
        layout.addStretch()

        close_button = QPushButton("✕")
        close_button.setObjectName("flatButton")
        close_button.setFixedSize(36, 34)
        close_button.clicked.connect(self.toggle_settings_panel)

        layout.addWidget(close_button)

        self.settings_layout.addWidget(header)

    def _settings_card(self, title, subtitle=None):
        card = QFrame()
        card.setObjectName("settingsCard")

        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(14, 12, 14, 13)
        card_layout.setSpacing(8)

        title_label = QLabel(title)
        title_label.setProperty("role", "accent")
        title_label.setFont(app_font(15, True))

        card_layout.addWidget(title_label)

        if subtitle:
            subtitle_label = QLabel(subtitle)
            subtitle_label.setProperty("role", "muted")
            subtitle_label.setWordWrap(True)
            subtitle_label.setFont(app_font(12))

            card_layout.addWidget(subtitle_label)

        body = QFrame()

        body_layout = QVBoxLayout(body)
        body_layout.setContentsMargins(0, 2, 0, 0)
        body_layout.setSpacing(8)

        card_layout.addWidget(body)

        self.settings_layout.addWidget(card)

        return body, body_layout

    def _folder_section(self):
        body, layout = self._settings_card(
            "โฟลเดอร์ที่ค้นหา",
            "เลือกตำแหน่งหลักที่ต้องการให้ระบบสแกน",
        )

        self.folder_path_label = QLabel("ยังไม่ได้เลือกโฟลเดอร์")
        self.folder_path_label.setProperty("role", "secondary")
        self.folder_path_label.setWordWrap(True)

        layout.addWidget(self.folder_path_label)

        self.folder_button = QPushButton("เลือกโฟลเดอร์")
        self.folder_button.setMinimumHeight(40)
        self.folder_button.clicked.connect(self.choose_folder)

        layout.addWidget(self.folder_button)

        self.search_setting_widgets.append(self.folder_button)

    def _file_type_section(self):
        body, layout = self._settings_card(
            "ชนิดไฟล์",
            "เลือกชนิดเอกสารที่ต้องการค้นหา",
        )

        grid_widget = QFrame()
        grid = QGridLayout(grid_widget)
        grid.setContentsMargins(0, 0, 0, 0)

        self.word_check = QCheckBox("Word")
        self.pdf_check = QCheckBox("PDF")
        self.powerpoint_check = QCheckBox("PowerPoint")
        self.excel_check = QCheckBox("Excel")
        self.image_check = QCheckBox("รูปภาพ")

        file_type_checks = [
            self.word_check,
            self.pdf_check,
            self.powerpoint_check,
            self.excel_check,
            self.image_check,
        ]

        for checkbox in file_type_checks:
            checkbox.setChecked(True)

        for index, checkbox in enumerate(file_type_checks):
            grid.addWidget(checkbox, index // 2, index % 2)
            self.search_setting_widgets.append(checkbox)

        layout.addWidget(grid_widget)

        action_row = QHBoxLayout()

        self.select_all_filetypes_button = QPushButton("เลือกทั้งหมด")
        self.select_all_filetypes_button.setObjectName("flatButton")
        self.select_all_filetypes_button.clicked.connect(
            lambda: self._set_all_file_types(True)
        )

        self.clear_all_filetypes_button = QPushButton("ล้างทั้งหมด")
        self.clear_all_filetypes_button.setObjectName("flatButton")
        self.clear_all_filetypes_button.clicked.connect(
            lambda: self._set_all_file_types(False)
        )

        action_row.addWidget(self.select_all_filetypes_button)
        action_row.addWidget(self.clear_all_filetypes_button)

        layout.addLayout(action_row)

        self.search_setting_widgets.extend(
            [
                self.select_all_filetypes_button,
                self.clear_all_filetypes_button,
            ]
        )

    def _setting_switch_row(self, layout, label_text, checked=False, bold=False):
        row = QFrame()
        row_layout = QHBoxLayout(row)
        row_layout.setContentsMargins(0, 0, 0, 0)

        label = QLabel(label_text)
        label.setFont(app_font(13 if not bold else 14, bold))

        switch = ToggleSwitch()
        switch.setChecked(checked)

        row_layout.addWidget(label)
        row_layout.addStretch()
        row_layout.addWidget(switch)

        layout.addWidget(row)

        return label, switch

    def _search_option_section(self):
        body, layout = self._settings_card(
            "ตัวเลือกการค้นหา",
            "เปิดเฉพาะตัวเลือกที่จำเป็นกับการค้นหาครั้งนี้",
        )

        _, self.search_filename_switch = self._setting_switch_row(
            layout, "ค้นจากชื่อไฟล์", True
        )

        _, self.subfolder_switch = self._setting_switch_row(
            layout, "ค้นหาในโฟลเดอร์ย่อย", True
        )

        _, self.case_sensitive_switch = self._setting_switch_row(
            layout, "แยกตัวพิมพ์เล็ก / พิมพ์ใหญ่", False
        )

        _, self.whole_word_switch = self._setting_switch_row(
            layout, "ค้นหาเฉพาะคำเต็ม", False
        )

        self.search_setting_widgets.extend(
            [
                self.search_filename_switch,
                self.subfolder_switch,
                self.case_sensitive_switch,
                self.whole_word_switch,
            ]
        )

        divider = QFrame()
        divider.setFrameShape(QFrame.Shape.HLine)
        divider.setObjectName("secondarySurface")
        divider.setFixedHeight(1)

        layout.addWidget(divider)

        _, self.ocr_master_switch = self._setting_switch_row(
            layout, "เปิดใช้งาน OCR", False, True
        )

        self.ocr_master_switch.toggled.connect(self._sync_ocr_controls)
        self.search_setting_widgets.append(self.ocr_master_switch)

        hint = QLabel("ปิดสวิตช์นี้เพื่อปิด OCR รูปภาพและ PDF สแกนทั้งหมด")
        hint.setProperty("role", "muted")
        hint.setWordWrap(True)
        hint.setFont(app_font(11))

        layout.addWidget(hint)

        self.ocr_image_label, self.ocr_image_switch = self._setting_switch_row(
            layout, "OCR รูปภาพ", False
        )

        self.ocr_pdf_label, self.ocr_pdf_switch = self._setting_switch_row(
            layout, "OCR PDF ที่เป็นภาพสแกน", False
        )

    def _algorithm_section(self):
        body, layout = self._settings_card(
            "อัลกอริทึมการค้นหา",
            "เลือกวิธีประมวลผลคำหรือให้ระบบเลือกให้อัตโนมัติ",
        )

        self.algorithm_menu = QComboBox()
        self.algorithm_menu.addItems(ALGORITHMS)
        self.algorithm_menu.setFont(app_font(13))
        self.algorithm_menu.setCursor(Qt.CursorShape.PointingHandCursor)
        # เพิ่ม 2 บรรทัดนี้เพื่อไม่ให้ QComboBox ดันความกว้าง Card
        self.algorithm_menu.setMinimumWidth(0)
        self.algorithm_menu.setSizePolicy(
            QSizePolicy.Policy.Ignored,
            QSizePolicy.Policy.Fixed,
        )

        self.algo_desc_label = QLabel()
        self.algo_desc_label.setProperty("role", "muted")
        self.algo_desc_label.setWordWrap(True)
        self.algo_desc_label.setFont(app_font(11))

        self.algorithm_menu.currentTextChanged.connect(self._update_algo_description)
        self._update_algo_description(self.algorithm_menu.currentText())

        layout.addWidget(self.algorithm_menu)
        layout.addWidget(self.algo_desc_label)

        self.search_setting_widgets.append(self.algorithm_menu)

    def _update_algo_description(self, algo_name: str):
        descriptions = {
            "Auto (แนะนำ)": "ระบบเลือกอัลกอริทึมที่เหมาะสมให้เองตามประเภทข้อมูลและคำค้นหา",
            "String Matching (Default)": "ค้นหาแบบจับคู่ข้อความตรงตัวมาตรฐาน",
            "Boyer-Moore Algorithm": "กระโดดข้ามอักขระจากขวาไปซ้าย (เหมาะกับคำยาวและภาษาอังกฤษ)",
            "KMP Algorithm": "สร้างตาราง LPS ลดการย้อนเทียบซ้ำซ้อน (เสถียร O(N+M))",
            "Levenshtein (Fuzzy Match)": "ค้นหาคำใกล้เคียง (ความเหมือน ≥ 80%) แก้ปัญหา OCR อ่านเพี้ยน",
            "Aho-Corasick (Multi-Keyword)": "ค้นหาหลายคำพร้อมกันในรอบเดียว (คั่นคำด้วยเครื่องหมาย , )",
        }
        self.algo_desc_label.setText(descriptions.get(algo_name, ""))

    def _sync_ocr_controls(self, *_args):
        enabled = self.ocr_master_switch.isChecked()

        if self.settings_locked:
            self.ocr_master_switch.setEnabled(False)
            self.ocr_image_switch.setEnabled(False)
            self.ocr_pdf_switch.setEnabled(False)
            self.ocr_image_label.setEnabled(False)
            self.ocr_pdf_label.setEnabled(False)
            return

        self.ocr_master_switch.setEnabled(True)

        if enabled:
            self.ocr_image_switch.setEnabled(True)
            self.ocr_pdf_switch.setEnabled(True)
            self.ocr_image_label.setEnabled(True)
            self.ocr_pdf_label.setEnabled(True)
        else:
            self.ocr_image_switch.setChecked(False)
            self.ocr_pdf_switch.setChecked(False)
            self.ocr_image_switch.setEnabled(False)
            self.ocr_pdf_switch.setEnabled(False)
            self.ocr_image_label.setEnabled(False)
            self.ocr_pdf_label.setEnabled(False)

    def _theme_section(self):
        body, layout = self._settings_card("หน้าตาโปรแกรม", "สลับโหมดสว่างและมืด")

        _, self.theme_switch = self._setting_switch_row(
            layout, "โหมดสว่างและมืด", True
        )

        self.theme_switch.toggled.connect(self.toggle_theme)

    def _set_settings_locked(self, locked):
        self.settings_locked = bool(locked)
        enabled = not self.settings_locked

        for widget in self.search_setting_widgets:
            widget.setEnabled(enabled)

        self._sync_ocr_controls()
        self.theme_switch.setEnabled(True)

    def toggle_settings_panel(self):
        if self.settings_visible:
            self._hide_settings_overlay()
        else:
            self._show_settings_overlay()

    def _show_settings_overlay(self):
        self.settings_visible = True
        self._position_settings_overlay()
        self.settings_overlay.show()
        self.settings_overlay.raise_()

    def _hide_settings_overlay(self):
        self.settings_visible = False
        self.settings_overlay.hide()

    def _position_settings_overlay(self):
        if not hasattr(self, "settings_overlay"):
            return

        width = SETTINGS_WIDTH
        height = self.central_widget.height()

        self.settings_overlay.setGeometry(
            self.central_widget.width() - width,
            0,
            width,
            height,
        )

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._position_settings_overlay()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key.Key_Escape and self.settings_visible:
            self._hide_settings_overlay()
            return
        super().keyPressEvent(event)

    # ========================================================
    # UI actions
    # ========================================================

    def _set_all_file_types(self, value):
        for checkbox in (
            self.word_check,
            self.pdf_check,
            self.powerpoint_check,
            self.excel_check,
            self.image_check,
        ):
            checkbox.setChecked(value)

    def choose_folder(self):
        folder = QFileDialog.getExistingDirectory(
            self,
            "เลือกโฟลเดอร์ที่ต้องการค้นหา",
            self.current_folder or str(Path.home()),
        )

        if not folder:
            return

        self.current_folder = folder
        self.folder_path_label.setText(folder)
        self.progress_status_label.setText("เลือกโฟลเดอร์แล้ว พร้อมค้นหา")

    # ========================================================
    # Search orchestration
    # ========================================================

    def on_search_clicked(self):
        if self.is_searching:
            self.cancel_event.set()
            self.progress_status_label.setText("กำลังยกเลิกการค้นหา...")
            return

        if not self.current_folder:
            QMessageBox.warning(
                self,
                "ยังไม่ได้เลือกโฟลเดอร์",
                "กรุณาเลือกโฟลเดอร์ที่ต้องการค้นหาก่อน",
            )
            return

        selected_extensions = self._selected_extensions()

        if not selected_extensions:
            QMessageBox.warning(
                self,
                "ยังไม่ได้เลือกชนิดไฟล์",
                "กรุณาเลือกชนิดไฟล์อย่างน้อย 1 ประเภท",
            )
            return

        keyword = self.search_entry.text().strip()
        self.current_keyword = keyword

        selected_algorithm = self.algorithm_menu.currentText()

        options = {
            "keyword": keyword,
            "algorithm": selected_algorithm,
            "extensions": selected_extensions,
            "search_filename": self.search_filename_switch.isChecked(),
            "subfolders": self.subfolder_switch.isChecked(),
            "case_sensitive": self.case_sensitive_switch.isChecked(),
            "whole_word": self.whole_word_switch.isChecked(),
            "ocr_open_close": self.ocr_master_switch.isChecked(),
            "ocr_image": (
                self.ocr_master_switch.isChecked()
                and self.ocr_image_switch.isChecked()
            ),
            "ocr_pdf": (
                self.ocr_master_switch.isChecked()
                and self.ocr_pdf_switch.isChecked()
            ),
        }

        self.cancel_event.clear()
        self.is_searching = True

        self._set_settings_locked(True)

        self.found_files = []

        self.search_button.setText("ยกเลิก")
        self.search_button.setObjectName("dangerButton")
        self._refresh_widget_style(self.search_button)

        self.progress_status_label.setText("กำลังเตรียมรายการไฟล์...")
        self.progress_count_label.setText("0 / 0 ไฟล์")
        self.search_progress.setValue(0)

        self.clear_results()
        self.result_count_label.setText("พบ 0 รายการ")

        self._worker_thread = threading.Thread(
            target=search_worker,
            args=(
                self.current_folder,
                options,
                self.cancel_event,
                self.worker_signals,
            ),
            daemon=True,
        )

        self._worker_thread.start()

    def _refresh_widget_style(self, widget):
        widget.style().unpolish(widget)
        widget.style().polish(widget)
        widget.update()

    def _selected_extensions(self):
        extensions = set()

        if self.word_check.isChecked():
            extensions |= TYPE_EXTENSIONS["Word"]
        if self.pdf_check.isChecked():
            extensions |= TYPE_EXTENSIONS["PDF"]
        if self.powerpoint_check.isChecked():
            extensions |= TYPE_EXTENSIONS["PowerPoint"]
        if self.excel_check.isChecked():
            extensions |= TYPE_EXTENSIONS["Excel"]
        if self.image_check.isChecked():
            extensions |= TYPE_EXTENSIONS["รูปภาพ"]

        return extensions

    def _on_worker_prepared(self, total):
        self.progress_count_label.setText(f"0 / {total} ไฟล์")
        if total == 0:
            self.progress_status_label.setText("ไม่พบไฟล์ตามชนิดที่เลือก")

    def _on_worker_progress(self, current, total, filename):
        ratio = current / total if total else 0
        self.search_progress.setValue(int(ratio * 1000))
        self.progress_count_label.setText(f"{current} / {total} ไฟล์")
        self.progress_status_label.setText(f"กำลังค้นหา: {filename}")

    def _on_ocr_loading(self):
        self.progress_status_label.setText("กำลังโหลด OCR ไทย + English ครั้งแรก...")

    def _on_worker_fatal(self, message):
        self._set_settings_locked(False)
        self._reset_search_button()
        QMessageBox.critical(self, "เกิดข้อผิดพลาด", message)

    def _finish_search(self, results, elapsed, errors, cancelled):
        self.found_files = results
        self.is_searching = False
        self.cancel_event.clear()

        self._set_settings_locked(False)
        self._reset_search_button()

        algo_used = self.algorithm_menu.currentText()
        if algo_used == "Auto (แนะนำ)" and results:
            actual_algos = sorted({r.get("used_algo", "") for r in results if r.get("used_algo")})
            if actual_algos:
                algo_used = f"Auto -> {', '.join(actual_algos)}"

        if cancelled:
            self.progress_status_label.setText(
                f"ยกเลิกแล้ว ใช้เวลา {elapsed:.2f} วินาที ({algo_used})"
            )
        else:
            suffix = f" • ข้าม {errors} ไฟล์" if errors else ""
            self.progress_status_label.setText(
                f"ค้นหาเสร็จแล้ว ใช้เวลา {elapsed:.2f} วินาที [{algo_used}]{suffix}"
            )
            self.search_progress.setValue(1000)

        self.render_results()

    def _reset_search_button(self):
        self.is_searching = False
        self.search_button.setText("ค้นหา")
        self.search_button.setObjectName("primaryButton")
        self._refresh_widget_style(self.search_button)

    # ========================================================
    # Results rendering
    # ========================================================

    def _result_type_name(self, ext):
        if ext == ".docx":
            return "Word"
        if ext == ".pdf":
            return "PDF"
        if ext == ".pptx":
            return "PowerPoint"
        if ext == ".xlsx":
            return "Excel"
        if ext in {".jpg", ".jpeg", ".png"}:
            return "รูปภาพ"
        return "อื่น ๆ"

    def render_results(self):
        if not hasattr(self, "results_layout"):
            return

        selected_type = self.result_type_menu.currentText()
        sort_mode = self.sort_menu.currentText()

        files = list(self.found_files)

        if selected_type != "ทั้งหมด":
            files = [
                item
                for item in files
                if self._result_type_name(item["ext"]) == selected_type
            ]

        if sort_mode == "พบมากที่สุด":
            files.sort(
                key=lambda item: (item["count"], item["name"].lower()),
                reverse=True,
            )
        elif sort_mode == "พบน้อยที่สุด":
            files.sort(key=lambda item: (item["count"], item["name"].lower()))
        elif sort_mode == "ชื่อไฟล์ A-Z":
            files.sort(key=lambda item: item["name"].lower())
        elif sort_mode == "ชื่อไฟล์ Z-A":
            files.sort(key=lambda item: item["name"].lower(), reverse=True)
        elif sort_mode == "แก้ไขล่าสุด":
            files.sort(key=lambda item: item["mtime"], reverse=True)

        self.filtered_files = files
        self.clear_results()

        MAX_DISPLAY = 1000
        display_files = files[:MAX_DISPLAY]

        self.result_count_label.setText(f"พบ {len(files)} รายการ")

        if not files:
            if self.current_keyword:
                self.show_empty_state(
                    f"ไม่พบคำว่า \u201c{self.current_keyword}\u201d",
                    "ลองเปลี่ยนคำค้นหา อัลกอริทึม ชนิดไฟล์ หรือตัวเลือกการค้นหา",
                )
            else:
                self.show_empty_state(
                    "ไม่พบไฟล์ตามเงื่อนไข",
                    "ลองเลือกชนิดไฟล์อื่น หรือเปิดการค้นหาในโฟลเดอร์ย่อย",
                )
            return

        for file_data in display_files:
            self.create_result_card(file_data)

    def create_result_card(self, file_data):
        badge_text, badge_color = FILE_COLORS.get(
            file_data["ext"],
            ("FILE", "#667085"),
        )

        row_frame = QFrame()
        row_frame.setObjectName("resultCard")

        row_layout = QGridLayout(row_frame)
        row_layout.setContentsMargins(10, 7, 10, 7)
        row_layout.setHorizontalSpacing(10)

        self._configure_result_columns(row_layout)

        type_box = QLabel(badge_text)
        type_box.setAlignment(Qt.AlignmentFlag.AlignCenter)
        type_box.setFixedSize(64, 28)
        type_box.setFont(app_font(11, True))
        type_box.setStyleSheet(
            f"""
            QLabel {{
                color: white;
                background-color: {badge_color};
                border-radius: 6px;
            }}
            """
        )

        row_layout.addWidget(type_box, 0, 0, alignment=Qt.AlignmentFlag.AlignLeft)

        name_label = QLabel(file_data["name"])
        name_label.setFont(app_font(13, True))
        name_label.setToolTip(file_data["path"])
        name_label.setMinimumWidth(0)
        name_label.setSizePolicy(
            QSizePolicy.Policy.Ignored,
            QSizePolicy.Policy.Preferred,
        )

        row_layout.addWidget(name_label, 0, 1)

        count_text = f"{file_data['count']} จุด" if self.current_keyword else "-"
        count_label = QLabel(count_text)
        count_label.setFont(app_font(12, True))

        row_layout.addWidget(count_label, 0, 2)

        location_label = QLabel(self._location_summary(file_data["locations"]))
        location_label.setProperty("role", "accent")
        location_label.setWordWrap(True)
        location_label.setMaximumWidth(RESULT_COL_WIDTHS[3])

        row_layout.addWidget(location_label, 0, 3)

        meta_label = QLabel(file_data["meta"])
        meta_label.setProperty("role", "muted")
        meta_label.setFixedWidth(RESULT_COL_WIDTHS[4])
        meta_label.setFont(app_font(11))

        row_layout.addWidget(meta_label, 0, 4)

        action_widget = QFrame()
        action_widget.setFixedWidth(RESULT_COL_WIDTHS[5])
        action_layout = QHBoxLayout(action_widget)
        action_layout.setContentsMargins(0, 0, 0, 0)
        action_layout.setSpacing(5)

        open_button = QPushButton("เปิดไฟล์")
        open_button.setObjectName("primaryButton")
        open_button.setFixedSize(70, 30)
        open_button.clicked.connect(
            lambda _checked=False, data=file_data: self.open_result_file(data)
        )

        location_button = QPushButton("ตำแหน่ง")
        location_button.setFixedSize(70, 30)
        location_button.clicked.connect(
            lambda _checked=False, path=file_data["path"]: open_file_location(path, self)
        )

        action_layout.addWidget(open_button)
        action_layout.addWidget(location_button)

        row_layout.addWidget(action_widget, 0, 5)

        self.results_layout.addWidget(row_frame)

    def _location_summary(self, locations):
        if not locations:
            return "-"
        labels = [location["label"] for location in locations[:3]]
        text = ", ".join(labels)
        if len(locations) > 3:
            text += f" +{len(locations) - 3}"
        return text

    # ========================================================
    # Open result / location picker
    # ========================================================

    def open_result_file(self, file_data):
        locations = file_data.get("locations", [])
        if not locations:
            open_normally(file_data["path"], self)
            return
        if len(locations) == 1:
            open_at_location(file_data, locations[0], self)
            return
        self._show_location_picker(file_data, locations)

    def _show_location_picker(self, file_data, locations):
        dialog = QDialog(self)
        dialog.setWindowTitle("เลือกตำแหน่งที่พบ")
        dialog.resize(470, 500)
        dialog.setMinimumSize(420, 380)

        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(22, 22, 22, 18)

        title = QLabel("เลือกตำแหน่งที่ต้องการเปิด")
        title.setFont(app_font(18, True))
        layout.addWidget(title)

        filename = QLabel(file_data["name"])
        filename.setProperty("role", "muted")
        filename.setWordWrap(True)
        filename.setFont(app_font(13))
        layout.addWidget(filename)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)

        content = QWidget()
        content_layout = QVBoxLayout(content)
        content_layout.setAlignment(Qt.AlignmentFlag.AlignTop)

        for index, location in enumerate(locations, start=1):
            button = QPushButton(f"{index}. {location['label']}")
            button.setMinimumHeight(40)
            button.clicked.connect(
                lambda _checked=False, loc=location: self._choose_location(
                    dialog, file_data, loc
                )
            )
            content_layout.addWidget(button)

        scroll.setWidget(content)
        layout.addWidget(scroll, 1)
        dialog.exec()

    def _choose_location(self, picker, file_data, location):
        picker.accept()
        open_at_location(file_data, location, self)

    def closeEvent(self, event):
        self.cancel_event.set()
        event.accept()


# ============================================================
# Entry point
# ============================================================

if __name__ == "__main__":
    app = QApplication([])
    window = App()
    window.show()
    app.exec()