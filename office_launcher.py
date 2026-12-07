# ============================================================
# office_launcher.py - ระบบเปิดไฟล์และนำทาง
# รวมฟังก์ชันเปิดไฟล์ด้วย win32com / os / subprocess
# ============================================================

import os
import subprocess
from pathlib import Path

from PySide6.QtWidgets import QMessageBox

try:
    import win32com.client as win32
    PYWIN32_AVAILABLE = True
except ImportError:
    win32 = None
    PYWIN32_AVAILABLE = False


# ============================================================
# เปิดไฟล์ปกติ
# ============================================================

def open_normally(filepath, parent_widget=None):
    try:
        if os.name != "nt":
            QMessageBox.information(
                parent_widget,
                "รองรับ Windows 11",
                "ฟังก์ชันเปิดไฟล์ของโปรแกรมนี้ออกแบบสำหรับ Windows 11",
            )
            return

        os.startfile(filepath)

    except Exception as exc:
        QMessageBox.critical(
            parent_widget,
            "เปิดไฟล์ไม่สำเร็จ",
            str(exc),
        )


# ============================================================
# เปิดตำแหน่งไฟล์ใน Explorer
# ============================================================

def open_file_location(filepath, parent_widget=None):
    try:
        if os.name != "nt":
            QMessageBox.information(
                parent_widget,
                "รองรับ Windows",
                "ฟังก์ชันนี้ออกแบบสำหรับ Windows",
            )
            return

        subprocess.Popen(
            [
                "explorer",
                f"/select,{os.path.normpath(filepath)}",
            ]
        )

    except Exception as exc:
        QMessageBox.critical(
            parent_widget,
            "เปิดตำแหน่งไม่สำเร็จ",
            str(exc),
        )


# ============================================================
# แจ้งเตือน pywin32 ไม่พร้อม
# ============================================================

def _pywin32_warning(filepath, parent_widget=None):
    QMessageBox.warning(
        parent_widget,
        "ไม่พบ pywin32",
        (
            "การเปิดไปยังตำแหน่งใน Word / Excel / PowerPoint "
            "จำเป็นต้องติดตั้ง pywin32 ก่อน\n\n"
            "คำสั่ง:\n"
            "pip install pywin32\n\n"
            "โปรแกรมจะเปิดไฟล์แบบปกติแทน"
        ),
    )

    open_normally(filepath, parent_widget)


# ============================================================
# เปิด Word ไปยังตำแหน่ง
# ============================================================

def open_word_location(filepath, location):
    word = win32.Dispatch(
        "Word.Application"
    )
    word.Visible = True

    document = word.Documents.Open(
        os.path.abspath(filepath)
    )

    kind = location.get("kind")

    if kind == "word_paragraph":
        paragraph_index = int(
            location["paragraph"]
        )

        paragraph_range = document.Paragraphs(
            paragraph_index
        ).Range

        char_start = int(
            location.get(
                "char_start",
                0,
            )
        )

        char_end = int(
            location.get(
                "char_end",
                char_start + 1,
            )
        )

        start = (
            paragraph_range.Start
            + char_start
        )

        end = (
            paragraph_range.Start
            + char_end
        )

        match_range = document.Range(
            Start=start,
            End=end,
        )

        match_range.Select()

        try:
            word.ActiveWindow.ScrollIntoView(
                match_range,
                True,
            )
        except Exception:
            pass

    elif kind == "word_table":
        table_index = int(
            location["table"]
        )
        row_index = int(
            location["row"]
        )
        column_index = int(
            location["column"]
        )

        cell_range = (
            document.Tables(
                table_index
            )
            .Cell(
                row_index,
                column_index,
            )
            .Range
        )

        cell_range.Select()

        try:
            word.ActiveWindow.ScrollIntoView(
                cell_range,
                True,
            )
        except Exception:
            pass


# ============================================================
# เปิด Excel ไปยังตำแหน่ง
# ============================================================

def open_excel_location(filepath, location):
    excel = win32.Dispatch(
        "Excel.Application"
    )
    excel.Visible = True

    workbook = excel.Workbooks.Open(
        os.path.abspath(filepath)
    )

    worksheet = workbook.Worksheets(
        location["sheet"]
    )

    worksheet.Activate()

    target = worksheet.Range(
        location["cell"]
    )

    target.Select()

    excel.Goto(
        target,
        True,
    )


# ============================================================
# เปิด PowerPoint ไปยังตำแหน่ง
# ============================================================

def open_powerpoint_location(filepath, location):
    powerpoint = win32.Dispatch(
        "PowerPoint.Application"
    )
    powerpoint.Visible = True

    presentation = powerpoint.Presentations.Open(
        os.path.abspath(filepath),
        WithWindow=True,
    )

    slide_number = int(
        location["slide"]
    )

    try:
        presentation.Windows(
            1
        ).View.GotoSlide(
            slide_number
        )
    except Exception:
        pass


# ============================================================
# Dispatcher: เปิดไฟล์ไปยังตำแหน่งที่ค้นพบ
# ============================================================

def open_at_location(file_data, location, parent_widget=None):
    """
    เรียกจาก main.py เมื่อผู้ใช้เลือกตำแหน่งที่ต้องการเปิด
    """
    filepath = file_data["path"]
    ext = file_data["ext"]
    kind = location.get("kind")

    try:
        if kind == "filename":
            open_normally(filepath, parent_widget)
            return

        if ext == ".docx":
            if not PYWIN32_AVAILABLE:
                _pywin32_warning(filepath, parent_widget)
                return

            open_word_location(
                filepath,
                location,
            )

        elif ext == ".xlsx":
            if not PYWIN32_AVAILABLE:
                _pywin32_warning(filepath, parent_widget)
                return

            open_excel_location(
                filepath,
                location,
            )

        elif ext == ".pptx":
            if not PYWIN32_AVAILABLE:
                _pywin32_warning(filepath, parent_widget)
                return

            open_powerpoint_location(
                filepath,
                location,
            )

        elif ext == ".pdf":
            page = int(
                location.get(
                    "page",
                    1,
                )
            )

            uri = Path(
                filepath
            ).resolve().as_uri()

            try:
                os.startfile(
                    f"{uri}#page={page}"
                )
            except OSError:
                os.startfile(filepath)

        else:
            open_normally(filepath, parent_widget)

    except Exception as exc:
        QMessageBox.critical(
            parent_widget,
            "เปิดไฟล์ไม่สำเร็จ",
            f"{exc}\n\nจะเปิดไฟล์แบบปกติแทน",
        )

        open_normally(filepath, parent_widget)
