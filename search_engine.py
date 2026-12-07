# ============================================================
# search_engine.py - ระบบประมวลผลการค้นหา
# โครงสร้าง: 1. จัดกลุ่มตามชนิดไฟล์ -> 2. เลือก Algorithm (Auto/Manual) -> 3. สกัดข้อความและจับคู่คำ
# ============================================================

import os
import re
import time
import threading
from collections import deque
from datetime import datetime
from pathlib import Path

import pymupdf
import docx
from pptx import Presentation
import openpyxl

from PySide6.QtCore import QObject, Signal
from PIL import Image

try:
    import numpy as np
except ImportError:
    np = None

try:
    import easyocr
except ImportError:
    easyocr = None


# ============================================================
# Constants
# ============================================================

SUPPORTED_EXTENSIONS = {
    ".docx",
    ".xlsx",
    ".pptx",
    ".ppt",
    ".pdf",
    ".jpg",
    ".jpeg",
    ".png",
}

TYPE_EXTENSIONS = {
    "Word": {".docx"},
    "PDF": {".pdf"},
    "PowerPoint": {".pptx"},
    "Excel": {".xlsx"},
    "รูปภาพ": {".jpg", ".jpeg", ".png"},
}

GROUP_ORDER = ["Excel", "Word", "PowerPoint", "PDF", "Image"]

EXT_TO_GROUP = {
    ".xlsx": "Excel",
    ".docx": "Word",
    ".pptx": "PowerPoint",
    ".ppt": "PowerPoint",
    ".pdf": "PDF",
    ".jpg": "Image",
    ".jpeg": "Image",
    ".png": "Image",
}

ALGORITHMS = [
    "Auto (แนะนำ)",
    "String Matching (Default)",
    "Boyer-Moore Algorithm",
    "KMP Algorithm",
    "Levenshtein (Fuzzy Match)",
    "Aho-Corasick (Multi-Keyword)",
]


# ============================================================
# Worker Signals
# ============================================================

class WorkerSignals(QObject):
    prepared = Signal(int)
    progress = Signal(int, int, str)
    ocr_loading = Signal()
    done = Signal(object, float, int, bool)
    fatal = Signal(str)


# ============================================================
# Helpers
# ============================================================

def human_size(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 ** 2:
        return f"{num_bytes / 1024:.1f} KB"
    if num_bytes < 1024 ** 3:
        return f"{num_bytes / (1024 ** 2):.1f} MB"
    return f"{num_bytes / (1024 ** 3):.1f} GB"


def modified_date(filepath: str) -> str:
    try:
        dt = datetime.fromtimestamp(os.path.getmtime(filepath))
        return dt.strftime("%d/%m/%Y %H:%M")
    except OSError:
        return "-"


def make_preview(text: str, start: int, end: int, radius: int = 55) -> str:
    text = " ".join(str(text).split())

    if not text:
        return ""

    start = max(0, min(start, len(text)))
    end = max(start, min(end, len(text)))

    left = max(0, start - radius)
    right = min(len(text), end + radius)

    snippet = text[left:right].strip()

    if left > 0:
        snippet = "..." + snippet

    if right < len(text):
        snippet += "..."

    return snippet


# ============================================================
# Search Algorithms Implementation
# ============================================================

def _is_whole_word_boundary(text: str, start: int, end: int) -> bool:
    left_ok = (start == 0) or (not text[start - 1].isalnum() and text[start - 1] != "_")
    right_ok = (end == len(text)) or (not text[end].isalnum() and text[end] != "_")
    return left_ok and right_ok


def _search_regex_default(text: str, keyword: str, case_sensitive: bool, whole_word: bool):
    flags = 0 if case_sensitive else re.IGNORECASE
    escaped = re.escape(keyword)
    pattern = rf"(?<!\w){escaped}(?!\w)" if whole_word else escaped
    try:
        return [(m.start(), m.end()) for m in re.finditer(pattern, text, flags)]
    except re.error:
        return []


def _search_kmp(text: str, keyword: str, case_sensitive: bool, whole_word: bool):
    t = text if case_sensitive else text.lower()
    p = keyword if case_sensitive else keyword.lower()
    n, m = len(t), len(p)

    if m == 0 or n < m:
        return []

    lps = [0] * m
    length = 0
    i = 1
    while i < m:
        if p[i] == p[length]:
            length += 1
            lps[i] = length
            i += 1
        elif length != 0:
            length = lps[length - 1]
        else:
            lps[i] = 0
            i += 1

    matches = []
    i = 0
    j = 0
    while i < n:
        if p[j] == t[i]:
            i += 1
            j += 1

        if j == m:
            start, end = i - j, i
            if not whole_word or _is_whole_word_boundary(text, start, end):
                matches.append((start, end))
            j = lps[j - 1]
        elif i < n and p[j] != t[i]:
            if j != 0:
                j = lps[j - 1]
            else:
                i += 1

    return matches


def _search_boyer_moore(text: str, keyword: str, case_sensitive: bool, whole_word: bool):
    t = text if case_sensitive else text.lower()
    p = keyword if case_sensitive else keyword.lower()
    n, m = len(t), len(p)

    if m == 0 or n < m:
        return []

    bad_char = {p[i]: i for i in range(m)}

    matches = []
    s = 0
    while s <= n - m:
        j = m - 1
        while j >= 0 and p[j] == t[s + j]:
            j -= 1

        if j < 0:
            start, end = s, s + m
            if not whole_word or _is_whole_word_boundary(text, start, end):
                matches.append((start, end))
            s += (m - bad_char.get(t[s + m], -1)) if s + m < n else 1
        else:
            shift = max(1, j - bad_char.get(t[s + j], -1))
            s += shift

    return matches


def _levenshtein_distance(s1: str, s2: str) -> int:
    if len(s1) < len(s2):
        return _levenshtein_distance(s2, s1)
    if len(s2) == 0:
        return len(s1)

    previous_row = list(range(len(s2) + 1))
    for i, c1 in enumerate(s1):
        current_row = [i + 1]
        for j, c2 in enumerate(s2):
            insertions = previous_row[j + 1] + 1
            deletions = current_row[j] + 1
            substitutions = previous_row[j] + (c1 != c2)
            current_row.append(min(insertions, deletions, substitutions))
        previous_row = current_row

    return previous_row[-1]


def _search_levenshtein(text: str, keyword: str, case_sensitive: bool, whole_word: bool, threshold: float = 0.80):
    t = text if case_sensitive else text.lower()
    p = keyword if case_sensitive else keyword.lower()
    n, m = len(t), len(p)

    if m == 0 or n == 0:
        return []

    max_dist = max(1, int(m * (1.0 - threshold))) if m >= 4 else 0

    if max_dist == 0:
        return _search_regex_default(text, keyword, case_sensitive, whole_word)

    matches = []
    i = 0

    while i <= n - max(1, m - max_dist):
        window_end = min(n, i + m)
        window = t[i:window_end]

        if abs(len(window) - m) <= max_dist:
            dist = _levenshtein_distance(window, p)
            if dist <= max_dist:
                if not whole_word or _is_whole_word_boundary(text, i, window_end):
                    matches.append((i, window_end))
                    i += m
                    continue
        i += 1

    return matches


def _search_aho_corasick(text: str, keyword: str, case_sensitive: bool, whole_word: bool):
    raw_patterns = [k.strip() for k in keyword.split(",") if k.strip()]
    if not raw_patterns or not text:
        return []

    t = text if case_sensitive else text.lower()
    patterns = [p if case_sensitive else p.lower() for p in raw_patterns]

    trie = [{"next": {}, "fail": 0, "out": []}]
    for pat in patterns:
        node = 0
        for ch in pat:
            if ch not in trie[node]["next"]:
                trie[node]["next"][ch] = len(trie)
                trie.append({"next": {}, "fail": 0, "out": []})
            node = trie[node]["next"][ch]
        trie[node]["out"].append(pat)

    queue = deque()
    for ch, nxt in trie[0]["next"].items():
        trie[nxt]["fail"] = 0
        queue.append(nxt)

    while queue:
        curr = queue.popleft()
        for ch, nxt in trie[curr]["next"].items():
            f = trie[curr]["fail"]
            while f > 0 and ch not in trie[f]["next"]:
                f = trie[f]["fail"]
            trie[nxt]["fail"] = trie[f]["next"].get(ch, 0)
            trie[nxt]["out"].extend(trie[trie[nxt]["fail"]]["out"])
            queue.append(nxt)

    matches = []
    node = 0
    for i, ch in enumerate(t):
        while node > 0 and ch not in trie[node]["next"]:
            node = trie[node]["fail"]
        node = trie[node]["next"].get(ch, 0)

        for pat in trie[node]["out"]:
            end = i + 1
            start = end - len(pat)
            if not whole_word or _is_whole_word_boundary(text, start, end):
                matches.append((start, end))

    matches.sort(key=lambda x: x[0])
    return matches


# ============================================================
# Adaptive Algorithm Selector (Per File Group)
# ============================================================

def resolve_group_algorithm(selected_mode: str, group_name: str, keyword: str) -> str:
    """กำหนดอัลกอริทึมที่เหมาะสมที่สุดให้กับแต่ละกลุ่มประเภทไฟล์"""
    if selected_mode != "Auto (แนะนำ)":
        return selected_mode

    # 1. หากมีหลายคำคั่นด้วยเครื่องหมาย , -> Aho-Corasick ทุกกลุ่ม
    if "," in keyword and len([k for k in keyword.split(",") if k.strip()]) > 1:
        return "Aho-Corasick (Multi-Keyword)"

    # 2. กลุ่มรูปภาพ (OCR) -> Levenshtein (Fuzzy Match) รองรับตัวอักษรเพี้ยน
    if group_name == "Image":
        return "Levenshtein (Fuzzy Match)" if len(keyword.strip()) >= 4 else "String Matching (Default)"

    # 3. กลุ่ม Excel -> ข้อความในเซลล์สั้น ใช้ String Matching (C-Regex) เร็วสุด
    if group_name == "Excel":
        return "String Matching (Default)"

    # 4. กลุ่ม Word / PowerPoint / PDF -> หากคำยาว >= 10 ตัว ใช้ Boyer-Moore
    if len(keyword.strip()) >= 10:
        return "Boyer-Moore Algorithm"

    return "String Matching (Default)"


def execute_match(
    text: str,
    keyword: str,
    case_sensitive: bool,
    whole_word: bool,
    active_algo: str,
):
    if not keyword or not text:
        return []

    if active_algo == "Boyer-Moore Algorithm":
        return _search_boyer_moore(text, keyword, case_sensitive, whole_word)
    elif active_algo == "KMP Algorithm":
        return _search_kmp(text, keyword, case_sensitive, whole_word)
    elif active_algo == "Levenshtein (Fuzzy Match)":
        return _search_levenshtein(text, keyword, case_sensitive, whole_word)
    elif active_algo == "Aho-Corasick (Multi-Keyword)":
        return _search_aho_corasick(text, keyword, case_sensitive, whole_word)
    else:
        return _search_regex_default(text, keyword, case_sensitive, whole_word)


# ============================================================
# Step 1: File Collection & Grouping
# ============================================================

def collect_files_grouped(folder, extensions, include_subfolders):
    groups = {name: [] for name in GROUP_ORDER}
    total_count = 0

    def _add_if_valid(filepath, filename):
        nonlocal total_count
        if filename.startswith("~$"):
            return
        ext = Path(filename).suffix.lower()
        if ext in extensions:
            group_name = EXT_TO_GROUP.get(ext)
            if group_name:
                groups[group_name].append(filepath)
                total_count += 1

    if include_subfolders:
        for root, _dirs, files in os.walk(folder):
            for filename in files:
                _add_if_valid(os.path.join(root, filename), filename)
    else:
        try:
            for filename in os.listdir(folder):
                filepath = os.path.join(folder, filename)
                if os.path.isfile(filepath):
                    _add_if_valid(filepath, filename)
        except OSError:
            pass

    return groups, total_count


# ============================================================
# Step 3: Extraction & Matching per File Type
# ============================================================

def search_docx(filepath, keyword, options, active_algo):
    document = docx.Document(filepath)
    locations = []
    preview = ""

    for p_index, paragraph in enumerate(document.paragraphs, start=1):
        text = paragraph.text or ""
        matches = execute_match(
            text, keyword, options["case_sensitive"], options["whole_word"], active_algo
        )

        for local_index, (start, end) in enumerate(matches, start=1):
            label = f"ย่อหน้า {p_index}"
            if len(matches) > 1:
                label += f" จุดที่ {local_index}"

            locations.append({
                "kind": "word_paragraph",
                "label": label,
                "paragraph": p_index,
                "char_start": start,
                "char_end": end,
            })

            if not preview:
                preview = make_preview(text, start, end)

    for table_index, table in enumerate(document.tables, start=1):
        for row_index, row in enumerate(table.rows, start=1):
            for col_index, cell in enumerate(row.cells, start=1):
                text = cell.text or ""
                matches = execute_match(
                    text, keyword, options["case_sensitive"], options["whole_word"], active_algo
                )

                for local_index, (start, end) in enumerate(matches, start=1):
                    label = f"ตาราง {table_index} • R{row_index}C{col_index}"
                    if len(matches) > 1:
                        label += f" จุดที่ {local_index}"

                    locations.append({
                        "kind": "word_table",
                        "label": label,
                        "table": table_index,
                        "row": row_index,
                        "column": col_index,
                        "char_start": start,
                        "char_end": end,
                    })

                    if not preview:
                        preview = make_preview(text, start, end)

    return locations, preview


def search_xlsx(filepath, keyword, options, active_algo):
    workbook = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    locations = []
    preview = ""

    try:
        for sheet_name in workbook.sheetnames:
            worksheet = workbook[sheet_name]
            for row in worksheet.iter_rows():
                for cell in row:
                    if cell.value is None:
                        continue
                    text = str(cell.value)
                    matches = execute_match(
                        text, keyword, options["case_sensitive"], options["whole_word"], active_algo
                    )

                    for local_index, (start, end) in enumerate(matches, start=1):
                        label = f"{sheet_name}!{cell.coordinate}"
                        if len(matches) > 1:
                            label += f" จุดที่ {local_index}"

                        locations.append({
                            "kind": "excel_cell",
                            "label": label,
                            "sheet": sheet_name,
                            "cell": cell.coordinate,
                        })

                        if not preview:
                            preview = make_preview(text, start, end)
    finally:
        workbook.close()

    return locations, preview


def search_pptx(filepath, keyword, options, active_algo):
    presentation = Presentation(filepath)
    locations = []
    preview = ""

    for slide_index, slide in enumerate(presentation.slides, start=1):
        for shape_index, shape in enumerate(slide.shapes, start=1):
            texts = []
            if getattr(shape, "has_text_frame", False):
                texts.append(shape.text or "")
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        texts.append(cell.text or "")

            for text in texts:
                matches = execute_match(
                    text, keyword, options["case_sensitive"], options["whole_word"], active_algo
                )

                for local_index, (start, end) in enumerate(matches, start=1):
                    label = f"สไลด์ {slide_index}"
                    if len(matches) > 1:
                        label += f" จุดที่ {local_index}"

                    locations.append({
                        "kind": "powerpoint_slide",
                        "label": label,
                        "slide": slide_index,
                        "shape": shape_index,
                    })

                    if not preview:
                        preview = make_preview(text, start, end)

    return locations, preview


def search_pdf(filepath, keyword, options, active_algo, cancel_event, get_ocr_reader):
    pdf = pymupdf.open(filepath)
    locations = []
    preview = ""

    # หากเป็นโหมด Auto และ PDF หน้านี้ต้องอ่านด้วย OCR ให้ยกระดับเป็น Fuzzy Match
    ocr_algo = (
        "Levenshtein (Fuzzy Match)"
        if (options["algorithm"] == "Auto (แนะนำ)" and active_algo == "String Matching (Default)" and len(keyword.strip()) >= 4)
        else active_algo
    )

    try:
        for page_index in range(len(pdf)):
            if cancel_event.is_set():
                break

            page = pdf[page_index]
            text = page.get_text("text") or ""

            matches = execute_match(
                text, keyword, options["case_sensitive"], options["whole_word"], active_algo
            )

            for local_index, (start, end) in enumerate(matches, start=1):
                label = f"หน้า {page_index + 1}"
                if len(matches) > 1:
                    label += f" • จุดที่ {local_index}"

                locations.append({
                    "kind": "pdf_page",
                    "label": label,
                    "page": page_index + 1,
                })

                if not preview:
                    preview = make_preview(text, start, end)

            if (
                options["ocr_pdf"]
                and len(text.strip()) < 10
                and easyocr is not None
                and np is not None
            ):
                ocr_text = _ocr_pdf_page(page, get_ocr_reader)
                ocr_matches = execute_match(
                    ocr_text, keyword, options["case_sensitive"], options["whole_word"], ocr_algo
                )

                for local_index, (start, end) in enumerate(ocr_matches, start=1):
                    label = f"หน้า {page_index + 1} • OCR"
                    if len(ocr_matches) > 1:
                        label += f" • จุดที่ {local_index}"

                    locations.append({
                        "kind": "pdf_page",
                        "label": label,
                        "page": page_index + 1,
                    })

                    if not preview:
                        preview = make_preview(ocr_text, start, end)
    finally:
        pdf.close()

    return locations, preview


def _ocr_pdf_page(page, get_ocr_reader):
    reader = get_ocr_reader()
    if reader is None:
        return ""

    matrix = pymupdf.Matrix(1.2, 1.2)
    pix = page.get_pixmap(matrix=matrix, alpha=False)

    image = np.frombuffer(pix.samples, dtype=np.uint8).reshape(
        pix.height, pix.width, pix.n
    )

    results = reader.readtext(
        image,
        detail=0,
        paragraph=False,
        batch_size=4,
        workers=0,
        canvas_size=1280,
        mag_ratio=1.0,
    )

    return " ".join(str(item) for item in results)


def search_image(filepath, keyword, options, active_algo, get_ocr_reader):
    if not options["ocr_image"]:
        return [], ""
    reader = get_ocr_reader()
    if reader is None:
        return [], ""

    with Image.open(filepath) as img:
        img.thumbnail((1280, 1280))
        image_np = np.array(img.convert("RGB"))

    lines = reader.readtext(
        image_np, detail=0, paragraph=False, canvas_size=1280, mag_ratio=1.0
    )

    full_text = " ".join(str(item) for item in lines)

    matches = execute_match(
        full_text, keyword, options["case_sensitive"], options["whole_word"], active_algo
    )

    locations = []
    for local_index, (start, end) in enumerate(matches, start=1):
        label = "รูปภาพ"
        if len(matches) > 1:
            label += f" • จุดที่ {local_index}"

        locations.append({
            "kind": "image",
            "label": label,
        })

    preview = ""
    if matches:
        preview = make_preview(full_text, matches[0][0], matches[0][1])

    return locations, preview


# ============================================================
# OCR reader management
# ============================================================

def get_ocr_reader_factory(worker_signals):
    _reader = None
    _lock = threading.Lock()

    def get_reader():
        nonlocal _reader
        if easyocr is None or np is None:
            return None
        if _reader is not None:
            return _reader

        with _lock:
            if _reader is None:
                worker_signals.ocr_loading.emit()
                try:
                    _reader = easyocr.Reader(["th", "en"], gpu=True)
                except Exception:
                    _reader = easyocr.Reader(["th", "en"], gpu=False)

        return _reader

    return get_reader


# ============================================================
# Single file search dispatcher (Receives pre-resolved group_algo)
# ============================================================

def _base_result(filepath, count=0, locations=None, preview=""):
    filepath = os.path.abspath(filepath)
    parent = os.path.basename(os.path.dirname(filepath)) or os.path.dirname(filepath)

    try:
        size = os.path.getsize(filepath)
        mtime = os.path.getmtime(filepath)
    except OSError:
        size = 0
        mtime = 0

    return {
        "name": os.path.basename(filepath),
        "path": filepath,
        "ext": Path(filepath).suffix.lower(),
        "parent": parent,
        "count": count,
        "locations": locations or [],
        "preview": preview,
        "size": size,
        "mtime": mtime,
        "meta": f"{human_size(size)}  •  {modified_date(filepath)}",
    }


def search_single_file(filepath, group_name, group_algo, options, cancel_event, get_ocr_reader):
    keyword = options["keyword"]

    if not keyword:
        return _base_result(filepath, count=0)

    locations = []
    preview = ""

    if options["search_filename"]:
        filename = os.path.basename(filepath)
        # ชื่อไฟล์ใช้ String Matching หรือ Multi-Keyword เพื่อไม่ให้ชื่อไฟล์จับคู่เพี้ยน
        fn_algo = "Aho-Corasick (Multi-Keyword)" if group_algo == "Aho-Corasick (Multi-Keyword)" else "String Matching (Default)"
        matches = execute_match(
            filename, keyword, options["case_sensitive"], options["whole_word"], fn_algo
        )

        for index, (start, end) in enumerate(matches, start=1):
            locations.append({
                "kind": "filename",
                "label": "ชื่อไฟล์" if len(matches) == 1 else f"ชื่อไฟล์ จุดที่ {index}",
                "start": start,
                "end": end,
            })
            if not preview:
                preview = make_preview(filename, start, end)

    if group_name == "PDF":
        locs, text_preview = search_pdf(
            filepath, keyword, options, group_algo, cancel_event, get_ocr_reader
        )
    elif group_name == "Word":
        locs, text_preview = search_docx(filepath, keyword, options, group_algo)
    elif group_name == "PowerPoint":
        locs, text_preview = search_pptx(filepath, keyword, options, group_algo)
    elif group_name == "Excel":
        locs, text_preview = search_xlsx(filepath, keyword, options, group_algo)
    elif group_name == "Image":
        locs, text_preview = search_image(filepath, keyword, options, group_algo, get_ocr_reader)
    else:
        locs, text_preview = [], ""

    locations.extend(locs)

    if not preview and text_preview:
        preview = text_preview

    if not locations:
        return None

    result = _base_result(
        filepath,
        count=len(locations),
        locations=locations,
        preview=preview,
    )
    result["used_algo"] = group_algo
    return result


# ============================================================
# Background search worker (Group-by-Type Pipeline)
# ============================================================

def search_worker(folder, options, cancel_event, worker_signals):
    started = time.perf_counter()
    errors = 0

    get_ocr_reader = get_ocr_reader_factory(worker_signals)

    try:
        # ขั้นตอนที่ 1: รวบรวมและจัดกลุ่มไฟล์ตามประเภท (Excel, Word, PowerPoint, PDF, Image)
        grouped_files, total = collect_files_grouped(
            folder, options["extensions"], options["subfolders"]
        )
        worker_signals.prepared.emit(total)

        if total == 0:
            worker_signals.done.emit([], time.perf_counter() - started, 0, False)
            return

        results = []
        processed_count = 0
        selected_mode = options.get("algorithm", "Auto (แนะนำ)")
        keyword = options["keyword"]

        # ขั้นตอนที่ 2 & 3: วนลูปทีละกลุ่มไฟล์ และกำหนด Algorithm ประจำกลุ่ม
        for group_name in GROUP_ORDER:
            files_in_group = grouped_files[group_name]
            if not files_in_group:
                continue

            group_algo = resolve_group_algorithm(selected_mode, group_name, keyword)
            print(
                f"[Group Batch] กลุ่ม: {group_name} ({len(files_in_group)} ไฟล์) | โหมด: {selected_mode} -> ใช้งาน: {group_algo}",
                flush=True,
            )

            for filepath in files_in_group:
                if cancel_event.is_set():
                    worker_signals.done.emit(
                        results, time.perf_counter() - started, errors, True
                    )
                    return

                processed_count += 1
                worker_signals.progress.emit(
                    processed_count, total, f"[{group_name}] {os.path.basename(filepath)}"
                )

                try:
                    result = search_single_file(
                        filepath,
                        group_name,
                        group_algo,
                        options,
                        cancel_event,
                        get_ocr_reader,
                    )
                    if result is not None:
                        results.append(result)
                except Exception as exc:
                    errors += 1
                    print(f"[Search Error] {filepath}: {exc}", flush=True)

        worker_signals.done.emit(results, time.perf_counter() - started, errors, False)

    except Exception as exc:
        worker_signals.fatal.emit(str(exc))