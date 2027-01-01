import base64
import gc
import hashlib
import inspect
import io
import json
import math
import os
import random
import re
import textwrap
import unicodedata
import difflib
import shutil
import sys
import tempfile
import threading
import time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed

import numpy as np
from digit_store import DIGITS, match_digits
import pandas as pd
import pdfplumber
import pypdfium2 as pdfium
import streamlit as st
import streamlit.components.v1 as st_components
from openpyxl.comments import Comment
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont, ImageOps

# OCR là tùy chọn: thiếu pytesseract thì app vẫn chạy, chỉ không đọc được trang ảnh scan "trắng chữ"
try:
    import pytesseract

    OCR_LIBS = True
except ImportError:
    OCR_LIBS = False

os.environ.setdefault("OMP_THREAD_LIMIT", "1")  # chạy song song nhiều trang thì mỗi Tesseract dùng 1 luồng

st.set_page_config(page_title="Công cụ PDF", page_icon="🧰", layout="wide")

MODE_LAYOUT = "Giữ nguyên bố cục trang PDF (giống bản in)"
MODE_TABLE = "Chỉ lấy dữ liệu bảng (để lọc, tính toán)"
MODE_FIN = "Báo cáo tài chính"  # tự nhận ra, không phải lựa chọn trên màn hình
FIN_SHEET = "Báo cáo tài chính"
NUM_VN = "Việt Nam (1.234.567,89)"
NUM_EN = "Quốc tế (1,234,567.89)"
NUM_TEXT = "Giữ nguyên dạng chữ"

NORM_CHROME = "Chuẩn hóa cấu trúc (giống Chrome → In → Lưu PDF)"
NORM_RASTER = "In phẳng thành ảnh 300 DPI rồi OCR lại (khi lỗi font / scan xấu)"
NORM_OFF = "Không (đọc trực tiếp file gốc)"

KIND_VECTOR = "vector"  # PDF xuất từ phần mềm
KIND_SCAN_TEXT = "scan_text"  # ảnh scan đã có sẵn lớp chữ (máy scan tự OCR)
KIND_SCAN = "scan"  # ảnh scan không có chữ -> phải OCR

CPUS = os.cpu_count() or 2
# Máy cá nhân: dùng hết nhân CPU. Máy chủ Linux (Streamlit Cloud): giới hạn để an toàn RAM. Có thể tự đặt PDF_TOOL_WORKERS.
_LOCAL = sys.platform in ("darwin", "win32")
try:
    OCR_PROCS = max(1, int(os.environ["PDF_TOOL_WORKERS"]))
except (KeyError, ValueError):
    OCR_PROCS = max(2, min(8, CPUS)) if _LOCAL else max(2, min(4, CPUS))
WORKERS = min(4, OCR_PROCS) if _LOCAL else min(2, OCR_PROCS)  # số trang xử lý cùng lúc


def _env_int(name, default):
    try:
        return max(1, int(os.environ[name]))
    except (KeyError, ValueError):
        return default


PAGE_SLOTS_N = _env_int("PDF_TOOL_PAGES", WORKERS)  # tổng số trang phân tích cùng lúc của MỌI người dùng
MAX_UPLOAD_MB = _env_int("PDF_TOOL_MAX_MB", 200 if _LOCAL else 50)
NEW_ST = "max_upload_size" in inspect.signature(st.file_uploader).parameters  # Streamlit cũ trên máy cá nhân: bỏ qua
UPLOAD_LIMIT = {"max_upload_size": MAX_UPLOAD_MB} if NEW_ST and not _LOCAL else {}


@st.cache_resource(show_spinner=False)
def shared_limits(pages, ocr):
    """Streamlit chạy lại cả file này cho từng người, từng lần bấm. Khoá và hàng đợi phải nằm ở đây
    thì mọi người dùng mới thật sự dùng chung một bộ."""
    if sys.platform == "linux":
        try:
            import ctypes

            ctypes.CDLL("libc.so.6").mallopt(-8, 2)  # M_ARENA_MAX: bớt vùng nhớ thừa khi có nhiều luồng
        except (OSError, AttributeError):
            pass
    return threading.Lock(), threading.Lock(), threading.BoundedSemaphore(pages), ThreadPoolExecutor(max_workers=ocr)


# RENDER_LOCK: thư viện vẽ trang PDF không chạy song song được. HEAVY_LOCK: mỗi lúc chỉ chuẩn hoá một file.
# OCR_POOL: mọi lượt gọi Tesseract dùng chung, không vượt số nhân CPU.
RENDER_LOCK, HEAVY_LOCK, PAGE_SLOTS, OCR_POOL = shared_limits(PAGE_SLOTS_N, OCR_PROCS)


def free_memory():
    """Trả RAM đã dùng xong về cho máy chủ (Linux giữ lại nếu không yêu cầu)."""
    if PYMUPDF and not _LOCAL:
        pymupdf.TOOLS.store_shrink(100)  # ảnh trang đã giải nén mà MuPDF giữ lại, có thể tới 256 MB
    if sys.platform == "linux":
        try:
            import ctypes

            ctypes.CDLL("libc.so.6").malloc_trim(0)
        except (OSError, AttributeError):
            pass


def lazy_download(make):
    """Chỉ tạo dữ liệu khi người dùng bấm tải, để không giữ thêm một bản sao của file trong RAM."""
    return make if NEW_ST else make()


class UndoFile:
    """Một bước hoàn tác, để trên ổ đĩa thay vì RAM. File tạm tự xoá khi không còn dùng."""

    def __init__(self, data):
        self._f = tempfile.TemporaryFile()
        self._f.write(data)

    def read(self):
        self._f.seek(0)
        return self._f.read()

ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


# ============================================================================
# Tiện ích chung
# ============================================================================
def sanitize_excel_text(value):
    if value is None:
        return ""
    return ILLEGAL_XML_RE.sub("", str(value))


def clean_cell(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", sanitize_excel_text(value)).strip()


def set_safe_cell(cell, value):
    """Lọc ký tự cấm XML và ngăn chuỗi bắt đầu bằng '=' bị Excel coi là công thức lỗi."""
    if isinstance(value, CellRichText):
        cleaned = CellRichText()
        for item in value:
            if isinstance(item, TextBlock):
                cleaned.append(TextBlock(item.font, sanitize_excel_text(item.text)))
            else:
                cleaned.append(sanitize_excel_text(item))
        cell.value = cleaned
        return
    if isinstance(value, str):
        cell.value = sanitize_excel_text(value)
        if cell.data_type == "f":
            cell.data_type = "s"
    else:
        cell.value = value


VN_NUMBER = re.compile(r"^-?\d{1,3}(\.\d{3})+(,\d+)?$|^-?\d+,\d+$|^-?\d+$")
EN_NUMBER = re.compile(r"^-?\d{1,3}(,\d{3})+(\.\d+)?$|^-?\d+\.\d+$|^-?\d+$")


# Số chỉ có thể hiểu theo một kiểu: 0.56, 14.86, 1,234.5 chắc chắn là dấu chấm thập phân; 1.250 thì chưa biết được.
def _only_style(dec, sep):
    return re.compile(rf"^-?(?:0{dec}\d+|\d+{dec}(?:\d{{1,2}}|\d{{4,}})|\d{{4,}}{dec}\d+|\d{{1,3}}(?:{sep}\d{{3}})+{dec}\d+|\d{{1,3}}(?:{sep}\d{{3}}){{2,}})$")


ONLY_STYLE = {NUM_VN: _only_style(",", r"\."), NUM_EN: _only_style(r"\.", ",")}
OTHER_STYLE = {NUM_VN: NUM_EN, NUM_EN: NUM_VN}
EITHER_STYLE = {NUM_VN: re.compile(r"^-?[1-9]\d{0,2}\.\d{3}$"), NUM_EN: re.compile(r"^-?[1-9]\d{0,2},\d{3}$")}
CODE_HEADER = re.compile(r"^(s[ốô]?\s*)?(stt|tt|mục|mã|hiệu|ký hiệu|kí hiệu|no\b|ngày)", re.I)


class ColumnStyle(str):
    """Kiểu số đã chọn cho cả một cột. mixed: mẫu số trong cột có thể hiểu hai cách, cần tô vàng để dò lại."""
    loose = True
    mixed = None


def column_style(texts, number_style, header="", first=False):
    """Người dùng chọn kiểu Việt Nam nhưng tài liệu viết 0.56 (hoặc ngược lại): nhìn cả cột để chọn đúng dấu thập phân.
    Cột STT, mục, mã giữ nguyên cách hiểu cũ để 1.1, 1.2 không biến thành số."""
    if number_style not in OTHER_STYLE or first or CODE_HEADER.match(clean_cell(header)):
        return number_style
    other = OTHER_STYLE[number_style]
    texts = [t.replace(" ", "") for t in texts if isinstance(t, str)]
    n_other = sum(bool(ONLY_STYLE[other].match(t)) for t in texts)
    n_own = sum(bool(ONLY_STYLE[number_style].match(t)) for t in texts)
    n_either = sum(bool(EITHER_STYLE[number_style].match(t)) for t in texts)
    style = ColumnStyle(other if n_other > n_own and n_other > n_either else number_style)
    if n_other and n_either:
        style.mixed = EITHER_STYLE[number_style]
    return style


def ambiguous_number(text, style):
    mixed = getattr(style, "mixed", None)
    return bool(mixed and isinstance(text, str) and mixed.match(text.replace(" ", "")))


def parse_number(text, number_style):
    num, fmt = _parse_number(text, number_style)
    if num is None and getattr(number_style, "loose", False):
        other = OTHER_STYLE[str(number_style)]
        if ONLY_STYLE[other].match(text.replace(" ", "")):
            return _parse_number(text, other)
    return num, fmt


def _parse_number(text, number_style):
    """Trả về (số, định dạng Excel) hoặc (None, None) nếu không phải số."""
    if number_style == NUM_TEXT or not isinstance(text, str):
        return None, None
    s = text.replace(" ", "")
    if not s or len(s) > 20:
        return None, None
    if s.startswith("(") and s.endswith(")"):
        if re.fullmatch(r"\(\d{1,2}\)", s):
            return None, None  # số thứ tự cột kiểu (1), (2)... -> giữ dạng chữ, không phải số âm
        s = "-" + s[1:-1]
    body = s.lstrip("-")
    if len(body) > 1 and body[0] == "0" and body[1].isdigit():
        return None, None  # mã số kiểu 0900232331 -> giữ dạng chữ
    if len(body.replace(".", "").replace(",", "")) >= 10 and not re.search(r"[.,]\d{3}", body):
        return None, None  # số tài khoản, MST... -> giữ dạng chữ
    if number_style == NUM_VN and re.match(r"^-?\d{1,3}(\.\d{3})+\.\d{1,2}$", s):
        s = s[: s.rfind(".")] + "," + s[s.rfind(".") + 1:]  # OCR đọc nhầm dấu phẩy thập phân thành dấu chấm
    if number_style == NUM_EN and re.match(r"^-?\d{1,3}(,\d{3})+,\d{1,2}$", s):
        s = s[: s.rfind(",")] + "." + s[s.rfind(",") + 1:]
    if number_style == NUM_VN and VN_NUMBER.match(s):
        dec = s.split(",")[1] if "," in s else ""
        value = float(s.replace(".", "").replace(",", "."))
    elif number_style == NUM_EN and EN_NUMBER.match(s):
        dec = s.split(".")[1] if "." in s else ""
        value = float(s.replace(",", ""))
    else:
        return None, None
    fmt = "#,##0" + ("." + "0" * len(dec) if dec else "")
    return (int(value) if not dec else value), fmt


# Máy scan hay nhận nhầm chữ Latin thành chữ Kirin trông giống hệt (с, о, а...) -> đổi lại
HOMOGLYPHS = str.maketrans("асеорхуіјАВСЕНКМОРТХ", "aceopxyijABCEHKMOPTX")


def is_white(color):
    if color is None:
        return False
    if isinstance(color, (int, float)):
        color = (color,)
    try:
        vals = [float(c) for c in color]
    except (TypeError, ValueError):
        return False
    if len(vals) == 4:  # CMYK
        return all(v <= 0.05 for v in vals)
    return bool(vals) and all(v >= 0.95 for v in vals)


def visible_edges(page):
    """Chỉ lấy đường kẻ NHÌN THẤY được (bỏ khung nền trắng, viền ẩn và các chấm/ô siêu nhỏ như mã QR < 3pt)."""
    edges = []
    for e in page.edges:
        if max(e.get("width", 0), e.get("height", 0)) < 3:
            continue
        kind = e.get("object_type")
        if kind == "line":
            if not is_white(e.get("stroking_color")):
                edges.append(e)
        elif kind == "rect_edge":
            stroked = e.get("stroke") and not is_white(e.get("stroking_color"))
            filled = e.get("fill") and not is_white(e.get("non_stroking_color"))
            if stroked or filled:
                edges.append(e)
    return edges


def find_tables(page, use_text_strategy=False, edges=None):
    if use_text_strategy and edges is None:
        return page.find_tables({"vertical_strategy": "text", "horizontal_strategy": "text"})
    if edges is None:
        edges = visible_edges(page)
    v = [e for e in edges if e["orientation"] == "v"]
    h = [e for e in edges if e["orientation"] == "h"]
    if len(v) < 2 or len(h) < 2:
        return []
    return page.find_tables(
        {
            "vertical_strategy": "explicit",
            "horizontal_strategy": "explicit",
            "explicit_vertical_lines": v,
            "explicit_horizontal_lines": h,
            "snap_tolerance": 3,
            "intersection_tolerance": 3,
        }
    )


def font_style(fontname):
    f = (fontname or "").split("+")[-1].lower()
    bold = any(k in f for k in ("bold", "black", "heavy", "semibold", ",bd"))
    italic = any(k in f for k in ("italic", "oblique", ",it"))
    for key, name in (
        ("times", "Times New Roman"), ("arial", "Arial"), ("helvetica", "Arial"), ("calibri", "Calibri"),
        ("tahoma", "Tahoma"), ("verdana", "Verdana"), ("cambria", "Cambria"), ("courier", "Courier New"),
    ):
        if key in f:
            return name, bold, italic
    return "Times New Roman", bold, italic


def parse_page_range(text, total):
    if not text.strip():
        return list(range(1, total + 1))
    pages = set()
    for part in text.replace(" ", "").split(","):
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            pages.update(range(int(a), int(b) + 1))
        else:
            pages.add(int(part))
    return sorted(p for p in pages if 1 <= p <= total)


def page_kind(page):
    """Phân loại trang: PDF thường / ảnh scan có sẵn lớp chữ / ảnh scan không chữ."""
    area = page.width * page.height
    img_area = sum(
        max(0, min(im["x1"], page.width) - max(im["x0"], 0)) * max(0, min(im["bottom"], page.height) - max(im["top"], 0))
        for im in page.images
    )
    big_image = img_area / area > 0.6
    n_chars = len(page.chars)
    if big_image and n_chars < 10:
        return KIND_SCAN
    if big_image and not visible_edges(page):
        return KIND_SCAN_TEXT
    if n_chars < 10 and page.images:
        return KIND_SCAN
    return KIND_VECTOR


# ============================================================================
# Gom chữ thành dòng
# ============================================================================
def group_lines(words):
    """Gom chữ thành dòng theo tâm dọc (chịu được cỡ chữ lệch, chữ có dấu cao thấp khác nhau),
    rồi tách dòng thành các đoạn rời nhau theo khoảng trống."""
    lines = []
    for w in sorted(words, key=lambda w: (w["top"] + w["bottom"]) / 2):
        mid, h = (w["top"] + w["bottom"]) / 2, max(w["bottom"] - w["top"], 1.0)
        for line in reversed(lines[-4:]):
            tol = 0.9 * line["h"] if w.get("tiny") else 0.45 * max(line["h"], h)
            if abs(mid - line["mid"]) <= tol:
                line["words"].append(w)
                n = len(line["words"])
                line["mid"] += (mid - line["mid"]) / n
                line["h"] += (h - line["h"]) / n
                break
        else:
            lines.append({"mid": mid, "h": h, "words": [w]})
    result = []
    for line in lines:
        ws = sorted(line["words"], key=lambda w: w["x0"])
        hs = sorted(w["bottom"] - w["top"] for w in ws)
        gap_limit = max(hs[len(hs) // 2] * 1.2, 4.0)
        segments, cur = [], [ws[0]]
        for prev, w in zip(ws, ws[1:]):
            if w["x0"] - prev["x1"] > gap_limit:
                segments.append(cur)
                cur = [w]
            else:
                cur.append(w)
        segments.append(cur)
        result.append({
            "top": min(w["top"] for w in ws),
            "bottom": max(w["bottom"] for w in ws),
            "segments": segments,
        })
    return sorted(result, key=lambda l: l["top"])


def words_inside(words, bbox, pad=1.0):
    x0, top, x1, bottom = bbox
    return [
        w for w in words
        if x0 - pad <= (w["x0"] + w["x1"]) / 2 <= x1 + pad and top - pad <= (w["top"] + w["bottom"]) / 2 <= bottom + pad
    ]


def text_of(words):
    return sanitize_excel_text(
        " ".join(" ".join(w["text"] for seg in l["segments"] for w in seg) for l in group_lines(words))
    )


# ============================================================================
# Xử lý ảnh trang scan: xoay thẳng, tìm đường kẻ bảng
# ============================================================================
def render_rgb(pdf_bytes, page_index, dpi):
    with RENDER_LOCK:
        doc = pdfium.PdfDocument(pdf_bytes)
        try:
            pil = doc[page_index].render(scale=dpi / 72).to_pil().convert("RGB")
        finally:
            doc.close()
    return pil


def drop_colored_words(words, rgb, sx, sy):
    """Bỏ chữ nằm trên mực màu (con dấu đỏ, chữ ký xanh): máy scan/OCR hay đọc chúng thành chữ rác."""
    keep = []
    for w in words:
        x0, y0 = max(int(w["x0"] / sx), 0), max(int(w["top"] / sy), 0)
        x1, y1 = int(w["x1"] / sx) + 1, int(w["bottom"] / sy) + 1
        area = rgb[y0:y1, x0:x1].astype(np.int16)  # chỉ xét vùng của từng chữ, không tính cả trang
        colorful = (area.max(axis=2) - area.min(axis=2)) > 60 if area.size else np.zeros((0, 0), bool)
        if not colorful.any():
            keep.append(w)
            continue
        ink_px = (area.mean(axis=2) < 170) | colorful
        n = int(ink_px.sum())
        if n and colorful[ink_px].mean() > 0.4:
            continue
        keep.append(w)
    return keep


def clean_image(gray):
    """Làm sạch ảnh scan: nền giấy ngả xám/vàng -> trắng, chữ mờ -> đậm rõ hơn."""
    lo, hi = np.percentile(gray, 1), np.percentile(gray, 60)  # phần lớn trang là nền giấy
    if hi - lo < 30:
        return gray
    out = (gray.astype(np.float32) - lo) * (255.0 / (hi - lo))
    return np.clip(out, 0, 255).astype(np.uint8)


def estimate_skew(pil):
    """Ước lượng góc nghiêng (-5..5 độ) của trang scan."""
    small = pil.copy()
    small.thumbnail((900, 900))
    arr = np.array(small) < 160
    if arr.mean() < 0.002:
        return 0.0
    img = Image.fromarray((arr * 255).astype(np.uint8))

    def score(angle):
        rows = np.array(img.rotate(angle, resample=Image.BILINEAR, fillcolor=0)).sum(axis=1).astype(float)
        return float(np.var(rows))

    best = max(np.arange(-5, 5.01, 0.5), key=score)
    best = max(np.arange(best - 0.5, best + 0.51, 0.1), key=score)
    return float(best) if abs(best) >= 0.1 else 0.0


def rotate_point(x, y, cx, cy, angle):
    """Cùng phép xoay với PIL.Image.rotate(angle) (trục y hướng xuống)."""
    t = math.radians(angle)
    return cx + (x - cx) * math.cos(t) + (y - cy) * math.sin(t), cy - (x - cx) * math.sin(t) + (y - cy) * math.cos(t)


def _otsu_threshold(gray):
    if gray.size == 0 or int(gray.max()) - int(gray.min()) < 5:
        return 128
    hist = np.bincount(gray.ravel(), minlength=256).astype(float)
    total = hist.sum()
    cum, cum_mean = np.cumsum(hist), np.cumsum(hist * np.arange(256))
    w0, w1 = cum, total - cum
    with np.errstate(divide="ignore", invalid="ignore"):
        between = (cum_mean[-1] * w0 / total - cum_mean) ** 2 / (w0 * w1)
    if np.all(np.isnan(between)):
        return 128
    return int(min(np.nanargmax(between), 200))


def _dilate(mask, r=1):
    out = mask.copy()
    for dy in range(-r, r + 1):
        for dx in range(-r, r + 1):
            out |= np.roll(np.roll(mask, dy, axis=0), dx, axis=1)
    return out


def _erode(mask):
    out = mask.copy()
    padded = np.pad(mask, 1, constant_values=False)
    h, w = mask.shape
    for dy in (0, 1, 2):
        for dx in (0, 1, 2):
            out &= padded[dy:dy + h, dx:dx + w]
    return out


def _long_runs(binary, min_len):
    """Các đoạn mực liên tục theo hàng ngang dài >= min_len (chính là đường kẻ)."""
    bridged = binary | (np.roll(binary, 1, axis=1) & np.roll(binary, -1, axis=1))
    h, w = bridged.shape
    padded = np.zeros((h, w + 2), np.int8)
    padded[:, 1:-1] = bridged
    d = np.diff(padded, axis=1)
    rows, starts = np.nonzero(d == 1)
    _, ends = np.nonzero(d == -1)
    keep = (ends - starts) >= min_len
    mask = np.zeros_like(binary)
    runs = list(zip(rows[keep].tolist(), starts[keep].tolist(), ends[keep].tolist()))
    for r, a, b in runs:
        mask[r, a:b] = True
    segs = []
    for r, a, b in sorted(runs):
        for sg in reversed(segs[-30:]):
            if r - sg[1] <= 2 and min(b, sg[3]) - max(a, sg[2]) > 0.5 * min(b - a, sg[3] - sg[2]):
                sg[1], sg[2], sg[3] = r, min(a, sg[2]), max(b, sg[3])
                break
        else:
            segs.append([r, r, a, b])
    return mask, segs


# ---- Ảnh CHỤP bằng điện thoại: ánh sáng không đều, giấy bị phối cảnh (hình thang) chứ không chỉ nghiêng ----
def flatten_lighting(gray):
    """Chia ảnh cho độ sáng nền giấy tại chỗ -> nền trắng đều dù ảnh chụp thiếu sáng, có bóng."""
    size = (max(1, gray.shape[1] // 8), max(1, gray.shape[0] // 8))
    small = np.array(Image.fromarray(gray).resize(size, Image.BOX))
    # lề trắng tinh bao quanh ảnh chụp không phải nền giấy: bỏ qua, nếu không mép ảnh sẽ bị tối đen
    inside = np.array(Image.fromarray(((small < 250) * 255).astype(np.uint8)).filter(ImageFilter.MinFilter(5))) > 0
    bg = Image.fromarray(np.where(inside, small, 0).astype(np.uint8)).filter(ImageFilter.MaxFilter(9))
    known = Image.fromarray(((np.array(bg) > 0) * 255).astype(np.uint8))
    blur = ImageFilter.GaussianBlur(6)
    weight = np.array(known.filter(blur), np.float32) / 255.0
    bg = np.where(weight > 0.02, np.array(bg.filter(blur), np.float32) / np.maximum(weight, 0.02), 255.0)
    bg = np.array(Image.fromarray(bg.astype(np.float32)).resize((gray.shape[1], gray.shape[0]), Image.BILINEAR), np.float32)
    return np.clip(gray.astype(np.float32) * 255.0 / np.maximum(bg, 20), 0, 255).astype(np.uint8)


def whiten_tinted_paper(rgb_pil):
    """Giấy màu (hoá đơn nền hồng, vàng, xanh...): đưa nền về trắng và làm mờ hoa văn chìm cùng tông màu.
    Trả về (ảnh xám, ảnh màu đã khử màu nền) hoặc None nếu giấy vốn trắng/xám."""
    small = np.asarray(rgb_pil.resize((max(1, rgb_pil.width // 8), max(1, rgb_pil.height // 8)), Image.BOX), np.float32).reshape(-1, 3)
    paper = np.median(small, axis=0)
    if paper.max() - paper.min() < 25 or paper.max() < 150:
        return None
    # nền phải thật sự là một màu phủ phần lớn trang, không phải ảnh minh hoạ
    if (np.abs(small - paper).max(axis=1) < 30).mean() < 0.45:
        return None
    k = int(paper.argmax())  # kênh sáng nhất của nền: hoa văn cùng tông gần như biến mất, mực đen vẫn đen
    gray = np.asarray(rgb_pil.getchannel(k), np.float32) * (255.0 / paper[k])
    # Hoa văn đậm (nhiều điểm xám vừa): kéo tương phản mạnh. Nền gần sạch: kéo nhẹ, nếu không chữ in nhạt sẽ đứt nét.
    soft = np.asarray(Image.fromarray(np.clip(gray, 0, 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(0.8)))[::2, ::2]
    pattern = float(((soft > 110) & (soft < 200)).mean())
    top = float(np.interp(pattern, (0.04, 0.065), (240.0, 190.0)))
    gray = np.clip((gray - 20) * (255.0 / (top - 20)), 0, 255).astype(np.uint8)
    luts = [np.clip(np.arange(256) * 255.0 / max(p, 1), 0, 255).astype(np.uint8).tolist() for p in paper]
    return Image.fromarray(gray), rgb_pil.point(luts[0] + luts[1] + luts[2]), pattern


def drop_pale_marks(gray, core=95):
    """Giấy màu: chỉ giữ mảng mực có lõi đậm hơn core (chữ in); mảnh hoa văn chìm, hạt nhiễu nhạt -> trắng."""
    out = np.full_like(gray, 255)
    for x0, y0, x1, y1, n, runs in components(gray < 215):
        if n < 8 or min(int(gray[r, a:b].min()) for r, a, b in runs) > core:
            continue
        for r, a, b in runs:
            out[r, a:b] = gray[r, a:b]
    return out


def uneven_lighting(gray):
    """Ảnh chụp: nền giấy tối hoặc chỗ sáng chỗ tối. Bản scan phẳng có nền gần như một màu."""
    small = np.array(Image.fromarray(gray).resize((60, 80), Image.BOX).filter(ImageFilter.MaxFilter(3)), np.float32)
    lo, mid, hi = np.percentile(small, (10, 50, 90))
    return bool(hi - lo > 40 or mid < 170)


def remove_streaks(gray):
    """Xoá vệt mảnh do bụi trên kính máy scan: nằm ngang/dọc thẳng tắp và chạy suốt từ mép này sang mép kia trang
    (đường kẻ bảng thì không chạm mép giấy)."""
    out = gray.copy()
    for img in (out, out.T):
        ink = img < 160
        h, w = ink.shape
        thick = max(2, round(h / 3509 * 4))
        # điểm mực thuộc nét mảnh theo chiều đứng: phía trên và dưới cách `thick` điểm đều trắng
        up, down = np.zeros_like(ink), np.zeros_like(ink)
        up[thick:], down[:-thick] = ink[:-thick], ink[thick:]
        thin = ink & ~up & ~down
        step = max(w // 60, 1)
        n = w // step
        bins = thin[:, :n * step].reshape(h, n, step).any(axis=2)
        near = bins.copy()
        near[1:] |= bins[:-1]
        near[:-1] |= bins[1:]
        rows = np.nonzero((near.mean(axis=1) > 0.6) & near[:, :3].any(axis=1) & near[:, -4:].any(axis=1))[0]
        for r in rows:
            a, b = max(0, r - 1), min(h, r + 2)
            img[a:b][thin[a:b]] = 255
    return out


def line_ink(gray, broken=False, faint=60):
    """(mực để dò đường ngang, mực để dò đường dọc). broken: đường kẻ in chấm/mờ trên giấy màu -> nối liền theo hướng kẻ."""
    limit = _otsu_threshold(gray)
    if not broken:
        ink = gray < limit
        return ink, ink
    dark = 255.0 - gray.astype(np.float32)
    out = []
    for arr in (dark, dark.T):
        r = 12
        total = np.cumsum(np.pad(arr, ((0, 0), (r + 1, r))), axis=1)
        mean = (total[:, 2 * r + 1:] - total[:, :-2 * r - 1]) / (2 * r + 1)
        # nét kẻ mảnh: đậm hơn hẳn dải ngay trên hoặc dưới nó (chữ và hoa văn thì cả vùng đều đậm)
        up, down = np.zeros_like(mean), np.zeros_like(mean)
        up[8:], down[:-8] = mean[:-8], mean[8:]
        out.append((mean > faint) & (mean > 2 * np.maximum(up, down)))
    return out[0], np.ascontiguousarray(out[1].T)


def trace_lines(binary, min_run, min_len):
    """Dò đường kẻ gần ngang, kể cả khi nghiêng vài độ hoặc hơi cong (nối các đoạn bậc thang liền nhau).
    Trả về [(x đầu, x cuối, y giữa, độ dốc, các đoạn mực)] theo pixel, x/y giữa tính trên đường thẳng khớp nhất."""
    bridged = binary | (np.roll(binary, 1, axis=1) & np.roll(binary, -1, axis=1))
    h, w = bridged.shape
    padded = np.zeros((h, w + 2), np.int8)
    padded[:, 1:-1] = bridged
    d = np.diff(padded, axis=1)
    rows, starts = np.nonzero(d == 1)
    ends = np.nonzero(d == -1)[1]
    keep = ends - starts >= min_run
    runs = list(zip(rows[keep].tolist(), starts[keep].tolist(), ends[keep].tolist()))
    parent = list(range(len(runs)))

    def root(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    first = 0
    for i, (r, a, b) in enumerate(runs):
        while runs[first][0] < r - 2:
            first += 1
        for j in range(first, i):
            if runs[j][1] <= b + 8 and a <= runs[j][2] + 8:
                parent[root(i)] = root(j)
    groups = {}
    for i, run in enumerate(runs):
        groups.setdefault(root(i), []).append(run)
    out = []
    for g in groups.values():
        arr = np.array(g, float)
        x0, x1 = arr[:, 1].min(), arr[:, 2].max()
        if x1 - x0 < min_len:
            continue
        xm, wt = (arr[:, 1] + arr[:, 2]) / 2, arr[:, 2] - arr[:, 1]
        mx, my = np.average(xm, weights=wt), np.average(arr[:, 0], weights=wt)
        var = np.average((xm - mx) ** 2, weights=wt)
        slope = float(np.average((xm - mx) * (arr[:, 0] - my), weights=wt) / var) if var > (0.05 * (x1 - x0)) ** 2 else 0.0
        if abs(slope) > 0.15 or np.abs(arr[:, 0] - my - slope * (xm - mx)).max() > 12:
            continue
        out.append((x0, x1, my + slope * ((x0 + x1) / 2 - mx), slope, g))
    return out


def _vanishing(lines, cx, cy, size):
    """Từ các đường (đáng lẽ song song) -> (s, w): hướng tại (x, y) là s - w*y + ..., bình phương tối thiểu có loại nhiễu."""
    m = np.array([l[3] for l in lines])
    mx = np.array([(l[0] + l[1]) / 2 for l in lines]) - cx
    my = np.array([l[2] for l in lines]) - cy
    wt = np.array([l[1] - l[0] for l in lines])
    a = np.stack([np.ones_like(m), (m * mx - my) / size], axis=1)
    sol = np.array([np.median(m), 0.0])
    for limit in (0.03, 0.012, 0.008):
        ok = np.abs(a @ sol - m) <= limit
        if ok.sum() < 2:
            break
        k = wt[ok] / wt[ok].sum()
        ata = (a[ok] * k[:, None]).T @ a[ok] + np.diag([0.0, 1e-3])
        sol = np.linalg.solve(ata, (a[ok] * k[:, None]).T @ m[ok])
    return float(sol[0]), float(sol[1]) / size


def perspective_from_lines(gray, broken=False):
    """Hệ số PIL.Image.PERSPECTIVE đưa trang chụp lệch về hình chữ nhật dựa vào đường kẻ bảng.
    None nếu không đủ đường kẻ, hoặc trang vốn đã phẳng (chỉ cần xoay thẳng như bản scan thường)."""
    h, w = gray.shape
    h_ink, v_ink = line_ink(gray, broken)
    unit = w / 595.0
    hor = trace_lines(h_ink, max(int(9 * unit), 12), 60 * unit)
    ver = trace_lines(np.ascontiguousarray(v_ink.T), max(int(6 * unit), 10), 20 * unit)
    # đường dọc thật phải gặp đường ngang (nét chữ, mép giấy, vân bàn thì không)
    ver = [v for v in ver if any(l[0] - 9 <= v[2] <= l[1] + 9 and v[0] - 15 <= l[2] + l[3] * (v[2] - (l[0] + l[1]) / 2) <= v[1] + 15
                                 for l in hor)]
    if len(hor) < 3 or len(ver) < 3:
        return None
    cx, cy = w / 2, h / 2
    sh, wh = _vanishing(hor, cx, cy, h)
    sv, wv = _vanishing(ver, cy, cx, h)
    # ảnh gốc = tâm + X*(1, sh, wh) + Y*(sv, 1, wv) (tọa độ thuần nhất, gốc đặt ở tâm trang)
    nh, nv = math.hypot(1, sh), math.hypot(1, sv)
    m = np.array([[1 / nh, sv / nv, 0], [sh / nh, 1 / nv, 0], [wh / nh, wv / nv, 1]])
    corners = np.array([[-cx, cx, cx, -cx], [-cy, -cy, cy, cy], [1, 1, 1, 1]])
    p = m @ corners
    if p[2].min() < 0.6 or p[2].max() > 1.6:
        return None
    p = p[:2] / p[2]
    t = math.atan2(sh, 1)
    turned = np.array([[math.cos(t), -math.sin(t)], [math.sin(t), math.cos(t)]]) @ corners[:2]
    if np.abs(p - turned).max() < 4 * unit:
        return None
    to_center = np.array([[1, 0, -cx], [0, 1, -cy], [0, 0, 1.0]])
    back = np.array([[1, 0, cx], [0, 1, cy], [0, 0, 1.0]])
    full = back @ m @ to_center
    return tuple((full / full[2, 2]).ravel()[:8])


def _line_edge(x0, top, x1, bottom, orient):
    return {
        "x0": x0, "x1": x1, "top": top, "bottom": bottom, "doctop": top,
        "width": x1 - x0, "height": bottom - top, "orientation": orient,
        "object_type": "line", "stroking_color": (0,),
    }


def _is_glyph_row(binary, r0, r1, a, b):
    """Dãy chữ số in đậm, scan mờ dính vào nhau thành một vệt ngang: sát vệt đó (trên hoặc dưới) vẫn còn nét chữ
    ở mọi hàng điểm ảnh. Đường kẻ thật thì sát nó là khoảng trắng."""
    above, below = binary[max(0, r0 - 10):max(0, r0 - 2), a:b], binary[r1 + 3:r1 + 11, a:b]
    return any(len(z) == 8 and z.mean(axis=1).min() > 0.18 for z in (above, below))


def detect_lines(gray, sx, sy):
    binary = gray < _otsu_threshold(gray)
    h_px, w_px = gray.shape
    # Độ dài tối thiểu tính theo điểm (pt) để không phụ thuộc khổ giấy:
    # ngang >= 40pt, dọc >= 16pt (nét chữ to nhất cũng chỉ ~12pt)
    h_mask, h_segs = _long_runs(binary, max(int(40 / sx), w_px // 35))
    v_mask_t, v_segs = _long_runs(np.ascontiguousarray(binary.T), max(int(16 / sy), 20))
    edges, h_lines = [], []
    for r0, r1, a, b in h_segs:
        if (b - a) * sx < 160 and _is_glyph_row(binary, r0, r1, a, b):
            h_mask[r0:r1 + 1, a:b] = False
            continue
        yc = (r0 + r1 + 1) / 2 * sy
        h_lines.append((a * sx, b * sx, yc))
        edges.append(_line_edge(a * sx, yc, b * sx, yc, "h"))
    keep_v = np.zeros_like(v_mask_t)
    tol = 4  # pt
    for c0, c1, a, b in v_segs:
        xc, y0, y1 = (c0 + c1 + 1) / 2 * sx, a * sy, b * sy
        # Đường kẻ dọc thật phải chạm ít nhất một đường kẻ ngang (nét chữ thì không)
        touches = any(hx0 - tol <= xc <= hx1 + tol and y0 - tol <= hy <= y1 + tol for hx0, hx1, hy in h_lines)
        if touches:
            edges.append(_line_edge(xc, y0, xc, y1, "v"))
            keep_v[c0:c1 + 1, a:b] = v_mask_t[c0:c1 + 1, a:b]
    line_mask = _dilate(h_mask | keep_v.T, 2)
    return edges, line_mask


def _faint_grid(gray, sx, sy):
    """Khôi phục bảng ngang bị đứt nét khi ít nhất ba hàng có chung các đường dọc."""
    enhanced = _local_contrast(gray)
    ink = enhanced < 205

    def peaks(profile, scale):
        indices = np.flatnonzero(profile > 0.49)
        return [int(round(g.mean())) for g in np.split(indices, np.where(np.diff(indices)*scale > 2)[0]+1)
                if g.size and (g[-1]-g[0])*scale < 3]

    rows = peaks(ink.mean(axis=1), sy)
    groups = np.split(rows, np.where(np.diff(rows)*sy > 90)[0]+1)
    mask = np.zeros_like(ink)
    edges = []
    for ys in groups:
        if len(ys) < 4 or np.min(np.diff(ys))*sy < 6:
            continue
        top, bottom = ys[0], ys[-1]
        xs = peaks(ink[top:bottom].mean(axis=0), sx)
        xs = [x for x in xs if 0.01*ink.shape[1] < x < ink.shape[1]-1]
        if len(xs) < 3 or np.min(np.diff(xs))*sx < 8:
            continue
        # Không nối hai bảng riêng biệt hoặc ép tách ô gộp.
        if any(ink[a:b, x-3:x+4].any(axis=1).mean() < 0.35
               for a, b in zip(ys, ys[1:]) for x in xs):
            continue
        if any(ink[y-4:y+5, a:b].any(axis=0).mean() < 0.35
               for a, b in zip(xs, xs[1:]) for y in ys):
            continue
        for y in ys:
            edges.append(_line_edge(xs[0]*sx, y*sy, xs[-1]*sx, y*sy, "h"))
            mask[max(0,y-4):y+5, xs[0]-3:xs[-1]+4] = True
        for x in xs:
            edges.append(_line_edge(x*sx, top*sy, x*sx, bottom*sy, "v"))
            mask[max(0,top-3):bottom+4, x-3:x+4] = True
    return edges, mask, enhanced


def detect_photo_lines(gray, sx, sy, broken=False, faint=60):
    """Như detect_lines nhưng cho ảnh chụp: đường kẻ có thể còn hơi nghiêng/cong nên dò theo chuỗi đoạn mực,
    rồi nắn mỗi đường về đúng một tọa độ. Các bảng trên trang dùng chung vạch cột để Excel không sinh cột vụn."""
    binary, v_ink = line_ink(gray, broken, faint)
    hor = trace_lines(binary, max(int(9 / sx), 12), int(40 / sx))
    ver = trace_lines(np.ascontiguousarray(v_ink.T), max(int(5 / sy), 10), int(12 / sy))

    def y_at(l, x):
        return l[2] + l[3] * (x - (l[0] + l[1]) / 2)

    def is_glyphs(l):  # như _is_glyph_row, đo dọc theo đường nghiêng
        xs = np.arange(int(l[0]), min(int(l[1]), binary.shape[1]))
        half = max(abs(r - y_at(l, (a + b) / 2)) for r, a, b in l[4]) + 3
        cover = lambda k: binary[np.clip(np.rint(y_at(l, xs) + k).astype(int), 0, binary.shape[0] - 1), xs].mean()
        return any(min(cover(sign * (half + k)) for k in range(8)) > 0.18 for sign in (-1, 1))

    if not broken:
        hor = [l for l in hor if (l[1] - l[0]) * sx >= 160 or not is_glyphs(l)]

    tol_x, tol_y = 5 / sx, 5 / sy
    ver = [v for v in ver if sum(l[0] - tol_x <= v[2] <= l[1] + tol_x and v[0] - tol_y <= y_at(l, v[2]) <= v[1] + tol_y
                                 for l in hor) >= 2]
    mask = np.zeros_like(binary)
    for l in hor:
        for r, a, b in l[4]:
            mask[r, a:b] = True
    for l in ver:
        for c, a, b in l[4]:
            mask[a:b, c] = True

    def snap(values, weights, tol):
        """Gom các tọa độ sát nhau về trung bình có trọng số."""
        order = np.argsort(values)
        out, group = {}, []
        for i in list(order) + [None]:
            if group and (i is None or values[i] - values[group[-1]] > tol or values[i] - values[group[0]] > 2 * tol):
                mean = float(np.average([values[k] for k in group], weights=[weights[k] for k in group]))
                out.update((k, mean) for k in group)
                group = []
            if i is not None:
                group.append(i)
        return [out[i] for i in range(len(values))]

    vx = snap([v[2] * sx for v in ver], [v[1] - v[0] for v in ver], 6.0) if ver else []
    hy = snap([l[2] * sy for l in hor], [l[1] - l[0] for l in hor], 4.0) if hor else []

    def reach(v, marks, tol):
        near = min(marks, key=lambda m: abs(m - v), default=v)
        return near if abs(near - v) <= tol else v

    edges = []
    for l, y in zip(hor, hy):
        edges.append(_line_edge(reach(l[0] * sx, vx, 7), y, reach(l[1] * sx, vx, 7), y, "h"))
    for v, x in zip(ver, vx):
        # hai đầu đường dọc: đúng vào đường ngang mà nó chạm trên ảnh
        cross = [(y_at(l, v[2]), y) for l, y in zip(hor, hy) if l[0] - tol_x <= v[2] <= l[1] + tol_x]
        ends = [min(((abs(cy - e), y) for cy, y in cross), default=(tol_y * 2, 0)) for e in (v[0], v[1])]
        top, bottom = [y if d <= tol_y * 1.4 else e * sy for (d, y), e in zip(ends, (v[0], v[1]))]
        if bottom - top > 3:
            edges.append(_line_edge(x, top, x, bottom, "v"))
    return edges + bridge_gaps(edges), _dilate(mask, 4 if broken else 2)


def faint_grid_edges(tables, gray, sx, sy):
    """Khung bảng in quá nhạt ở một góc trang: các vạch hàng/cột đã biết từ phần rõ của bảng, chỗ nào còn thiếu mà trên ảnh
    vẫn thấy vệt sẫm hơn hai bên chạy dọc theo đúng vạch đó thì nối lại."""
    img, out = gray.astype(np.float32), []

    def seen(a, b, at, flat, need=9):
        """Có vệt mờ từ a đến b tại tọa độ `at` (pixel) không."""
        src = img if flat else img.T
        a, b, at = int(a) + 4, int(b) - 4, int(round(at))
        if b - a < 24 or at < 14 or at > src.shape[0] - 15:
            return False
        band = src[at - 13:at + 14, a:b]
        parts = np.array_split(band, 12, axis=1)
        hits = 0
        for z in parts:
            rows = z.mean(axis=1)
            k = 8 + int(rows[8:19].argmin())
            hits += min(rows[max(0, k - 6):k - 2].mean(), rows[k + 3:k + 7].mean()) - rows[max(0, k - 1):k + 2].mean() > 7
        return hits >= need

    for t in tables:
        cells = [c for c in t.cells if c]
        if len(cells) < 12:
            continue
        xs = [x for x, n in Counter(round(v, 1) for c in cells for v in (c[0], c[2])).items() if n >= 4]
        ys = [y for y, n in Counter(round(v, 1) for c in cells for v in (c[1], c[3])).items() if n >= 2]
        xs, ys = sorted(xs), sorted(ys)
        for y in ys:
            for a, b in zip(xs, xs[1:]):
                if not any(min(abs(c[1] - y), abs(c[3] - y)) < 0.3 and c[0] <= a + 0.3 and c[2] >= b - 0.3 for c in cells) and seen(a / sx, b / sx, y / sy, True, 5 if (a == xs[0] or b == xs[-1]) else 9):
                    out.append(_line_edge(a, y, b, y, "h"))
        for x in xs:
            for a, b in zip(ys, ys[1:]):
                outer = x in (xs[0], xs[-1]) and a > ys[0] and b < ys[-1]
                if not any(min(abs(c[0] - x), abs(c[2] - x)) < 0.3 and c[1] <= a + 0.3 and c[3] >= b - 0.3 for c in cells) and seen(a / sy, b / sy, x / sx, False, 3 if outer else 9):
                    out.append(_line_edge(x, a, x, b, "v"))
    return out


def lost_corner_cells(tables, has_ink):
    """Ô ngoài cùng của một hàng bị mất viền (hay gặp ở hàng cuối trang): các ô cùng hàng còn đủ, hàng kề trên/dưới
    vẫn có ô đó, và trong chỗ trống có chữ -> trả về khung ô để dựng lại, nếu không số trong ô sẽ rơi mất."""
    lost = []
    for t in tables:
        cells = [c for c in t.cells if c]
        rows = {}
        for c in cells:
            rows.setdefault((round(c[1], 1), round(c[3], 1)), []).append(c)
        for (top, bottom), row in rows.items():
            for side, end in ((0, min(row)), (2, max(row, key=lambda c: c[2]))):
                for n in cells:
                    if min(abs(n[3] - top), abs(n[1] - bottom)) > 1.5 or len(row) < 2:
                        continue
                    box = (n[0], top, end[0], bottom) if side == 0 else (end[2], top, n[2], bottom)
                    if abs(n[2 - side] - box[2 - side]) > 1.5 or box[2] - box[0] < 6:
                        continue
                    if any(_overlap(box, c) > 0.05 for c in cells) or box in lost or not has_ink(box):
                        continue
                    lost.append(box)
    return lost


def bridge_gaps(edges):
    """Đường kẻ in/scan bị đứt giữa ô: kéo dài tới đường vuông góc kế tiếp. Chỗ dừng đúng ở đường vuông góc là ô gộp thật -> để yên."""
    extra = []
    for orient, a0, a1, pos in (("h", "x0", "x1", "top"), ("v", "top", "bottom", "x0")):
        across = [(e["x0" if orient == "h" else "top"], e["top" if orient == "h" else "x0"],
                   e["bottom" if orient == "h" else "x1"]) for e in edges if e["orientation"] != orient]
        for e in edges:
            if e["orientation"] != orient:
                continue
            at = e[pos]
            marks = sorted({m for m, lo, hi in across if lo - 3 <= at <= hi + 3})
            if len(marks) < 2:
                continue
            lo, hi = e[a0], e[a1]
            on = [any(abs(m - v) <= 3 for m in marks) for v in (lo, hi)]
            if all(on) or not any(on):
                continue  # đủ hai đầu, hoặc là gạch chân chữ nằm lọt trong ô
            if on[0]:
                lo, hi = hi, next((m for m in marks if m > hi), None)
            else:
                lo, hi = next((m for m in reversed(marks) if m < lo), None), lo
            if lo is None or hi is None:
                continue
            extra.append(_line_edge(lo, at, hi, at, "h") if orient == "h" else _line_edge(at, lo, at, hi, "v"))
    # viền ngoài bị mất hẳn một đoạn: hai đường ngang trên dưới đều dừng ở đó và bên trong vẫn có vạch cột chạy qua
    hs = [e for e in edges if e["orientation"] == "h"]
    vs = [e for e in edges + extra if e["orientation"] == "v"]
    for x in sorted({e["x0"] for e in vs}):
        own = sorted((e["top"], e["bottom"]) for e in vs if e["x0"] == x)
        end = own[0][1]
        for top, bottom in own[1:]:
            if top - end > 3:
                stops = [any(abs(h["top"] - y) <= 3 and min(abs(h["x0"] - x), abs(h["x1"] - x)) <= 3 for h in hs) for y in (end, top)]
                inner = any(e["x0"] != x and e["top"] <= end + 3 and e["bottom"] >= top - 3 for e in vs)
                if all(stops) and inner:
                    extra.append(_line_edge(x, end, x, top, "v"))
            end = max(end, bottom)
    return extra


def estimate_styles(words, ink_bool, sx, sy, height_factor, photo=False):
    """Cỡ chữ đều theo dòng + nhận chữ đậm theo độ dày nét trên ảnh."""
    if not words:
        return
    border = ink_bool & ~_erode(ink_bool)
    lines = group_lines(words)
    stats = []
    for l in lines:
        ws = [w for seg in l["segments"] for w in seg]
        hs = sorted(w["bottom"] - w["top"] for w in ws)
        area = perim = 0
        for w in ws:
            x0, y0 = max(int(w["x0"] / sx), 0), max(int(w["top"] / sy), 0)
            x1, y1 = int(w["x1"] / sx) + 1, int(w["bottom"] / sy) + 1
            area += int(ink_bool[y0:y1, x0:x1].sum())
            perim += int(border[y0:y1, x0:x1].sum())
        stats.append((ws, hs[len(hs) // 2], 2 * area / max(perim, 1)))
    med_h = float(np.median([s[1] for s in stats]))
    med_stroke = float(np.median([s[2] for s in stats]))
    for ws, height, stroke in stats:
        size = (height if height > med_h * 1.3 else med_h) * height_factor
        size = max(6.0, min(36.0, round(size * 2) / 2))
        bold = stroke > med_stroke * 1.25
        for w in ws:
            w["size"] = size
            w["fontname"] = "TimesNewRoman-Bold" if bold else "TimesNewRoman"
    if photo:
        photo_bold([seg for l in lines for seg in l["segments"]], ink_bool, border, sx, sy)


def photo_bold(segs, ink, border, sx, sy):
    """Ảnh chụp có nét nhòe nên độ dày nét đậm/thường khá gần nhau: tách thành 2 nhóm theo từng cụm chữ
    (trong một hàng tiêu đề vẫn có cột đậm, cột không)."""
    strokes = []
    for seg in segs:
        area = perim = 0
        for w in seg:
            box = np.s_[max(int(w["top"] / sy), 0):int(w["bottom"] / sy) + 1, max(int(w["x0"] / sx), 0):int(w["x1"] / sx) + 1]
            area += int(ink[box].sum())
            perim += int(border[box].sum())
        strokes.append(2 * area / max(perim, 1))
    order = np.sort(strokes)
    if len(order) < 4:
        return
    cuts = [(i * (len(order) - i) * (order[i:].mean() - order[:i].mean()) ** 2, i) for i in range(1, len(order))]
    i = max(cuts)[1]
    if order[i:].mean() < 1.15 * order[:i].mean():
        limit = float("inf")  # cả trang cùng một độ đậm
    else:
        limit = (order[i - 1] + order[i]) / 2
    for seg, stroke in zip(segs, strokes):
        for w in seg:
            w["fontname"] = "TimesNewRoman-Bold" if stroke > limit else "TimesNewRoman"


# ============================================================================
# OCR (Tesseract)
# ============================================================================
OCR_DPI = 300


def ocr_status():
    if not OCR_LIBS:
        return False, "Chưa cài thư viện pytesseract."
    if not shutil.which("tesseract"):
        candidates = (
            os.path.expanduser("~/miniforge3/bin/tesseract"),
            os.path.expanduser("~/miniconda3/bin/tesseract"),
            os.path.expanduser("~/anaconda3/bin/tesseract"),
            "/opt/local/bin/tesseract",
            "/opt/homebrew/bin/tesseract",
            "/usr/local/bin/tesseract",
            r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        )
        for path in candidates:
            if os.path.exists(path):
                pytesseract.pytesseract.tesseract_cmd = path
                break
        else:
            return False, "Chưa cài phần mềm Tesseract."
    try:
        langs = pytesseract.get_languages(config="")
    except Exception:
        return False, "Không chạy được Tesseract."
    if "vie" not in langs:
        return False, "Tesseract chưa có gói tiếng Việt (vie)."
    return True, ""


OCR_DIGIT_FIX = str.maketrans({"§": "8", "O": "0", "o": "0", "l": "1", "I": "1", "|": "1", "B": "8", "S": "5"})


def fix_ocr_number(text):
    if sum(ch.isdigit() for ch in text) >= 2 and all(ch.isdigit() or ch in ".,-()§OolI|BS" for ch in text):
        return text.translate(OCR_DIGIT_FIX)
    return text.replace("§", "8")


def has_english():
    """Bộ chữ tiếng Anh thường cài sẵn cùng Tesseract; nó đọc số, mã hàng và tên riêng nét rỗ chính xác hơn hẳn bộ tiếng Việt."""
    global _HAS_ENGLISH
    if _HAS_ENGLISH is None:
        try:
            _HAS_ENGLISH = "eng" in pytesseract.get_languages(config="")
        except Exception:
            return False
    return _HAS_ENGLISH


_HAS_ENGLISH = None


def tesseract_words(img, psm, min_conf=15, extra="", keep_bars=False, lang="vie"):
    if not isinstance(img, Image.Image):
        img = Image.fromarray(img)
    img.format = "BMP"  # chuyển ảnh cho Tesseract không qua nén PNG: nhanh hơn, điểm ảnh giữ nguyên
    data = pytesseract.image_to_data(img, lang=lang, config=f"--oem 1 --psm {psm} {extra}".strip(), output_type=pytesseract.Output.DICT)
    out = []
    for i, text in enumerate(data["text"]):
        text = (text or "").strip().replace("\u2044", "/")
        if not (keep_bars and re.fullmatch(r"[BS]\d{1,3}", text)):  # mã hàng B16, S5: không đổi thành 816, 55
            text = fix_ocr_number(text)
        conf = float(data["conf"][i])
        if not text or conf < min_conf:
            continue
        if not keep_bars and len(text) <= 2 and all(ch in "|¡!Ịị[]{}lI1iĨ_" for ch in text) and conf < 85:
            continue  # vệt đường kẻ bảng còn sót bị đọc thành | ¡ Ị
        if not any(ch.isalnum() for ch in text) and (conf < 60 or len(text) > 2):
            continue  # vết bẩn, đường gạch trang trí bị đọc thành ký tự lạ (x*x*, —__—)
        if len(text) >= 3 and sum(ch.isalnum() for ch in text) / len(text) < 0.5 and conf < 70:
            continue
        x, y, w, h = data["left"][i], data["top"][i], data["width"][i], data["height"][i]
        if w > 0 and h > 0:
            out.append({"text": text, "px": (x, y, x + w, y + h), "conf": conf})
    return out


WELL_FORMED_NUMBER = re.compile(
    r"^\(?-?(\d{1,3}(\.\d{3})+(,\d+)?|\d{1,3}(,\d{3})+(\.\d+)?|\d+([.,]\d+)?)\)?$"
)


def is_ocr_number(text):
    return sum(ch.isdigit() for ch in text) >= 2 and all(ch.isdigit() or ch in ".,-()" for ch in text)


def verify_numbers(clean, words):
    """Đọc lại từng con số 3 lần (cắt sát, xoá hoa văn chìm, nhiều cỡ ảnh, chỉ cho phép chữ số) rồi lấy đa số phiếu.
    Hoa văn/nền hoá đơn hay làm OCR đọc dư hoặc sai chữ số (444.444 -> 4441.444).
    Số mà các lần đọc không thống nhất được đánh dấu "doubt" để tô vàng trong Excel."""
    targets = [w for w in words if is_ocr_number(w["text"])]
    if not targets:
        return
    h_img, w_img = clean.shape
    votes = [[w["text"]] for w in targets]
    # 2 mức xoá nền: nét mực đậm giữ nguyên, hoa văn nhạt -> trắng; mỗi lượt dùng 1 cỡ ảnh khác nhau
    def read_again(setting):
        scale, white = setting
        got = []
        crops = []
        for w in targets:
            x0, y0, x1, y1 = w["px"]
            crop = clean[max(0, y0 - 5):min(h_img, y1 + 5), max(0, x0 - 5):min(w_img, x1 + 5)].copy()
            crop[crop > white] = 255
            img = Image.fromarray(crop)
            if scale != 1.0:
                img = img.resize((max(1, round(img.width * scale)), max(1, round(img.height * scale))), Image.LANCZOS)
            crops.append(np.array(img))
        gap = 30
        for start in range(0, len(crops), 150):
            part = crops[start:start + 150]
            canvas = np.full((sum(c.shape[0] + gap for c in part) + gap, max(c.shape[1] for c in part) + 2 * gap), 255, np.uint8)
            spans, y = [], gap
            for c in part:
                canvas[y:y + c.shape[0], gap:gap + c.shape[1]] = c
                spans.append((y, y + c.shape[0]))
                y += c.shape[0] + gap
            found = [[] for _ in part]
            for wd in tesseract_words(Image.fromarray(canvas), 6, min_conf=0, extra="-c tessedit_char_whitelist=0123456789.,-()"):
                cy = (wd["px"][1] + wd["px"][3]) / 2
                for k, (top, bottom) in enumerate(spans):
                    if top - gap / 2 <= cy <= bottom + gap / 2:
                        found[k].append((wd["px"][0], wd["text"]))
                        break
            for k, items in enumerate(found):
                got.append((start + k, "".join(t for _, t in sorted(items))))
        return got

    for got in OCR_POOL.map(read_again, ((1.0, 170), (1.5, 200), (0.75, 170))):
        for k, text in got:
            votes[k].append(text)
    for w, texts in zip(targets, votes):
        good = Counter(t for t in texts if WELL_FORMED_NUMBER.match(t) and is_ocr_number(t))
        best, n = good.most_common(1)[0] if good else (w["text"], 0)
        same_digits = re.sub(r"\D", "", best) == re.sub(r"\D", "", w["text"])
        if n >= 2 and n > good.get(w["text"], 0):
            if same_digits and WELL_FORMED_NUMBER.match(w["text"]):
                w["doubt"] = True  # chỉ khác dấu chấm/phẩy: không tự đổi, để người dùng dò lại
            else:
                w["text"] = best
        if texts.count(w["text"]) < 3:
            w["doubt"] = True


def ink_rows(crop):
    """Các dải hàng có mực đậm trong 1 ô (mỗi dải ~ 1 dòng chữ)."""
    rows = np.nonzero((crop < 140).sum(axis=1) >= 2)[0]
    if not len(rows):
        return []
    parts = np.split(rows, np.nonzero(np.diff(rows) > 3)[0] + 1)
    return [(int(p[0]), int(p[-1]) + 1) for p in parts if p[-1] - p[0] >= 12]


# Chữ trên ảnh chụp thường mờ: ảnh thu về ~180 DPI cho nét gọn, đọc đúng hơn ảnh phóng to; đọc cả hai cỡ để đối chiếu
PHOTO_SCALE = 0.6


def scaled_words(img, scale, psm, min_conf=25, extra="", lang="vie"):
    """OCR ảnh ở cỡ khác nhưng trả tọa độ theo ảnh gốc."""
    pil = Image.fromarray(img)
    if scale != 1.0:
        pil = pil.resize((max(1, round(pil.width * scale)), max(1, round(pil.height * scale))), Image.LANCZOS)
    words = tesseract_words(pil, psm, min_conf=min_conf, extra=extra, keep_bars=True, lang=lang)
    for w in words:
        w["px"] = tuple(int(round(v / scale)) for v in w["px"])
    return words


def last_glyph_one(ink):
    """Ký tự cuối là số 1 có chân chứ không phải chữ I: bên phải thân, đầu trên không có chân mà đầu dưới có.
    Trả về cột bắt đầu của thân số 1, hoặc None."""
    rows = np.nonzero(ink.sum(axis=1) >= 2)[0]
    if len(rows) < 12:
        return None
    ink = ink[rows[0]:rows[-1] + 1]
    h = len(ink)
    solid = np.nonzero(ink[int(h * 0.35):int(h * 0.7)].mean(axis=0) > 0.6)[0]
    if not len(solid):
        return None
    stem = np.split(solid, np.nonzero(np.diff(solid) > 1)[0] + 1)[-1]
    right = int(stem[-1])

    def reach(part):  # nét còn liền với thân thò sang phải bao xa
        cols, n = part.any(axis=0), 0
        while right + n + 1 < len(cols) and cols[right + n + 1]:
            n += 1
        return n / h

    edge = max(2, round(h * 0.1))
    if len(stem) > 0.3 * h or reach(ink[:edge]) > 0.05 or reach(ink[-edge:]) < 0.06:
        return None
    return int(stem[0])


def fix_letter_one(word, img, offset=(0, 0)):
    """HI6 -> H16; HI, THAI -> H1, THA1 (và H bị sót số 1) khi hình ký tự cuối đúng là số 1."""
    text = re.sub(r"(?<=[A-Z])[Il|](?=\d)", "1", word["text"])
    if re.fullmatch(r"[A-Z]{1,5}[Il|]?", text):
        x0, y0, x1, y1 = word["px"]
        x0, x1, y0, y1 = max(0, x0 - offset[0]), max(0, x1 - offset[0]), max(0, y0 - offset[1]), max(0, y1 - offset[1])
        extra = int(0.6 * (y1 - y0))
        start = last_glyph_one(img[y0:y1, x0:x1 + extra] < 140) if y1 > y0 else None
        if start is not None:
            if text[-1] in "Il|" and len(text) > 1:
                text = text[:-1] + "1"
            elif text[-1] not in "ARIFPTYElXKZVL|1" or x0 + start >= x1 - 1:
                text += "1"
                word["px"] = (word["px"][0], word["px"][1], word["px"][2] + extra // 2, word["px"][3])
    word["text"] = text


def tidy_cell(words):
    """Bỏ vết bẩn / dấu tích viết tay bị đọc thành ký hiệu lạ trong ô bảng (giữ ô chỉ có dấu gạch)."""
    if len(words) == 1 and words[0]["text"] in ("-", "–", "+", "%"):
        return words
    out = []
    for w in words:
        text = re.sub(r"^[“”‘’\"'`´°•·~^*]+|[“”‘’\"'`´°•·~^*]+$", "", w["text"])
        if any(ch.isalnum() for ch in text) or text in ("-", "–", "+", "%", "/", "&", "x", "|"):
            lead, n = w["text"].find(text), max(len(w["text"]), 1)
            x0, y0, x1, y1 = w["px"]
            out.append({**w, "text": text, "px": (x0 + (x1 - x0) * lead // n, y0, x0 + (x1 - x0) * (lead + len(text)) // n, y1)})
    if len(out) == 1 and out[0]["text"] in ("Tống", "Tông", "Tồng"):
        out[0]["text"] = "Tổng"  # nhãn dòng cộng, dấu hỏi hay bị đọc nhầm
    if len(out) == 1 and out[0]["text"] in ("l", "I", "|"):
        out[0]["text"] = "1"
    return out


def components(ink):
    """Các mảng mực liền nhau (8 hướng) -> [(x0, y0, x1, y1, số điểm, các đoạn)]; viết riêng để khỏi cần thêm thư viện."""
    h, w = ink.shape
    padded = np.zeros((h, w + 2), np.int8)
    padded[:, 1:-1] = ink
    d = np.diff(padded, axis=1)
    rows, starts = np.nonzero(d == 1)
    ends = np.nonzero(d == -1)[1]
    runs = list(zip(rows.tolist(), starts.tolist(), ends.tolist()))
    parent = list(range(len(runs)))

    def root(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    first = 0
    for i, (r, a, b) in enumerate(runs):
        while runs[first][0] < r - 1:
            first += 1
        for j in range(first, i):
            if runs[j][0] == r - 1 and runs[j][1] <= b and a <= runs[j][2]:
                parent[root(i)] = root(j)
    groups = {}
    for i, run in enumerate(runs):
        groups.setdefault(root(i), []).append(run)
    return [(min(r[1] for r in g), g[0][0], max(r[2] for r in g), max(r[0] for r in g) + 1, sum(r[2] - r[1] for r in g), g)
            for g in groups.values()]


def number_glyphs(crop):
    """Tách ô có thể là số thành từng ký tự theo hình: [("d", ảnh 16x24, tỉ lệ rộng/cao, hộp) | (".", ...) | (",", ...)].
    None nếu không giống một con số gọn gàng (chữ dính nhau, nhiều dòng...)."""
    ink = crop < 140
    comps = [c for c in components(ink) if c[4] >= 6]
    if not comps:
        return None
    tall = [c for c in comps if c[3] - c[1] >= 14 and c[2] - c[0] < 1.6 * (c[3] - c[1])]
    if not tall:
        return None
    H = float(np.median([c[3] - c[1] for c in tall]))
    tall = [c for c in tall if 0.6 * H <= c[3] - c[1]]
    base, top = float(np.median([c[3] for c in tall])), float(np.median([c[1] for c in tall]))
    # nối mảnh vỡ của cùng một chữ số (nét mờ bị đứt)
    merged = []
    for c in sorted(comps):
        x0, y0, x1, y1 = c[:4]
        if y1 < top - 0.25 * H or y0 > base + 0.4 * H or (y0 >= base - 0.02 * H and y1 - y0 < 0.12 * H and x1 - x0 > 3 * (y1 - y0)):
            continue  # vết bẩn ngoài dòng chữ, mẩu đường kẻ sót
        if merged:
            p = merged[-1]
            shared = min(p[2], x1) - max(p[0], x0)
            low = y0 > top + 0.6 * H or p[1] > top + 0.6 * H
            if shared > 0.5 * min(p[2] - p[0], x1 - x0) and not (low and max(y1, p[3]) > base + 0.08 * H):
                merged[-1] = [p[0], min(p[1], y0), max(p[2], x1), max(p[3], y1), p[4] + c[4], p[5] + c[5]]
                continue
        merged.append([x0, y0, x1, y1, c[4], c[5]])
    out = []
    for x0, y0, x1, y1, n, runs in merged:
        gh, gw = y1 - y0, x1 - x0
        if gh >= 0.75 * H:
            if gh > 1.18 * H or gw > 0.95 * H or abs(y1 - base) > 0.2 * H:
                return None  # dính nhau hoặc lệch dòng
            m = np.zeros((gh, gw), np.uint8)
            for r, a, b in runs:
                m[r - y0, a - x0:b - x0] = 255
            small = np.array(Image.fromarray(m).resize((16, 24), Image.BOX), np.float32) / 255.0
            out.append(("d", small, gw / gh, (x0, y0, x1, y1)))
        elif y0 > top + 0.6 * H and gh <= 0.5 * H and gw <= 0.4 * H:
            if n < 0.004 * H * H:
                continue
            out.append(("," if gh > 0.21 * H and y1 > base + 0.06 * H else ".", None, gw / gh, (x0, y0, x1, y1)))
        elif gh < 0.2 * H and gw < 0.2 * H:
            continue  # hạt bụi
        else:
            return None
    while out and out[0][0] != "d":
        out.pop(0)
    # dấu ở cuối và cách xa chữ số là vết bẩn
    while out and out[-1][0] != "d":
        out.pop()
    for a, b in zip(out, out[1:]):
        if b[3][0] - a[3][2] > 0.8 * H:
            return None
    return out or None


def learn_digits(samples):
    """samples: [(các ký tự hình, chuỗi số đã chắc chắn)] trong chính tài liệu này -> mẫu nét của từng chữ số."""
    bank = {}
    for glyphs, text in samples:
        for g, ch in zip(glyphs, text):
            if g[0] == "d" and ch.isdigit():
                bank.setdefault(ch, []).append(np.concatenate([g[1].ravel(), [4.0 * g[2]]]))
    return {ch: np.array(v[:60]) for ch, v in bank.items()}


def read_digit(g, bank):
    """(chữ số giống nhất, độ rõ ràng 0..1) so với mẫu trong tài liệu; 0 khi hình không giống chữ số nào."""
    v = np.concatenate([g[1].ravel(), [4.0 * g[2]]])
    dist = sorted((float(np.sort(((m - v) ** 2).sum(axis=1))[:3].mean()), ch) for ch, m in bank.items())
    if len(dist) < 2:
        return "", 0.0
    if dist[0][0] > 60:
        return dist[0][1], 0.0
    return dist[0][1], 1 - dist[0][0] / max(dist[1][0], 1e-6)


def is_dash_cell(crop):
    """Ô chỉ có một dấu gạch ngang ("-": không có số liệu). Tesseract luôn bỏ sót nên nhận theo hình."""
    h, w = crop.shape
    marks = [c for c in components(crop < 140) if c[2] - c[0] >= 8 or c[3] - c[1] >= 8]
    marks = [c for c in marks if c[1] > 2 and c[3] < h - 2 and c[0] > 1]
    dashes = [c for c in marks if 8 <= c[2] - c[0] <= 45 and 3 <= c[3] - c[1] <= 12 and c[2] - c[0] >= 1.6 * (c[3] - c[1])
              and 0.2 * h < (c[1] + c[3]) / 2 < 0.85 * h and c[4] >= 0.5 * (c[2] - c[0]) * (c[3] - c[1])]
    if len(dashes) != 1 or any(max(c[2] - c[0], c[3] - c[1]) > 12 for c in marks if c is not dashes[0]):
        return None  # ngoài dấu gạch chỉ được có hạt bụi nhỏ
    return dashes[0][:4]
    x0, y0, x1, y1, n, _ = marks[0]
    if 8 <= x1 - x0 <= 45 and 3 <= y1 - y0 <= 12 and x1 - x0 >= 1.6 * (y1 - y0) and 0.2 * h < (y0 + y1) / 2 < 0.85 * h \
            and n >= 0.5 * (x1 - x0) * (y1 - y0):
        return x0, y0, x1, y1
    return None


def digits_of(text):
    return re.sub(r"\D", "", text)


def looks_numeric(text):
    return bool(text) and sum(ch.isdigit() for ch in text) >= 0.6 * len(text.replace(" ", "")) and not re.search(r"[^\W\d_]{2}|[%/:]\s*$", text)


def settle_numbers(cells, store=None):
    """Chốt các ô số. cells: [{"glyphs", "texts": đọc thường, "digits": đọc chỉ cho phép chữ số, "column"}].
    Kết hợp phiếu của nhiều lần OCR với việc nhận từng chữ số theo chính nét chữ trong trang (học từ các ô mà mọi lần đọc
    đều khớp); dấu chấm/phẩy lấy theo hình vì OCR hay bỏ sót. Trả về [(chuỗi số, chưa chắc)] hoặc None nếu ô không phải số."""
    by_column = {}
    for c in cells:
        if any(c["texts"]) or c["glyphs"]:
            by_column.setdefault(c["column"], []).append(sum(looks_numeric(t) and not re.search(r"[^\W\d_]", t) for t in c["texts"]) * 2 > len(c["texts"]))
    samples = []
    reliable = []
    for c in cells:
        c["numeric"] = sum(looks_numeric(t) and not re.search(r"[^\W\d_]", t) for t in c["texts"]) * 2 > len(c["texts"])
        if not c["glyphs"] and any(re.search(r"[A-Z]{2}.*\d.*[/+-]", t) and len(t) >= 8 for t in c["texts"]):
            c["numeric"] = False  # mã hàng dài đọc sót phần đầu
        c["wordy"] = sum(sum(ch.isalpha() for ch in t) >= 3 for t in c["texts"]) * 2 > len(c["texts"])
        col = by_column.get(c["column"], [])
        c["in_numeric_column"] = len(col) >= 4 and sum(col) >= 0.6 * len(col)
        votes = Counter(digits_of(t) for t in c["texts"] + c["digits"] if looks_numeric(t))
        if c["glyphs"]:  # hình có hai chữ số thì không nhận kết quả đọc sót còn một
            fit = {t: n for t, n in votes.items() if len(t) == sum(g[0] == "d" for g in c["glyphs"])}
            if fit and (max(fit.values()) >= 2 or all(len(t) <= len(next(iter(fit))) for t in votes)):
                c["thin"] = max(fit.values()) < 2
                votes = Counter(fit)
        c["votes"] = votes
        if c["glyphs"] and votes and c["numeric"]:
            best, n = votes.most_common(1)[0]
            if n >= 4 and len(best) == sum(g[0] == "d" for g in c["glyphs"]):
                it = iter(best)
                samples.append((c["glyphs"], "".join(next(it) if g[0] == "d" else g[0] for g in c["glyphs"])))
                if len(votes) == 1 and c.get("keep", True):
                    reliable.append(samples[-1])
    saved = store.load() if store is not None else {}
    if store is not None:
        store.remember(reliable)
    bank = learn_digits(samples)
    full_bank = len(bank) == 10 and min(len(v) for v in bank.values()) >= 3
    out = []
    for c in cells:
        glyphs = c["glyphs"]
        if not c["numeric"] and not (c["in_numeric_column"] and not c["wordy"] and (glyphs or c["votes"])):
            out.append(None)
            continue
        by_shape, clear = "", 0.0
        if glyphs and full_bank:
            read = [read_digit(g, bank) if g[0] == "d" else (g[0], 1.0) for g in glyphs]
            by_shape, clear = "".join(r[0] for r in read), min(r[1] for r in read)
        if by_shape and WELL_FORMED_NUMBER.match(by_shape) and clear > 0.2:
            backing = c["votes"].get(digits_of(by_shape), 0)
            if c["numeric"] or c["in_numeric_column"] or clear > 0.4:
                out.append((by_shape, not (backing >= 2 or (backing and clear > 0.4))))
                continue
        # Mẫu từ file khác chỉ phân xử khi OCR không có đa số rõ ràng.
        if saved and glyphs and c["votes"]:
            votes = c["votes"]
            highest = max(votes.values())
            if highest * 2 <= sum(votes.values()):
                candidate = match_digits(glyphs, saved)
                if WELL_FORMED_NUMBER.fullmatch(candidate) and votes[digits_of(candidate)] == highest:
                    out.append((candidate, True))
                    continue
        reads = Counter(t.replace(" ", "") for t in c["texts"] + c["digits"] if WELL_FORMED_NUMBER.match(t.replace(" ", ""))
                        and (not c["votes"] or digits_of(t) in c["votes"]))
        if not c["numeric"] and not reads:
            out.append(None)
            continue
        text, n = reads.most_common(1)[0] if reads else ("", 0)
        total = len(c["texts"]) + len(c["digits"])
        if glyphs and c["votes"]:  # mẫu chữ chưa đủ: chữ số theo đa số phiếu, dấu chấm/phẩy theo hình
            best, k = c["votes"].most_common(1)[0]
            if len(best) == sum(g[0] == "d" for g in glyphs):
                it = iter(best)
                shaped = "".join(next(it) if g[0] == "d" else g[0] for g in glyphs)
                if WELL_FORMED_NUMBER.match(shaped):
                    out.append((shaped, k * 2 <= total or bool(by_shape and digits_of(by_shape) != best and clear > 0.2)))
                    continue
        if not text:
            out.append(None)
            continue
        if c["votes"]:  # dấu phẩy thập phân hay bị đọc sót, hiếm khi bị thêm: tin lượt đọc có dấu nếu cùng chữ số
            marked = [t for t in reads if digits_of(t) == digits_of(text) and re.search(r"[.,]\d{1,2}$", t)]
            if marked and text.isdigit():
                text, n = max(marked, key=lambda t: reads[t]), 0
        if c.get("thin"):
            n = 0
        # hình chữ không tách rõ được (mờ, dính, bị vệt đè) thì chỉ tin khi mọi lần đọc đều giống nhau
        out.append((text, n < total if not glyphs else n * 3 < total * 2))
    # Cả cột viết dấu phẩy thập phân mà vài ô đọc ra dấu chấm (hoặc ngược lại): theo số đông
    for column in {c["column"] for c in cells}:
        idx = [i for i, c in enumerate(cells) if c["column"] == column and out[i] and re.search(r"[.,]\d{1,2}$", out[i][0])]
        marks = Counter(re.search(r"[.,](?=\d{1,2}$)", out[i][0]).group(0) for i in idx)
        if len(idx) >= 5 and marks.most_common(1)[0][1] >= 0.75 * len(idx):
            mark = marks.most_common(1)[0][0]
            for i in idx:
                fixed = re.sub(r"[.,](?=\d{1,2}$)", mark, out[i][0])
                if fixed.count(mark) == 1:
                    out[i] = (fixed, out[i][1])
    # Cột mà mọi số đều cùng số chữ số thập phân: dựng lại dấu cho ô đọc được chữ số nhưng hỏng dấu, và luôn đánh dấu để dò
    for i, c in enumerate(cells):
        same = [out[j][0] for j, o in enumerate(cells) if o["column"] == c["column"] and out[j] and out[j][0] not in ("", "-")]
        tails = Counter(re.search(r"([.,]\d{1,2})?$", t).group(0)[:1] + "d" * len(re.search(r"([.,]\d{1,2})?$", t).group(0)[1:]) for t in same)
        if not tails or len(same) < 6:
            continue
        tail, n = tails.most_common(1)[0]
        if not tail or n < 0.9 * len(same):
            continue
        mark, k = tail[0], len(tail) - 1
        wrong = out[i] and not re.search(re.escape(mark) + r"\d{%d}$" % k, out[i][0])
        if (out[i] is None and c["in_numeric_column"] and not c["wordy"] and c["votes"]) or wrong:
            digits = c["votes"].most_common(1)[0][0] if c["votes"] else digits_of(out[i][0])
            if len(digits) > k:
                whole = f"{int(digits[:-k]):,}".replace(",", "." if mark == "," else ",")
                out[i] = (whole + mark + digits[-k:], True)
    return out


def _start_cell_reads(pieces, passes, lang="vie"):
    """Ghép các ô thành từng ảnh dọc rồi giao cho OCR_POOL. Trả về hàm lấy kết quả: [các lượt đọc] cho từng ô."""
    gap, batches, height = 30, [[]], 0
    for p in pieces:
        if height + p[0].shape[0] + gap > 20000 and batches[-1]:
            batches.append([])
            height = 0
        batches[-1].append(p)
        height += p[0].shape[0] + gap
    jobs = []
    for batch in batches:
        if not batch:
            continue
        canvas = np.full((sum(p[0].shape[0] + gap for p in batch) + gap, max(p[0].shape[1] for p in batch) + 2 * gap), 255, np.uint8)
        spans, y = [], gap
        for crop, ox, oy in batch:
            canvas[y:y + crop.shape[0], gap:gap + crop.shape[1]] = crop
            spans.append((y, y + crop.shape[0], ox - gap, oy - y))
            y += crop.shape[0] + gap
        smooth = np.array(Image.fromarray(canvas).filter(ImageFilter.GaussianBlur(1.5)))
        jobs.append((spans, [OCR_POOL.submit(scaled_words, smooth if blur else canvas, scale, 6, 0 if extra else 25, extra, lang)
                             for scale, blur, extra in passes]))

    def collect():
        out = []
        for spans, futures in jobs:
            per_pass = []
            for fut in futures:
                cells = [[] for _ in spans]
                for w in fut.result():
                    cy = (w["px"][1] + w["px"][3]) / 2
                    k = next((i for i, sp in enumerate(spans) if sp[0] - gap / 2 <= cy <= sp[1] + gap / 2), None)
                    if k is not None:
                        a, b, c, d = w["px"]
                        dx, dy = spans[k][2:]
                        cells[k].append({**w, "px": (a + dx, b + dy, c + dx, d + dy)})
                per_pass.append(cells)
            out += list(zip(*per_pass))
        return out

    return collect


def start_photo_cells(pieces):
    """Hai lượt đọc đầu (hai cỡ ảnh) cho mọi ô, chạy nền trong lúc đọc phần chữ ngoài bảng."""
    return _start_cell_reads(pieces, [(1.0, 0, ""), (0.75, 1.5, "")]) if pieces else list


def photo_cell_words(pieces, first=None):
    """Đọc các ô bảng của trang scan nhiều lần (nhiều cỡ ảnh, làm mượt nét răng cưa, chỉ cho phép chữ số) rồi chốt từng ô.
    Ô rõ chỉ cần hai lượt khớp nhau; chỉ ô còn khó mới đọc thêm, nhờ vậy nhanh hơn nhiều so với đọc sáu lượt mọi ô.
    Ô nào các lần đọc không thống nhất thì đánh dấu "doubt" để tô vàng."""
    first_reads = (first or start_photo_cells(pieces))()
    glyph_list = [number_glyphs(crop) for crop, _, _ in pieces]
    all_reads, quick, hard_text, hard_number = [None] * len(pieces), set(), [], []
    for k, ((big, soft), glyphs) in enumerate(zip(first_reads, glyph_list)):
        t1, t2 = (" ".join(w["text"] for w in tidy_cell(r)) for r in (big, soft))
        wordy = [sum(ch.isalpha() for ch in t) >= 3 for t in (t1, t2)]
        if t1 and t1 == t2 and (wordy[0] or (len(t1) >= 2 and t1.isalpha())):
            all_reads[k] = (soft, big, soft, [], [], [])
        elif t1 == t2 and glyphs and WELL_FORMED_NUMBER.match(t1) and re.sub(r"\d", "d", t1) == "".join(g[0] for g in glyphs):
            # hai lượt cùng ra một số, khớp cả số chữ số lẫn dấu chấm/phẩy theo hình; settle_numbers còn so với nét chữ số
            same = [{**soft[0], "text": t1}]
            all_reads[k] = (soft, big, soft, same, same, same)
            if min(w.get("conf", 0) for r in (big, soft) for w in r) >= 90:
                quick.add(k)
        elif all(wordy):
            hard_text.append(k)
        else:
            hard_number.append(k)
    # Trang nét rỗ (CamScanner trắng đen, fax): hai lượt đọc hay cùng sai một kiểu nên số nào chưa thật chắc đều phải đọc kỹ
    filled = [k for k, r in enumerate(first_reads) if any(r)]
    if has_english() and len(filled) >= 8 and len(hard_text) + len(hard_number) > 0.3 * len(filled):
        easy = [k for k in filled if all_reads[k] is not None and k not in quick]
        for k in easy:
            numeric = bool(WELL_FORMED_NUMBER.match("".join(w["text"] for w in all_reads[k][0])))
            (hard_number if numeric else hard_text).append(k)
            all_reads[k] = None
    digits_only = "-c tessedit_char_whitelist=0123456789.,-"
    third = _start_cell_reads([pieces[k] for k in hard_text + hard_number], [(PHOTO_SCALE, 0, "")])
    latin = [k for k in range(len(pieces)) if k not in quick and
             (all_reads[k] is None or min((w.get("conf", 0) for r in first_reads[k] for w in r), default=0) < 80)] if has_english() else []
    english = _start_cell_reads([pieces[k] for k in latin], [(1.0, 0, ""), (0.75, 1.5, ""), (1.0, 1.5, "")], "eng")
    digits = _start_cell_reads([pieces[k] for k in hard_number],
                               [(0.75, 1.5, digits_only), (1.0, 1.5, digits_only), (0.75, 0, digits_only)], "eng" if latin else "vie")
    for k, (small,) in zip(hard_text + hard_number, third()):
        all_reads[k] = (small, *first_reads[k], [], [], [])
    for k, extra in zip(hard_number, digits()):
        all_reads[k] = (*all_reads[k][:3], *extra)
    latin_reads = {k: reads for k, reads in zip(latin, english()) if any(reads)}

    infos, keepers = [], quick | set(hard_number)
    for k, ((crop, ox, oy), reads, glyphs) in enumerate(zip(pieces, all_reads, glyph_list)):
        infos.append({
            "keep": k in keepers,  # đủ chắc để lưu làm mẫu chữ số lâu dài
            "glyphs": glyphs, "column": ox,
            "texts": [" ".join(w["text"] for w in tidy_cell(r)) for r in latin_reads.get(k, reads[:3])],
            "digits": ["".join(w["text"] for w in sorted(r, key=lambda w: w["px"][0])) for r in reads[3:]],
        })
    result = []
    numbers = settle_numbers(infos, DIGITS)

    def words_of(k):
        """Ba lượt đọc thường của ô chữ, đã dọn vết bẩn."""
        crop, ox, oy = pieces[k]
        options = []
        for r in all_reads[k][:3]:
            words = tidy_cell(r)
            for w in words:
                fix_letter_one(w, crop, (ox, oy))
            options.append(words)
        return options

    # Ô chữ mà ba lượt đọc khác hẳn nhau hoặc bị sót: đọc riêng thêm một lần, các ô chạy song song
    plain = {k: words_of(k) for k, number in enumerate(numbers) if not number}
    retry = {}
    for k, options in plain.items():
        texts = [" ".join(w["text"] for w in o) for o in options]
        if len(set(texts)) == 3 or not all(texts):
            retry[k] = OCR_POOL.submit(scaled_words, np.pad(pieces[k][0], 30, constant_values=255), PHOTO_SCALE, 6)
    for k, ((crop, ox, oy), reads, info, number) in enumerate(zip(pieces, all_reads, infos, numbers)):
        if number:
            if info["glyphs"]:
                boxes = [g[3] for g in info["glyphs"]]
                box = (min(b[0] for b in boxes) + ox, min(b[1] for b in boxes) + oy, max(b[2] for b in boxes) + ox, max(b[3] for b in boxes) + oy)
            else:
                boxes = [w["px"] for r in reads for w in r if any(ch.isdigit() for ch in w["text"])]
                box = tuple(int(np.median([b[i] for b in boxes])) for i in range(4))
            alts = {t.replace(" ", "") for t in info["texts"] + info["digits"]} - {number[0]}
            result.append([{"text": number[0], "px": box, "conf": 90.0, "doubt": number[1],
                            "alts": sorted(t for t in alts if WELL_FORMED_NUMBER.match(t))}])
            continue
        options = plain[k]
        texts = [" ".join(w["text"] for w in o) for o in options]
        if k in retry:
            gap = 30
            again = tidy_cell([{**w, "px": (w["px"][0] + ox - gap, w["px"][1] + oy - gap, w["px"][2] + ox - gap, w["px"][3] + oy - gap)}
                               for w in retry[k].result()])
            for w in again:
                fix_letter_one(w, crop, (ox, oy))
            options.append(again)
            texts.append(" ".join(w["text"] for w in again))
        for n in {len(o) for o in options if len(o) > 1}:  # các lần đọc cùng số chữ: bỏ phiếu theo từng chữ
            same = [o for o in options if len(o) == n]
            if len(same) >= 3:
                picks = [Counter(o[i]["text"] for o in same).most_common(1)[0] for i in range(n)]
                if all(p[1] >= 2 for p in picks):
                    options.insert(0, [{**w, "text": p[0]} for w, p in zip(same[0], picks)])
                    texts.insert(0, " ".join(p[0] for p in picks))
                    texts += [texts[0]] * 2  # ưu tiên kết quả bỏ phiếu
                    options += [options[0]] * 2
                    break
        numeric = [bool(WELL_FORMED_NUMBER.match(t)) for t in texts]
        count = Counter(t for t in texts if t)
        sure = [float(np.mean([w.get("conf", 0) for w in o])) if o else 0.0 for o in options]
        best = max(range(len(texts)), key=lambda i: (bool(texts[i]), count[texts[i]], numeric[i], sure[i]))
        chosen = options[best]
        if any(numeric) and count[texts[best]] < 2:
            for w in chosen:
                w["doubt"] = True
        if k in latin_reads:
            chosen = merge_latin(chosen, options, latin_reads[k], crop, (ox, oy))
        result.append(chosen)
    match_column_words(result, pieces)
    return result


def bare(text):
    """Bỏ dấu tiếng Việt."""
    text = unicodedata.normalize("NFD", text.replace("đ", "d").replace("Đ", "D"))
    return "".join(ch for ch in text if not unicodedata.combining(ch))


VIET_LETTERS = set("aàáảãạăằắẳẵặâầấẩẫậbcdđeèéẻẽẹêềếểễệghiìíỉĩịklmnoòóỏõọôồốổỗộơờớởỡợpqrstuùúủũụưừứửữựvxyỳýỷỹỵ.,;:()")


def fix_row_numbers(result, pieces, ks):
    """Tách cột đầu thành từng bảng (gặp tiêu đề hoặc khoảng cách lớn) rồi sửa số thứ tự trong từng bảng."""
    ks = sorted(ks, key=lambda k: pieces[k][2])
    steps = [pieces[b][2] - pieces[a][2] for a, b in zip(ks, ks[1:])]
    if not steps:
        return
    usual, group = float(np.median(steps)), []
    for i, k in enumerate(ks):
        text = "".join(w["text"] for w in result[k])
        title = len(text) > 2 and not re.search(r"\d", text)
        if group and (title or steps[i - 1] > 1.8 * usual):
            _fix_row_numbers(result, group)
            group = []
        if not title:
            group.append(k)
    _fix_row_numbers(result, group)


def _fix_row_numbers(result, ks):
    """Cột số thứ tự 1, 2, 3...: ô đọc lệch mà các ô hai bên đều đúng thứ tự thì lấy đúng số còn thiếu."""
    ks = [k for k in ks if len(result[k]) == 1]
    values = [int(result[k][0]["text"]) if re.fullmatch(r"\d{1,4}", result[k][0]["text"]) else None for k in ks]
    offsets = [v - i if v is not None else None for i, v in enumerate(values)]
    if len(ks) < 6 or Counter(o for o in offsets if o is not None).most_common(1)[0][1] < 0.5 * len(ks):
        return
    main = {o for o, n in Counter(o for o in offsets if o is not None).items() if n >= 3}
    for i, k in enumerate(ks):
        before = [o for o in offsets[:i] if o in main][-2:]
        after = [o for o in offsets[i + 1:] if o in main][:2]
        near = before[-1:] + after[:1] if before and after else before or after
        if len(near) == 2 and near[0] == near[1]:
            w = result[k][0]
            if near[0] + i < 1 or not (re.search(r"\d", w["text"]) or len(w["text"]) <= 2):
                continue  # tiêu đề cột
            inside = bool(before and after)
            if offsets[i] != near[0] and not inside and not set(str(near[0] + i)) & set(w["text"]):
                continue  # đầu/cuối bảng chỉ được suy ra khi chữ đọc được có phần giống
            if offsets[i] != near[0] and (values[i] is None or offsets[i] not in main):
                w["text"], w["doubt"] = str(near[0] + i), False
            elif offsets[i] == near[0]:
                w["doubt"] = False


def merge_latin(chosen, options, latin, crop, offset):
    """Chọn từng chữ giữa bộ tiếng Việt và bộ tiếng Anh theo điểm tin cậy: chữ có dấu theo bộ Việt, mã và tên riêng theo bộ Anh."""
    def same(a, b):
        w = min(a[2], b[2]) - max(a[0], b[0])
        h = min(a[3], b[3]) - max(a[1], b[1])
        return w > 0.6 * max(a[2] - a[0], b[2] - b[0]) and h > 0.4 * min(a[3] - a[1], b[3] - b[1])

    def touches(a, b):
        return min(a[2], b[2]) - max(a[0], b[0]) > 2 and min(a[3], b[3]) - max(a[1], b[1]) > 0.3 * min(a[3] - a[1], b[3] - b[1])

    def score(reads, px):
        """{chữ: (điểm trung bình trên mọi lượt, số lượt)} tại một chỗ."""
        got = {}
        for r in reads:
            w = next((w for w in r if same(w["px"], px)), None)
            if w:
                total, n = got.get(w["text"], (0.0, 0))
                got[w["text"]] = (total + w.get("conf", 0) / len(reads), n + 1)
        return got

    latin = [[dict(w) for w in tidy_cell(r)] for r in latin]
    for r in latin:
        for w in r:
            fix_letter_one(w, crop, offset)
    viet = options[-3:] if len(options) > 3 else options
    out = []
    for w in chosen:
        eng = score(latin, w["px"])
        if eng:
            text, (points, n) = max(eng.items(), key=lambda e: e[1])
            own = score(viet, w["px"])
            mine = own.get(w["text"], (0.0, 1))
            accented = bare(w["text"]) != w["text"]
            if text.isascii() and n >= 2:
                w = {**w, "latin": text}
            bonus = 20 if any(ch.isdigit() for ch in text) else 0  # mã có số: bộ Anh đáng tin hơn
            viet_word = accented and set(w["text"].lower()) <= VIET_LETTERS
            if text != w["text"] and text.isascii() and n >= 2 and points + bonus > mine[0] + (15 if mine[1] >= 2 else 0) and not viet_word:
                w = {**w, "text": text}
        out.append(w)
    for w in max(latin, key=lambda r: sum(x.get("conf", 0) for x in r), default=[]):  # chữ bộ Việt bỏ sót hẳn
        if not any(touches(w["px"], o["px"]) for o in out) and any(ch.isalnum() for ch in w["text"]) and w["text"].isascii():
            points, n = score(latin, w["px"]).get(w["text"], (0, 0))
            if n >= 2 and points >= 55:
                out.append(w)
    return out


def reading_order(words):
    items = [{"text": w["text"], "x0": w["px"][0], "top": w["px"][1], "x1": w["px"][2], "bottom": w["px"][3], "src": w} for w in words]
    return [[w["src"] for seg in l["segments"] for w in seg] for l in group_lines(items)] if items else []


def match_repeated_phrases(words_of_cells):
    """Ghi chú lặp đi lặp lại trong một cột ("chú Dũng"): cùng chữ không dấu, cùng chữ kế bên thì theo dạng gặp nhiều nhất."""
    for side in (1, -1):
        groups = {}
        for words in words_of_cells:
            for i, w in enumerate(words):
                j = i + side
                if 0 <= j < len(words) and w["text"].isalpha() and len(w["text"]) > 1:
                    groups.setdefault((bare(w["text"]).lower(), bare(words[j]["text"]).lower()), []).append(w)
        for group in groups.values():
            forms = Counter(w["text"] for w in group)
            good, n = forms.most_common(1)[0]
            if n >= 3 and n >= 3 * (len(group) - n):
                for w in group:
                    if w["text"].lower() != good.lower():
                        w["text"] = good


def match_column_words(result, pieces):
    """Trong một cột, chữ lặp lại nhiều lần (Starmaya, kg...) là chuẩn để sửa ô đọc lệch một hai nét.
    Không đụng tới chữ có số, trừ nhầm I/l với số 1 (THAI trong cột toàn THA1)."""
    columns = []
    for k, (crop, ox, oy) in enumerate(pieces):
        col = next((c for c in columns if abs(c[0] - ox) <= 12 and abs(c[1] - ox - crop.shape[1]) <= 12), None)
        if col is None:
            col = [ox, ox + crop.shape[1], []]
            columns.append(col)
        col[2].append(k)
    ones = str.maketrans("Il|L", "1111")
    left = min((c[0] for c in columns), default=0)
    for x, _, ks in columns:
        if x <= left + 12:
            fix_row_numbers(result, pieces, ks)
        match_repeated_phrases([[w for seg in reading_order(result[k]) for w in seg] for k in ks])
        shapes = {}  # THAI, THAL, THA1 trong cùng cột là một mã
        for k in ks:
            for w in result[k]:
                code = next((t for t in (bare(w["text"]), w.get("latin", "")) if re.fullmatch(r"[A-Z]{1,4}[Il|L1]", t)), None)
                if code:
                    shapes.setdefault(code.translate(ones), []).append(w)
        for code, words in shapes.items():
            if 6 * sum(w["text"] == code for w in words) >= len(words) > 2:
                for w in words:
                    w["text"] = code
        def core(w):
            return w["text"].rstrip(".,:;")

        seen = Counter(core(w) for k in ks for w in result[k])
        for k in ks:
            for w in result[k]:
                text, n = core(w), seen[core(w)]
                tail = w["text"][len(text):].replace(";", ":")
                latin = w.get("latin", text)
                if latin != text and seen[latin] >= 4 and seen[latin] >= 4 * n:
                    w["text"] = latin + tail  # "kỹ" trong cột toàn "kg", bộ tiếng Anh cũng đọc là kg
                    continue
                if any(ch.isdigit() for ch in text) or n > 2:
                    continue
                for good, m in seen.most_common():
                    if m < 4 or m < 4 * n or good == text:
                        break
                    if good.translate(ones) == text.translate(ones) and re.search(r"\d", good):
                        w["text"] = good + tail
                        break
                    if len(good) < 5 or not good.isalpha() or not good.isascii() or abs(len(good) - len(text)) > 1:
                        continue
                    if difflib.SequenceMatcher(None, good, text).ratio() >= 0.75 and w.get("conf", 0) < 85:
                        w["text"] = good + tail
                        break


def text_rows(crop):
    """Khoảng hàng có chữ trong ô cao (hơn 3 dòng); ô thường giữ nguyên."""
    h = crop.shape[0]
    if h < 200:
        return 0, h
    rows = [(c[1], c[3]) for c in components(crop < 140) if c[3] - c[1] >= 14 and c[4] >= 30 and c[2] - c[0] >= 3]
    if not rows:
        return 0, 0
    return max(0, min(r[0] for r in rows) - 20), min(h, max(r[1] for r in rows) + 20)


def photo_page_words(img):
    """Chữ ngoài bảng của ảnh chụp: đọc ở cỡ gọn, bù những chữ bị sót bằng lần đọc ở cỡ lớn, thêm lại dấu chấm đầu dòng."""
    raw_reads = list(OCR_POOL.map(lambda sc: scaled_words(img, sc, 3, min_conf=5), (0.75, 0.5, 1.0)))
    reads = [[w for w in r if w["conf"] >= 30] for r in raw_reads]

    def same_place(a, b):
        w = min(a[2], b[2]) - max(a[0], b[0])
        h = min(a[3], b[3]) - max(a[1], b[1])
        return w > 0.6 * max(a[2] - a[0], b[2] - b[0]) and h > 0.4 * min(a[3] - a[1], b[3] - b[1])

    def touches(a, b):
        return min(a[2], b[2]) - max(a[0], b[0]) > 0 and min(a[3], b[3]) - max(a[1], b[1]) > 0.2 * min(a[3] - a[1], b[3] - b[1])

    # mã dài (mã tra cứu, mã cơ quan thuế, địa chỉ web) hay bị chấm điểm thấp: giữ bản đọc khá nhất và đánh dấu để dò
    long_codes = [w for r in raw_reads for w in r if 5 <= w["conf"] < 30 and len(w["text"]) >= 10
                  and sum(ch.isalnum() for ch in w["text"]) >= 0.75 * len(w["text"]) and re.search(r"\d|/", w["text"])]
    words = []
    for i, read in enumerate(reads):
        for w in read:
            if any(touches(w["px"], o["px"]) for o in words):
                continue
            votes = [w] + [next((o for o in other if same_place(w["px"], o["px"])), None) for j, other in enumerate(reads) if j != i]
            votes = [v for v in votes if v]
            if len(votes) == 1 and w["conf"] < 60 and len(w["text"]) < 12:
                continue  # chỉ một lần đọc thấy và không chắc: vết bẩn
            score = {}
            for v in votes:
                score[v["text"]] = score.get(v["text"], 0) + v["conf"]
            digits = {v["text"] for v in votes if is_ocr_number(v["text"])}
            words.append({**w, "text": max(score, key=score.get), "doubt": len(digits) > 1 or (len(votes) == 1 and w["conf"] < 60)})
    for w in sorted(long_codes, key=lambda w: -w["conf"]):
        if not any(touches(w["px"], o["px"]) for o in words):
            words.append({**w, "doubt": True})
    if not words:
        return words
    em = float(np.median([w["px"][3] - w["px"][1] for w in words]))
    items = [{"text": w["text"], "x0": w["px"][0], "top": w["px"][1], "x1": w["px"][2], "bottom": w["px"][3], "src": w} for w in words]
    drop, extra = set(), []
    for line in group_lines(items):
        ws = [w for seg in line["segments"] for w in seg]
        while len(ws) > 1 and not any(ch.isalnum() for ch in ws[0]["text"]) and ws[0]["text"] not in ("-", "–", "+"):
            drop.add(id(ws.pop(0)["src"]))  # dấu chấm đầu dòng / vết bẩn đọc thành ký hiệu lạ
        while len(ws) > 1 and len(ws[0]["text"]) <= 2 and not ws[0]["text"][0].isdigit() and ws[1]["x0"] - ws[0]["x1"] > 0.4 * em:
            head = img[ws[0]["top"]:ws[0]["bottom"], ws[0]["x0"]:ws[0]["x1"]] < 140
            if np.count_nonzero(head.any(axis=1)) > 0.6 * em:
                break  # chữ thật (I., A.)
            drop.add(id(ws.pop(0)["src"]))
        for w, after in zip(ws, ws[1:]):
            if w["text"] == "Hanh" and after["text"].startswith("phúc"):
                w["src"]["text"] = w["text"] = "Hạnh"  # quốc hiệu: dấu nặng dính vào gạch chân
        first = ws[0]
        if len(ws) > 1 and re.fullmatch(r"[ILH]{1,3}\.?", first["text"]) and ws[1]["text"].isupper() and len(ws[1]["text"]) > 1:
            first["src"]["text"] = first["text"].replace("H", "II").replace("L", "I")  # số La Mã đầu mục: IH. -> III.
        for w in ws:  # hai chữ dính liền (ánNong) mà trên ảnh có khoảng trống ở giữa
            for cut in re.finditer(r"(?<=[^\W\d_])(?=[^\W\d_])", w["text"]):
                if w["text"][cut.start() - 1].islower() and w["text"][cut.start()].isupper():
                    k, px = cut.start(), w["src"]["px"]
                    blank = np.nonzero(~(img[px[1]:px[3], px[0]:px[2]] < 140).any(axis=0))[0]
                    gaps = np.split(blank, np.nonzero(np.diff(blank) > 1)[0] + 1) if len(blank) else []
                    widest = max((g for g in gaps if g[0] > 0 and g[-1] < px[2] - px[0] - 1), key=len, default=[])
                    if len(widest) >= 0.12 * em:
                        tail = {**w["src"], "text": w["text"][k:], "px": (px[0] + int(widest[-1]), px[1], px[2], px[3])}
                        w["src"].update(text=w["text"][:k], px=(px[0], px[1], px[0] + int(widest[0]), px[3]))
                        extra.append(tail)
                    break
        x1 = int(first["x0"] - 0.25 * em)
        x0 = max(0, int(first["x0"] - 2.5 * em))
        y0, y1 = max(0, int(first["top"] - 0.1 * em)), int(first["bottom"] + 0.1 * em)
        if x1 - x0 < em or not first["text"][0].isalnum():
            continue
        ys, xs = np.nonzero(img[y0:y1, x0:x1] < 140)
        if not len(ys):
            continue
        bw, bh = np.ptp(xs) + 1, np.ptp(ys) + 1
        if 0.12 * em <= bh <= 0.45 * em and 0.6 <= bw / bh <= 1.7 and len(ys) >= 0.6 * bw * bh:
            src = first["src"]
            src["text"] = "• " + src["text"]
            src["px"] = (int(x0 + xs.min()), *src["px"][1:])
    return [w for w in words if id(w) not in drop] + extra


def ocr_words(clean, cells_px, photo=False, full=None):
    """Chữ ngoài bảng: OCR cả trang 1 lần. Chữ trong bảng: ghép tất cả ô thành 1 ảnh dọc
    rồi OCR 1 lần (nhanh hơn rất nhiều so với gọi OCR cho từng ô, mà vẫn chính xác)."""

    def in_cell(b):
        cx, cy = (b[0] + b[2]) / 2, (b[1] + b[3]) / 2
        return any(x0 <= cx <= x1 and y0 <= cy <= y1 for x0, y0, x1, y1 in cells_px)

    h_img, w_img = clean.shape[:2]
    page_mask = clean.copy() if full is None else full.copy()
    for x0, y0, x1, y1 in cells_px:
        pad = 0 if full is None else 8  # ảnh còn nguyên đường kẻ (để giữ dấu nặng trên chữ gạch chân) nên che rộng hơn
        page_mask[max(0, y0 - pad):min(h_img, y1 + pad), max(0, x0 - pad):min(w_img, x1 + pad)] = 255  # che vùng bảng khi OCR cả trang
    raw = [] if photo else [w for w in tesseract_words(page_mask, 3) if not in_cell(w["px"])]
    pieces, gap = [], 30
    for x0, y0, x1, y1 in cells_px:
        cy0, cy1 = max(0, y0 + 3), min(h_img, y1 - 2)
        cx0, cx1 = max(0, x0 + 3), min(w_img, x1 - 2)
        if cy1 <= cy0 or cx1 <= cx0:
            continue
        crop = clean[cy0:cy1, cx0:cx1]
        dash = is_dash_cell(crop) if photo and crop.size else None
        if dash:
            raw.append({"text": "-", "px": (dash[0] + cx0, dash[1] + cy0, dash[2] + cx0, dash[3] + cy0)})
            continue
        if crop.size and photo:
            top, bottom = text_rows(crop)  # ô cao mà chỉ có một dòng chữ: cắt sát phần có chữ
            crop, cy0 = crop[top:bottom], cy0 + top
        if crop.size == 0 or (crop < 140).mean() < (0.0008 if photo else 0.003):
            continue
        pieces.append((crop, cx0, cy0))
    if photo:
        first = start_photo_cells(pieces)
        page_words = [w for w in photo_page_words(page_mask) if not in_cell(w["px"])] if (page_mask < 140).any() else []
        verify_numbers(clean, page_words)  # số trong bảng có cách đối chiếu riêng (settle_numbers)
        raw = page_words + raw
        for words in photo_cell_words(pieces, first):
            raw += words
    elif pieces:
        width = max(p[0].shape[1] for p in pieces) + 2 * gap
        # chia thành nhiều ảnh nếu bảng quá dài
        batch, height = [], 0
        batches = []
        for p in pieces:
            if height + p[0].shape[0] + gap > 20000 and batch:
                batches.append(batch)
                batch, height = [], 0
            batch.append(p)
            height += p[0].shape[0] + gap
        batches.append(batch)
        for batch in batches:
            total_h = sum(p[0].shape[0] + gap for p in batch) + gap
            canvas = np.full((total_h, width), 255, np.uint8)
            spans, y = [], gap
            for crop, ox, oy in batch:
                h, w = crop.shape
                canvas[y:y + h, gap:gap + w] = crop
                spans.append((y, y + h, ox - gap, oy - y))
                y += h + gap
            got_rows = {}
            for wd in tesseract_words(canvas, 6, min_conf=25):
                cy = (wd["px"][1] + wd["px"][3]) / 2
                for k, (top, bottom, dx, dy) in enumerate(spans):
                    if top - gap / 2 <= cy <= bottom + gap / 2:
                        got_rows.setdefault(k, []).append((wd["px"][1] - top, wd["px"][3] - top))
                        a, b, c, d = wd["px"]
                        raw.append({**wd, "px": (a + dx, b + dy, c + dx, d + dy)})
                        break
            # Dòng có mực mà không đọc ra chữ nào (kể cả 1 dòng giữa ô nhiều dòng) -> cắt riêng dòng đó đọc lại
            for k, (crop, ox, oy) in enumerate(batch):
                for r0, r1 in ink_rows(crop):
                    if any(min(r1, b) - max(r0, a) > 0.3 * (r1 - r0) for a, b in got_rows.get(k, [])):
                        continue
                    y0 = max(0, r0 - 4)
                    strip = crop[y0:r1 + 4]
                    single = np.pad(np.where(strip > 170, 255, strip).astype(np.uint8), gap, constant_values=255)
                    for wd in tesseract_words(single, 6, min_conf=25):
                        a, b, c, d = wd["px"]
                        dx, dy = ox - gap, oy + y0 - gap
                        raw.append({**wd, "px": (a + dx, b + dy, c + dx, d + dy)})
    DIGITS.letters.process(clean, raw)
    if not photo:
        verify_numbers(clean, raw)
    return raw


# ============================================================================
# Phân tích 1 trang -> dữ liệu dùng chung cho cả 2 kiểu xuất
# ============================================================================
# Câu mẫu luôn viết giống nhau trong biên bản, hợp đồng, hóa đơn: OCR sai dấu/sai một hai nét thì đưa về đúng câu
SET_PHRASES = [p.split() for p in (
    "cộng hòa xã hội chủ nghĩa việt nam", "độc lập - tự do - hạnh phúc", "biên bản bàn giao", "biên bản nghiệm thu",
    "đại diện bên giao", "đại diện bên nhận", "đại diện bên mua", "đại diện bên bán", "công ty cổ phần", "công ty tnhh",
    "hóa đơn giá trị gia tăng", "hai bên cùng thống nhất", "bên giao đã giao", "bên nhận đã đồng ý nhận đầy đủ số lượng",
    "có giá trị pháp lý như nhau", "được lập thành", "ghi trong danh mục trên", "bàn giao số lượng", "tổng cộng",
    "cà phê", "số lượng", "khối lượng", "đơn vị", "đơn giá", "thành tiền", "chức vụ", "thủ kho", "ghi chú", "đặc sản",
    "đủ mẫu", "gửi kèm", "không đủ")]


def fix_set_phrases(words):
    """Câu dài (từ 3 chữ) cho phép sai vài nét; cụm hai chữ chỉ sửa dấu khi phần không dấu trùng khít.
    Câu giống nhất được chọn trước, và từng chữ cũng phải giống, để "bên nhận" không bị kéo thành "bên giao"."""
    def alike(a, b):
        return 1.0 if a == b else difflib.SequenceMatcher(None, a, b).ratio()

    for line in group_lines(words):
        for seg in line["segments"]:
            cores = [w["text"].strip(".,:;'") for w in seg]
            plain = [bare(c).lower() for c in cores]
            found = []
            for phrase in SET_PHRASES:
                n, want = len(phrase), [bare(p) for p in phrase]
                for i in range(len(seg) - n + 1):
                    got = plain[i:i + n]
                    if any(ch.isdigit() for t in got for ch in t) or (n < 3 and got != want):
                        continue
                    score = alike(" ".join(got), " ".join(want))
                    if score >= 0.85 and all(alike(a, b) >= 0.6 for a, b in zip(got, want)):
                        found.append((-score, -n, i, phrase))
            used = set()
            for _, n, i, phrase in sorted(found):
                if used & set(range(i, i - n)):
                    continue
                used |= set(range(i, i - n))
                for k, good in zip(range(i, i - n), phrase):
                    core = cores[k]
                    if core and core.lower() != good:
                        good = good.upper() if core.isupper() and len(core) > 1 else good.capitalize() if core[0].isupper() else good
                        seg[k]["text"] = seg[k]["text"].replace(core, good)


def drop_scanner_mark(words, width, height):
    """Bỏ nhãn "Scanned with CamScanner" ở góc dưới trang: không thuộc tài liệu và làm bảng qua trang không nối được."""
    mark = [w for w in words if w["top"] > 0.85 * height and re.search(r"camsc|scann(er|ed)|^canned|^nned$", w["text"], re.I)]
    if not mark:
        return words
    x0, y0, y1 = min(w["x0"] for w in mark) - 45, min(w["top"] for w in mark) - 22, max(w["bottom"] for w in mark) + 28
    if x0 < 0.3 * width and len(mark) < 2:
        return words
    return [w for w in words if not (w["x0"] >= x0 and w["top"] >= y0 and w["bottom"] <= y1)]


# ============================================================================
# BÁO CÁO TÀI CHÍNH: bảng số không có đường kẻ, trang nằm ngang, đối chiếu phép cộng
# ============================================================================
# ============================================================================
# Báo cáo tài chính: bảng số không kẻ khung (chỉ có các cột số thẳng mép phải)
# ============================================================================
BIG_NUMBER = re.compile(r"^[(\[{]?-?\d{1,3}([.,:;]?\d{3})+[)\]}]?[.,]?$")
DATE_LIKE = re.compile(r"\d{1,2}/\d{1,2}/\d{2,4}|/20\d\d")
FIN_WHITELIST = "-c tessedit_char_whitelist=0123456789.,()%-"


def fin_number(text):
    """Chữ OCR của một ô số -> (dạng chuẩn 1.234.567 | (1.234.567) | 12,34%, trọng số) hoặc (None, 0)."""
    t = text.replace(" ", "").strip("'`\"“”‘’|_*~")
    if t in ("-", "–", "—"):
        return "-", 0.6
    m = re.fullmatch(r"(\d{1,3})[.,](\d{1,2})%", t) or re.fullmatch(r"(\d{1,3})()%", t)
    if m:
        return m.group(1) + ("," + m.group(2) if m.group(2) else "") + "%", 1.0
    m = re.fullmatch(r"(\d{1,3})[.,](\d{2})\.?", t)
    if m:
        return m.group(1) + "," + m.group(2), 0.5
    neg = t[:1] in "([{" or t[-1:] in ")]}"
    both = t[:1] in "([{" and t[-1:] in ")]}"
    core = t.strip("()[]{}").rstrip(".,-").lstrip(".,-")
    if re.fullmatch(r"\d{1,3}([.,:;]\d{3})+", core):
        weight = 1.0 if both or not neg else 0.8
    elif re.fullmatch(r"[\d.,:;]+", core) and sum(ch.isdigit() for ch in core) >= 4 and len(re.findall(r"[.,:;]", core)) <= 3:
        weight = 0.35  # sót hoặc lệch dấu phân cách
    elif re.fullmatch(r"\d{1,3}", core):
        weight = 0.6
    else:
        return None, 0.0
    digits = re.sub(r"\D", "", core)
    if len(digits) > 1 and digits[0] == "0":
        return None, 0.0
    grouped = f"{int(digits):,}".replace(",", ".")
    return (f"({grouped})" if neg else grouped), weight


def fin_value(text):
    """Dạng chuẩn -> số (None nếu là phần trăm / trống)."""
    if text == "-":
        return 0
    if not text or "%" in text or "," in text:
        return None
    v = int(re.sub(r"\D", "", text))
    return -v if text[0] == "(" else v


def _near_groups(values, tol):
    groups = []
    for v in sorted(values):
        if groups and v - groups[-1][-1] <= tol:
            groups[-1].append(v)
        else:
            groups.append([v])
    return groups


def find_number_blocks(words, tables_px):
    """Tìm các bảng số không kẻ khung. words: chữ OCR (tọa độ điểm ảnh). Trả về [{"cols", "rows", "head", "top", "bottom", "h"}]."""
    items = [{"text": w["text"], "x0": w["px"][0], "top": w["px"][1], "x1": w["px"][2], "bottom": w["px"][3]} for w in words]
    items = [w for w in items if not any(t[0] <= (w["x0"] + w["x1"]) / 2 <= t[2] and t[1] <= (w["top"] + w["bottom"]) / 2 <= t[3] for t in tables_px)]
    percent = {id(w) for w in items if re.fullmatch(r"\d{1,3}[.,]\d{1,2}%", w["text"])}
    big = [w for w in items if BIG_NUMBER.match(w["text"]) and re.search(r"[.,:;]\d{3}|\d{5}", w["text"])
           and not re.match(r"\W*\d{1,2}\D\d{1,2}\D20\d\d\b", w["text"])]
    if len(big) < 4:
        return []
    h = float(np.median([w["bottom"] - w["top"] for w in big]))
    ids = {id(w) for w in big} | percent
    left = min(w["x0"] for w in items)
    lines = []
    for l in group_lines(items):
        ws = [w for s in l["segments"] for w in s]
        nums = [w for w in ws if id(w) in ids]
        # số nằm trong câu văn không phải là số của bảng: phải đứng riêng một cụm hoặc sát mép cột
        alone = [w for s in l["segments"] for w in s if id(w) in ids and sum(any(c.isalpha() for c in o["text"]) for o in s) <= 1]
        rest = [w for w in ws if id(w) not in ids and any(ch.isalpha() for ch in w["text"])]
        lines.append({"ty": float(np.median([(w["top"] + w["bottom"]) / 2 for w in rest])) if rest else None,
                      "y": float(np.median([(w["top"] + w["bottom"]) / 2 for w in (nums or ws)])), "ws": ws, "segs": l["segments"], "nums": alone})
    right_edges = [w["x1"] for l in lines for w in l["nums"]]
    if len(right_edges) < 4:
        return []
    blocks, cur = [], None

    def close():
        nonlocal cur
        if cur and sum(len(l["nums"]) for l in cur["lines"]) >= 3:
            blocks.append(cur)
        cur = None

    first_col = min((w["x0"] for l in lines for w in l["nums"]))
    pending = []  # các dòng chưa thuộc bảng nào: có thể là tiêu đề cột
    for l in lines:
        area = [s for s in l["segs"] if (s[0]["x0"] + s[-1]["x1"]) / 2 > first_col]
        if l["nums"]:
            if cur and l["y"] - cur["last"] > 7 * h:
                close()
            if cur is None:
                cur = {"lines": [], "head": pending[-6:], "last": l["y"]}
            if not cur["lines"] and pending and l["y"] - pending[-1]["y"] < 2.4 * h and pending[-1]["ws"][-1]["x1"] < l["nums"][0]["x0"] and re.match(r"[a-zà-ỹđ(]", l["ws"][0]["text"]) and l["ws"][0]["x0"] < left + 6 * h:
                cur["lines"].append(pending[-1])  # nửa đầu của nhãn dòng thứ nhất
            cur["lines"].append(l)
            cur["last"] = l["y"]
            pending = []
            continue
        text = " ".join(w["text"] for w in l["ws"])
        prose = any(s[-1]["x1"] - s[0]["x0"] > 0.6 * (max(right_edges) - left) and s[-1]["x1"] > first_col + 2 * h for s in l["segs"])
        heads = bool(DATE_LIKE.search(text)) and bool(area)
        if cur and (prose or heads):
            close()
        if cur:
            cur["lines"].append(l)
        pending.append(l)
    close()
    out = []
    for b in blocks:
        tail = None
        while b["lines"] and not b["lines"][-1]["nums"]:
            tail = b["lines"].pop()
        if tail and tail["y"] - b["lines"][-1]["y"] < 2.2 * h and re.match(r"[a-zà-ỹđ(]", tail["ws"][0]["text"]) and tail["ws"][0]["x1"] < b["lines"][-1]["nums"][0]["x0"]:
            b["lines"].append(tail)  # nửa sau của nhãn dòng cuối
        nums = [w for l in b["lines"] for w in l["nums"]]
        groups = _near_groups([w["x1"] for w in nums], 0.75 * h)
        n_rows = sum(bool(l["nums"]) for l in b["lines"])
        # cột số đầu tiên dính liền với nhãn ("Số dư đầu kỳ 70.213.619"): số cuối cụm, thẳng mép phải với nhau
        lo = min(w["x0"] for w in nums)
        stuck = [(l, s[-1]) for l in b["lines"] if l["nums"] for s in l["segs"] if len(s) > 1 and s[-1]["x1"] < lo and re.search(r"\d{1,3}(?:\.\d{3})+$", s[-1]["text"])]
        for g in _near_groups([w["x1"] for _, w in stuck], 0.75 * h):
            if len(g) >= 3:
                for l, w in stuck:
                    if g[0] <= w["x1"] <= g[-1]:
                        l["nums"].append(w)
                nums = [w for l in b["lines"] for w in l["nums"]]
                groups = _near_groups([w["x1"] for w in nums], 0.75 * h)
        cols = []
        for g in groups:
            mine = [w for w in nums if g[0] <= w["x1"] <= g[-1]]
            if len(mine) >= 2 or n_rows <= 3:
                cols.append([min(w["x0"] for w in mine), max(w["x1"] for w in mine)])
        merged = []
        for c in cols:  # hai nhóm chồng nhau là một cột (số âm có ngoặc thò ra)
            if merged and c[0] < merged[-1][1] - 0.2 * h:
                merged[-1] = [min(merged[-1][0], c[0]), max(merged[-1][1], c[1])]
            else:
                merged.append(c)
        if not merged:
            continue
        for l in b["lines"]:  # dòng chỉ có số nhỏ (317, 49,50%, dấu gạch) nhưng nằm đúng cột số
            if not l["nums"]:
                small = [w for w in l["ws"] if re.fullmatch(r"[(]?\d{1,3}(?:[.,]\d{1,2})?%?[)]?|[-–—]", w["text"])
                         and any(c[0] - h <= w["x0"] and abs(w["x1"] - c[1]) < 1.2 * h for c in merged)]
                if len(small) >= 2 or small and len(merged) == 1:
                    l["nums"] = small
                    l["y"] = float(np.median([(w["top"] + w["bottom"]) / 2 for w in small]))
        width = float(np.median([c[1] - c[0] for c in merged]))
        lone = [w for l in b["lines"] for w in l["ws"] if re.fullmatch(r"[-–—_]", w["text"]) and w["x0"] > left + 8 * h
                and not any(c[0] - 0.6 * h < (w["x0"] + w["x1"]) / 2 < c[1] + 0.6 * h for c in merged)]
        for g in _near_groups([(w["x0"] + w["x1"]) / 2 for w in lone], 0.6 * h):  # cột toàn dấu gạch, hoặc gần hết là dấu gạch
            mid = float(np.median(g))
            span = [mid - width / 2, mid + width / 2]
            for w in (w for l in b["lines"] for w in l["ws"]):
                if sum(ch.isdigit() for ch in w["text"]) >= 4 and w["x0"] < mid < w["x1"] and w["x1"] - w["x0"] < 1.6 * width:
                    span = [min(span[0], w["x0"]), max(span[1], w["x1"])]
            if len(g) >= 3 and not any(span[0] < c[1] and span[1] > c[0] for c in merged) and not any(
                    sum(ch.isalpha() for ch in w["text"]) >= 2 and sum(ch.isdigit() for ch in w["text"]) < 4 and w["x0"] < span[1] and w["x1"] > span[0] for l in b["lines"] if l["nums"] for w in l["ws"]):
                merged.append(span)
        merged.sort()
        rows = [float(np.median(g)) for g in _near_groups([l["y"] for l in b["lines"] if l["nums"]], 0.35 * h)]
        out.append({"cols": merged, "rows": rows, "lines": b["lines"], "head": b["head"], "h": h})
    return out


GOOD_DATE = re.compile(r"(?:0[1-9]|[12]\d|3[01])/(?:0[1-9]|1[0-2])/20[0-4]\d")


def head_segments(b, height):
    """Các cụm chữ làm tiêu đề cột nằm ngay trên hàng số đầu tiên, kèm danh sách cột mà nó phủ."""
    cols, h, out = b["cols"], b["h"], []
    mids = [cols[0][0] - 1.5 * h] + [(a[1] + c[0]) / 2 for a, c in zip(cols, cols[1:])] + [cols[-1][1] + 2.5 * h]
    y = b["rows"][0]
    for l in reversed(b["head"]):
        text = " ".join(w["text"] for w in l["ws"])
        segs = [s for s in l["segs"] if (s[0]["x0"] + s[-1]["x1"]) / 2 > mids[0]]
        if y - l["y"] > 4.5 * h or re.search(r"[đd][ơo]n v[ịi]|tri[ệe]u", text, re.I):
            break
        if re.search(r"bao cao tai chinh|giua nien do|quy .{0,6}nam 20\d\d$", bare(text).lower()) and not DATE_LIKE.search(text) or re.match(r"\W*(\d{1,2}(\.\d+)*|[IVX]+)\s*[.)]\s*\D", text):
            break
        segs = [s for s in segs if s[0]["x0"] > b["left"] + 0.5 * (mids[0] - b["left"])]
        if not segs:
            y = l["y"]
            continue
        # một dòng OCR dính nhiều cột: tách theo ranh giới cột
        pieces = []
        for s in segs:
            part = [s[0]]
            for a, w in zip(s, s[1:]):
                if any(a["x1"] <= m + 6 and w["x0"] >= m - 6 for m in mids[1:-1]) and w["x0"] - a["x1"] > 0.25 * h:
                    pieces.append(part)
                    part = [w]
                else:
                    part.append(w)
            pieces.append(part)
        for s in pieces:
            x0, x1 = s[0]["x0"], s[-1]["x1"]
            cover = [j for j in range(len(cols)) if min(x1, mids[j + 1]) - max(x0, mids[j]) > 0.3 * min(x1 - x0, mids[j + 1] - mids[j])]
            words = " ".join(w["text"] for w in s)
            if cover and sum(ch.isalnum() for ch in words) >= 2:
                out.append({"px": (x0, min(w["top"] for w in s), x1, max(w["bottom"] for w in s)), "cols": cover, "text": words, "y": l["y"]})
        y = l["y"]
    return sorted(out, key=lambda s: s["y"])


def fill_given_words(blocks, words):
    items = [{"text": w["text"], "x0": w["px"][0], "top": w["px"][1], "x1": w["px"][2], "bottom": w["px"][3], "conf": 100, "px": w["px"]} for w in words]
    for b in blocks:
        h, cols = b["h"], b["cols"]
        for r in b["table"]:
            row = sorted((w for w in items if abs((w["top"] + w["bottom"]) / 2 - r["y"]) < 0.5 * h), key=lambda w: w["x0"])
            r["label"] = [w for w in row if (w["x0"] + w["x1"]) / 2 < b["text_end"] and w["x0"] >= b["left"] - 2]
            if b["note"]:
                r["note"] = next((w["text"] for w in row if b["note"][0] <= (w["x0"] + w["x1"]) / 2 <= b["note"][1] and re.fullmatch(r"[\w.()]{1,6}", w["text"])), "")
            for j, (x0, x1) in enumerate(cols):
                text = "".join(w["text"] for w in row if x0 - 0.8 * h <= (w["x0"] + w["x1"]) / 2 <= x1 + 0.5 * h)
                value = fin_number(text)[0] if text else None
                r["cells"][j] = {"text": value, "doubt": bool(text) and value is None, "alts": []} if text else None


def read_number_blocks(clean, words, tables_px, given=False):
    """Đọc kỹ các bảng số không kẻ khung: mỗi ô số, mỗi dòng chữ được cắt riêng và đọc nhiều lượt.
    given=True: PDF có sẵn chữ thật nên chỉ xếp chữ vào ô, không OCR."""
    blocks = find_number_blocks(words, tables_px)
    if not blocks:
        return []
    if given:
        clean = np.full((int(max(w["px"][3] for w in words)) + 50, int(max(w["px"][2] for w in words)) + 50), 255, np.uint8)
    H, W = clean.shape
    white = clean.copy()
    white[white > 190] = 255
    num_jobs, text_jobs, head_jobs = [], [], []

    def tidy_crop(img, x0, x1, y, up, down):
        """Cắt quanh một dòng và xóa mẩu chữ của dòng trên/dưới lẹm vào."""
        a, b = max(0, int(y - up)), min(H, int(y + down))
        x0, x1 = max(0, int(x0)), min(W, int(x1))
        crop = img[a:b, x0:x1].copy()
        if not crop.size:
            return None
        mid = y - a
        for cx0, cy0, cx1, cy1, n, _ in components(crop < 170):
            if (cy0 <= 1 and cy1 < mid - 2) or (cy1 >= crop.shape[0] - 1 and cy0 > mid + 4) or cx1 - cx0 > 60 and cy1 - cy0 < 0.35 * h:
                crop[cy0:cy1, cx0:cx1] = 255
        return (crop, x0, a) if (crop < 140).any() else None

    for b in blocks:
        h, cols = min(b["h"], 40), b["cols"]
        ys = sorted(set(b["rows"]) | {l["y"] for l in b["lines"]})
        merged = []
        for y in ys:  # dòng chữ và dòng số cùng hàng
            if merged and y - merged[-1][-1] <= 0.45 * h:
                merged[-1].append(y)
            else:
                merged.append([y])
        rows = []
        for g in merged:
            own = [r for r in b["rows"] if g[0] - 1 <= r <= g[-1] + 1]
            ty = [l["ty"] for l in b["lines"] if g[0] - 1 <= l["y"] <= g[-1] + 1 and l["ty"] is not None]
            y = own[0] if own else float(np.mean(g))
            rows.append({"y": y, "num": bool(own), "ty": ty[0] if own and ty and 0.2 * h < abs(ty[0] - y) < 1.2 * h else y})
        def column_ink(y):  # dòng chưa thấy số: nhìn mực trong từng cột (số bị OCR bỏ sót, dấu gạch)
            seen = 0
            for x0, x1 in cols:
                crop = white[max(0, int(y - 0.6 * h)):int(y + 0.6 * h), max(0, int(x0 - 0.4 * h)):int(x1 + 0.4 * h)]
                parts = [c for c in components(crop < 150) if abs((c[1] + c[3]) / 2 - 0.6 * h) < 0.3 * h] if crop.size else []
                digits = [c for c in parts if 0.4 * h < c[3] - c[1] < 1.1 * h and c[2] - c[0] < 1.2 * h]
                dash = [c for c in parts if c[3] - c[1] < 0.25 * h and 0.15 * h < c[2] - c[0] < 0.8 * h]
                seen += len(digits) >= 2 or len(parts) == len(dash) == 1
            return seen >= max(1, 0.5 * len(cols)) and (seen >= 2 or len(cols) == 1)

        dates = [(w["px"][1] + w["px"][3]) / 2 for w in words if GOOD_DATE.search(w["text"]) and w["px"][2] > cols[0][0]]
        if rows and rows[0]["num"] and any(abs(rows[0]["y"] - y) < 0.5 * h for y in dates):
            top = rows.pop(0)["y"]  # dòng tiêu đề có ngày tháng bị nhận nhầm là số
            b["rows"] = [y for y in b["rows"] if y > top + 2] or b["rows"]
            for l in group_lines([w for w in ({"text": w["text"], "x0": w["px"][0], "top": w["px"][1], "x1": w["px"][2], "bottom": w["px"][3]} for w in words) if abs((w["top"] + w["bottom"]) / 2 - top) < 0.6 * h]):
                b["head"] = b["head"] + [{"y": top, "ws": [w for g in l["segments"] for w in g], "segs": l["segments"], "nums": [], "ty": None}]
        for r in rows:
            if not r["num"] and not given and column_ink(r["y"]) and not any(abs(r["y"] - y) < 0.5 * h for y in dates):
                r["num"] = True
        b["table"] = rows
        first = cols[0][0] - 0.8 * h
        texts = [w for l in b["lines"] for w in l["ws"] if (w["x0"] + w["x1"]) / 2 < first]
        b["left"] = min((w["x0"] for w in texts), default=first) - 0.3 * h
        # cột "Thuyết minh": số một hai chữ số đứng riêng, thẳng cột, ngay trước cột số đầu
        small = [w for l in b["lines"] for s in l["segs"][1:] for w in s if len(s) == 1 and re.fullmatch(r"[\dlI\"]{1,2}", w["text"]) and w["x1"] < first
                 and w["x0"] > b["left"] + 0.45 * (first - b["left"])]
        near = max(_near_groups([(w["x0"] + w["x1"]) / 2 for w in small], 1.2 * h), key=len, default=[])
        if any(re.fullmatch(r"0\d", w["text"]) for w in small) or any(re.fullmatch(r"M[ãaáâ]", w["text"]) for l in b["head"] for w in l["ws"]):
            near = []  # đó là cột "Mã số", tách sau
        title = [] if not near and small else [w for l in b["head"] for w in l["ws"] if re.match(r"thuy[eếềểê]t|minh$", w["text"], re.I) and w["x0"] > b["left"] + 0.4 * (first - b["left"]) and w["x1"] < first + 2 * h]
        b["note"] = None
        if len(near) >= 2 or (near and title) or len(title) >= 2:
            mid = float(np.median(near)) if near else float(np.median([(w["x0"] + w["x1"]) / 2 for w in title]))
            b["note"] = (mid - 1.2 * h, mid + 1.2 * h)
        text_end = (b["note"][0] - 0.1 * h) if b["note"] else first
        for i, r in enumerate(rows):
            up = min(0.75 * h, (r["y"] - rows[i - 1]["y"]) * 0.62) if i else 0.75 * h
            down = min(0.75 * h, (rows[i + 1]["y"] - r["y"]) * 0.62) if i + 1 < len(rows) else 0.75 * h
            r["cells"] = [None] * len(cols)
            for j, (x0, x1) in enumerate(cols):
                lo = max(x0 - 0.8 * h, cols[j - 1][1] + 0.15 * h if j else 0)
                hi = min(x1 + 0.5 * h, cols[j + 1][0] - 0.1 * h if j + 1 < len(cols) else W)
                if r["num"]:
                    got = tidy_crop(white, lo, hi, r["y"], up, down)
                    raw = tidy_crop(clean, lo, hi, r["y"], up, down)
                    if got and raw:
                        num_jobs.append((r, j, got, raw))
            up, down = min(0.95 * h, up * 1.35), min(0.95 * h, down * 1.35)
            got = tidy_crop(white, b["left"], text_end, r["ty"], up, down)
            if got:
                text_jobs.append((r, "label", got))
            if b["note"] and r["num"]:
                got = tidy_crop(white, *b["note"], r["y"], up, down)
                if got:
                    text_jobs.append((r, "note", got))
        b["text_end"] = text_end
        b["heads"] = head_segments(b, H)
        for seg in b["heads"]:
            x0, y0, x1, y1 = seg["px"]
            pad = 0.35 * h
            crop = white[max(0, int(y0 - 0.3 * h)):int(y1 + 0.3 * h), max(0, int(x0 - pad)):int(x1 + pad)]
            if crop.size:
                head_jobs.append((seg, (crop, 0, 0)))
    if given:
        fill_given_words(blocks, words)
        return blocks
    eng = "eng" if has_english() else "vie"
    numbers = [n for n in num_jobs if not is_dash_cell(n[2][0])]
    for r, j, got, _ in num_jobs:
        if is_dash_cell(got[0]):
            r["cells"][j] = {"text": "-", "doubt": False, "alts": []}
    whites, raws = [n[2] for n in numbers], [n[3] for n in numbers]
    reads = [_start_cell_reads(whites, [(1.0, 0, FIN_WHITELIST), (0.75, 0, FIN_WHITELIST), (0.5, 0, FIN_WHITELIST), (1.0, 1.5, FIN_WHITELIST)], eng),
             _start_cell_reads(raws, [(1.0, 0, ""), (0.75, 0, "")], eng)] if numbers else []
    labels = [t for t in text_jobs if t[1] == "label"]
    notes = [t for t in text_jobs if t[1] == "note"]
    text_reads = _start_cell_reads([t[2] for t in labels], [(1.0, 0, ""), (0.75, 0, ""), (0.6, 0, ""), (0.75, 1.5, "")]) if labels else list
    note_reads = _start_cell_reads([t[2] for t in notes], [(1.0, 0, "-c tessedit_char_whitelist=0123456789"), (0.75, 0, "-c tessedit_char_whitelist=0123456789"), (0.75, 1.5, "-c tessedit_char_whitelist=0123456789")], eng) if notes else list
    head_reads = _start_cell_reads([j[1] for j in head_jobs], [(1.0, 0, ""), (0.75, 0, ""), (0.6, 0, "")]) if head_jobs else list
    results = [list(a) + list(b) for a, b in zip(*[r() for r in reads])] if reads else []
    for (r, j, got, _), cell in zip(numbers, results):
        r["cells"][j] = vote_number(cell)
        if r["cells"][j]["text"] is None:  # chỉ có một nét ngang nhỏ: dấu gạch "không phát sinh"
            marks = [c for c in components(got[0] < 170) if c[4] >= 12]
            if marks and all(c[3] - c[1] <= 14 and c[2] - c[0] <= 40 for c in marks) and len(marks) <= 2:
                r["cells"][j] = {"text": "-", "doubt": False, "alts": []}
        r["cells"][j]["px"] = (got[1], got[2], got[1] + got[0].shape[1], got[2] + got[0].shape[0])
    for (r, _, got), options in zip(labels, text_reads()):
        r["label"] = max(options, key=lambda o: sum(w["conf"] * len(w["text"]) for w in o) - 25 * sum(len(w["text"]) for w in o), default=[])
        r["options"] = options
    letters = lambda ws: sum(ch.isalpha() for w in ws or [] for ch in w["text"])
    wide = []
    for b in blocks:
        for k, r in enumerate(b["table"]):
            near = [o for o in b["table"][max(0, k - 1):k + 2] if not o["num"] and abs(o["y"] - r["y"]) < 1.3 * b["h"] and letters(o.get("label")) >= 4]
            if r["num"] and letters(r.get("label")) < 3 and not near:
                got = tidy_crop(white, b["left"], b["text_end"], r["y"], 1.65 * b["h"], 1.65 * b["h"])
                if got and (got[0] < 150).mean() > 0.004:
                    page = [w for w in words if w["px"][0] >= b["left"] - 2 and w["px"][2] < b["text_end"] and abs((w["px"][1] + w["px"][3]) / 2 - r["y"]) < 1.1 * b["h"]]
                    wide.append((r, got, page))
    if wide:  # số nằm giữa hai dòng nhãn: lấy cả hai dòng
        for (r, _, page), options in zip(wide, _start_cell_reads([g for _, g, _ in wide], [(1.0, 0, ""), (0.75, 0, "")])()):
            best = None
            for o in list(options) + [page]:
                lines = group_lines([{**w, "x0": w["px"][0], "top": w["px"][1], "x1": w["px"][2], "bottom": w["px"][3]} for w in o])
                o = [w for l in lines for g in l["segments"] for w in g]
                rank = (_name_score(" ".join(w["text"] for w in o)), letters(o))
                if letters(o) >= 4 and (best is None or rank > best[0]):
                    best = (rank, o)
            if best:
                r["label"] = best[1]
    for (seg, _), options in zip(head_jobs, head_reads()):
        texts = [" ".join(w["text"] for w in o) for o in options] + [seg["text"]]
        confs = [float(np.mean([w["conf"] for w in o])) if o else 0 for o in options] + [30]
        seg["text"] = max(zip(texts, confs), key=lambda t: (bool(t[0]), len(GOOD_DATE.findall(t[0].replace(" ", ""))), Counter(texts)[t[0]] >= 2, t[1]))[0]
    for (r, _, _), options in zip(notes, note_reads()):
        votes = Counter(t for t in ("".join(w["text"] for w in o) for o in options) if re.fullmatch(r"[1-9]\d?", t))
        r["note"] = max(votes, key=lambda t: (len(t) * (votes[t] > 0), votes[t])) if votes else ""
    return blocks


def vote_number(reads):
    """Chốt một ô số từ nhiều lượt đọc: {"text", "doubt", "alts"}."""
    score, sign, seen = {}, 0.0, Counter()
    for words in reads:
        text = "".join(w["text"] for w in sorted(words, key=lambda w: w["px"][0]))
        value, weight = fin_number(text)
        if value is None:
            continue
        key = value.strip("()")
        points = weight * (0.3 + float(np.mean([max(w["conf"], 0) for w in words])) / 100)
        score[key] = score.get(key, 0) + points
        seen[key] += 1
        sign += points if value[0] == "(" else -points
    if not score:
        return {"text": None, "doubt": True, "alts": []}
    ranked = sorted(score, key=lambda k: -score[k])
    best = ranked[0]
    total = sum(score.values())
    sure = score[best] >= 0.6 * total and seen[best] >= 3
    wrap = (lambda t: f"({t})" if t != "-" and "," not in t and "%" not in t else t) if sign > 0 else (lambda t: t)
    return {"text": wrap(best), "doubt": not sure, "alts": [wrap(t) for t in ranked[1:6]]}


# ---- Từ các khối số thành bảng gọn: STT | Chỉ tiêu | Thuyết minh | các cột số
ROMAN = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII", "XIII", "XIV", "XV", "XVI", "XVII", "XVIII", "XIX", "XX"]
FIN_WORDS = [(re.compile(p), r) for p, r in (
    (r"[Tt]r[aáo]ng k[ỳýy]\b", "Trong kỳ"), (r"điểu lệ", "điều lệ"), (r"\bvỗn\b", "vốn"), (r"quy đỗi", "quy đổi"), (r"hồi đoái", "hối đoái"), (r"^lệch tỷ giá", "Chênh lệch tỷ giá"), (r"^T[ẳắẵăỏõ]ng$", "Tổng"), (r"\b[LI][aâăuũ]y k[ểếêe] đầu", "Lũy kế đầu"), (r"đ[éếe][anu]\b", "đến"),
    (r"\b([Cc])h[ỉíì]\s*ph[íìỉị]", r"\1hi phí"), (r"\b([Tt])iền ch[ỉí] ", r"\1iền chi "), (r"\b([Tt])hư nhập", r"\1hu nhập"), (r"thay đ[ỗồô]i", "thay đổi"),
    (r"\b([Cc])[ỗồố] đông", r"\1ổ đông"), (r"\b([Cc])[ỗồố] phiếu", r"\1ổ phiếu"), (r"\b([Cc])[ỗồố] phần", r"\1ổ phần"), (r"\b([Cc])[ỗồố] tức", r"\1ổ tức"),
    (r"L[ãấâä][iUuí]?[/ ]?[UI/]*\s*l[ỗễôồ]", "Lãi/lỗ"), (r"[đĐ]ịch vụ", "dịch vụ"), (r"\bngh[ỉí] ngờ", "nghi ngờ"), (r"\bmắt vốn", "mất vốn"),
    (r"\bT[iíìI][êềếểễ]n(?= (?:gửi|tệ|mặt|thu|chi|lãi)|,)", "Tiền"), (r"\bti[êểễếẻ]n tệ", "tiền tệ"), (r"\b([Bb])[ăâ]ng (?=vàng|VND|ngoại)", r"\1ằng "),
    (r"\b([Cc])hứng kho[aảãạ]n", r"\1hứng khoán"), (r"(phụ|trợ) c[ắăâ]p", r"\1 cấp"), (r"\bCh[ỉí] (?=lương|khác|về|cho|hoạt|trợ|nộp|trả|tài)", "Chi "),
    (r"các khoản ch[ỉí] đóng", "các khoản chi đóng"), (r"([Tt])ài sản c[ổô] định", r"\1ài sản cố định"), (r"kh[ẩâ]u hao", "khấu hao"), (r"gi[ẤẨAẢ]y", "giấy"),
    (r"([Gg])iao địch", r"\1iao dịch"), (r"phải sinh", "phái sinh"), (r"chuyên đùng", "chuyên dùng"), (r"kỷ hạn", "kỳ hạn"), (r"lcỳ hạn", "kỳ hạn"), (r"\bđưới\b", "dưới"),
    (r"\b1ỗ\b", "lỗ"), (r"Thặng dự", "Thặng dư"), (r"\bV[âấẫẩeế]n(?= (?:kinh|kịnh|đầu|điều|khác|CP|góp|cổ|chủ|do|dc))", "Vốn"), (r"\bkịnh doanh", "kinh doanh"),
    (r"\bđo (?=các|xử)", "do "), (r"\bdc-các", "do các"), (r"\bbướn\b", "buôn"), (r"cổ phiểu", "cổ phiếu"), (r"^Che thuê", "Cho thuê"), (r"dài bạn", "dài hạn"),
    (r"^Đự", "Dự"), (r"\bT\wng\s*/\s*\(Giảm\)", "Tăng/(Giảm)"), (r"^\(Tang\)", "(Tăng)"), (r"\bt\w{1,3}ng v[ấẫâố]n điều lệ", "tăng vốn điều lệ"), (r"^Ch\wa cổ tức", "Chia cổ tức"), (r"liên đoanh", "liên doanh"), (r"\.+$", ""), (r"tín đụng", "tín dụng"), (r"\btải (chính|sản)", r"tài \1"), (r"^Tai (?=\d)", "Tại "), (r"(\d\d/\d\d/20\d\d) \d$", r"\1"), (r"\s¬$", ""), (r"\bGi[áa] g[^ốồ\s]c\b", "Giá gốc"), (r"\btiễn$", "tiền"), (r"đoanh\b", "doanh"), (r"chứng khoản\b", "chứng khoán"), (r"đài hạn", "dài hạn"),
    (r"\bđự phòng", "dự phòng"), (r"[Tt]ỏng", "Tổng"), (r"T[ỎÔỐỒ]NG\b", "TỔNG"), (r"\s+([,;.)])", r"\1"), (r"-\s*$", ""), (r"thực thu/thực ch[ỉí]", "thực thu/thực chi"),
    (r"^[_\-–—.:'`‘’“”\s]+(?=[A-ZĐÀ-Ỹ(])", ""))]

# Tên chỉ tiêu theo mẫu biểu báo cáo tài chính (tổ chức tín dụng và doanh nghiệp): chữ OCR gần giống thì đưa về đúng tên
FIN_ITEMS = """Tiền mặt, vàng bạc, đá quý|Tiền gửi tại Ngân hàng Trung ương|Tiền gửi tại Ngân hàng Nhà nước|Tiền, vàng gửi tại và cho vay TCTD khác|Tiền, vàng gửi tại TCTD khác|Cho vay các TCTD khác
Dự phòng rủi ro cho vay các TCTD khác|Chứng khoán kinh doanh|Dự phòng giảm giá chứng khoán KD|Dự phòng rủi ro chứng khoán kinh doanh|Các công cụ tài chính phái sinh và các tài sản tài chính khác|Cho vay khách hàng|Dự phòng rủi ro cho vay khách hàng
Chứng khoán đầu tư|Chứng khoán đầu tư sẵn sàng để bán|Chứng khoán đầu tư giữ đến ngày đáo hạn|Dự phòng giảm giá chứng khoán đầu tư|Dự phòng rủi ro chứng khoán đầu tư|Góp vốn, đầu tư dài hạn|Vốn góp liên doanh|Đầu tư vào công ty liên kết|Đầu tư vào công ty con|Đầu tư dài hạn khác|Dự phòng giảm giá đầu tư dài hạn
Tài sản cố định|Tài sản cố định hữu hình|Tài sản cố định thuê tài chính|Tài sản cố định vô hình|Nguyên giá TSCĐ|Hao mòn TSCĐ|Bất động sản đầu tư|Tài sản có khác|Các khoản phải thu|Các khoản lãi, phí phải thu|Tài sản thuế TNDN hoãn lại|Các khoản dự phòng rủi ro cho các tài sản Có nội bảng khác|TỔNG TÀI SẢN CÓ|TỔNG TÀI SẢN
Nợ phải trả và vốn chủ sở hữu|Các khoản nợ Chính phủ và Ngân hàng Trung ương|Các khoản nợ Chính phủ và Ngân hàng Nhà nước|Tiền gửi và vay các TCTD khác|Tiền gửi của các TCTD khác|Vay các TCTD khác|Tiền gửi của khách hàng|Các công cụ tài chính phái sinh và các công nợ tài chính khác|Vốn tài trợ, uỷ thác đầu tư, cho vay mà TCTD chịu rủi ro
Phát hành giấy tờ có giá|Các khoản nợ khác|Các khoản lãi, phí phải trả|Thuế TNDN hoãn lại phải trả|Các khoản phải trả và công nợ khác|Dự phòng rủi ro khác|Vốn và các quỹ|Vốn của TCTD|Vốn điều lệ|Vốn đầu tư XDCB|Thặng dư vốn cổ phần|Cổ phiếu quỹ|Cổ phiếu ưu đãi|Vốn khác|Quỹ của TCTD|Chênh lệch tỷ giá hối đoái|Chênh lệch đánh giá lại tài sản|Lợi nhuận chưa phân phối|Lợi ích của cổ đông không kiểm soát|TỔNG NỢ PHẢI TRẢ|TỔNG NỢ PHẢI TRẢ VÀ VỐN CHỦ SỞ HỮU
Bảo lãnh vay vốn|Cam kết giao dịch hối đoái|Cam kết mua ngoại tệ|Cam kết bán ngoại tệ|Cam kết giao dịch hoán đổi đến|Cam kết giao dịch hoán đổi đi|Cam kết giao dịch hoán đổi|Cam kết giao dịch tương lai|Cam kết trong nghiệp vụ L/C|Bảo lãnh khác|Các cam kết khác|Lãi cho vay và phí phải thu chưa thu được|Nợ khó đòi đã xử lý|Nợ gốc của các khoản nợ khó đòi đã xử lý|Nợ lãi của các khoản nợ khó đòi đã xử lý|Tài sản và chứng từ khác
Thu nhập lãi và các khoản thu nhập tương tự|Chi phí lãi và các chi phí tương tự|Thu nhập lãi thuần|Thu nhập từ hoạt động dịch vụ|Chi phí hoạt động dịch vụ|Lãi/lỗ thuần từ hoạt động dịch vụ|Lãi/lỗ thuần từ hoạt động kinh doanh ngoại hối|Lãi/lỗ thuần từ hoạt động mua bán chứng khoán kinh doanh|Lãi/lỗ thuần từ hoạt động mua bán chứng khoán đầu tư|Thu nhập từ hoạt động khác|Chi phí hoạt động khác|Lãi/lỗ thuần từ hoạt động khác|Thu nhập từ góp vốn mua cổ phần|Chi phí hoạt động|Lợi nhuận thuần từ hoạt động kinh doanh trước chi phí dự phòng rủi ro tín dụng|Chi phí dự phòng rủi ro tín dụng|Chi phí/hoàn nhập dự phòng rủi ro tín dụng|Tổng lợi nhuận trước thuế|Chi phí thuế TNDN hiện hành|Chi phí thuế TNDN hoãn lại|Chi phí thuế TNDN|Lợi nhuận sau thuế|Lợi nhuận còn lại của Ngân hàng|Lãi cơ bản trên cổ phiếu
Lưu chuyển tiền từ hoạt động kinh doanh|Thu nhập lãi và các khoản thu nhập tương tự nhận được|Chi phí lãi và các khoản chi phí tương đương đã trả|Chi phí lãi và các khoản chi phí tương đương|Thu nhập từ hoạt động dịch vụ nhận được|Chênh lệch số tiền thực thu/thực chi từ hoạt động kinh doanh (ngoại tệ, vàng bạc, chứng khoán)|Tiền thu các khoản nợ đã được xử lý xóa, bù đắp bằng nguồn dự phòng rủi ro|Tiền chi trả cho nhân viên và hoạt động quản lý công vụ|Tiền thuế TNDN thực nộp trong kỳ|Lưu chuyển tiền thuần từ hoạt động kinh doanh trước những thay đổi về tài sản và vốn lưu động|Những thay đổi về tài sản hoạt động|Những thay đổi về công nợ hoạt động
(Tăng) các khoản tiền, vàng gửi và cho vay các TCTD khác|Giảm các khoản về kinh doanh, đầu tư chứng khoán|(Tăng)/giảm các công cụ tài chính phái sinh và các tài sản tài chính khác|(Tăng) các khoản cho vay khách hàng|Giảm nguồn dự phòng để xử lý rủi ro, xử lý, bù đắp tổn thất các khoản (tín dụng, chứng khoán, đầu tư dài hạn)|(Tăng) khác về tài sản hoạt động|Tăng/(Giảm) các khoản nợ Chính phủ và NHNN|(Giảm)/Tăng các khoản tiền gửi, tiền vay các TCTD|Tăng tiền gửi của khách hàng|Tăng phát hành giấy tờ có giá (ngoại trừ giấy tờ có giá phát hành được tính vào hoạt động tài chính)|(Giảm) vốn tài trợ, uỷ thác đầu tư, cho vay mà TCTD chịu rủi ro|(Giảm)/Tăng các công cụ tài chính phái sinh và các khoản nợ tài chính khác|(Giảm)/Tăng công nợ khác|Lưu chuyển tiền thuần từ hoạt động KD
Lưu chuyển tiền từ hoạt động đầu tư|Mua sắm tài sản cố định|Tiền thu từ thanh lý, nhượng bán TSCĐ|Tiền chi từ thanh lý, nhượng bán TSCĐ|Tiền thu đầu tư, góp vốn vào các đơn vị khác|Tiền chi đầu tư, góp vốn vào các đơn vị khác|Tiền thu cổ tức và lợi nhuận được chia từ các khoản đầu tư, góp vốn dài hạn|Lưu chuyển tiền thuần từ hoạt động đầu tư|Lưu chuyển tiền từ hoạt động tài chính|Tăng vốn cổ phần từ góp vốn và/hoặc phát hành cổ phiếu|Cổ tức trả cho cổ đông, lợi nhuận đã chia|Tiền thu từ phát hành giấy tờ có giá dài hạn có đủ điều kiện tính vào vốn tự có và các khoản vốn vay dài hạn khác|Tiền chi thanh toán giấy tờ có giá dài hạn có đủ điều kiện tính vào vốn tự có và các khoản vốn vay dài hạn khác|Lưu chuyển tiền thuần từ hoạt động tài chính|Lưu chuyển tiền thuần trong kỳ|Tiền và các khoản tương đương tiền tại thời điểm đầu kỳ|Tiền và các khoản tương đương tiền tại thời điểm cuối kỳ
TÀI SẢN NGẮN HẠN|TÀI SẢN DÀI HẠN|Tiền và các khoản tương đương tiền|Các khoản tương đương tiền|Đầu tư tài chính ngắn hạn|Các khoản phải thu ngắn hạn|Phải thu ngắn hạn của khách hàng|Trả trước cho người bán ngắn hạn|Phải thu ngắn hạn khác|Dự phòng phải thu ngắn hạn khó đòi|Hàng tồn kho|Dự phòng giảm giá hàng tồn kho|Tài sản ngắn hạn khác|Chi phí trả trước ngắn hạn|Thuế GTGT được khấu trừ|Các khoản phải thu dài hạn|Giá trị hao mòn lũy kế|Tài sản dở dang dài hạn|Chi phí xây dựng cơ bản dở dang|Đầu tư tài chính dài hạn|Tài sản dài hạn khác|Chi phí trả trước dài hạn|NỢ PHẢI TRẢ|Nợ ngắn hạn|Phải trả người bán ngắn hạn|Người mua trả tiền trước ngắn hạn|Thuế và các khoản phải nộp Nhà nước|Phải trả người lao động|Chi phí phải trả ngắn hạn|Phải trả ngắn hạn khác|Vay và nợ thuê tài chính ngắn hạn|Quỹ khen thưởng, phúc lợi|Nợ dài hạn|Vay và nợ thuê tài chính dài hạn|VỐN CHỦ SỞ HỮU|Vốn góp của chủ sở hữu|Quỹ đầu tư phát triển|Lợi nhuận sau thuế chưa phân phối|TỔNG CỘNG TÀI SẢN|TỔNG CỘNG NGUỒN VỐN
Doanh thu bán hàng và cung cấp dịch vụ|Các khoản giảm trừ doanh thu|Doanh thu thuần về bán hàng và cung cấp dịch vụ|Giá vốn hàng bán|Lợi nhuận gộp về bán hàng và cung cấp dịch vụ|Doanh thu hoạt động tài chính|Chi phí tài chính|Trong đó: Chi phí lãi vay|Chi phí bán hàng|Chi phí quản lý doanh nghiệp|Lợi nhuận thuần từ hoạt động kinh doanh|Thu nhập khác|Chi phí khác|Lợi nhuận khác|Tổng lợi nhuận kế toán trước thuế|Lợi nhuận sau thuế thu nhập doanh nghiệp"""
FIN_ITEMS = [t.strip() for t in re.split(r"[|\n]", FIN_ITEMS) if t.strip()]
FIN_KNOWN = {v for t in FIN_ITEMS for v in (t, t.upper(), t.capitalize())}


def fin_label(text):
    """Sửa các lỗi OCR thường gặp rồi đối chiếu với tên chỉ tiêu trong mẫu biểu."""
    text = re.sub(r"\s+", " ", text).strip(" _|'`‘’“”*~—–")
    for pattern, good in FIN_WORDS:
        text = pattern.sub(good, text)
    text = text.strip()
    key = re.sub(r"[^a-z0-9]", "", bare(text).lower())
    if len(key) < 6:
        return text
    scored = []
    for item, plain in _fin_keys():
        if abs(len(plain) - len(key)) <= 0.2 * len(plain):
            scored.append((difflib.SequenceMatcher(None, key, plain, autojunk=False).ratio(), item))
    scored.sort(reverse=True)
    if scored and scored[0][0] >= 0.86 and (len(scored) < 2 or scored[0][0] > scored[1][0] + 0.02 or scored[0][0] == 1):
        good = scored[0][1]
        return good.upper() if text.isupper() else good.capitalize() if good.isupper() else good
    return text


_FIN_KEYS = []


def _fin_keys():
    if not _FIN_KEYS:
        _FIN_KEYS.extend((t, re.sub(r"[^a-z0-9]", "", bare(t).lower())) for t in FIN_ITEMS)
    return _FIN_KEYS


def _name_score(text):
    key = re.sub(r"[^a-z0-9]", "", bare(text).lower())
    return round(max((difflib.SequenceMatcher(None, key, plain, autojunk=False).ratio() for _, plain in _fin_keys()), default=0), 1)


def split_marker(words):
    """Tách số thứ tự (I, 1, a, -) ở đầu dòng khỏi tên chỉ tiêu."""
    texts = [w["text"] for w in words]
    if not texts:
        return "", ""
    first = texts[0].strip("_.,|:'‘’“”")
    if len(texts) > 1 and re.fullmatch(r"[IVX]+[-–.]", texts[0]):
        return texts[0], " ".join(texts[1:])
    if len(texts) > 1 and (re.fullmatch(r"\d{1,2}|[a-eA-E]|[IVXLHTfWilv1|]{1,5}|[$&§]", first)):
        gap = words[1]["px"][0] - words[0]["px"][2]
        size = words[1]["px"][3] - words[1]["px"][1]
        if gap > 0.15 * size or texts[0] != first:
            return first, " ".join(texts[1:])
    return "", " ".join(texts)


def fill_markers(rows):
    """Số thứ tự còn thiếu hoặc lệch nằm giữa hai số đúng: 1, ?, 3 -> 2; b, ?, d -> c; I, 1, III -> II."""
    def fill(valid, index, name, skip):
        known = [(i, index(r["stt"])) for i, r in enumerate(rows) if valid(r["stt"])]
        for (i, a), (k, c) in zip(known, known[1:]):
            if c < a + 2:
                continue
            free = [m for m in range(i + 1, k) if not skip(rows[m]["stt"]) and any(x for x in rows[m]["cells"] or [])]
            if len(free) == c - a - 1:
                for n, m in enumerate(free):
                    rows[m]["stt"] = name(a + 1 + n)

    letters = "abcdefgh"
    roman = lambda t: t in ROMAN[1:]
    letter = lambda t: len(t) == 1 and t in letters
    digit = lambda t: bool(re.fullmatch(r"\d{1,2}", t))
    for a, b in zip(rows, rows[1:]):  # hai số 1 liền nhau: số trước là đầu mục La Mã bị đọc sai
        if a["stt"] == b["stt"] == "1" and a["cells"] and b["cells"]:
            before = next((r["stt"] for r in rows[:rows.index(a)][::-1] if roman(r["stt"])), "")
            a["stt"] = ROMAN[(ROMAN.index(before) if before else 0) + 1]
    # số chen vào giữa dãy tăng dần (1, 2, 1, 3): bỏ khỏi dãy để xét lại
    seq = [i for i, r in enumerate(rows) if digit(r["stt"])]
    for a, b, c in zip(seq, seq[1:], seq[2:]):
        if not all(digit(rows[i]["stt"]) for i in (a, b, c)):
            continue
        x, y, z = (int(rows[i]["stt"]) for i in (a, b, c))
        if any(roman(rows[m]["stt"]) for m in range(a + 1, b)):
            continue
        if (z == x + 1 and y != x and y != z) or (z == x + 2 and y != x + 1):
            before = next((rows[m]["stt"] for m in range(b - 1, -1, -1) if roman(rows[m]["stt"])), "")
            rows[b]["stt"] = str(x + 1) if z == x + 2 else ROMAN[ROMAN.index(before) + 1] if y == 1 else rows[b]["stt"]
    seq = [i for i, r in enumerate(rows) if letter(r["stt"])]
    for a, b, c in zip(seq, seq[1:], seq[2:]):
        x, y, z = (letters.index(rows[i]["stt"]) for i in (a, b, c))
        if z == x + 2 and y != x + 1:
            rows[b]["stt"] = letters[x + 1]
    fill(letter, letters.index, lambda i: letters[i], lambda t: digit(t) or roman(t))
    fill(digit, int, str, lambda t: letter(t) or roman(t))
    fill(roman, ROMAN.index, lambda i: ROMAN[i], lambda t: digit(t) or letter(t))
    romans = [i for i, r in enumerate(rows) if roman(r["stt"])]
    for a, c in zip(romans, romans[1:]):
        if ROMAN.index(rows[c]["stt"]) == ROMAN.index(rows[a]["stt"]) + 2:
            ones = [m for m in range(a + 1, c) if rows[m]["stt"] == "1" and not any(rows[k]["stt"] == "2" for k in range(m + 1, c))]
            if len(ones) == 1:
                rows[ones[0]]["stt"] = ROMAN[ROMAN.index(rows[a]["stt"]) + 1]


def clean_markers(rows):
    """Số La Mã và số thứ tự bị đọc sai (HI, VIH, $): lấy theo thứ tự tăng dần."""
    roman = number = 0
    for r in rows:
        t = r["stt"]
        if len(t) > 1 and re.fullmatch(r"[Il1|]+|[VX]?[Il1|]+", t) and not (t.isdigit() and (number + 1 == int(t) or roman != 1 or t != "11")):
            r["stt"] = t = re.sub(r"[l1|]", "I", t)
        if not t:
            if TOTAL_ROW.match(r["label"]):  # hết phần tài sản, sang phần nguồn vốn: đánh số lại
                roman = number = 0
            continue
        if re.fullmatch(r"[IVX]+[-–.]", t):  # "II-", "III." đọc được trọn vẹn: tin luôn
            r["stt"] = t = t[:-1]
            if t in ROMAN:
                roman = ROMAN.index(t)
                continue
        if re.fullmatch(r"\d{1,2}", t) and not (t == "1" and r.get("bold_roman")):
            number = int(t)
            continue
        if re.fullmatch(r"[a-e]", t):
            continue
        if TOTAL_ROW.match(r["label"]):
            roman = number = 0
            continue
        if t in ("A", "B", "C"):
            roman = number = 0
            continue
        if t in ("T", "$", "&", "§", "l", "i", "|") and number:
            r["stt"], number = str(number + 1), number + 1
            continue
        want = ROMAN[roman + 1] if roman + 1 < len(ROMAN) else ""
        if t in ("I", "l") and roman >= 1 and want != "I":
            r["stt"], number = "1", 1  # số 1 in đậm bị đọc thành I
            continue
        if t in ROMAN and (ROMAN.index(t) in (roman + 1, roman + 2) or ROMAN.index(t) == roman + 3 and len(t) > 1):
            roman = ROMAN.index(t)
        elif set(t) <= set("IVXLHTfWilv1|"):
            roman += 1
            r["stt"] = ROMAN[roman] if roman < len(ROMAN) else t


def fin_note(t):
    """Số thuyết minh kiểu "V.1", "VI.3" bị đọc thành v1, VL3, V1.2."""
    t = re.sub(r"[ỊÌÍl|]", "I", t.strip(".,|_ ")).upper().replace(",", ".")
    m = re.fullmatch(r"(V+|[IVX]+)([IL1]?)(\.?)([\dSIL]{1,2})", t)
    if not m or not re.search(r"[\dS]$", t):
        return "V.1" if t in ("V.I", "V.L") else t
    head, one, dot, tail = m.groups()
    if one == "1" and not dot:  # V12: không chắc V.12 hay VI.2
        return t
    head = re.sub(r"^VV+$", "V", head) + ("I" if one else "")
    if head not in ROMAN:
        return t
    return head + "." + tail.replace("S", "5").replace("I", "1").replace("L", "1")


def code_markers(rows):
    """Có cột Mã số thì biết chắc cấp của từng chỉ tiêu bảng cân đối: x00 là A, B, C; xx0 là số La Mã."""
    roman = number = 0
    for r in rows:
        code = r.get("code") or ""
        if not re.fullmatch(r"[1-4]\d\d", code):
            continue
        if code.endswith("00"):
            roman = 0
        elif code.endswith("0") and r["stt"] and set(r["stt"]) <= set("IVXHTlivxm1|"):
            roman += 1
            r["stt"] = ROMAN[roman]
            number = 0
        elif re.fullmatch(r"\d{1,2}", r["stt"]):
            number = int(r["stt"])
        elif r["stt"] in ROMAN and code[-1] != "0":
            number += 1
            r["stt"] = str(number)


def split_codes(b):
    """Cột "Mã số" (100, 110, 01...) và "Thuyết minh" (V.01, 5) dính ở cuối nhãn, theo mẫu báo cáo của doanh nghiệp."""
    h, rows = b["h"], [r for r in b["table"] if r.get("label")]
    start = b["left"] + 0.35 * (b["text_end"] - b["left"])

    def codes(r):
        ws = r["label"]
        return [k for k, w in enumerate(ws) if k and re.fullmatch(r"\d{2,3}[ab]?", w["text"].strip(".,|")) and w["px"][0] > start and w["px"][0] - ws[k - 1]["px"][2] > 0.7 * h]

    mids = [(r["label"][k]["px"][0] + r["label"][k]["px"][2]) / 2 for r in rows for k in codes(r)]
    group = max(_near_groups(mids, 0.8 * h), key=len, default=[])
    if len(group) < max(4, 0.4 * sum(r["num"] for r in rows)):
        return
    for r in rows:
        for k in codes(r):
            w = r["label"][k]
            if group[0] - 2 <= (w["px"][0] + w["px"][2]) / 2 <= group[-1] + 2:
                r["code"] = w["text"].strip(".,|")
                after = "".join(x["text"] for x in r["label"][k + 1:]).strip("|_ ")
                if after and not r.get("note") and re.fullmatch(r"[\w.,()]{1,7}", after):
                    r["note"] = fin_note(after)
                r["label"] = r["label"][:k]
                break


def block_to_table(b, page_no):
    """Khối số đã đọc -> {"page", "header", "rows": [{"stt","label","note","cells"}]}."""
    split_codes(b)
    rows, lines = [], []
    nums = [r["y"] for r in b["table"] if r["num"]]
    ys = [r["y"] for r in b["table"]]
    usual = max(float(np.median(np.diff(ys))) if len(ys) > 2 else 2 * b["h"], float(np.percentile(np.diff(nums), 40)) if len(nums) > 3 else 0)
    carry = ""
    for r in b["table"]:
        marker, label = split_marker(r.get("label") or [])
        label = re.sub(r"^\W*(?:\w\s+){2,}(?=[a-zà-ỹđ]{2})", "", label)
        if carry and not marker:
            marker = carry
        carry = ""
        if sum(ch.isalpha() for ch in label) < 2 and not GOOD_DATE.search(marker + label) or all(len(t) == 1 for t in label.split()):
            label = ""
            if not r["num"]:
                carry = marker
                continue
        cells = [c if c and c["text"] is not None else ({"text": None, "doubt": True, "alts": []} if c and r["num"] else None) for c in r["cells"]]
        lines.append({"y": r["y"], "num": r["num"], "stt": marker, "label": label, "note": r.get("note", ""), "code": r.get("code", ""), "cells": cells if r["num"] else None})

    def follows(t):  # dòng này là phần sau của nhãn phía trên
        return bool(re.match(r"[\s_'-]*[a-zà-ỹđ(]", t)) and not re.match(r"\s*-\s", t) or (")" in t and "(" not in t.split(")")[0])

    def broken(a, z):  # "... Ngân hàng" / "Trung ương ..."
        return bool(re.search(r"(Ngân hàng|các|và|của|tại|cho|từ|với|theo|bằng)\s*$", a) and re.match(r"Trung ương|Nhà nước|[A-ZĐ]{3,}", z))

    for k, r in enumerate(lines):
        prev = rows[-1] if rows else None
        gap = r["y"] - lines[k - 1]["y"] if k else 1e9
        if r["num"]:
            # số nằm giữa hai dòng nhãn, hoặc nhãn bắt đầu bằng chữ thường: dòng chữ ngay trên là phần đầu của nhãn
            if prev and prev["cells"] is None and (fin_label(prev["label"]) not in FIN_KNOWN or fin_label(prev["label"] + " " + r["label"]) in FIN_KNOWN) and gap < 1.3 * usual and (follows(r["label"]) or broken(prev["label"], r["label"]) or gap < 0.8 * usual and (not r["label"] or gap < 0.62 * usual)):
                prev.update(label=(prev["label"] + " " + r["label"]).strip(), note=r["note"] or prev["note"], code=r["code"] or prev["code"], cells=r["cells"], y=r["y"], stt=prev["stt"] or r["stt"])
                continue
        elif prev and (not r["stt"] or follows(r["label"])):
            named = fin_label(r["label"]) in FIN_KNOWN and not follows(r["label"])
            ahead = lines[k + 1] if k + 1 < len(lines) else None
            theirs = ahead and ahead["num"] and ahead["y"] - r["y"] < 0.75 * gap and ahead["y"] - r["y"] < 0.8 * usual and not follows(r["label"])
            whole = not follows(r["label"]) and fin_label(prev["label"]) in FIN_KNOWN and fin_label(prev["label"] + " " + r["label"]) not in FIN_KNOWN
            if not named and not theirs and not whole and gap < 1.6 * usual and not re.match(r"\s*-\s", r["label"]) and (
                    follows(r["label"]) or gap < 0.93 * usual and prev["cells"] is not None):
                prev["label"] += " " + r["label"]
                prev["y"], prev["stt"] = r["y"], prev["stt"] or r["stt"]
                continue
        rows.append(dict(r))
    for r in rows:
        r["raw"] = r["stt"]
    clean_markers(rows)
    fill_markers(rows)
    noted = [r for r in rows if r["note"].isdigit()]
    for x, y, z in zip(noted, noted[1:], noted[2:]):  # 14, "1", 16 -> 15
        good = str(int(x["note"]) + 1)
        if int(z["note"]) == int(good) + 1 and y["note"] != good and (good.startswith(y["note"]) or good.endswith(y["note"])):
            y["note"] = good
    if len(noted) == 1 and len(noted[0]["note"]) == 1:
        noted[0]["note"] = ""
    for r in rows:
        dash = re.match(r"\s*[-–—]\s*(?=\w)", r["label"])
        r["label"] = ("- " if dash else "") + fin_label(re.sub(r"^\s*[-–—]\s*", "", r["label"]))
        if r["cells"] is None:
            r["cells"] = [None] * len(b["cols"])
    header = []
    for j in range(len(b["cols"])):
        parts = [s["text"].strip(" _|'`‘’“”.:;") for s in b["heads"] if j in s["cols"]]
        header.append(fin_header(" ".join(p for p in parts if p)))
    return {"page": page_no, "header": header, "rows": rows, "has_note": any(r["note"] for r in rows), "top": b["rows"][0], "bottom": b["rows"][-1], "h": b["h"],
            "head_top": min([s["px"][1] for s in b["heads"]], default=b["rows"][0] - b["h"])}


def fin_text(v):
    return f"({-v:,})".replace(",", ".") if v < 0 else f"{v:,}".replace(",", ".")


def _one_digit_off(text, need, limit=2):
    """Hai số chỉ khác nhau đúng một chữ số (thừa, thiếu hoặc sai một chữ số)."""
    a, b = re.sub(r"\D", "", text), str(abs(need))
    ops = [o for o in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes() if o[0] != "equal"]
    if a == b:
        return True  # chỉ sai dấu ngoặc âm
    size = max(ops[0][2] - ops[0][1], ops[0][4] - ops[0][3])
    return len(ops) == 1 and (size == 1 and min(len(a), len(b)) >= 5 or limit >= size == 2 and len(a) == len(b) >= 7)


def fin_header(text):
    """Sửa tiêu đề cột: ngày tháng, các cụm thường gặp."""
    for pattern, good in FIN_WORDS + FIN_HEAD_WORDS:
        text = pattern.sub(good, text)
    m = re.search(r"(\d\d/\d\d/)(20\d\d)(\D+)(\d\d/\d\d/)(20\d\d)", text)
    if m and int(m.group(2)) > int(m.group(5)):  # "từ 01/07/2036 đến 30/09/2026"
        text = text[:m.start(2)] + m.group(5) + text[m.end(2):]
    return re.sub(r"\s+", " ", text).strip()


FIN_HEAD_WORDS = [(re.compile(p), r) for p, r in (
    (r"đến điểm báo cáo", "đến thời điểm báo cáo"), (r"(\d{4})\s*[-–]?\s*(?:đ[éêếe][anu]?|dén|den)\s*(?=\d\d/)", r"\1 đến "),
    (r"\b[TƯtư][uưừ]\s+(?=\d\d/)", "Từ "))]


def _sum_fix(cells):
    """cells[0] phải bằng tổng các ô còn lại. Trả về "ok", "empty", None (lệch) hoặc (ô, chữ đúng) nếu chỉ cần sửa đúng một ô."""
    vals = [fin_value(c["text"]) if c and c["text"] else (0 if c is None else None) for c in cells]
    if cells[0] is None or all(v == 0 for v in vals) or any(c and c["text"] and ("," in c["text"] or "%" in c["text"]) for c in cells):
        return "empty"
    if None not in vals and vals[0] == sum(vals[1:]):
        return "ok"
    missing = [n for n, v in enumerate(vals) if v is None]
    sure, maybe = [], []
    for n, c in enumerate(cells):
        if c is None or (missing and missing != [n]):
            continue
        others = [v for m, v in enumerate(vals) if m != n]
        need = sum(others) if n == 0 else others[0] - sum(others[1:])
        if need and any(abs(fin_value(alt) or 0) == abs(need) for alt in c["alts"]):
            sure.append((c, fin_text(need)))
        elif missing and need == 0:
            sure.append((c, "-"))
        elif c["text"] and c["doubt"] and need and _one_digit_off(c["text"], need):
            maybe.append((c, fin_text(need)))
    if len(sure) == 1:
        return sure[0]
    return maybe[0] if not sure and len(maybe) == 1 else None


def check_fin_sums(table):
    """Tự tìm các phép cộng trong báo cáo (tổng = các dòng liền trên hoặc liền dưới, nhiều tầng; cột cuối = tổng các cột trước)
    và dùng chúng để kiểm tra từng ô. Phép nào lệch mà thay đúng một ô bằng lượt đọc khác thì khớp: sửa ô đó."""
    rows = [r for r in table["rows"] if any(r["cells"])]
    n_cols = max((len(r["cells"]) for r in rows), default=0)
    stats = {"matched": 0, "off": 0, "fixed": 0}
    table["sums"] = stats
    for r in table["rows"]:
        r["total"] = False
    if len(rows) < 2:
        return []

    def number(c):
        return fin_value(c["text"]) if c and c["text"] else (0 if c is None else None)

    failed = []

    def change(cell, text):
        cell.setdefault("was", cell["text"])
        cell["text"] = text

    def settle(cells):
        got = _sum_fix(cells)
        if got == "empty":
            return
        if got is None:
            failed.append(cells)
            return
        if got != "ok":
            change(*got)
        stats["matched"] += 1
        for c in cells:
            if c:
                c["ok"] = True

    def cross():
        """Các phép còn lệch: ô chung của hai phép (ngang và dọc) cùng đòi một giá trị, hoặc chỉ một ô chưa được phép nào
        xác nhận mà sai đúng một chữ số."""
        wants = {}
        for cells in failed:
            vals = [number(c) for c in cells]
            for n, c in enumerate(cells):
                if c is None or c.get("ok") or None in vals[:n] + vals[n + 1:]:
                    continue
                need = sum(vals[1:]) if n == 0 else vals[0] - sum(v for m, v in enumerate(vals[1:], start=1) if m != n)
                wants.setdefault(id(c), (c, []))[1].append((need, cells))
        both = [(c, needs) for c, needs in wants.values() if len(needs) >= 2 and len({n for n, _ in needs}) == 1 and needs[0][0]
                and (c["doubt"] or c["text"] is None or _one_digit_off(c["text"], needs[0][0], 1))]
        for c, needs in both:  # hai ô cùng giải thích được một phép lệch thì chưa kết luận
            mine = {id(cells) for _, cells in needs}
            if not any(o is not c and mine & {id(cells) for _, cells in others} for o, others in both):
                change(c, fin_text(needs[0][0]))
                return True
        for cells in failed:
            options = [(c, need) for c, needs in wants.values() for need, own in needs
                       if own is cells and need and c["text"] and _one_digit_off(c["text"], need, 1)]
            if len(options) == 1:
                change(options[0][0], fin_text(options[0][1]))
                return True
        return False

    if n_cols >= 3:  # cột cuối là tổng các cột trước
        for first in range(0, n_cols - 2):
            lines = [[r["cells"][-1]] + r["cells"][first:-1] for r in rows if r["cells"][-1]]
            tested = [l for l in lines if sum(bool(c and c["text"] not in (None, "-")) for c in l[1:]) >= 2]
            if len(tested) >= 2 and sum(_sum_fix(l) == "ok" for l in tested) >= max(2, 0.5 * len(tested)):
                for l in lines:
                    settle(l)
                break

    grid = [[number(c) for c in r["cells"]] for r in rows]
    done, relations, seq = set(), [], list(range(len(rows)))

    def runs(i, limit):  # các dòng liền dưới / liền trên, dòng con đã gộp vào tổng của nó thì không tính nữa
        yield [k for k in seq if k > i][:limit]
        yield [k for k in seq if k < i][::-1][:limit]

    def find(only=None, avoid=()):
        best = None
        for i in range(len(rows)):
            if i in avoid or (only is not None and i not in only):
                continue
            for way, run in enumerate(runs(i, 40)):
                if (i, way) in done:
                    continue
                total, live, mine = [0] * n_cols, [0] * n_cols, None
                for n, k in enumerate(run, start=1):
                    for j in range(n_cols):
                        v = grid[k][j]
                        total[j] = None if v is None or total[j] is None else total[j] + v
                        live[j] += v not in (0, None)
                    if n < 2:
                        continue
                    good = sum(total[j] is not None and grid[i][j] == total[j] and abs(total[j]) >= 1000 and live[j] >= 2 for j in range(n_cols))
                    same = sum(total[j] is not None and grid[i][j] == total[j] for j in range(n_cols))
                    if good and (mine is None or same > mine[2]):
                        mine = (i, run[:n], same, way)
                if mine and (best is None or (len(mine[1]), -mine[2]) < (len(best[1]), -best[2])):
                    best = mine
        return best

    def near():  # mọi cột đều chỉ lệch một ô đọc chưa chắc
        for i in range(len(rows)):
            for way, run in enumerate(runs(i, 12)):
                if (i, way) in done:
                    continue
                for n in range(2, len(run) + 1):
                    got = [_sum_fix([rows[i]["cells"][j]] + [rows[m]["cells"][j] for m in run[:n]]) for j in range(n_cols)]
                    if None not in got and sum(g != "empty" for g in got) >= 2:
                        return i, run[:n], 0, way
        return None

    while True:
        best, waiting = find(), []
        while best:  # dòng con mà chính nó cũng là một tổng thì xét nó trước khi gộp
            waiting.append(best[0])
            deeper = find(best[1], waiting)
            if not deeper or best[0] in deeper[1]:
                break
            best = deeper
        best = best or near()
        if not best:
            break
        i, kids, _, way = best
        relations.append(best)
        done.add((i, way))
        seq = [k for k in seq if k not in kids]
        for j in range(n_cols):
            settle([rows[i]["cells"][j]] + [rows[k]["cells"][j] for k in kids])
        for k in [i] + kids:
            grid[k] = [number(c) for c in rows[k]["cells"]]
    while failed and cross():
        again, failed = failed, []
        for cells in again:
            settle(cells)
    stats["off"] = sum(any(c and not c.get("ok") for c in cells) for cells in failed)
    for cells in failed:
        for c in cells:
            if c and not c.get("ok"):
                c["off"] = True
    for r in rows:
        for c in r["cells"]:
            if c and c.get("ok"):
                c["doubt"] = False
            stats["fixed"] += bool(c and c.get("was"))
    for j in range(n_cols):  # cột toàn số tiền lớn mà có ô chỉ một hai chữ số: gần như chắc chắn đọc sót
        size = lambda c: sum(ch.isdigit() for ch in c["text"])
        cells = [r["cells"][j] for r in rows if r["cells"][j] and r["cells"][j]["text"] not in (None, "-") and "%" not in r["cells"][j]["text"]]
        if len(cells) >= 4 and float(np.median([size(c) for c in cells])) >= 8:
            for c in cells:
                c["doubt"] = c["doubt"] or not c.get("ok") and size(c) <= 3
    for i, kids, _, _ in relations:
        if i > max(kids):
            rows[i]["total"] = True
            if not rows[i]["label"]:
                rows[i]["label"] = "Tổng cộng"
    return relations


def upright_page(gray):
    """Trang scan bị đặt nằm ngang (chữ chạy dọc): trả về góc cần xoay thêm theo chiều kim đồng hồ (90/270), hoặc 0."""
    small = np.asarray(Image.fromarray(gray).resize((gray.shape[1] // 3, gray.shape[0] // 3), Image.BOX))
    dark = small < 150
    if dark.mean() < 0.002:
        return 0
    boxes = [c for c in components(dark) if 4 <= max(c[2] - c[0], c[3] - c[1]) <= 40 and c[4] >= 8]
    if len(boxes) < 150:
        return 0
    mids = np.array([((c[0] + c[2]) / 2, (c[1] + c[3]) / 2) for c in boxes])

    def lined(v, size):  # chữ xếp thành dòng: tâm chữ dồn vào các vạch đều nhau
        hist = np.histogram(v, bins=max(10, size // 3))[0].astype(float)
        return float((hist ** 2).mean() / max(hist.mean() ** 2, 1e-6))

    across, down = lined(mids[:, 1], small.shape[0]), lined(mids[:, 0], small.shape[1])
    if down < 1.25 * across:
        return 0

    def score(turned):
        words = _start_cell_reads([(turned, 0, 0)], [(1.0, 0, "")])()[0][0]
        return sum(w["conf"] * len(w["text"]) for w in words if w["conf"] > 60 and len(w["text"]) >= 3)

    img = Image.fromarray(gray).resize((gray.shape[1] // 2, gray.shape[0] // 2), Image.LANCZOS)
    h = img.height
    img = img.crop((0, h // 4, img.width, 3 * h // 4))
    points = {0: score(np.asarray(img)), 90: score(np.asarray(img.rotate(-90, expand=True))), 270: score(np.asarray(img.rotate(90, expand=True)))}
    best = max(points, key=points.get)
    return best if best and points[best] > 1.5 * points[0] else 0


def single_page_pdf(pdf_bytes, page_no, turn):
    src = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    out = pymupdf.open()
    out.insert_pdf(src, from_page=page_no - 1, to_page=page_no - 1)
    out[0].set_rotation((out[0].rotation + turn) % 360)
    data = out.tobytes()
    src.close()
    return data


def page_fin_tables(clean, words, found, sx, sy, page_no, given=False):
    """Bảng số không kẻ ô trên trang. Trả về (bảng, chữ của trang đã thay bằng số đọc kỹ)."""
    tables_px = [(t.bbox[0] / sx, t.bbox[1] / sy, t.bbox[2] / sx, t.bbox[3] / sy) for t in found]
    items = [{**w, "px": (w["x0"] / sx, w["top"] / sy, w["x1"] / sx, w["bottom"] / sy), "src": w} for w in words]
    blocks = read_number_blocks(clean, items, tables_px, given)
    tables = []
    for b in blocks:
        table = block_to_table(b, page_no)
        check_fin_sums(table)
        table["box"] = (b["left"] * sx, table["head_top"] * sy, b["cols"][-1][1] * sx, table["bottom"] * sy)
        tables.append(table)
        if given:
            continue
        h, lo = b["h"], b["cols"][0][0] - 0.8 * b["h"]
        fresh = []
        for r in b["table"]:
            for c, col in zip(r["cells"], b["cols"]):
                if c and c.get("text") and c.get("px"):
                    x0, y0, x1, y1 = c["px"]
                    fresh.append({"text": c["text"], "x0": x0 * sx, "x1": x1 * sx, "top": y0 * sy, "bottom": y1 * sy, "doubt": bool(c["doubt"] or c.get("off"))})
        rows = [r["y"] for r in b["table"] if r["num"]]
        keep = []
        for w in items:
            x0, y0, x1, y1 = w["px"]
            inside = x0 >= lo and x1 <= b["cols"][-1][1] + 2 * h and any(abs((y0 + y1) / 2 - y) < 0.55 * h for y in rows)
            if not inside or not any(_overlap((x0, y0, x1, y1), (f["x0"] / sx, f["top"] / sy, f["x1"] / sx, f["bottom"] / sy)) > 0.3 for f in fresh):
                keep.append(w)
        items = keep + [{**f, "px": (f["x0"] / sx, f["top"] / sy, f["x1"] / sx, f["bottom"] / sy)} for f in fresh]
    return tables, [{k: v for k, v in w.items() if k not in ("px", "src")} for w in items] if tables and not given else words


def read_ruled_numbers(clean, table, raw, sx, sy):
    """Bảng có kẻ ô trên trang scan: đọc kỹ lại từng ô số. Trả về {(dòng, cột): {"text", "doubt", "alts"}}."""
    width = max((len(r) for r in raw), default=0)
    text = lambda i, j: re.sub(r"\s", "", raw[i][j] or "") if j < len(raw[i]) else ""
    number = lambda t: sum(ch.isdigit() for ch in t) >= 4 and not re.search(r"[^\W\d_]", t) and "/" not in t
    cols = [j for j in range(width) if sum(number(text(i, j)) for i in range(len(raw))) >= max(2, 0.3 * len(raw))]
    white = np.where(clean > 190, 255, clean).astype(np.uint8)
    keys, whites, raws, out = [], [], [], {}
    for i, row in enumerate(table.rows):
        for j, c in enumerate(row.cells):
            if c is None or j not in cols or re.search(r"[^\W\d_]{2}|/", text(i, j)):
                continue
            x0, y0, x1, y1 = int(c[0] / sx) + 5, int(c[1] / sy) + 4, int(c[2] / sx) - 5, int(c[3] / sy) - 4
            crop = white[max(0, y0):y1, max(0, x0):x1]
            if min(crop.shape, default=0) < 12 or (crop < 150).mean() < 0.001:
                continue
            if is_dash_cell(crop):
                out[(i, j)] = {"text": "-", "doubt": False, "alts": []}
                continue
            keys.append((i, j))
            whites.append((crop, x0, y0))
            raws.append((clean[max(0, y0):y1, max(0, x0):x1], x0, y0))
    if keys:
        eng = "eng" if has_english() else "vie"
        first = _start_cell_reads(whites, [(1.0, 0, FIN_WHITELIST), (0.75, 0, FIN_WHITELIST), (0.5, 0, FIN_WHITELIST), (1.0, 1.5, FIN_WHITELIST)], eng)
        second = _start_cell_reads(raws, [(1.0, 0, ""), (0.75, 0, "")], eng)
        for key, a, b in zip(keys, first(), second()):
            own = [{"text": raw[key[0]][key[1]] or "", "conf": 90, "px": (0, 0, 0, 0)}]
            out[key] = vote_number(list(a) + list(b) + [own])
    return out


FIN_PAGE = re.compile(r"can doi ke toan|tinh hinh tai chinh|ket qua (hoat dong )?kinh doanh|ket qua hoat dong|luu chuyen tien te|bao cao tai chinh")


def layer_words(page, sx, sy, angle, warp):
    """Lớp chữ máy scan đã nhận dạng sẵn, đưa về tọa độ của ảnh đã làm thẳng."""
    out = page.extract_words(x_tolerance_ratio=0.3, y_tolerance=3, keep_blank_chars=False, use_text_flow=True)
    back = np.linalg.inv(np.array([*warp, 1.0]).reshape(3, 3)) if warp else None  # warp là phép đổi từ ảnh thẳng về ảnh gốc
    for w in out:
        w["text"] = w["text"].translate(HOMOGLYPHS).strip()
        mx, my = (w["x0"] + w["x1"]) / 2, (w["top"] + w["bottom"]) / 2
        hw, hh = (w["x1"] - w["x0"]) / 2, (w["bottom"] - w["top"]) / 2
        if warp:
            u, v, t = back @ np.array([mx / sx, my / sy, 1.0])
            mx, my = u / t * sx, v / t * sy
        elif angle:
            mx, my = rotate_point(mx, my, page.width / 2, page.height / 2, angle)
        w["x0"], w["x1"], w["top"], w["bottom"] = mx - hw, mx + hw, my - hh, my + hh
    return [w for w in out if w["text"]]


def blend_layer(words, layer):
    """Trang scan khó đọc mà file có sẵn lớp chữ của máy scan: đối chiếu hai bản đọc, lấp chữ bị mất và thay chữ đọc hỏng.
    Chỉ dùng khi lớp chữ đó đáng tin (phần lớn chữ trùng với bản tự đọc, kể cả dấu tiếng Việt)."""
    def near(a, b):
        wide = min(a["x1"], b["x1"]) - max(a["x0"], b["x0"])
        high = min(a["bottom"], b["bottom"]) - max(a["top"], b["top"])
        return wide > 0.35 * min(a["x1"] - a["x0"], b["x1"] - b["x0"]) and high > 0.4 * min(a["bottom"] - a["top"], b["bottom"] - b["top"])

    n = len(words)
    parent = list(range(n + len(layer)))

    def root(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    for i, w in enumerate(words):
        for j, l in enumerate(layer):
            if near(w, l):
                parent[root(i)] = root(n + j)
    groups = {}
    for i in range(n + len(layer)):
        groups.setdefault(root(i), ([], []))[i >= n].append(words[i] if i < n else layer[i - n])
    plain = lambda t: re.sub(r"[^0-9a-z]", "", bare(t).lower())
    join = lambda ws: "".join(w["text"] for w in sorted(ws, key=lambda w: w["x0"]))
    both = [(join(a), join(b)) for a, b in groups.values() if a and b and len(plain(join(a))) >= 3]
    same = [(a, b) for a, b in both if plain(a) == plain(b)]
    marked = [(a, b) for a, b in same if bare(a) != a]
    if len(both) < 15 or len(same) < 0.55 * len(both) or len(marked) >= 5 and sum(
            re.sub(r"\W", "", a).lower() == re.sub(r"\W", "", b).lower() for a, b in marked) < 0.6 * len(marked):
        return words
    out, forms = [], {}
    for w in words + layer:  # cùng một chữ khác dấu (thuê, thuế): theo cách viết gặp nhiều nhất trên trang
        forms.setdefault(plain(w["text"]), Counter())[w["text"].lower()] += 1
    for own, given in groups.values():
        a, b = join(own), join(given)
        if not given:  # mảnh vụn của hoa văn, chữ ký
            out += [w for w in own if len(plain(w["text"])) >= 3 or w["text"] == "-"]
            continue
        fresh = [{"text": w["text"], "x0": w["x0"], "x1": w["x1"], "top": w["top"], "bottom": w["bottom"], "doubt": False} for w in given]
        if not own:
            out += [w for w in fresh if plain(w["text"])]
            continue
        digits = lambda t: re.sub(r"\D", "", t)
        if plain(a) == plain(b):
            usual = forms.get(plain(a), {})
            keep = fresh if len(own) == len(fresh) == 1 and usual.get(b.lower(), 0) >= usual.get(a.lower(), 0) + 2 else own
            for w in keep:
                w["doubt"] = False
            out += keep
        elif len(digits(a)) >= 2 and len(digits(a)) >= 0.5 * len(plain(a)) and len(digits(b)) >= 0.5 * len(plain(b)):  # hai bản đọc ra hai số khác nhau: để người dùng dò
            unsure = any(w.get("doubt") for w in own)
            keep = fresh if unsure or len(digits(b)) > len(digits(a)) else own
            for w in keep:
                w["doubt"] = True
            out += keep
        elif not plain(b):
            out += own
        else:
            out += fresh
    return out


def analyze_page(pdf_bytes, page_no, use_text_strategy, use_ocr, drop_stamps=True, clean_scan=False, turned=0, fin=False):
    fin_tables = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        page = pdf.pages[page_no - 1]
        kind, photo = page_kind(page), False
        if clean_scan and use_ocr and kind == KIND_SCAN_TEXT:
            kind = KIND_SCAN
        if kind == KIND_SCAN and not use_ocr:
            return {"kind": kind, "words": [], "edges": [], "tables": [], "raw_tables": [], "lines": [],
                    "width": page.width, "height": page.height}

        if kind == KIND_VECTOR:
            words = page.extract_words(extra_attrs=["fontname", "size"], x_tolerance=1.5, y_tolerance=2)
            edges = visible_edges(page)
            found = find_tables(page, use_text_strategy)
        else:
            dpi = OCR_DPI if kind == KIND_SCAN else 200
            rgb_pil = render_rgb(pdf_bytes, page_no - 1, dpi)
            pil = rgb_pil.convert("L")
            turn = upright_page(np.asarray(pil)) if kind == KIND_SCAN and PYMUPDF and not turned else 0
            if turn:
                return analyze_page(single_page_pdf(pdf_bytes, page_no, turn), 1, use_text_strategy, use_ocr, drop_stamps, clean_scan, page_no, fin)
            tinted = whiten_tinted_paper(rgb_pil) if kind == KIND_SCAN else None
            if tinted:
                pil, rgb_pil, pattern = tinted
            r, g, b = rgb_pil.split()
            has_color = max(ImageChops.difference(p, q).getextrema()[1] for p, q in ((r, g), (g, b), (r, b))) > 60
            photo = kind == KIND_SCAN  # mọi trang phải OCR đều đi đường đọc kỹ
            if photo and not tinted and uneven_lighting(np.array(pil)):
                pil = Image.fromarray(flatten_lighting(np.array(pil)))
            if photo:
                pil = Image.fromarray(remove_streaks(np.array(pil)))
            warp = perspective_from_lines(np.array(pil), bool(tinted)) if kind == KIND_SCAN else None
            angle = 0.0 if warp else estimate_skew(pil)
            if warp:
                pil = pil.transform(pil.size, Image.PERSPECTIVE, warp, resample=Image.BICUBIC, fillcolor=255)
                rgb_pil = rgb_pil if not has_color else rgb_pil.transform(rgb_pil.size, Image.PERSPECTIVE, warp, resample=Image.BICUBIC, fillcolor=(255, 255, 255))
            elif angle:
                pil = pil.rotate(angle, resample=Image.BICUBIC, fillcolor=255)
                rgb_pil = rgb_pil if not has_color else rgb_pil.rotate(angle, resample=Image.BICUBIC, fillcolor=(255, 255, 255))
            gray = np.array(pil)
            faded_page = photo and _faded_scan(gray)
            if kind == KIND_SCAN:
                gray = clean_image(gray)
            h_px, w_px = gray.shape
            sx, sy = page.width / w_px, page.height / h_px
            edges, line_mask = detect_photo_lines(gray, sx, sy, bool(tinted), float(np.interp(pattern, (0.04, 0.065), (45.0, 60.0))) if tinted else 60) if photo or warp else detect_lines(gray, sx, sy)
            found = find_tables(page, edges=edges)
            extra = faint_grid_edges(found, gray, sx, sy) if tinted else []
            if extra:
                edges = edges + extra
                found = find_tables(page, edges=edges)
                pad = 4
                for e in extra:
                    line_mask[max(0, int(e["top"] / sy) - pad):int(e["bottom"] / sy) + pad + 1, max(0, int(e["x0"] / sx) - pad):int(e["x1"] / sx) + pad + 1] = True
            if faded_page and sum(len(t.cells) for t in found) < 6:
                recovered, mask, enhanced = _faint_grid(np.asarray(pil), sx, sy)
                if recovered:
                    tables = find_tables(page, edges=recovered)
                    if sum(len(t.cells) for t in tables) > sum(len(t.cells) for t in found):
                        edges, line_mask, found, gray = recovered, mask, tables, enhanced
            if kind == KIND_SCAN:
                def has_ink(box):
                    x0, y0, x1, y1 = int(box[0] / sx), int(box[1] / sy), int(box[2] / sx), int(box[3] / sy)
                    mx, my = max(4, (x1 - x0) // 8), max(4, (y1 - y0) // 8)
                    return (gray[y0 + my:y1 - my, x0 + mx:x1 - mx] < 140).mean() > 0.01

                lost = lost_corner_cells(found, has_ink) if photo else []
                if lost:
                    for x0, y0, x1, y1 in lost:
                        edges += [_line_edge(x0, y0, x1, y0, "h"), _line_edge(x0, y1, x1, y1, "h"),
                                  _line_edge(x0, y0, x0, y1, "v"), _line_edge(x1, y0, x1, y1, "v")]
                    found = find_tables(page, edges=edges)
            clean = gray.copy()
            clean[line_mask] = 255
            if tinted:
                clean = drop_pale_marks(clean, float(np.interp(pattern, (0.04, 0.065), (165.0, 95.0))))

            if kind == KIND_SCAN_TEXT:
                # Dùng lớp chữ có sẵn (nhanh, máy scan đã OCR) nhưng xoay theo ảnh đã làm thẳng
                words = page.extract_words(x_tolerance=1.0, y_tolerance=3, keep_blank_chars=False)
                cx, cy = page.width / 2, page.height / 2
                for w in words:
                    w["text"] = w["text"].translate(HOMOGLYPHS)
                    if angle:
                        mx, my = rotate_point((w["x0"] + w["x1"]) / 2, (w["top"] + w["bottom"]) / 2, cx, cy, angle)
                        hw, hh = (w["x1"] - w["x0"]) / 2, (w["bottom"] - w["top"]) / 2
                        w["x0"], w["x1"], w["top"], w["bottom"] = mx - hw, mx + hw, my - hh, my + hh
                for w in words:  # dấu gạch "–" có chiều cao gần bằng 0 -> nới ra để không bị tách dòng
                    if w["bottom"] - w["top"] < 3:
                        mid = (w["top"] + w["bottom"]) / 2
                        w["top"], w["bottom"] = mid - 3, mid + 3
                        w["tiny"] = True
                height_factor = 1.0
            else:
                # Chỉ OCR riêng các ô bảng thật: bỏ ô khung viền to (bao cả trang) và ô chứa ô khác,
                # nếu không chữ sẽ bị đọc 2 lần
                page_area = page.width * page.height
                cells = [c for t in found for c in t.cells if c and (c[2] - c[0]) * (c[3] - c[1]) < 0.2 * page_area]
                cells = [c for c in cells if not any(
                    o is not c and o[0] >= c[0] - 1 and o[1] >= c[1] - 1 and o[2] <= c[2] + 1 and o[3] <= c[3] + 1
                    for o in cells)]
                cells_px = [(int(c[0] / sx), int(c[1] / sy), int(c[2] / sx), int(c[3] / sy)) for c in cells]
                words = []
                for w in ocr_words(clean, cells_px, photo, gray if photo and not tinted else None):
                    x0, y0, x1, y1 = w["px"]
                    nw = {"text": w["text"], "x0": x0 * sx, "x1": x1 * sx, "top": y0 * sy, "bottom": y1 * sy,
                          "doubt": w.get("doubt", False)}
                    if w.get("alts"):
                        nw["alts"] = w["alts"]
                    if any(o["text"] == nw["text"] and _overlap((nw["x0"], nw["top"], nw["x1"], nw["bottom"]),
                                                              (o["x0"], o["top"], o["x1"], o["bottom"])) > 0.5 for o in words):
                        continue  # chữ trùng
                    words.append(nw)
                height_factor = 1.12
            if kind == KIND_SCAN:
                if tinted or faded_page:
                    words = blend_layer(words, layer_words(page, sx, sy, angle, warp))
                words = drop_scanner_mark(words, page.width, page.height)
                fix_set_phrases(words)
            if tinted:  # khung hoa văn quanh mép giấy bị đọc thành chữ rời rạc nằm ngoài vùng chữ thật
                solid = [w for w in words if sum(ch.isalnum() for ch in w["text"]) >= 3]
                if solid:
                    lo, hi = min(w["x0"] for w in solid) - 5, max(w["x1"] for w in solid) + 5
                    words = [w for w in words if len(w["text"]) > 2 or lo <= (w["x0"] + w["x1"]) / 2 <= hi]
            if kind == KIND_SCAN:
                fin_tables, words = page_fin_tables(clean, words, found, sx, sy, turned or page_no)
            if drop_stamps and has_color:
                words = drop_colored_words(words, np.array(rgb_pil), sx, sy)
            estimate_styles(words, clean < 140, sx, sy, height_factor, photo)

        # Khung viền bao quanh cả trang/vùng chữ không phải bảng -> bỏ, chữ bên trong xử lý như chữ thường
        page_area = page.width * page.height

        def is_frame_cell(c):
            if (c[2] - c[0]) * (c[3] - c[1]) > 0.25 * page_area:
                return True
            # Ô nhiều dòng chỉ coi là khung viền khi đủ rộng (ô "Tên hàng hóa" nhiều dòng vẫn là ô bảng thật)
            return (c[2] - c[0]) > 0.5 * page.width and len(group_lines(words_inside(words, c))) >= 6

        def is_frame_table(t):
            cells = [c for c in t.cells if c]
            n_frame = sum(is_frame_cell(c) for c in cells)
            return n_frame and (len(cells) <= 4 or n_frame / len(cells) > 0.3)

        frames = [t for t in found if is_frame_table(t)]
        found = [t for t in found if not any(t is f for f in frames)]
        if kind != KIND_SCAN:
            fin_tables, _ = page_fin_tables(None, words, found, 72 / 300, 72 / 300, page_no, given=True)
        raw_tables = [table_from_words(t, words) if kind != KIND_VECTOR else t.extract() for t in found]

        if kind == KIND_SCAN:  # chữ trong bảng scan: cỡ to lạc loài do đo nhầm nét -> cỡ chung của bảng
            for t in found:
                inside = [w for c in t.cells if c for w in words_inside(words, c)]
                if len(inside) >= 12:
                    usual = float(np.median([w["size"] for w in inside]))
                    for w in inside:
                        if w["size"] > 1.25 * usual:
                            w["size"] = usual

        # Bảng dùng cho kiểu bố cục
        tables = []
        for t in found:
            cells = [c for c in t.cells if c and not is_frame_cell(c)]
            cells = [c for c in cells if words_inside(words, c) or (c[3] - c[1]) > 4]
            if not cells:
                continue
            bbox = (min(c[0] for c in cells), min(c[1] for c in cells), max(c[2] for c in cells), max(c[3] for c in cells))
            if not words_inside(words, bbox) or any(_overlap(bbox, x["bbox"]) > 0.5 for x in tables):
                continue
            tables.append({"bbox": bbox, "cells": cells})
        in_table = set()
        for t in tables:  # chữ nằm trong vùng bảng mà không thuộc ô nào vẫn phải giữ lại như chữ thường
            for c in t["cells"]:
                in_table.update(id(w) for w in words_inside(words, c))
        free_words = [w for w in words if id(w) not in in_table]
        return {
            "fin_reads": [read_ruled_numbers(clean, t, raw, sx, sy) for t, raw in zip(found, raw_tables)]
            if kind == KIND_SCAN and found and (fin or FIN_PAGE.search(_fin_plain(" ".join(w["text"] for w in words)))) else None,
            "fin_tables": fin_tables, "table_boxes": [tuple(t.bbox) for t in found], "turned": bool(turned),
            "kind": kind, "photo": photo, "words": words, "edges": edges, "tables": tables, "raw_tables": raw_tables,
            "lines": group_lines(free_words), "width": page.width, "height": page.height,
        }


def _overlap(a, b):
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    return max(w, 0) * max(h, 0) / max(1e-6, (a[2] - a[0]) * (a[3] - a[1]))


def table_from_words(t, words):
    raw = []
    for row in t.rows:
        cells = [None if c is None else text_of(words_inside(words, c)) for c in row.cells]
        for i, c in enumerate(row.cells):
            # Ô gộp ngang chứa "nhãn ....... số": đưa từng cụm về đúng cột của nó để số nằm riêng, lọc và cộng được
            span = i + 1
            while c is not None and span < len(row.cells) and row.cells[span] is None:
                span += 1
            if span - i < 2:
                continue
            lines = group_lines(words_inside(words, c))
            if len(lines) != 1 or len(lines[0]["segments"]) < 2:
                continue
            lefts = [next((r.cells[j][0] for r in t.rows if r.cells[j]), None) for j in range(i, span)]
            slots = {}
            for seg in lines[0]["segments"]:
                mid = sum(seg_box(seg)) / 2
                col = max((j for j, x in enumerate(lefts) if x is not None and x <= mid), default=0)
                slots.setdefault(col, []).append(sanitize_excel_text(" ".join(w["text"] for w in seg)))
            for j in range(span - i):
                cells[i + j] = " ".join(slots[j]) if j in slots else (None if j else "")
        raw.append(cells)
    return raw


# ============================================================================
# CHẾ ĐỘ 1: Giữ nguyên bố cục trang
# ============================================================================
def cluster(values, tol):
    out = []
    for v in sorted(values):
        if out and v - out[-1] <= tol:
            continue
        out.append(v)
    return out


def make_font(words, default_size=10):
    if not words:
        return Font(name="Times New Roman", size=default_size)
    name = font_style(words[0].get("fontname"))[0]
    styles = [font_style(w.get("fontname")) for w in words]
    bold = sum(s[1] for s in styles) > len(styles) / 2
    italic = sum(s[2] for s in styles) > len(styles) / 2
    size = Counter(round(w.get("size", default_size) * 2) / 2 for w in words).most_common(1)[0][0]
    size = max(1.0, min(409.0, float(size)))
    return Font(name=name, bold=bold, italic=italic, size=size)


def words_value(words, seps, number_style):
    """Ghép chữ thành giá trị ô, giữ đậm/nghiêng/cỡ chữ từng đoạn. seps[i] = khoảng cách đứng TRƯỚC chữ thứ i."""
    text = "".join(sep + sanitize_excel_text(w["text"]) for sep, w in zip(seps, words))
    num, fmt = parse_number(text, number_style)
    if num is not None:
        return num, fmt, make_font(words)
    runs = []
    for sep, w in zip(seps, words):
        sz = max(1.0, min(409.0, float(round(w.get("size", 10) * 2) / 2)))
        style = font_style(w.get("fontname"))[1:] + (sz,)
        piece = sanitize_excel_text(w["text"])
        if runs and runs[-1][0] == style:
            runs[-1][1] += sep + piece
        elif runs:
            runs[-1][1] += sep
            runs.append([style, piece])
        else:
            runs.append([style, sep + piece])
    if len(runs) == 1:
        return text, None, make_font(words)
    name = font_style(words[0].get("fontname"))[0]
    rich = CellRichText()
    for (bold, italic, size), t in runs:
        rich.append(TextBlock(InlineFont(rFont=name, b=bold, i=italic, sz=size), t))
    return rich, None, make_font(words)


def segments_value(segs, number_style):
    """Một hay nhiều cụm chữ trên cùng 1 dòng -> 1 ô; khoảng trống giữa các cụm được giữ bằng dấu cách."""
    words, seps = [], []
    for seg in segs:
        for i, w in enumerate(seg):
            if not words:
                seps.append("")
            elif i:
                seps.append(" ")
            else:
                gap = w["x0"] - words[-1]["x1"]
                seps.append(" " * max(1, min(60, round(gap / (0.25 * max(w.get("size", 10), 1))))))
            words.append(w)
    return words_value(words, seps, number_style)


def cell_value(lines, cell_width, number_style):
    """Chữ nhiều dòng trong 1 ô bảng: chỉ xuống dòng ở chỗ bản gốc CỐ Ý xuống dòng (VD "STT" / "(No.)"),
    còn dòng dài tự tràn thì nối lại để Excel tự ngắt."""
    words, seps, prev = [], [], None
    for line in lines:
        ws_ = [w for seg in line["segments"] for w in seg]
        for i, w in enumerate(ws_):
            if not words:
                seps.append("")
            elif i:
                seps.append(" ")
            else:
                room = cell_width - (prev[-1]["x1"] - prev[0]["x0"])
                new_style = {font_style(p.get("fontname")) for p in prev}.isdisjoint(font_style(p.get("fontname")) for p in ws_)
                seps.append("\n" if new_style or room > (w["x1"] - w["x0"]) + 12 else " ")
            words.append(w)
        prev = ws_
    return words_value(words, seps, number_style)


def pt_to_col_width(pt):
    return max(0.5, round((pt * 1.04 / 0.75 - 5) / 7, 2))


def has_edge(edges, orient, coord, a, b, tol=2.0):
    need = (b - a) * 0.5
    for e in edges:
        if e["orientation"] != orient:
            continue
        if orient == "h":
            if abs(e["top"] - coord) <= tol and min(e["x1"], b) - max(e["x0"], a) >= need:
                return True
        elif abs(e["x0"] - coord) <= tol and min(e["bottom"], b) - max(e["top"], a) >= need:
            return True
    return False


INDENT_PT = 6.75  # 1 nấc thụt lề của Excel ~ 9 pixel
START_TOL = 8.0  # chữ bắt đầu lệch đường kẻ cột không quá mức này thì coi như thẳng cột


def seg_box(seg):
    return min(w["x0"] for w in seg), max(w["x1"] for w in seg)


def pair_side_by_side(lines):
    """Hai khối chữ nằm cạnh nhau nhưng lệch nhau vài điểm theo chiều dọc (VD tiêu đề hoá đơn và Ký hiệu/Số)
    -> đưa về chung 1 hàng Excel, tránh các hàng xen kẽ chồng lên nhau."""
    pairs = []
    for i, a in enumerate(lines):
        for j in range(i + 1, len(lines)):
            b = lines[j]
            if b["top"] >= a["bottom"]:
                break
            overlap = min(a["bottom"], b["bottom"]) - b["top"]
            if overlap < 0.25 * min(a["bottom"] - a["top"], b["bottom"] - b["top"]):
                continue
            boxes = [seg_box(s) for s in a["segments"]], [seg_box(s) for s in b["segments"]]
            if any(p[0] < q[1] + 4 and q[0] < p[1] + 4 for p in boxes[0] for q in boxes[1]):
                continue
            pairs.append((overlap, i, j))
    used, out = set(), []
    for _, i, j in sorted(pairs, key=lambda p: -p[0]):
        if i in used or j in used:
            continue
        used.update((i, j))
        a, b = lines[i], lines[j]
        top = (a["top"] + b["top"]) / 2
        out.append({
            "top": top,
            "bottom": top + max(a["bottom"] - a["top"], b["bottom"] - b["top"]),
            "segments": sorted(a["segments"] + b["segments"], key=lambda s: seg_box(s)[0]),
        })
    out += [l for i, l in enumerate(lines) if i not in used]
    return sorted(out, key=lambda l: l["top"])


def centered_segments(lines, c_left, c_right):
    """id các cụm chữ được căn giữa: giữa trang, hoặc cùng trục giữa với dòng ngay trên/dưới (khối chữ ký, tiêu đề)."""
    items = [(l["top"], *seg_box(s), s, len(l["segments"])) for l in lines for s in l["segments"]]
    result = set()
    for top, x0, x1, seg, n in items:
        if x0 - c_left <= 15:
            continue
        mid = (x0 + x1) / 2
        near = [o for o in items if o[3] is not seg and abs(o[0] - top) <= 30]
        same_mid = any(abs((o[1] + o[2]) / 2 - mid) <= 3 and abs(o[1] - x0) > 3 for o in near)
        same_left = any(abs(o[1] - x0) <= 2 for o in near)
        page_mid = n == 1 and abs(mid - (c_left + c_right) / 2) <= 0.03 * (c_right - c_left)
        if same_mid or (page_mid and not same_left):
            result.add(id(seg))
    return result


def gutter_columns(lines):
    """Trang KHÔNG có bảng kẻ ô: số vạch cột ít nhất sao cho mọi khoảng trống giữa các cụm chữ đều có 1 vạch."""
    gaps = sorted(
        ((seg_box(a)[1], seg_box(b)[0]) for l in lines for a, b in zip(l["segments"], l["segments"][1:])),
        key=lambda g: g[1],
    )
    cuts = []
    for lo, hi in gaps:
        if not cuts or cuts[-1] < lo:
            cuts.append(hi)
    return cuts


PAGE_NUMBER = re.compile(r"^(trang|page)?[\s\-–]*\d{1,3}([\s\-–]*|\s*(/|of)\s*\d{1,3})$", re.I)


def join_pages(pages):
    """Gộp nhiều trang vào một sheet: bảng chạy tiếp sang trang sau được đưa về đúng vạch cột của trang trước
    (mỗi trang scan bị xê dịch vài điểm) và đánh dấu "joined" để nối liền, không chừa hàng trống."""
    def columns(t):
        return cluster([x for c in t["cells"] for x in (c[0], c[2])], 3.0)

    def text(l):
        return " ".join(w["text"] for s in l["segments"] for w in s)

    out = []
    for p in pages:
        p = dict(p)
        prev = out[-1] if out else None
        if prev and prev["tables"] and p["tables"]:
            last = max(prev["tables"], key=lambda t: t["bbox"][3])
            first = min(p["tables"], key=lambda t: t["bbox"][1])
            old, new = columns(first), columns(last)
            if len(old) == len(new) >= 3 and max(abs(a - b) for a, b in zip(old, new)) <= 15:
                def move(x):
                    if x <= old[0]:
                        return x + new[0] - old[0]
                    return x + new[-1] - old[-1] if x >= old[-1] else float(np.interp(x, old, new))

                def shift(w):
                    mid = (w["x0"] + w["x1"]) / 2
                    d = move(mid) - mid
                    return {**w, "x0": w["x0"] + d, "x1": w["x1"] + d}

                moved = {id(w): shift(w) for w in p["words"]}
                same = {}
                p["words"] = list(moved.values())
                p["lines"] = [{**l, "segments": [[moved.get(id(w)) or same.setdefault(id(w), shift(w)) for w in s]
                                                 for s in l["segments"]]} for l in p["lines"]]
                p["edges"] = [{**e, "x0": move(e["x0"]), "x1": move(e["x1"])} for e in p["edges"]]
                p["tables"] = [{**t, "bbox": (move(t["bbox"][0]), t["bbox"][1], move(t["bbox"][2]), t["bbox"][3]),
                                "cells": [(move(c[0]), c[1], move(c[2]), c[3]) for c in t["cells"]]} for t in p["tables"]]
                below = [l for l in prev["lines"] if l["bottom"] > last["bbox"][3] + 2]
                above = [l for l in p["lines"] if l["top"] < first["bbox"][1] - 2]
                if all(PAGE_NUMBER.match(text(l)) for l in below + above):  # giữa hai phần bảng chỉ có số trang
                    prev["lines"] = [l for l in prev["lines"] if not any(l is b for b in below)]
                    p["lines"] = [l for l in p["lines"] if not any(l is a for a in above)]
                    p["joined"] = True
        out.append(p)
    return out


def number_styles(pages, number_style):
    """Kiểu số cho từng cột của từng bảng, và cho chữ ngoài bảng (dòng Tổng nằm dưới bảng...).
    Trả về ({(trang, ô): kiểu}, kiểu ngoài bảng)."""
    chains, result = [], {}
    for pi, p in enumerate(pages):
        order = sorted(range(len(p["tables"])), key=lambda i: p["tables"][i]["bbox"][1])
        for k, i in enumerate(order):
            if k == 0 and p.get("joined") and chains:
                chains[-1].append((pi, p["tables"][i]))
            else:
                chains.append([(pi, p["tables"][i])])
    free = []
    for chain in chains:
        columns = []  # [mép trái, [(khóa, chữ)]]
        for pi, t in chain:
            for c in sorted(t["cells"], key=lambda c: c[1]):
                col = next((x for x in columns if abs(x[0] - c[0]) <= 3), None)
                if col is None:
                    col = [c[0], []]
                    columns.append(col)
                col[1].append(((pi, c), text_of(words_inside(pages[pi]["words"], c))))
        left = min((x[0] for x in columns), default=0)
        for x, items in columns:
            header = next((v for _, v in items if v), "")
            style = column_style([v for _, v in items], number_style, header, first=x <= left + 3)
            result.update((key, style) for key, _ in items)
            if isinstance(style, ColumnStyle):
                free += [v for _, v in items]
    for p in pages:
        free += [text_of(seg) for l in p["lines"] for seg in l["segments"][1:]]
    return result, column_style(free, number_style)


TOTAL_ROW = re.compile(r"^(tổng|tống|cộng|total)\b", re.I)


def check_totals(page_results, number_style):
    """Cộng từng cột số rồi so với dòng Tổng/Cộng của chính tài liệu. Khớp tuyệt đối: bỏ dấu nghi ngờ trên cả cột.
    Lệch mà có đúng một ô nghi ngờ, thay bằng lượt đọc khác của ô đó thì khớp: sửa ô đó và vẫn tô vàng.
    Trả về [{"column", "sum", "total", "rows", "fixed"}]."""
    if number_style == NUM_TEXT:
        return []
    # join_pages chép lại các chữ khi dời cột, nên giữ đường về chữ gốc
    pages = []
    for _, p in page_results:
        for w in p["words"]:
            w["src"] = w
        pages.append({**p, "lines": pair_side_by_side(p["lines"])})
    try:
        pages = join_pages(pages)
        styles, free_style = number_styles(pages, number_style)
        chains = []
        for pi, p in enumerate(pages):
            for k, t in enumerate(sorted(p["tables"], key=lambda t: t["bbox"][1])):
                if k == 0 and p.get("joined") and chains:
                    chains[-1].append((pi, t))
                else:
                    chains.append([(pi, t)])
        reports = []
        for chain in chains:
            rows = []  # mỗi hàng: [(mép trái, các chữ, kiểu số)]
            for pi, t in chain:
                by_top = {}
                for c in t["cells"]:
                    by_top.setdefault(round(c[1]), []).append((c[0], words_inside(pages[pi]["words"], c), styles.get((pi, c), number_style)))
                rows += [sorted(by_top[y], key=lambda c: c[0]) for y in sorted(by_top)]
            pi, t = chain[-1]
            under = [l for l in pages[pi]["lines"] if 0 <= l["top"] - t["bbox"][3] + 3 <= 40]
            if under and TOTAL_ROW.match(text_of(under[0]["segments"][0])):  # dòng Tổng không kẻ khung ngay dưới bảng
                edges = sorted({c[0] for c in t["cells"]})
                rows.append([(max((x for x in edges if x <= sum(seg_box(s)) / 2), default=edges[0]), s, free_style)
                             for s in under[0]["segments"]])
            label = [next((text_of(ws) for _, ws, _ in r if ws), "") for r in rows]
            marks = [i for i, l in enumerate(label) if TOTAL_ROW.match(l)]
            if len(marks) != 1 or len(rows) < 4:
                continue
            at = marks[0]
            body = rows[1:at] if at > len(rows) / 2 else rows[at + 1:]
            for x, words, style in rows[at]:
                total = parse_number(text_of(words), style)[0]
                if total is None:
                    continue
                items = []
                for r in body:
                    cell = next((c for c in r if abs(c[0] - x) <= 4), None)
                    value = parse_number(text_of(cell[1]), cell[2])[0] if cell and cell[1] else None
                    if value is not None:
                        items.append((value, cell))
                if len(items) < 2:
                    continue
                got = round(sum(v for v, _ in items), 6)
                header = next((text_of(c[1]) for c in rows[0] if abs(c[0] - x) <= 4), "") if at else ""
                fixed = None
                if got != total:
                    options = []
                    for v, cell in items:
                        if len(cell[1]) == 1 and cell[1][0].get("alts"):
                            for alt in cell[1][0]["alts"]:
                                new = parse_number(alt, cell[2])[0]
                                if new is not None and abs(got - v + new - total) < 1e-6:
                                    options.append((cell[1][0], alt))
                    if len(options) == 1:
                        w, alt = options[0]
                        fixed = (w["text"], alt)
                        for one in (w, w["src"]):
                            one["text"], one["doubt"] = alt, True
                        got = total
                elif not any(ambiguous_number(text_of(c[1]), c[2]) for _, c in items):
                    for w in [w for _, c in items for w in c[1]] + list(words):
                        w["doubt"] = w["src"]["doubt"] = False
                if 0.5 * abs(total) <= abs(got) <= 2 * abs(total):  # cột trung bình (năng suất...) thì tổng không phải phép cộng
                    reports.append({"column": header, "sum": got, "total": total, "rows": len(items), "fixed": fixed,
                                    "rounding": 0 < abs(got - total) <= len(items) * 0.5 * 10 ** -max(len(f"{v:.6f}".rstrip("0").split(".")[1]) for v, _ in items) * 0.5})
        return reports
    finally:
        for _, p in page_results:
            for w in p["words"]:
                w.pop("src", None)


def vn_number(v):
    text = f"{v:,.6f}".rstrip("0").rstrip(".")
    return text.translate(str.maketrans(",.", ".,"))


def show_totals(checks):
    """Báo kết quả đối chiếu với dòng Tổng trong tài liệu."""
    for c in checks:
        name = f"Cột **{c['column']}**" if c["column"] else "Một cột số"
        if c["fixed"]:
            st.warning(f"{name}: đã sửa {c['fixed'][0]} thành {c['fixed'][1]} để khớp dòng Tổng {vn_number(c['total'])}. Hãy dò lại ô này.")
        elif c["sum"] == c["total"]:
            st.info(f"✅ {name}: cộng {c['rows']} dòng được {vn_number(c['sum'])}, khớp dòng Tổng.")
        elif c["rounding"]:
            st.info(f"{name}: cộng {c['rows']} dòng được {vn_number(c['sum'])}, dòng Tổng ghi {vn_number(c['total'])} "
                    f"(lệch {vn_number(abs(c['sum'] - c['total']))}, có thể do bản gốc làm tròn).")
        else:
            st.warning(f"⚠️ {name}: cộng {c['rows']} dòng được {vn_number(c['sum'])}, nhưng dòng Tổng ghi {vn_number(c['total'])} "
                       f"(lệch {vn_number(abs(c['sum'] - c['total']))}). Có thể một số bị đọc sai, hãy dò lại cột này.")


def mark_ambiguous(cell, fill):
    cell.fill = fill
    cell.comment = Comment("Dấu chấm/phẩy ở số này có thể là hàng nghìn hoặc thập phân, hãy dò lại với bản gốc.", "PDF")


def render_pages_to_sheet(ws, pages_data, number_style):
    thin = Side(style="thin", color="000000")
    doubt_fill = PatternFill("solid", start_color="FFF2CC")  # số OCR đọc chưa chắc chắn
    occupied = {}  # (hàng, cột) -> ô gốc của vùng gộp
    placed = set()

    def target_cell(r, c):
        return occupied.get((r, c)) or ws.cell(row=r, column=c)

    def append_text(cell, value):
        if cell.value in (None, ""):
            set_safe_cell(cell, value)
        elif value not in (None, ""):
            base = sanitize_excel_text(cell.value)
            extra = sanitize_excel_text(value)
            set_safe_cell(cell, f"{base} {extra}".strip())

    pages_data = [p for p in pages_data if p["words"]] or pages_data[:1]
    pages_data = join_pages([{**p, "lines": pair_side_by_side(p["lines"])} for p in pages_data])
    cell_styles, free_style = number_styles(pages_data, number_style)

    # Ô bảng có 1 dòng nhưng chữ chia thành nhiều cụm cách xa nhau (VD: "Trọng lượng hàng :    19.965   (Kg)")
    # -> chia ô theo các cột sẵn có của bảng, giữ nguyên căn trái/phải như PDF
    split_cells = {}
    for pi, p in enumerate(pages_data):
        for t in p["tables"]:
            for c in t["cells"]:
                ls = group_lines(words_inside(p["words"], c))
                if len(ls) == 1 and len(ls[0]["segments"]) >= 2:
                    split_cells[(pi, c)] = ls[0]["segments"]

    # ---- Lưới cột: CHỈ theo đường kẻ dọc của bảng, không bao giờ thêm cột theo vị trí chữ.
    # Trang không có bảng kẻ ô thì mới chia cột theo khoảng trống giữa các cụm chữ.
    ANCHOR_TOL = 20.0
    all_words = [w for p in pages_data for w in p["words"]]
    right = max([p["width"] for p in pages_data] + [0])
    xs = cluster([x for p in pages_data for t in p["tables"] for c in t["cells"] for x in (c[0], c[2])], 3.0)
    if len(xs) < 4:
        xs = cluster(xs + gutter_columns([l for p in pages_data for l in p["lines"]]), 3.0)
    if all_words:
        lft = min(w["x0"] for w in all_words)
        rgt = max(w["x1"] for w in all_words) + 3
        if right:
            rgt = min(rgt, right)
        if not xs or lft < xs[0] - ANCHOR_TOL:
            xs = [lft] + xs
        if not xs or rgt > xs[-1] + ANCHOR_TOL:
            xs = xs + [rgt]
    xs = sorted(xs)
    if len(xs) < 2:
        xs = [0, right or 595]
    c_left, c_right = xs[0], xs[-1]
    left = xs[0]
    ncols = len(xs) - 1
    xs_arr = np.array(xs)

    def col_of(x):
        return int(np.abs(xs_arr - x).argmin()) + 1

    def plan_segments(segs, lo, hi, centered):
        """Chia các cụm chữ của 1 dòng vào các cột lo..hi. Trả về [(các cụm, cột đầu, cột cuối, căn lề, nấc thụt lề)].
        Hai cụm mà giữa chúng không có đường kẻ cột nào thì nằm chung 1 ô."""
        groups, starts = [[segs[0]]], [lo]
        for seg in segs[1:]:
            x0, x1 = seg_box(seg)
            prev_x1 = seg_box(groups[-1][-1])[1]
            cuts = [c for c in range(starts[-1] + 1, hi + 1)
                    if prev_x1 - 2 <= xs[c - 1] <= x0 + START_TOL and xs[hi] - xs[c - 1] >= x1 - x0]
            if cuts:
                groups.append([seg])
                starts.append(cuts[-1])
            else:
                groups[-1].append(seg)
        plans = []
        for i, group in enumerate(groups):
            a, b = starts[i], (starts[i + 1] - 1 if i + 1 < len(starts) else hi)
            x0, x1 = seg_box(group[0])[0], seg_box(group[-1])[1]
            if len(group) == 1 and id(group[0]) in centered:
                # Vùng cột có trục giữa trùng trục giữa của chữ; ưu tiên gộp hết chiều rộng
                options = [(abs((xs[p - 1] + xs[q]) / 2 - (x0 + x1) / 2), p, q)
                           for p in range(a, b + 1) for q in range(p, b + 1) if xs[q] - xs[p - 1] >= x1 - x0 + 4]
                full = [o for o in options if o[1:] == (a, b) and o[0] <= START_TOL]
                best = full[0] if full else min(options, default=None)
                if best and best[0] <= 12:
                    plans.append((group, best[1], best[2], "center", 0))
                    continue
                # Không có vùng cột cân đối: đặt đúng vị trí bằng thụt lề từ mép phải nếu mép phải gần hơn
                if xs[b] - x1 < x0 - xs[a - 1]:
                    plans.append((group, a, b, "right", int(round(max(xs[b] - x1, 0) / INDENT_PT))))
                    continue
            elif xs[b] - x1 <= START_TOL and x0 - xs[a - 1] > max(START_TOL, xs[b] - x1):
                plans.append((group, a, b, "right", 0))
                continue
            c = max([k for k in range(a, b + 1) if xs[k - 1] <= x0 + START_TOL and xs[b] - xs[k - 1] >= x1 - x0], default=a)
            offset = x0 - xs[c - 1]
            plans.append((group, c, b, "left", int(round(offset / INDENT_PT)) if offset > START_TOL else 0))
        return plans

    for i in range(len(xs) - 1):
        ws.column_dimensions[get_column_letter(i + 1)].width = pt_to_col_width(xs[i + 1] - xs[i])

    row_cursor, page_breaks, top_margin = 1, [], None
    for p_index, pdata in enumerate(pages_data):
        ys = [y for t in pdata["tables"] for c in t["cells"] for y in (c[1], c[3])]
        ys += [l["top"] - 1 for l in pdata["lines"]]
        last_bottom = max([l["bottom"] + 2 for l in pdata["lines"]] + [t["bbox"][3] for t in pdata["tables"]] + [0])
        ys = cluster(ys + [last_bottom], 1.2)
        if len(ys) < 2:
            continue
        if top_margin is None:
            top_margin = ys[0]
        ys_arr = np.array(ys)
        base = row_cursor

        def row_of(y):
            return int(np.abs(ys_arr - y).argmin()) + base

        heights = {base + i: max(ys[i + 1] - ys[i], 1) for i in range(len(ys) - 1)}
        for line in pdata["lines"]:  # dòng chữ không được thấp hơn chiều cao chữ (tránh bị cắt nửa chữ)
            r = row_of(line["top"] - 1)
            heights[r] = max(heights.get(r, 0), line["bottom"] - line["top"] + 1.5)
        for r, h in heights.items():
            ws.row_dimensions[r].height = round(max(1.0, min(409.0, float(h))), 2)

        # Bảng
        for t in pdata["tables"]:
            for cell_box in t["cells"]:
                x0, top, x1, bottom = cell_box
                r1, r2 = row_of(top), row_of(bottom) - 1
                c1, c2 = col_of(x0), col_of(x1) - 1
                if r2 < r1 or c2 < c1:
                    continue
                style = cell_styles.get((p_index, cell_box), number_style)
                cw = [w for w in words_inside(pdata["words"], (x0, top, x1, bottom)) if id(w) not in placed]
                placed.update(id(w) for w in cw)
                area = [(rr, cc) for rr in range(r1, r2 + 1) for cc in range(c1, c2 + 1)]
                if any(k in occupied for k in area):
                    if cw:
                        append_text(target_cell(r1, c1), text_of(cw))
                    continue
                segs = split_cells.get((p_index, cell_box))
                if segs and c2 > c1:
                    for k in area:
                        occupied[k] = ws.cell(row=k[0], column=k[1])
                    for group, a, b, align, indent in plan_segments(segs, c1, c2, set()):
                        value, fmt, font = segments_value(group, free_style if style is number_style else style)
                        target = ws.cell(row=r1, column=a)
                        set_safe_cell(target, value)
                        target.font = font
                        if any(w.get("doubt") for seg in group for w in seg):
                            target.fill = doubt_fill
                        target.alignment = Alignment(horizontal=align, vertical="center", indent=indent, shrink_to_fit=True)
                        if fmt:
                            target.number_format = fmt
                        for rr in range(r1, r2 + 1):
                            for cc in range(a, b + 1):
                                occupied[(rr, cc)] = target
                        if b > a or r2 > r1:
                            ws.merge_cells(start_row=r1, start_column=a, end_row=r2, end_column=b)
                else:
                    segs = None
                cell = ws.cell(row=r1, column=c1)
                if not segs:
                    for k in area:
                        occupied[k] = cell
                h_align, multi_line = "left", False
                if cw and not segs:
                    lines = group_lines(cw)
                    multi_line = len(lines) > 1
                    value, fmt, font = cell_value(lines, x1 - x0, style)
                    set_safe_cell(cell, value)
                    if fmt:
                        cell.number_format = fmt
                    cell.font = font
                    if any(w.get("doubt") for w in cw):
                        cell.fill = doubt_fill
                    if fmt and ambiguous_number(text_of(cw), style):
                        mark_ambiguous(cell, doubt_fill)
                    gap_l = min(w["x0"] for w in cw) - x0
                    gap_r = x1 - max(w["x1"] for w in cw)
                    lefts = [min(w["x0"] for seg in l["segments"] for w in seg) for l in lines]
                    rights = [max(w["x1"] for seg in l["segments"] for w in seg) for l in lines]
                    if len(lines) > 1 and max(lefts) - min(lefts) <= 2 and max(rights) - min(rights) > 4:
                        h_align = "left"  # đoạn văn nhiều dòng thẳng mép trái
                    elif abs(gap_l - gap_r) <= max(3, (0.25 if pdata.get("photo") else 0.15) * (x1 - x0)):
                        h_align = "center"
                    elif gap_r < gap_l:
                        h_align = "right"
                if not segs:
                    cell.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=multi_line, shrink_to_fit=not multi_line)
                if not segs and (r2 > r1 or c2 > c1):
                    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
                edges = pdata["edges"]
                b_top = thin if has_edge(edges, "h", top, x0, x1) else None
                b_bot = thin if has_edge(edges, "h", bottom, x0, x1) else None
                b_left = thin if has_edge(edges, "v", x0, top, bottom) else None
                b_right = thin if has_edge(edges, "v", x1, top, bottom) else None
                for rr in range(r1, r2 + 1):
                    for cc in range(c1, c2 + 1):
                        ws.cell(row=rr, column=cc).border = Border(
                            top=b_top if rr == r1 else None,
                            bottom=b_bot if rr == r2 else None,
                            left=b_left if cc == c1 else None,
                            right=b_right if cc == c2 else None,
                        )

        # Chữ ngoài bảng: mỗi dòng nằm gọn trong 1 ô gộp ngang (dòng có 2 khối cạnh nhau thì 2 ô),
        # giữ căn trái / giữa / phải như PDF
        centered = centered_segments(pdata["lines"], c_left, c_right)
        for line in pdata["lines"]:
            r = row_of(line["top"] - 1)
            for group, c1, c2, align, indent in plan_segments(line["segments"], 1, ncols, centered):
                value, fmt, font = segments_value(group, number_style if group[0] is line["segments"][0] else free_style)
                if (r, c1) in occupied or ws.cell(row=r, column=c1).value not in (None, ""):
                    append_text(target_cell(r, c1), str(value))
                    continue
                for cc in range(c1 + 1, c2 + 1):  # không gộp đè lên ô đã có nội dung / ô bảng
                    if (r, cc) in occupied or ws.cell(row=r, column=cc).value not in (None, ""):
                        c2 = cc - 1
                        break
                cell = ws.cell(row=r, column=c1)
                set_safe_cell(cell, value)
                cell.font = font
                if any(w.get("doubt") for seg in group for w in seg):
                    cell.fill = doubt_fill
                cell.alignment = Alignment(horizontal=align, vertical="top", indent=indent, shrink_to_fit=True)
                if fmt:
                    cell.number_format = fmt
                for cc in range(c1, c2 + 1):
                    occupied[(r, cc)] = cell
                if c2 > c1:
                    ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)

        if p_index < len(pages_data) - 1 and pages_data[p_index + 1].get("joined"):
            row_cursor += len(ys) - 1  # bảng chạy tiếp: hàng đầu trang sau nằm ngay dưới hàng cuối trang này
            page_breaks.append(row_cursor - 1)
            continue
        row_cursor += len(ys)
        if p_index < len(pages_data) - 1:
            page_breaks.append(row_cursor - 1)
            row_cursor += 1

    for r in page_breaks:
        ws.row_breaks.append(Break(id=r))
    first = pages_data[0]
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape" if first["width"] > first["height"] else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1 if len(pages_data) == 1 else 0  # 1 trang PDF = đúng 1 trang in
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = round(max(left, 10) / 72, 2)
    ws.page_margins.top = ws.page_margins.bottom = round(max(top_margin or 36, 10) / 72, 2)
    ws.page_margins.header = ws.page_margins.footer = 0
    ws.sheet_view.showGridLines = False


def build_layout_excel(page_results, number_style, one_sheet_per_page):
    """page_results: list (số trang, dữ liệu trang)."""
    wb = Workbook()
    wb.remove(wb.active)
    if one_sheet_per_page:
        for p, pdata in page_results:
            render_pages_to_sheet(wb.create_sheet(f"Trang {p}"), [pdata], number_style)
    else:
        render_pages_to_sheet(wb.create_sheet("PDF"), [d for _, d in page_results], number_style)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ============================================================================
# CHẾ ĐỘ 2: Chỉ lấy dữ liệu bảng
# ============================================================================
def unique_columns(header):
    cols, seen = [], {}
    for i, name in enumerate(header, start=1):
        name = clean_cell(name) or f"Cột {i}"
        if name in seen:
            seen[name] += 1
            name = f"{name} ({seen[name]})"
        else:
            seen[name] = 1
        cols.append(name)
    return cols


def table_to_df(raw, first_row_header):
    rows = [r for r in raw if r and any(clean_cell(c) for c in r)]
    if not rows:
        return None
    width = max(len(r) for r in rows)
    rows = [list(r) + [None] * (width - len(r)) for r in rows]
    if not first_row_header or len(rows) < 2:
        data = [[clean_cell(c) for c in r] for r in rows]
        return pd.DataFrame(data, columns=[f"Cột {i}" for i in range(1, width + 1)])
    header = rows[0]
    parent = []
    for i, c in enumerate(header):
        parent.append(clean_cell(c) if c is not None else (parent[-1] if i else ""))
    body = rows[1:]
    has_span = any(c is None for c in header[1:])
    if has_span and body and sum(c is None for c in body[0]) >= width / 2:
        sub = body[0]
        names = []
        for i in range(width):
            child = clean_cell(sub[i])
            spanned = (header[i] is None) or (i + 1 < width and header[i + 1] is None)
            names.append(f"{parent[i]} - {child}" if child and spanned and parent[i] else (child or parent[i]))
        body = body[1:]
    else:
        names = parent
    data = [[clean_cell(c) for c in r] for r in body]
    df = pd.DataFrame(data, columns=unique_columns(names))
    keep = [c for c in df.columns if not c.startswith("Cột ") or (df[c] != "").any()]
    return df[keep]


def tables_from_results(page_results, first_row_header):
    def is_data_row(raw):
        """Dòng đầu là dữ liệu (STT là số và có thêm con số khác): phần tiếp của bảng trang trước, không có tiêu đề."""
        row = next((r for r in raw if r and any(clean_cell(c) for c in r)), [])
        cells = [clean_cell(c) for c in row]
        return len(cells) >= 3 and re.fullmatch(r"\d{1,4}", cells[0]) and any(
            WELL_FORMED_NUMBER.match(c) and not re.fullmatch(r"\(\d{1,2}\)", c) for c in cells[2:]) and any(
            re.search(r"[^\W\d_]", c) for c in cells[1:])

    out = []
    for p, pdata in page_results:
        for i, raw in enumerate(pdata["raw_tables"]):
            headless = first_row_header and i == 0 and is_data_row(raw)
            df = table_to_df(raw, first_row_header and not headless)
            if headless and df is not None and out and out[-1][0] == p - 1 and len(out[-1][1].columns) == len(df.columns):
                df.columns = out[-1][1].columns
            if df is not None and not df.empty:
                out.append((p, df))
    return out


def merge_continued_tables(tables):
    merged = []
    for page_num, df in tables:
        # chỉ nối khi bảng nằm ở trang kế tiếp; hai bảng cùng trang có tiêu đề giống nhau vẫn là hai bảng riêng
        if merged and int(merged[-1][0].split("-")[-1]) == page_num - 1 and list(merged[-1][1].columns) == list(df.columns):
            prev_pages, prev_df = merged[-1]
            merged[-1] = (f"{prev_pages.split('-')[0]}-{page_num}", pd.concat([prev_df, df], ignore_index=True))
        else:
            merged.append((str(page_num), df))
    return merged


def style_sheet(ws, df):
    header_fill = PatternFill("solid", start_color="1F4E78")
    thin = Side(style="thin", color="BFBFBF")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, col in enumerate(df.columns, start=1):
        longest = max([len(str(col))] + [len(str(v)) for v in df.iloc[:, i - 1].head(500)])
        ws.column_dimensions[get_column_letter(i)].width = min(max(longest + 2, 8), 60)


# ---- Xuất báo cáo tài chính ra Excel: mỗi báo cáo một sheet
FIN_NOTES = "Thuyết minh"
FIN_SECTIONS = [  # (tên sheet, mẫu nhận tiêu đề đã bỏ dấu)
    ("Ngoài bảng", re.compile(r"ngoai bang (can doi|bao cao|tinh hinh)|chi tieu ngoai")),
    ("Kết quả hoạt động", re.compile(r"ket qua (hoat|kinh|sxkd)|bao cao thu nhap")),
    ("Lưu chuyển tiền tệ", re.compile(r"luu chuyen tien")),
    ("Biến động vốn", re.compile(r"(bao cao|tinh hinh) (thay doi|bien dong) von")),
    ("Cân đối kế toán", re.compile(r"can doi ke toan")),
    ("Tình hình tài chính", re.compile(r"(bao cao|bang) tinh hinh tai chinh")),
    (FIN_NOTES, re.compile(r"thuyet minh (bao cao|chon loc)|ban thuyet minh"))]


def _fin_plain(text):
    return re.sub(r"[^a-z0-9/ ]", "", re.sub(r"\s+", " ", bare(text).lower())).strip()


def _line_text(l):
    return " ".join(w["text"] for s in l["segments"] for w in s)


def page_header_lines(pages):
    """Các dòng đầu trang lặp lại ở nhiều trang (tên công ty, địa chỉ): trả về tập id dòng cần bỏ."""
    tops = [(i, l, _fin_plain(_line_text(l))) for i, (_, d) in enumerate(pages) for l in d["lines"] if l["top"] < 0.12 * d["height"]]
    drop = set()
    for i, l, t in tops:
        if len(t) < 5:
            continue
        same = {k for k, _, o in tops if k != i and abs(len(o) - len(t)) < 0.35 * max(len(t), 12) and difflib.SequenceMatcher(None, t, o).ratio() > 0.72}
        if len(same) >= max(2, 0.3 * len(pages)):
            drop.add(id(l))
    return drop


def page_section(d, skip):
    """Tên báo cáo ghi ở đầu trang (dòng chữ in hoa), None nếu trang không có tiêu đề."""
    for l in sorted(d["lines"], key=lambda l: l["top"]):
        text = _line_text(l)
        letters = [c for c in text if c.isalpha()]
        if id(l) in skip or l["top"] > 0.42 * d["height"] or len(letters) < 8 or len(text) > 120:
            continue
        if sum(c.isupper() for c in letters) < 0.8 * len(letters):
            continue
        plain = _fin_plain(text)
        for name, pattern in FIN_SECTIONS:
            if pattern.search(plain):
                return name
    return None


def _as_date(t):
    n = re.sub(r"\D", "", t)
    d = f"{n[:2]}/{n[2:4]}/{n[4:]}" if len(n) == 8 and n[4:6] == "20" else ""
    return d if GOOD_DATE.fullmatch(d) else ""


def raw_to_fin(raw, page_no, box, reads=None):
    """Bảng có kẻ ô (đã tách ô) -> cùng dạng với bảng số không kẻ ô. None nếu không phải bảng số liệu.
    reads: {(dòng, cột): kết quả đọc kỹ từng ô số} với trang scan."""
    reads = reads or {}
    raw = [list(r) for r in raw]
    for (i, j), c in reads.items():
        if i < len(raw) and j < len(raw[i]) and c["text"]:
            raw[i][j] = c["text"]
    order = [i for i, r in enumerate(raw) if r and any(clean_cell(c) for c in r)]
    for r in raw[:order[1] + 1 if len(order) > 1 else 0]:  # hàng tiêu đề: 31.122.025 thực ra là 31/12/2025
        found = [_as_date(clean_cell(c)) for c in r]
        if any(found) and not any(BIG_NUMBER.match(clean_cell(c).replace(" ", "")) for c, d in zip(r, found) if not d):
            r[:] = [d or c for c, d in zip(r, found)]
    rows = [[clean_cell(c) for c in r] for r in raw if r and any(clean_cell(c) for c in r)]
    if len(rows) < 2:
        return None
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]

    def as_number(t):
        value, weight = fin_number(t) if t and not re.fullmatch(r"20[0-4]\d", t.strip()) else (None, 0)
        return value if weight >= 0.5 else None

    big = [[bool(BIG_NUMBER.match(r[j].replace(" ", "")) and not re.fullmatch(r"20[0-4]\d", r[j].strip())) for r in rows] for j in range(width)]
    values = [j for j in range(width) if sum(big[j]) >= 2 and sum(big[j]) + sum(as_number(r[j]) == "-" for r in rows) >= 0.35 * sum(bool(r[j]) for r in rows)]
    texts = [j for j in range(width) if j not in values]
    if not values or not texts:
        return None
    values = [j for j in range(width) if j >= values[0] and (j in values or any(as_number(r[j]) for r in rows))]
    texts = [j for j in range(values[0])]
    if not texts:
        return None
    label = max(texts, key=lambda j: sum(sum(c.isalpha() for c in r[j]) for r in rows))
    first = next(i for i, r in enumerate(rows) if any(big[j][i] for j in values))
    while first and sum(as_number(rows[first - 1][j]) is not None for j in values) >= 1 and rows[first - 1][label] and not DATE_LIKE.search(" ".join(rows[first - 1])):
        first -= 1
    head = rows[:first]
    out = []
    for i, r in zip(order[first:], rows[first:]):
        cells = []
        for j in values:
            v = as_number(r[j])
            unsure = v is None
            if unsure and sum(ch.isdigit() for ch in r[j]) >= 4:
                v = fin_number(r[j])[0]
            read = reads.get((i, j), {})
            cells.append({"text": v, "doubt": bool(unsure or read.get("doubt")), "alts": read.get("alts", []), "raw": r[j]} if r[j] else None)
        stt = " ".join(r[j] for j in texts if j < label and r[j])
        out.append({"stt": stt, "raw": stt, "label": fin_label(r[label]) if reads else r[label], "note": "", "extra": [r[j] for j in texts if j > label],
                    "cells": cells, "total": bool(TOTAL_ROW.match(r[label]))})
    table = {"page": page_no, "header": [fin_header(" ".join(dict.fromkeys(h[j] for h in head if h[j]))) for j in values], "rows": out, "has_note": False,
             "extra_head": [" ".join(dict.fromkeys(h[j] for h in head if h[j])) for j in texts if j > label], "box": tuple(box)}
    for k in range(len(table["extra_head"]) - 1, -1, -1):  # cột phụ là Mã số hay Thuyết minh
        own, name = [r["extra"][k].strip(" .,|") for r in out if r["extra"][k].strip(" .,|")], _fin_plain(table["extra_head"][k])
        field = "code" if len(own) >= 3 and sum(bool(re.fullmatch(r"\d{2,3}[ab]?", v)) for v in own) >= 0.8 * len(own) and (name.startswith("ma") or not name) else \
            "note" if re.match(r"(tm|thuyet minh|ghi chu so)$", name) else ""
        if field:
            for r in out:
                v = r["extra"].pop(k)
                r[field] = v.strip(" .,|") if field == "code" else fin_note(v) if v else ""
            table["extra_head"].pop(k)
            table["has_note"] |= field == "note"
    check_fin_sums(table)
    return table


def _join_fin(tables):
    """Nối các phần của một báo cáo trải trên nhiều trang (cùng số cột)."""
    out = []
    for t in tables:
        last = out[-1] if out else None
        if last and len(last["header"]) == len(t["header"]) and len(last.get("extra_head", [])) == len(t.get("extra_head", [])):
            last["rows"] += [{**r, "page": t["page"]} for r in t["rows"]]
            last["header"] = [a if len(GOOD_DATE.findall(a)) >= len(GOOD_DATE.findall(b)) and a else b for a, b in zip(last["header"], t["header"])]
            last["has_note"] |= t["has_note"]
        else:
            out.append({**t, "rows": [{**r, "page": t["page"]} for r in t["rows"]]})
    for t in out:
        if all("raw" in r for r in t["rows"]):
            for r in t["rows"]:
                r["stt"] = r["raw"]
            clean_markers(t["rows"])
            fill_markers(t["rows"])
        code_markers(t["rows"])
        check_fin_sums(t)
        # tổng tài sản = tổng nguồn vốn
        a = next((r for r in t["rows"] if re.match(r"tong (cong )?tai san( co)?$", _fin_plain(r["label"]))), None)
        b = next((r for r in t["rows"] if re.match(r"tong (cong )?(no phai tra va|nguon) von", _fin_plain(r["label"]))), None)
        for x, y in zip(a["cells"], b["cells"]) if a and b else []:
            if x and y and x["text"] == y["text"]:
                x["doubt"] = y["doubt"] = False
                t["sums"]["matched"] += 1
    return out


# Tiêu đề cột theo mẫu của Ngân hàng Nhà nước cho bảng rủi ro lãi suất, thanh khoản
FIN_HEADS = [["Quá hạn", "Không chịu lãi", "Đến 1 tháng", "Từ 1 đến 3 tháng", "Từ 3 đến 6 tháng", "Từ 6 đến 12 tháng", "Từ 1 đến 5 năm", "Trên 5 năm", "Tổng"],
             ["Quá hạn trên 3 tháng", "Quá hạn đến 3 tháng", "Đến 1 tháng", "Từ 1 đến 3 tháng", "Từ 3 đến 12 tháng", "Từ 1 đến 5 năm", "Trên 5 năm", "Tổng"]]


HEAD_NAMES = ["Vốn điều lệ", "Thặng dư vốn cổ phần", "Vốn khác", "Chênh lệch tỷ giá hối đoái", "Quỹ đầu tư phát triển", "Quỹ dự phòng tài chính",
              "Quỹ dự trữ bổ sung VĐL", "Quỹ khác thuộc VCSH", "Lợi nhuận sau thuế chưa phân phối", "Lợi ích cổ đông không kiểm soát", "Tổng cộng", "Số đầu kỳ", "Số cuối kỳ",
              "Số đầu năm", "Số cuối năm", "Tăng trong kỳ", "Giảm trong kỳ", "Giá gốc", "Dự phòng", "Giá trị ghi sổ", "Giá trị hợp lý", "Nguyên giá", "EUR được quy đổi",
              "USD được quy đổi", "Các loại ngoại tệ khác đã được quy đổi"]


def _known_head(text):
    if re.fullmatch(r"T[ẳắẵăỏõồốỗ]ng\W*", text):
        return "Tổng"
    if re.fullmatch(r"V[ấẩẫâốồổ]n l[ệẹê]", text):
        return "Vốn điều lệ"
    key = re.sub(r"[^a-z0-9]", "", _fin_plain(text))
    if len(key) < 6 or re.search(r"\d{3}", key):
        return text
    best, score = text, 0.76
    for name in HEAD_NAMES:
        plain = re.sub(r"[^a-z0-9]", "", _fin_plain(name))
        near = difflib.SequenceMatcher(None, key, plain, autojunk=False).ratio()
        if len(key) >= 0.6 * len(plain) and len(key) >= 9 and plain.startswith(key):
            near = max(near, 0.9)  # tiêu đề bị cắt đuôi
        if near > score:
            best, score = name, near
    return best


def _fix_headers(tables):
    """Ngày ở tiêu đề cột bị đọc sai một hai chữ số: lấy theo ngày hay gặp trong cùng báo cáo; tiêu đề đọc thiếu: lấy theo bảng cùng dạng."""
    usual = Counter(d for t in tables for h in t["header"] for d in GOOD_DATE.findall(h))
    common = [d for d, n in usual.items() if n >= 3]
    date = re.compile(r"\d\d/\d\d/\d{4}")

    def right(m):
        d = m.group()
        if usual[d] >= 2 and GOOD_DATE.fullmatch(d):
            return d
        near = [c for c in common if sum(x != y for x, y in zip(c, d)) <= 2]
        return near[0] if len(near) == 1 else d

    for t in tables:
        for want in FIN_HEADS:
            if len(want) == len(t["header"]):
                close = [difflib.SequenceMatcher(None, _fin_plain(a), _fin_plain(b)).ratio() > 0.6 for a, b in zip(t["header"], want)]
                if sum(close) >= (0.35 if close[-1] else 0.5) * len(want) and sum("thang" in _fin_plain(h) for h in t["header"]) >= 2:
                    t["header"] = list(want)
        t["header"] = [_known_head(h) for h in t["header"]]
        t["header"] = [re.sub(r"^\W+(?=\d\d/)", "", date.sub(right, h)) for h in t["header"]]
    full = Counter(tuple(t["header"]) for t in tables if t["header"] and all(len(date.findall(h)) == 2 for h in t["header"]))
    for t in tables:
        for want, n in full.most_common():
            mine = t["header"]
            if n >= 2 and len(want) == len(mine) and tuple(mine) != want and all(
                    len(h) <= len(w) + 2 and (len(re.sub(r"\W", "", h)) <= 3 or date.findall(h)[-1:] == date.findall(w)[-1:]) for h, w in zip(mine, want)) and any(
                    len(date.findall(h)) == 2 for h in mine):
                t["header"] = list(want)
                break


def fin_document(page_results):
    """Gom cả file thành: [(tên báo cáo, đơn vị, [bảng])], bảng thuyết minh kèm tiêu đề, và phần chữ."""
    skip = page_header_lines(page_results)
    section, unit, sections, notes, prose = None, "", {}, [], []
    for p, d in page_results:
        tables = [dict(t) for t in d.get("fin_tables", [])]
        for k, (raw, box) in enumerate(zip(d["raw_tables"], d.get("table_boxes", []))):
            t = raw_to_fin(raw, p, box, d["fin_reads"][k] if d.get("fin_reads") else None)
            if t:
                tables.append(t)
            else:
                rows = [[clean_cell(c) for c in r] for r in raw if r and any(clean_cell(c) for c in r)]
                if rows:
                    tables.append({"page": p, "grid": rows, "box": tuple(box), "header": [], "rows": []})
        tables.sort(key=lambda t: t["box"][1])
        section = page_section(d, skip) or section
        lines = [l for l in sorted(d["lines"], key=lambda l: l["top"]) if id(l) not in skip and not PAGE_NUMBER.match(_line_text(l).strip())]
        for l in lines:
            m = re.search(r"[đĐ][ơo]n v[ịi][^:]{0,12}:\s*(.{2,40})", _line_text(l))
            if m and not unit:
                unit = re.sub(r"[Tt]ri[ệêe]u", "triệu", re.sub(r"\s+", " ", m.group(1))).strip(" .")
                unit = re.sub(r"(triệu|nghìn|ngàn|tỷ)\s*\S{0,2}N[DĐ]$", r"\1 VND", unit)
        free, last = [], 0
        for t in tables:
            x0, y0, x1, y1 = t["box"]
            above = [l for l in lines if last <= l["top"] and l["bottom"] <= y0 + 4]
            titles = []
            for l in reversed(above[-5:]):
                text = _line_text(l).strip()
                if re.search(r"[đĐ][ơo]n v[ịi]", text) and len(text) < 60 or sum(c.isalpha() for c in text) < 4:
                    continue
                head = re.match(r"\W*(\d{1,2}(\.\d+)*|[IVX]+|[a-z])\s*[.)]\s*\S|[-–]\s*\S", text)
                upper = text.upper() == text
                if len(text) > 130 or not (head or upper or text.startswith("(") or text.endswith(":") or not titles and len(text) < 70):
                    break
                titles.insert(0, l)
                if head and not text.startswith(("-", "–")):
                    break
            t["title"] = [_line_text(l).strip(" _|") for l in titles]
            used = {id(l) for l in titles}
            free += [l for l in above if id(l) not in used]
            last = max(last, y1)
        free += [l for l in lines if l["top"] >= last - 2] if tables else lines
        prose += [(p, l, d["width"]) for l in free]
        number_tables = [t for t in tables if t.get("rows")]
        if section and section != FIN_NOTES and number_tables:
            sections.setdefault(section, []).extend(number_tables)
        else:
            notes += tables
    _fix_headers([t for ts in sections.values() for t in ts] + [t for t in notes if t["header"]])
    order = ["Tình hình tài chính", "Cân đối kế toán", "Ngoài bảng", "Kết quả hoạt động", "Lưu chuyển tiền tệ", "Biến động vốn"]
    main = [(name, _join_fin(sections[name])) for name in order if name in sections]
    return {"unit": unit, "main": main, "notes": notes, "prose": _paragraphs(prose)}


def _paragraphs(items):
    out = []
    right = {}
    for p, l, _ in items:
        right[p] = max(right.get(p, 0), max(w["x1"] for s in l["segments"] for w in s))
    prev = None
    for p, l, _ in items:
        text = _line_text(l).strip()
        if sum(c.isalnum() for c in text) < 2:
            continue
        starts = re.match(r"\W*(\d{1,2}(\.\d+)*|[IVX]+|[a-zđ]{1,2})\s*[.)]\s|[-–•+*]\s", text)
        end = max(w["x1"] for s in l["segments"] for w in s)
        if prev and prev[0] == p and not starts and prev[1] > right[p] - 45 and l["top"] - prev[2] < 24:
            out[-1][1] += " " + text
        else:
            out.append([p, text])
        prev = (p, end, l["top"])
    return out


def is_fin_report(page_results, named):
    """Có phải báo cáo tài chính không: thấy bảng số của ít nhất hai báo cáo chính (tên file có chữ BCTC thì một là đủ)."""
    if not any(d.get("fin_tables") or d["raw_tables"] for _, d in page_results):
        return False
    main = fin_document(page_results)["main"]
    return len(main) >= (1 if named else 2)


def build_fin_excel(page_results, number_style, one_sheet=True, prose=True):
    """one_sheet: mọi báo cáo, thuyết minh và phần chữ nối tiếp trong một sheet; ngược lại mỗi báo cáo một sheet.
    Trả về (file Excel, thống kê). Ô chưa chắc tô vàng, ô đã sửa theo phép cộng tô xanh và có ghi chú."""
    doc = fin_document(page_results)
    if not doc["main"] and not doc["notes"]:
        return None, None
    wb = Workbook()
    wb.remove(wb.active)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(top=thin, bottom=thin, left=thin, right=thin)
    head_fill, yellow, blue = (PatternFill("solid", start_color=c) for c in ("1F4E78", "FFF2CC", "DDEBF7"))
    stats = {"matched": 0, "off": 0, "fixed": 0, "tables": 0, "doubts": [], "sheets": [], "review": []}
    review = stats["review"]
    if not prose:
        doc["prose"] = []
    every = [t for _, ts in doc["main"] for t in ts] + doc["notes"]

    def put_number(cell, c, label, page, sheet):
        text = c["text"]
        if text is None:
            cell.value = sanitize_excel_text(c.get("raw", "")) or None
        elif number_style == NUM_TEXT:
            cell.value = text
        elif text.endswith("%"):
            cell.value, cell.number_format = float(text[:-1].replace(",", ".")) / 100, "0.00%"
        elif "," in text:
            cell.value, cell.number_format = float(text.replace(",", ".")), "#,##0.00"
        else:
            cell.value, cell.number_format = fin_value(text), '#,##0;(#,##0);"-"'
        cell.alignment = Alignment(horizontal="right", vertical="center")
        if c.get("raw") and text is None:
            return
        if c["doubt"] or c.get("off"):
            cell.fill = yellow
            why = "Không đọc được số ở ô này, hãy xem lại bản gốc." if text is None else \
                "Phép cộng có ô này chưa khớp, hãy dò lại với bản gốc." if c.get("off") else "Số này đọc chưa chắc chắn, hãy dò lại với bản gốc."
            cell.comment = Comment(why, "PDF")
            stats["doubts"].append(text or "(trống)")
            review.append((sheet, cell.coordinate, page, label, text or "", why))
        elif c.get("was"):
            cell.fill = blue
            why = f"Ảnh đọc ra {c['was']}, đã sửa thành {text} để khớp phép cộng trong báo cáo."
            cell.comment = Comment(why, "PDF")
            review.append((sheet, cell.coordinate, page, label, text, why))

    any_code = any(r.get("code") for t in every for r in t["rows"])
    any_note = any(t.get("has_note") and any(r["note"] for r in t["rows"]) for t in every)

    def put_table(ws, row, t, lead, same=False):
        """lead: số cột trước cột STT (cột Trang). same: chừa cột Mã số, Thuyết minh ở mọi bảng để các cột số thẳng nhau."""
        name, page = ws.title, t["page"]
        if t.get("grid"):
            for r in t["grid"]:
                for j, v in enumerate(r):
                    j += (any_code + any_note) * (same and j > 1)  # tránh cột Mã số, Thuyết minh quá hẹp
                    cell = ws.cell(row, lead + 1 + j, sanitize_excel_text(v) or None)
                    cell.border, cell.alignment = border, Alignment(wrap_text=True, vertical="top")
                    if cell.data_type == "f":
                        cell.data_type = "s"
                row += 1
            return row
        extra = t.get("extra_head", [])
        coded = any_code if same else any(r.get("code") for r in t["rows"])
        noted = any_note if same else t["has_note"] and any(r["note"] for r in t["rows"])
        head = ["STT", "Chỉ tiêu"] + ["Mã số"] * coded + ["Thuyết minh"] * noted + [e or "Ghi chú" for e in extra] + t["header"]
        n_text = len(head) - len(t["header"])
        for j, h in enumerate(head):
            cell = ws.cell(row, lead + 1 + j, h or "(tiêu đề không đọc được)")
            cell.font, cell.fill, cell.border = Font(bold=True, color="FFFFFF"), head_fill, border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if not h:
                cell.fill, cell.font = yellow, Font(italic=True)
        row += 1
        for r in t["rows"]:
            texts = [r["stt"], r["label"]] + [r.get("code", "")] * coded + [r["note"]] * noted + list(r.get("extra", []))
            strong = r["total"] or bool(re.fullmatch(r"[IVX]+|[A-C]", r["stt"])) or bool(TOTAL_ROW.match(r["label"])) or not any(r["cells"])
            for j, v in enumerate(texts):
                v = int(v) if v.isdigit() and len(v) < 4 and j != 1 else sanitize_excel_text(v)
                cell = ws.cell(row, lead + 1 + j, v if v != "" else None)
                if cell.data_type == "f":
                    cell.data_type = "s"
                if coded and j == 2 and isinstance(v, int):
                    cell.number_format = "00"
                sub = r["label"].startswith("- ") or re.fullmatch(r"[a-h]", r["stt"])
                cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left" if j == 1 else "center", indent=1 if j == 1 and sub else 0)
            for j, c in enumerate(r["cells"]):
                if c:
                    put_number(ws.cell(row, lead + 1 + n_text + j), c, r["label"], r.get("page", page), name)
            for j in range(len(head)):
                ws.cell(row, lead + 1 + j).border = border
                if strong:
                    ws.cell(row, lead + 1 + j).font = Font(bold=True)
            row += 1
        for k in ("matched", "off"):
            stats[k] += t["sums"][k]
        stats["fixed"] += sum(bool(c and c.get("was")) for r in t["rows"] for c in r["cells"])
        stats["tables"] += 1
        for j in range(n_text, len(head)):
            letter = get_column_letter(lead + 1 + j)
            ws.column_dimensions[letter].width = max(ws.column_dimensions[letter].width if letter in ws.column_dimensions else 0, 18)
        return row

    unit = f"Đơn vị: {doc['unit']}" if doc["unit"] else ""

    def put_titles(ws, row, t):
        for title in t.get("title") or ["(tiếp theo)"]:
            ws.cell(row, 1, t["page"]).alignment = Alignment(horizontal="center")
            cell = ws.cell(row, 2, sanitize_excel_text(title))
            cell.data_type, cell.font = "s", Font(bold=True, color="1F4E78")
            row += 1
        return row

    if one_sheet:
        ws = wb.create_sheet(FIN_SHEET)
        ws["A1"], ws["A1"].font = "BÁO CÁO TÀI CHÍNH", Font(bold=True, size=14)
        ws["A2"], ws["A2"].font = unit or None, Font(italic=True)
        row, big = 5, Font(bold=True, size=13)

        def put_pages(first, last, t):  # cột Trang: để lọc và dò lại với PDF
            for i in range(first, last):
                r = t["rows"][i - first - 1] if t["rows"] and i > first else {}
                ws.cell(i, 1, r.get("page", t["page"])).alignment = Alignment(horizontal="center", vertical="center")

        for name, tables in doc["main"]:
            ws.cell(row, 2, name.upper()).font = big
            row += 1
            for t in tables:
                end = put_table(ws, row, t, 1, True)
                put_pages(row, end, t)
                row = end + 1
        if doc["notes"]:
            ws.cell(row, 2, "CÁC BẢNG SỐ LIỆU THUYẾT MINH").font = big
            row += 1
        for t in doc["notes"]:
            row = put_titles(ws, row, t)
            end = put_table(ws, row, t, 1, True)
            put_pages(row, end, t)
            row = end + 1
        if doc["prose"]:
            ws.cell(row, 2, "PHẦN CHỮ").font = big
            row += 1
        for p, text in doc["prose"]:
            for part in textwrap.wrap(sanitize_excel_text(text), 150) or [""]:
                ws.cell(row, 1, p).alignment = Alignment(horizontal="center")
                ws.cell(row, 2, part).data_type = "s"
                row += 1
        ws.cell(4, 1, "Trang").font = Font(bold=True)
        check = [r for r in review if "đã sửa" not in r[5]]
        if check:
            ws["A3"] = f"{len(check)} ô tô vàng cần dò lại với bản gốc: " + ", ".join(f"{r[1]} (trang {r[2]})" for r in check[:40]) + ("..." if len(check) > 40 else "")
            ws["A3"].font = Font(bold=True, color="C00000")
        for letter, width in zip("ABC", (7, 7, 58)):
            ws.column_dimensions[letter].width = width
        for k in range(any_code + any_note):
            ws.column_dimensions[get_column_letter(4 + k)].width = 12
        ws.freeze_panes = "D5"
        stats["sheets"].append(FIN_SHEET)
        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue(), stats

    for name, tables in doc["main"]:
        ws = wb.create_sheet(name)
        ws["A1"], ws["A1"].font = name.upper(), Font(bold=True, size=14)
        ws["A2"], ws["A2"].font = unit or None, Font(italic=True)
        row = 4
        for i, t in enumerate(tables):
            row = put_table(ws, row, t, 0) + 1
        ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 7, 62
        if len(tables) == 1:
            ws.freeze_panes = "C5"
        stats["sheets"].append(name)
    if doc["notes"]:
        ws = wb.create_sheet(FIN_NOTES)
        ws["A1"], ws["A1"].font = "CÁC BẢNG SỐ LIỆU THUYẾT MINH", Font(bold=True, size=14)
        ws["A2"], ws["A2"].font = unit or None, Font(italic=True)
        row = 4
        for t in doc["notes"]:
            row = put_table(ws, put_titles(ws, row, t), t, 1) + 1
        ws.cell(3, 1, "Trang").font = Font(bold=True)
        ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 7, 7, 58
        ws.freeze_panes = "A4"
        stats["sheets"].append(FIN_NOTES)
    if doc["prose"]:
        ws = wb.create_sheet("Phần chữ")
        for j, h in enumerate(("Trang", "Nội dung"), start=1):
            cell = ws.cell(1, j, h)
            cell.font, cell.fill = Font(bold=True, color="FFFFFF"), head_fill
        for i, (p, text) in enumerate(doc["prose"], start=2):
            ws.cell(i, 1, p).alignment = Alignment(horizontal="center", vertical="top")
            cell = ws.cell(i, 2, sanitize_excel_text(text))
            cell.data_type, cell.alignment = "s", Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 7, 130
        ws.freeze_panes = "A2"
    if review:
        ws = wb.create_sheet("Cần dò lại")
        for j, h in enumerate(("Sheet", "Ô", "Trang PDF", "Chỉ tiêu", "Số trong Excel", "Lý do"), start=1):
            cell = ws.cell(1, j, h)
            cell.font, cell.fill = Font(bold=True, color="FFFFFF"), head_fill
        for i, item in enumerate(sorted(review, key=lambda x: "đã sửa" in x[5]), start=2):
            for j, v in enumerate(item, start=1):
                cell = ws.cell(i, j, v)
                if cell.data_type == "f":
                    cell.data_type = "s"
            ws.cell(i, 2).hyperlink = f"#'{item[0]}'!{item[1]}"
            ws.cell(i, 2).font = Font(color="0563C1", underline="single")
        for letter, width in zip("ABCDEF", (22, 8, 10, 60, 18, 75)):
            ws.column_dimensions[letter].width = width
        ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), stats


def build_table_excel(tables, layout, number_style):
    def convert(df):
        unsure = set()
        cell_fmts, out = {}, df.copy()
        for j, c in enumerate(out.columns):
            vals = []
            style = column_style(list(out[c]), number_style, str(c), first=j == 0)
            for r_idx, v in enumerate(out[c]):
                num, fmt = parse_number(v, style)
                if num is not None and ambiguous_number(v, style):
                    unsure.add((c, r_idx))
                vals.append(num if num is not None else sanitize_excel_text(v))
                if fmt:
                    cell_fmts[(c, r_idx)] = fmt
            out[c] = pd.Series(vals, dtype=object)
        return out, cell_fmts, unsure

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        prepared = [(p, *convert(d)) for p, d in tables]
        sheets = []
        if layout == "Mỗi bảng một sheet":
            for idx, (pages, df, cell_fmts, unsure) in enumerate(prepared, start=1):
                safe_name = re.sub(r"[:\\/?*\[\]]", "_", f"Bang{idx}_Tr{pages}")[:31]
                sheets.append((safe_name, df, cell_fmts, unsure))
        else:
            existing_cols = {c for _, d, *_ in prepared for c in d.columns}
            page_col = "Trang_PDF" if "Trang" in existing_cols else "Trang"
            tbl_col = "Bang_so" if "Bảng số" in existing_cols else "Bảng số"
            frames, fmts_all, unsure_all, offset = [], {}, set(), 0
            for i, (p, d, cf, uns) in enumerate(prepared, start=1):
                frames.append(d.assign(**{page_col: p, tbl_col: i}))
                for (col, r_idx), fmt in cf.items():
                    fmts_all[(col, offset + r_idx)] = fmt
                unsure_all.update((col, offset + r_idx) for col, r_idx in uns)
                offset += len(d)
            all_df = pd.concat(frames, ignore_index=True)
            cols = [page_col, tbl_col] + [c for c in all_df.columns if c not in (page_col, tbl_col)]
            sheets.append(("Du_lieu_PDF", all_df[cols].fillna(""), fmts_all, unsure_all))
        for name, df, cell_fmts, unsure in sheets:
            df.to_excel(writer, index=False, sheet_name=name)
            ws = writer.sheets[name]
            style_sheet(ws, df)
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
                for cell in row:
                    if cell.data_type == "f":
                        cell.data_type = "s"
            col_map = {c: j for j, c in enumerate(df.columns, start=1)}
            for (c, r_idx), fmt in cell_fmts.items():
                j = col_map.get(c)
                if j is not None:
                    ws.cell(row=r_idx + 2, column=j).number_format = fmt
                    if (c, r_idx) in unsure:
                        mark_ambiguous(ws.cell(row=r_idx + 2, column=j), PatternFill("solid", start_color="FFF2CC"))
    return buffer.getvalue()


# ============================================================================
# Chạy nhiều trang song song + nhớ kết quả từng trang
# ============================================================================
@st.cache_data(show_spinner=False, max_entries=2, ttl=900)
def normalize_pdf_like_chrome(file_hash, _pdf_bytes, mode):
    """Chuẩn hóa PDF giống Chrome -> In -> Lưu PDF:
- NORM_CHROME: ép phẳng form/ghi chú/chữ ký, chuẩn hóa khung giấy & góc xoay về 0°, dọn sạch cấu trúc PDF.
- NORM_RASTER: in phẳng từng trang ra ảnh 300 DPI (bỏ lớp chữ lỗi/ẩn) để tự OCR lại sạch sẽ.
    """
    if mode == NORM_OFF or not PYMUPDF:
        return _pdf_bytes
    src = pymupdf.open(stream=_pdf_bytes, filetype="pdf")
    out = pymupdf.open()
    try:
        if hasattr(src, "bake"):
            try:
                src.bake()
            except Exception:
                pass
        for page in src:
            rect = page.rect
            new_page = out.new_page(width=rect.width, height=rect.height)
            if mode == NORM_RASTER:
                pix = page.get_pixmap(matrix=pymupdf.Matrix(OCR_DPI / 72, OCR_DPI / 72), alpha=False)
                new_page.insert_image(new_page.rect, pixmap=pix)
            else:
                new_page.show_pdf_page(new_page.rect, src, page.number)
        try:
            return out.tobytes(garbage=4, deflate=True, clean=True)
        except Exception:
            return out.tobytes(garbage=3, deflate=True)
    finally:
        out.close()
        src.close()


@st.cache_data(show_spinner=False, max_entries=5, ttl=1800)
def inspect_pdf(file_hash, _pdf_bytes):
    """Đọc thông tin file 1 lần (không đọc lại mỗi lần bấm nút)."""
    with pdfplumber.open(io.BytesIO(_pdf_bytes)) as pdf:
        kinds = []
        for p in pdf.pages:
            kinds.append(page_kind(p))
            p.flush_cache()
    return kinds


def analyze_page_queued(*args):
    with PAGE_SLOTS:  # xếp hàng theo từng trang, nên file dài của người này không chặn hẳn người khác
        try:
            return analyze_page(*args)
        finally:
            free_memory()


def process_pages(pdf_bytes, file_hash, pages, use_text_strategy, use_ocr, drop_stamps, clean_scan, on_progress=None, fin=False):
    cache = st.session_state.setdefault("page_cache", {})
    if cache.get("_file") != file_hash:
        cache.clear()
        cache["_file"] = file_hash
    results, todo = {}, []
    for p in pages:
        key = (p, use_text_strategy, use_ocr, drop_stamps, clean_scan, fin)
        if key in cache:
            results[p] = cache[key]
        else:
            todo.append(p)
    done = len(results)
    if on_progress:
        on_progress(done, len(pages))
    if todo:
        ex = ThreadPoolExecutor(max_workers=WORKERS)
        try:
            futures = {ex.submit(analyze_page_queued, pdf_bytes, p, use_text_strategy, use_ocr, drop_stamps, clean_scan, 0, fin): p for p in todo}
            for fut in as_completed(futures):
                p = futures[fut]
                results[p] = fut.result()
                cache[(p, use_text_strategy, use_ocr, drop_stamps, clean_scan, fin)] = results[p]
                done += 1
                if on_progress:
                    on_progress(done, len(pages))
        finally:
            ex.shutdown(wait=True, cancel_futures=True)  # người dùng đóng trang giữa chừng: bỏ các trang chưa làm
    return [(p, results[p]) for p in pages]


# ============================================================================
# CÔNG CỤ PDF: sửa chữ, trang, chữ ký/con dấu, ghép/tách
# ============================================================================
try:
    import pymupdf

    PYMUPDF = True
except ImportError:
    PYMUPDF = False


def _flag(name, default=0):
    return getattr(pymupdf, name, default) if PYMUPDF else default


FONT_CANDIDATES = {
    # (họ chữ, đậm, nghiêng) -> các đường dẫn font thử lần lượt (Mac, Windows, Linux)
    ("serif", False, False): [
        "/System/Library/Fonts/Supplemental/Times New Roman.ttf", "/Library/Fonts/Times New Roman.ttf",
        "C:/Windows/Fonts/times.ttf", "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
    ],
    ("serif", True, False): [
        "/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf", "/Library/Fonts/Times New Roman Bold.ttf",
        "C:/Windows/Fonts/timesbd.ttf", "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf",
    ],
    ("serif", False, True): [
        "/System/Library/Fonts/Supplemental/Times New Roman Italic.ttf", "/Library/Fonts/Times New Roman Italic.ttf",
        "C:/Windows/Fonts/timesi.ttf", "/usr/share/fonts/truetype/liberation/LiberationSerif-Italic.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Italic.ttf",
    ],
    ("serif", True, True): [
        "/System/Library/Fonts/Supplemental/Times New Roman Bold Italic.ttf",
        "/Library/Fonts/Times New Roman Bold Italic.ttf",
        "C:/Windows/Fonts/timesbi.ttf", "/usr/share/fonts/truetype/liberation/LiberationSerif-BoldItalic.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif-BoldItalic.ttf",
    ],
    ("sans", False, False): [
        "/System/Library/Fonts/Supplemental/Arial.ttf", "/Library/Fonts/Arial.ttf", "C:/Windows/Fonts/arial.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ],
    ("sans", True, False): [
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf", "/Library/Fonts/Arial Bold.ttf", "C:/Windows/Fonts/arialbd.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ],
    ("sans", False, True): [
        "/System/Library/Fonts/Supplemental/Arial Italic.ttf", "/Library/Fonts/Arial Italic.ttf",
        "C:/Windows/Fonts/ariali.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf",
    ],
    ("sans", True, True): [
        "/System/Library/Fonts/Supplemental/Arial Bold Italic.ttf", "/Library/Fonts/Arial Bold Italic.ttf",
        "C:/Windows/Fonts/arialbi.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-BoldItalic.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-BoldOblique.ttf",
    ],
}


def font_family_of(fontname):
    f = (fontname or "").lower()
    if any(k in f for k in ("arial", "helvetica", "sans", "calibri", "tahoma", "verdana", "segoe", "roboto")):
        return "sans"
    return "serif"


def system_font(family, bold, italic):
    for path in FONT_CANDIDATES[(family, bold, italic)] + FONT_CANDIDATES[(family, bold, False)] + FONT_CANDIDATES[(family, False, False)]:
        if os.path.exists(path):
            return pymupdf.Font(fontfile=path), os.path.basename(path)
    return pymupdf.Font("helv"), "Helvetica"


def system_font_path(family, bold, italic):
    for path in (
        FONT_CANDIDATES[(family, bold, italic)]
        + FONT_CANDIDATES[(family, bold, False)]
        + FONT_CANDIDATES[(family, False, False)]
    ):
        if os.path.exists(path):
            return path
    return None


def _scan_dpi(page):
    """Lấy DPI thật của ảnh scan gốc trên trang để chữ mới cùng mật độ điểm ảnh."""
    best_dpi, best_area = 200.0, 0.0
    for info in page.get_image_info():
        rect = pymupdf.Rect(info["bbox"]) & page.rect
        area = abs(rect)
        if area > best_area and rect.width > 10 and info.get("width", 0) > 10:
            best_area = area
            # tính theo diện tích để đúng cả khi ảnh được đặt xoay ngang trên trang
            full = abs(pymupdf.Rect(info["bbox"]))
            best_dpi = 72.0 * math.sqrt(info["width"] * info["height"] / max(full, 1.0))
    return float(np.clip(best_dpi, 150.0, 300.0))


def _estimate_scan_blur(gray, fg_lum, bg_lum):
    """Tự đo độ nhòe nhẹ (Gaussian sigma) từ cạnh sắc nhất của chữ scan gốc."""
    contrast = max(float(bg_lum - fg_lum), 30.0)
    g = gray.astype(np.float32)
    if g.shape[0] < 4 or g.shape[1] < 4:
        return 0.3
    grad = np.hypot(np.diff(g, axis=1)[:-1, :], np.diff(g, axis=0)[:, :-1])
    # Chỉ xét các điểm cạnh chữ thật (bỏ nền trắng), tránh đo quá tay
    edge_grads = grad[grad > contrast * 0.15]
    if edge_grads.size < 5:
        return 0.3
    peak_grad = float(np.percentile(edge_grads, 95))
    total_sigma = 0.40 * contrast / max(peak_grad, 1.0)
    add_sigma = math.sqrt(max(0.0, total_sigma**2 - 0.45**2))
    return float(np.clip(add_sigma, 0.0, 0.85))


def _build_paper_bg(orig, erase_px, rng):
    """Phục dựng nền giấy có chuyển sáng theo chiều dọc + hạt nhiễu giống vùng xung quanh."""
    H, W, _ = orig.shape
    ex0, ey0, ex1, ey1 = erase_px
    outside = np.ones((H, W), dtype=bool)
    outside[ey0:ey1, ex0:ex1] = False

    lum = orig.mean(axis=2)
    out_lum = lum[outside]
    if out_lum.size == 0:
        med_bg = np.median(orig.reshape(-1, 3), axis=0)
        return np.full_like(orig, med_bg.astype(np.uint8)), 2.5, float(med_bg.mean())

    # Chỉ lấy pixel nền giấy sáng (bỏ qua đường kẻ bảng hoặc chữ dòng bên cạnh)
    clean_mask = outside & (lum >= np.percentile(out_lum, 55))
    if not clean_mask.any():
        clean_mask = outside
    clean_pixels = orig[clean_mask].astype(np.float32)
    med_bg = np.median(clean_pixels, axis=0)
    noise_std = float(np.clip(np.std(clean_pixels - med_bg), 1.0, 8.0))

    top_mask = clean_mask[:ey0, :] if ey0 > 0 else np.zeros((0, W), dtype=bool)
    bot_mask = clean_mask[ey1:, :] if ey1 < H else np.zeros((0, W), dtype=bool)
    top_rgb = np.median(orig[:ey0, :][top_mask], axis=0) if top_mask.any() else med_bg
    bot_rgb = np.median(orig[ey1:, :][bot_mask], axis=0) if bot_mask.any() else med_bg

    t = np.clip((np.arange(H, dtype=np.float32) - ey0) / max(ey1 - ey0, 1), 0.0, 1.0)[:, None, None]
    paper = top_rgb * (1.0 - t) + bot_rgb * t

    n = rng.normal(0.0, noise_std, size=(H, W, 3)).astype(np.float32)
    n = 0.6 * n + 0.2 * np.roll(n, 1, axis=1) + 0.2 * np.roll(n, 1, axis=0)
    paper = np.clip(paper + n, 0, 255).astype(np.uint8)
    return paper, noise_std, float(med_bg.mean())


def _render_scan_patch(page, r, placed, font_path, size, fg_rgb,
                       blur_override=None, jpeg_quality=88, skew_angle=0.0, ink_only=False, erase_mask=None, cell_bottom=None):
    """Tạo mảnh ảnh PNG đã xóa chữ cũ, vẽ chữ mới hòa trộn độ mờ + hạt nhiễu + nén JPEG.

    placed: các dòng chữ mới [(chữ, x, đường chân chữ, bề rộng)]; danh sách rỗng = chỉ xoá.
    Tọa độ tính theo hướng đọc được của chữ (page.rotation hiện tại).
    """
    erase_rect = (r + (-1.0, -0.8, 1.0, 0.8)) & page.rect
    active_rect = pymupdf.Rect(erase_rect)
    for _, lx, ly, lw in placed:
        active_rect |= pymupdf.Rect(lx - 1.5, ly - size * 1.05, lx + lw + 1.5, ly + size * 0.4) & page.rect
    work_rect = (active_rect + (-6, -6, 6, 6)) & page.rect

    dpi = _scan_dpi(page)
    zoom = dpi / 72.0
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=work_rect, colorspace=pymupdf.csRGB)
    orig = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width, 3).copy()
    H, W, _ = orig.shape

    ex0 = max(0, int(round((erase_rect.x0 - work_rect.x0) * zoom)))
    ey0 = max(0, int(round((erase_rect.y0 - work_rect.y0) * zoom)))
    ex1 = min(W, int(round((erase_rect.x1 - work_rect.x0) * zoom)))
    ey1 = min(H, int(round((erase_rect.y1 - work_rect.y0) * zoom)))

    rng = np.random.default_rng(int(r.x0 * 100 + r.y0 * 100) & 0xFFFFFFFF)
    paper, noise_std, bg_lum = _build_paper_bg(orig, (ex0, ey0, ex1, ey1), rng)
    fg_lum = float(np.mean(fg_rgb) * 255.0)
    auto_blur = _estimate_scan_blur(orig[ey0:ey1, ex0:ex1].mean(axis=2), fg_lum, bg_lum)
    blur_r = auto_blur if blur_override is None else float(blur_override)

    # 1) Xóa chữ cũ bằng nền giấy giả lập + làm mềm viền tránh lộ khung
    em = Image.new("L", (W, H), 0)
    ImageDraw.Draw(em).rectangle([ex0, ey0, ex1, ey1], fill=255)
    em = em.filter(ImageFilter.GaussianBlur(radius=1.2))
    alpha_e = np.array(em, dtype=np.float32)[:, :, None] / 255.0
    canvas = orig.astype(np.float32) * (1.0 - alpha_e) + paper.astype(np.float32) * alpha_e

    # 2) Vẽ chữ mới dạng raster (supersampling 2x rồi hạ về đúng DPI scan)
    if placed:
        ss = 2
        tmask = Image.new("L", (W * ss, H * ss), 0)
        draw_t = ImageDraw.Draw(tmask)
        if font_path:
            pil_font = ImageFont.truetype(font_path, max(8, int(round(size * zoom * ss))))
        else:
            pil_font = ImageFont.load_default()
        for line_text, lx, ly, _ in placed:
            px = (lx - work_rect.x0) * zoom * ss
            py = (ly - work_rect.y0) * zoom * ss
            if font_path:
                draw_t.text((px, py), line_text, fill=255, font=pil_font, anchor="ls")
            else:
                draw_t.text((px, py - size * zoom * ss * 0.8), line_text, fill=255, font=pil_font)
        if abs(skew_angle) >= 0.08:
            pivot = ((placed[0][1] - work_rect.x0) * zoom * ss, (placed[0][2] - work_rect.y0) * zoom * ss)
            tmask = tmask.rotate(-skew_angle, resample=Image.BICUBIC, center=pivot, fillcolor=0)
        tmask = tmask.resize((W, H), Image.LANCZOS)
        if blur_r > 0.05:
            tmask = tmask.filter(ImageFilter.GaussianBlur(radius=blur_r))

        a = np.array(tmask, dtype=np.float32) / 255.0
        strong = a[a > 0.15]
        if strong.size:
            # Bù lại độ đậm lõi chữ bị tụt khi làm mờ nét mảnh, giữ đúng độ đen của mực gốc
            scale = max(float(np.percentile(strong, 95)), 0.55)
            a = np.clip(a / scale, 0.0, 1.0)
        ink_alpha = a[:, :, None]
        fg_arr = np.array(fg_rgb, dtype=np.float32) * 255.0
        ink_layer = np.clip(fg_arr + rng.normal(0.0, noise_std * 0.5, size=(H, W, 3)), 0, 255)
        if ink_only:
            # Chỉ di chuyển mực, giữ nguyên nền giấy và các đường kẻ tại đích.
            ink = Image.fromarray(ink_layer.astype(np.uint8))
            ink.putalpha(Image.fromarray(np.rint(a * 255).astype(np.uint8)))
            buf = io.BytesIO()
            ink.save(buf, format="PNG")
            return work_rect, buf.getvalue(), blur_r
        canvas = canvas * (1.0 - ink_alpha) + ink_layer * ink_alpha

    # 3) Cho qua 1 vòng nén JPEG nhẹ để đồng bộ với bản scan
    comp_img = Image.fromarray(np.clip(canvas, 0, 255).astype(np.uint8), "RGB")
    if jpeg_quality and jpeg_quality < 98:
        jbuf = io.BytesIO()
        comp_img.save(jbuf, format="JPEG", quality=int(jpeg_quality))
        jbuf.seek(0)
        comp_img = Image.open(jbuf).convert("RGB")

    # 4) Làm mờ dần mép ngoài của mảnh ảnh để dán lên PDF không lộ đường viền
    ax0 = max(0, int(round((active_rect.x0 - work_rect.x0) * zoom)) - 2)
    ay0 = max(0, int(round((active_rect.y0 - work_rect.y0) * zoom)) - 2)
    ax1 = min(W, int(round((active_rect.x1 - work_rect.x0) * zoom)) + 2)
    ay1 = min(H, int(round((active_rect.y1 - work_rect.y0) * zoom)) + 2)
    om = Image.new("L", (W, H), 0)
    ImageDraw.Draw(om).rectangle([ax0, ay0, ax1, ay1], fill=255)
    om = om.filter(ImageFilter.GaussianBlur(radius=1.8))

    if erase_mask is not None and not placed:
        # Chỉ phủ nền giấy lên từng nét chữ cũ và viền khử răng cưa.
        om = Image.new("L", (W, H))
        x = round((r.x0 - work_rect.x0) * W / work_rect.width)
        y = round((r.y0 - work_rect.y0) * H / work_rect.height)
        mask = erase_mask.resize((max(1, round(r.width * W / work_rect.width)),
                                  max(1, round(r.height * H / work_rect.height))), Image.BILINEAR)
        om.paste(mask, (x, y))
        om = om.filter(ImageFilter.MaxFilter(5)).filter(ImageFilter.GaussianBlur(0.45))
        if cell_bottom is not None:
            # Mép làm mềm của vùng xoá không được chạm vào đường kẻ dưới ô.
            limit = int((cell_bottom - work_rect.y0 - 0.35) * H / work_rect.height)
            om.paste(0, (0, max(0, min(H, limit)), W, H))
        comp_img = Image.fromarray(paper)

    out_rgba = comp_img.convert("RGBA")
    out_rgba.putalpha(om)
    pbuf = io.BytesIO()
    out_rgba.save(pbuf, format="PNG")
    return work_rect, pbuf.getvalue(), blur_r


def _counter_rotate_png(png, rotation):
    """Trang hiển thị xoay thuận chiều kim đồng hồ nên quay sẵn ảnh ngược lại để khi xem ảnh vẫn đứng."""
    if not rotation:
        return png
    buf = io.BytesIO()
    Image.open(io.BytesIO(png)).rotate(rotation, expand=True).save(buf, format="PNG")
    return buf.getvalue()


def _insert_scan_patch(page, work_rect, png):
    """Dán mảnh ảnh (tọa độ theo hướng đọc) lên trang, đúng chiều kể cả khi trang có góc xoay."""
    page.insert_image(work_rect * page.derotation_matrix, stream=_counter_rotate_png(png, page.rotation),
                      overlay=True, keep_proportion=False)


def _scan_free_space(page, r):
    """Đo khoảng trống quanh dòng chữ trên ảnh scan -> (mép trái, mép phải) còn trống trong băng ngang của dòng."""
    zoom = 150 / 72
    left, right = page.rect.x0 + 15, page.rect.x1 - 15
    band = pymupdf.Rect(page.rect.x0, r.y0 + 1, page.rect.x1, r.y1 - 1) & page.rect
    if band.is_empty:
        return left, right
    ink, x_of, _ = _scan_ink(page, band, r, zoom)
    cols = np.nonzero(ink.sum(axis=0) >= 2)[0]
    xs = np.array([x_of(c) for c in cols])
    if xs.size:
        after, before = xs[xs > r.x1 + 3], xs[xs < r.x0 - 3]
        if after.size:
            right = min(right, float(after.min()) - 3)
        if before.size:
            left = max(left, float(before.max()) + 3)
    return left, right


def _scan_free_bottom(page, r, x0, x1):
    """Tọa độ y của nét mực đầu tiên bên dưới dòng chữ, trong khoảng ngang x0..x1."""
    below = pymupdf.Rect(x0, r.y1 + 2, x1, page.rect.y1) & page.rect
    if below.is_empty or below.height < 2 or below.width < 2:
        return page.rect.y1
    ink, _, y_of = _scan_ink(page, below, r, 150 / 72)
    rows = np.nonzero(ink.sum(axis=1) >= 3)[0]
    return y_of(rows[0]) if rows.size else page.rect.y1


def _scan_ink(page, clip, r, zoom):
    """Mặt nạ mực trong vùng clip; ngưỡng lấy giữa nền giấy và nét đậm nhất của dòng chữ r."""
    def gray(rect):
        p = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=rect, colorspace=pymupdf.csGRAY)
        return p, np.frombuffer(p.samples, np.uint8).reshape(p.height, p.width).astype(float)

    _, own = gray((r + (-2, -2, 2, 2)) & page.rect)
    pix, area = gray(clip)
    thresh = (float(np.percentile(own, 80)) + float(np.percentile(own, 1))) / 2
    return area < thresh, (lambda c: (pix.x + c) / zoom), (lambda c: (pix.y + c) / zoom)


def _wrap_text(text, font, size, avail):
    """Ngắt chữ thành các dòng không rộng quá avail; từ quá dài thì cắt theo ký tự."""
    adv = {ch: font.text_length(ch, fontsize=1) for ch in set(text) | {" "}}

    def width(t):
        return size * sum(adv[ch] for ch in t)

    out = []
    for para in text.split("\n"):
        line = ""
        for word in para.split():
            trial = f"{line} {word}" if line else word
            if width(trial) <= avail:
                line = trial
                continue
            if line:
                out.append(line)
            while len(word) > 1 and width(word) > avail:
                k = 1
                while width(word[:k + 1]) <= avail:
                    k += 1
                out.append(word[:k])
                word = word[k:]
            line = word
        out.append(line)
    return out


LINE_SPACING = 1.2


def layout_text(text, font, size, avail, oy, free_bottom, page_bottom):
    """Xếp chữ mới vào chỗ trống. Trả về (các dòng, cỡ chữ, có thể đè lên phần bên dưới không).

    Thứ tự ưu tiên: giữ nguyên số dòng (thu nhỏ tối đa còn 75%) -> tự xuống dòng -> xuống dòng và báo có thể đè.
    """
    def bottom(n, s):
        return oy + (n - 1) * s * LINE_SPACING + s * 0.25

    paras = text.split("\n")
    widest = max(font.text_length(p, fontsize=size) for p in paras)
    scales = [1.0, 0.95, 0.9, 0.85, 0.8, 0.75]
    fit = min(1.0, avail / widest) if widest > 0 else 1.0
    if fit >= 0.75:
        for k in [fit] + [k for k in scales if k < fit]:
            if len(paras) == 1 or bottom(len(paras), size * k) <= free_bottom:
                return paras, size * k, False
    for k in scales:
        lines = _wrap_text(text, font, size * k, avail)
        if bottom(len(lines), size * k) <= free_bottom:
            return lines, size * k, False
    for k in [0.75, 0.7, 0.65, 0.6, 0.55, 0.5]:
        lines = _wrap_text(text, font, size * k, avail)
        if bottom(len(lines), size * k) <= page_bottom:
            return lines, size * k, True
    raise PdfUserError("Nội dung mới quá dài, không đủ chỗ trên trang. Hãy rút ngắn chữ hoặc giảm cỡ chữ. File chưa bị thay đổi.")


def embedded_font(doc, page, span_font, text):
    """Lấy font gốc nhúng trong PDF nếu nó có đủ các ký tự của chữ mới."""
    target = span_font.split("+")[-1]
    for f in page.get_fonts(full=True):
        xref, basefont = f[0], f[3]
        if basefont.split("+")[-1] != target:
            continue
        try:
            _, ext, _, buf = doc.extract_font(xref)
            if not buf or ext in ("n/a", ""):
                return None
            font = pymupdf.Font(fontbuffer=buf)
            if all(ch == " " or font.has_glyph(ord(ch)) for ch in text):
                return font
        except Exception:
            return None
    return None


def color_from_int(c):
    return ((c >> 16) & 255) / 255, ((c >> 8) & 255) / 255, (c & 255) / 255


class PdfUserError(ValueError):
    """Lỗi có thông báo tiếng Việt, hiện thẳng cho người dùng được."""


PDF_LOCKED_MSG = "File PDF này có mật khẩu nên không mở được. Hãy mở bằng phần mềm đọc PDF, lưu lại bản không có mật khẩu rồi tải lên."


def _pdf_page_is_scan(page):
    area = abs(page.rect)
    img_area = 0
    for info in page.get_image_info():
        img_area += abs(pymupdf.Rect(info["bbox"]) & page.rect)
    if img_area / max(area, 1) <= 0.6:
        return False
    # Nếu trang vẫn có chữ vector nhìn thấy được (không phải lớp chữ ẩn OCR type==3) -> là PDF thường có nền/watermark
    try:
        visible_chars = sum(len(t.get("chars", ())) for t in page.get_texttrace() if t.get("type") != 3)
        if visible_chars >= 10:
            return False
    except Exception:
        pass
    return True


def _upright_rotation(direction):
    """Góc xoay trang (0/90/180/270) làm chữ có hướng viết này nằm ngang.

    /Rotate quay theo chiều kim đồng hồ; direction tính trong tọa độ gốc (trục y hướng xuống).
    """
    return int(round(-math.degrees(math.atan2(direction[1], direction[0])) / 90.0)) * 90 % 360


def _visible_spans(page):
    """Các đoạn chữ NHÌN THẤY (bỏ lớp chữ ẩn của máy scan), tọa độ gốc. "rot": góc xoay trang làm chữ nằm ngang."""
    spans = []
    try:
        traces = page.get_texttrace()
        invisible_seqnos = {t["seqno"] for t in traces if t.get("type") == 3}
    except Exception:
        invisible_seqnos = set()
    data = page.get_text("dict", flags=_flag("TEXT_PRESERVE_WHITESPACE") | _flag("TEXT_PRESERVE_LIGATURES"))
    for b in data["blocks"]:
        for l in b.get("lines", []):
            direction = l.get("dir", (1, 0))
            if max(abs(v) for v in direction) < 0.9995:
                continue  # chữ viết xiên (không ngang, không dọc): bỏ qua
            rot = _upright_rotation(direction)
            for s in l["spans"]:
                if s["text"].strip():
                    s["rot"] = rot
                    spans.append(s)
    return spans, bool(invisible_seqnos)


def _segment_at(words, x, y):
    """Đoạn chữ liền nhau chứa điểm (x, y)."""
    best = None
    for l in group_lines(words):
        for seg in l["segments"]:
            x0 = min(w["x0"] for w in seg) - 2
            x1 = max(w["x1"] for w in seg) + 2
            top = min(w["top"] for w in seg) - 2
            bottom = max(w["bottom"] for w in seg) + 2
            if x0 <= x <= x1 and top <= y <= bottom:
                best = seg
    return best


def _hidden_text_rotation(page, pt):
    """Góc xoay trang làm lớp chữ ẩn gần điểm bấm (tọa độ gốc) nằm ngang; None nếu không có chữ gần đó."""
    best, best_dist = None, 30.0
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            r = pymupdf.Rect(l["bbox"])
            dist = max(r.x0 - pt.x, pt.x - r.x1, r.y0 - pt.y, pt.y - r.y1, 0)
            if dist < best_dist and any(s["text"].strip() for s in l["spans"]):
                best, best_dist = l["dir"], dist
    if best is None:
        return None
    return _upright_rotation(best)


def _grid_limits(profile, pos):
    """Hai mép trong của đường kẻ bao quanh điểm bấm, trên ảnh đã chỉnh nghiêng."""
    dense = np.flatnonzero(profile > 0.52)
    # Chữ đậm có thể phủ hơn nửa dải đo, nhưng dày hơn nhiều so với đường kẻ.
    bands = [g for g in np.split(dense, np.flatnonzero(np.diff(dense) > 1) + 1) if 0 < len(g) <= 10]
    if not bands:
        return None
    rules = np.concatenate(bands)
    before, after = rules[rules < pos], rules[rules > pos]
    if not before.size or not after.size:
        return None
    return int(before[-1]) + 3, int(after[0]) - 2


def _check_tone(word, crop):
    """Phân biệt dấu hỏi và dấu huyền khi nét rời nghiêng rõ từ trái sang phải."""
    text = word["text"]
    vowels = "ảẻỉỏủỷ"
    if not any(ch in vowels for ch in text):
        return text
    x0, y0, x1, y1 = word["px"]
    image = crop[y0:y1, x0:x1] < 140
    font, _ = system_font("serif", False, False)
    width = max(font.text_length(text), 1)
    for i, ch in enumerate(text):
        if ch not in vowels:
            continue
        mid = (font.text_length(text[:i]) + font.text_length(ch)/2) / width * image.shape[1]
        for a, c, b, d, n, runs in components(image):
            if c > image.shape[0]*0.2 or d > image.shape[0]*0.42 or d-c < 4:
                continue
            if abs((a+b)/2-mid) > image.shape[0]*0.14 or n < 8:
                continue
            ys, xs = np.nonzero(image[c:d, a:b])
            if np.std(xs) > 0 and np.corrcoef(xs, ys)[0, 1] > 0.52:
                text = text[:i] + "àèìòùỳ"[vowels.index(ch)] + text[i+1:]
    return text


def _joined_letters(words):
    features = {}
    offset = 0
    for word in words:
        features.update({offset+i: shape for i, shape in word.get("letters", {}).items()})
        offset += len(word["text"]) + 1
    return features


def _retry_faint_words(crop, words):
    """Đọc riêng từ bị mất nét, giữ nguyên các từ đã rõ."""
    for word in words:
        if word["conf"] >= 65 or not word["text"].isalpha():
            continue
        x, y, right, bottom = word["px"]
        cut = np.pad(crop[y:bottom, x:right], 16, constant_values=255)
        thick = Image.fromarray(cut).filter(ImageFilter.MinFilter(3))
        again = tesseract_words(np.asarray(thick), 7, 0, keep_bars=True)
        if len(again) == 1 and again[0]["conf"] >= max(60, word["conf"]+12):
            word.update(text=again[0]["text"], conf=again[0]["conf"], doubt=True)


def _read_cell_ink(mask, samples=None, store=None, letters=None, gray=None):
    """OCR riêng phần mực của ô, kể cả dấu gạch và các số ngắn."""
    h, w = mask.shape
    if h <= 9 and w >= 1.8 * h and mask.mean() > 0.45:
        return "-"
    crop = np.pad(np.where(mask, 0, 255).astype(np.uint8), 14, constant_values=255)
    glyphs = number_glyphs(crop)
    config = "-c tessedit_char_whitelist=0123456789.," if glyphs else ""
    reference = ""
    if gray is not None and glyphs:
        # Nét đứt dễ biến một chữ số thành hai. Kiểm tra lại trên ảnh chưa nhị phân.
        original = np.pad(gray, 14, constant_values=255)
        raw = tesseract_words(original, 7, 0, config, keep_bars=True)
        reference = "".join(digits_of(w["text"]) for w in raw if w["conf"] >= 85)
    for mode in (7, 8):
        words = tesseract_words(crop, mode, min_conf=0, extra=config, keep_bars=True)
        text = " ".join(w["text"] for w in words).strip()
        if glyphs:
            digits = re.sub(r"\D", "", text)
            if reference and reference != digits:
                continue
            if len(digits) == sum(g[0] == "d" for g in glyphs):
                values = iter(digits)
                result = "".join(next(values) if g[0] == "d" else g[0] for g in glyphs)
                if samples is not None and mode == 7 and min(w["conf"] for w in words) >= 90:
                    samples.append((glyphs, result))
                    del samples[:-100]
                    if store is not None and WELL_FORMED_NUMBER.fullmatch(result):
                        store.remember([(glyphs, result)])
                return result
        elif text:
            if gray is not None:
                _retry_faint_words(crop, words)
                if w < h*0.35 and max(wd["conf"] for wd in words) < 70:
                    return ""
            for word in words:
                corrected = _check_tone(word, crop)
                if corrected != word["text"]:
                    word.update(text=corrected, doubt=True)
            if store is not None:
                store.letters.process(crop, words, capture=True)
                if letters is not None:
                    letters.update(_joined_letters(words))
            return " ".join(w["text"] for w in words)
    if reference:
        return ""
    # Học mẫu chữ số ngay trong phiên từ các ô có độ tin cậy cao.
    # Chỉ dùng nếu cả hai lượt OCR đều không đọc đủ số chữ số.
    if samples and glyphs:
        bank = learn_digits(samples)
        if len(bank) == 10 and min(map(len, bank.values())) >= 2:
            read = [read_digit(g, bank) if g[0] == "d" else (g[0], 1.0) for g in glyphs]
            if min(score for _, score in read) > 0.4:
                return "".join(ch for ch, _ in read)
    if store is not None and glyphs:
        candidate = match_digits(glyphs, store.load())
        if WELL_FORMED_NUMBER.fullmatch(candidate):
            return candidate
    return ""


def _faded_scan(gray):
    """Nét mực chủ yếu là xám, ít lõi đen so với tổng số điểm có mực."""
    ink = np.count_nonzero(gray < 200)
    return bool(ink > gray.size * 0.001 and np.count_nonzero(gray < 55) < ink * 0.30)


def _local_contrast(gray):
    """Cân bằng độ đậm theo vùng nhỏ trên bản sao dành cho OCR."""
    h, w = gray.shape
    grid = Image.fromarray(gray).resize((max(1, w//72), max(1, h//72)), Image.BOX)
    paper = grid.filter(ImageFilter.MaxFilter(3)).resize((w, h), Image.BILINEAR)
    ink = np.maximum(0, np.asarray(paper, np.float32) - gray)
    small = Image.fromarray(ink.astype(np.uint8)).resize((max(1, w//6), max(1, h//6)), Image.BOX)
    peak = small.filter(ImageFilter.MaxFilter(11)).resize((w, h), Image.BILINEAR)
    scale = np.maximum(40, np.asarray(peak, np.float32)*1.1)
    return np.clip(255 - 255*np.maximum(ink-6, 0)/scale, 0, 255).astype(np.uint8)


def _scan_table_cell(page, point, samples=None, store=None):
    """None nếu không có lưới, [] nếu ô trống. Giữ mặt nạ mực để không xóa khung."""
    z = 4
    clip = pymupdf.Rect(point.x - 190, point.y - 52, point.x + 190, point.y + 52) & page.rect
    pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), clip=clip, colorspace=pymupdf.csGRAY)
    image = Image.frombytes("L", (pix.width, pix.height), pix.samples)
    faded = _faded_scan(np.asarray(image))
    if faded:
        # Một ô diễn giải có thể rộng hơn nửa trang, cần thấy cả hai biên.
        clip.x0 = max(page.rect.x0, point.x-500)
        clip.x1 = min(page.rect.x1, point.x+500)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), clip=clip, colorspace=pymupdf.csGRAY)
        image = Image.frombytes("L", (pix.width, pix.height), pix.samples)
    cx, cy = point.x * z - pix.x, point.y * z - pix.y
    skew = estimate_skew(image)
    # Vệt máy quét chạy ngang tuyệt đối dù lưới bị nghiêng. Chỉ bỏ nét mảnh
    # kéo dài theo trục máy quét, tránh làm mất đường kẻ trên bảng thẳng.
    if abs(skew) > 0.4:
        raw = np.array(image)
        dark = raw < 175
        thin = dark[2:-2] & ~dark[:-4] & ~dark[4:]
        streak = thin.mean(axis=1) > 0.24
        raw[2:-2][streak[:, None] & thin] = 255
        image = Image.fromarray(raw)
    flat = image.rotate(skew, center=(cx, cy), resample=Image.BILINEAR, fillcolor=255)
    gray = np.asarray(flat)
    if faded:
        gray = _local_contrast(gray)
        ink = gray < 205
    else:
        ink = gray < max(110, _otsu_threshold(gray) + 12)
    span = 640 if faded else 140
    horizontal = _grid_limits(ink[:, max(0, int(cx)-span):int(cx)+span].mean(axis=1), cy)
    vertical = _grid_limits(ink.mean(axis=0), cx)
    if not horizontal or not vertical:
        return None
    left, right = vertical
    top, bottom = horizontal
    if min(right-left, bottom-top) < 14:
        return []
    cell = ink[top:bottom, left:right]
    clean = np.zeros_like(cell)
    for x0, y0, x1, y1, n, runs in components(cell):
        if n < 6 or (x1-x0 <= 6 and y1-y0 >= cell.shape[0]*0.9):
            continue
        if y1-y0 <= 5 and (y0 < 2 or y1 >= cell.shape[0]-1):
            continue
        for row, a, b in runs:
            clean[row, a:b] = True
    # Dấu gạch có thể đứng riêng. Hạt bụi nhỏ không được tính là một dòng.
    if not clean.any():
        return []
    if np.count_nonzero(clean.any(axis=0)) < 8 and np.count_nonzero(clean.any(axis=1)) < 10:
        return []
    if not any(y1-y0 >= 10 for x0, y0, x1, y1, _, _ in components(clean)):
        for x0, y0, x1, y1, n, runs in components(clean):
            if x1-x0 < 8:
                for row, a, b in runs:
                    clean[row, a:b] = False
    # Không lấy các dòng khác trong cùng ô hoặc một cụm cách xa điểm bấm.
    for axis, pos, gap in ((0, cy-top, 8), (1, cx-left, 32)):
        indexes = np.flatnonzero(clean.any(axis=1-axis))
        if not indexes.size:
            return []
        groups = np.split(indexes, np.flatnonzero(np.diff(indexes) > gap) + 1)
        nearest = min(groups, key=lambda g: max(g[0]-pos, pos-g[-1], 0))
        view = clean if axis == 0 else clean.T
        view[:nearest[0]] = False
        view[nearest[-1]+1:] = False
    ys, xs = np.nonzero(clean)
    a, b = int(xs.min()), int(xs.max())+1
    c, d = int(ys.min()), int(ys.max())+1
    mask = clean[c:d, a:b]
    letters = {}
    original = np.asarray(flat)[top+c:top+d, left+a:left+b] if faded else None
    text = _read_cell_ink(mask, samples, store, letters, original)
    if not text and mask.size < 24:
        return []
    cols = mask.any(axis=0)
    baseline = d - float(np.percentile(mask[::-1, cols].argmax(axis=0), 30))
    if text == "-":
        baseline = (c+d)/2 + (bottom-top)*0.17
    ox, oy = rotate_point(left+a, top+baseline, cx, cy, -skew)
    full = Image.new("L", image.size)
    full.paste(Image.fromarray(clean.astype(np.uint8)*255), (left, top))
    raw = full.rotate(-skew, center=(cx, cy), resample=Image.BILINEAR)
    box = raw.getbbox()
    if not box:
        return []
    x0, y0, x1, y1 = box
    return [dict(text=text, letters=letters, faded=faded, x0=(pix.x+x0)/z, top=(pix.y+y0)/z,
                 x1=(pix.x+x1)/z, bottom=(pix.y+y1)/z, skew=skew,
                 cell_origin=((pix.x+ox)/z, (pix.y+oy)/z), cell_width=(b-a)/z,
                 cell_bottom=(pix.y+bottom)/z if abs(skew) < 0.1 else None,
                 cell_height=(bottom-top)/z, mask=raw.crop(box))]


def _find_scan_segment(page, pt, view_rot, ocr_ready, samples=None, store=None):
    """Tìm đoạn chữ trên trang scan tại điểm pt (tọa độ gốc), tự nhận hướng chữ.

    Khi trả về, page.rotation được đặt theo hướng chữ nằm ngang và mọi tọa độ tính theo hướng đó.
    """
    rot = _hidden_text_rotation(page, pt)
    if ocr_ready and rot is None:
        page.set_rotation(0)
        cell = _scan_table_cell(page, pt, samples, store)
        if cell is not None:
            return cell
    if rot is not None:
        page.set_rotation(rot)
        mat = page.rotation_matrix
        words = []
        for w in page.get_text("words"):
            r = pymupdf.Rect(w[:4]) * mat
            words.append({"text": w[4], "x0": r.x0, "top": r.y0, "x1": r.x1, "bottom": r.y1})
        p = pt * mat
        words = [w for w in words if abs((w["top"] + w["bottom"]) / 2 - p.y) < 30]
        if words:
            segment = _segment_at(words, p.x, p.y)
            if segment:
                return segment
        if ocr_ready:
            cell = _scan_table_cell(page, p, samples, store)
            if cell is not None:
                return cell
    if not ocr_ready:
        return None
    # Thử hướng đang xem trước, rồi hướng gốc, rồi các hướng còn lại; dừng khi đọc được chữ rõ
    zoom = 300 / 72
    best, best_score, best_rot, best_image = None, 0.0, view_rot, None
    for rot in dict.fromkeys([view_rot, 0, 90, 270, 180]):
        page.set_rotation(rot)
        p = pt * page.rotation_matrix
        clip = pymupdf.Rect(page.rect.x0, p.y - 25, page.rect.x1, p.y + 25) & page.rect
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, colorspace=pymupdf.csGRAY)
        img = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width)
        faded = _faded_scan(img)
        variants = [(clean_image(img), pix, zoom)]
        if faded:
            variants.append((_local_contrast(img), pix, zoom))
            # Đọc riêng một dòng gần độ phân giải gốc để phục hồi các từ bị ngắt.
            native = _scan_dpi(page) / 72
            line = pymupdf.Rect(clip.x0, p.y-11, clip.x1, p.y+11) & page.rect
            small = page.get_pixmap(matrix=pymupdf.Matrix(native, native), clip=line, colorspace=pymupdf.csGRAY)
            pixels = np.frombuffer(small.samples, np.uint8).reshape(small.height, small.width)
            variants.append((clean_image(pixels), small, native))
        clear = False
        for cleaned, raster, scale in variants:
            words = []
            for wd in tesseract_words(cleaned, 6, min_conf=30):
                a, b, c, d = wd["px"]
                words.append({**wd, "faded": faded, "x0": (raster.x+a)/scale, "top": (raster.y+b)/scale,
                              "x1": (raster.x+c)/scale, "bottom": (raster.y+d)/scale})
            seg = _segment_at(words, p.x, p.y) if words else None
            if not seg:
                continue
            chars = [sum(ch.isalnum() for ch in w["text"]) for w in seg]
            conf = sum(w["conf"] * n for w, n in zip(seg, chars)) / max(sum(chars), 1)
            score = conf * min(sum(chars), 6)
            if faded:
                score += 12 * min(sum(chars), 40)
                if raster is not pix:
                    score *= 0.98
                if any(w["text"].startswith(("#", "(", "|")) for w in seg):
                    score *= 0.9
            if score > best_score:
                best, best_score, best_rot, best_image = seg, score, rot, cleaned
            clear |= conf >= 70 and sum(chars) >= 3
        if clear:
            break
    page.set_rotation(best_rot)
    if best and store is not None:
        store.letters.process(best_image, best, capture=True)
    return best


def find_target(pdf_bytes, page_no, x, y, ocr_ready=False, samples=None, store=None):
    """Tìm đoạn chữ tại điểm bấm (tọa độ PDF). Trả về dict mô tả hoặc None.

    "bbox" luôn là tọa độ gốc của trang. "rot" là góc xoay làm chữ nằm ngang; "origin" tính theo góc đó.
    """
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    try:
        page = doc[page_no - 1]
        view_rot = page.rotation
        page.set_rotation(0)  # chỉ trên bản mở tạm này, để khung trang khớp với tọa độ gốc
        pt = pymupdf.Point(x, y)
        scan = _pdf_page_is_scan(page)
        if not scan:
            spans, _ = _visible_spans(page)
            hits = [s for s in spans if (pymupdf.Rect(s["bbox"]) + (-1.5, -1.5, 1.5, 1.5)).contains(pt)]
            if not hits:
                return None
            s = min(hits, key=lambda s: abs(pymupdf.Rect(s["bbox"])))
            bold = bool(s["flags"] & 16) or "bold" in s["font"].lower()
            italic = bool(s["flags"] & 2) or any(k in s["font"].lower() for k in ("italic", "oblique"))
            page.set_rotation(s["rot"])
            return {
                "mode": "vector", "page": page_no, "bbox": tuple(s["bbox"]),
                "origin": tuple(pymupdf.Point(s["origin"]) * page.rotation_matrix),
                "text": s["text"], "font": s["font"], "size": round(s["size"], 2), "color": color_from_int(s["color"]), "rot": s["rot"],
                "bold": bold, "italic": italic, "family": font_family_of(s["font"]),
            }
        # ---- Trang scan: lấy chữ từ lớp chữ ẩn nếu có, không thì OCR quanh điểm bấm
        best = _find_scan_segment(page, pt, view_rot, ocr_ready, samples, store)
        if not best:
            return None
        bbox = (min(w["x0"] for w in best), min(w["top"] for w in best), max(w["x1"] for w in best), max(w["bottom"] for w in best))
        # Đo trên ảnh: màu nền, màu mực lõi chữ, vùng mực thật -> cỡ chữ (theo bề rộng) và đường chân chữ
        zoom = 200 / 72
        r = pymupdf.Rect(bbox)
        ring = (r + (-4, -4, 4, 4)) & page.rect
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=ring, colorspace=pymupdf.csRGB)
        arr = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width, pix.n)[:, :, :3].astype(int)
        lum = arr.mean(axis=2)
        bg = np.median(arr[lum >= np.percentile(lum, 60)], axis=0) / 255

        pad_x, pad_y = int((r.x0 - ring.x0) * zoom), int((r.y0 - ring.y0) * zoom)
        y_end = min(arr.shape[0], pad_y + max(1, int(r.height * zoom)))
        x_end = min(arr.shape[1], pad_x + max(1, int(r.width * zoom)))
        inner_rgb = arr[max(pad_y, 0):y_end, max(pad_x, 0):x_end]
        inner_lum = inner_rgb.mean(axis=2) if inner_rgb.size else lum
        ink_thresh = (float(inner_lum.min()) + float(np.percentile(lum, 60))) / 2.0
        ink_pixels = inner_rgb[inner_lum < ink_thresh] if inner_rgb.size else np.empty((0, 3))
        if len(ink_pixels) >= 5:
            dark_cut = np.percentile(ink_pixels.mean(axis=1), 35)
            fg = np.median(ink_pixels[ink_pixels.mean(axis=1) <= dark_cut], axis=0) / 255.0
        else:
            fg = np.median(arr[lum <= np.percentile(lum, 3)], axis=0) / 255.0

        skew = best[0].get("skew")
        if skew is None:
            page_pix = page.get_pixmap(matrix=pymupdf.Matrix(100 / 72, 100 / 72), colorspace=pymupdf.csGRAY)
            skew = estimate_skew(Image.frombytes("L", (page_pix.width, page_pix.height), page_pix.samples))

        text = " ".join(w["text"] for w in best)
        ink = lum < (lum.max() + lum.min()) / 2
        inner = ink[max(pad_y - 3, 0):pad_y + int(r.height * zoom) + 3, max(pad_x - 3, 0):pad_x + int(r.width * zoom) + 3]
        cols, rows = np.nonzero(inner.any(axis=0))[0], np.nonzero(inner.any(axis=1))[0]
        ref_font, _ = system_font("serif", False, False)
        unit = ref_font.text_length(text, fontsize=1)
        if "mask" in best[0]:
            cell = best[0]
            origin = cell["cell_origin"]
            size = cell["cell_width"] / unit if unit else 0
            if not text:
                size = min(cell["cell_height"] * 0.65, r.height * 1.4)
            elif text == "-" or not 4 <= size <= cell["cell_height"]:
                size = cell["cell_height"] * 0.65
        elif len(cols) and len(rows) and unit > 0:
            ox0 = max(pad_x - 3, 0)
            ink_x0 = ring.x0 + (ox0 + cols[0]) / zoom
            ink_w = (cols[-1] - cols[0] + 1) / zoom
            if best[0].get("faded") and ink_w < r.width * 0.9:
                # Nhãn đầu dòng có thể quá nhạt so với phần còn lại.
                ink_x0, ink_w = r.x0, r.width
            size = ink_w / unit
            # đường chân chữ: đáy phổ biến nhất của các cột có mực (chữ có đuôi như g, p, y là thiểu số)
            oy0 = max(pad_y - 3, 0)
            bottoms = [np.nonzero(inner[:, c])[0][-1] for c in cols]
            base = ring.y0 + (oy0 + float(np.percentile(bottoms, 60)) + 1) / zoom
            origin = (ink_x0, base)
        else:
            hs = sorted(w["bottom"] - w["top"] for w in best)
            size = hs[len(hs) // 2] * 1.05
            origin = (bbox[0], bbox[3] - size * 0.22)
        size = max(6.0, min(48.0, round(size * 4) / 4))
        return {
            "faded": best[0].get("faded", False),
            "letters": _joined_letters(best),
            "cell_bottom": best[0].get("cell_bottom"),
            "mask": best[0].get("mask"),
            "mode": "scan", "page": page_no, "bbox": tuple(r * page.derotation_matrix), "origin": origin,
            "rot": page.rotation,
            "text": text, "font": "", "size": size,
            "color": tuple(float(v) for v in fg), "bg": tuple(float(v) for v in bg),
            "bold": False, "italic": False, "family": "serif", "skew": skew,
        }
    finally:
        doc.close()


def _preview_layers(page, view_rot, zoom, draw_ink=None):
    """Nền đã xoá và lớp mực trong suốt cùng hệ tọa độ hiển thị."""
    def png_url(img):
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()

    page.set_rotation(view_rot)
    width, height = page.rect.width, page.rect.height
    zoom = min(zoom, 3000 / max(width, height))
    matrix = pymupdf.Matrix(zoom, zoom)
    bg = page.get_pixmap(matrix=matrix)
    result = dict(background=png_url(Image.frombytes("RGB", (bg.width, bg.height), bg.samples)),
                  width=width, height=height, ink=None)
    if draw_ink:
        page.set_rotation(0)
        with pymupdf.open() as blank:
            layer = blank.new_page(width=page.rect.width, height=page.rect.height)
            draw_ink(layer)
            layer.set_rotation(view_rot)
            scale = min(max(zoom, 2.5), 3500 / max(width, height))
            pix = layer.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=True)
            # MuPDF xuất RGBA đã nhân alpha.
            img = Image.frombytes("RGBa", (pix.width, pix.height), pix.samples)
            box = img.getchannel("a").getbbox()
            if box:
                x, y, right, bottom = box
                result.update(ink=png_url(img.crop(box).convert("RGBA")),
                              x=x / scale, y=y / scale,
                              w=(right - x) / scale, h=(bottom - y) / scale)
    return result


def _write_vector(page, placed, font, size, target, to_raw):
    page.set_rotation(0)
    pivot = pymupdf.Point(placed[0][1], placed[0][2])
    start = pivot * to_raw
    tw = pymupdf.TextWriter(page.rect)
    for line, x, y, _ in placed:
        tw.append(start + (pymupdf.Point(x, y) - pivot), line, font=font, fontsize=size)
    rot = target.get("rot", 0)
    tw.write_text(page, color=target["color"], morph=(start, pymupdf.Matrix(rot)) if rot else None)


def apply_text_edit(pdf_bytes, target, new_text, size=None, family=None, bold=None, italic=None,
                    align="auto", scan_blur=None, scan_jpeg=88, offset=(0, 0), preview_zoom=None):
    """Dịch theo pt trên trang đang xem. Chế độ xem trước trả về hai lớp ảnh."""
    with _doc(pdf_bytes) as doc:
        return _edit_document(doc, target, new_text, size, family, bold, italic, align,
                              scan_blur, scan_jpeg, offset, preview_zoom)


def _edit_document(doc, target, new_text, size, family, bold, italic, align,
                   scan_blur, scan_jpeg, offset, preview_zoom):
    page = doc[target["page"] - 1]
    view_rot = page.rotation
    view_to_raw = page.derotation_matrix
    dx, dy = map(float, offset)
    if not (abs(dx) <= page.rect.width and abs(dy) <= page.rect.height):
        raise PdfUserError("Vị trí chữ nằm ngoài trang.")
    page.set_rotation(target.get("rot", 0))  # góc làm chữ nằm ngang; trả lại góc xoay cũ trước khi lưu
    to_upright, to_raw = page.rotation_matrix, page.derotation_matrix
    page.set_rotation(0)
    r = pymupdf.Rect(target["bbox"])
    new_text = "\n".join(line.rstrip() for line in new_text.replace("\t", " ").splitlines()).strip("\n")
    size = float(size or target["size"])
    family = family or target["family"]
    bold = target["bold"] if bold is None else bold
    italic = target["italic"] if italic is None else italic
    ox, oy = target["origin"]
    if target.get("cell_bottom") and "\n" not in new_text:
        oy = min(oy, target["cell_bottom"] - size*0.24 - 0.55)

    # 1) Xoá chữ cũ (xoá thật, không chỉ che) mà không đụng tới ảnh và đường kẻ
    if target["mode"] == "vector":
        up = r * to_upright
        band = pymupdf.Rect(up.x0 + 0.3, oy - target["size"] * 0.65, up.x1 - 0.3, oy - target["size"] * 0.1)
        page.add_redact_annot(band * to_raw, fill=False)
    else:
        page.add_redact_annot(r, fill=False)  # lớp chữ ẩn (nếu có)
    kwargs = {"images": _flag("PDF_REDACT_IMAGE_NONE")}
    if hasattr(pymupdf, "PDF_REDACT_LINE_ART_NONE"):
        kwargs["graphics"] = pymupdf.PDF_REDACT_LINE_ART_NONE
    page.apply_redactions(**kwargs)
    page.set_rotation(target.get("rot", 0))  # từ đây tính theo hướng chữ nằm ngang
    r = r * to_upright

    if not new_text.strip():
        if target["mode"] == "scan":
            work_rect, patch_png, _ = _render_scan_patch(
                page, r, [], None, size, target["color"],
                blur_override=scan_blur, jpeg_quality=scan_jpeg, skew_angle=target.get("skew", 0.0), erase_mask=target.get("mask"), cell_bottom=target.get("cell_bottom"),
            )
            _insert_scan_patch(page, work_rect, patch_png)
        if preview_zoom:
            return _preview_layers(page, view_rot, preview_zoom)
        page.set_rotation(view_rot)
        out = doc.tobytes(garbage=3, deflate=True)
        return out, "Đã xoá chữ"

    # 2) Chọn font: font gốc nhúng trong file nếu đủ ký tự, không thì font hệ thống cùng họ
    font, used = None, ""
    if target["mode"] == "vector" and family == target["family"] and bold == target["bold"] and italic == target["italic"]:
        font = embedded_font(doc, page, target["font"], new_text.replace("\n", ""))
        if font:
            used = f"font gốc trong file ({target['font'].split('+')[-1]})"
    if font is None:
        font, name = system_font(family, bold, italic)
        used = f"font {name.rsplit('.', 1)[0]}"

    is_number = bool(re.fullmatch(r"[\d.,\s()%-]+", target["text"].strip()))
    centered = abs((r.x0 + r.x1) / 2 - page.rect.width / 2) < 4 and r.x0 > page.rect.width * 0.2
    if align == "auto" and centered:
        align = "center"
    if align == "auto":
        align = "right" if is_number else "left"

    # 3) Chỗ trống quanh chữ cũ -> cỡ chữ và cách xuống dòng, không để chữ tràn ra ngoài trang
    left_edge, right_edge = page.rect.x0 + 15, page.rect.x1 - 15
    spans = []
    if target["mode"] == "vector":
        for s in _visible_spans(page)[0]:
            if s["rot"] == target.get("rot", 0):
                spans.append({"bbox": tuple(pymupdf.Rect(s["bbox"]) * to_upright),
                              "origin": tuple(pymupdf.Point(s["origin"]) * to_upright)})
        same_line = [s["bbox"] for s in spans if abs(s["origin"][1] - oy) < 2]
        right_edge = min([b[0] - 2 for b in same_line if b[0] >= r.x1 - 0.5] + [right_edge])
        left_edge = max([b[2] + 2 for b in same_line if b[2] <= r.x0 + 0.5] + [left_edge])
    else:
        left_edge, right_edge = _scan_free_space(page, r)
    mid = (r.x0 + r.x1) / 2
    if align == "right":
        avail = max(r.width, r.x1 - left_edge)
        avail = min(avail, r.x1 - page.rect.x0 - 2)
        span_x = (r.x1 - avail, r.x1)
    elif align == "center":
        avail = max(r.width, 2 * min(mid - left_edge, right_edge - mid))
        avail = min(avail, 2 * min(mid - page.rect.x0, page.rect.x1 - mid) - 4)
        span_x = (mid - avail / 2, mid + avail / 2)
    else:
        avail = max(r.width, right_edge - ox)
        avail = min(avail, page.rect.x1 - ox - 2)
        span_x = (ox, ox + avail)
    avail = max(avail, size)

    page_bottom = page.rect.y1 - 10
    if target["mode"] == "vector":
        tops = [s["bbox"][1] for s in spans
                if s["origin"][1] > oy + 2 and s["bbox"][0] < span_x[1] and s["bbox"][2] > span_x[0]]
        free_bottom = min(tops + [page_bottom])
    elif "\n" in new_text or font.text_length(new_text, fontsize=size) * 0.75 > avail:
        free_bottom = min(_scan_free_bottom(page, r, *span_x), page_bottom)
    else:
        free_bottom = page_bottom
    lines, size, overlap = layout_text(new_text, font, size, avail, oy, free_bottom, page_bottom)

    placed = []
    for i, line in enumerate(lines):
        if not line:
            continue
        w = font.text_length(line, fontsize=size)
        x = r.x1 - w if align == "right" else (mid - w / 2 if align == "center" else ox)
        placed.append((line, x, oy + i * size * LINE_SPACING, w))
    note = f", {len(lines)} dòng" if len(lines) > 1 else ""
    if overlap:
        note += ". Lưu ý: chữ mới dài hơn chỗ trống nên có thể đè lên phần bên dưới, hãy xem lại trang hoặc bấm Hoàn tác"

    # Đổi vectơ dịch chuyển từ hướng nhìn sang hướng đọc, bỏ phần tịnh tiến của ma trận.
    transform = view_to_raw * to_upright
    delta = pymupdf.Point(dx, dy) * transform - pymupdf.Point(0, 0) * transform
    if target["mode"] == "scan":
        options = dict(blur_override=scan_blur, jpeg_quality=scan_jpeg, skew_angle=target.get("skew", 0.0), erase_mask=target.get("mask"), cell_bottom=target.get("cell_bottom"))
        separate = bool(preview_zoom or dx or dy or target.get("mask"))
        rect, png, used_blur = _render_scan_patch(
            page, r, placed, system_font_path(family, bold, italic), size, target["color"],
            ink_only=separate, **options)
        if separate:
            erase, paper, _ = _render_scan_patch(page, r, [], None, size, target["color"], **options)
            _insert_scan_patch(page, erase, paper)

        def draw_ink(dest):
            dest.set_rotation(target.get("rot", 0))
            _insert_scan_patch(dest, rect + (delta.x, delta.y, delta.x, delta.y), png)

        msg = f"Đã sửa (hòa trộn scan, độ mờ {used_blur:.2f}px) bằng {used}, cỡ {size:.1f}{note}"
    else:
        shifted = [(line, x + delta.x, y + delta.y, w) for line, x, y, w in placed]

        def draw_ink(dest):
            _write_vector(dest, shifted, font, size, target, to_raw)

        msg = f"Đã sửa bằng {used}, cỡ {size:.1f}{note}"

    if preview_zoom:
        return _preview_layers(page, view_rot, preview_zoom, draw_ink)
    draw_ink(page)
    page.set_rotation(view_rot)
    return doc.tobytes(garbage=3, deflate=True), msg


# ---------------------------------------------------------------------------
# Trang: xoay, xoá, sắp xếp, tách, ghép
# ---------------------------------------------------------------------------
def parse_order(text, total):
    """'3,1,2-4' -> [3,1,2,3,4] giữ nguyên thứ tự người dùng nhập."""
    out = []
    for part in text.replace(" ", "").split(","):
        if not part:
            continue
        m = re.fullmatch(r"(\d{1,9})(?:-(\d{1,9}))?", part)
        if not m:
            raise PdfUserError(f"Không hiểu “{part}”. Hãy nhập số trang như 1, 3-5.")
        a, b = int(m[1]), int(m[2] or m[1])
        bad = next((p for p in (a, b) if not 1 <= p <= total), None)
        if bad is not None:
            raise PdfUserError(f"Trang {bad} không tồn tại. File này có {total} trang.")
        out.extend(range(a, b + 1) if a <= b else range(a, b - 1, -1))
    return out


def _doc(b):
    doc = pymupdf.open(stream=b, filetype="pdf")
    if doc.needs_pass:
        doc.close()
        raise PdfUserError(PDF_LOCKED_MSG)
    return doc


def _bytes(doc):
    out = doc.tobytes(garbage=3, deflate=True)
    doc.close()
    return out


def rotate_pages(b, pages, angle):
    doc = _doc(b)
    for p in pages:
        doc[p - 1].set_rotation((doc[p - 1].rotation + angle) % 360)
    return _bytes(doc)


def delete_pages(b, pages):
    doc = _doc(b)
    if len(set(pages)) >= len(doc):
        doc.close()
        raise ValueError("Không thể xoá hết tất cả các trang.")
    doc.delete_pages(sorted({p - 1 for p in pages}))
    return _bytes(doc)


def reorder_pages(b, order):
    doc = _doc(b)
    doc.select([p - 1 for p in order])
    return _bytes(doc)


def extract_pages(b, pages):
    src = _doc(b)
    out = pymupdf.open()
    for p in pages:
        out.insert_pdf(src, from_page=p - 1, to_page=p - 1)
    src.close()
    return _bytes(out)


def file_to_pdf_bytes(data, filename):
    """PDF giữ nguyên; ảnh JPG/PNG -> 1 trang PDF."""
    if filename.lower().endswith(".pdf"):
        return data
    img = pymupdf.open(stream=data, filetype=filename.rsplit(".", 1)[-1].lower())
    pdf = img.convert_to_pdf()
    img.close()
    return pdf


def merge_pdfs(items, drops=None):
    """Ghép các PDF theo thứ tự. drops[i] = các số trang (từ 1) cần bỏ ở file thứ i."""
    out = pymupdf.open()
    for i, data in enumerate(items):
        src = _doc(data)
        drop = drops[i] if drops else ()
        if drop:
            if len(set(drop)) >= len(src):
                raise ValueError("Không thể xoá hết tất cả các trang của một file.")
            src.delete_pages(sorted({p - 1 for p in drop}))
        out.insert_pdf(src)
        src.close()
    return _bytes(out)


def page_count(b):
    doc = _doc(b)
    n = len(doc)
    doc.close()
    return n


# ---------------------------------------------------------------------------
# Chữ ký / con dấu
# ---------------------------------------------------------------------------
def prepare_stamp(data, remove_white=True, threshold=225):
    """Ảnh chữ ký/con dấu -> PNG nền trong suốt. Trả về (png bytes, tỉ lệ cao/rộng)."""
    img = ImageOps.exif_transpose(Image.open(io.BytesIO(data))).convert("RGBA")
    if remove_white:
        arr = np.array(img).astype(np.float32)
        rgb = arr[:, :, :3]
        light = rgb.min(axis=2)
        # càng gần trắng càng trong suốt (mép mềm, không bị răng cưa)
        alpha = np.clip((255 - light) * 255 / max(1, 255 - threshold), 0, 255)
        arr[:, :, 3] = np.minimum(arr[:, :, 3], alpha)
        img = Image.fromarray(arr.astype(np.uint8), "RGBA")
        bbox = img.getbbox()
        if bbox:
            img = img.crop(bbox)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue(), img.height / max(img.width, 1)


def remove_signature_bg(img_bytes, threshold=215, softness=45, darken=1.2, mode="original"):
    """Tách nền ảnh chữ ký / con dấu thành PNG trong suốt tự nhiên (Soft Alpha + khử bóng đổ)."""
    raw_img = ImageOps.exif_transpose(Image.open(io.BytesIO(img_bytes)))
    if raw_img.mode in ("RGBA", "LA") or (raw_img.mode == "P" and "transparency" in raw_img.info):
        rgba = raw_img.convert("RGBA")
        white_bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
        img = Image.alpha_composite(white_bg, rgba).convert("RGB")
    else:
        img = raw_img.convert("RGB")
    arr = np.asarray(img, dtype=np.float32)

    # 1. Ước lượng nền giấy bằng blur mạnh (thu nhỏ trước để chạy nhanh trên Cloud)
    gray = img.convert("L")
    w0, h0 = gray.size
    max_bg_dim = 600
    if max(w0, h0) > max_bg_dim:
        scale = max_bg_dim / max(w0, h0)
        bg_small = gray.resize((max(1, int(w0 * scale)), max(1, int(h0 * scale))), Image.BILINEAR)
        radius = max(10, min(bg_small.size) // 15)
        bg_blur = bg_small.filter(ImageFilter.GaussianBlur(radius=radius)).resize((w0, h0), Image.BILINEAR)
    else:
        radius = max(15, min(w0, h0) // 15)
        bg_blur = gray.filter(ImageFilter.GaussianBlur(radius=radius))
    bg_arr = np.maximum(np.asarray(bg_blur, dtype=np.float32), 1.0)

    gray_arr = np.asarray(gray, dtype=np.float32)
    norm = np.clip((gray_arr / bg_arr) * 255.0, 0, 255)

    # 2. Tính kênh Alpha chuyển mờ ở rìa nét bút
    low = max(0, threshold - softness)
    high = min(255, threshold)
    if high <= low:
        alpha = np.where(norm < threshold, 255.0, 0.0)
    else:
        alpha = np.clip((high - norm) / (high - low), 0.0, 1.0)

    alpha = np.power(alpha, 1.0 / max(darken, 0.2))
    alpha_u8 = (alpha * 255.0).astype(np.uint8)

    # 3. Chọn màu mực
    if mode == "blue":
        rgb = np.zeros_like(arr, dtype=np.uint8)
        rgb[..., 0], rgb[..., 1], rgb[..., 2] = 20, 65, 175
    elif mode == "black":
        rgb = np.full_like(arr, 25, dtype=np.uint8)
    else:
        rgb = np.clip(arr * (255.0 / np.maximum(bg_arr[..., None], 180.0)), 0, 255).astype(np.uint8)

    out_img = Image.fromarray(np.dstack([rgb, alpha_u8]), mode="RGBA")

    # 4. Cắt sát viền trống quanh chữ ký
    bbox = out_img.split()[3].getbbox()
    if bbox:
        out_img = out_img.crop(bbox)

    buf = io.BytesIO()
    out_img.save(buf, format="PNG")
    return buf.getvalue()


def make_checker_preview(png_bytes, cell=12):
    """Đặt chữ ký lên nền ô caro nhạt để dễ kiểm tra độ sạch khi tách nền."""
    sig = Image.open(io.BytesIO(png_bytes)).convert("RGBA")
    sig.thumbnail((480, 320), Image.LANCZOS)
    w, h = sig.size
    pad = 16
    cw, ch = w + pad * 2, h + pad * 2
    yy, xx = np.indices((ch, cw))
    grid = ((xx // cell) + (yy // cell)) % 2
    bg = np.where(grid[..., None] == 0, 245, 225).astype(np.uint8)
    bg = np.repeat(bg, 3, axis=2)
    canvas = Image.fromarray(bg, mode="RGB").convert("RGBA")
    canvas.alpha_composite(sig, (pad, pad))
    return canvas.convert("RGB")


def insert_stamp(b, pages, cx, cy, width_pt, png, ratio):
    """Đặt ảnh tại tâm (cx, cy) theo tọa độ trang đang hiển thị (đã xoay)."""
    doc = _doc(b)
    h = width_pt * ratio
    for p in pages:
        page = doc[p - 1]
        shown = pymupdf.Rect(cx - width_pt / 2, cy - h / 2, cx + width_pt / 2, cy + h / 2)
        rect = shown * page.derotation_matrix
        page.insert_image(rect, stream=_counter_rotate_png(png, page.rotation), keep_proportion=True, overlay=True)
    return _bytes(doc)


# ---------------------------------------------------------------------------
# Vẽ trang thành ảnh để xem / bấm
# ---------------------------------------------------------------------------
def render_page(b, page_no, zoom, highlight=None, stamp=None):
    """Ảnh trang (đã xoay như khi xem). highlight: khung chữ (tọa độ gốc). stamp: (png, cx, cy, w, ratio)."""
    doc = _doc(b)
    page = doc[page_no - 1]
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    rot = page.rotation_matrix
    doc.close()
    if highlight or stamp:
        img = img.convert("RGBA")
        overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
        draw = ImageDraw.Draw(overlay)
        if highlight:
            r = pymupdf.Rect(highlight) * rot
            draw.rectangle([r.x0 * zoom - 2, r.y0 * zoom - 2, r.x1 * zoom + 2, r.y1 * zoom + 2],
                           outline=(220, 30, 30, 255), width=2, fill=(255, 220, 0, 60))
        if stamp:
            png, cx, cy, w, ratio = stamp
            simg = Image.open(io.BytesIO(png)).convert("RGBA")
            sw, sh = max(1, int(w * zoom)), max(1, int(w * ratio * zoom))
            simg = simg.resize((sw, sh))
            overlay.alpha_composite(simg, (int(cx * zoom - sw / 2), int(cy * zoom - sh / 2)))
        img = Image.alpha_composite(img, overlay).convert("RGB")
    return img


def displayed_to_pdf(b, page_no, x, y, disp_w, disp_h):
    """Điểm bấm trên ảnh hiển thị -> (tọa độ trang đang hiển thị, tọa độ gốc dùng cho chữ)."""
    doc = _doc(b)
    page = doc[page_no - 1]
    W, H = page.rect.width, page.rect.height
    shown = pymupdf.Point(x * W / disp_w, y * H / disp_h)
    raw = shown * page.derotation_matrix
    doc.close()
    return (shown.x, shown.y), (raw.x, raw.y)


# ============================================================================
# Giao diện
# ============================================================================
ENGINE_BASIC = "⚡ Cơ bản (pdfplumber / Tesseract)"
ENGINE_AI = "✨ AI (Gemini — cho PDF scan mờ / nghiêng)"


def ui_excel():
    uploaded = st.file_uploader("Tải lên file PDF", type=["pdf"], key="excel_up", **UPLOAD_LIMIT)

    if not uploaded:
        st.session_state.pop("result", None)
        st.session_state.pop("page_cache", None)
        st.session_state.pop("ai_page_cache", None)
        return

    raw_bytes = uploaded.getvalue()
    raw_hash = hashlib.md5(raw_bytes).hexdigest()

    # Đọc nhanh số trang & loại trang (1 lần nhờ cache)
    try:
        kinds = inspect_pdf(raw_hash, raw_bytes)
    except Exception:
        st.error("Không mở được file. File có thể bị hỏng hoặc có mật khẩu.")
        return
    total_pages = len(kinds)
    n_scan = kinds.count(KIND_SCAN)
    n_scan_text = kinds.count(KIND_SCAN_TEXT)

    tags = [f"**{total_pages}** trang"]
    if n_scan_text:
        tags.append(f"{n_scan_text} trang scan có sẵn chữ")
    if n_scan:
        tags.append(f"{n_scan} trang ảnh scan")
    st.caption(f"📄 {uploaded.name} · " + " · ".join(tags))

    engine = st.radio(
        "Công cụ đọc",
        [ENGINE_BASIC, ENGINE_AI],
        horizontal=True,
        key="excel_engine",
        help="Dùng Cơ bản cho PDF xuất từ phần mềm. Dùng AI (Gemini) khi PDF là ảnh scan nghiêng, mờ hoặc bị dồn ô.",
    )

    if engine == ENGINE_AI:
        if not GEMINI_LIBS:
            st.error("Chưa cài thư viện `google-genai`. Mở Terminal và chạy:")
            st.code("python3 -m pip install google-genai")
            return
        if not PYMUPDF:
            st.error("Cần thư viện `pymupdf` để cắt trang PDF thành ảnh.")
            st.code("python3 -m pip install pymupdf")
            return

        api_key = get_gemini_api_key()
        if not api_key:
            with st.expander("🔑 Cấu hình Gemini API Key", expanded=True):
                st.warning(
                    "Chưa tìm thấy `GEMINI_API_KEY` trong `st.secrets`. "
                    "Trên máy local: tạo `.streamlit/secrets.toml` với `GEMINI_API_KEY = \"...\"`. "
                    "Trên Streamlit Cloud: vào **Settings → Secrets**."
                )
                manual_key = st.text_input(
                    "Hoặc nhập tạm API Key cho phiên này (không lưu lại)",
                    type="password",
                    key="ai_temp_key",
                )
                if manual_key.strip():
                    api_key = manual_key.strip()

        c1, c2 = st.columns(2)
        ai_layout = c1.radio(
            "Cách xuất Excel",
            ["Gộp tất cả vào một sheet", "Mỗi trang PDF một sheet"],
            horizontal=True,
            key="ai_layout",
        )
        number_style = c2.selectbox("Định dạng số", [NUM_VN, NUM_EN, NUM_TEXT], key="ai_num_style")

        with st.expander("⚙️ Tuỳ chọn nâng cao"):
            page_text = st.text_input("Trang cần lấy (VD: 1-3, 5). Để trống = tất cả", "", key="ai_pages")
            a1, a2, a3 = st.columns(3)
            model_name = a1.selectbox("Model Gemini", AI_MODEL_OPTIONS, index=0, key="ai_model")
            batch_size = a2.slider(
                "Số trang / lô", 1, 2, 1, key="ai_batch",
                help="1 trang/lô chính xác nhất cho bảng dày; 2 trang/lô tiết kiệm request trên gói Free.",
            )
            delay_sec = a3.number_input("Nghỉ giữa các lô (giây)", 0.0, 10.0, 1.0, 0.5, key="ai_delay")

        submitted = st.button("🚀 Chuyển sang Excel", type="primary", width="stretch", disabled=not bool(api_key), key="ai_run")
        if submitted:
            try:
                pages = parse_page_range(page_text, total_pages)
            except ValueError:
                st.error("Phạm vi trang không hợp lệ. Ví dụ đúng: 1-3, 5, 8")
                return
            if not pages:
                st.error("Không có trang nào nằm trong phạm vi đã nhập.")
                return

            ai_cache = st.session_state.setdefault("ai_page_cache", {})
            if ai_cache.get("_file") != raw_hash:
                ai_cache.clear()
                ai_cache["_file"] = raw_hash
            cache_key = (tuple(pages), model_name, batch_size)

            if cache_key in ai_cache:
                extracted_pages = ai_cache[cache_key]
            else:
                client = genai.Client(api_key=api_key)
                extracted_pages = []
                total_batches = math.ceil(len(pages) / batch_size)
                progress = st.progress(0.0, text="Đang chuẩn bị...")
                status = st.empty()
                prev_headers = []
                try:
                    for b_idx in range(total_batches):
                        chunk = pages[b_idx * batch_size : (b_idx + 1) * batch_size]
                        batch_items = [
                            (p, _render_pdf_page_jpeg(raw_bytes, p, dpi=AI_PDF_DPI))
                            for p in chunk
                        ]
                        labels = ", ".join(str(p) for p in chunk)
                        status.info(f"Đang gửi AI lô {b_idx + 1}/{total_batches} (trang: {labels})...")
                        batch_res = extract_table_batch_ai(client, model_name, batch_items, prev_headers=prev_headers)
                        del batch_items
                        for entry in batch_res:
                            if entry.get("headers"):
                                prev_headers = entry["headers"]
                            extracted_pages.append(entry)
                        progress.progress((b_idx + 1) / total_batches, text=f"Đã xong lô {b_idx + 1}/{total_batches}")
                        if b_idx < total_batches - 1 and delay_sec > 0:
                            time.sleep(delay_sec)
                    ai_cache[cache_key] = extracted_pages
                except Exception as e:
                    st.error(f"Lỗi khi gọi Gemini API: {e}")
                    if _is_rate_limit_error(e):
                        st.caption("Gợi ý: tăng thời gian nghỉ giữa các lô hoặc chọn 2 trang/lô.")
                    return
                finally:
                    status.empty()

            try:
                excel_bytes, preview_dfs = build_ai_excel(extracted_pages, ai_layout, number_style)
                base = uploaded.name.rsplit(".", 1)[0]
                st.session_state["result"] = {
                    "engine": ENGINE_AI,
                    "name": uploaded.name,
                    "file": base + ".xlsx",
                    "excel": excel_bytes,
                    "pages": len(extracted_pages),
                    "preview_dfs": preview_dfs,
                }
            except Exception as e:
                st.error(f"Lỗi khi tạo file Excel ({type(e).__name__}): {e}")
                return

        result = st.session_state.get("result")
        if result and result.get("engine") == ENGINE_AI and result["name"] == uploaded.name:
            if not result["excel"]:
                st.warning("AI không trích xuất được bảng dữ liệu nào từ các trang đã chọn.")
            else:
                total_rows = sum(len(d) for _, d in result["preview_dfs"])
                st.success(f"Đã đọc **{result['pages']}** trang bằng Gemini AI, tổng **{total_rows}** dòng dữ liệu.")
                st.download_button(
                    "⬇️ Tải file Excel (.xlsx)",
                    result["excel"],
                    file_name=result["file"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    width="stretch",
                )
                if result["preview_dfs"]:
                    st.subheader("Xem trước")
                    for i, (label, df) in enumerate(result["preview_dfs"], start=1):
                        with st.expander(f"{label} — {len(df)} dòng × {len(df.columns)} cột", expanded=(i == 1)):
                            st.dataframe(df, width="stretch", hide_index=True)
        return

    # ---- Chế độ cơ bản: pdfplumber / Tesseract
    if n_scan and not OCR_READY:
        st.warning(f"Máy chưa cài OCR ({OCR_MSG}) — nên chuyển sang **✨ AI (Gemini)** để đọc {n_scan} trang ảnh scan.")

    c1, c2 = st.columns(2)
    looks_fin = bool(re.search(r"bctc|bao ?cao ?tai ?chinh|financial ?(statement|report)", re.sub(r"[\W_]+", " ", bare(uploaded.name).lower())))
    if st.session_state.get("basic_mode") == MODE_FIN:
        st.session_state["basic_mode"] = "Giữ bố cục"
    mode_short = c1.radio("Kiểu chuyển đổi", ["Giữ bố cục", "Chỉ lấy bảng"], horizontal=True, key="basic_mode",
                          help="File báo cáo tài chính được tự nhận ra: tất cả nằm trong một sheet, số được đối chiếu bằng các phép cộng.")
    mode = {"Giữ bố cục": MODE_LAYOUT}.get(mode_short, MODE_TABLE)
    number_style = c2.selectbox("Định dạng số", [NUM_VN, NUM_EN, NUM_TEXT], key="basic_num_style")

    norm_options = [NORM_CHROME, NORM_RASTER, NORM_OFF] if PYMUPDF else [NORM_OFF]
    with st.expander("⚙️ Tuỳ chọn nâng cao"):
        norm_mode = st.selectbox(
            "Chuẩn hóa PDF trước khi đọc",
            norm_options,
            index=0,
            key="basic_norm_mode",
            help="Mặc định chuẩn hóa cấu trúc giống Chrome → In → Lưu PDF. Chọn in phẳng 300 DPI nếu file bị lỗi font.",
        )
        if norm_mode == NORM_RASTER and not OCR_READY:
            st.warning(f"Máy chưa cài OCR ({OCR_MSG}) nên chế độ in phẳng thành ảnh sẽ không đọc được chữ.")
        page_text = st.text_input("Trang cần lấy (VD: 1-3, 5). Để trống = tất cả", "", key="basic_pages")
        a1, a2 = st.columns(2)
        with a1:
            use_ocr = st.checkbox("Dùng OCR cho trang ảnh scan", value=OCR_READY, disabled=not OCR_READY, key="basic_ocr")
            clean_scan = st.checkbox(
                "Bỏ lớp chữ sẵn trên trang scan để tự OCR lại",
                value=(OCR_READY and norm_mode != NORM_RASTER),
                disabled=(not OCR_READY or norm_mode == NORM_RASTER),
                key="basic_clean_scan",
            )
            drop_stamps = st.checkbox("Bỏ chữ rác trên con dấu, chữ ký", value=True, key="basic_drop_stamps")
            use_text_strategy = st.checkbox("Bảng không có đường kẻ ô", value=False, key="basic_text_strat")
        with a2:
            one_sheet_per_page = st.checkbox("Mỗi trang PDF một sheet (kiểu bố cục)", value=False, key="basic_one_sheet")
            layout = st.radio("Cách xuất bảng", ["Gộp tất cả vào một sheet", "Mỗi bảng một sheet"], horizontal=True, key="basic_layout")
            first_row_header = st.checkbox("Dòng đầu tiên là tiêu đề cột", value=True, key="basic_hdr")
            merge_pages = st.checkbox("Nối bảng bị ngắt sang trang sau", value=True, key="basic_merge")

    submitted = st.button("🚀 Chuyển sang Excel", type="primary", width="stretch", key="basic_run")

    if submitted:
        try:
            pages = parse_page_range(page_text, total_pages)
        except ValueError:
            st.error("Phạm vi trang không hợp lệ. Ví dụ đúng: 1-3, 5, 8")
            return
        if not pages:
            st.error("Không có trang nào nằm trong phạm vi đã nhập.")
            return

        use_ocr = bool(use_ocr and OCR_READY)
        progress = st.progress(0.0, text="Đang bắt đầu...")

        def on_progress(done, total):
            progress.progress(done / total, text=f"Đã xử lý {done}/{total} trang...")

        try:
            if norm_mode != NORM_OFF:
                progress.progress(0.0, text="Đang chuẩn hóa file PDF...")
                with HEAVY_LOCK:
                    pdf_bytes = normalize_pdf_like_chrome(raw_hash, raw_bytes, norm_mode)
                free_memory()
                file_hash = hashlib.md5(pdf_bytes).hexdigest()
            else:
                pdf_bytes, file_hash = raw_bytes, raw_hash

            page_results = process_pages(
                pdf_bytes, file_hash, pages, use_text_strategy, use_ocr, drop_stamps, bool(clean_scan and use_ocr), on_progress, looks_fin
            )
            progress.progress(1.0, text="Đang tạo file Excel...")
            base = uploaded.name.rsplit(".", 1)[0]
            has_content = any(d["words"] for _, d in page_results)
            # báo cáo tài chính: tự nhận ra, trừ khi người dùng muốn mỗi trang PDF một sheet
            if not (mode == MODE_LAYOUT and one_sheet_per_page) and is_fin_report(page_results, looks_fin):
                only_tables, mode = mode == MODE_TABLE, MODE_FIN
            checks = check_totals(page_results, number_style) if mode != MODE_FIN else []
            if mode == MODE_FIN:
                split = only_tables and layout != "Gộp tất cả vào một sheet"
                excel, stats = build_fin_excel(page_results, number_style, not split, not only_tables)
                result, checks = {"mode": mode, "excel": excel, "stats": stats}, []
            elif mode == MODE_LAYOUT:
                excel = build_layout_excel(page_results, number_style, one_sheet_per_page) if has_content else None
                result = {"mode": mode, "excel": excel, "n_tables": sum(len(d["tables"]) for _, d in page_results),
                          "pages": len(pages)}
            else:
                tables = tables_from_results(page_results, first_row_header)
                labeled = merge_continued_tables(tables) if merge_pages else [(str(p), d) for p, d in tables]
                excel = build_table_excel(labeled, layout, number_style) if labeled else None
                result = {"mode": mode, "excel": excel, "tables": labeled}
            progress.progress(1.0, text="Xong!")
            n_ocr = sum(1 for _, d in page_results if d["kind"] != KIND_VECTOR)
            result.update(checks=checks, engine=ENGINE_BASIC, name=uploaded.name, file=base + ".xlsx", scanned=n_ocr,
                          doubts=[w["text"] for _, d in page_results for w in d["words"] if w.get("doubt")] if mode != MODE_FIN else [])
            st.session_state["result"] = result
        except Exception as e:
            st.error(f"Lỗi khi xuất Excel ({type(e).__name__}): {e}")
            return

    result = st.session_state.get("result")
    if result and result.get("engine", ENGINE_BASIC) == ENGINE_BASIC and result["name"] == uploaded.name:
        if not result["excel"]:
            st.warning(
                "Không lấy được nội dung. Hãy thử bật **✨ AI (Gemini)** hoặc mở **⚙️ Tuỳ chọn nâng cao → Bảng không có đường kẻ ô**."
            )
        else:
            if result["mode"] == MODE_FIN:
                s = result["stats"]
                st.success(f"Nhận ra đây là báo cáo tài chính. Đã lấy {s['tables']} bảng số liệu, "
                           + ("gộp chung trong một sheet." if len(s["sheets"]) == 1 else f"chia thành các sheet: {', '.join(s['sheets'])}."))
                if s["matched"]:
                    st.info(f"✅ Đã đối chiếu {s['matched'] + s['off']} phép cộng trong báo cáo, {s['matched']} phép khớp."
                            + (f" {s['fixed']} số đọc sai đã được sửa theo phép cộng (ô tô xanh, có ghi chú số cũ)." if s["fixed"] else ""))
                if s["doubts"]:
                    st.warning(f"Có {len(s['doubts'])} ô cần dò lại (tô vàng): " + ", ".join(s["doubts"][:30]))
                if s["review"]:
                    with st.expander(f"Xem {len(s['review'])} ô cần dò lại hoặc đã được sửa", expanded=bool(s["doubts"])):
                        st.dataframe(pd.DataFrame(sorted(s["review"], key=lambda x: "đã sửa" in x[5]),
                                                  columns=["Sheet", "Ô", "Trang PDF", "Chỉ tiêu", "Số trong Excel", "Lý do"]).fillna(""), width="stretch", hide_index=True)
            elif result["mode"] == MODE_LAYOUT:
                st.success(f"Đã chuyển {result['pages']} trang (tìm thấy {result['n_tables']} bảng), giữ nguyên bố cục.")
            else:
                total_rows = sum(len(d) for _, d in result["tables"])
                st.success(f"Đã tìm thấy {len(result['tables'])} bảng, tổng {total_rows} dòng.")
            show_totals(result.get("checks", []))
            if result.get("scanned"):
                st.caption("⚠️ Có trang là ảnh scan — chữ được nhận dạng tự động, hãy dò lại các con số quan trọng.")
                if result.get("doubts"):
                    where = "được tô vàng trong Excel" if result["mode"] == MODE_LAYOUT else "cần dò lại"
                    st.warning(f"Có {len(result['doubts'])} con số đọc chưa chắc chắn ({where}): " + ", ".join(result["doubts"][:30]))
            st.download_button(
                "⬇️ Tải file Excel (.xlsx)",
                result["excel"],
                file_name=result["file"],
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width="stretch",
            )
            if result["mode"] == MODE_TABLE:
                st.subheader("Xem trước")
                for i, (pages, df) in enumerate(result["tables"], start=1):
                    with st.expander(f"Bảng {i} — trang {pages} — {len(df)} dòng × {len(df.columns)} cột", expanded=(i == 1)):
                        st.dataframe(df, width="stretch", hide_index=True)


# ---------------------------------------------------------------------------
# Giao diện: Sửa PDF
# ---------------------------------------------------------------------------
try:
    from streamlit_image_coordinates import streamlit_image_coordinates

    CLICK_OK = True
except ImportError:
    CLICK_OK = False

MAX_UNDO = 15


def tabs_keep(labels, key):
    """Tab nhớ vị trí: sau khi bấm Lưu/Áp dụng vẫn ở nguyên tab đang dùng (Streamlit bản cũ thì dùng tab thường)."""
    try:
        return st.tabs(labels, key=key, on_change="rerun")
    except TypeError:
        return st.tabs(labels)


def ed_state():
    return st.session_state.setdefault("ed", {"bytes": None, "name": "", "src": None, "history": [], "target": None,
                                               "last_click": None, "stamp_pos": None, "ver": 0})


def ed_commit(new_bytes, msg):
    ed = ed_state()
    ed.pop("last_text", None)
    ed["history"].append(UndoFile(ed["bytes"]))
    ed["history"] = ed["history"][-MAX_UNDO:]
    ed["bytes"] = new_bytes
    ed["target"] = None
    ed["stamp_pos"] = None
    ed["ver"] += 1
    st.session_state["ed_msg"] = msg
    st.session_state["gc_due"] = True


@st.cache_data(show_spinner=False, max_entries=8, ttl=1800)
def cached_render(doc_hash, page_no, zoom, _b, highlight=None):
    return render_page(_b, page_no, zoom, highlight=highlight)


def clicked_point(img, key, b, page_no, width=None):
    """Hiện ảnh trang cho bấm. Trả về (tọa độ hiển thị, tọa độ gốc) của LẦN BẤM MỚI, không thì None."""
    ed = ed_state()
    kwargs = {"key": key, "cursor": "crosshair"}
    if width is not None:
        kwargs["width"] = int(width)
    else:
        kwargs["width"] = "stretch"
    value = streamlit_image_coordinates(img, **kwargs)
    if not value or "x" not in value:
        return None
    stamp = (key, value.get("unix_time"))
    if ed.get("last_click") == stamp:
        return None
    ed["last_click"] = stamp
    return displayed_to_pdf(b, page_no, value["x"], value["y"], value["width"], value["height"])


TEXT_PLACER_HTML = r"""<!doctype html>
<html lang="vi"><meta charset="utf-8">
<style>
body{margin:0;font:14px system-ui;color:var(--text,#333)}
textarea,button{font:inherit;color:inherit;background:transparent;border:1px solid #9099a6;border-radius:7px;padding:7px}
textarea{display:block;box-sizing:border-box;width:100%;margin:4px 0;resize:vertical}
button{cursor:pointer}
#apply{background:#d92d41;border-color:#d92d41;color:white;font-weight:600}
nav{display:flex;align-items:center;gap:7px;flex-wrap:wrap;margin:8px 0}
#page{position:relative;max-width:100%;user-select:none;cursor:crosshair;overflow:hidden}
#bg{display:block;width:100%;pointer-events:none}
#ink{position:absolute;outline:1px dashed #0879db;outline-offset:2px;cursor:grab;touch-action:none}
#ink:focus{outline:2px solid #0879db}
#ink:active{cursor:grabbing}
#ink img{display:block;width:100%;height:100%;pointer-events:none}
#error{color:#dc4444}
</style>
<label for="content">Nội dung mới</label>
<textarea id="content" rows="2" placeholder="Để trống để xoá chữ"></textarea>
<nav><button id="apply">Áp dụng</button><button id="reset">Về vị trí gốc</button><output id="status"></output></nav>
<div id="error" role="alert"></div>
<div id="page"><img id="bg" alt="" draggable="false">
<div id="ink" tabindex="0" role="button" aria-label="Kéo chữ hoặc dùng phím mũi tên"><img alt=""></div></div>
<script>
const el=id=>document.getElementById(id);
const page=el('page'), ink=el('ink'), input=el('content');
let model, dx=0, dy=0, drag, timer, sequence=0;
function send(type, data){
  parent.postMessage({isStreamlitMessage:true,type:'streamlit:'+type,...data},'*');
}
function report(action, extra={}){
  clearTimeout(timer);
  send('setComponentValue',{dataType:'json',value:{
    action,text:input.value,dx,dy,seq:++sequence,...extra
  }});
}
function place(x,y){
  const m=model;
  if(!m.ink) return;
  dx=Math.max(-m.x,Math.min(m.width-m.w-m.x,x));
  dy=Math.max(-m.y,Math.min(m.height-m.h-m.y,y));
  Object.assign(ink.style,{left:100*(m.x+dx)/m.width+'%',top:100*(m.y+dy)/m.height+'%',
    width:100*m.w/m.width+'%',height:100*m.h/m.height+'%'});
  el('status').textContent='ΔX '+dx.toFixed(2)+' pt · ΔY '+dy.toFixed(2)+' pt';
}
window.addEventListener('message',e=>{
  if(e.source!==parent || e.data?.type!=='streamlit:render')return;
  const a=e.data.args;
  document.body.style.setProperty('--text',e.data.theme?.textColor||'#333');
  if(!model){
    input.value=a.text;
    dx=a.dx;dy=a.dy;sequence=a.seq;
  }else if(a.text!==input.value || a.seq<sequence)return;
  model=a.layers;
  el('error').textContent=a.error;
  page.style.width=a.display+'px';
  if(el('bg').src!==model.background)el('bg').src=model.background;
  ink.hidden=!model.ink;
  el('reset').disabled=!model.ink;
  el('status').textContent='';
  if(model.ink){
    ink.firstElementChild.src=model.ink;
    place(dx,dy);
  }
});
input.oninput=()=>{
  clearTimeout(timer);
  el('status').textContent='Đang cập nhật…';
  timer=setTimeout(()=>report('preview'),180);
};
ink.onpointerdown=e=>{
  if(e.button!==0||drag)return;
  e.preventDefault();
  ink.focus({preventScroll:true});
  ink.setPointerCapture(e.pointerId);
  drag={id:e.pointerId,x:e.clientX,y:e.clientY,dx,dy};
};
ink.onpointermove=e=>{
  if(drag?.id!==e.pointerId)return;
  const r=page.getBoundingClientRect();
  place(drag.dx+(e.clientX-drag.x)*model.width/r.width,
        drag.dy+(e.clientY-drag.y)*model.height/r.height);
};
ink.onlostpointercapture=()=>{drag=null};
ink.onkeydown=e=>{
  const dir={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]}[e.key];
  if(!dir||drag)return;
  e.preventDefault();
  const step=e.shiftKey?5:e.altKey?0.1:1;
  place(dx+step*dir[0],dy+step*dir[1]);
};
el('reset').onclick=()=>{place(0,0);ink.focus({preventScroll:true})};
el('apply').onclick=()=>report('apply');
page.onclick=e=>{
  if(e.target!==page)return;
  const r=page.getBoundingClientRect();
  report('select',{x:(e.clientX-r.left)/r.width,y:(e.clientY-r.top)/r.height});
};
new ResizeObserver(()=>send('setFrameHeight',{height:document.body.offsetHeight+4})).observe(document.body);
send('componentReady',{apiVersion:1});
</script></html>"""


def text_placer_component():
    import tempfile

    folder = os.path.join(tempfile.gettempdir(), "pdf_tools_text_placer_v1")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, "index.html")
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            current_html = f.read()
    else:
        current_html = None
    if current_html != TEXT_PLACER_HTML:
        with open(path, "w", encoding="utf-8") as f:
            f.write(TEXT_PLACER_HTML)
    return st_components.declare_component("text_placer", path=folder)


TEXT_PLACER = text_placer_component()


def _resume_text(ed, last):
    ed["selection"] = ed.get("selection", 0) + 1
    ed["target"] = dict(last["target"], resume=True)
    st.rerun()


def _select_text(ed, b, page_no, rx, ry):
    with st.spinner("Đang tìm chữ..."):
        ed["target"] = find_target(b, page_no, rx, ry, OCR_READY, ed.setdefault("digit_samples", []), DIGITS)
    ed["selection"] = ed.get("selection", 0) + 1
    if not ed["target"]:
        st.session_state["ed_msg"] = "⚠️ Không thấy chữ ở chỗ vừa bấm. Hãy bấm đúng vào giữa dòng chữ."
    st.rerun()


def _text_placement(b, target, key, zoom, disp_w, options, draft):
    ed = ed_state()
    widget = "place_" + key
    event = st.session_state.get(widget) or {}
    text = event.get("text", draft.get("text", target["text"]))
    if event.get("action") == "select":
        _, raw = displayed_to_pdf(b, target["page"], event["x"], event["y"], 1, 1)
        _select_text(ed, ed["bytes"], target["page"], *raw)
    error = ""
    try:
        layers = apply_text_edit(b, target, text, preview_zoom=zoom, **options)
    except PdfUserError as exc:
        error = str(exc)
        layers = apply_text_edit(b, target, "", preview_zoom=zoom, **options)
    dx, dy = event.get("dx", draft.get("dx", 0)), event.get("dy", draft.get("dy", 0))
    # Streamlit gửi lại giá trị widget khi đổi kiểu chữ. Mỗi lần bấm chỉ áp dụng một lần.
    token = (widget, event.get("seq"))
    if not target["text"] and not text.strip():
        error = "Chưa đọc được nội dung ô này. Nhập chữ mới hoặc chọn Xoá chữ."
    requested = event.get("action") == "apply" and ed.get("handled_apply") != token
    if requested:
        ed["handled_apply"] = token
    if requested and not error:
        if layers["ink"]:
            dx = max(-layers["x"], min(dx, layers["width"] - layers["x"] - layers["w"]))
            dy = max(-layers["y"], min(dy, layers["height"] - layers["y"] - layers["h"]))
        else:
            dx = dy = 0
        new_b, msg = apply_text_edit(b, target, text, offset=(dx, dy), **options)
        ed_commit(new_b, ("⚠️ " if "Lưu ý:" in msg else "✅ ") + msg)
        if layers["ink"]:
            # Dựng lại từ bản trước lần sửa đầu tiên để không xóa nhầm nội dung ở đích.
            ed["last_text"] = dict(ver=ed["ver"], source=b, target=target, options=options,
                                   text=text, dx=dx, dy=dy,
                                   box=(layers["x"] + dx, layers["y"] + dy,
                                        layers["w"], layers["h"]))
        st.rerun()
    TEXT_PLACER(key=widget, layers=layers, display=disp_w or 640, text=text,
                dx=dx, dy=dy, seq=event.get("seq", 0), error=error)


def ui_edit_text(b, page_no, zoom, doc_hash, disp_w=None):
    ed = ed_state()
    st.caption("Bấm vào dòng cần sửa, nhập nội dung và kéo chữ trong khung xanh. Nhấn Áp dụng để lưu.")
    col_ratio = [4, 2] if (disp_w or 0) >= 850 else [3, 2]
    left, right = st.columns(col_ratio)
    target = ed["target"] if ed["target"] and ed["target"]["page"] == page_no else None
    last = ed.get("last_text")
    if last and last["ver"] != ed["ver"]:
        ed.pop("last_text")
        last = None
    if last and last["target"]["page"] != page_no:
        last = None
    if not target:
        if last and right.button("Di chuyển chữ vừa sửa", key=f"move_{ed['ver']}"):
            _resume_text(ed, last)
        with left:
            img = cached_render(doc_hash, page_no, zoom, b)
            pt = clicked_point(img, f"txt_{page_no}_{ed['ver']}_{disp_w or 'auto'}", b, page_no, width=disp_w)
            if pt:
                if last:
                    x, y, w, h = last["box"]
                    px, py = pt[0]
                    if x-1 <= px <= x+w+1 and y-1 <= py <= y+h+1:
                        _resume_text(ed, last)
                _select_text(ed, b, page_no, *pt[1])
        right.info("👈 Bấm vào một dòng chữ trên trang để sửa.")
        return
    draft = last if last and target.get("resume") else {}
    source = draft.get("source", b)
    defaults = draft.get("options", {})
    with right:
        style = ("đậm " if target["bold"] else "") + ("nghiêng " if target["italic"] else "")
        if target["mode"] == "vector":
            st.markdown(f"**Đang sửa:** font `{target['font'].split('+')[-1]}`, cỡ **{target['size']}**, {style or 'thường'}")
        else:
            st.markdown(f"**Đang sửa (trang scan):** cỡ ước lượng **{target['size']}** — chữ mới tự hòa trộn nền giấy, độ mờ và nhiễu scan")
        key = f"{ed['ver']}_{page_no}_{ed.get('selection', 0)}"
        st.caption("Bấm vào chữ trong khung xanh rồi dùng ← ↑ → ↓ để dịch 1 pt. Giữ Shift để dịch 5 pt hoặc Alt/Option để dịch 0,1 pt. Enter để xuống dòng khi nhập.")
        if target.get("faded"):
            st.caption("Bản scan có nét mờ. Hãy đối chiếu với ảnh gốc trước khi áp dụng hoặc lưu mẫu.")
            with _doc(source) as original:
                page = original[page_no - 1]
                page.set_rotation(target["rot"])
                area = (pymupdf.Rect(target["bbox"]) * page.rotation_matrix + (-4, -3, 4, 3)) & page.rect
                scale = min(5, 1400 / max(area.width, area.height, 1))
                pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), clip=area)
                st.image(pix.tobytes("png"), width=max(80, min(pix.width, 450)))
        if target.get("letters"):
            with st.expander("Dạy ứng dụng đọc dấu tiếng Việt"):
                st.caption("Nhập đúng chữ trên bản scan. Nút này chỉ lưu mẫu nét chữ, không sửa PDF.")
                original = st.text_input("Chữ trên bản gốc", value=target["text"], key=f"learn_{key}")
                if st.button("Lưu mẫu chữ", key=f"teach_{key}"):
                    try:
                        if DIGITS.letters.confirm(target["text"], original, target["letters"]):
                            st.session_state.pop("page_cache", None)
                            st.session_state["ed_msg"] = "✅ Đã lưu mẫu chữ tiếng Việt cho các lần nhận dạng sau."
                            st.rerun()
                        else:
                            st.warning("Không lưu được mẫu chữ. Kiểm tra quyền ghi kho OCR.")
                    except ValueError as exc:
                        st.warning(str(exc))
        with st.expander("Tùy chỉnh kiểu chữ (thường không cần)"):
            size = st.number_input("Cỡ chữ", 4.0, 72.0, min(72.0, max(4.0, float(defaults.get("size", target["size"])))), 0.25, key=f"sz_{key}")
            fam_opt = st.selectbox("Kiểu chữ", ["Giữ như cũ", "Có chân (Times New Roman)", "Không chân (Arial)"], index=[None, "serif", "sans"].index(defaults.get("family")), key=f"fam_{key}")
            c1, c2 = st.columns(2)
            bold = c1.checkbox("Đậm", value=defaults.get("bold", target["bold"]), key=f"b_{key}")
            italic = c2.checkbox("Nghiêng", value=defaults.get("italic", target["italic"]), key=f"i_{key}")
            align = st.selectbox("Căn lề", ["Tự động", "Trái", "Giữa", "Phải"], index=["auto", "left", "center", "right"].index(defaults.get("align", "auto")), key=f"al_{key}")
            scan_blur, scan_jpeg = None, 88
            if target["mode"] == "scan":
                auto_blur = st.checkbox("Tự đo độ mờ theo bản scan", value=defaults.get("scan_blur") is None, key=f"ab_{key}")
                if not auto_blur:
                    scan_blur = st.slider("Độ mờ chữ (px)", 0.0, 1.5, 0.3 if defaults.get("scan_blur") is None else defaults["scan_blur"], 0.05, key=f"sb_{key}")
                scan_jpeg = st.slider("Chất lượng nén JPEG (thấp hơn = giống scan mờ hơn)", 50, 98, defaults.get("scan_jpeg", 88), 1, key=f"sj_{key}")
        fam = {"Giữ như cũ": None, "Có chân (Times New Roman)": "serif", "Không chân (Arial)": "sans"}[fam_opt]
        al = {"Tự động": "auto", "Trái": "left", "Giữa": "center", "Phải": "right"}[align]
        c2, c3 = st.columns(2)
        if c2.button("🗑️ Xoá chữ", width="stretch", key=f"del_{key}"):
            new_b, msg = apply_text_edit(source, target, "", scan_blur=scan_blur, scan_jpeg=scan_jpeg)
            ed_commit(new_b, "🗑️ " + msg)
            st.rerun()
        if c3.button("Bỏ chọn", width="stretch", key=f"cancel_{key}"):
            ed["target"] = None
            st.rerun()
    with left:
        options = dict(size=size, family=fam, bold=bold, italic=italic,
                       align=al, scan_blur=scan_blur, scan_jpeg=scan_jpeg)
        _text_placement(source, target, key, zoom, disp_w, options, draft)


# ---------------------------------------------------------------------------
# Khung kéo-thả sắp xếp trang (component tự viết, không cần cài thêm)
# ---------------------------------------------------------------------------
SORTER_HTML = r"""<!DOCTYPE html><html><head><meta charset="utf-8"><style>
body{margin:0;font-family:"Source Sans Pro",-apple-system,sans-serif;color:#31333f}
.bar{display:flex;gap:8px;align-items:center;margin:0 0 10px 0;flex-wrap:wrap}
button{border:1px solid #d0d3da;background:#fff;border-radius:8px;padding:6px 14px;cursor:pointer;font-size:14px}
button.primary{background:#ff4b4b;border-color:#ff4b4b;color:#fff}
button:disabled{opacity:.45;cursor:default}
.info{font-size:13px;color:#6b6f7b}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(130px,1fr));gap:12px}
.card{position:relative;border:2px solid #e3e5ea;border-radius:10px;padding:6px;background:#fafbfc;cursor:grab;
  user-select:none;transition:border-color .1s,transform .1s}
.card.dragging{opacity:.35}
.card.over-left{box-shadow:-5px 0 0 0 #ff4b4b}
.card.over-right{box-shadow:5px 0 0 0 #ff4b4b}
.card.deleted{opacity:.35;border-style:dashed}
.thumbwrap{height:150px;display:flex;align-items:center;justify-content:center;overflow:hidden}
.thumbwrap img{max-width:100%;max-height:150px;box-shadow:0 1px 3px rgba(0,0,0,.25);transition:transform .15s;pointer-events:none}
.label{display:flex;justify-content:space-between;align-items:center;margin-top:6px;font-size:13px}
.pos{background:#31333f;color:#fff;border-radius:10px;padding:1px 8px;font-weight:600}
.orig{color:#6b6f7b}
.tools{position:absolute;top:8px;right:8px;display:flex;gap:4px}
.tools span{background:rgba(255,255,255,.92);border:1px solid #d0d3da;border-radius:6px;width:24px;height:24px;
  display:flex;align-items:center;justify-content:center;cursor:pointer;font-size:14px}
.tools span:hover{background:#ffecec}
</style></head><body>
<div class="bar"><button id="save" class="primary" disabled>✅ Lưu thay đổi</button><button id="reset" disabled>Đặt lại</button>
<span class="info" id="info">Kéo thả trang để đổi vị trí · ↻ xoay · ✕ xoá</span></div>
<div class="grid" id="grid"></div>
<script>
function send(type,data){window.parent.postMessage(Object.assign({isStreamlitMessage:true,type:type},data||{}),"*")}
let items=[],version=null,dragIdx=null;
function changed(){return items.some((it,i)=>it.page!==i+1||it.rot||it.del)}
function height(){send("streamlit:setFrameHeight",{height:document.body.scrollHeight+10})}
function render(){
  const g=document.getElementById("grid");g.innerHTML="";
  let pos=0;
  items.forEach((it,i)=>{
    if(!it.del)pos++;
    const c=document.createElement("div");c.className="card"+(it.del?" deleted":"");c.draggable=true;c.dataset.i=i;
    c.innerHTML='<div class="thumbwrap"><img src="'+it.src+'" style="transform:rotate('+it.rot+'deg)"></div>'+
      '<div class="label"><span class="pos">'+(it.del?"xoá":pos)+'</span><span class="orig">trang gốc '+it.page+'</span></div>'+
      '<div class="tools"><span title="Xoay phải 90°" data-a="rot">↻</span><span title="Xoá / bỏ xoá" data-a="del">✕</span></div>';
    c.addEventListener("dragstart",e=>{dragIdx=i;c.classList.add("dragging");e.dataTransfer.effectAllowed="move"});
    c.addEventListener("dragend",()=>{dragIdx=null;document.querySelectorAll(".card").forEach(x=>x.classList.remove("dragging","over-left","over-right"))});
    c.addEventListener("dragover",e=>{e.preventDefault();const r=c.getBoundingClientRect();const left=e.clientX<r.left+r.width/2;
      c.classList.toggle("over-left",left);c.classList.toggle("over-right",!left)});
    c.addEventListener("dragleave",()=>c.classList.remove("over-left","over-right"));
    c.addEventListener("drop",e=>{e.preventDefault();if(dragIdx===null)return;const r=c.getBoundingClientRect();
      let to=i+(e.clientX<r.left+r.width/2?0:1);const moved=items.splice(dragIdx,1)[0];if(dragIdx<to)to--;items.splice(to,0,moved);render()});
    c.querySelectorAll(".tools span").forEach(b=>b.addEventListener("click",ev=>{ev.stopPropagation();
      if(b.dataset.a==="rot")it.rot=(it.rot+90)%360;else it.del=!it.del;render()}));
    g.appendChild(c);
  });
  const ch=changed();document.getElementById("save").disabled=!ch;document.getElementById("reset").disabled=!ch;
  const nd=items.filter(x=>x.del).length;
  document.getElementById("info").textContent=ch?("Có thay đổi chưa lưu"+(nd?" · sẽ xoá "+nd+" trang":"")):"Kéo thả trang để đổi vị trí · ↻ xoay · ✕ xoá";
  setTimeout(height,50);
}
let initial=[];
window.addEventListener("message",e=>{const d=e.data;if(!d||d.type!=="streamlit:render")return;const a=d.args;
  if(a.version!==version){version=a.version;initial=a.pages.map(p=>({page:p.page,src:p.src,rot:0,del:false}));
    items=initial.map(x=>Object.assign({},x));render()}});
document.getElementById("save").onclick=()=>{
  const keep=items.filter(x=>!x.del);
  if(!keep.length){alert("Không thể xoá hết tất cả các trang.");return}
  const rot={};items.forEach(x=>{if(x.rot)rot[x.page]=x.rot});
  send("streamlit:setComponentValue",{value:{order:keep.map(x=>x.page),rotate:rot,nonce:Date.now()},dataType:"json"});
};
document.getElementById("reset").onclick=()=>{items=initial.map(x=>Object.assign({},x));render()};
send("streamlit:componentReady",{apiVersion:1});
window.addEventListener("resize",height);
</script></body></html>"""


def page_sorter_component():
    import tempfile

    import streamlit.components.v1 as components

    folder = os.path.join(tempfile.gettempdir(), "pdf_tools_page_sorter_v1")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, "index.html")
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            current_html = f.read()
    else:
        current_html = None
    if current_html != SORTER_HTML:
        with open(path, "w", encoding="utf-8") as f:
            f.write(SORTER_HTML)
    return components.declare_component("page_sorter", path=folder)


PAGE_SORTER = page_sorter_component()


@st.cache_data(show_spinner=False, max_entries=3, ttl=1800)
def thumbnails_dataurl(doc_hash, _b):
    import base64

    doc = _doc(_b)
    out = []
    for i, page in enumerate(doc):
        zoom = 170 / max(page.rect.width, page.rect.height)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom * 1.5, zoom * 1.5), alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=80)
        out.append({"page": i + 1, "src": "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()})
    doc.close()
    return out


def apply_sorter_result(b, value):
    """Xoay (theo số trang gốc) rồi sắp xếp/bỏ trang theo thứ tự mới."""
    doc = _doc(b)
    for page, angle in (value.get("rotate") or {}).items():
        p = doc[int(page) - 1]
        p.set_rotation((p.rotation + int(angle)) % 360)
    order = [int(p) for p in value["order"]]
    doc.select([p - 1 for p in order])
    return _bytes(doc)


def pages_from_input(text, n):
    """Đọc ô nhập trang (trống = tất cả). Báo lỗi dễ hiểu và trả về [] nếu nhập sai."""
    if not text.strip():
        return list(range(1, n + 1))
    try:
        pages = sorted(set(parse_order(text, n)))
    except PdfUserError as e:
        st.error(str(e))
        return []
    if not pages:
        st.error("Chưa có số trang nào. Hãy nhập số trang như 1, 3-5.")
    return pages


def ui_pages(b, n, doc_hash):
    st.caption("Nhập số trang cần thao tác, ví dụ `1, 3-5`. Để trống = tất cả trang.")
    c1, c2 = st.columns([2, 3])
    with c1:
        if st.session_state.pop("pg_sel_clear", False):  # vừa xoá trang: số trang cũ không còn đúng
            st.session_state["pg_sel"] = ""
        sel_text = st.text_input("Trang", "", key="pg_sel")
        sel = pages_from_input(sel_text, n)
        r1, r2, r3 = st.columns(3)
        if r1.button("↻ Phải 90°", width="stretch", disabled=not sel):
            ed_commit(rotate_pages(b, sel, 90), f"Đã xoay {len(sel)} trang")
            st.rerun()
        if r2.button("↺ Trái 90°", width="stretch", disabled=not sel):
            ed_commit(rotate_pages(b, sel, -90), f"Đã xoay {len(sel)} trang")
            st.rerun()
        if r3.button("⟳ 180°", width="stretch", disabled=not sel):
            ed_commit(rotate_pages(b, sel, 180), f"Đã xoay {len(sel)} trang")
            st.rerun()
        if st.button("🗑️ Xoá các trang đã chọn", width="stretch", disabled=not sel or not sel_text.strip()):
            try:
                ed_commit(delete_pages(b, sel), f"Đã xoá trang {sel_text}")
                st.session_state["pg_sel_clear"] = True
                st.rerun()
            except ValueError as e:
                st.error(str(e))
        ed = ed_state()  # hàm tải chỉ giữ ed, không giữ riêng một bản của file
        if sel and sel_text.strip():
            st.download_button("📤 Tách các trang đã chọn ra file mới", lazy_download(lambda: extract_pages(ed["bytes"], sel)),
                               file_name=f"trang_{sel_text.replace(' ', '')}.pdf", mime="application/pdf",
                               width="stretch")
        st.divider()
        order_text = st.text_input("Sắp xếp lại thứ tự (VD: 3,1,2,4-6)", "", key="pg_order")
        if st.button("Sắp xếp", width="stretch", disabled=not order_text.strip()):
            try:
                order = parse_order(order_text, n)
                missing = sorted(set(range(1, n + 1)) - set(order))
                ed_commit(reorder_pages(b, order), "Đã sắp xếp lại trang" + (f" (bỏ trang {missing})" if missing else ""))
                st.rerun()
            except ValueError as e:
                st.error(str(e))
    with c2:
        st.markdown("**🖱️ Sắp xếp bằng chuột**")
        ed = ed_state()
        value = PAGE_SORTER(pages=thumbnails_dataurl(doc_hash, b), version=f"{doc_hash}_{ed['ver']}",
                            key=f"sorter_{ed['ver']}", default=None)
        if value and value.get("nonce") != ed.get("sorter_nonce"):
            ed["sorter_nonce"] = value.get("nonce")
            order = [int(p) for p in value["order"]]
            removed = n - len(order)
            msg = "Đã lưu thứ tự trang mới"
            if value.get("rotate"):
                msg += f", xoay {len(value['rotate'])} trang"
            if removed:
                msg += f", xoá {removed} trang"
            ed_commit(apply_sorter_result(b, value), msg)
            st.rerun()
STAMP_PLACER_HTML = r"""<!DOCTYPE html><html><head><meta charset="utf-8"><style>
body{margin:0;font-family:"Source Sans Pro",-apple-system,sans-serif;color:#31333f}
.bar{display:flex;gap:8px;align-items:center;margin:0 0 8px 0;flex-wrap:wrap}
button{border:1px solid #d0d3da;background:#fff;border-radius:8px;padding:6px 14px;cursor:pointer;font-size:14px}
button.primary{background:#ff4b4b;border-color:#ff4b4b;color:#fff;font-weight:600}
.info{font-size:13px;color:#6b6f7b}
.viewport{width:100%;overflow:auto;padding-bottom:6px}
.stage{position:relative;display:inline-block;border:1px solid #d0d3da;border-radius:6px;overflow:hidden;
  box-shadow:0 1px 4px rgba(0,0,0,.12);user-select:none;touch-action:none}
.stage img.bg{display:block;height:auto;pointer-events:none}
.box{position:absolute;cursor:move;outline:1.5px dashed #ff4b4b;box-sizing:border-box}
.box img{display:block;width:100%;height:100%;pointer-events:none}
.handle{position:absolute;right:-7px;bottom:-7px;width:14px;height:14px;background:#ff4b4b;
  border:2px solid #fff;border-radius:50%;cursor:nwse-resize}
</style></head><body>
<div class="bar">
  <button id="apply" class="primary">✅ Đặt vào PDF tại vị trí này</button>
  <button id="center">↺ Về giữa trang</button>
  <span class="info">Kéo hình để di chuyển · kéo chấm đỏ ở góc để đổi cỡ</span>
</div>
<div class="viewport"><div class="stage" id="stage">
  <img class="bg" id="bg">
  <div class="box" id="box">
    <img id="stamp">
    <div class="handle" id="handle"></div>
  </div>
</div></div>
<script>
function send(type,data){window.parent.postMessage(Object.assign({isStreamlitMessage:true,type:type},data||{}),"*")}
let pageW=595,pageH=842,ratio=0.5,cx=0.72,cy=0.80,wf=0.18,lastKey=null,lastStampWf=null;
const stage=document.getElementById("stage"),bg=document.getElementById("bg"),
      box=document.getElementById("box"),stampImg=document.getElementById("stamp"),
      handle=document.getElementById("handle");

function fitHeight(){send("streamlit:setFrameHeight",{height:document.body.scrollHeight+12})}
function drawBox(){
  const sw=bg.clientWidth,sh=bg.clientHeight;
  if(!sw||!sh)return;
  const bw=Math.max(20,wf*sw),bh=bw*ratio;
  box.style.width=bw+"px";
  box.style.height=bh+"px";
  box.style.left=(cx*sw-bw/2)+"px";
  box.style.top=(cy*sh-bh/2)+"px";
}

let mode=null,startX=0,startY=0,origCx=0,origCy=0,origWf=0,activeEl=null,activePtr=null;
box.addEventListener("pointerdown",e=>{
  if(e.target===handle)return;
  e.preventDefault();
  mode="drag";activeEl=box;activePtr=e.pointerId;
  startX=e.clientX;startY=e.clientY;origCx=cx;origCy=cy;
  try{box.setPointerCapture(e.pointerId);}catch(_){}
});
handle.addEventListener("pointerdown",e=>{
  e.preventDefault();
  e.stopPropagation();
  mode="resize";activeEl=handle;activePtr=e.pointerId;
  startX=e.clientX;startY=e.clientY;origWf=wf;
  try{handle.setPointerCapture(e.pointerId);}catch(_){}
});
window.addEventListener("pointermove",e=>{
  if(!mode)return;
  const sw=bg.clientWidth,sh=bg.clientHeight;
  if(!sw||!sh)return;
  if(mode==="drag"){
    cx=Math.max(0.02,Math.min(0.98,origCx+(e.clientX-startX)/sw));
    cy=Math.max(0.02,Math.min(0.98,origCy+(e.clientY-startY)/sh));
  }else if(mode==="resize"){
    wf=Math.max(0.04,Math.min(0.90,origWf+(e.clientX-startX)/sw));
  }
  drawBox();
});
function endPointer(){
  if(activeEl&&activePtr!==null){
    try{activeEl.releasePointerCapture(activePtr);}catch(_){}
  }
  mode=null;activeEl=null;activePtr=null;
}
window.addEventListener("pointerup",endPointer);
window.addEventListener("pointercancel",endPointer);
window.addEventListener("resize",()=>{drawBox();fitHeight()});

document.getElementById("center").onclick=()=>{cx=0.5;cy=0.5;drawBox()};
document.getElementById("apply").onclick=()=>{
  send("streamlit:setComponentValue",{value:{cx:cx*pageW,cy:cy*pageH,w:wf*pageW,nonce:Date.now()},dataType:"json"});
};

window.addEventListener("message",e=>{
  const d=e.data;if(!d||d.type!=="streamlit:render")return;
  const a=d.args;
  pageW=a.page_w;pageH=a.page_h;ratio=a.ratio;
  if(a.disp_w){bg.style.width=a.disp_w+"px";bg.style.maxWidth="none";bg.style.height="auto";}
  if(stampImg.src!==a.stamp_src)stampImg.src=a.stamp_src;
  const syncLayout=()=>{requestAnimationFrame(()=>{drawBox();fitHeight();});};
  if(a.reset_key!==lastKey){
    lastKey=a.reset_key;
    cx=0.72;cy=0.80;
    wf=(typeof a.stamp_wf==="number")?a.stamp_wf:0.18;
    lastStampWf=wf;
    bg.onload=syncLayout;
    bg.src=a.bg_src;
    if(bg.complete&&bg.naturalWidth>0)syncLayout();
  }else{
    if(typeof a.stamp_wf==="number"&&a.stamp_wf!==lastStampWf){
      lastStampWf=a.stamp_wf;
      wf=a.stamp_wf;
    }
    syncLayout();
  }
});
send("streamlit:componentReady",{apiVersion:1});
</script></body></html>"""


def stamp_placer_component():
    import tempfile
    import streamlit.components.v1 as components

    folder = os.path.join(tempfile.gettempdir(), "pdf_tools_stamp_placer_v5")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, "index.html")
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            current_html = f.read()
    else:
        current_html = None
    if current_html != STAMP_PLACER_HTML:
        with open(path, "w", encoding="utf-8") as f:
            f.write(STAMP_PLACER_HTML)
    return components.declare_component("stamp_placer", path=folder)


STAMP_PLACER = stamp_placer_component()

def ui_stamp(b, page_no, zoom, doc_hash, n, disp_w=None):
    ed = ed_state()
    left, right = st.columns([3, 2])
    with right:
        up = st.file_uploader("Ảnh chữ ký / con dấu (PNG, JPG)", type=["png", "jpg", "jpeg"], key="stamp_up")
        if not up:
            st.info("Tải ảnh chữ ký hoặc con dấu lên (chụp/scan trên giấy trắng là được).")
            return

        remove_bg = st.checkbox("Tách nền tự nhiên (giữ nét mềm)", value=True, key="stamp_rm_bg")
        if remove_bg:
            threshold = st.slider(
                "Ngưỡng tách nền", 120, 250, 215, key="stamp_thresh",
                help="Giảm xuống nếu nền giấy còn xám; tăng lên nếu nét bút mảnh bị mất."
            )
            darken = st.slider(
                "Độ đậm nét", 0.5, 2.5, 1.25, 0.05, key="stamp_darken",
                help="Kéo lớn hơn 1.0 để nét bút đậm và rõ hơn."
            )
            color_label = st.radio(
                "Màu mực", ["Gốc", "Xanh bút bi", "Đen"], horizontal=True, key="stamp_color"
            )
            mode_map = {"Gốc": "original", "Xanh bút bi": "blue", "Đen": "black"}
            png = remove_signature_bg(
                up.getvalue(),
                threshold=threshold,
                softness=45,
                darken=darken,
                mode=mode_map[color_label],
            )
            sig_img = Image.open(io.BytesIO(png))
            ratio = sig_img.height / max(sig_img.width, 1)
            st.image(make_checker_preview(png), caption="Xem trước sau tách nền", width=220)
        else:
            png, ratio = prepare_stamp(up.getvalue(), remove_white=False)
            st.image(png, caption="Ảnh gốc", width=180)

        stamp_pct = st.slider(
            "Cỡ chữ ký / con dấu (% chiều rộng trang)",
            min_value=5,
            max_value=80,
            value=18,
            step=1,
            key="stamp_size_pct",
            help="Kéo để chỉnh nhanh to/nhỏ con dấu hoặc chữ ký (vẫn có thể kéo chấm đỏ ở góc trực tiếp trên trang).",
        )
        where = st.radio("Đặt vào", ["Trang đang xem", "Nhiều trang"], horizontal=True, key="stamp_where")
        pages = [page_no]
        if where == "Nhiều trang":
            txt = st.text_input("Các trang (VD: 1-3, 5)", "", key="stamp_pages")
            pages = pages_from_input(txt, n)
            if not pages:
                return
        st.info("👈 Kéo chữ ký/con dấu trên trang bên trái, kéo chấm đỏ ở góc để đổi cỡ, rồi bấm **✅ Đặt vào PDF tại vị trí này**.")

    with left:
        import base64

        doc_tmp = _doc(b)
        pg_tmp = doc_tmp[page_no - 1]
        pw, ph = float(pg_tmp.rect.width), float(pg_tmp.rect.height)
        doc_tmp.close()

        bg_img = cached_render(doc_hash, page_no, zoom, b)
        bg_buf = io.BytesIO()
        bg_img.save(bg_buf, format="JPEG", quality=85)
        bg_url = "data:image/jpeg;base64," + base64.b64encode(bg_buf.getvalue()).decode()
        stamp_url = "data:image/png;base64," + base64.b64encode(png).decode()

        res = STAMP_PLACER(
            bg_src=bg_url,
            stamp_src=stamp_url,
            page_w=pw,
            page_h=ph,
            ratio=ratio,
            disp_w=disp_w,
            stamp_wf=stamp_pct / 100.0,
            reset_key=f"{doc_hash}_{page_no}_{ed['ver']}",
            key=f"placer_{doc_hash}_{page_no}_{ed['ver']}",
            default=None,
        )
        if res and res.get("nonce") != ed.get("placer_nonce"):
            ed["placer_nonce"] = res["nonce"]
            ed_commit(
                insert_stamp(b, pages, float(res["cx"]), float(res["cy"]), float(res["w"]), png, ratio),
                f"Đã chèn vào {len(pages)} trang",
            )
            st.rerun()
def ui_edit():
    if not PYMUPDF or not CLICK_OK:
        st.error("Cần cài thêm thư viện. Mở Terminal và chạy:")
        st.code("python3 -m pip install pymupdf streamlit-image-coordinates")
        return
    ed = ed_state()
    counts = DIGITS.counts()
    letters = DIGITS.letters.counts()
    if DIGITS.error or DIGITS.letters.error:
        st.warning("Không truy cập được kho mẫu OCR. Ứng dụng vẫn nhận dạng trong phiên này. "
                   "Hãy kiểm tra quyền đọc ghi thư mục dữ liệu OCR trên máy chạy ứng dụng.")
    else:
        st.caption(f"Kho OCR trên máy • {sum(counts.values())} mẫu số ({len(counts)}/10 chữ số) "
                   f"và {sum(letters.values())} mẫu chữ tiếng Việt ({len(letters)} ký tự). "
                   "Dùng lại giữa các file scan khi sửa bảng và chuyển bảng sang Excel.")
    up = st.file_uploader("Tải lên file PDF cần sửa", type=["pdf"], key="edit_up", **UPLOAD_LIMIT)
    if up is not None:
        src = hashlib.md5(up.getvalue()).hexdigest()
        # Chỉ nạp khi người dùng vừa chọn file mới; file cũ còn nằm trong ô tải lên không được đè lên file ghép
        is_new_upload = ed.get("upload_id") != up.file_id
        ed["upload_id"] = up.file_id
        if is_new_upload and ed["src"] != src:
            ed.update(bytes=up.getvalue(), name=up.name, src=src, history=[], target=None, stamp_pos=None, digit_samples=[], ver=ed["ver"] + 1)
    if not ed["bytes"]:
        st.info("Tải file PDF lên để sửa chữ, xoay/xoá/sắp xếp trang, chèn chữ ký và con dấu.")
        return
    b = ed["bytes"]
    try:
        n = page_count(b)
    except PdfUserError as e:
        st.error(str(e))
        return
    except Exception:
        st.error("Không mở được file PDF này (có thể bị hỏng).")
        return
    doc_hash = hashlib.md5(b).hexdigest()

    st.caption(f"Đang sửa: **{ed['name']}** ({n} trang)")
    if st.session_state.get("ed_page", 1) > n:  # file mới hoặc file vừa xoá trang có ít trang hơn
        st.session_state["ed_page"] = n
    c1, c2, c3, c4 = st.columns([2, 2, 2, 3])
    page_no = c1.number_input(f"Trang (1–{n})", 1, n, min(st.session_state.get("ed_page", 1), n), key="ed_page")
    scale_pct = c2.slider("Cỡ hiển thị (%)", 50, 200, 100, 10, key="ed_zoom_pct")
    disp_w = int(round(640 * scale_pct / 100))
    # Gom mức render để tiết kiệm RAM cache trên Cloud mà vẫn rõ nét khi phóng to
    zoom = 1.0 if scale_pct <= 80 else (1.4 if scale_pct <= 130 else 2.0)
    if c3.button("↩️ Hoàn tác", disabled=not ed["history"], width="stretch"):
        ed["bytes"] = ed["history"].pop().read()
        ed["target"], ed["stamp_pos"] = None, None
        ed["ver"] += 1
        st.session_state["ed_msg"] = "↩️ Đã hoàn tác"
        st.rerun()
    base = ed["name"].rsplit(".", 1)[0]
    c4.download_button("⬇️ Tải PDF đã sửa", lazy_download(lambda: ed["bytes"]), file_name=f"{base}_da_sua.pdf", mime="application/pdf",
                       type="primary", width="stretch")
    msg = st.session_state.pop("ed_msg", None)
    if msg:
        (st.warning if msg.startswith("⚠️") else st.success)(msg)

    t1, t2, t3 = tabs_keep(["✏️ Sửa chữ", "📄 Trang (xoay, xoá, sắp xếp, tách)", "🖋️ Chữ ký & con dấu"], "ed_tabs")
    with t1:
        ui_edit_text(b, page_no, zoom, doc_hash, disp_w=disp_w)
    with t2:
        ui_pages(b, n, doc_hash)
    with t3:
        ui_stamp(b, page_no, zoom, doc_hash, n, disp_w=disp_w)
# ---------------------------------------------------------------------------
# Ghép file: bấm vào hình để chọn trang cần xoá
# ---------------------------------------------------------------------------
DROP_PICKER_HTML = r"""<!DOCTYPE html><html><head><meta charset="utf-8"><style>
body{margin:0;font-family:"Source Sans Pro",-apple-system,sans-serif;color:#31333f}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(130px,1fr));gap:12px;padding:3px}
.card{position:relative;border:2px solid #e3e5ea;border-radius:10px;padding:6px;background:#fafbfc;cursor:pointer;
  font:inherit;color:inherit;user-select:none}
.card:hover{border-color:#ff9c9c}
.card:focus-visible{outline:2px solid #ff4b4b;outline-offset:1px}
.card.deleted{border-color:#ff4b4b;border-style:dashed;background:#fff1f1}
.card.deleted img{opacity:.3}
.thumbwrap{height:150px;display:flex;align-items:center;justify-content:center;overflow:hidden}
.thumbwrap img{max-width:100%;max-height:150px;box-shadow:0 1px 3px rgba(0,0,0,.25);pointer-events:none}
.label{margin-top:6px;font-size:13px;text-align:center}
.card.deleted .label{color:#c62828;font-weight:600}
</style></head><body><div class="grid" id="grid"></div>
<script>
function send(type,data){window.parent.postMessage(Object.assign({isStreamlitMessage:true,type:type},data||{}),"*")}
let version=null,cards=[],del=new Set(),sent=null;
function height(){send("streamlit:setFrameHeight",{height:document.body.scrollHeight+10})}
function paint(){cards.forEach(c=>{const d=del.has(c.page);c.el.classList.toggle("deleted",d);
  c.el.setAttribute("aria-pressed",d);c.label.textContent="Trang "+c.page+(d?" · sẽ xoá":"")})}
function build(pages){
  const g=document.getElementById("grid");g.innerHTML="";cards=[];
  pages.forEach(p=>{
    const el=document.createElement("button");el.type="button";el.className="card";
    const w=document.createElement("div");w.className="thumbwrap";
    const img=document.createElement("img");img.src=p.src;img.alt="";w.appendChild(img);
    const label=document.createElement("div");label.className="label";
    el.append(w,label);
    el.addEventListener("click",()=>{del.has(p.page)?del.delete(p.page):del.add(p.page);paint();
      sent=Date.now()+Math.random();
      send("streamlit:setComponentValue",{value:{pages:[...del],nonce:sent},dataType:"json"})});
    g.appendChild(el);cards.push({page:p.page,el:el,label:label});
  });
}
window.addEventListener("message",e=>{const d=e.data;if(!d||d.type!=="streamlit:render")return;const a=d.args;
  if(a.version!==version){version=a.version;sent=null;build(a.pages)}
  // Bấm nhanh nhiều trang: bỏ qua trạng thái cũ do máy chủ gửi về trước khi nhận lần bấm cuối
  if(sent===null||a.nonce===sent){del=new Set(a.selected);paint()}
  setTimeout(height,50)});
send("streamlit:componentReady",{apiVersion:1});
window.addEventListener("resize",height);
</script></body></html>"""


def drop_picker_component():
    import tempfile

    import streamlit.components.v1 as components

    folder = os.path.join(tempfile.gettempdir(), "pdf_tools_drop_picker_v1")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, "index.html")
    current_html = None
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            current_html = f.read()
    if current_html != DROP_PICKER_HTML:
        with open(path, "w", encoding="utf-8") as f:
            f.write(DROP_PICKER_HTML)
    return components.declare_component("drop_picker", path=folder)


DROP_PICKER = drop_picker_component()
DROP_PICKER_PAGES = 40  # số trang hiện hình mỗi lượt, để file dài không bị chậm


@st.cache_data(show_spinner=False, max_entries=12, ttl=1800)
def drop_thumbnails(file_id, first, last, _b):
    import base64

    doc = _doc(_b)
    out = []
    for i in range(first - 1, last):
        page = doc[i]
        zoom = 255 / max(page.rect.width, page.rect.height)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        out.append({"page": i + 1, "src": "data:image/jpeg;base64," + base64.b64encode(pix.tobytes("jpeg", jpg_quality=80)).decode()})
    doc.close()
    return out


def pages_to_text(pages):
    """{1,3,4,5} -> '1, 3-5'"""
    runs = []
    for p in sorted(pages):
        if runs and p == runs[-1][1] + 1:
            runs[-1][1] = p
        else:
            runs.append([p, p])
    return ", ".join(str(a) if a == b else f"{a}-{b}" for a, b in runs)


def read_drop_pages(text, n):
    """Ô 'Trang cần xoá' -> (tập trang, thông báo lỗi)."""
    try:
        pages = set(parse_order(text, n))
    except PdfUserError as e:
        return set(), str(e)
    if len(pages) >= n:
        return pages, "Không thể xoá hết các trang. Nếu không cần file này, hãy bỏ nó khỏi danh sách tải lên."
    return pages, None


def ui_merge_drops(files, counts):
    """Chọn trang cần xoá của từng file trước khi ghép. Trả về ({vị trí file: tập trang}, còn lỗi hay không)."""
    texts = st.session_state.setdefault("merge_drops", {})  # giữ lựa chọn của mọi file khi chuyển qua lại
    alive = {f.file_id for f in files}
    for fid in [k for k in texts if k not in alive]:
        del texts[fid]
    many = [i for i, n in enumerate(counts) if n and n > 1]
    if many:
        st.markdown("**🗑️ Xoá bớt trang trước khi ghép** (không bắt buộc)")
        by_id = {files[i].file_id: i for i in many}
        fid = st.selectbox("File cần xoá trang", list(by_id), key="merge_drop_file",
                           format_func=lambda k: f"{by_id[k] + 1}. {files[by_id[k]].name} ({counts[by_id[k]]} trang)"
                           if k in by_id else "")
        i = by_id[fid]
        n = counts[i]
        first = 1
        if n > DROP_PICKER_PAGES:
            first = st.selectbox("Hiện hình các trang", list(range(1, n + 1, DROP_PICKER_PAGES)), key=f"merge_drop_group_{fid}",
                                 format_func=lambda a: f"{a}-{min(a + DROP_PICKER_PAGES - 1, n)}")
        last = min(first + DROP_PICKER_PAGES - 1, n)
        text_key, pick_key = f"merge_drop_text_{fid}", f"merge_drop_pick_{fid}_{first}"
        if text_key not in st.session_state:
            st.session_state[text_key] = texts.get(fid, "")
        nonces = st.session_state.setdefault("merge_drop_nonce", {})
        picked = st.session_state.get(pick_key)
        if picked and picked.get("nonce") != nonces.get(pick_key):  # vừa bấm vào hình: ghi lại vào ô số trang
            nonces[pick_key] = picked.get("nonce")
            others = {p for p in read_drop_pages(st.session_state[text_key], n)[0] if not first <= p <= last}
            st.session_state[text_key] = pages_to_text(others | {int(p) for p in picked["pages"]})
        texts[fid] = st.text_input("Trang cần xoá (bấm vào hình bên dưới, hoặc nhập số trang như 1, 3-5)", key=text_key)
        selected = read_drop_pages(texts[fid], n)[0]
        # Nhiều trang thì cho cuộn trong khung, để nút Ghép file không bị đẩy xuống quá xa
        with st.container(height=480, border=True) if last - first >= 14 else st.container():
            DROP_PICKER(pages=drop_thumbnails(fid, first, last, files[i].getvalue()), version=f"{fid}_{first}",
                        selected=sorted(p for p in selected if first <= p <= last), nonce=nonces.get(pick_key),
                        key=pick_key, default=None)

    drops, notes, failed = {}, [], False
    for i in many:
        pages, err = read_drop_pages(texts.get(files[i].file_id, ""), counts[i])
        if err:
            failed = True
            st.error(f"**{files[i].name}**: {err}")
        elif pages:
            drops[i] = pages
            notes.append(f"**{files[i].name}** bỏ trang {pages_to_text(pages)}, còn {counts[i] - len(pages)} trang")
    if notes:
        st.info("Khi ghép: " + "; ".join(notes) + ". File gốc của bạn không bị thay đổi.")
    return drops, failed


def ui_merge_split():
    if not PYMUPDF:
        st.error("Cần cài thêm thư viện. Mở Terminal và chạy:")
        st.code("python3 -m pip install pymupdf streamlit-image-coordinates")
        return
    st.subheader("🔗 Ghép nhiều file thành một")
    files = st.file_uploader("Chọn các file PDF hoặc ảnh (JPG, PNG)", type=["pdf", "png", "jpg", "jpeg"],
                             accept_multiple_files=True, key="merge_up", **UPLOAD_LIMIT)
    if files:
        rows, bad_files, counts = [], [], []
        for i, f in enumerate(files, start=1):
            counts.append(None)
            try:
                counts[-1] = page_count(file_to_pdf_bytes(f.getvalue(), f.name))
                pages = str(counts[-1])
            except PdfUserError:
                pages = "có mật khẩu"
                bad_files.append(f"**{f.name}** có mật khẩu, hãy lưu lại bản không có mật khẩu")
            except Exception:
                pages = "lỗi"
                bad_files.append(f"**{f.name}** không mở được, có thể bị hỏng")
            rows.append({"Thứ tự": i, "Tên file": f.name, "Số trang": pages})
        table = st.data_editor(pd.DataFrame(rows), hide_index=True, width="stretch",
                               disabled=["Tên file", "Số trang"], key="merge_order")
        if bad_files:
            st.error("Chưa ghép được: " + "; ".join(bad_files) + ". Hãy bỏ hoặc thay các file này rồi ghép lại.")
        drops, drop_failed = ui_merge_drops(files, counts)
        order = table.sort_values("Thứ tự").index.tolist()
        recipe = [(files[i].file_id, sorted(drops.get(i, ()))) for i in order]
        if st.button("🔗 Ghép file", type="primary", disabled=bool(bad_files) or drop_failed):
            try:
                merged = merge_pdfs([file_to_pdf_bytes(files[i].getvalue(), files[i].name) for i in order],
                                    [drops.get(i, ()) for i in order])
                st.session_state["merged"] = merged
                st.session_state["merged_recipe"] = recipe
            except Exception as e:
                st.error(f"Không ghép được: {e}")
        if st.session_state.get("merged") and (drop_failed or st.session_state.get("merged_recipe") != recipe):
            st.warning("Bạn đã đổi file, thứ tự hoặc trang cần xoá. Bấm **Ghép file** lại để có bản mới.")
        elif st.session_state.get("merged"):
            m = st.session_state["merged"]
            c1, c2 = st.columns(2)
            c1.download_button(f"⬇️ Tải file đã ghép ({page_count(m)} trang)", lazy_download(lambda: m), file_name="file_da_ghep.pdf",
                               mime="application/pdf", type="primary", width="stretch")
            if c2.button("✏️ Mở file này để sửa tiếp", width="stretch"):
                ed = ed_state()
                ed.update(bytes=m, name="file_da_ghep.pdf", src="merged", history=[], target=None, stamp_pos=None, digit_samples=[],
                          ver=ed["ver"] + 1)
                st.session_state["merge_opened"] = True
                st.rerun()  # vẽ lại tab Sửa PDF với file ghép ngay
            if st.session_state.pop("merge_opened", False):
                st.success("Đã mở trong tab **Sửa PDF**.")

    st.divider()
    st.subheader("✂️ Tách file")
    f = st.file_uploader("Chọn file PDF cần tách", type=["pdf"], key="split_up", **UPLOAD_LIMIT)
    if f:
        b = f.getvalue()
        try:
            n = page_count(b)
        except PdfUserError as e:
            st.error(str(e))
            return
        except Exception:
            st.error("Không mở được file PDF này (có thể bị hỏng).")
            return
        mode = st.radio("Cách tách", ["Mỗi trang một file", "Theo nhóm trang"], horizontal=True)
        groups = []
        if mode == "Mỗi trang một file":
            groups = [[p] for p in range(1, n + 1)]
        else:
            txt = st.text_input(f"Nhóm trang, cách nhau dấu phẩy (file có {n} trang). VD: 1-3, 4-6, 7", "")
            try:
                for part in [p for p in txt.replace(" ", "").split(",") if p]:
                    groups.append(parse_order(part, n))
            except ValueError as e:
                st.error(str(e))
                groups = []
        if groups and st.button("✂️ Tách", type="primary"):
            import zipfile

            base = f.name.rsplit(".", 1)[0]
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
                for g in groups:
                    label = f"{g[0]}" if len(g) == 1 else f"{g[0]}-{g[-1]}"
                    z.writestr(f"{base}_trang_{label}.pdf", extract_pages(b, g))
            st.download_button(f"⬇️ Tải {len(groups)} file (nén .zip)", buf.getvalue(), file_name=f"{base}_da_tach.zip",
                               mime="application/zip", type="primary")
# ============================================================================
# AI (Gemini API - google-genai) tích hợp cho Tab 1: PDF sang Excel
# ============================================================================
try:
    from google import genai
    from google.genai import types as genai_types
    from pydantic import BaseModel, Field

    GEMINI_LIBS = True
except ImportError:
    GEMINI_LIBS = False


AI_PDF_DPI = 150
AI_MODEL_OPTIONS = ["gemini-3.5-flash-lite", "gemini-3.5-flash", "gemini-3.5-pro"]

if GEMINI_LIBS:
    class TablePageEntry(BaseModel):
        trang_pdf: int = Field(description="Số thứ tự trang (1-indexed) đúng theo nhãn TRANG <số>.")
        title_lines: list[str] = Field(
            default_factory=list,
            description="Các dòng tiêu đề nằm phía trên bảng hoặc đầu văn bản (nếu có). Trang nối tiếp không có tiêu đề thì để [].",
        )
        headers: list[str] = Field(
            default_factory=list,
            description="Tên các cột của bảng theo thứ tự trái sang phải. Nếu trang không có bảng hoặc là trang nối tiếp không lặp lại tiêu đề cột thì để [].",
        )
        rows: list[list[str]] = Field(
            default_factory=list,
            description="Mảng 2 chiều các dòng dữ liệu trong bảng. Mỗi dòng phải đúng số phần tử bằng số cột. Nếu trang không có bảng thì để [].",
        )
        text_lines: list[str] = Field(
            default_factory=list,
            description="Nếu trang KHÔNG có bảng (công văn, hợp đồng, văn bản chữ thuần, biểu mẫu...), ghi sạch từng dòng chữ từ trên xuống dưới vào đây. Nếu trang đã có bảng thì để [] (chỉ ghi phần chữ ngoài bảng quan trọng nếu có).",
        )
        footer_lines: list[str] = Field(
            default_factory=list,
            description="Ghi chú hoặc chữ ký nằm dưới bảng/văn bản (nếu có).",
        )

    class TableBatchSchema(BaseModel):
        pages: list[TablePageEntry] = Field(default_factory=list)


AI_TABLE_PROMPT_BASE = """Bạn là chuyên gia chuyển đổi tài liệu PDF scan tiếng Việt (cả bảng biểu lẫn văn bản/công văn/biểu mẫu) sang dữ liệu sạch, chính xác tuyệt đối.
Mỗi ảnh bên dưới đều có nhãn `TRANG <số>` ngay phía trước.
Hãy đọc toàn bộ nội dung trên từng trang rồi trả về JSON đúng theo schema.

Quy tắc bắt buộc:
1. `trang_pdf`: ghi đúng số trang theo nhãn `TRANG <số>`.
2. Bỏ qua nhiễu scan, vết bụi, đường kẻ mờ cắt ngang chữ, vệt đen mép giấy và đường kẻ đôi.
3. Giữ nguyên CHÍNH XÁC từng con số, dấu chấm/phẩy thập phân, số 0 ở đầu (nếu là mã/số giấy tờ), dấu `-` và chính tả tiếng Việt có dấu. KHÔNG tự sửa STT nếu bản gốc bị nhảy số.
4. Nếu trang **CÓ BẢNG**: điền `title_lines`, `headers`, `rows` (không bỏ sót dòng đầu, dòng cuối, ô trống để `""`, ô `-` để `"-"`, gộp tiêu đề nhiều tầng ngắn gọn, mỗi dòng đúng số cột của bảng), `footer_lines`.
5. Nếu trang **KHÔNG CÓ BẢNG** (công văn, hợp đồng, văn bản chữ thuần, ghi chú...): để `headers: []`, `rows: []` và đọc sạch toàn bộ chữ từ trên xuống dưới theo từng dòng vào `text_lines` (và `title_lines` / `footer_lines` nếu rõ ràng)."""


def get_gemini_api_key():
    """Đọc API key từ st.secrets hoặc biến môi trường. Tuyệt đối không hardcode."""
    try:
        key = st.secrets.get("GEMINI_API_KEY", "")
        if key:
            return str(key).strip()
    except Exception:
        pass
    return os.environ.get("GEMINI_API_KEY", "").strip()


def _is_rate_limit_error(exc):
    msg = str(exc).lower()
    return any(k in msg for k in ("429", "resource_exhausted", "rate limit", "quota", "too many requests"))


def _render_pdf_page_jpeg(pdf_bytes, page_no, dpi=AI_PDF_DPI, quality=85):
    """Cắt 1 trang PDF thành ảnh JPEG 150 DPI bằng pymupdf và giải phóng ngay."""
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    try:
        page = doc[page_no - 1]
        zoom = dpi / 72.0
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        return pix.tobytes("jpeg", jpg_quality=quality)
    finally:
        doc.close()


def extract_table_batch_ai(client, model_name, batch_items, prev_headers=None, max_retries=4):
    """Gửi 1–2 trang ảnh tới Gemini với Structured Outputs + retry khi 429."""
    prompt = AI_TABLE_PROMPT_BASE
    if prev_headers:
        cols_json = json.dumps(prev_headers, ensure_ascii=False)
        prompt += (
            f"\n\nNgữ cảnh trang trước: bảng đang có {len(prev_headers)} cột với tiêu đề: {cols_json}. "
            "Nếu trang này là phần nối tiếp KHÔNG lặp lại dòng tiêu đề cột, hãy giữ `headers: []` và tách MỌI dòng (kể cả dòng đầu tiên) vào `rows` theo đúng thứ tự các cột đó."
        )

    contents = [prompt]
    for page_no, jpeg_bytes in batch_items:
        contents.append(f"TRANG {page_no}:")
        contents.append(genai_types.Part.from_bytes(data=jpeg_bytes, mime_type="image/jpeg"))

    config = genai_types.GenerateContentConfig(
        response_mime_type="application/json",
        response_schema=TableBatchSchema,
        temperature=0.0,
    )

    last_err = None
    for attempt in range(max_retries + 1):
        try:
            resp = client.models.generate_content(
                model=model_name,
                contents=contents,
                config=config,
            )
            parsed = getattr(resp, "parsed", None)
            if parsed is not None:
                if hasattr(parsed, "model_dump"):
                    return parsed.model_dump().get("pages", [])
                if isinstance(parsed, dict):
                    return parsed.get("pages", [])
            raw_text = (resp.text or "").strip()
            if not raw_text:
                return []
            data = json.loads(raw_text)
            if isinstance(data, dict):
                return data.get("pages", [])
            return []
        except Exception as exc:
            last_err = exc
            if _is_rate_limit_error(exc) and attempt < max_retries:
                wait_s = min(30.0, (2 ** (attempt + 1)) + random.uniform(0.3, 1.2))
                time.sleep(wait_s)
                continue
            if attempt < max_retries and any(k in str(exc).lower() for k in ("503", "500", "unavailable", "timeout")):
                wait_s = min(20.0, (2 ** attempt) + random.uniform(0.2, 0.8))
                time.sleep(wait_s)
                continue
            raise last_err
    raise last_err


def _normalize_row_width(row, width):
    r = [clean_cell(v) for v in (row or [])]
    if len(r) < width:
        r.extend([""] * (width - len(r)))
    return r[:width]


def _write_ai_sheet(ws, title_lines, headers, rows, text_lines, footer_lines, number_style):
    has_table = bool(headers or rows)
    clean_text_lines = [clean_cell(x) for x in (text_lines or []) if clean_cell(x)]

    # Trang không có bảng: đổ sạch từng dòng chữ vào Excel (không tạo header giả "Cột 1")
    if not has_table:
        r_cursor = 1
        out_lines = []
        for line in (title_lines or []):
            t = clean_cell(line)
            if not t:
                continue
            cell = ws.cell(row=r_cursor, column=1)
            set_safe_cell(cell, t)
            cell.font = Font(bold=True, size=12)
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            out_lines.append(t)
            r_cursor += 1
        if title_lines and clean_text_lines:
            r_cursor += 1
        for t in clean_text_lines:
            cell = ws.cell(row=r_cursor, column=1)
            set_safe_cell(cell, t)
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            out_lines.append(t)
            r_cursor += 1
        if footer_lines:
            r_cursor += 1
            for line in footer_lines:
                t = clean_cell(line)
                if not t:
                    continue
                cell = ws.cell(row=r_cursor, column=1)
                set_safe_cell(cell, t)
                cell.font = Font(italic=True, size=10)
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                out_lines.append(t)
                r_cursor += 1
        ws.column_dimensions["A"].width = 100
        return pd.DataFrame({"Nội dung": out_lines})

    thin = Side(style="thin", color="BFBFBF")
    header_fill = PatternFill("solid", start_color="1F4E78")
    width = max(
        [len(headers)] + [len(r) for r in rows] + [1]
    )
    cols = unique_columns(headers) if headers else [f"Cột {i}" for i in range(1, width + 1)]
    if len(cols) < width:
        cols.extend([f"Cột {i}" for i in range(len(cols) + 1, width + 1)])

    r_cursor = 1
    for line in (title_lines or []):
        t = clean_cell(line)
        if not t:
            continue
        cell = ws.cell(row=r_cursor, column=1)
        set_safe_cell(cell, t)
        cell.font = Font(bold=True, size=12)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if width > 1:
            ws.merge_cells(start_row=r_cursor, start_column=1, end_row=r_cursor, end_column=width)
        ws.row_dimensions[r_cursor].height = 22
        r_cursor += 1
    if title_lines:
        r_cursor += 1  # chừa 1 dòng trống giữa tiêu đề và bảng

    header_row_idx = r_cursor
    for c_idx, col_name in enumerate(cols, start=1):
        cell = ws.cell(row=header_row_idx, column=c_idx)
        set_safe_cell(cell, col_name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    ws.row_dimensions[header_row_idx].height = 26
    r_cursor += 1

    norm_rows = []
    styles = [column_style([clean_cell(r[i]) for r in rows if r and i < len(r)], number_style, cols[i], first=i == 0)
              for i in range(len(cols))]
    for raw_r in rows:
        nr = _normalize_row_width(raw_r, len(cols))
        norm_rows.append(nr)
        for c_idx, val in enumerate(nr, start=1):
            cell = ws.cell(row=r_cursor, column=c_idx)
            num, fmt = parse_number(val, styles[c_idx - 1])
            if num is not None:
                cell.value = num
                if ambiguous_number(val, styles[c_idx - 1]):
                    mark_ambiguous(cell, PatternFill("solid", start_color="FFF2CC"))
                cell.number_format = fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                set_safe_cell(cell, val)
                if val in ("-", "–"):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
        r_cursor += 1

    last_data_row = max(header_row_idx, r_cursor - 1)
    ws.freeze_panes = f"A{header_row_idx + 1}"
    ws.auto_filter.ref = f"A{header_row_idx}:{get_column_letter(len(cols))}{last_data_row}"

    if clean_text_lines:
        r_cursor += 1
        for t in clean_text_lines:
            cell = ws.cell(row=r_cursor, column=1)
            set_safe_cell(cell, t)
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            if len(cols) > 1:
                ws.merge_cells(start_row=r_cursor, start_column=1, end_row=r_cursor, end_column=len(cols))
            r_cursor += 1

    if footer_lines:
        r_cursor += 1
        for line in footer_lines:
            t = clean_cell(line)
            if not t:
                continue
            cell = ws.cell(row=r_cursor, column=1)
            set_safe_cell(cell, t)
            cell.font = Font(italic=True, size=10)
            if len(cols) > 1:
                ws.merge_cells(start_row=r_cursor, start_column=1, end_row=r_cursor, end_column=len(cols))
            r_cursor += 1

    for c_idx, col_name in enumerate(cols, start=1):
        longest = max([len(str(col_name))] + [len(str(r[c_idx - 1])) for r in norm_rows[:500]])
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(longest + 3, 8), 55)

    return pd.DataFrame(norm_rows, columns=cols)


def build_ai_excel(extracted_pages, layout, number_style):
    """Tạo file Excel sạch từ kết quả JSON của Gemini AI (hỗ trợ cả bảng lẫn văn bản thường)."""
    pages_with_data = [
        p for p in extracted_pages
        if isinstance(p, dict) and (
            p.get("rows") or p.get("headers") or p.get("title_lines") or p.get("text_lines")
        )
    ]
    if not pages_with_data:
        return None, []

    wb = Workbook()
    wb.remove(wb.active)
    preview_dfs = []

    if layout == "Mỗi trang PDF một sheet":
        last_headers = []
        for idx, p in enumerate(pages_with_data, start=1):
            pno = p.get("trang_pdf", idx)
            has_table = bool(p.get("headers") or p.get("rows"))
            hdr = p.get("headers") or (last_headers if has_table else [])
            if p.get("headers"):
                last_headers = p["headers"]
            ws = wb.create_sheet(f"Trang {pno}"[:31])
            df = _write_ai_sheet(
                ws,
                p.get("title_lines") or [],
                hdr,
                p.get("rows") or [],
                p.get("text_lines") or [],
                p.get("footer_lines") or [],
                number_style,
            )
            preview_dfs.append((f"Trang {pno}", df))
    else:
        has_any_table = any(p.get("headers") or p.get("rows") for p in pages_with_data)
        if not has_any_table:
            all_titles = []
            all_text = []
            for idx, p in enumerate(pages_with_data, start=1):
                if len(pages_with_data) > 1:
                    all_text.append(f"--- Trang {p.get('trang_pdf', idx)} ---")
                all_text.extend(p.get("title_lines") or [])
                all_text.extend(p.get("text_lines") or [])
                all_text.extend(p.get("footer_lines") or [])
            ws = wb.create_sheet("Du_lieu_PDF")
            df = _write_ai_sheet(ws, all_titles, [], [], all_text, [], number_style)
            preview_dfs.append(("Toàn bộ nội dung", df))
        else:
            title_lines = pages_with_data[0].get("title_lines") or []
            unified_headers = []
            all_rows = []
            extra_text = []
            footer_lines = pages_with_data[-1].get("footer_lines") or []
            for idx, p in enumerate(pages_with_data, start=1):
                p_hdr = p.get("headers") or []
                if p_hdr and not unified_headers:
                    unified_headers = p_hdr
                if p.get("rows"):
                    all_rows.extend(p["rows"])
                if p.get("text_lines"):
                    if not (p.get("headers") or p.get("rows")):
                        extra_text.append(f"--- Trang {p.get('trang_pdf', idx)} ---")
                        extra_text.extend(p.get("title_lines") or [])
                    extra_text.extend(p["text_lines"])
            ws = wb.create_sheet("Du_lieu_PDF")
            df = _write_ai_sheet(ws, title_lines, unified_headers, all_rows, extra_text, footer_lines, number_style)
            preview_dfs.append(("Toàn bộ dữ liệu đã gộp", df))

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), preview_dfs


# ---------------------------------------------------------------------------
# Trang chính
# ---------------------------------------------------------------------------
st.title("🧰 Công cụ PDF")
OCR_READY, OCR_MSG = ocr_status()
tab_excel, tab_edit, tab_merge = tabs_keep(
    ["📊 PDF sang Excel", "✏️ Sửa PDF", "🔗 Ghép / tách file"],
    "main_tabs",
)
with tab_excel:
    ui_excel()
with tab_edit:
    ui_edit()
with tab_merge:
    ui_merge_split()
if st.session_state.pop("gc_due", False):
    gc.collect()  # các bản cũ của file còn kẹt lại sau mỗi lần sửa
free_memory()
