import hashlib
import io
import json
import math
import os
import random
import re
import shutil
import threading
import time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed

import numpy as np
import pandas as pd
import pdfplumber
import pypdfium2 as pdfium
import streamlit as st
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageOps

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
NUM_VN = "Việt Nam (1.234.567,89)"
NUM_EN = "Quốc tế (1,234,567.89)"
NUM_TEXT = "Giữ nguyên dạng chữ"

NORM_CHROME = "Chuẩn hóa cấu trúc (giống Chrome → In → Lưu PDF)"
NORM_RASTER = "In phẳng thành ảnh 300 DPI rồi OCR lại (khi lỗi font / scan xấu)"
NORM_OFF = "Không (đọc trực tiếp file gốc)"

KIND_VECTOR = "vector"  # PDF xuất từ phần mềm
KIND_SCAN_TEXT = "scan_text"  # ảnh scan đã có sẵn lớp chữ (máy scan tự OCR)
KIND_SCAN = "scan"  # ảnh scan không có chữ -> phải OCR

RENDER_LOCK = threading.Lock()  # thư viện vẽ trang PDF không chạy song song được
WORKERS = max(1, min(2, (os.cpu_count() or 2)))  # giới hạn 2 luồng để an toàn RAM trên Streamlit Cloud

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


def parse_number(text, number_style):
    """Trả về (số, định dạng Excel) hoặc (None, None) nếu không phải số."""
    if number_style == NUM_TEXT or not isinstance(text, str):
        return None, None
    s = text.replace(" ", "")
    if not s or len(s) > 20:
        return None, None
    if s.startswith("(") and s.endswith(")"):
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
    """Chỉ lấy đường kẻ NHÌN THẤY được (bỏ khung nền trắng, viền ẩn)."""
    edges = []
    for e in page.edges:
        kind = e.get("object_type")
        if kind == "line":
            if not is_white(e.get("stroking_color")):
                edges.append(e)
        elif kind == "rect_edge":
            stroked = e.get("stroke") and not is_white(e.get("stroking_color"))
            thin_fill = e.get("fill") and not is_white(e.get("non_stroking_color")) and (
                min(e.get("width", 99), e.get("height", 99)) < 2.5
            )
            if stroked or thin_fill:
                edges.append(e)
    return edges


def find_tables(page, use_text_strategy=False, edges=None):
    if use_text_strategy and edges is None:
        return page.find_tables({"vertical_strategy": "text", "horizontal_strategy": "text"})
    if edges is None:
        edges = visible_edges(page)
    v = [e for e in edges if e["orientation"] == "v"]
    h = [e for e in edges if e["orientation"] == "h"]
    if not v or not h:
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
    arr = rgb.astype(np.int16)
    colorful = (arr.max(axis=2) - arr.min(axis=2)) > 60
    ink = arr.mean(axis=2) < 170
    keep = []
    for w in words:
        x0, y0 = max(int(w["x0"] / sx), 0), max(int(w["top"] / sy), 0)
        x1, y1 = int(w["x1"] / sx) + 1, int(w["bottom"] / sy) + 1
        ink_px = ink[y0:y1, x0:x1] | colorful[y0:y1, x0:x1]
        n = int(ink_px.sum())
        if n and colorful[y0:y1, x0:x1][ink_px].mean() > 0.4:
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


def _line_edge(x0, top, x1, bottom, orient):
    return {
        "x0": x0, "x1": x1, "top": top, "bottom": bottom, "doctop": top,
        "width": x1 - x0, "height": bottom - top, "orientation": orient,
        "object_type": "line", "stroking_color": (0,),
    }


def detect_lines(gray, sx, sy):
    binary = gray < _otsu_threshold(gray)
    h_px, w_px = gray.shape
    # Độ dài tối thiểu tính theo điểm (pt) để không phụ thuộc khổ giấy:
    # ngang >= 40pt, dọc >= 16pt (nét chữ to nhất cũng chỉ ~12pt)
    h_mask, h_segs = _long_runs(binary, max(int(40 / sx), w_px // 35))
    v_mask_t, v_segs = _long_runs(np.ascontiguousarray(binary.T), max(int(16 / sy), 20))
    edges, h_lines = [], []
    for r0, r1, a, b in h_segs:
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


def estimate_styles(words, ink_bool, sx, sy, height_factor):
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


def tesseract_words(img, psm, min_conf=15):
    data = pytesseract.image_to_data(img, lang="vie", config=f"--oem 1 --psm {psm}", output_type=pytesseract.Output.DICT)
    out = []
    for i, text in enumerate(data["text"]):
        text = fix_ocr_number((text or "").strip())
        conf = float(data["conf"][i])
        if not text or conf < min_conf:
            continue
        if len(text) <= 2 and all(ch in "|¡!Ịị[]{}lI1iĨ_" for ch in text) and conf < 85:
            continue  # vệt đường kẻ bảng còn sót bị đọc thành | ¡ Ị
        if not any(ch.isalnum() for ch in text) and (conf < 60 or len(text) > 2):
            continue  # vết bẩn, đường gạch trang trí bị đọc thành ký tự lạ (x*x*, —__—)
        if len(text) >= 3 and sum(ch.isalnum() for ch in text) / len(text) < 0.5 and conf < 70:
            continue
        x, y, w, h = data["left"][i], data["top"][i], data["width"][i], data["height"][i]
        if w > 0 and h > 0:
            out.append({"text": text, "px": (x, y, x + w, y + h)})
    return out


def ocr_words(clean, cells_px):
    """Chữ ngoài bảng: OCR cả trang 1 lần. Chữ trong bảng: ghép tất cả ô thành 1 ảnh dọc
    rồi OCR 1 lần (nhanh hơn rất nhiều so với gọi OCR cho từng ô, mà vẫn chính xác)."""

    def in_cell(b):
        cx, cy = (b[0] + b[2]) / 2, (b[1] + b[3]) / 2
        return any(x0 <= cx <= x1 and y0 <= cy <= y1 for x0, y0, x1, y1 in cells_px)

    h_img, w_img = clean.shape[:2]
    page_mask = clean.copy()
    for x0, y0, x1, y1 in cells_px:
        page_mask[max(0, y0):min(h_img, y1), max(0, x0):min(w_img, x1)] = 255  # che vùng bảng khi OCR cả trang
    raw = [w for w in tesseract_words(page_mask, 3) if not in_cell(w["px"])]

    pieces, gap = [], 30
    for x0, y0, x1, y1 in cells_px:
        cy0, cy1 = max(0, y0 + 3), min(h_img, y1 - 2)
        cx0, cx1 = max(0, x0 + 3), min(w_img, x1 - 2)
        if cy1 <= cy0 or cx1 <= cx0:
            continue
        crop = clean[cy0:cy1, cx0:cx1]
        if crop.size == 0 or (crop < 140).mean() < 0.003:
            continue
        pieces.append((crop, cx0, cy0))
    if pieces:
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
            for wd in tesseract_words(canvas, 6, min_conf=25):
                cy = (wd["px"][1] + wd["px"][3]) / 2
                for top, bottom, dx, dy in spans:
                    if top - gap / 2 <= cy <= bottom + gap / 2:
                        a, b, c, d = wd["px"]
                        raw.append({"text": wd["text"], "px": (a + dx, b + dy, c + dx, d + dy)})
                        break
    return raw


# ============================================================================
# Phân tích 1 trang -> dữ liệu dùng chung cho cả 2 kiểu xuất
# ============================================================================
def analyze_page(pdf_bytes, page_no, use_text_strategy, use_ocr, drop_stamps=True, clean_scan=False):
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        page = pdf.pages[page_no - 1]
        kind = page_kind(page)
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
            angle = estimate_skew(pil)
            if angle:
                pil = pil.rotate(angle, resample=Image.BICUBIC, fillcolor=255)
                rgb_pil = rgb_pil.rotate(angle, resample=Image.BICUBIC, fillcolor=(255, 255, 255))
            gray = np.array(pil)
            if kind == KIND_SCAN:
                gray = clean_image(gray)
            h_px, w_px = gray.shape
            sx, sy = page.width / w_px, page.height / h_px
            edges, line_mask = detect_lines(gray, sx, sy)
            clean = gray.copy()
            clean[line_mask] = 255
            found = find_tables(page, edges=edges)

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
                for w in ocr_words(clean, cells_px):
                    x0, y0, x1, y1 = w["px"]
                    nw = {"text": w["text"], "x0": x0 * sx, "x1": x1 * sx, "top": y0 * sy, "bottom": y1 * sy}
                    if any(o["text"] == nw["text"] and _overlap((nw["x0"], nw["top"], nw["x1"], nw["bottom"]),
                                                              (o["x0"], o["top"], o["x1"], o["bottom"])) > 0.5 for o in words):
                        continue  # chữ trùng
                    words.append(nw)
                height_factor = 1.12
            if drop_stamps:
                words = drop_colored_words(words, np.array(rgb_pil), sx, sy)
            estimate_styles(words, clean < 140, sx, sy, height_factor)

        # Khung viền bao quanh cả trang/vùng chữ không phải bảng -> bỏ, chữ bên trong xử lý như chữ thường
        page_area = page.width * page.height

        def is_frame_cell(c):
            if (c[2] - c[0]) * (c[3] - c[1]) > 0.25 * page_area:
                return True
            return len(group_lines(words_inside(words, c))) >= 6

        def is_frame_table(t):
            cells = [c for c in t.cells if c]
            n_frame = sum(is_frame_cell(c) for c in cells)
            return n_frame and (len(cells) <= 4 or n_frame / len(cells) > 0.3)

        frames = [t for t in found if is_frame_table(t)]
        found = [t for t in found if not any(t is f for f in frames)]
        raw_tables = [table_from_words(t, words) if kind != KIND_VECTOR else t.extract() for t in found]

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
        for t in tables:
            in_table.update(id(w) for w in words_inside(words, t["bbox"], pad=0.5))
        free_words = [w for w in words if id(w) not in in_table]
        return {
            "kind": kind, "words": words, "edges": edges, "tables": tables, "raw_tables": raw_tables,
            "lines": group_lines(free_words), "width": page.width, "height": page.height,
        }


def _overlap(a, b):
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    return max(w, 0) * max(h, 0) / max(1e-6, (a[2] - a[0]) * (a[3] - a[1]))


def table_from_words(t, words):
    raw = []
    for row in t.rows:
        raw.append([None if c is None else text_of(words_inside(words, c)) for c in row.cells])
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


def snap(v, grid, tol):
    best = min(grid, key=lambda g: abs(g - v)) if grid else None
    return best if best is not None and abs(best - v) <= tol else None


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


def segment_value(seg, number_style):
    text = sanitize_excel_text(" ".join(w["text"] for w in seg))
    num, fmt = parse_number(text, number_style)
    if num is not None:
        return num, fmt, make_font(seg)
    runs = []
    for w in seg:
        sz = max(1.0, min(409.0, float(round(w.get("size", 10) * 2) / 2)))
        style = font_style(w.get("fontname"))[1:] + (sz,)
        if runs and runs[-1][0] == style:
            runs[-1][1].append(sanitize_excel_text(w["text"]))
        else:
            runs.append((style, [sanitize_excel_text(w["text"])]))
    if len(runs) == 1:
        return text, None, make_font(seg)
    name = font_style(seg[0].get("fontname"))[0]
    rich = CellRichText()
    for i, ((bold, italic, size), texts) in enumerate(runs):
        t = " ".join(texts) + (" " if i < len(runs) - 1 else "")
        rich.append(TextBlock(InlineFont(rFont=name, b=bold, i=italic, sz=size), t))
    return rich, None, make_font(seg)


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


def render_pages_to_sheet(ws, pages_data, number_style):
    thin = Side(style="thin", color="000000")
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

    # Ô bảng có 1 dòng nhưng chữ chia thành nhiều cụm cách xa nhau (VD: "Trọng lượng hàng :    19.965   (Kg)")
    # -> không gộp ô mà đặt từng cụm vào đúng cột, giữ nguyên căn trái/phải như PDF
    split_cells = {}
    for pi, p in enumerate(pages_data):
        for t in p["tables"]:
            for c in t["cells"]:
                ls = group_lines(words_inside(p["words"], c))
                if len(ls) == 1 and len(ls[0]["segments"]) >= 2:
                    split_cells[(pi, c)] = ls[0]["segments"]

    # ---- Lưới cột
    xs = cluster([x for p in pages_data for t in p["tables"] for c in t["cells"] for x in (c[0], c[2])], 1.5)
    seg_xs = sorted(seg[0]["x0"] for p in pages_data for line in p["lines"] for seg in line["segments"])
    seg_xs += [seg[0]["x0"] for segs in split_cells.values() for seg in segs]
    seg_xs.sort()
    snapped = sorted(xs)
    for x in seg_xs:
        if snap(x, snapped, 3.0) is None:
            snapped.append(x)
            snapped.sort()
    xs = snapped
    right = max([p["width"] for p in pages_data] + [0])
    content_right = max([x for x in xs] + [w["x1"] for p in pages_data for w in p["words"]] + [0])
    xs = cluster(xs + [min(right, content_right + 5)], 1.5)
    if len(xs) < 2:
        xs = [0, right or 595]
    left = xs[0]
    xs_arr = np.array(xs)

    def col_of(x):
        return int(np.abs(xs_arr - x).argmin()) + 1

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

        # Chữ ngoài bảng
        for line in pdata["lines"]:
            r = row_of(line["top"] - 1)
            for seg in line["segments"]:
                c = col_of(snap(seg[0]["x0"], xs, 3.0) or seg[0]["x0"])
                value, fmt, font = segment_value(seg, number_style)
                cell = target_cell(r, c)
                if cell.value not in (None, ""):
                    append_text(cell, str(value))
                    continue
                set_safe_cell(cell, value)
                cell.font = font
                cell.alignment = Alignment(vertical="top", wrap_text=False)
                if fmt:
                    cell.number_format = fmt

        # Bảng
        for t in pdata["tables"]:
            for cell_box in t["cells"]:
                x0, top, x1, bottom = cell_box
                r1, r2 = row_of(top), row_of(bottom) - 1
                c1, c2 = col_of(x0), col_of(x1) - 1
                if r2 < r1 or c2 < c1:
                    continue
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
                    for seg in segs:
                        c = min(max(col_of(snap(seg[0]["x0"], xs, 3.0) or seg[0]["x0"]), c1), c2)
                        value, fmt, font = segment_value(seg, number_style)
                        target = ws.cell(row=r1, column=c)
                        if target.value not in (None, ""):
                            append_text(target, str(value))
                            continue
                        set_safe_cell(target, value)
                        target.font = font
                        target.alignment = Alignment(vertical="center")
                        if fmt:
                            target.number_format = fmt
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
                    text = text_of(cw)
                    num, fmt = parse_number(text, number_style)
                    set_safe_cell(cell, num if num is not None else text)
                    if fmt:
                        cell.number_format = fmt
                    cell.font = make_font(cw)
                    gap_l = min(w["x0"] for w in cw) - x0
                    gap_r = x1 - max(w["x1"] for w in cw)
                    if abs(gap_l - gap_r) <= max(3, 0.15 * (x1 - x0)):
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
    ws.page_setup.fitToHeight = 0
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
    out = []
    for p, pdata in page_results:
        for raw in pdata["raw_tables"]:
            df = table_to_df(raw, first_row_header)
            if df is not None and not df.empty:
                out.append((p, df))
    return out


def merge_continued_tables(tables):
    merged = []
    for page_num, df in tables:
        if merged and list(merged[-1][1].columns) == list(df.columns):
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


def build_table_excel(tables, layout, number_style):
    def convert(df):
        cell_fmts, out = {}, df.copy()
        for c in out.columns:
            vals = []
            for r_idx, v in enumerate(out[c]):
                num, fmt = parse_number(v, number_style)
                vals.append(num if num is not None else sanitize_excel_text(v))
                if fmt:
                    cell_fmts[(c, r_idx)] = fmt
            out[c] = pd.Series(vals, dtype=object)
        return out, cell_fmts

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        prepared = [(p, *convert(d)) for p, d in tables]
        sheets = []
        if layout == "Mỗi bảng một sheet":
            for idx, (pages, df, cell_fmts) in enumerate(prepared, start=1):
                safe_name = re.sub(r"[:\\/?*\[\]]", "_", f"Bang{idx}_Tr{pages}")[:31]
                sheets.append((safe_name, df, cell_fmts))
        else:
            existing_cols = {c for _, d, _ in prepared for c in d.columns}
            page_col = "Trang_PDF" if "Trang" in existing_cols else "Trang"
            tbl_col = "Bang_so" if "Bảng số" in existing_cols else "Bảng số"
            frames, fmts_all, offset = [], {}, 0
            for i, (p, d, cf) in enumerate(prepared, start=1):
                frames.append(d.assign(**{page_col: p, tbl_col: i}))
                for (col, r_idx), fmt in cf.items():
                    fmts_all[(col, offset + r_idx)] = fmt
                offset += len(d)
            all_df = pd.concat(frames, ignore_index=True)
            cols = [page_col, tbl_col] + [c for c in all_df.columns if c not in (page_col, tbl_col)]
            sheets.append(("Du_lieu_PDF", all_df[cols].fillna(""), fmts_all))
        for name, df, cell_fmts in sheets:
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
    return buffer.getvalue()


# ============================================================================
# Chạy nhiều trang song song + nhớ kết quả từng trang
# ============================================================================
@st.cache_data(show_spinner=False, max_entries=3)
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


@st.cache_data(show_spinner=False, max_entries=5)
def inspect_pdf(file_hash, _pdf_bytes):
    """Đọc thông tin file 1 lần (không đọc lại mỗi lần bấm nút)."""
    with pdfplumber.open(io.BytesIO(_pdf_bytes)) as pdf:
        kinds = []
        for p in pdf.pages:
            kinds.append(page_kind(p))
            p.flush_cache()
    return kinds


def process_pages(pdf_bytes, file_hash, pages, use_text_strategy, use_ocr, drop_stamps, clean_scan, on_progress=None):
    cache = st.session_state.setdefault("page_cache", {})
    if cache.get("_file") != file_hash:
        cache.clear()
        cache["_file"] = file_hash
    results, todo = {}, []
    for p in pages:
        key = (p, use_text_strategy, use_ocr, drop_stamps, clean_scan)
        if key in cache:
            results[p] = cache[key]
        else:
            todo.append(p)
    done = len(results)
    if on_progress:
        on_progress(done, len(pages))
    if todo:
        with ThreadPoolExecutor(max_workers=WORKERS) as ex:
            futures = {ex.submit(analyze_page, pdf_bytes, p, use_text_strategy, use_ocr, drop_stamps, clean_scan): p for p in todo}
            for fut in as_completed(futures):
                p = futures[fut]
                results[p] = fut.result()
                cache[(p, use_text_strategy, use_ocr, drop_stamps, clean_scan)] = results[p]
                done += 1
                if on_progress:
                    on_progress(done, len(pages))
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
            best_dpi = info["width"] / (rect.width / 72.0)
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


def _render_scan_patch(page, r, new_text, x, oy, width, font_path, size, fg_rgb,
                       blur_override=None, jpeg_quality=88, skew_angle=0.0):
    """Tạo mảnh ảnh PNG đã xóa chữ cũ, vẽ chữ mới hòa trộn độ mờ + hạt nhiễu + nén JPEG."""
    erase_rect = (r + (-1.0, -0.8, 1.0, 0.8)) & page.rect
    if new_text.strip():
        new_rect = pymupdf.Rect(x - 1.5, oy - size * 1.05, x + width + 1.5, oy + size * 0.4) & page.rect
        active_rect = erase_rect | new_rect
    else:
        active_rect = erase_rect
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
    if new_text.strip():
        ss = 2
        tmask = Image.new("L", (W * ss, H * ss), 0)
        draw_t = ImageDraw.Draw(tmask)
        px = (x - work_rect.x0) * zoom * ss
        py = (oy - work_rect.y0) * zoom * ss
        if font_path:
            pil_font = ImageFont.truetype(font_path, max(8, int(round(size * zoom * ss))))
            draw_t.text((px, py), new_text, fill=255, font=pil_font, anchor="ls")
        else:
            pil_font = ImageFont.load_default()
            draw_t.text((px, py - size * zoom * ss * 0.8), new_text, fill=255, font=pil_font)
        if abs(skew_angle) >= 0.08:
            tmask = tmask.rotate(-skew_angle, resample=Image.BICUBIC, center=(px, py), fillcolor=0)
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

    out_rgba = comp_img.convert("RGBA")
    out_rgba.putalpha(om)
    pbuf = io.BytesIO()
    out_rgba.save(pbuf, format="PNG")
    return work_rect, pbuf.getvalue(), blur_r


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


def _visible_spans(page):
    """Các đoạn chữ NHÌN THẤY (bỏ lớp chữ ẩn của máy scan)."""
    spans = []
    try:
        traces = page.get_texttrace()
        invisible_seqnos = {t["seqno"] for t in traces if t.get("type") == 3}
    except Exception:
        invisible_seqnos = set()
    data = page.get_text("dict", flags=_flag("TEXT_PRESERVE_WHITESPACE") | _flag("TEXT_PRESERVE_LIGATURES"))
    for b in data["blocks"]:
        for l in b.get("lines", []):
            if l.get("dir", (1, 0)) != (1, 0) and tuple(round(v, 3) for v in l.get("dir", (1, 0))) != (1.0, 0.0):
                continue  # chữ xoay dọc: bỏ qua
            for s in l["spans"]:
                if s["text"].strip():
                    spans.append(s)
    return spans, bool(invisible_seqnos)


def find_target(pdf_bytes, page_no, x, y, ocr_ready=False):
    """Tìm đoạn chữ tại điểm bấm (tọa độ PDF). Trả về dict mô tả hoặc None."""
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    try:
        page = doc[page_no - 1]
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
            return {
                "mode": "vector", "page": page_no, "bbox": tuple(s["bbox"]), "origin": tuple(s["origin"]),
                "text": s["text"], "font": s["font"], "size": round(s["size"], 2), "color": color_from_int(s["color"]),
                "bold": bold, "italic": italic, "family": font_family_of(s["font"]),
            }
        # ---- Trang scan: lấy chữ từ lớp chữ ẩn nếu có, không thì OCR quanh điểm bấm
        words = [
            {"text": w[4], "x0": w[0], "top": w[1], "x1": w[2], "bottom": w[3]}
            for w in page.get_text("words")
        ]
        words = [w for w in words if abs((w["top"] + w["bottom"]) / 2 - y) < 30]
        if not words and ocr_ready:
            zoom = 300 / 72
            clip = pymupdf.Rect(page.rect.x0, y - 25, page.rect.x1, y + 25) & page.rect
            pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, colorspace=pymupdf.csGRAY)
            img = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width)
            for wd in tesseract_words(clean_image(img), 6, min_conf=30):
                a, b, c, d = wd["px"]
                words.append({"text": wd["text"], "x0": clip.x0 + a / zoom, "top": clip.y0 + b / zoom,
                              "x1": clip.x0 + c / zoom, "bottom": clip.y0 + d / zoom})
        if not words:
            return None
        lines = group_lines(words)
        best = None
        for l in lines:
            for seg in l["segments"]:
                x0 = min(w["x0"] for w in seg) - 2
                x1 = max(w["x1"] for w in seg) + 2
                top = min(w["top"] for w in seg) - 2
                bottom = max(w["bottom"] for w in seg) + 2
                if x0 <= x <= x1 and top <= y <= bottom:
                    best = seg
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

        # Đo góc nghiêng tổng thể của trang scan
        page_pix = page.get_pixmap(matrix=pymupdf.Matrix(100 / 72, 100 / 72), colorspace=pymupdf.csGRAY)
        page_pil = Image.frombytes("L", (page_pix.width, page_pix.height), page_pix.samples)
        skew = estimate_skew(page_pil)

        text = " ".join(w["text"] for w in best)
        ink = lum < (lum.max() + lum.min()) / 2
        inner = ink[max(pad_y - 3, 0):pad_y + int(r.height * zoom) + 3, max(pad_x - 3, 0):pad_x + int(r.width * zoom) + 3]
        cols, rows = np.nonzero(inner.any(axis=0))[0], np.nonzero(inner.any(axis=1))[0]
        ref_font, _ = system_font("serif", False, False)
        unit = ref_font.text_length(text, fontsize=1)
        if len(cols) and len(rows) and unit > 0:
            ox0 = max(pad_x - 3, 0)
            ink_x0 = ring.x0 + (ox0 + cols[0]) / zoom
            ink_w = (cols[-1] - cols[0] + 1) / zoom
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
            "mode": "scan", "page": page_no, "bbox": bbox, "origin": origin,
            "text": text, "font": "", "size": size,
            "color": tuple(float(v) for v in fg), "bg": tuple(float(v) for v in bg),
            "bold": False, "italic": False, "family": "serif", "skew": skew,
        }
    finally:
        doc.close()


def apply_text_edit(pdf_bytes, target, new_text, size=None, family=None, bold=None, italic=None,
                    align="auto", scan_blur=None, scan_jpeg=88):
    """Thay đoạn chữ. Trả về (bytes mới, thông báo font đã dùng)."""
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    page = doc[target["page"] - 1]
    r = pymupdf.Rect(target["bbox"])
    size = float(size or target["size"])
    family = family or target["family"]
    bold = target["bold"] if bold is None else bold
    italic = target["italic"] if italic is None else italic
    ox, oy = target["origin"]

    # 1) Xoá chữ cũ (xoá thật, không chỉ che) mà không đụng tới ảnh và đường kẻ
    if target["mode"] == "vector":
        band = pymupdf.Rect(r.x0 + 0.3, oy - target["size"] * 0.65, r.x1 - 0.3, oy - target["size"] * 0.1)
        page.add_redact_annot(band, fill=False)
    else:
        page.add_redact_annot(r, fill=False)  # lớp chữ ẩn (nếu có)
    kwargs = {"images": _flag("PDF_REDACT_IMAGE_NONE")}
    if hasattr(pymupdf, "PDF_REDACT_LINE_ART_NONE"):
        kwargs["graphics"] = pymupdf.PDF_REDACT_LINE_ART_NONE
    page.apply_redactions(**kwargs)

    if not new_text.strip():
        if target["mode"] == "scan":
            work_rect, patch_png, _ = _render_scan_patch(
                page, r, "", ox, oy, 0, None, size, target["color"],
                blur_override=scan_blur, jpeg_quality=scan_jpeg, skew_angle=target.get("skew", 0.0),
            )
            page.insert_image(work_rect, stream=patch_png, overlay=True)
        out = doc.tobytes(garbage=3, deflate=True)
        doc.close()
        return out, "Đã xoá chữ"

    # 2) Chọn font: font gốc nhúng trong file nếu đủ ký tự, không thì font hệ thống cùng họ
    font, used = None, ""
    if target["mode"] == "vector" and family == target["family"] and bold == target["bold"] and italic == target["italic"]:
        font = embedded_font(doc, page, target["font"], new_text)
        if font:
            used = f"font gốc trong file ({target['font'].split('+')[-1]})"
    if font is None:
        font, name = system_font(family, bold, italic)
        used = f"font {name.rsplit('.', 1)[0]}"

    # 3) Cỡ chữ: thu nhỏ nếu chữ mới dài hơn chỗ trống (tối đa còn 75%)
    width = font.text_length(new_text, fontsize=size)
    avail = r.width
    if target["mode"] == "vector":
        spans, _ = _visible_spans(page)
        right_limit = min([s["bbox"][0] for s in spans if s["bbox"][0] >= r.x1 - 0.5 and abs(s["origin"][1] - oy) < 2]
                          + [page.rect.x1 - 15])
        avail = max(r.width, right_limit - r.x0 - 2)
    if width > avail:
        size = max(size * 0.75, size * avail / width)
        width = font.text_length(new_text, fontsize=size)

    is_number = bool(re.fullmatch(r"[\d.,\s()%-]+", target["text"].strip()))
    centered = abs((r.x0 + r.x1) / 2 - page.rect.width / 2) < 4 and r.x0 > page.rect.width * 0.2
    if align == "auto" and centered:
        align = "center"
    if align == "right" or (align == "auto" and is_number):
        x = r.x1 - width
    elif align == "center":
        x = (r.x0 + r.x1) / 2 - width / 2
    else:
        x = ox

    # 4) Ghi chữ: vector cho PDF thường, raster hòa trộn cho trang scan
    if target["mode"] == "scan":
        font_path = system_font_path(family, bold, italic)
        work_rect, patch_png, used_blur = _render_scan_patch(
            page, r, new_text, x, oy, width, font_path, size, target["color"],
            blur_override=scan_blur, jpeg_quality=scan_jpeg, skew_angle=target.get("skew", 0.0),
        )
        page.insert_image(work_rect, stream=patch_png, overlay=True)
        out = doc.tobytes(garbage=3, deflate=True)
        doc.close()
        return out, f"Đã sửa (hòa trộn scan, độ mờ {used_blur:.2f}px) bằng {used}, cỡ {size:.1f}"

    tw = pymupdf.TextWriter(page.rect)
    tw.append((x, oy), new_text, font=font, fontsize=size)
    tw.write_text(page, color=target["color"])
    out = doc.tobytes(garbage=3, deflate=True)
    doc.close()
    return out, f"Đã sửa bằng {used}, cỡ {size:.1f}"


# ---------------------------------------------------------------------------
# Trang: xoay, xoá, sắp xếp, tách, ghép
# ---------------------------------------------------------------------------
def parse_order(text, total):
    """'3,1,2-4' -> [3,1,2,3,4] giữ nguyên thứ tự người dùng nhập."""
    out = []
    for part in text.replace(" ", "").split(","):
        if not part:
            continue
        if "-" in part:
            a, b = (int(v) for v in part.split("-", 1))
            out.extend(range(a, b + 1) if a <= b else range(a, b - 1, -1))
        else:
            out.append(int(part))
    bad = [p for p in out if not 1 <= p <= total]
    if bad:
        raise ValueError(f"Trang không tồn tại: {bad}")
    return out


def _doc(b):
    return pymupdf.open(stream=b, filetype="pdf")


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


def merge_pdfs(items):
    out = pymupdf.open()
    for data in items:
        src = _doc(data)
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
        page.insert_image(rect, stream=png, keep_proportion=True, overlay=True, rotate=(-page.rotation) % 360)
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
    uploaded = st.file_uploader("Tải lên file PDF", type=["pdf"], key="excel_up")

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
    mode_short = c1.radio("Kiểu chuyển đổi", ["Giữ bố cục", "Chỉ lấy bảng"], horizontal=True, key="basic_mode")
    mode = MODE_LAYOUT if mode_short == "Giữ bố cục" else MODE_TABLE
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
            one_sheet_per_page = st.checkbox("Mỗi trang PDF một sheet (kiểu bố cục)", value=True, key="basic_one_sheet")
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
                pdf_bytes = normalize_pdf_like_chrome(raw_hash, raw_bytes, norm_mode)
                file_hash = hashlib.md5(pdf_bytes).hexdigest()
            else:
                pdf_bytes, file_hash = raw_bytes, raw_hash

            page_results = process_pages(
                pdf_bytes, file_hash, pages, use_text_strategy, use_ocr, drop_stamps, bool(clean_scan and use_ocr), on_progress
            )
            progress.progress(1.0, text="Đang tạo file Excel...")
            base = uploaded.name.rsplit(".", 1)[0]
            has_content = any(d["words"] for _, d in page_results)
            if mode == MODE_LAYOUT:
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
            result.update(engine=ENGINE_BASIC, name=uploaded.name, file=base + ".xlsx", scanned=n_ocr)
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
            if result["mode"] == MODE_LAYOUT:
                st.success(f"Đã chuyển {result['pages']} trang (tìm thấy {result['n_tables']} bảng), giữ nguyên bố cục.")
            else:
                total_rows = sum(len(d) for _, d in result["tables"])
                st.success(f"Đã tìm thấy {len(result['tables'])} bảng, tổng {total_rows} dòng.")
            if result.get("scanned"):
                st.caption("⚠️ Có trang là ảnh scan — chữ được nhận dạng tự động, hãy dò lại các con số quan trọng.")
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
    ed["history"].append(ed["bytes"])
    ed["history"] = ed["history"][-MAX_UNDO:]
    ed["bytes"] = new_bytes
    ed["target"] = None
    ed["stamp_pos"] = None
    ed["ver"] += 1
    st.session_state["ed_msg"] = msg


@st.cache_data(show_spinner=False, max_entries=8)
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


def ui_edit_text(b, page_no, zoom, doc_hash, disp_w=None):
    ed = ed_state()
    st.caption("Bấm vào dòng chữ cần sửa trên trang. Chữ mới sẽ được viết đúng chỗ, cùng cỡ, cùng kiểu chữ, cùng màu.")
    col_ratio = [4, 2] if (disp_w or 0) >= 850 else [3, 2]
    left, right = st.columns(col_ratio)
    target = ed["target"] if ed["target"] and ed["target"]["page"] == page_no else None
    with left:
        img = cached_render(doc_hash, page_no, zoom, b, tuple(target["bbox"]) if target else None)
        pt = clicked_point(img, f"txt_{page_no}_{ed['ver']}_{disp_w or 'auto'}", b, page_no, width=disp_w)
        if pt:
            _, (rx, ry) = pt
            with st.spinner("Đang tìm chữ..."):
                found = find_target(b, page_no, rx, ry, OCR_READY)
            if found:
                ed["target"] = found
            else:
                ed["target"] = None
                st.session_state["ed_msg"] = "⚠️ Không thấy chữ ở chỗ vừa bấm. Hãy bấm đúng vào giữa dòng chữ."
            st.rerun()
    with right:
        if not target:
            st.info("👈 Bấm vào một dòng chữ trên trang để sửa.")
            return
        style = ("đậm " if target["bold"] else "") + ("nghiêng " if target["italic"] else "")
        if target["mode"] == "vector":
            st.markdown(f"**Đang sửa:** font `{target['font'].split('+')[-1]}`, cỡ **{target['size']}**, {style or 'thường'}")
        else:
            st.markdown(f"**Đang sửa (trang scan):** cỡ ước lượng **{target['size']}** — chữ mới tự hòa trộn nền giấy, độ mờ và nhiễu scan")
        key = f"{page_no}_{target['bbox']}"
        new_text = st.text_area("Nội dung mới", value=target["text"], key=f"new_{key}", height=90)
        with st.expander("Tùy chỉnh kiểu chữ (thường không cần)"):
            size = st.number_input("Cỡ chữ", 4.0, 72.0, float(target["size"]), 0.25, key=f"sz_{key}")
            fam_opt = st.selectbox("Kiểu chữ", ["Giữ như cũ", "Có chân (Times New Roman)", "Không chân (Arial)"], key=f"fam_{key}")
            c1, c2 = st.columns(2)
            bold = c1.checkbox("Đậm", value=target["bold"], key=f"b_{key}")
            italic = c2.checkbox("Nghiêng", value=target["italic"], key=f"i_{key}")
            align = st.selectbox("Căn lề", ["Tự động", "Trái", "Giữa", "Phải"], key=f"al_{key}")
            scan_blur, scan_jpeg = None, 88
            if target["mode"] == "scan":
                auto_blur = st.checkbox("Tự đo độ mờ theo bản scan", value=True, key=f"ab_{key}")
                if not auto_blur:
                    scan_blur = st.slider("Độ mờ chữ (px)", 0.0, 1.5, 0.3, 0.05, key=f"sb_{key}")
                scan_jpeg = st.slider("Chất lượng nén JPEG (thấp hơn = giống scan mờ hơn)", 50, 98, 88, 1, key=f"sj_{key}")
        fam = {"Giữ như cũ": None, "Có chân (Times New Roman)": "serif", "Không chân (Arial)": "sans"}[fam_opt]
        al = {"Tự động": "auto", "Trái": "left", "Giữa": "center", "Phải": "right"}[align]
        c1, c2, c3 = st.columns(3)
        if c1.button("✅ Áp dụng", type="primary", width="stretch", key=f"ok_{key}"):
            with st.spinner("Đang sửa..."):
                new_b, msg = apply_text_edit(
                    b, target, new_text, size=size, family=fam, bold=bold, italic=italic,
                    align=al, scan_blur=scan_blur, scan_jpeg=scan_jpeg,
                )
            ed_commit(new_b, "✅ " + msg)
            st.rerun()
        if c2.button("🗑️ Xoá chữ", width="stretch", key=f"del_{key}"):
            new_b, msg = apply_text_edit(b, target, "", scan_blur=scan_blur, scan_jpeg=scan_jpeg)
            ed_commit(new_b, "🗑️ " + msg)
            st.rerun()
        if c3.button("Bỏ chọn", width="stretch", key=f"cancel_{key}"):
            ed["target"] = None
            st.rerun()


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


@st.cache_data(show_spinner=False, max_entries=3)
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


def ui_pages(b, n, doc_hash):
    st.caption("Nhập số trang cần thao tác, ví dụ `1, 3-5`. Để trống = tất cả trang.")
    c1, c2 = st.columns([2, 3])
    with c1:
        sel_text = st.text_input("Trang", "", key="pg_sel")
        try:
            sel = parse_page_range(sel_text, n) if sel_text.strip() else list(range(1, n + 1))
        except ValueError:
            st.error("Số trang không hợp lệ.")
            return
        r1, r2, r3 = st.columns(3)
        if r1.button("↻ Phải 90°", width="stretch"):
            ed_commit(rotate_pages(b, sel, 90), f"Đã xoay {len(sel)} trang")
            st.rerun()
        if r2.button("↺ Trái 90°", width="stretch"):
            ed_commit(rotate_pages(b, sel, -90), f"Đã xoay {len(sel)} trang")
            st.rerun()
        if r3.button("⟳ 180°", width="stretch"):
            ed_commit(rotate_pages(b, sel, 180), f"Đã xoay {len(sel)} trang")
            st.rerun()
        if st.button("🗑️ Xoá các trang đã chọn", width="stretch", disabled=not sel_text.strip()):
            try:
                ed_commit(delete_pages(b, sel), f"Đã xoá trang {sel_text}")
                st.rerun()
            except ValueError as e:
                st.error(str(e))
        if sel_text.strip():
            st.download_button("📤 Tách các trang đã chọn ra file mới", extract_pages(b, sel),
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
            try:
                pages = parse_page_range(txt, n) if txt.strip() else list(range(1, n + 1))
            except ValueError:
                st.error("Số trang không hợp lệ.")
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
    up = st.file_uploader("Tải lên file PDF cần sửa", type=["pdf"], key="edit_up")
    if up is not None:
        src = hashlib.md5(up.getvalue()).hexdigest()
        if ed["src"] != src:
            ed.update(bytes=up.getvalue(), name=up.name, src=src, history=[], target=None, stamp_pos=None, ver=ed["ver"] + 1)
    if not ed["bytes"]:
        st.info("Tải file PDF lên để sửa chữ, xoay/xoá/sắp xếp trang, chèn chữ ký và con dấu.")
        return
    b = ed["bytes"]
    try:
        n = page_count(b)
    except Exception:
        st.error("Không mở được file PDF này (có thể bị hỏng hoặc có mật khẩu).")
        return
    doc_hash = hashlib.md5(b).hexdigest()

    c1, c2, c3, c4 = st.columns([2, 2, 2, 3])
    page_no = c1.number_input(f"Trang (1–{n})", 1, n, min(st.session_state.get("ed_page", 1), n), key="ed_page")
    scale_pct = c2.slider("Cỡ hiển thị (%)", 50, 200, 100, 10, key="ed_zoom_pct")
    disp_w = int(round(640 * scale_pct / 100))
    # Gom mức render để tiết kiệm RAM cache trên Cloud mà vẫn rõ nét khi phóng to
    zoom = 1.0 if scale_pct <= 80 else (1.4 if scale_pct <= 130 else 2.0)
    if c3.button("↩️ Hoàn tác", disabled=not ed["history"], width="stretch"):
        ed["bytes"] = ed["history"].pop()
        ed["target"], ed["stamp_pos"] = None, None
        ed["ver"] += 1
        st.session_state["ed_msg"] = "↩️ Đã hoàn tác"
        st.rerun()
    base = ed["name"].rsplit(".", 1)[0]
    c4.download_button("⬇️ Tải PDF đã sửa", b, file_name=f"{base}_da_sua.pdf", mime="application/pdf",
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
def ui_merge_split():
    if not PYMUPDF:
        st.error("Cần cài thêm thư viện. Mở Terminal và chạy:")
        st.code("python3 -m pip install pymupdf streamlit-image-coordinates")
        return
    st.subheader("🔗 Ghép nhiều file thành một")
    files = st.file_uploader("Chọn các file PDF hoặc ảnh (JPG, PNG)", type=["pdf", "png", "jpg", "jpeg"],
                             accept_multiple_files=True, key="merge_up")
    if files:
        rows = []
        for i, f in enumerate(files, start=1):
            try:
                pages = page_count(file_to_pdf_bytes(f.getvalue(), f.name))
            except Exception:
                pages = "lỗi"
            rows.append({"Thứ tự": i, "Tên file": f.name, "Số trang": pages})
        table = st.data_editor(pd.DataFrame(rows), hide_index=True, width="stretch",
                               disabled=["Tên file", "Số trang"], key="merge_order")
        if st.button("🔗 Ghép file", type="primary"):
            try:
                order = table.sort_values("Thứ tự").index.tolist()
                merged = merge_pdfs([file_to_pdf_bytes(files[i].getvalue(), files[i].name) for i in order])
                st.session_state["merged"] = merged
            except Exception as e:
                st.error(f"Không ghép được: {e}")
        if st.session_state.get("merged"):
            m = st.session_state["merged"]
            c1, c2 = st.columns(2)
            c1.download_button(f"⬇️ Tải file đã ghép ({page_count(m)} trang)", m, file_name="file_da_ghep.pdf",
                               mime="application/pdf", type="primary", width="stretch")
            if c2.button("✏️ Mở file này để sửa tiếp", width="stretch"):
                ed = ed_state()
                ed.update(bytes=m, name="file_da_ghep.pdf", src="merged", history=[], target=None, stamp_pos=None,
                          ver=ed["ver"] + 1)
                st.success("Đã mở trong tab **Sửa PDF**.")

    st.divider()
    st.subheader("✂️ Tách file")
    f = st.file_uploader("Chọn file PDF cần tách", type=["pdf"], key="split_up")
    if f:
        b = f.getvalue()
        try:
            n = page_count(b)
        except Exception:
            st.error("Không mở được file PDF này (có thể bị hỏng hoặc có mật khẩu).")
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
    for raw_r in rows:
        nr = _normalize_row_width(raw_r, len(cols))
        norm_rows.append(nr)
        for c_idx, val in enumerate(nr, start=1):
            cell = ws.cell(row=r_cursor, column=c_idx)
            num, fmt = parse_number(val, number_style)
            if num is not None:
                cell.value = num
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
