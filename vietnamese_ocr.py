"""Đối chiếu từng nguyên âm tiếng Việt và đ/Đ với các mẫu cục bộ."""
from contextlib import closing
import sqlite3
from unicodedata import normalize

import numpy as np
from PIL import Image


_GROUPS = ("aàáảãạăằắẳẵặâầấẩẫậ", "eèéẻẽẹêềếểễệ", "iìíỉĩị",
           "oòóỏõọôồốổỗộơờớởỡợ", "uùúủũụưừứửữự", "yỳýỷỹỵ", "dđ")
BASE = {ch: group[0] for chars in _GROUPS for group in (chars, chars.upper()) for ch in group}


def _plain(text):
    return "".join(BASE.get(c, c) for c in text)


def _shape(mask):
    ys = np.flatnonzero(mask.any(axis=1))
    if len(ys) < 10 or mask.shape[1] < 3:
        return None
    glyph = mask[ys[0]:ys[-1]+1]
    ratio = glyph.shape[1] / glyph.shape[0]
    if not 0.07 < ratio < 1.55:
        return None
    # Giữ cả vùng dấu trên, dưới và móc bên phải. Lưu thêm tỉ lệ trước khi co.
    pixels = Image.fromarray(glyph.astype(np.uint8)*255).resize((24, 36), Image.Resampling.BOX)
    return pixels.tobytes() + round(1000*ratio).to_bytes(2, "little")


def split_letters(image, word):
    text = normalize("NFC", word["text"])
    if not text.isalpha() or not any(c in BASE for c in text):
        return {}
    x, y, r, b = (max(0, round(v)) for v in word["px"])
    mask = image[y:b, x:r] < 140
    if not mask.size or mask.shape[0] < 12:
        return {}
    cols = np.flatnonzero(mask.any(axis=0))
    groups = np.split(cols, np.flatnonzero(np.diff(cols) > 1)+1)
    # Nét đứng và nét cong của h, n... thường bị tách khi scan mờ.
    # Chỉ nối hai mảnh hẹp, gần nhau và có tổng bề ngang cỡ một chữ.
    height = mask.shape[0]
    while len(groups) > len(text):
        options = [(right[0]-left[-1], right[-1]-left[0], i)
                   for i, (left, right) in enumerate(zip(groups, groups[1:]))
                   if right[0]-left[-1] <= max(3, height*0.08)
                   and right[-1]-left[0] < height*0.67
                   and min(len(left), len(right)) <= height*0.24]
        if not options:
            return {}
        _, _, k = min(options)
        groups[k:k+2] = [np.concatenate(groups[k:k+2])]
    if len(groups) != len(text) or not cols.size:
        return {}
    result = {}
    for i, (ch, g) in enumerate(zip(text, groups)):
        if ch in BASE:
            feature = _shape(mask[:, g[0]:g[-1]+1])
            if feature:
                result[i] = feature
    return result


def _vector(blob):
    pixels = np.frombuffer(blob, np.uint8, count=864).astype(np.float32)/255
    return np.append(pixels, np.float32(int.from_bytes(blob[-2:], "little")/100))


class LetterStore:
    def __init__(self, digits):
        self.db = digits
        self.error = None

    def _open(self):
        db = self.db._open()
        try:
            db.execute("""CREATE TABLE IF NOT EXISTS vietnamese_v1 (
                shape BLOB PRIMARY KEY NOT NULL CHECK(length(shape)=866),
                label TEXT NOT NULL CHECK(length(label)<=1),
                confirmed INTEGER NOT NULL CHECK(confirmed IN (0,1)))""")
        except sqlite3.Error:
            db.close()
            raise
        return db

    def remember(self, samples, confirmed=False):
        rows = {(shape, label, int(confirmed)) for shape, label in samples if label in BASE}
        if not rows:
            return False
        try:
            with closing(self._open()) as db, db:
                # Nhãn rỗng cách ly mẫu mâu thuẫn. Xác nhận thủ công ưu tiên hơn OCR.
                db.executemany("""INSERT INTO vietnamese_v1 VALUES (?,?,?)
                    ON CONFLICT(shape) DO UPDATE SET
                    label=CASE WHEN excluded.confirmed=1 THEN excluded.label ELSE '' END,
                    confirmed=excluded.confirmed
                    WHERE excluded.confirmed=1 OR
                          (confirmed=0 AND label!=excluded.label)""", sorted(rows))
                for label in {""} | {row[1] for row in rows}:
                    db.execute("""DELETE FROM vietnamese_v1 WHERE rowid IN (
                        SELECT rowid FROM vietnamese_v1 WHERE label=?
                        ORDER BY confirmed DESC, rowid DESC LIMIT -1 OFFSET 80)""", (label,))
            self.error = None
            return True
        except (OSError, sqlite3.Error) as exc:
            self.error = str(exc)
            return False

    def counts(self):
        try:
            if self.db.path.exists():
                with closing(self._open()) as db:
                    return dict(db.execute("SELECT label,count(*) FROM vietnamese_v1 WHERE label!='' GROUP BY label"))
        except (OSError, sqlite3.Error) as exc:
            self.error = str(exc)
        return {}

    def load(self, bases):
        if not bases or not self.db.path.exists():
            return {}
        bank = {}
        try:
            with closing(self._open()) as db:
                for blob, ch, confirmed in db.execute("SELECT * FROM vietnamese_v1 WHERE label!=''"):
                    if BASE.get(ch) in bases:
                        bank.setdefault(BASE[ch], {}).setdefault(ch, []).append((_vector(blob), confirmed))
        except (OSError, sqlite3.Error) as exc:
            self.error = str(exc)
            return {}
        return bank

    def confirm(self, original, corrected, features):
        original, corrected = (normalize("NFC", s) for s in (original, corrected))
        if _plain(original) != _plain(corrected):
            raise ValueError("Chỉ sửa dấu hoặc đổi d/đ theo bản gốc. Để đổi nội dung, dùng ô Nội dung mới.")
        if any(i not in features for i, (a, b) in enumerate(zip(original, corrected)) if a != b):
            raise ValueError("Không tách được nét chữ cần sửa. Chưa lưu mẫu.")
        return self.remember([(shape, corrected[i]) for i, shape in features.items()], confirmed=True)

    def process(self, image, words, capture=False):
        """Cập nhật các từ OCR tại chỗ, chỉ huấn luyện từ kết quả gốc chưa hiệu chỉnh."""
        features = [split_letters(image, w) for w in words]
        texts = [normalize("NFC", w["text"]) for w in words]
        bank = self.load({BASE[t[i]] for t, chars in zip(texts, features) for i in chars})
        samples = []
        for word, text, chars in zip(words, texts, features):
            if capture:
                word["letters"] = chars
            if not chars:
                continue
            result = list(text)
            confidence = word.get("conf", 0)
            for i, shape in chars.items():
                ch = text[i]
                candidate = _match(shape, bank.get(BASE[ch], {}), confidence)
                if candidate and candidate != ch:
                    result[i] = candidate
                    word["doubt"] = True
                elif confidence >= 92 and not word.get("doubt"):
                    samples.append((shape, ch))
            word["text"] = "".join(result)
        self.remember(samples)


def _match(shape, choices, confidence):
    if not choices:
        return None
    v = _vector(shape)
    scores = []
    for ch, rows in choices.items():
        distances = np.sum((np.stack([row[0] for row in rows])-v)**2, axis=1)
        idx = int(distances.argmin())
        scores.append((float(distances[idx]), ch, rows[idx][1]))
    scores.sort()
    best, label, confirmed = scores[0]
    # Không thay OCR rõ bằng dự đoán khác. Mẫu xác nhận trùng khít là ngoại lệ.
    if confidence >= 90 and not (confirmed and best < 0.01):
        return None
    limit = 1.5 if len(scores) == 1 else (14 if confirmed else 8)
    if best > limit or (len(scores)>1 and scores[1][0] < max(4, best*2)):
        return None
    return label
