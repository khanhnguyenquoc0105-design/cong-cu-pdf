"""Kho mẫu chữ số OCR dùng chung giữa các lần chạy trên cùng máy."""
from contextlib import closing
from pathlib import Path
import os
import sqlite3

import numpy as np

from vietnamese_ocr import LetterStore


class DigitStore:
    def __init__(self, path):
        self.path = Path(path)
        self.letters = LetterStore(self)
        self.error = None

    def _open(self):
        self.path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
        db = sqlite3.connect(self.path, timeout=3)
        try:
            db.execute("""CREATE TABLE IF NOT EXISTS digits_v1 (
                shape BLOB PRIMARY KEY NOT NULL CHECK(length(shape)=386),
                label INTEGER NOT NULL CHECK(label BETWEEN -1 AND 9)
            )""")
        except sqlite3.Error:
            db.close()
            raise
        return db

    @staticmethod
    def _encode(glyph):
        # 16 × 24 mức xám + tỉ lệ rộng/cao. Không lưu vị trí, từ hay nguồn PDF.
        pixels = np.rint(glyph[1].clip(0, 1) * 255).astype(np.uint8)
        return pixels.tobytes() + round(glyph[2] * 1000).to_bytes(2, "little")

    def remember(self, samples):
        rows = set()
        for glyphs, text in samples:
            if len(glyphs) != len(text):
                continue
            for g, ch in zip(glyphs, text):
                if g[0] == "d" and ch in "0123456789":
                    rows.add((self._encode(g), int(ch)))
        if not rows:
            return
        try:
            with closing(self._open()) as db, db:
                # Không dùng mẫu có cùng nét nhưng đã nhận hai nhãn khác nhau.
                db.executemany("""INSERT INTO digits_v1(shape, label) VALUES (?, ?)
                    ON CONFLICT(shape) DO UPDATE SET label=-1
                    WHERE label != excluded.label""", sorted(rows))
                for label in {-1, *(label for _, label in rows)}:
                    db.execute("""DELETE FROM digits_v1 WHERE rowid IN (
                        SELECT rowid FROM digits_v1 WHERE label=?
                        ORDER BY rowid DESC LIMIT -1 OFFSET 200)""", (label,))
            self.error = None
        except (OSError, sqlite3.Error) as exc:
            self.error = str(exc)

    def counts(self):
        try:
            if not self.path.exists():
                return {}
            with closing(self._open()) as db:
                return dict(db.execute("SELECT label, count(*) FROM digits_v1 WHERE label>=0 GROUP BY label"))
        except (OSError, sqlite3.Error) as exc:
            self.error = str(exc)
            return {}

    def load(self):
        bank = {}
        try:
            if not self.path.exists():
                return bank
            with closing(self._open()) as db:
                for blob, label in db.execute("SELECT shape, label FROM digits_v1 WHERE label>=0"):
                    pixels = np.frombuffer(blob, np.uint8, count=384).astype(np.float32) / 255
                    aspect = int.from_bytes(blob[-2:], "little") / 1000
                    bank.setdefault(str(label), []).append(np.append(pixels, 4 * aspect))
        except (OSError, sqlite3.Error) as exc:
            self.error = str(exc)
            return {}
        return {label: np.stack(rows) for label, rows in bank.items()}


def match_digits(glyphs, bank):
    """Chỉ nhận khi từng nét đủ gần và tách biệt với chữ số đứng thứ hai."""
    if not bank:
        return ""
    result = []
    for g in glyphs:
        if g[0] != "d":
            result.append(g[0])
            continue
        v = np.append(g[1].ravel(), 4 * g[2])
        distances = sorted((float(np.min(((rows - v) ** 2).sum(axis=1))), ch)
                           for ch, rows in bank.items())
        best, ch = distances[0]
        # Khi kho chưa có đủ 10 số chỉ cho phép gần như trùng khít.
        if best > (12 if len(bank) == 10 else 1.5):
            return ""
        if len(distances) > 1 and distances[1][0] < max(best * 2, 3):
            return ""
        result.append(ch)
    return "".join(result)


DIGITS = DigitStore(os.environ.get("PDF_TOOL_OCR_DB",
                    Path(__file__).resolve().parent / ".ocr_data" / "digits.sqlite3"))
