"""Nhớ mail nào của Mail Merge đã được gửi, để không gửi trùng.

File:  %APPDATA%\\PersonalToolbox\\mail_merge_sent.json — {mã băm: thời điểm gửi}.
Chỉ có mã băm và thời điểm, không có tên hay email.
"""
import datetime
import hashlib
import json
import os
import threading
import time

_KEEP = datetime.timedelta(days=366)    # xóa mục cũ hơn 12 tháng


def default_path():
    base = os.environ.get("APPDATA") or os.path.join(
        os.path.expanduser("~"), ".config")
    return os.path.join(base, "PersonalToolbox", "mail_merge_sent.json")


def norm_path(path):
    """Dạng so khớp của đường dẫn (Windows không phân biệt hoa thường)."""
    return os.path.normcase(os.path.abspath(path))


def send_id(word, email, pdf, pdf_stat):
    """Mã nhận diện một lần gửi. PDF bị thay (dù cùng tên) thì mã cũng đổi."""
    facts = [norm_path(word), email.strip().casefold(), norm_path(pdf),
             pdf_stat.st_mtime_ns, pdf_stat.st_size]
    return hashlib.sha256(json.dumps(facts).encode("utf-8")).hexdigest()


class SentHistory:
    """Đọc lại file ở mỗi thao tác, nên mở hai cửa sổ app cũng không ghi đè nhau."""

    def __init__(self, path=None):
        self._path = path or default_path()
        self._lock = threading.Lock()
        # Mail đã gửi mà ghi file bị lỗi: vẫn nhớ trong phiên này, lần ghi sau ghi bù.
        self._unsaved = {}
        self._broken = ""

    def _read(self):
        """{mã: datetime}. File hỏng thì đổi tên giữ lại rồi coi như chưa có gì;
        file không đọc được (bị khóa, mất quyền) thì ném OSError, để không ghi đè
        mất lịch sử."""
        try:
            with open(self._path, encoding="utf-8") as fh:
                raw = fh.read()
        except FileNotFoundError:
            return {}
        except UnicodeDecodeError:
            return self._set_aside()
        try:
            entries = {str(key): datetime.datetime.fromisoformat(value)
                       for key, value in json.loads(raw).items()}
            limit = datetime.datetime.now() - _KEEP
            return {key: when for key, when in entries.items() if when >= limit}
        except (ValueError, TypeError, AttributeError):
            return self._set_aside()

    def _set_aside(self):
        kept = f"{self._path}.broken-{datetime.datetime.now():%Y%m%d-%H%M%S}"
        os.replace(self._path, kept)
        self._broken = kept
        return {}

    def _write(self, entries):
        os.makedirs(os.path.dirname(self._path), exist_ok=True)
        temp = self._path + ".tmp"
        with open(temp, "w", encoding="utf-8") as fh:
            json.dump({key: when.isoformat(timespec="seconds")
                       for key, when in entries.items()}, fh, indent=0)
            fh.flush()
            os.fsync(fh.fileno())
        for attempt in range(3):
            try:
                os.replace(temp, self._path)
                return
            except PermissionError:     # phần mềm diệt virus hay giữ file trong chốc lát
                if attempt == 2:
                    raise
                time.sleep(0.2)

    def take_broken(self):
        """Đường dẫn bản lịch sử hỏng vừa được giữ lại (chỉ trả một lần), hoặc ""."""
        with self._lock:
            kept, self._broken = self._broken, ""
            return kept

    def entries(self):
        """{mã: thời điểm gửi}. Ném OSError khi không đọc được file."""
        with self._lock:
            return {**self._read(), **self._unsaved}

    def unsaved(self):
        with self._lock:
            return dict(self._unsaved)

    def add(self, key, when):
        """Ghi ngay một mail đã gửi. Ném OSError khi không ghi được."""
        with self._lock:
            self._unsaved[key] = when
            self._write({**self._read(), **self._unsaved})
            self._unsaved.clear()

    def remove(self, keys):
        with self._lock:
            keys = set(keys)
            entries = {**self._read(), **self._unsaved}
            self._write({k: w for k, w in entries.items() if k not in keys})
            self._unsaved.clear()
