"""Lưu hồ sơ, lịch sử nhập (để gợi ý), lựa chọn lần trước."""
import json
import os
import shutil

from src.config import DATA_FILE
from src.utils.text_utils import fold


class Store:
    def __init__(self, path=DATA_FILE):
        self.path = path
        self.records = []   # [{"name": str, "values": {trường: giá trị}}]
        self.history = {}   # {trường: [giá trị mới nhất ở đầu]}
        self.ticked = []    # tên file mẫu đang được tick
        self.out_dir = ""
        self.load()

    def load(self):
        if not os.path.exists(self.path):
            return
        try:
            with open(self.path, encoding="utf-8") as f:
                d = json.load(f)
        except (ValueError, OSError):
            try:  # file hỏng: giữ lại bản sao để không mất dữ liệu
                shutil.copy(self.path, self.path + ".loi")
            except OSError:
                pass
            return
        self.records = d.get("records", [])
        self.history = d.get("history", {})
        self.ticked = d.get("ticked", [])
        self.out_dir = d.get("out_dir", "")

    def save(self):
        tmp = self.path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(
                {"records": self.records, "history": self.history,
                 "ticked": self.ticked, "out_dir": self.out_dir},
                f, ensure_ascii=False, indent=2)
        os.replace(tmp, self.path)

    def add_history(self, field, value):
        value = (value or "").strip()
        if not value:
            return
        lst = self.history.setdefault(field, [])
        if value in lst:
            lst.remove(value)
        lst.insert(0, value)
        del lst[200:]

    def suggestions(self, field, text, limit=8):
        cands, seen = [], set()
        pool = list(self.history.get(field, []))
        pool += [r.get("values", {}).get(field, "") for r in self.records]
        for v in pool:
            v = (v or "").strip()
            if v and v not in seen:
                seen.add(v)
                cands.append(v)
        text = text.strip()
        t = fold(text)
        if not t:
            return cands[:limit]
        pref = [c for c in cands if fold(c).startswith(t)]
        cont = [c for c in cands if t in fold(c) and c not in pref]
        return [c for c in pref + cont if c != text][:limit]
