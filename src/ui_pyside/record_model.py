"""Danh sách hồ sơ Qt với bộ lọc và ánh xạ về thứ tự trong kho."""
from PySide6.QtCore import QAbstractListModel, QModelIndex, Qt

from src.ui_pyside.icons import icon
from src.utils.text_utils import fold


class RecordNames(QAbstractListModel):
    def __init__(self, parent):
        super().__init__(parent)
        self._records = []
        self._ordered = range(0)
        self._visible = range(0)
        self._query = ""
        self._linked = None
        self._order = "stored"

    def refresh(self, records, label=None, search_label=None):
        previous = {name: key for name, key, _, _ in self._records}
        entries = []
        for record in records:
            name = record["name"] if label is None else label(record)
            key = previous.get(name)
            key = fold(name) if key is None else key
            search = f"{key} {fold(search_label(record))}" if search_label is not None else key
            entries.append((name, key, bool(record.get("xlsx_source")), search))
        if entries == self._records:
            return
        self.beginResetModel()
        self._records = entries
        self._update_order()
        self._visible = self._matching_rows()
        self.endResetModel()

    def filter(self, query, linked):
        self._query = fold(query.strip())
        self._linked = linked
        self._update_visible()

    def sort_by(self, order):
        self._order = order
        self._update_order()
        self._update_visible()

    def _update_order(self):
        self._ordered = range(len(self._records))
        if self._order == "newest":
            self._ordered = self._ordered[::-1]
        elif self._order != "stored":
            self._ordered = sorted(self._ordered, key=lambda row: self._records[row][1],
                                   reverse=self._order == "descending")

    def _matching_rows(self):
        query, linked = self._query, self._linked
        if not query and linked is None:
            return self._ordered
        if linked is None:
            return [row for row in self._ordered if query in self._records[row][3]]
        return [row for row in self._ordered if query in self._records[row][3]
                and self._records[row][2] == linked]

    def _update_visible(self):
        visible = self._matching_rows()
        if visible != self._visible:
            self.beginResetModel()
            self._visible = visible
            self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._visible)

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if index.isValid() and role == Qt.ItemDataRole.DisplayRole:
            return self._records[self.source_row(index)][0]
        if index.isValid() and role == Qt.ItemDataRole.DecorationRole:
            return icon("file")
        return None

    def source_row(self, index):
        return self._visible[index.row()]

    def index_for_record(self, row):
        try:
            return self.index(self._visible.index(row), 0)
        except ValueError:
            return QModelIndex()
