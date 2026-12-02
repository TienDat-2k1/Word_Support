"""Chẩn đoán runtime bằng dữ liệu tổng hợp trong thư mục tạm."""
import json
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from openpyxl import load_workbook

from src.services.backup_service import create_backup, preview_backup, restore_backup
from src.services.import_service import export_sample_xlsx, read_table
from src.services.storage_service import Store
from src.services.word_service import fill_document
from src.utils.file_utils import write_lock


def _storage(work):
    path = work / "data.json"
    store = Store(path)
    record = {"name": "Kiểm tra", "values": {"Tên": "Kiểm tra"}}
    store.save_record(record)
    with write_lock(path):
        try:
            Store(path).save_record({"name": "Khóa", "values": {}})
        except OSError:
            locked = True
        else:
            locked = False
    archive = create_backup(work, work / "diagnostics.wsbackup")
    restored = restore_backup(archive, work / "restored", preview_backup(archive))
    persisted = Store(restored / path.name).records == Store(path).records == [record]
    return {"storage": persisted, "write_lock": locked}


def _documents(work):
    doc = Document()
    doc.add_paragraph().add_run("{{Tên}}").bold = True
    word = work / "diagnostics.docx"
    fill_document(doc, {"Tên": "Kiểm tra"}, word)
    paragraph = Document(word).paragraphs[0]
    excel = work / "diagnostics.xlsx"
    export_sample_xlsx(excel, ["Tên"])
    book = load_workbook(excel)
    try:
        book.active.append(["Kiểm tra", "00001"])
        book.save(excel)
    finally:
        book.close()
    table = read_table(excel)
    return {"word": paragraph.text == "Kiểm tra" and paragraph.runs[0].bold is True,
            "xlsx": "00001" in table.rows[-1]}


def write_diagnostics(path, window, app, created_templates):
    """Chỉ báo cáo số lượng, trạng thái và kết quả kiểm tra tổng hợp."""
    from src.config import BASE_DIR, FROZEN, TEMPLATE_DIR

    result = {
        "frozen": FROZEN,
        "platform": app.platformName(),
        "created_templates": created_templates,
        "catalog_loaded": window.catalog_loaded,
        "templates": len(window.reports),
        "readable_templates": sum(report.readable for report in window.reports.values()),
        "template_fields": sum(len(report.fields) for report in window.reports.values()),
        "records": len(window.store.records),
        "data_error": bool(window.store.load_error),
        "templates_adjacent": TEMPLATE_DIR.parent == BASE_DIR,
    }
    with TemporaryDirectory(prefix="word-support-diagnostics-") as temporary:
        work = Path(temporary)
        result.update(_storage(work))
        result.update(_documents(work))
    with path.open("x", encoding="utf-8") as stream:
        json.dump(result, stream, ensure_ascii=False, indent=2)
    return all(result[key] for key in ("catalog_loaded", "storage", "write_lock", "word", "xlsx"))
