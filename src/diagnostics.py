"""Chẩn đoán runtime bằng dữ liệu tổng hợp trong thư mục tạm."""
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from openpyxl import load_workbook

from src.services.backup_service import create_backup, preview_backup, restore_backup
from src.services.import_service import export_sample_xlsx, read_table
from src.services.multi_record_service import RecordSource
from src.services.placeholder_service import VariableResolver
from src.services.record_export_service import export_saved_records
from src.services.storage_service import Store
from src.services.template_validation_service import check_values, inspect_document
from src.services.word_service import fill_document
from src.services.xlsx_service import prepare_xlsx_target_export, read_xlsx_target, write_xlsx_export
from src.utils.file_utils import write_lock


def _storage(work):
    path = work / "data.json"
    store = Store(path)
    record = {"name": "Kiểm tra", "values": {"Tên": "Kiểm tra"}}
    store.save_record(record)
    settings = {"CCCD": {"kind": "digits", "parameters": ["12"]}}
    store.save_template_validation("Nhóm/Mẫu.docx", ["CCCD"], settings)
    with write_lock(path):
        try:
            Store(path).save_record({"name": "Khóa", "values": {}})
        except OSError:
            locked = True
        else:
            locked = False
    archive = create_backup(work, work / "diagnostics.wsbackup")
    restored = restore_backup(archive, work / "restored", preview_backup(archive))
    restored_store = Store(restored / path.name)
    persisted = restored_store.records == Store(path).records == [record]
    sample = Document()
    sample.add_paragraph('{{CCCD | default("Chưa có")}}')
    fields = inspect_document(sample)
    rules = restored_store.active_validation().get("Nhóm/Mẫu.docx", {})
    missing = check_values(fields, {}, rules)
    invalid = check_values(fields, {"CCCD": "00012345678"}, rules)
    valid = check_values(fields, {"CCCD": "000123456789"}, rules)
    validation = (
        restored_store.validation_for("Nhóm/Mẫu.docx") == settings
        and len(missing.required_issues) == 1 and len(invalid.required_issues) == 1
        and not valid.errors and not valid.required_issues
    )
    return {"storage": persisted, "write_lock": locked, "validation": validation}


def _identifier_import(work, window):
    from openpyxl import Workbook
    from src.services.import_service import build_records, xlsx_source_mapping
    from src.ui_pyside.import_dialog import ImportDialog

    store = Store(work / "import-check.json")
    field = "Mã hồ sơ"
    for code in ("0007", "7", "0007"):
        store.save_record({"name": "Hồ sơ thử", "values": {field: code}})
    path = work / "import-check.xlsx"
    book = Workbook()
    try:
        sheet = book.active
        sheet.append([field, "Ghi chú"])
        sheet.append([7, "Đã đối chiếu"])
        sheet["A2"].number_format = "0000"
        book.save(path)
    finally:
        book.close()
    table = read_table(path)
    mapping = {0: field, 1: "Ghi chú"}
    result = build_records(table, mapping.values(), mapping)
    dialog = ImportDialog(window, result, store.records, store.revision, path.name, identifier=field)
    try:
        plan = dialog.model.plan
        if dialog.confirm.isEnabled() or plan[0].candidates != (0, 2):
            return False
        dialog.model.matcher.choose(0, 2)
        dialog.model.replan()
        if not dialog.confirm.isEnabled():
            return False
        dialog.accept()
        outcome = store.commit_import(dialog.batch, {}, (), xlsx_source_mapping(table, mapping))
    finally:
        dialog.deleteLater()
    records = Store(store.path).records
    return (outcome["updated_indices"] == [2] and "Ghi chú" not in records[0]["values"]
            and records[1]["values"][field] == "7"
            and records[2]["values"] == {field: "0007", "Ghi chú": "Đã đối chiếu"})


def _documents(work):
    doc = Document()
    paragraph = doc.add_paragraph()
    run = paragraph.add_run("{{Tên | trim | title}} · {{Ngày | longday}} · {{Tiền | moneytext}}")
    run.bold = True
    doc.sections[0].header.paragraphs[0].text = "{{Tên | trim | title}}"
    doc.sections[0].footer.paragraphs[0].text = "{{Tên | trim | title}}"
    doc.add_comment(run, "Kiểm tra")
    doc.settings.odd_and_even_pages_header_footer = False
    word = work / "diagnostics.docx"
    fill_document(doc, {"Tên": " kIỂM tRA ", "Ngày": "02/2001", "Tiền": "105"}, word)
    reopened = Document(word)
    paragraph = reopened.paragraphs[0]
    excel = work / "diagnostics.xlsx"
    export_sample_xlsx(excel, ["Tên"])
    book = load_workbook(excel)
    try:
        book.active.append(["Kiểm tra", "00001"])
        book.save(excel)
    finally:
        book.close()
    table = read_table(excel)
    store = Store(work / "data.json")
    target = read_xlsx_target(excel)
    record = {"name": "Kiểm tra", "values": {"Tên": "00002"}}
    plan = prepare_xlsx_target_export(store, target, record, {2: "Tên"}, row=2)
    write_xlsx_export(store, plan, excel, overwrite=True)
    updated = read_table(excel)
    xlsx = table.rows[-1] == ["Kiểm tra", "00001"] and updated.rows[-1] == ["Kiểm tra", "00002"]
    xlsx = xlsx and list(work.glob("*.xlsx")) == [excel]
    if os.name == "nt":
        xlsx = xlsx and not excel.with_suffix(".xlsx.lock").exists()
    all_excel = work / "all.xlsx"
    all_count = export_saved_records(store.path, all_excel)
    all_rows = read_table(all_excel)
    return {"word": (paragraph.text == "Kiểm Tra · tháng 02 năm 2001 · Một trăm lẻ năm đồng"
                     and paragraph.runs[0].bold is True
                     and reopened.sections[0].header.paragraphs[0].text == "Kiểm Tra"
                     and reopened.sections[0].footer.paragraphs[0].text == "Kiểm Tra"
                     and reopened.comments.get(0).text == "Kiểm tra"),
            "xlsx": xlsx, "all_records_xlsx": all_count == (1, 1) and all_rows.rows == [["1", "Kiểm tra", "Kiểm tra"]]}


def _multi_record(work):
    store = Store(work / "multi-record.json")
    store.save_record({"name": "Hồ sơ A", "values": {"Tên": "An"}})
    store.save_record({"name": "Hồ sơ B", "values": {"Tên": "Bình"}})
    records = {f"record{index}": RecordSource.snapshot(record)
               for index, record in enumerate(store.record_sources(), 1)}
    resolver = VariableResolver({}, records=records)
    doc = Document()
    doc.add_paragraph("{{record1.Tên | upper}} · {{record2.Tên | upper}}")
    path = work / "multi-record.docx"
    fill_document(doc, {}, path, resolver=resolver)
    return Document(path).paragraphs[0].text == "AN · BÌNH"


def _template_studio(work, window):
    from src.services.template_studio_service import export_trial, prepare_template, publish_template
    from src.services.template_studio_transaction import TemplateSave
    from src.ui_pyside.template_studio import TemplateStudioDialog

    folder = work / "Mẫu tiếng Việt" / "Templates"
    folder.mkdir(parents=True)
    source, target = work / "Nguồn.docx", folder / "Biểu mẫu.docx"
    doc = Document()
    doc.add_paragraph("Họ tên: ....").runs[0].bold = True
    doc.save(source)
    original = source.read_bytes()
    create = TemplateStudioDialog(window)
    edit = None
    try:
        if not create.load_source(source):
            return False
        create.field_input.setPlainText("- Họ và tên")
        create.analyze_fields()
        create.confirm()
        if not create.edits():
            return False
        publish_template(create.snapshot, create.edits(), create.declared, target)
        edit = TemplateStudioDialog(window, target.name)
        if not edit.load_source(target):
            return False
        edit.formatter.setCurrentText("upper")
        edit.confirm()
        if not edit.edits():
            return False
        store = Store(folder.parent / "data.json")
        before = store.template_settings(target.name)
        after = {**before, "metadata": {"title": "Biểu mẫu đã sửa"}}
        backup = folder.parent / "Backups" / "Template Studio" / target.name
        prepared = prepare_template(edit.snapshot, edit.edits(), edit.declared)
        publish_template(edit.snapshot, edit.edits(), edit.declared, target, backup, backup_settings=before,
                         transaction=TemplateSave(store, target.name, before, after), prepared=prepared)
        output = work / "Xuất thử.docx"
        export_trial(prepared, {"Họ và tên": "Nguyễn An"}, output, ((), {}, False))
        paragraph = Document(output).paragraphs[0]
        return (source.read_bytes() == original and paragraph.text == "Họ tên: NGUYỄN AN"
                and paragraph.runs[0].bold and Store(store.path).template_settings(target.name) == after
                and "{{Họ và tên | upper}}" in Document(target).paragraphs[0].text
                and len(list(backup.glob("*.zip"))) == 1)
    finally:
        create.deleteLater()
        if edit is not None:
            edit.deleteLater()


def _studio_record_export(work, window):
    from src.services import template_service
    from src.services.export_service import export_batch
    from src.services.storage_service import with_template_validation
    from src.services.template_studio_service import publish_template
    from src.services.template_studio_transaction import TemplateSave
    from src.ui_pyside.multi_record import MultiRecordDialog
    from src.ui_pyside.template_studio import TemplateStudioDialog
    from src.utils.file_utils import file_digest

    root = work / "Kiểm tra hồ sơ nhiều người"
    library = root / "Templates"
    library.mkdir(parents=True)
    source = root / "Tài liệu nguồn.docx"
    target = library / "Biểu mẫu nhiều người.docx"
    template = Document()
    template.add_paragraph("Cán bộ: ....")
    template.add_paragraph("Người thứ nhất\nHọ và tên: ....\nMẫu A · Mẫu A")
    template.add_paragraph("Người thứ hai\nHọ và tên: ....")
    template.add_table(rows=1, cols=1).cell(0, 0).text = "000000000002 · 000000000002"
    template.save(source)
    original = source.read_bytes()
    create = TemplateStudioDialog(window)
    edit = selector = None
    try:
        if not create.load_source(source):
            return False
        create.field_input.setPlainText("Cán bộ\n[record1]\nHọ và tên | upper\n[record2]\nHọ và tên")
        create.analyze_fields()
        for field in create.fields:
            create.refresh_fields(field.identity)
            create.confirm()
        create.refresh_fields(("record1", "họ và tên"))
        create.word_search.setText("Mẫu A")
        create.find_text()
        create._choose_hits("all")
        create.use_selection()
        create.confirm()
        if len(create.edits()) != 5:
            return False
        create.undo()
        if len(create.edits()) != 3:
            return False
        create.redo()
        publish_template(create.snapshot, create.edits(), create.declared, target)

        edit = TemplateStudioDialog(window, target.name)
        if not edit.load_source(target):
            return False
        edit.field_input.setPlainText("[record2]\nCCCD")
        edit.analyze_fields()
        edit.refresh_fields(("record2", "cccd"))
        edit.word_search.setText("000000000002")
        edit.find_text()
        edit._choose_hits("all")
        edit.use_selection()
        edit.confirm()
        if len(edit.edits()) != 2:
            return False
        store = Store(root / "data.json")
        store.save_record({"name": "Mẫu A", "values": {"Họ và tên": "Nguyễn An"}})
        store.save_record({"name": "Mẫu B", "values": {"Họ và tên": "Trần Bình", "CCCD": "000000000022"}})
        prior = store.template_settings(target.name)
        settings = with_template_validation({**prior, "metadata": {"title": "Biểu mẫu kiểm tra"}},
                                            ["record2.CCCD"],
                                            {"record2.CCCD": {"kind": "digits", "parameters": ["12"]}}, False)
        backup = root / "Backups"
        report = publish_template(edit.snapshot, edit.edits(), edit.declared, target, backup,
                                  backup_settings=prior, transaction=TemplateSave(store, target.name, prior, settings))
        reopened = Store(store.path)
        if reopened.template_settings(target.name) != settings:
            return False
        name = target.name
        required = reopened.active_validation()
        values = {"Cán bộ": "Lê Thử"}
        with target.open("rb") as stream:
            digest = file_digest(stream)
        profiles = reopened.record_sources()
        choices = {f"record{index}": profile["profile_id"] for index, profile in enumerate(profiles, 1)}
        reopened.save_composition_session({"templates": {name: digest}, "bindings": {name: choices},
                                           "current_profile_id": None})
        resumed = Store(store.path)
        selector = MultiRecordDialog(window, {name: report}, required, values, (), None, resumed,
                                     None, None, frozenset(), initial_bindings=resumed.composition_session["bindings"])
        if not selector._check(continuing=True):
            return False
        previous_library = template_service.TEMPLATE_DIR
        try:
            template_service.TEMPLATE_DIR = library
            result, = export_batch([name], values, "Kiểm tra", root, {}, required,
                                   record_bindings=selector.result_bindings,
                                   template_versions=resumed.composition_session["templates"])
        finally:
            template_service.TEMPLATE_DIR = previous_library
        if not result.path or result.template_digest != digest:
            return False
        output = Document(result.path)
        return (source.read_bytes() == original
                and output.paragraphs[0].text == "Cán bộ: Lê Thử"
                and output.paragraphs[1].text == "Người thứ nhất\nHọ và tên: NGUYỄN AN\nNGUYỄN AN · NGUYỄN AN"
                and output.paragraphs[2].text == "Người thứ hai\nHọ và tên: Trần Bình"
                and output.tables[0].cell(0, 0).text == "000000000022 · 000000000022")
    finally:
        for dialog in (selector, edit, create):
            if dialog is not None:
                dialog.deleteLater()


def _form_designer(work):
    from PySide6.QtCore import QSettings

    from src.services.field_catalog_service import FIELD_CATALOG_NAME
    from src.services.field_registry import FieldRegistryRepository
    from src.services.form_layout import FormRepository
    from src.ui_pyside.form_designer import FormDesigner
    from src.ui_pyside.window import MainWindow

    root = work / "form-designer"
    templates = root / "Templates"
    templates.mkdir(parents=True)
    catalog = Document()
    catalog.add_paragraph("{{Ngày sinh}} {{CCCD}}")
    catalog.save(templates / FIELD_CATALOG_NAME)
    registry = FieldRegistryRepository(templates)
    registry.apply(registry.preview())
    settings = QSettings(str(root / "settings.ini"), QSettings.Format.IniFormat)
    store = Store(root / "data.json")
    windows = []
    designer = None
    try:
        window = MainWindow(settings, store=store, template_root=templates)
        windows.append(window)
        designer = FormDesigner(window)
        group = designer.layout_data.groups[0]
        entry, cccd = group.fields
        designer.select(group.group_id, entry.field_id)
        designer.change_field("label", "Ngày thử")
        designer.change_field("widget", "date")
        designer.change_field("required", True)
        designer.change_field("read_only", True)
        designer.change_field("pinned", True)
        properties = designer.field_properties()
        properties.trial.setText("31/02/2000")
        invalid = properties.trial.property("validationState") == "error"
        properties.deleteLater()
        if not invalid or not designer.save():
            return False
        window._load_draft(None)
        if "CCCD" in window.edits:
            return False
        designer.select(group.group_id, cccd.field_id)
        designer.change_field("pinned", True)
        if not designer.save():
            return False
        editor = window.edits["Ngày sinh"]
        if editor.isReadOnly() or editor.text():
            return False
        window.name.setText("Hồ sơ kiểm thử")
        editor.setText("01022000")
        editor.editingFinished.emit()
        if editor.text() != "01/02/2000" or getattr(editor, "form_picker", None) is not None:
            return False
        window.edits["CCCD"].setText("012345678901")
        if not window.save_record(silent=True):
            return False
        reopened = MainWindow(settings, store=Store(store.path), template_root=templates)
        windows.append(reopened)
        reopened._load_draft(0)
        loaded = FormRepository(root).library.applicable()
        return (len(loaded) == 1 and loaded[0].form_id == designer.layout_data.form_id
                and reopened.field_labels["Ngày sinh"].text() == "Ngày thử"
                and reopened.edits["Ngày sinh"].text() == "01/02/2000"
                and reopened.edits["Ngày sinh"].isReadOnly()
                and reopened.edits["CCCD"].text() == "012345678901")
    finally:
        if designer is not None:
            designer.deleteLater()
        for window in windows:
            window.field_sync.stop()
            window.executor.shutdown()
            window.deleteLater()


def write_diagnostics(path, window, app, created_templates):
    """Chỉ báo cáo số lượng, trạng thái và kết quả kiểm tra tổng hợp."""
    from src.config import APP_VERSION, BASE_DIR, FROZEN, TEMPLATE_DIR

    result = {
        "version": APP_VERSION,
        "frozen": FROZEN,
        "platform": app.platformName(),
        "created_templates": created_templates,
        "catalog_loaded": window.catalog_loaded,
        "templates": len(window.reports),
        "readable_templates": sum(report.readable for report in window.reports.values()),
        "template_fields": sum(len(report.fields) for report in window.reports.values()),
        "registry_fields": len(window.field_catalog.fields),
        "registry_retired": sum(entry.status == "retired" for entry in window.field_catalog.definitions),
        "active_forms": len(window.form_repository.library.active),
        "template_errors": sum(len(report.errors) for report in window.reports.values() if report.readable),
        "template_depth": max((name.count("/") for name in window.reports), default=0),
        "records": len(window.store.records),
        "active_validation_fields": sum(len(rules) for rules in window.store.active_validation().values()),
        "data_error": bool(window.store.load_error),
        "templates_adjacent": TEMPLATE_DIR.parent == BASE_DIR,
        "window_icon": not window.windowIcon().isNull(),
        "window_theme": "QProgressBar#fieldProgress" in window.styleSheet(),
        "menus": [action.text() for action in window.menuBar().actions()],
    }
    with TemporaryDirectory(prefix="word-support-diagnostics-") as temporary:
        work = Path(temporary)
        result.update(_storage(work))
        result.update(_documents(work))
        result["multi_record"] = _multi_record(work)
        result["template_studio"] = _template_studio(work, window)
        result["studio_record_export"] = _studio_record_export(work, window)
        result["identifier_import"] = _identifier_import(work, window)
        result["form_designer"] = _form_designer(work)
    with path.open("x", encoding="utf-8") as stream:
        json.dump(result, stream, ensure_ascii=False, indent=2)
    return all(result[key] for key in ("catalog_loaded", "storage", "write_lock", "validation", "word", "xlsx",
                                       "all_records_xlsx", "multi_record", "template_studio", "studio_record_export",
                                       "identifier_import", "form_designer"))
