"""Mở EXE thực tế từ gói ZIP trong thư mục kiểm thử dùng dữ liệu tổng hợp."""
import argparse
import ctypes
import json
import os
import struct
import subprocess
import sys
from contextlib import contextmanager
from ctypes import wintypes
from hashlib import sha256
from pathlib import Path
from statistics import median
from tempfile import TemporaryDirectory
from time import perf_counter, sleep
from zipfile import ZipFile

from docx import Document
from pefile import PE, RESOURCE_TYPE

from verify_release import EXE, FIELD_CATALOG_PATHS, update_name, verify_release


def require(condition, message):
    if not condition:
        raise RuntimeError(message)


def runtime_env():
    env = {key: value for key, value in os.environ.items()
           if not key.upper().startswith(("PYTHON", "QT_", "QML", "PYINSTALLER", "_PYI"))
           and key.upper() != "WORD_SUPPORT_HOME"}
    windows = Path(env["SYSTEMROOT"])
    env["PATH"] = os.pathsep.join((str(windows / "System32"), str(windows)))
    return env


def _wait_window(process):
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    callback_type = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    user32.EnumWindows.argtypes = callback_type, wintypes.LPARAM
    user32.GetWindowThreadProcessId.argtypes = wintypes.HWND, ctypes.POINTER(wintypes.DWORD)
    user32.IsWindowVisible.argtypes = wintypes.HWND,
    user32.GetWindowTextW.argtypes = wintypes.HWND, wintypes.LPWSTR, ctypes.c_int
    windows = []

    @callback_type
    def find(hwnd, _):
        pid = wintypes.DWORD()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        if pid.value == process.pid and user32.IsWindowVisible(hwnd):
            title = ctypes.create_unicode_buffer(256)
            user32.GetWindowTextW(hwnd, title, len(title))
            if title.value == "Word Support":
                windows.append(hwnd)
        return True

    start = perf_counter()
    while perf_counter() - start < 30:
        require(process.poll() is None, f"EXE thoát sớm với mã {process.returncode}.")
        user32.EnumWindows(find, 0)
        if windows:
            return windows[0]
        sleep(0.05)
    raise RuntimeError("Không thấy cửa sổ Word Support trên desktop kiểm thử.")


def working_set(pid):
    class Counters(ctypes.Structure):
        _fields_ = [
            ("cb", wintypes.DWORD), ("page_faults", wintypes.DWORD),
            ("peak_working_set", ctypes.c_size_t), ("working_set", ctypes.c_size_t),
            ("peak_paged_pool", ctypes.c_size_t), ("paged_pool", ctypes.c_size_t),
            ("peak_nonpaged_pool", ctypes.c_size_t), ("nonpaged_pool", ctypes.c_size_t),
            ("pagefile_usage", ctypes.c_size_t), ("peak_pagefile", ctypes.c_size_t),
        ]

    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.OpenProcess.argtypes = wintypes.DWORD, wintypes.BOOL, wintypes.DWORD
    kernel.OpenProcess.restype = wintypes.HANDLE
    kernel.CloseHandle.argtypes = wintypes.HANDLE,
    psapi = ctypes.WinDLL("psapi", use_last_error=True)
    psapi.GetProcessMemoryInfo.argtypes = wintypes.HANDLE, ctypes.POINTER(Counters), wintypes.DWORD
    handle = kernel.OpenProcess(0x0410, False, pid)
    if not handle:
        return None
    try:
        counters = Counters(cb=ctypes.sizeof(Counters))
        if psapi.GetProcessMemoryInfo(handle, ctypes.byref(counters), counters.cb):
            return counters.working_set
        return None
    finally:
        kernel.CloseHandle(handle)


def native_window(exe, cwd):
    start = perf_counter()
    process = subprocess.Popen([exe], cwd=cwd, env=runtime_env())
    try:
        window = _wait_window(process)
        seconds = perf_counter() - start
        # Làm mới xong danh sách trống trước khi yêu cầu đóng cửa sổ chính.
        sleep(0.5)
        ram = working_set(process.pid)
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        user32.SendMessageW.argtypes = wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
        user32.SendMessageW.restype = wintypes.LPARAM
        require(user32.SendMessageW(window, 0x007F, 0, 0) and
                user32.SendMessageW(window, 0x007F, 1, 0), "Cửa sổ Windows thiếu icon nhỏ hoặc lớn.")
        user32.PostMessageW.argtypes = wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
        require(user32.PostMessageW(window, 0x0010, 0, 0), "Không gửi được WM_CLOSE.")
        require(process.wait(timeout=15) == 0, "Ứng dụng thoát với lỗi.")
        return round(seconds, 3), ram
    finally:
        if process.poll() is None:
            process.kill()
            process.wait()


def verify_icon(app):
    path = app / "_internal/src/ui_pyside/app_icon.ico"
    icon = path.read_bytes()
    reserved, kind, count = struct.unpack_from("<HHH", icon)
    require((reserved, kind, count) == (0, 1, 7), "Sai định dạng ICO.")
    sizes, frames = [], set()
    for index in range(count):
        width, height, _, _, _, _, length, offset = struct.unpack_from("<BBBBHHII", icon, 6 + index * 16)
        require(width == height and offset + length <= len(icon), "Khung hình ICO không hợp lệ.")
        sizes.append(width or 256)
        frames.add(icon[offset:offset + length])
    require(sizes == [16, 24, 32, 48, 64, 128, 256], "Thiếu kích thước icon.")
    with PE(str(app / EXE)) as executable:
        resources = {entry.id: entry.directory.entries for entry in executable.DIRECTORY_ENTRY_RESOURCE.entries}
        require(RESOURCE_TYPE["RT_GROUP_ICON"] in resources, "EXE thiếu nhóm icon.")
        images = set()
        for resource in resources[RESOURCE_TYPE["RT_ICON"]]:
            for language in resource.directory.entries:
                data = language.data.struct
                images.add(executable.get_data(data.OffsetToData, data.Size))
        require(images == frames, "Icon của EXE khác icon ứng dụng.")
    return sizes


def _verify_diagnostics(report, **expected):
    result = json.loads(report.read_text(encoding="utf-8"))
    for key, value in {"frozen": True, "platform": "windows", "catalog_loaded": True, "templates_adjacent": True,
                       "storage": True, "write_lock": True, "validation": True, "word": True, "xlsx": True,
                       "all_records_xlsx": True, "multi_record": True, "template_studio": True, **expected}.items():
        require(result[key] == value, f"{report.stem}: {key} = {result[key]!r}, cần {value!r}.")
    if tuple(map(int, result["version"].split("."))) >= (1, 6, 2):
        require(result.get("studio_record_export") is True, f"{report.stem}: luồng Studio và xuất nhiều hồ sơ chưa đạt.")
    if tuple(map(int, result["version"].split("."))) >= (1, 9, 0):
        require(result.get("identifier_import") is True, f"{report.stem}: nhập Excel theo mã định danh chưa đạt.")
    if tuple(map(int, result["version"].split("."))) >= (1, 9, 1):
        require(result.get("form_designer") is True, f"{report.stem}: lưu và mở lại từ Form Designer chưa đạt.")
    return result


def diagnose(exe, cwd, run_name, *, workspace=None, **expected):
    report = cwd / (run_name + ".json")
    workspace_args = ["--workspace", workspace] if workspace is not None else []
    subprocess.run([exe, *workspace_args, "--diagnostics", report], cwd=cwd, env=runtime_env(),
                   check=True, timeout=45)
    return _verify_diagnostics(report, **expected)


def shortcut(exe, cwd):
    report = cwd / "shortcut.json"
    env = {**runtime_env(), "WS_EXE": str(exe), "WS_CWD": str(cwd), "WS_REPORT": str(report)}
    script = r"""
$ErrorActionPreference = 'Stop'
$shell = New-Object -ComObject WScript.Shell
$shortcut = $shell.CreateShortcut((Join-Path $env:WS_CWD 'Word Support.lnk'))
$shortcut.TargetPath = $env:WS_EXE
$shortcut.Arguments = '--diagnostics "' + $env:WS_REPORT + '"'
$shortcut.WorkingDirectory = $env:WS_CWD
$shortcut.Save()
exit $shell.Run(('"' + $shortcut.FullName + '"'), 1, $true)
"""
    powershell = Path(env["SYSTEMROOT"]) / "System32/WindowsPowerShell/v1.0/powershell.exe"
    subprocess.run([powershell, "-NoProfile", "-NonInteractive", "-Command", script], cwd=cwd,
                   env=env, timeout=60, check=True)
    _verify_diagnostics(report, records=0, data_error=False)


@contextmanager
def exclusive(path):
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.CreateFileW.argtypes = (wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
                                   wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE)
    kernel.CreateFileW.restype = wintypes.HANDLE
    kernel.CloseHandle.argtypes = wintypes.HANDLE,
    handle = kernel.CreateFileW(str(path), 0x80000000, 0, None, 3, 0x80, None)
    if handle == ctypes.c_void_p(-1).value:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        yield
    finally:
        kernel.CloseHandle(handle)


def save_template(path, labels):
    document = Document()
    for label in labels:
        document.add_paragraph().add_run(f"<<{label}>>").italic = True
    document.save(path)


def check_portable(archive, startup_runs=3):
    with TemporaryDirectory(prefix="word-support-frozen-") as temporary:
        scratch = Path(temporary)
        app = scratch / "Portable test app"
        cwd = scratch / "Separate working directory"
        cwd.mkdir()
        version = verify_release(archive, app)
        catalog = next(app / name for name in FIELD_CATALOG_PATHS if (app / name).is_file())
        original_catalog = catalog.read_bytes()
        icon_sizes = verify_icon(app)
        samples = [native_window(app / EXE, cwd) for _ in range(startup_runs)]
        working_sets = [ram for _, ram in samples if ram is not None]
        require(len(working_sets) == startup_runs, "Không đo được RAM của EXE.")
        require((app / "settings.ini").is_file(), "Thiếu cấu hình đã lưu cạnh EXE.")
        require(json.loads((app / "data.json").read_text(encoding="utf-8")).get("records") == [],
                "EXE chưa lưu kho hồ sơ hợp lệ khi đóng.")
        require(catalog.read_bytes() == original_catalog, "EXE đã ghi lại tài liệu nguồn danh mục.")
        registry_path = Path("config/field_registry.json")
        registry = json.loads((app / registry_path).read_text(encoding="utf-8"))
        require(bool(registry["fields"]), "EXE chưa đồng bộ danh mục trường.")
        # WScript.Shell dùng bộ mã Windows khi đặt đích .lnk. Đường dẫn Unicode
        # được kiểm tra ở các lần chạy trực tiếp bên dưới.
        shortcut(app / EXE, cwd)
        app.rename(scratch / "Đã di chuyển bản Portable")
        app = scratch / "Đã di chuyển bản Portable"
        cwd = scratch / "Thư mục khởi chạy"
        cwd.mkdir()
        exe = app / EXE
        templates = app / "Templates"
        catalog = templates / catalog.name
        doc = Document(catalog)
        doc.add_paragraph("<<Trường kiểm thử Portable>>")
        doc.save(catalog)
        after_catalog = catalog.read_bytes()
        diagnostics = diagnose(exe, cwd, "registry-edit", templates=0, registry_fields=len(registry["fields"]) + 1)
        updated_registry = json.loads((app / registry_path).read_text(encoding="utf-8"))
        require(updated_registry["fields"][:-1] == registry["fields"], "Thêm trường đã thay đổi mã trường cũ.")
        require(catalog.read_bytes() == after_catalog, "EXE đã ghi lại sửa đổi trong tài liệu nguồn.")
        with exclusive(catalog):
            diagnose(exe, cwd, "registry-locked", templates=0, registry_fields=len(updated_registry["fields"]))
        templates.rename(app / "Biểu mẫu cũ")
        data = app / "data.json"
        data.unlink()
        diagnose(exe, cwd, "missing", created_templates=True, records=0, data_error=False, templates=0,
                 version=version, window_icon=True, window_theme=True, registry_fields=len(updated_registry["fields"]),
                 menus=["Hồ sơ", "Vụ việc / Vụ án", "Biểu mẫu", "Dữ liệu", "Giao diện"])
        require(templates.is_dir(), "Ứng dụng chưa khởi tạo lại Templates.")
        record = {"records": [{"name": "Hồ sơ thử", "values": {"Tên": "Kiểm tra"}}]}
        legacy = app / "du_lieu.json"
        original_legacy = json.dumps(record, ensure_ascii=False).encode("utf-8")
        legacy.write_bytes(original_legacy)
        diagnose(exe, cwd, "legacy", records=1, data_error=False, templates=0)
        require(legacy.read_bytes() == original_legacy, "Ứng dụng sửa kho JSON cũ khi đọc.")
        native_window(exe, cwd)
        migrated = json.loads(data.read_text(encoding="utf-8"))["records"]
        require([{"name": item["name"], "values": item["values"]} for item in migrated] == record["records"],
                "Ứng dụng không giữ hồ sơ khi nâng cấp từ kho JSON cũ.")
        profile_id = migrated[0].get("profile_id", "")
        require(len(profile_id) == 32 and all(char in "0123456789abcdef" for char in profile_id),
                "Ứng dụng chưa lưu mã hồ sơ ổn định khi mở kho JSON cũ.")
        require(legacy.read_bytes() == original_legacy, "Ứng dụng sửa kho JSON cũ khi lưu.")
        legacy.unlink()
        group = templates.joinpath(*(f"Cấp {level}" for level in range(1, 11)))
        group.mkdir(parents=True)
        sample = group / "Mẫu tiếng Việt.docx"
        save_template(sample, ["Tên"])
        (group / "~$Bỏ qua.docx").write_bytes(b"Word temp")
        corrupt = group / "Mẫu hỏng.docx"
        corrupt.write_bytes(b"Not a Word document")
        data.write_text(json.dumps(record, ensure_ascii=False), encoding="utf-8")
        diagnose(exe, cwd, "added", templates=2, readable_templates=1, template_fields=1,
                 template_errors=0, template_depth=10, records=1)
        legacy_syntax = Document()
        legacy_syntax.add_paragraph("{{Cú pháp cũ}} và <<Tên>>")
        legacy_syntax.save(sample)
        diagnose(exe, cwd, "legacy-placeholder", templates=2, readable_templates=1, template_fields=1,
                 template_errors=1, template_depth=10, records=1)
        broken = Document()
        paragraph = broken.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]
        paragraph.add_run("<<Thời ").bold = True
        paragraph.add_run("gian>")
        broken.save(sample)
        diagnose(exe, cwd, "invalid", templates=2, readable_templates=1, template_fields=0,
                 template_errors=1, template_depth=10, records=1)
        save_template(sample, ["Tên", "Mã"])
        renamed = templates / "Đổi tên.docx"
        sample.rename(renamed)
        source = renamed.read_bytes()
        with exclusive(renamed):
            diagnose(exe, cwd, "locked", templates=2, readable_templates=0, records=1)
        diagnose(exe, cwd, "edited", templates=2, readable_templates=1, template_fields=2, records=1)
        require(renamed.read_bytes() == source, "Tệp mẫu gốc thay đổi sau khi đọc.")
        renamed.unlink()
        corrupt.unlink()
        diagnose(exe, cwd, "removed", templates=0, records=1)
        data.write_bytes(b"{ JSON hong")
        diagnose(exe, cwd, "corrupt", data_error=True, records=0)
        require(data.read_bytes() == b"{ JSON hong", "Tệp JSON hỏng đã bị thay thế.")
        workspace = scratch / "Kho hồ sơ độc lập"
        selected_template = workspace / "Templates" / "Nhóm thử" / "Mẫu.docx"
        selected_template.parent.mkdir(parents=True)
        save_template(selected_template, ['CCCD | default("Chưa có")', 'Ngày sinh | age(@"Ngày xảy ra")'])
        rules = {"CCCD": {"kind": "digits", "parameters": ["12"]}}
        name = "Nhóm thử/Mẫu.docx"
        raw = json.dumps({**record, "template_required_fields": {name: ["CCCD"]},
                          "template_validation": {name: {"version": 1, "fields": rules}}},
                         ensure_ascii=False).encode("utf-8")
        (workspace / "data.json").write_bytes(raw)
        original_template = selected_template.read_bytes()
        diagnose(exe, cwd, "workspace", workspace=workspace, templates_adjacent=False, data_error=False,
                 templates=1, template_depth=1, template_fields=3, active_validation_fields=1, records=1)
        require((workspace / "data.json").read_bytes() == raw, "Chẩn đoán đã sửa dữ liệu nhập.")
        require(selected_template.read_bytes() == original_template, "Chẩn đoán đã sửa biểu mẫu nhập.")
        before = {"required": ["CCCD"], "validation": {"version": 1, "fields": rules}, "metadata": None}
        backup = workspace / "Backups" / "Template Studio" / name / "test.zip"
        backup.parent.mkdir(parents=True)
        with ZipFile(backup, "w") as version_backup:
            version_backup.writestr("template.docx", original_template)
            version_backup.writestr("settings.json", json.dumps(before, ensure_ascii=False))
        save_template(selected_template, ["Thử gián đoạn"])
        staging = selected_template.with_name(".word-support-fixture.tmp")
        staging.write_bytes(b"staging")
        journal = workspace / ".template-studio-pending.json"
        journal.write_text(json.dumps({
            "name": name, "old_digest": sha256(original_template).hexdigest(),
            "new_digest": sha256(selected_template.read_bytes()).hexdigest(),
            "before": before, "after": {"required": ["Thử gián đoạn"], "validation": None, "metadata": None},
            "backup": backup.name, "staging": staging.name,
        }, ensure_ascii=False), encoding="utf-8")
        diagnose(exe, cwd, "studio-recovery", workspace=workspace, templates_adjacent=False, templates=1, template_fields=3,
                 active_validation_fields=1, data_error=False)
        require(selected_template.read_bytes() == original_template and (workspace / "data.json").read_bytes() == raw,
                "EXE không khôi phục đúng tài liệu và cấu hình.")
        require(not journal.exists() and not staging.exists(), "EXE để lại tệp tạm sau khi khôi phục.")
        update_status = "NOT TESTED"
        if tuple(map(int, version.split("."))) >= (1, 6, 2):
            update_app = scratch / "Bản cập nhật riêng"
            verify_release(archive.with_name(update_name(version)), update_app)
            merge_name = "Nhóm thử/Mẫu nhiều hồ sơ.docx"
            merge = workspace / "Templates" / merge_name
            save_template(merge, ["record1.Họ và tên | upper", "record2.CCCD"])
            merge_rules = {"record2.CCCD": {"kind": "digits", "parameters": ["12"]}}
            upgrade = {
                "records": [
                    {"profile_id": str(1).zfill(32), "name": "Mẫu A", "values": {"Họ và tên": "Nguyễn An"}},
                    {"profile_id": str(2).zfill(32), "name": "Mẫu B", "values": {"CCCD": "000000000022"}},
                ],
                "template_required_fields": {merge_name: ["record2.CCCD"]},
                "template_validation": {merge_name: {"version": 1, "fields": merge_rules}},
                "template_metadata": {merge_name: {"title": "Mẫu nhiều nguồn"}},
            }
            (workspace / "data.json").write_text(json.dumps(upgrade, ensure_ascii=False), encoding="utf-8")
            upgrade_catalog = workspace / "Templates" / "Fields.docx"
            upgrade_catalog.write_bytes(original_catalog)
            diagnose(update_app / EXE, cwd, "update-registry", workspace=workspace, templates_adjacent=False,
                     registry_fields=len(registry["fields"]))
            preserved = {path: path.read_bytes() for path in (workspace / "data.json", merge, selected_template, backup,
                                                              upgrade_catalog, workspace / registry_path)}
            extra = {}
            if tuple(map(int, version.split("."))) >= (1, 9, 1):
                upgraded_registry = json.loads(preserved[workspace / registry_path])
                field_id = next(field["field_id"] for field in upgraded_registry["fields"] if field["status"] == "active")
                forms = workspace / "config" / "forms" / "layouts.json"
                forms.parent.mkdir()
                forms.write_text(json.dumps({
                    "schema_version": 1, "active": ["upgrade-test"], "layouts": [{
                        "form_id": "upgrade-test", "form_name": "Bố cục thử", "schema_version": 1,
                        "groups": [{"group_id": "test", "title": "Kiểm thử", "fields": [{"field_id": field_id}]}],
                    }],
                }, ensure_ascii=False), encoding="utf-8")
                preserved[forms] = forms.read_bytes()
                extra["active_forms"] = 1
            for run in ("update", "update-restart"):
                diagnose(update_app / EXE, cwd, run, workspace=workspace, templates_adjacent=False, templates=2,
                         records=2, active_validation_fields=1, data_error=False, **extra)
            require(all(path.read_bytes() == payload for path, payload in preserved.items()),
                    "Gói cập nhật đã sửa kho hồ sơ, biểu mẫu hoặc bản sao lưu.")
            update_status = "PASSED"
    return {"version": version, "native_window_seconds": median(seconds for seconds, _ in samples),
            "working_set_bytes": int(median(working_sets)),
            "startup_samples": [{"seconds": seconds, "working_set_bytes": ram} for seconds, ram in samples],
            "windows_release": sys.getwindowsversion().build,
            "icon_sizes": icon_sizes, "native_window_icon": True,
            "shortcut": "PASSED", "binary_tests": "PASSED", "application_update": update_status,
            "field_registry": "PASSED",
            **({"form_designer": "PASSED"} if diagnostics.get("form_designer") is True else {})}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archive", type=Path)
    parser.add_argument("--report", type=Path)
    parser.add_argument("--startup-runs", type=int, choices=range(1, 11), default=3)
    args = parser.parse_args()
    result = json.dumps(check_portable(args.archive, args.startup_runs), ensure_ascii=False)
    print(result)
    if args.report:
        args.report.write_text(result, encoding="utf-8")
