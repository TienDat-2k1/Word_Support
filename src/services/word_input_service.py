"""Kiểm tra đầu vào Word và tạo DOCX làm việc cho Template Studio."""
import logging
from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from re import match
from tempfile import TemporaryDirectory
from urllib.parse import unquote
from zipfile import BadZipFile, ZipFile

from defusedxml.ElementTree import fromstring
from defusedxml.common import DefusedXmlException
from xml.etree.ElementTree import ParseError, tostring

from lxml.etree import XMLSyntaxError

from src.services.word_compound_file import SIGNATURE, inspect_doc
from src.utils.file_utils import validate_office_archive


_LIMIT = 128 * 1024 * 1024
_TYPES_NAME = "[Content_Types].xml"
_TYPES_NS = "{http://schemas.openxmlformats.org/package/2006/content-types}"
_REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_OFFICE_REL = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
)
_CONTENT_TYPES = {
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml": "docx",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml": "dotx",
    "application/vnd.ms-word.document.macroEnabled.main+xml": "docm",
}
_DOCX_TYPE = next(value for value, kind in _CONTENT_TYPES.items() if kind == "docx")
_DOTX_TYPE = next(value for value, kind in _CONTENT_TYPES.items() if kind == "dotx")
_SUPPORTED = {"doc", "docx", "docm", "dotx", "rtf"}
_LOG = logging.getLogger(__name__)


@dataclass(frozen=True)
class WordInput:
    source: Path
    kind: str
    payload: bytes
    digest: str
    revision: tuple[int, int, int]


def source_revision(path):
    info = path.stat()
    return info.st_size, info.st_mtime_ns, info.st_ino


def _read(path):
    with path.open("rb") as stream:
        payload = stream.read(_LIMIT + 1)
    if not payload:
        raise ValueError("Tệp rỗng. Hãy chọn một tài liệu Word có nội dung.")
    if len(payload) > _LIMIT:
        raise ValueError("Tệp vượt giới hạn 128 MiB. Hãy chia tài liệu thành các phần nhỏ hơn.")
    return payload


def _package_type(payload):
    stream = BytesIO(payload)
    try:
        validate_office_archive(stream)
        with ZipFile(stream) as archive:
            names = archive.namelist()
            if len(set(names)) != len(names):
                raise ValueError("Gói Word chứa tên thành phần trùng lặp.")
            if any(entry.flag_bits & 1 for entry in archive.infolist()):
                raise ValueError("Tệp Word được mã hóa. Hãy lưu bản sao bỏ mật khẩu trước.")
            if _TYPES_NAME not in names or "_rels/.rels" not in names:
                return ""
            root = fromstring(archive.read("_rels/.rels"))
            targets = [unquote(rel.get("Target", "")).lstrip("/") for rel in root.findall(_REL_NS + "Relationship")
                       if rel.get("Type") in _OFFICE_REL and rel.get("TargetMode", "Internal") == "Internal"]
            if len(targets) != 1 or targets[0] not in names:
                return ""
            manifest = fromstring(archive.read(_TYPES_NAME))
            content = [item.get("ContentType", "") for item in manifest.findall(_TYPES_NS + "Override")
                       if unquote(item.get("PartName", "")).lstrip("/") == targets[0]]
            kind = _CONTENT_TYPES.get(content[0], "") if len(content) == 1 else ""
            if kind and any(name.lower().startswith("_xmlsignatures/") for name in names):
                raise ValueError("Tệp Word có chữ ký số. Hãy chuẩn bị bản sao chưa ký để chuẩn hóa.")
            if kind in ("docx", "dotx") and (
                any("vbaproject" in name.casefold() or "vbadata" in name.casefold() for name in names)
                or any("vba" in item.get("ContentType", "").casefold() for item in manifest)
            ):
                raise ValueError("Gói Word khai báo kiểu không có macro nhưng vẫn chứa thành phần VBA.")
            return kind
    except (BadZipFile, ParseError, DefusedXmlException, NotImplementedError) as exc:
        raise ValueError("Gói Word bị hỏng hoặc chứa cấu trúc không được hỗ trợ.") from exc


def _kind(payload):
    prefix = payload[:4096].removeprefix(b"\xef\xbb\xbf").lstrip()
    if prefix.startswith(b"%PDF-"):
        return "pdf"
    if match(rb"\{\\rtf[0-9]+(?=[\\\s{}])", prefix):
        return "rtf"
    if payload.startswith(SIGNATURE):
        return inspect_doc(payload)
    if payload.startswith(b"PK"):
        return _package_type(payload)
    return ""


def inspect_input(path, *, task=None):
    if task:
        task.checkpoint()
        task.report(0, None, "Đang kiểm tra định dạng tệp Word…")
    source = Path(path).resolve(strict=True)
    suffix = source.suffix.lower().removeprefix(".")
    if suffix == "pdf":
        raise ValueError("Hãy chuyển PDF sang Word bằng công cụ phù hợp rồi mở tệp DOCX trong Studio.")
    if suffix not in _SUPPORTED:
        raise ValueError("Phần mở rộng chưa được hỗ trợ. Hãy chọn DOCX, DOC, RTF, DOTX hoặc DOCM phù hợp.")
    revision = source_revision(source)
    payload = _read(source)
    kind = _kind(payload)
    if kind == "pdf":
        raise ValueError("Nội dung thực tế là PDF. Hãy chuyển sang Word rồi mở tệp DOCX trong Studio.")
    if not kind:
        raise ValueError(f"Tệp .{suffix} không có cấu trúc Word phù hợp hoặc đã bị hỏng.")
    if kind != suffix and (suffix, kind) != ("doc", "docx"):
        raise ValueError(f"Tên tệp là .{suffix} nhưng nội dung thực tế là .{kind}. Hãy lưu đúng định dạng rồi mở lại.")
    if task:
        task.checkpoint()
    return WordInput(source, kind, payload, sha256(payload).hexdigest(), revision)


def _open_word(payload):
    from src.services.template_studio_document import open_snapshot

    try:
        return open_snapshot(payload)
    except (BadZipFile, KeyError, XMLSyntaxError, ValueError) as exc:
        raise ValueError("Không đọc được cấu trúc DOCX. Hãy mở và lưu lại tệp trong trình soạn thảo Word.") from exc


def _read_converted(path):
    payload = _read(path)
    if _package_type(payload) != "docx":
        raise ValueError("Kết quả chuyển đổi phải là DOCX hợp lệ và không chứa macro.")
    return payload, _open_word(payload)


def prepare_document(original, *, allow_macros=False, task=None):
    """Trả về (DOCX, document, thông báo chuyển đổi). Bản trung gian được dọn trước khi trả về."""
    from src.services.template_studio_document import rewrite_package

    if original.kind == "docx":
        notice = ""
        if original.source.suffix.lower() == ".doc":
            notice = "Tệp mang đuôi DOC nhưng có cấu trúc DOCX hợp lệ. Đã mở trực tiếp."
        return original.payload, _open_word(original.payload), notice
    if original.kind == "docm" and not allow_macros:
        raise ValueError("DOCM có thể chứa macro. Cần đồng ý tạo bản DOCX không macro trước khi chuyển đổi.")
    if task:
        task.checkpoint()
        task.report(0, None, f"Đang chuyển .{original.kind} sang bản sao DOCX…")
    if original.kind == "dotx":
        with ZipFile(BytesIO(original.payload)) as archive:
            manifest = fromstring(archive.read(_TYPES_NAME))
        for entry in manifest.findall(_TYPES_NS + "Override"):
            if entry.get("ContentType") == _DOTX_TYPE:
                entry.set("ContentType", _DOCX_TYPE)
        payload = rewrite_package(original.payload, {_TYPES_NAME: tostring(manifest, encoding="utf-8")}, task)
        if _package_type(payload) != "docx":
            raise ValueError("Không thể tạo DOCX từ cấu trúc DOTX này.")
        return payload, _open_word(payload), "Đã chuyển DOTX sang DOCX và giữ các thành phần Word."

    from src.services.converter_service import convert_to_docx

    with TemporaryDirectory(prefix="word-support-input-") as directory:
        work = Path(directory)
        source = work / ("input." + original.kind)
        source.write_bytes(original.payload)
        output = work / "result"
        output.mkdir()
        try:
            (payload, document), engine = convert_to_docx(source, output / "input.docx", task=task,
                                                          prefer_word=True, validate=_read_converted)
        except RuntimeError as exc:
            _LOG.warning("Studio Word conversion failed: format=%s", original.kind)
            raise RuntimeError(f"Lỗi chuyển đổi {original.kind.upper()} sang DOCX. {exc}") from exc
    message = (f"Đã chuyển {original.kind.upper()} sang DOCX bằng {engine}. "
               "Hãy đối chiếu bố cục sau chuyển đổi.")
    return payload, document, message
