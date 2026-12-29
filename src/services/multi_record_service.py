"""Ảnh chụp các nguồn hồ sơ dùng riêng cho một lần xuất Word."""
from dataclasses import dataclass
from types import MappingProxyType

from src.services.placeholder_service import VariableResolver, split_record
from src.services.profile_identity import profile_codes
from src.services.template_validation_service import check_values


@dataclass(frozen=True)
class RecordSource:
    profile_id: str
    label: str
    values: MappingProxyType

    @classmethod
    def snapshot(cls, record, code=None, registry=None):
        return cls(record["profile_id"], profile_label(record, code, registry), MappingProxyType(dict(record["values"])))


def profile_name(record, registry=None):
    values = record["values"]
    if registry is not None and (name := registry.value(values, "Họ và tên")):
        return name
    return values.get("Họ và tên") or values.get("Họ tên") or record["name"]


def profile_label(record, code=None, registry=None):
    values = record["values"]
    birth = registry.value(values, "Ngày sinh") if registry is not None else values.get("Ngày sinh")
    code = code or profile_codes((record,), registry)[record["profile_id"]]
    return " · ".join(part for part in (profile_name(record, registry), birth, f"Mã hồ sơ {code}") if part)


def declared_for_export(declared, rules):
    return (*declared, *(field for fields in rules.values() for field in fields if not split_record(field)[0]))


def slot_report(report, slot, values, declared, rules, sources, today, *, registry=None, form_check=None):
    """Kiểm tra các biểu thức liên quan đến một nguồn, kể cả tham chiếu chéo."""
    from dataclasses import replace

    def depends(expression):
        return any(split_record(field)[0] == slot for field in (expression.source, *expression.references))

    fields = dict(report.record_fields)[slot]
    local = replace(report, fields=(), record_fields=((slot, fields),), issues=(),
                    expressions=tuple((use, expr) for use, expr in report.expressions if depends(expr)))
    resolver = VariableResolver(values, today, declared, records=sources, registry=registry)
    return check_values(local, values, {key: rule for key, rule in rules.items() if split_record(key)[0] == slot},
                        resolver=resolver, form_check=form_check)
