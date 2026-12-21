"""Ảnh chụp các nguồn hồ sơ dùng riêng cho một lần xuất Word."""
from dataclasses import dataclass
from types import MappingProxyType

from src.services.placeholder_service import VariableResolver, split_record
from src.services.template_validation_service import check_values


@dataclass(frozen=True)
class RecordSource:
    profile_id: str
    label: str
    values: MappingProxyType

    @classmethod
    def snapshot(cls, record):
        return cls(record["profile_id"], profile_label(record), MappingProxyType(dict(record["values"])))


def profile_label(record):
    values = record["values"]
    name = values.get("Họ và tên") or values.get("Họ tên") or record["name"]
    birth = values.get("Ngày sinh")
    code = record["profile_id"][:8]
    return " · ".join(part for part in (name, birth, f"Mã hồ sơ {code}") if part)


def declared_for_export(declared, rules):
    return (*declared, *(field for fields in rules.values() for field in fields if not split_record(field)[0]))


def slot_report(report, slot, values, declared, rules, sources, today):
    """Kiểm tra các biểu thức liên quan đến một nguồn, kể cả tham chiếu chéo."""
    from dataclasses import replace

    def depends(expression):
        return any(split_record(field)[0] == slot for field in (expression.source, *expression.references))

    fields = dict(report.record_fields)[slot]
    local = replace(report, fields=(), record_fields=((slot, fields),), issues=(),
                    expressions=tuple((use, expr) for use, expr in report.expressions if depends(expr)))
    resolver = VariableResolver(values, today, declared, records=sources)
    return check_values(local, values, {key: rule for key, rule in rules.items() if split_record(key)[0] == slot},
                        resolver=resolver)
