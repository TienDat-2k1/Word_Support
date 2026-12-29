"""Chỉ kiểm tra lại quy tắc và biểu thức bị ảnh hưởng khi nhập liệu."""
from collections import defaultdict

from src.services.data_validation import conflicting_templates
from src.services.placeholder_service import VariableResolver, is_blank, split_record
from src.services.template_validation_service import bind_report, expression_issue, required_issue


class ValidationSession:
    def __init__(self, reports, selected, active, values, declared, registry=None):
        self.selected = frozenset(selected)
        self.active = {}
        self.declared = declared
        self.registry = registry
        self.rules = defaultdict(dict)
        self.expressions = {}
        self.triggered = defaultdict(dict)
        self.spellings = defaultdict(set)
        self.required_errors = {}
        self.format_errors = {}
        self.errors_by_field = defaultdict(dict)
        self.conflicts = {}
        for name in dict.fromkeys((*selected, *active)):
            report = reports.get(name)
            if report is None or not report.readable or not report.checked:
                continue
            report = bind_report(report, declared)
            rules = active.get(name, {})
            if self.registry is not None:
                rules = self.registry.required_names(rules, report.scoped_fields)
            self.active[name] = rules
            fields = frozenset(report.fields)
            for field, rule in rules.items():
                if split_record(field)[0]:
                    continue
                self.rules[field][name] = fields, rule
            for use, expression in report.expressions:
                sources = expression.references if expression.system else (expression.source, *expression.references)
                key = name, expression
                if (not sources or any(split_record(source)[0] for source in sources)
                        or key in self.expressions or (name not in self.selected and not rules.keys() & set(sources))):
                    continue
                self.expressions[key] = use
                for source in sources:
                    self.triggered[source][key] = None
        for field, entries in self.rules.items():
            selected_entries = [(name, rule) for name, (_, rule) in entries.items() if name in self.selected]
            if conflict := conflicting_templates(selected_entries):
                self.conflicts[field] = conflict
        if registry is not None:
            for field in self.rules.keys() | self.triggered.keys():
                self.spellings[registry.identity(field)].add(field)
        self.update(self.rules.keys() | self.triggered.keys(), values)

    def update(self, fields, values):
        affected = set(fields)
        checks = {}
        evaluated = {}
        if self.registry is not None:
            fields = {name for field in fields for name in (field, *self.spellings.get(self.registry.identity(field), ()))}
        resolver = VariableResolver(values, declared=self.declared, registry=self.registry)
        for field in sorted(set(fields)):
            checks.update(self.triggered.get(field, {}))
            for name, (available, rule) in self.rules.get(field, {}).items():
                key = name, field
                scoped = field, rule, field in available
                if scoped not in evaluated:
                    evaluated[scoped] = required_issue(field, rule, available, {field: resolver.get(field)})
                issue = evaluated[scoped]
                if issue:
                    self.required_errors[key] = issue
                else:
                    self.required_errors.pop(key, None)
        if not checks:
            return affected

        for key in checks:
            if previous := self.format_errors.pop(key, None):
                self.errors_by_field[previous.location].pop(key, None)
                affected.add(previous.location)
            if issue := expression_issue(self.expressions[key], key[1], resolver):
                self.format_errors[key] = issue
                self.errors_by_field[issue.location][key] = issue
                affected.add(issue.location)
        return affected

    def completion(self):
        issues = {
            (name, issue.location): issue for (name, _), issue in self.format_errors.items()
            if issue.location in self.active.get(name, {})
        }
        issues.update(self.required_errors)
        result = defaultdict(list)
        for (name, _), issue in issues.items():
            result[name].append(issue)
        return result

    def feedback(self, field, value):
        required_names = tuple(name for name in self.rules.get(field, {}) if name in self.selected)
        messages = defaultdict(dict)
        if conflict := self.conflicts.get(field):
            messages["Xung đột quy tắc"].update(dict.fromkeys(conflict))
        for name in required_names:
            if issue := self.required_errors.get((name, field)):
                messages[issue.message][name] = None
        for (name, _), issue in self.errors_by_field.get(field, {}).items():
            if name in self.selected:
                detail = issue.message.partition(": ")[2] or issue.message
                messages[detail][name] = None
        if messages:
            state = "Chưa nhập" if is_blank(value) and field not in self.conflicts else "Không hợp lệ"
            summary = "; ".join(f"{message} ({', '.join(names)})" for message, names in messages.items())
            return f"{state} · {summary}", True
        if required_names:
            return "Hợp lệ · Bắt buộc ở " + ", ".join(required_names), False
        return "Không bắt buộc", False
