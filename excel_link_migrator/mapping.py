"""Prefix mapping table loader and boundary-safe target rewrite helpers."""

from __future__ import annotations

import csv
import json
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Sequence

from .scanner import _FORMULA_PATH_RE

_PATH_BOUNDARY_CHARS = {"\\", "/", "[", "?", "#", "&", "'", '"', " ", "\t", "\r", "\n"}
_TRAILING_SEP_CHARS = ("\\", "/", "=", ":")


@dataclass(frozen=True)
class MappingRule:
    """Represents a single old_prefix -> new_prefix migration mapping."""

    old_prefix: str
    new_prefix: str
    case_sensitive: bool = False

    def __post_init__(self) -> None:
        if not self.old_prefix:
            raise ValueError("MappingRule.old_prefix cannot be empty")


def sort_rules(rules: Sequence[MappingRule]) -> list[MappingRule]:
    """Sort rules longest-old_prefix-first so specific prefixes win over broad roots."""
    indexed = list(enumerate(rules))
    indexed.sort(key=lambda item: (-len(item[1].old_prefix), item[0]))
    return [item[1] for item in indexed]


def load_mapping_file(path: Path | str, case_sensitive: bool = False) -> list[MappingRule]:
    """Load mapping rules from a CSV or JSON file."""
    file_path = Path(path)
    if not file_path.is_file():
        raise FileNotFoundError(f"Mapping file does not exist: {file_path}")

    suffix = file_path.suffix.lower()
    raw_text = file_path.read_text(encoding="utf-8-sig")

    rules: list[MappingRule] = []
    if suffix == ".json":
        payload = json.loads(raw_text)
        if isinstance(payload, dict):
            for old_p, new_p in payload.items():
                rules.append(
                    MappingRule(
                        old_prefix=str(old_p).strip(),
                        new_prefix=str(new_p).strip(),
                        case_sensitive=case_sensitive,
                    )
                )
        elif isinstance(payload, list):
            for idx, entry in enumerate(payload):
                if not isinstance(entry, dict):
                    raise ValueError(f"JSON mapping entry {idx} must be an object")
                old_p = entry.get("old_prefix", entry.get("old", ""))
                new_p = entry.get("new_prefix", entry.get("new", ""))
                rules.append(
                    MappingRule(
                        old_prefix=str(old_p).strip(),
                        new_prefix=str(new_p).strip(),
                        case_sensitive=case_sensitive,
                    )
                )
        else:
            raise ValueError("JSON mapping file must be a list of objects or an object map")
    elif suffix == ".csv":
        rows = list(csv.reader(raw_text.splitlines()))
        if not rows:
            raise ValueError("CSV mapping file is empty")
        header = [c.strip().lower() for c in rows[0]]
        if len(header) >= 2 and header[0] in {"old_prefix", "old"} and header[1] in {"new_prefix", "new"}:
            data_rows = rows[1:]
        else:
            data_rows = rows
        for row_num, row in enumerate(data_rows, start=1):
            if not row or all(not cell.strip() for cell in row):
                continue
            if len(row) < 2:
                raise ValueError(f"CSV mapping row {row_num} must have at least 2 columns")
            rules.append(
                MappingRule(
                    old_prefix=row[0].strip(),
                    new_prefix=row[1].strip(),
                    case_sensitive=case_sensitive,
                )
            )
    else:
        raise ValueError(f"Unsupported mapping file extension '{suffix}'; use .csv or .json")

    if not rules:
        raise ValueError(f"No mapping rules found in {file_path}")
    return sort_rules(rules)


def _starts_with_rule(text: str, rule: MappingRule) -> bool:
    if len(text) < len(rule.old_prefix):
        return False
    head = text[: len(rule.old_prefix)]
    matches = head == rule.old_prefix if rule.case_sensitive else head.lower() == rule.old_prefix.lower()
    if not matches:
        return False
    if len(text) == len(rule.old_prefix):
        return True
    if rule.old_prefix.endswith(_TRAILING_SEP_CHARS):
        return True
    next_char = text[len(rule.old_prefix)]
    return next_char in _PATH_BOUNDARY_CHARS


def _rewrite_path_like(target: str, rules: Sequence[MappingRule]) -> tuple[str, MappingRule | None]:
    # Support file:/// prefix preservation when rule specifies UNC/drive path without file:///
    file_prefix = ""
    remainder = target
    if target.lower().startswith("file:///"):
        file_prefix = target[:8]
        remainder = target[8:]

    for rule in rules:
        if _starts_with_rule(target, rule):
            return rule.new_prefix + target[len(rule.old_prefix) :], rule
        if file_prefix and not rule.old_prefix.lower().startswith("file://"):
            if _starts_with_rule(remainder, rule):
                return file_prefix + rule.new_prefix + remainder[len(rule.old_prefix) :], rule

    return target, None


def _rewrite_connection_string(target: str, rules: Sequence[MappingRule]) -> tuple[str, MappingRule | None]:
    # First try full prefix rewrite (e.g. Provider=SQLOLEDB;Data Source=OLDSQL01 -> ...)
    updated, matched = _rewrite_path_like(target, rules)
    if matched is not None:
        return updated, matched

    # Otherwise rewrite individual semicolon-delimited key=value or value tokens cleanly
    for rule in rules:
        flags = 0 if rule.case_sensitive else re.IGNORECASE
        escaped = re.escape(rule.old_prefix)
        pattern = re.compile(rf"(^|[;=])({escaped})(?=$|;)", flags)
        new_target, count = pattern.subn(lambda m: f"{m.group(1)}{rule.new_prefix}", target)
        if count > 0:
            return new_target, rule

    return target, None


def _rewrite_formula_text(text: str, rules: Sequence[MappingRule]) -> tuple[str, MappingRule | None]:
    first_rule: MappingRule | None = None

    def _replace_span(match: re.Match[str]) -> str:
        nonlocal first_rule
        span = match.group(0)
        new_span, rule = _rewrite_path_like(span, rules)
        if rule is not None and first_rule is None:
            first_rule = rule
        return new_span

    updated = _FORMULA_PATH_RE.sub(_replace_span, text)
    return updated, first_rule


def apply_rules_to_target(
    target: str,
    rules: Sequence[MappingRule],
    mode: str = "path",
) -> tuple[str, MappingRule | None]:
    """Apply sorted MappingRules to a single target according to its context mode."""
    ordered = sort_rules(rules)
    if mode == "path":
        return _rewrite_path_like(target, ordered)
    if mode == "connection_string":
        return _rewrite_connection_string(target, ordered)
    if mode == "formula":
        return _rewrite_formula_text(target, ordered)
    raise ValueError(f"Unsupported rewrite mode: {mode}")
