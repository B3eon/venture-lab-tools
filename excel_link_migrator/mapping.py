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


_FILE_SCHEME_RE = re.compile(r"(?i)^file:/{2,3}")
_URL_RE = re.compile(r"(?i)^https?://")
_WINDOWS_PATH_RE = re.compile(r"^(?:\\\\|[A-Za-z]:(?:[\\/]|$))")
_URL_SPLIT_RE = re.compile(r"(?i)^(https?://[^/?#]*)([^?#]*)(.*)$", re.DOTALL)
_PERCENT_ESCAPE_RE = re.compile(r"%[0-9A-Fa-f]{2}")
# Characters that are not allowed raw in the path of a URL written to an XML relationship
_URL_UNSAFE_CHARS = {" ": "%20", '"': "%22", "<": "%3C", ">": "%3E", "`": "%60", "{": "%7B", "}": "%7D", "|": "%7C", "^": "%5E"}


def _path_style(text: str) -> str:
    """Classify a prefix or target as 'url', 'windows' (UNC or drive letter) or 'other'."""
    stripped = _FILE_SCHEME_RE.sub("", text, count=1)
    if _URL_RE.match(stripped):
        return "url"
    if _WINDOWS_PATH_RE.match(stripped):
        return "windows"
    return "other"


def _encode_url_path(text: str, *, encode_hash: bool) -> str:
    """Percent-encode unsafe characters, leaving existing %XX escapes untouched."""
    out: list[str] = []
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == "%":
            if _PERCENT_ESCAPE_RE.match(text, i):
                out.append(text[i : i + 3])
                i += 3
                continue
            out.append("%25")
        elif ch == "#" and encode_hash:
            out.append("%23")
        else:
            out.append(_URL_UNSAFE_CHARS.get(ch, ch))
        i += 1
    return "".join(out)


def _join_cross_style(rule: MappingRule, rest: str, old_style: str, new_style: str, context: str) -> str:
    """Join new_prefix and the unmatched remainder when the mapping changes path style.

    A file share -> web URL mapping needs forward slashes, no file:/// scheme and, in
    relationship targets, percent-encoding. The reverse needs backslashes and, in
    relationship targets, the file:/// scheme Excel writes for UNC and drive paths.
    """
    if new_style == "url":
        prefix = rule.new_prefix
        tail = rest.replace("\\", "/")
        if context == "formula":
            tail = tail.replace("%20", " ")
        elif context == "path":
            # A '#' in a Windows file name is literal, so it must not become a URL fragment.
            tail = _encode_url_path(tail, encode_hash=True)
            parts = _URL_SPLIT_RE.match(prefix)
            if parts and not parts.group(3):
                prefix = parts.group(1) + _encode_url_path(parts.group(2), encode_hash=False)
        if not tail:
            return prefix
        return prefix.rstrip("/") + "/" + tail.lstrip("/")

    # new_style == "windows", old_style == "url"
    tail = rest.replace("/", "\\")
    if context == "formula":
        tail = tail.replace("%20", " ")
    new_prefix = _FILE_SCHEME_RE.sub("", rule.new_prefix, count=1)
    joined = new_prefix.rstrip("\\") + "\\" + tail.lstrip("\\") if tail else new_prefix
    if context == "path":
        return "file:///" + joined
    return joined


def _old_prefix_variants(rule: MappingRule, context: str) -> list[str]:
    """Spellings of old_prefix to try. Excel stores spaces as %20 in relationship targets."""
    variants = [rule.old_prefix]
    if context == "path" and " " in rule.old_prefix:
        variants.append(rule.old_prefix.replace(" ", "%20"))
    return variants


def _rewrite_path_like(
    target: str,
    rules: Sequence[MappingRule],
    context: str = "path",
) -> tuple[str, MappingRule | None]:
    # Support file:/// prefix preservation when rule specifies UNC/drive path without file:///
    file_prefix = ""
    remainder = target
    if target.lower().startswith("file:///"):
        file_prefix = target[:8]
        remainder = target[8:]

    for rule in rules:
        old_style = _path_style(rule.old_prefix)
        new_style = _path_style(rule.new_prefix)
        cross_style = {old_style, new_style} == {"url", "windows"}
        for old_prefix in _old_prefix_variants(rule, context):
            variant = rule if old_prefix == rule.old_prefix else MappingRule(old_prefix, rule.new_prefix, rule.case_sensitive)
            if _starts_with_rule(target, variant):
                rest = target[len(old_prefix) :]
                if cross_style:
                    return _join_cross_style(rule, rest, old_style, new_style, context), rule
                return rule.new_prefix + rest, rule
            if file_prefix and not old_prefix.lower().startswith("file://"):
                if _starts_with_rule(remainder, variant):
                    rest = remainder[len(old_prefix) :]
                    if cross_style:
                        return _join_cross_style(rule, rest, old_style, new_style, context), rule
                    return file_prefix + rule.new_prefix + rest, rule

    return target, None


_CONNECTION_VALUE_RE = re.compile(r'''(?P<key>(?:^|;)\s*[^=;"]+=\s*)(?P<value>"[^"]*"|[^;]*)''')


def _rewrite_connection_string(target: str, rules: Sequence[MappingRule]) -> tuple[str, MappingRule | None]:
    # First try full prefix rewrite (e.g. Provider=SQLOLEDB;Data Source=OLDSQL01 -> ...)
    updated, matched = _rewrite_path_like(target, rules, context="connection_string")
    if matched is not None:
        return updated, matched

    # Then a path that is the value of one key: Data Source=\\old\share\db.accdb;...
    hit: MappingRule | None = None

    def _replace_value(match: re.Match[str]) -> str:
        nonlocal hit
        value = match.group("value")
        quote = '"' if len(value) >= 2 and value[0] == value[-1] == '"' else ""
        inner = value[1:-1] if quote else value
        new_inner, rule = _rewrite_path_like(inner, rules, context="connection_string")
        if rule is None:
            return match.group(0)
        if hit is None:
            hit = rule
        return f"{match.group('key')}{quote}{new_inner}{quote}"

    updated = _CONNECTION_VALUE_RE.sub(_replace_value, target)
    if hit is not None:
        return updated, hit

    # Otherwise rewrite individual semicolon-delimited key=value or value tokens cleanly
    for rule in rules:
        flags = 0 if rule.case_sensitive else re.IGNORECASE
        escaped = re.escape(rule.old_prefix)
        pattern = re.compile(rf"(^|[;=])({escaped})(?=$|;)", flags)
        new_target, count = pattern.subn(lambda m: f"{m.group(1)}{rule.new_prefix}", target)
        if count > 0:
            return new_target, rule

    return target, None


# The folder part of a quoted external reference: '<folder>[Book.xlsx]Sheet'!A1.
# Matching the whole folder (not a whitespace-delimited span) keeps folders with
# spaces intact, which matters when the mapping changes slash direction.
_QUOTED_REF_DIR_RE = re.compile(r"'(?P<dir>(?:[^'\[\]]|'')+)(?=\[[^\[\]']+\](?:[^']|'')*'!)")
_FORMULA_REWRITE_RE = re.compile(
    _QUOTED_REF_DIR_RE.pattern + r"|(?P<span>" + _FORMULA_PATH_RE.pattern.replace("(?ix)", "") + r")",
    re.IGNORECASE | re.VERBOSE,
)


def _rewrite_formula_text(text: str, rules: Sequence[MappingRule]) -> tuple[str, MappingRule | None]:
    first_rule: MappingRule | None = None

    def _replace(match: re.Match[str]) -> str:
        nonlocal first_rule
        folder = match.group("dir")
        if folder is not None:
            new_folder, rule = _rewrite_path_like(folder, rules, context="formula")
            if rule is not None and first_rule is None:
                first_rule = rule
            return "'" + new_folder
        span = match.group("span")
        new_span, rule = _rewrite_path_like(span, rules, context="formula")
        if rule is not None and first_rule is None:
            first_rule = rule
        return new_span

    updated = _FORMULA_REWRITE_RE.sub(_replace, text)
    return updated, first_rule


def apply_rules_to_target(
    target: str,
    rules: Sequence[MappingRule],
    mode: str = "path",
) -> tuple[str, MappingRule | None]:
    """Apply sorted MappingRules to a single target according to its context mode."""
    ordered = sort_rules(rules)
    if mode == "path":
        return _rewrite_path_like(target, ordered, context="path")
    if mode == "connection_string":
        return _rewrite_connection_string(target, ordered)
    if mode == "formula":
        return _rewrite_formula_text(target, ordered)
    raise ValueError(f"Unsupported rewrite mode: {mode}")
