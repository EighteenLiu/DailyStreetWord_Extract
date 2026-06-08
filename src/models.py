from __future__ import annotations

from dataclasses import dataclass, field


@dataclass
class RawReport:
    file_path: str
    file_name: str
    text: str
    report_date_key: str
    report_date_display: str
    street: str


@dataclass
class PointCheck:
    street: str
    point_name: str
    date_key: str
    date_display: str
    problems: list[str]
    source_file: str


@dataclass
class PointSummary:
    street: str
    point_name: str
    checks: list[PointCheck] = field(default_factory=list)


@dataclass
class ParseIssue:
    file_path: str
    level: str
    message: str

