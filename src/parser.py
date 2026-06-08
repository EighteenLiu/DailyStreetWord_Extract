from __future__ import annotations

import re
from pathlib import Path

from .models import ParseIssue, PointCheck, RawReport
from .utils import compact_problem_space, date_parts_to_values, ensure_street_suffix, normalize_text, strip_problem_prefix

DATE_RE = re.compile(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日")
FILENAME_DATE_RE = re.compile(r"(?<!\d)(\d{1,2})[.月](\d{1,2})(?:日)?(?!\d)")
STREET_RE = re.compile(r"([\u4e00-\u9fa5]{2,12})街道")
FILENAME_STREET_RE = re.compile(r"区级([\u4e00-\u9fa5]{2,12})检查日报")
POINT_HEADER_RE = re.compile(r"^（[一二三四五六七八九十百]+）\s*(.+?)\s*$")
PROBLEM_RE = re.compile(
    r"存在的问题是[:：]\s*(.*?)(?="
    r"\n\s*(?:（1）)?小区宣传氛围"
    r"|\n\s*(?:（2）)?小区公示牌"
    r"|\n\s*(?:（3）)?装修垃圾投放点设置"
    r"|\n\s*(?:（4）)?大件垃圾投放点设置"
    r"|\n\s*2[.．、]\s*桶站设置情况"
    r"|\n\s*3[.．、]\s*居民投放情况"
    r"|\n\s*[一二三四五六七八九十]+[、.．]"
    r"|\Z)",
    re.S,
)


def parse_date(text: str, file_name: str = "") -> tuple[str | None, str | None, str | None]:
    match = DATE_RE.search(text)
    if match:
        date_key, date_display = date_parts_to_values(*match.groups())
        return date_key, date_display, None

    filename_match = FILENAME_DATE_RE.search(file_name)
    if filename_match:
        month, day = filename_match.groups()
        date_key, date_display = date_parts_to_values("2026", month, day)
        return date_key, date_display, "日期来自文件名推断，年份默认使用 2026"

    return None, None, "无法提取检查日期"


def parse_street(text: str, file_name: str = "", default_street: str = "") -> tuple[str | None, str | None]:
    for match in STREET_RE.finditer(text):
        candidate = _clean_street_candidate(match.group(1))
        if candidate:
            return ensure_street_suffix(candidate), None

    filename_match = FILENAME_STREET_RE.search(file_name)
    if filename_match:
        return ensure_street_suffix(filename_match.group(1)), "街道来自文件名推断"

    if default_street:
        return ensure_street_suffix(default_street), "街道来自 default_street 配置"

    return None, "无法提取街道"


def _clean_street_candidate(candidate: str) -> str:
    candidate = candidate.strip()
    for marker in ("检查", "属于", "位于", "辖区", "本次", "此次"):
        if marker in candidate:
            candidate = candidate.split(marker)[-1].strip()

    blocked = ("没有", "无法", "提取", "默认", "字段", "正文")
    if not candidate or any(word in candidate for word in blocked):
        return ""
    if len(candidate) > 6:
        return ""
    return candidate


def split_point_blocks(text: str) -> list[tuple[str, str]]:
    lines = normalize_text(text).splitlines()
    headers: list[tuple[int, str]] = []

    for index, line in enumerate(lines):
        match = POINT_HEADER_RE.match(line.strip())
        if not match:
            continue
        point_name = match.group(1).strip()
        if _looks_like_point_header(lines, index):
            headers.append((index, point_name))

    blocks: list[tuple[str, str]] = []
    for pos, (start, point_name) in enumerate(headers):
        end = headers[pos + 1][0] if pos + 1 < len(headers) else len(lines)
        block = "\n".join(lines[start + 1 : end]).strip()
        blocks.append((point_name, block))
    return blocks


def _looks_like_point_header(lines: list[str], index: int) -> bool:
    window = "\n".join(lines[index : min(len(lines), index + 8)])
    markers = ["小区整体情况", "存在的问题是", "桶站设置情况", "居民投放情况"]
    return any(marker in window for marker in markers)


def _is_invalid_point_name(point_name: str, street: str) -> bool:
    normalized = re.sub(r"\s+", "", point_name)
    normalized_street = re.sub(r"\s+", "", street)
    return normalized.endswith("街道") or normalized == normalized_street


def extract_problems(block: str) -> list[str]:
    match = PROBLEM_RE.search(block)
    if not match:
        return ["未识别"]
    return split_problems(match.group(1))


def split_problems(text: str) -> list[str]:
    normalized = strip_problem_prefix(text)
    if not normalized or "无问题" in normalized:
        return ["无问题"]

    numbered_parts = re.split(r"（\d+）", normalized)
    if len(numbered_parts) > 1:
        problems = [compact_problem_space(part) for part in numbered_parts if compact_problem_space(part)]
        return problems or ["未识别"]

    parts = re.split(r"[；;。]\s*", normalized)
    problems = [compact_problem_space(part) for part in parts if compact_problem_space(part)]
    return problems or [compact_problem_space(normalized)] or ["未识别"]


def parse_report(file_path: str | Path, text: str, default_street: str = "") -> tuple[RawReport | None, list[PointCheck], list[ParseIssue]]:
    path = Path(file_path)
    issues: list[ParseIssue] = []
    normalized_text = normalize_text(text)

    date_key, date_display, date_warning = parse_date(normalized_text, path.name)
    if date_warning:
        issues.append(ParseIssue(str(path), "warning", date_warning))

    street, street_warning = parse_street(normalized_text, path.name, default_street=default_street)
    if street_warning:
        issues.append(ParseIssue(str(path), "warning", street_warning))

    if not date_key or not date_display or not street:
        issues.append(ParseIssue(str(path), "review", "缺少日期或街道，文件进入人工复核清单"))
        return None, [], issues

    report = RawReport(
        file_path=str(path),
        file_name=path.name,
        text=normalized_text,
        report_date_key=date_key,
        report_date_display=date_display,
        street=street,
    )

    blocks = split_point_blocks(normalized_text)
    if not blocks:
        issues.append(ParseIssue(str(path), "review", "未识别到点位标题"))
        return report, [], issues

    checks: list[PointCheck] = []
    for point_name, block in blocks:
        if _is_invalid_point_name(point_name, street):
            issues.append(ParseIssue(str(path), "review", f"跳过疑似街道分组标题：{point_name}"))
            continue
        checks.append(
            PointCheck(
                street=street,
                point_name=point_name,
                date_key=date_key,
                date_display=date_display,
                problems=extract_problems(block),
                source_file=path.name,
            )
        )
    return report, checks, issues
