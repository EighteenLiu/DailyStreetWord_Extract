from __future__ import annotations

from .models import PointCheck, PointSummary


def aggregate_checks(checks: list[PointCheck]) -> list[PointSummary]:
    grouped: dict[tuple[str, str], PointSummary] = {}
    seen: set[tuple[str, str, str, str]] = set()

    for check in checks:
        dedupe_key = (check.street, check.point_name, check.date_key, check.source_file)
        if dedupe_key in seen:
            continue
        seen.add(dedupe_key)
        key = (check.street, check.point_name)
        grouped.setdefault(key, PointSummary(street=check.street, point_name=check.point_name)).checks.append(check)

    summaries = list(grouped.values())
    for summary in summaries:
        summary.checks.sort(key=lambda c: c.date_key)

    summaries.sort(key=lambda row: (row.street, row.checks[0].date_key if row.checks else "", row.point_name))
    return summaries


def calculate_dynamic_columns(summaries: list[PointSummary]) -> tuple[int, list[int]]:
    if not summaries:
        return 1, [1]

    max_check_count = max(len(row.checks) for row in summaries) or 1
    max_problem_count_by_check_index: list[int] = []
    for check_index in range(max_check_count):
        max_count = max(
            (len(row.checks[check_index].problems) for row in summaries if len(row.checks) > check_index),
            default=1,
        )
        max_problem_count_by_check_index.append(max(1, max_count))
    return max_check_count, max_problem_count_by_check_index

