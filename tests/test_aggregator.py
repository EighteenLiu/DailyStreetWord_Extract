from src.aggregator import aggregate_checks, calculate_dynamic_columns
from src.models import PointCheck


def test_aggregate_and_sort_checks():
    checks = [
        PointCheck("椿树街道", "B点", "2026-06-04", "6月4日", ["问题1"], "b.docx"),
        PointCheck("椿树街道", "A点", "2026-06-03", "6月3日", ["无问题"], "a.docx"),
        PointCheck("椿树街道", "A点", "2026-06-05", "6月5日", ["问题1", "问题2"], "c.docx"),
    ]

    summaries = aggregate_checks(checks)

    assert [summary.point_name for summary in summaries] == ["A点", "B点"]
    assert [check.date_key for check in summaries[0].checks] == ["2026-06-03", "2026-06-05"]
    assert calculate_dynamic_columns(summaries) == (2, [1, 2])

