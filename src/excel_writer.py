from __future__ import annotations

from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill
from openpyxl.utils import get_column_letter

from .aggregator import calculate_dynamic_columns
from .models import PointSummary


def write_summary_excel(
    summaries: list[PointSummary],
    template_path: str | Path,
    output_path: str | Path,
    sheet_name: str = "Sheet1",
) -> Path:
    summaries = [summary for summary in summaries if not _is_street_like_point(summary.point_name, summary.street)]
    template = Path(template_path)
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    wb = load_workbook(template)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    styles = _template_styles(ws)
    _clear_sheet(ws)
    max_check_count, problem_counts = calculate_dynamic_columns(summaries)
    total_columns = 3 + sum(1 + count for count in problem_counts)

    _build_header(ws, max_check_count, problem_counts, total_columns, styles)
    _write_rows(ws, summaries, problem_counts, styles)
    _apply_dimensions(ws, total_columns, len(summaries) + 3)
    ws.freeze_panes = "D4"

    wb.save(output)
    return output


def _is_street_like_point(point_name: str, street: str) -> bool:
    normalized = "".join(str(point_name).split())
    normalized_street = "".join(str(street).split())
    return normalized.endswith("街道") or normalized == normalized_street


def _clear_sheet(ws) -> None:
    for merged_range in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merged_range))
    if ws.max_row:
        ws.delete_rows(1, ws.max_row)


def _style_from(ws, row: int, column: int) -> dict:
    cell = ws.cell(row=row, column=column)
    return {
        "font": copy(cell.font),
        "fill": copy(cell.fill),
        "border": copy(cell.border),
        "alignment": copy(cell.alignment),
        "number_format": cell.number_format,
        "protection": copy(cell.protection),
    }


def _apply_style(cell, style: dict) -> None:
    cell.font = copy(style["font"])
    cell.fill = copy(style["fill"])
    cell.border = copy(style["border"])
    cell.alignment = copy(style["alignment"])
    cell.number_format = style["number_format"]
    cell.protection = copy(style["protection"])


def _default_styles() -> dict[str, dict]:
    from openpyxl.styles import Side

    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    no_fill = PatternFill(fill_type=None)
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    data_alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    center_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    header_font = Font(name="宋体", size=11, bold=True)
    data_font = Font(name="宋体", size=11, bold=False)

    from openpyxl.styles import Protection

    protection = Protection()

    return {
        "base_header": {"font": header_font, "fill": header_fill, "border": border, "alignment": header_alignment, "number_format": "General", "protection": protection},
        "check_header": {"font": header_font, "fill": header_fill, "border": border, "alignment": header_alignment, "number_format": "General", "protection": protection},
        "date_header": {"font": header_font, "fill": header_fill, "border": border, "alignment": header_alignment, "number_format": "General", "protection": protection},
        "problem_header": {"font": header_font, "fill": header_fill, "border": border, "alignment": header_alignment, "number_format": "General", "protection": protection},
        "data_base": {"font": data_font, "fill": no_fill, "border": border, "alignment": center_alignment, "number_format": "General", "protection": protection},
        "data_date": {"font": data_font, "fill": no_fill, "border": border, "alignment": center_alignment, "number_format": "General", "protection": protection},
        "data_problem": {"font": data_font, "fill": no_fill, "border": border, "alignment": data_alignment, "number_format": "General", "protection": protection},
    }


def _template_styles(ws) -> dict[str, dict]:
    styles = _default_styles()

    if ws.max_row >= 3 and ws.max_column >= 5:
        styles["base_header"] = _style_from(ws, 1, 1)
        styles["check_header"] = _style_from(ws, 1, 4)
        styles["date_header"] = _style_from(ws, 3, 4)
        styles["problem_header"] = _style_from(ws, 3, 5)

    if ws.max_row >= 4:
        styles["data_base"] = _style_from(ws, 4, 1)
        styles["data_date"] = _style_from(ws, 4, 4 if ws.max_column >= 4 else 1)
        styles["data_problem"] = _style_from(ws, 4, 5 if ws.max_column >= 5 else 1)
    else:
        # The bundled template only has a header. In that case, keep borders and
        # alignment but remove header fill/bold so content does not look like a title.
        for name in ("data_base", "data_date", "data_problem"):
            styles[name]["fill"] = PatternFill(fill_type=None)
            styles[name]["font"] = copy(styles["problem_header"]["font"])
            styles[name]["font"] = copy(styles[name]["font"])
            styles[name]["font"].bold = False

    return styles


def _build_header(ws, max_check_count: int, problem_counts: list[int], total_columns: int, styles: dict[str, dict]) -> None:
    base_headers = ["序号", "街道", "小区、胡同"]
    for column, value in enumerate(base_headers, 1):
        cell = ws.cell(row=1, column=column, value=value)
        _apply_style(cell, styles["base_header"])
        ws.merge_cells(start_row=1, start_column=column, end_row=3, end_column=column)

    check_title = ws.cell(row=1, column=4, value="检查情况")
    _apply_style(check_title, styles["check_header"])
    ws.merge_cells(start_row=1, start_column=4, end_row=1, end_column=total_columns)

    column = 4
    for index in range(max_check_count):
        span = 1 + problem_counts[index]
        cell = ws.cell(row=2, column=column, value=f"第{index + 1}次")
        _apply_style(cell, styles["check_header"])
        ws.merge_cells(start_row=2, start_column=column, end_row=2, end_column=column + span - 1)

        date_cell = ws.cell(row=3, column=column, value="检查日期")
        _apply_style(date_cell, styles["date_header"])
        for problem_index in range(problem_counts[index]):
            problem_cell = ws.cell(row=3, column=column + 1 + problem_index, value=f"问题{problem_index + 1}")
            _apply_style(problem_cell, styles["problem_header"])
        column += span

    for row in range(1, 4):
        for col in range(1, total_columns + 1):
            if ws.cell(row=row, column=col).value is None:
                _apply_style(ws.cell(row=row, column=col), styles["check_header"])


def _write_rows(ws, summaries: list[PointSummary], problem_counts: list[int], styles: dict[str, dict]) -> None:
    total_columns = 3 + sum(1 + c for c in problem_counts)
    for row_index, summary in enumerate(summaries, start=4):
        values: dict[int, str | int] = {1: row_index - 3, 2: summary.street, 3: summary.point_name}
        column = 4
        for check_index, problem_count in enumerate(problem_counts):
            if len(summary.checks) > check_index:
                check = summary.checks[check_index]
                values[column] = check.date_display
                for problem_index in range(problem_count):
                    values[column + 1 + problem_index] = check.problems[problem_index] if problem_index < len(check.problems) else ""
            column += 1 + problem_count

        for column_index in range(1, total_columns + 1):
            cell = ws.cell(row=row_index, column=column_index, value=values.get(column_index, ""))
            if column_index <= 3:
                _apply_style(cell, styles["data_base"])
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif ws.cell(row=3, column=column_index).value == "检查日期":
                _apply_style(cell, styles["data_date"])
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                _apply_style(cell, styles["data_problem"])
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)


def _apply_dimensions(ws, total_columns: int, total_rows: int) -> None:
    widths = {1: 6.1, 2: 15.6, 3: 18.0}
    for column in range(1, total_columns + 1):
        letter = get_column_letter(column)
        if column in widths:
            ws.column_dimensions[letter].width = widths[column]
        elif ws.cell(row=3, column=column).value == "检查日期":
            ws.column_dimensions[letter].width = 10.5
        else:
            ws.column_dimensions[letter].width = 18.0

    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 22
    for row in range(4, total_rows + 1):
        ws.row_dimensions[row].height = 42
