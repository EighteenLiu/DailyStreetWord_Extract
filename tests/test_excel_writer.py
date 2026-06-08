from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from src.excel_writer import write_summary_excel
from src.models import PointCheck, PointSummary


def _make_template(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["序号", "街道", "小区、胡同", "检查情况", None, None, None])
    ws.append([None, None, None, "第1次", None, None, None])
    ws.append([None, None, None, "检查日期", "问题1", "问题2", "问题3"])
    ws.append([1, "样例街道", "样例点位", "6月1日", "样例问题", None, None])
    ws.merge_cells("A1:A3")
    ws.merge_cells("B1:B3")
    ws.merge_cells("C1:C3")
    ws.merge_cells("D1:G1")
    ws.merge_cells("D2:G2")

    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="BDD7EE")
    data_fill = PatternFill(fill_type=None)

    for row in range(1, 4):
        for col in range(1, 8):
            cell = ws.cell(row, col)
            cell.font = Font(name="宋体", size=11, bold=True)
            cell.fill = header_fill
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col in range(1, 8):
        cell = ws.cell(4, col)
        cell.font = Font(name="宋体", size=11, bold=False)
        cell.fill = data_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    wb.save(path)


def test_excel_writer_dynamic_header_and_data_style(tmp_path: Path):
    template = tmp_path / "template.xlsx"
    output = tmp_path / "summary.xlsx"
    _make_template(template)
    summaries = [
        PointSummary(
            "椿树街道",
            "前孙公园胡同",
            [
                PointCheck("椿树街道", "前孙公园胡同", "2026-06-03", "6月3日", ["无问题"], "a.docx"),
                PointCheck("椿树街道", "前孙公园胡同", "2026-06-04", "6月4日", ["问题A", "问题B", "问题C", "问题D"], "b.docx"),
            ],
        )
    ]

    write_summary_excel(summaries, template, output)
    ws = load_workbook(output).active

    assert ws["A1"].value == "序号"
    assert ws["D1"].value == "检查情况"
    assert ws["D2"].value == "第1次"
    assert ws["F2"].value == "第2次"
    assert [ws.cell(3, col).value for col in range(6, 11)] == ["检查日期", "问题1", "问题2", "问题3", "问题4"]
    assert ws["A4"].value == 1
    assert ws["C4"].value == "前孙公园胡同"
    assert ws["E4"].value == "无问题"
    assert ws["J4"].value == "问题D"

    assert ws["A1"].fill.fill_type == "solid"
    assert ws["A4"].fill.fill_type is None
    assert ws["E4"].fill.fill_type is None
    assert ws["A4"].font.bold is False
    assert ws["E4"].font.bold is False


def test_excel_writer_filters_street_like_point_names(tmp_path: Path):
    template = tmp_path / "template.xlsx"
    output = tmp_path / "summary.xlsx"
    _make_template(template)
    summaries = [
        PointSummary(
            "什刹海街道",
            "什刹海街道",
            [PointCheck("什刹海街道", "什刹海街道", "2026-06-03", "6月3日", ["无问题"], "bad.docx")],
        ),
        PointSummary(
            "什刹海街道",
            "北火扇胡同（纯箱房小区）",
            [PointCheck("什刹海街道", "北火扇胡同（纯箱房小区）", "2026-06-03", "6月3日", ["无问题"], "ok.docx")],
        ),
    ]

    write_summary_excel(summaries, template, output)
    ws = load_workbook(output).active

    assert ws.max_row == 4
    assert ws["B4"].value == "什刹海街道"
    assert ws["C4"].value == "北火扇胡同（纯箱房小区）"
