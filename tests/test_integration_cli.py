from pathlib import Path

from docx import Document
from openpyxl import load_workbook

from main import build_parser, run


def _make_report(path: Path, title_date: str, street: str, first_problem: str) -> None:
    doc = Document()
    doc.add_paragraph(f"北京市西城区城市管理委员会 {title_date}")
    doc.add_paragraph(f"{street}生活垃圾分类检查日报")
    doc.add_paragraph("一、居住小区")
    doc.add_paragraph("（一）前孙公园胡同")
    doc.add_paragraph("1.小区整体情况")
    doc.add_paragraph(f"存在的问题是：{first_problem}")
    doc.add_paragraph("2.桶站设置情况")
    doc.add_paragraph("（二）梁家园东胡同")
    doc.add_paragraph("1.小区整体情况")
    doc.add_paragraph("存在的问题是：无问题。")
    doc.add_paragraph("2.桶站设置情况")
    doc.save(path)


def test_cli_end_to_end(tmp_path: Path):
    input_dir = tmp_path / "input"
    output = tmp_path / "out.xlsx"
    log_dir = tmp_path / "logs"
    cache_dir = tmp_path / "cache"
    input_dir.mkdir()
    _make_report(input_dir / "6.3区级椿树检查日报.docx", "2026 年 6 月 3 日", "椿树街道", "居民自主投放不准确 3 处。")
    _make_report(input_dir / "6.4区级椿树检查日报.docx", "2026 年 6 月 4 日", "椿树街道", "（1）问题A；（2）问题B。")

    args = build_parser().parse_args(
        [
            "--input",
            str(input_dir),
            "--template",
            "template/点位提取汇总_模板.xlsx",
            "--output",
            str(output),
            "--log-dir",
            str(log_dir),
            "--cache-dir",
            str(cache_dir),
        ]
    )

    assert run(args) == 0
    ws = load_workbook(output).active
    assert ws["A4"].value == 1
    assert ws["B4"].value == "椿树街道"
    assert ws["C4"].value == "前孙公园胡同"
    assert ws["D4"].value == "6月3日"
    assert ws["E4"].value == "居民自主投放不准确3处"
    assert ws["F4"].value == "6月4日"
    assert ws["G4"].value == "问题A"
    assert ws["H4"].value == "问题B"
    assert any(log_dir.glob("run_*.log"))
