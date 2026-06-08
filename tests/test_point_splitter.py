from src.parser import split_point_blocks
from src.parser import parse_report


def test_split_point_blocks():
    text = """
一、居住小区
（一）前孙公园胡同
1.小区整体情况
存在的问题是：无问题。
2.桶站设置情况
（二）梁家园东胡同
1.小区整体情况
存在的问题是：（1）问题A；（2）问题B。
2.桶站设置情况
"""

    blocks = split_point_blocks(text)

    assert [name for name, _block in blocks] == ["前孙公园胡同", "梁家园东胡同"]
    assert "无问题" in blocks[0][1]
    assert "问题A" in blocks[1][1]


def test_parse_report_skips_street_group_as_point_name():
    text = """
北京市西城区城市管理委员会 2026 年 6 月 3 日
什刹海街道生活垃圾分类检查日报
一、居住小区
（一）什刹海街道
1.小区整体情况
存在的问题是：无问题。
2.桶站设置情况
（二）北火扇胡同（纯箱房小区）
1.小区整体情况
存在的问题是：无问题。
2.桶站设置情况
"""

    _report, checks, issues = parse_report("6.3区级什刹海检查日报.docx", text)

    assert [check.point_name for check in checks] == ["北火扇胡同（纯箱房小区）"]
    assert any("跳过疑似街道分组标题" in issue.message for issue in issues)
