from src.parser import parse_date


def test_parse_full_chinese_date():
    date_key, date_display, warning = parse_date("北京市西城区城市管理委员会 2026 年 6 月 3 日")

    assert date_key == "2026-06-03"
    assert date_display == "6月3日"
    assert warning is None


def test_parse_filename_date_fallback():
    date_key, date_display, warning = parse_date("无正文日期", "6.3区级椿树检查日报.doc")

    assert date_key == "2026-06-03"
    assert date_display == "6月3日"
    assert "文件名" in warning

