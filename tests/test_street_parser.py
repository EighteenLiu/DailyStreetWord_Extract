from src.parser import parse_street


def test_parse_street_from_text():
    street, warning = parse_street("本次检查椿树街道生活垃圾分类情况")

    assert street == "椿树街道"
    assert warning is None


def test_parse_street_from_file_name():
    street, warning = parse_street("正文没有街道", "6.3区级椿树检查日报.doc")

    assert street == "椿树街道"
    assert "文件名" in warning


def test_parse_street_from_default():
    street, warning = parse_street("正文没有街道", "日报.doc", default_street="广安门内")

    assert street == "广安门内街道"
    assert "default_street" in warning

