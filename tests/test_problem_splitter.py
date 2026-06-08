from src.parser import extract_problems, split_problems


def test_split_no_problem():
    assert split_problems("无问题。") == ["无问题"]


def test_split_numbered_problems():
    assert split_problems("（1）问题A；（2）问题B。") == ["问题A", "问题B"]


def test_clean_spaces_inside_problem():
    assert split_problems("居民自主投放不准确 3 处。") == ["居民自主投放不准确3处"]


def test_strip_dirty_point_problem_prefix():
    assert split_problems("财银小区1-3存在的问题是：（1）居民自主投放不准确 2 处。") == ["居民自主投放不准确2处"]


def test_strip_dirty_point_problem_prefix_without_numbering():
    assert split_problems("财银小区1-3存在的问题是：居民自主投放不准确 2 处。") == ["居民自主投放不准确2处"]


def test_extract_summary_problem_only():
    block = """
1.小区整体情况
存在的问题是：（1）问题A；（2）问题B。
2.桶站设置情况
后续描述不应进入问题列
"""

    assert extract_problems(block) == ["问题A", "问题B"]


def test_extract_summary_problem_stops_at_bare_publicity_heading():
    block = """
1.小区整体情况
存在的问题是：（1）居民自主投放不准确2处。
小区宣传氛围：
小区公示牌：
2.桶站设置情况
"""

    assert extract_problems(block) == ["居民自主投放不准确2处"]
