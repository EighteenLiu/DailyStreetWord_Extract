from pathlib import Path

from main import discover_files


def test_discover_files_supports_pdf_and_deduplicates_same_stem(tmp_path: Path):
    nested = tmp_path / "nested"
    nested.mkdir()
    (nested / "6.3区级椿树检查日报.doc").write_text("doc", encoding="utf-8")
    (nested / "6.3区级椿树检查日报.pdf").write_text("pdf", encoding="utf-8")
    (nested / "6.4区级椿树检查日报.pdf").write_text("pdf", encoding="utf-8")

    files = discover_files(tmp_path, recursive=True)

    assert [path.name for path in files] == ["6.3区级椿树检查日报.doc", "6.4区级椿树检查日报.pdf"]
