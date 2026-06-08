from pathlib import Path

from docx import Document

from src.text_extractor import extract_text


def _make_docx(path: Path, text: str = "北京市西城区城市管理委员会 2026 年 6 月 3 日") -> None:
    doc = Document()
    doc.add_paragraph(text)
    doc.add_paragraph("椿树街道生活垃圾分类检查日报")
    doc.save(path)


def test_word_mode_converts_doc_without_cache(tmp_path: Path, monkeypatch):
    source_doc = tmp_path / "report.doc"
    source_doc.write_bytes(b"legacy doc placeholder")
    converted_docx = tmp_path / "converted.docx"
    _make_docx(converted_docx)

    calls = []

    def fake_convert(path, output_dir):
        calls.append(Path(path).suffix)
        return converted_docx

    monkeypatch.setattr("src.text_extractor.convert_doc_to_docx", fake_convert)

    text = extract_text(source_doc, doc_mode="word", cache_dir=tmp_path / "cache")

    assert calls == [".doc"]
    assert "2026 年 6 月 3 日" in text
    assert not (tmp_path / "cache").exists()


def test_auto_mode_uses_valid_cache(tmp_path: Path, monkeypatch):
    source_doc = tmp_path / "report.doc"
    source_doc.write_bytes(b"legacy doc placeholder")
    cached_docx = tmp_path / "cached.docx"
    _make_docx(cached_docx, "缓存文本")

    monkeypatch.setattr("src.text_extractor.get_cached_docx", lambda path, cache_dir: cached_docx)

    def fail_convert(path, cache_dir):
        raise AssertionError("auto should not convert when cache exists")

    monkeypatch.setattr("src.text_extractor.convert_doc_to_cached_docx", fail_convert)

    text = extract_text(source_doc, doc_mode="auto", cache_dir=tmp_path / "cache")

    assert "缓存文本" in text


def test_auto_mode_converts_and_caches_when_cache_missing(tmp_path: Path, monkeypatch):
    source_doc = tmp_path / "report.doc"
    source_doc.write_bytes(b"legacy doc placeholder")
    converted_docx = tmp_path / "converted.docx"
    _make_docx(converted_docx, "首次转换文本")

    monkeypatch.setattr("src.text_extractor.get_cached_docx", lambda path, cache_dir: None)
    monkeypatch.setattr("src.text_extractor.convert_doc_to_cached_docx", lambda path, cache_dir: converted_docx)

    text = extract_text(source_doc, doc_mode="auto", cache_dir=tmp_path / "cache")

    assert "首次转换文本" in text


def test_pdf_mode_prefers_sibling_pdf(tmp_path: Path, monkeypatch):
    source_doc = tmp_path / "report.doc"
    source_doc.write_bytes(b"legacy doc placeholder")
    sibling_pdf = tmp_path / "report.pdf"
    sibling_pdf.write_bytes(b"%PDF placeholder")

    monkeypatch.setattr("src.text_extractor._extract_pdf_text", lambda path: f"pdf:{Path(path).name}")

    def fail_convert(path, cache_dir):
        raise AssertionError("pdf mode should use sibling pdf first")

    monkeypatch.setattr("src.text_extractor.convert_doc_to_cached_docx", fail_convert)

    assert extract_text(source_doc, doc_mode="pdf", cache_dir=tmp_path / "cache") == "pdf:report.pdf"
