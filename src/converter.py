from __future__ import annotations

import json
import shutil
import tempfile
from hashlib import sha1
from pathlib import Path


class ConversionError(RuntimeError):
    pass


def convert_doc_to_docx_with_word(file_path: str | Path, output_dir: str | Path) -> Path:
    source = Path(file_path).resolve()
    target_dir = Path(output_dir).resolve()
    target_dir.mkdir(parents=True, exist_ok=True)
    target = target_dir / f"{source.stem}.docx"

    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise ConversionError("未安装 pywin32，无法调用 Microsoft Word 转换 .doc") from exc

    word = None
    pythoncom.CoInitialize()
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        document = word.Documents.Open(
            str(source),
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
        )
        try:
            # 16 is wdFormatXMLDocument, the .docx format.
            document.SaveAs2(str(target), FileFormat=16)
        finally:
            document.Close(False)
    except Exception as exc:
        raise ConversionError(f"Microsoft Word 转换 .doc 失败：{exc}") from exc
    finally:
        if word is not None:
            word.Quit()
        pythoncom.CoUninitialize()

    if not target.exists():
        raise ConversionError("Microsoft Word 转换完成但未找到生成的 docx 文件")
    return target


def get_cached_docx(file_path: str | Path, cache_dir: str | Path) -> Path | None:
    source = Path(file_path).resolve()
    docx_path, meta_path = _cache_paths(source, cache_dir)
    if not docx_path.exists() or not meta_path.exists():
        return None

    try:
        metadata = json.loads(meta_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None

    stat = source.stat()
    if (
        metadata.get("source_path") == str(source)
        and metadata.get("source_mtime_ns") == stat.st_mtime_ns
        and metadata.get("source_size") == stat.st_size
    ):
        return docx_path
    return None


def convert_doc_to_cached_docx(file_path: str | Path, cache_dir: str | Path) -> Path:
    source = Path(file_path).resolve()
    target, meta_path = _cache_paths(source, cache_dir)
    target.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="daily_report_word_") as temp_dir:
        converted = convert_doc_to_docx_with_word(source, temp_dir)
        shutil.copy2(converted, target)

    stat = source.stat()
    metadata = {
        "source_path": str(source),
        "source_mtime_ns": stat.st_mtime_ns,
        "source_size": stat.st_size,
    }
    meta_path.write_text(json.dumps(metadata, ensure_ascii=False, indent=2), encoding="utf-8")
    return target


def convert_doc_to_docx(file_path: str | Path, output_dir: str | Path) -> Path:
    return convert_doc_to_docx_with_word(file_path, output_dir)


def _cache_paths(source: Path, cache_dir: str | Path) -> tuple[Path, Path]:
    digest = sha1(str(source).encode("utf-8")).hexdigest()[:16]
    safe_stem = "".join(char if char.isalnum() else "_" for char in source.stem)[:80]
    base = Path(cache_dir).resolve() / f"{safe_stem}_{digest}"
    return base.with_suffix(".docx"), base.with_suffix(".json")
