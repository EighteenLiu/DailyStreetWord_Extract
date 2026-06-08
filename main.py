from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path

from src.aggregator import aggregate_checks
from src.excel_writer import write_summary_excel
from src.logger import RunLogger
from src.models import PointCheck
from src.parser import parse_report
from src.text_extractor import extract_text


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="批量提取生活垃圾分类检查日报并生成点位汇总表")
    parser.add_argument("--input", default="./input", help="日报文件目录")
    parser.add_argument("--template", default="./template/点位提取汇总_模板.xlsx", help="Excel 模板路径")
    parser.add_argument("--output", default="", help="输出 xlsx 路径；为空时自动生成文件名")
    parser.add_argument("--sheet-name", default="Sheet1", help="模板工作表名称")
    parser.add_argument("--default-street", default="", help="无法识别街道时使用的默认街道")
    parser.add_argument("--recursive", action="store_true", help="递归扫描输入目录")
    parser.add_argument("--log-dir", default="./logs", help="日志输出目录")
    parser.add_argument(
        "--doc-mode",
        choices=["word", "pdf", "auto"],
        default="auto",
        help="DOC 解析模式：word 最准确但慢；pdf 优先读同名 PDF；auto 优先读缓存，否则 Word 转换",
    )
    parser.add_argument("--cache-dir", default="./cache/docx", help="auto/pdf 模式下的 DOCX 转换缓存目录")
    return parser


def discover_files(input_dir: str | Path, recursive: bool = False) -> list[Path]:
    root = Path(input_dir)
    pattern = "**/*" if recursive else "*"
    priority = {".docx": 0, ".doc": 1, ".pdf": 2}
    selected: dict[tuple[str, str], Path] = {}
    for path in sorted(root.glob(pattern)):
        suffix = path.suffix.lower()
        if not path.is_file() or suffix not in priority or path.name.startswith("~$"):
            continue
        key = (str(path.parent.resolve()).lower(), path.stem.lower())
        current = selected.get(key)
        if current is None or priority[suffix] < priority[current.suffix.lower()]:
            selected[key] = path
    return sorted(selected.values())


def default_output_path() -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return Path("output") / f"点位提取汇总表_{stamp}.xlsx"


def run(args: argparse.Namespace) -> int:
    logger = RunLogger(args.log_dir)
    files = discover_files(args.input, recursive=args.recursive)
    if not files:
        logger.error(f"未在 {args.input} 找到 doc/docx/pdf 日报文件")
        logger.flush()
        print(f"未在 {args.input} 找到 doc/docx/pdf 日报文件")
        return 1

    all_checks: list[PointCheck] = []
    for file_path in files:
        try:
            text = extract_text(file_path, doc_mode=args.doc_mode, cache_dir=args.cache_dir)
            _report, checks, issues = parse_report(file_path, text, default_street=args.default_street)
            for issue in issues:
                logger.issue(issue)
            if checks:
                all_checks.extend(checks)
                logger.info(f"{file_path} 解析成功，点位 {len(checks)} 个")
            else:
                logger.error(f"{file_path} 未生成点位记录")
        except Exception as exc:
            logger.error(f"{file_path} 处理失败：{exc}")

    if not all_checks:
        logger.flush()
        print("没有成功解析到点位记录，请查看 logs 目录。")
        return 2

    summaries = aggregate_checks(all_checks)
    output = Path(args.output) if args.output else default_output_path()
    output_path = write_summary_excel(summaries, args.template, output, sheet_name=args.sheet_name)
    logger.info(f"输出完成：{output_path}，汇总点位 {len(summaries)} 个")
    logger.flush()
    print(f"输出完成：{output_path}")
    print(f"汇总点位：{len(summaries)}")
    print(f"日志目录：{Path(args.log_dir).resolve()}")
    return 0


def main() -> int:
    return run(build_parser().parse_args())


if __name__ == "__main__":
    raise SystemExit(main())
