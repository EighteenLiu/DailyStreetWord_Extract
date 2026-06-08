from __future__ import annotations

from datetime import datetime
from pathlib import Path
import csv

from .models import ParseIssue


class RunLogger:
    def __init__(self, log_dir: str | Path):
        self.log_dir = Path(log_dir)
        self.log_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.run_log_path = self.log_dir / f"run_{stamp}.log"
        self.review_path = self.log_dir / f"review_{stamp}.csv"
        self.warning_path = self.log_dir / f"warnings_{stamp}.log"
        self._review_rows: list[list[str]] = [["file_path", "level", "message"]]
        self.run_log_path.write_text("", encoding="utf-8-sig")
        self.warning_path.write_text("", encoding="utf-8-sig")

    def info(self, message: str) -> None:
        self._append(self.run_log_path, f"INFO {message}")

    def error(self, message: str) -> None:
        self._append(self.run_log_path, f"ERROR {message}")

    def issue(self, issue: ParseIssue) -> None:
        if issue.level == "review":
            self._review_rows.append([issue.file_path, issue.level, issue.message])
        else:
            self._append(self.warning_path, f"{issue.file_path}\t{issue.level}\t{issue.message}")

    def flush(self) -> None:
        if len(self._review_rows) > 1:
            with self.review_path.open("w", encoding="utf-8-sig", newline="") as handle:
                writer = csv.writer(handle)
                writer.writerows(self._review_rows)

    @staticmethod
    def _append(path: Path, text: str) -> None:
        with path.open("a", encoding="utf-8") as handle:
            handle.write(text + "\n")
