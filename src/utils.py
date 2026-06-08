from __future__ import annotations

import re


def normalize_text(text: str) -> str:
    text = text.replace("\u3000", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\s*\n\s*", "\n", text)
    return text.strip()


def compact_problem_space(text: str) -> str:
    text = normalize_text(text)
    text = strip_problem_prefix(text)
    text = re.sub(r"(?<=\d)\s+(?=[处个项条类])", "", text)
    text = re.sub(r"\s+", "", text)
    return text.strip(" ；;。.\n\t")


def strip_problem_prefix(text: str) -> str:
    text = normalize_text(text)
    text = re.sub(r"^[^；;。\n]{0,80}?存在的问题是[:：]\s*", "", text)
    text = re.sub(r"^[^；;。\n]{0,80}?存在问题[:：]\s*", "", text)
    return text


def date_parts_to_values(year: str, month: str, day: str) -> tuple[str, str]:
    y, m, d = int(year), int(month), int(day)
    return f"{y:04d}-{m:02d}-{d:02d}", f"{m}月{d}日"


def ensure_street_suffix(name: str) -> str:
    name = name.strip()
    return name if name.endswith("街道") else f"{name}街道"
