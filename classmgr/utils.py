"""값 처리 헬퍼 (결측 처리, 숫자/텍스트 정규화, 반 이름 등)"""

import math
import re

from .constants import GANADA_SYLLABLES

_TWO_CHAR_SURNAMES = {
    "남궁", "제갈", "황보", "선우", "사공", "서문", "독고", "동방", "어금",
}

def extract_given_name(full_name) -> str:
    text = norm_text(full_name)
    if not text:
        return ""
    if len(text) >= 3 and text[:2] in _TWO_CHAR_SURNAMES:
        return text[2:].strip()
    if len(text) >= 2:
        return text[1:].strip()
    return text

def class_label(class_idx: int) -> str:
    """0-based 반 인덱스를 '가', '나', ... 형태의 문자열로 변환한다."""
    base_len = len(GANADA_SYLLABLES)
    syl = GANADA_SYLLABLES[class_idx % base_len]
    cycle = class_idx // base_len
    return syl if cycle == 0 else f"{syl}{cycle + 1}"


# ──────────────────────────────────────────────────────────────
# 값 처리 헬퍼 & 학생명단 테이블
# ──────────────────────────────────────────────────────────────
def is_missing(v):
    if v is None:
        return True
    if isinstance(v, float) and math.isnan(v):
        return True
    return False


def norm_text(v):
    if is_missing(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def parse_number(v):
    s = norm_text(v)
    if s == "":
        return None
    try:
        return float(s)
    except ValueError:
        pass
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else None


def format_number(x):
    if abs(x - round(x)) < 1e-9:
        return int(round(x))
    return round(x, 2)


def increment_grade(raw_grade):
    """학년 값에 +1을 적용한다. (예: '3' -> '4', '3학년' -> '4학년')"""
    text = norm_text(raw_grade)
    if not text:
        return ""
    num = parse_number(text)
    if num is not None:
        next_val = int(round(num)) + 1
        if "학년" in text and re.fullmatch(r"\d+\s*학년", text):
            return f"{next_val}학년"
        return str(next_val)
    return f"{text}+1"


def sort_key_code(val):
    s = norm_text(val)
    return (0, int(s)) if s.isdigit() else (1, s)


def norm_header(v):
    return re.sub(r"\s+", "", norm_text(v))
