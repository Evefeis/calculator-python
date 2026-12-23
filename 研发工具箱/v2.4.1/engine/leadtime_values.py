"""Normalize week-based lead times without interpreting days or months as weeks."""

from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
import re
from unicodedata import normalize


@dataclass(frozen=True)
class LeadTime:
    text: str
    low: Decimal
    high: Decimal


_NUMBER = r"(?:\d+(?:\.\d+)?|\.\d+)"
_UNIT = r"(?:w(?:eeks?)?|(?:个\s*)?(?:周|星期))"
_WEEK_VALUE = re.compile(
    rf"^\s*(?:约|大约|预计)?\s*({_NUMBER})\s*(?:{_UNIT})?\s*"
    rf"(?:[-~～—–至到]\s*({_NUMBER})\s*)?(?:{_UNIT})?\s*[.。]?\s*$",
    re.IGNORECASE,
)
_SPLIT = re.compile(r"[、,，;；/\n]+")


def _number_text(number):
    return format(number, "f").rstrip("0").rstrip(".") if number % 1 else str(int(number))


def parse_week_value(value):
    """Return LeadTime or None; do not silently interpret unsupported units."""
    if value is None or isinstance(value, bool):
        return None
    match = _WEEK_VALUE.fullmatch(normalize("NFKC", str(value)).strip())
    if not match:
        return None
    try:
        first = Decimal(match.group(1))
        second = Decimal(match.group(2)) if match.group(2) is not None else first
    except InvalidOperation:
        return None
    if not first.is_finite() or not second.is_finite() or first < 0 or second < first:
        return None
    text = _number_text(first)
    if second != first:
        text += "-" + _number_text(second)
    return LeadTime(text + "w", first, second)


def parse_week_values(value):
    """Read a cell containing one or several comma-separated week values.

    Return both recognised values and any unrecognised fragments so callers can
    surface ambiguous data rather than silently discarding it.
    """
    if value is None or str(value).strip() == "":
        return [], []
    parsed, unknown = [], []
    for piece in _SPLIT.split(str(value)):
        piece = piece.strip()
        if not piece:
            continue
        result = parse_week_value(piece)
        if result is None:
            unknown.append(piece)
        else:
            parsed.append(result)
    return parsed, unknown
