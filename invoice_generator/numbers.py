"""Numbers as people type them in a spreadsheet: "1,200.50", "1.200,50", "350 د.أ", "٣٥٠".

A number on an invoice is never guessed: text with a second number in it ("10 x 5") is refused.
"""

from __future__ import annotations

import re
from collections.abc import Iterable
from decimal import Decimal, InvalidOperation
from typing import Any

# Arabic decimal and thousands marks, and the spaces used between thousands
_MARKS = str.maketrans({"\u066b": ".", "\u066c": ",", "\u00a0": " ", "\u202f": " ", "\u2009": " ", "\u2212": "-",
                        "\u200e": None, "\u200f": None, "\u061c": None})
# An optional currency or word, the number, an optional currency or unit. A dot that ends a word
# ("Rs.100", "د.أ 350") belongs to the word.
_NUMBER = re.compile(r"(?P<before>(?:[^\W\d_][^\d\s\-+(]*|[^\w\s.,%\-+()]+)?)\s*"
                     r"(?P<open>\()?\s*(?P<sign>[-+])?\s*(?P<between>[^\w\s.,%\-+()]*)\s*"
                     r"(?P<number>\d[\d.,' ]*|[.,]\d+)\s*(?P<close>\))?\s*(?P<after>[^\d%()]*)")
_DECIMAL_COMMA = re.compile(r"\d,\d{1,2}(?!\d)(?![.,])")
_DECIMAL_POINT = re.compile(r"\d\.\d{1,2}(?!\d)(?![.,])")


def uses_decimal_comma(values: Iterable[str]) -> bool:
    """Whether a file writes 12,50 for twelve and a half: some number says so and none says otherwise."""
    comma = False
    for value in values:
        text = str(value).translate(_MARKS)
        if _DECIMAL_POINT.search(text):
            return False
        comma = comma or bool(_DECIMAL_COMMA.search(text))
    return comma


def _plain(digits: str, decimal_comma: bool) -> str:
    """ "1.200,50" → "1200.50". Raises ValueError when the groups make no sense."""
    digits = digits.strip()
    if " " in digits or "'" in digits:
        if not re.fullmatch(r"\d{1,3}(?:[ ']\d{3})+(?:[.,]\d+)?", digits):
            raise ValueError
        digits = re.sub(r"[ ']", "", digits)
    marks = {mark: digits.count(mark) for mark in ".,"}
    if marks["."] and marks[","]:
        point = max(".,", key=digits.rfind)
    elif not (marks["."] or marks[","]):
        return digits
    else:
        mark = "." if marks["."] else ","
        head, _, tail = digits.partition(mark)
        if marks[mark] > 1:
            point = "," if mark == "." else "."  # 1.200.000: only thousands repeat
        elif mark == "," and not decimal_comma and len(tail) == 3 and head.strip("0"):
            point = "."  # 1,200
        elif mark == "." and decimal_comma and len(tail) == 3 and head.strip("0"):
            point = ","  # 1.200 in a file that writes 12,50
        else:
            point = mark
    group = "," if point == "." else "."
    whole, _, fraction = digits.partition(point)
    if group in whole and not re.fullmatch(rf"\d{{1,3}}(?:{re.escape(group)}\d{{2,3}})*{re.escape(group)}\d{{3}}", whole):
        raise ValueError
    if not re.fullmatch(r"\d*", fraction):
        raise ValueError
    return f"{whole.replace(group, '') or '0'}.{fraction or '0'}" if point in digits else whole.replace(group, "")


def parse_decimal(value: Any, name: str, decimal_comma: bool = False) -> Decimal:
    """The number in a cell. decimal_comma: how to read 1,250 and 1.250, which alone can mean either."""
    if isinstance(value, (int, Decimal)) and not isinstance(value, bool):
        number = Decimal(value)
        if number.is_finite():
            return number
    text = str(value if value is not None else "").strip()
    if not text:
        raise ValueError(f"{name} is missing")
    match = _NUMBER.fullmatch(text.translate(_MARKS).strip())
    if not match or bool(match["open"]) != bool(match["close"]):
        raise ValueError(f"{name} {text!r} is not a number")
    try:
        number = Decimal(_plain(match["number"], decimal_comma))
    except (ValueError, InvalidOperation):
        raise ValueError(f"{name} {text!r} is not a number") from None
    return -number if match["sign"] == "-" or match["open"] or match["after"].strip() == "-" else number
