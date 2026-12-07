# -*- coding: utf-8 -*-
"""Score styling and comparison rules for report cards."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Optional


@dataclass
class ScoringThresholds:
    staff_green_min: float = 5.0
    staff_red_max: float = 4.0
    arrow_diff_min: float = 2.0


DEFAULT_THRESHOLDS = ScoringThresholds()


def _to_float(value) -> Optional[float]:
    if value is None or value == "":
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def staff_css_class(score, thresholds: ScoringThresholds = DEFAULT_THRESHOLDS) -> str:
    val = _to_float(score)
    if val is None:
        return ""
    if val >= thresholds.staff_green_min:
        return "green"
    if val < thresholds.staff_red_max:
        return "red"
    return ""


def self_vs_staff_arrow(
    self_score,
    staff_score,
    thresholds: ScoringThresholds = DEFAULT_THRESHOLDS,
) -> str:
    self_val = _to_float(self_score)
    staff_val = _to_float(staff_score)
    # 0 counts as an empty cell, so it never produces an arrow.
    if not self_val or not staff_val or self_val != self_val or staff_val != staff_val:
        return ""
    # Compare the scores as printed on the card (1 decimal). Without rounding,
    # pairs such as 3.1 vs 5.1 give 1.9999… and the arrow was silently dropped.
    diff = round(round(self_val, 1) - round(staff_val, 1), 1)
    if diff >= thresholds.arrow_diff_min:
        return "▲"
    if diff <= -thresholds.arrow_diff_min:
        return "▼"
    return ""


def group_average(staff_scores: list) -> str:
    """Cohort mean of staff scores for one question. Empty, NaN and 0 are ignored."""
    nums = [_to_float(s) for s in staff_scores]
    nums = [n for n in nums if n is not None and n == n and n != 0]
    if not nums:
        return ""
    return str(round(sum(nums) / len(nums), 1))


def format_score(score) -> str:
    val = _to_float(score)
    if val is None:
        return ""
    if val == int(val):
        return str(int(val))
    return str(val)
