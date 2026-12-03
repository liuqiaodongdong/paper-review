#!/usr/bin/env python3
"""Deterministic table, number, sample-size, and manuscript hygiene auditor.

Supports both GitHub-Flavored Markdown pipe tables (e.g., from extract_docx.py
or plain .md manuscripts) and HTML <table> blocks (e.g., from MinerU Markdown).
Uses only Python standard library.

Usage:
    python audit_tables.py <manuscript.md> [--json <out.json>]
"""

import argparse
import html
import json
import math
import re
import sys
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


# ---------------------------------------------------------------------------
# Text normalization helpers
# ---------------------------------------------------------------------------

def clean_cell(text: str) -> str:
    text = html.unescape(text or "")
    text = re.sub(r"<[^>]+>", " ", text)
    # Strip simple LaTeX math wrappers while keeping signs/numbers/stars
    text = text.replace(r"\%", "%").replace(r"\*", "*").replace(r"\_", "_")
    text = re.sub(r"\$\s*([^$]+?)\s*\$", r"\1", text)
    text = text.replace("^", "").replace("{", "").replace("}", "")
    text = text.replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-")
    text = text.replace("\u00a0", " ").replace("\u200b", "")
    text = re.sub(r"\s+", " ", text).strip()
    return text


NUM_RE = re.compile(r"^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][+-]?\d+)?$")
COEF_RE = re.compile(
    r"^(?P<num>[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*(?P<stars>\*{1,3})?$"
)
COEF_WITH_BRACKET_RE = re.compile(
    r"^(?P<num>[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*(?P<stars>\*{1,3})?"
    r"\s*[\(\[]\s*(?P<stat>[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*[\)\]]$"
)
BRACKET_ONLY_RE = re.compile(
    r"^[\(\[]\s*(?P<stat>[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*[\)\]]$"
)


def parse_float(s: str) -> Optional[float]:
    s = clean_cell(s).replace(",", "").replace(" ", "")
    if not s or not NUM_RE.match(s):
        return None
    try:
        v = float(s)
        return v if math.isfinite(v) else None
    except ValueError:
        return None


# ---------------------------------------------------------------------------
# Dual-format Table Parser (HTML <table> + GFM Pipe Tables)
# ---------------------------------------------------------------------------

class SimpleHTMLTableParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.rows: List[List[str]] = []
        self._cur_row: Optional[List[str]] = None
        self._cur_cell: Optional[List[str]] = None
        self._cur_colspan: int = 1

    def handle_starttag(self, tag: str, attrs: List[Tuple[str, Optional[str]]]) -> None:
        t = tag.lower()
        if t == "tr":
            self._cur_row = []
        elif t in ("td", "th") and self._cur_row is not None:
            self._cur_cell = []
            self._cur_colspan = 1
            for k, v in attrs:
                if k.lower() == "colspan" and v and v.isdigit():
                    self._cur_colspan = max(1, min(int(v), 20))
        elif t == "br" and self._cur_cell is not None:
            self._cur_cell.append(" ")

    def handle_data(self, data: str) -> None:
        if self._cur_cell is not None:
            self._cur_cell.append(data)

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("td", "th") and self._cur_cell is not None and self._cur_row is not None:
            val = clean_cell("".join(self._cur_cell))
            self._cur_row.append(val)
            for _ in range(self._cur_colspan - 1):
                self._cur_row.append("")
            self._cur_cell = None
            self._cur_colspan = 1
        elif t == "tr" and self._cur_row is not None:
            if any(c != "" for c in self._cur_row):
                self.rows.append(self._cur_row)
            self._cur_row = None


def parse_html_table(raw_html: str) -> List[List[str]]:
    p = SimpleHTMLTableParser()
    p.feed(raw_html)
    return p.rows


def split_md_row(line: str) -> List[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [clean_cell(c) for c in s.split("|")]


def is_md_separator(line: str) -> bool:
    s = line.strip()
    if "|" not in s:
        return False
    cells = [c.strip() for c in s.strip("|").split("|")]
    return len(cells) >= 2 and all(re.match(r"^:?-{2,}:?$", c) for c in cells if c != "")


def extract_tables(text: str) -> List[Dict[str, Any]]:
    lines = text.splitlines()
    tables: List[Dict[str, Any]] = []

    def get_context(start_line: int, end_line: int) -> Tuple[str, str]:
        # Title: look up to 5 non-empty lines before table
        pre: List[str] = []
        i = start_line - 1
        while i >= 0 and len(pre) < 4:
            s = lines[i].strip()
            if s and not s.startswith("</table>"):
                pre.append(s)
            i -= 1
        pre.reverse()
        title = " | ".join(pre)

        # Notes: look up to 6 non-empty lines after table, keeping only note-like lines
        post: List[str] = []
        j = end_line + 1
        while j < len(lines) and len(post) < 6:
            s = lines[j].strip()
            if s.startswith("<table") or (s.startswith("|") and "|" in s[1:]):
                break
            if re.match(r"^#{1,6}\s+", s):
                break
            if s:
                is_note_line = bool(
                    re.match(r"^(\*{1,3}|注[：:\s]|notes?[：:\.\s]|source[：:\.\s]|数据来源|\(|standard\s+errors?|t[\-\s]?stat)", s, re.I)
                    or re.search(r"(parenthes|brackets|括号内|标准误|显著性|denote.*significan|p\s*<\s*0\.0)", s, re.I)
                )
                if is_note_line:
                    post.append(s)
                else:
                    # Stop as soon as normal body paragraph resumes
                    break
            j += 1
        notes = clean_cell(" ".join(post))
        return clean_cell(title), notes

    # 1. HTML tables
    n = len(lines)
    i = 0
    html_ranges: List[Tuple[int, int]] = []
    while i < n:
        if "<table" in lines[i].lower():
            start = i
            buf = [lines[i]]
            while i < n and "</table>" not in lines[i].lower():
                i += 1
                if i < n:
                    buf.append(lines[i])
            end = min(i, n - 1)
            rows = parse_html_table("\n".join(buf))
            if rows:
                title, notes = get_context(start, end)
                tables.append({
                    "index": 0,
                    "format": "html",
                    "line_start": start + 1,
                    "line_end": end + 1,
                    "title": title,
                    "notes": notes,
                    "rows": rows,
                })
                html_ranges.append((start, end))
        i += 1

    # 2. Markdown pipe tables (outside HTML ranges)
    def in_html(idx: int) -> bool:
        return any(a <= idx <= b for a, b in html_ranges)

    i = 0
    while i < n - 1:
        if not in_html(i) and "|" in lines[i] and is_md_separator(lines[i + 1]):
            start = i
            raw_rows = [split_md_row(lines[i])]
            i += 2
            while i < n and not in_html(i) and "|" in lines[i] and lines[i].strip():
                if not is_md_separator(lines[i]):
                    raw_rows.append(split_md_row(lines[i]))
                i += 1
            end = i - 1
            title, notes = get_context(start, end)
            tables.append({
                "index": 0,
                "format": "markdown",
                "line_start": start + 1,
                "line_end": end + 1,
                "title": title,
                "notes": notes,
                "rows": raw_rows,
            })
            continue
        i += 1

    tables.sort(key=lambda t: t["line_start"])
    for idx, t in enumerate(tables, 1):
        t["index"] = idx
        t["label"] = infer_table_label(t["title"], idx)
    return tables


def infer_table_label(title: str, idx: int) -> str:
    m = re.search(r"(Table\s*[A-Za-z]?\d+|表\s*[A-Za-z]?\d+|\[TABLE\s*\d+\])", title, re.I)
    return m.group(1) if m else f"Table#{idx}"


# ---------------------------------------------------------------------------
# Module A: Descriptive Statistics Audit
# ---------------------------------------------------------------------------

DESC_COL_PATTERNS = {
    "n": re.compile(r"(?:^|[\s\(（])(n|obs\.?|observations?|样本量|观测值|观测数|count)(?:$|[\s\)）])", re.I),
    "mean": re.compile(r"(?:^|[\s\(（])(mean|avg\.?|average|均值|平均值)(?:$|[\s\)）])", re.I),
    "sd": re.compile(r"(?:^|[\s\(（])(sd|s\.d\.|std\.?\s*dev\.?|std\.?|标准差)(?:$|[\s\)）])", re.I),
    "min": re.compile(r"(?:^|[\s\(（])(min\.?|minimum|最小值)(?:$|[\s\)）])", re.I),
    "median": re.compile(r"(?:^|[\s\(（])(median|p50|50%|中位数)(?:$|[\s\)）])", re.I),
    "max": re.compile(r"(?:^|[\s\(（])(max\.?|maximum|最大值)(?:$|[\s\)）])", re.I),
}


def audit_descriptive_table(
    tbl: Dict[str, Any], mentions_winsor: bool
) -> Tuple[bool, List[Dict[str, Any]], List[int]]:
    rows = tbl["rows"]
    if len(rows) < 2:
        return False, [], []

    header_idx = None
    col_map: Dict[str, int] = {}
    for r_idx in range(min(3, len(rows))):
        cand: Dict[str, int] = {}
        for c_idx, cell in enumerate(rows[r_idx]):
            c_txt = cell.strip()
            if len(c_txt) > 35:
                continue
            for key, pat in DESC_COL_PATTERNS.items():
                if key not in cand and pat.search(c_txt):
                    cand[key] = c_idx
        if {"mean", "min", "max"}.issubset(cand.keys()):
            header_idx = r_idx
            col_map = cand
            break

    if header_idx is None:
        return False, [], []

    findings: List[Dict[str, Any]] = []
    n_values: List[int] = []
    tol = 0.0025

    for r_idx, row in enumerate(rows[header_idx + 1 :], start=header_idx + 2):
        var_name = row[0] if row else f"row {r_idx}"
        if not var_name or re.match(r"^(note|注|source)", var_name, re.I):
            continue

        def get_val(k: str) -> Optional[float]:
            ci = col_map.get(k)
            if ci is None or ci >= len(row):
                return None
            return parse_float(row[ci])

        v_n = get_val("n")
        if v_n is not None and v_n >= 10 and abs(v_n - round(v_n)) < 1e-6:
            n_values.append(int(round(v_n)))

        v_mean = get_val("mean")
        v_sd = get_val("sd")
        v_min = get_val("min")
        v_med = get_val("median")
        v_max = get_val("max")

        if v_min is not None and v_max is not None and v_min > v_max + tol:
            findings.append({
                "severity": "HIGH",
                "code": "DESC_MIN_GT_MAX",
                "table": tbl["label"],
                "line": tbl["line_start"],
                "detail": f"变量 `{var_name}`: Min ({v_min}) > Max ({v_max})",
            })
        if v_mean is not None and v_min is not None and v_mean < v_min - tol:
            findings.append({
                "severity": "HIGH",
                "code": "DESC_MEAN_LT_MIN",
                "table": tbl["label"],
                "line": tbl["line_start"],
                "detail": f"变量 `{var_name}`: Mean ({v_mean}) < Min ({v_min})，疑似漏负号或录入错位",
            })
        if v_mean is not None and v_max is not None and v_mean > v_max + tol:
            findings.append({
                "severity": "HIGH",
                "code": "DESC_MEAN_GT_MAX",
                "table": tbl["label"],
                "line": tbl["line_start"],
                "detail": f"变量 `{var_name}`: Mean ({v_mean}) > Max ({v_max})",
            })
        if v_med is not None:
            if v_min is not None and v_med < v_min - tol:
                findings.append({
                    "severity": "HIGH",
                    "code": "DESC_MEDIAN_LT_MIN",
                    "table": tbl["label"],
                    "line": tbl["line_start"],
                    "detail": f"变量 `{var_name}`: Median ({v_med}) < Min ({v_min})",
                })
            if v_max is not None and v_med > v_max + tol:
                findings.append({
                    "severity": "HIGH",
                    "code": "DESC_MEDIAN_GT_MAX",
                    "table": tbl["label"],
                    "line": tbl["line_start"],
                    "detail": f"变量 `{var_name}`: Median ({v_med}) > Max ({v_max})",
                })
        if v_sd is not None and v_sd < 0:
            findings.append({
                "severity": "HIGH",
                "code": "DESC_NEG_SD",
                "table": tbl["label"],
                "line": tbl["line_start"],
                "detail": f"变量 `{var_name}`: SD ({v_sd}) < 0",
            })
        # Strict mathematical inequality: |Mean - Median| <= SD
        if v_mean is not None and v_med is not None and v_sd is not None and v_sd >= 0:
            diff = abs(v_mean - v_med)
            if diff > v_sd + tol:
                findings.append({
                    "severity": "HIGH",
                    "code": "DESC_MEAN_MEDIAN_SD_VIOLATION",
                    "table": tbl["label"],
                    "line": tbl["line_start"],
                    "detail": (
                        f"变量 `{var_name}` 违反数学不等式 |Mean - Median| <= SD："
                        f"|{v_mean} - {v_med}| = {diff:.4f} > SD ({v_sd})，必为小数点或录入错误"
                    ),
                })
        # Extreme outlier / potential unwinsorized value
        if v_mean is not None and v_sd is not None and v_sd > 1e-9:
            max_z = 0.0
            extreme_val = None
            if v_max is not None:
                z = abs(v_max - v_mean) / v_sd
                if z > max_z:
                    max_z, extreme_val = z, ("Max", v_max)
            if v_min is not None:
                z = abs(v_mean - v_min) / v_sd
                if z > max_z:
                    max_z, extreme_val = z, ("Min", v_min)
            if max_z > 20.0 and extreme_val is not None:
                findings.append({
                    "severity": "MEDIUM" if mentions_winsor else "LOW",
                    "code": "DESC_EXTREME_OUTLIER",
                    "table": tbl["label"],
                    "line": tbl["line_start"],
                    "detail": (
                        f"变量 `{var_name}` 的 {extreme_val[0]}={extreme_val[1]} 偏离均值 {max_z:.1f}×SD"
                        + ("（正文声称已缩尾，请核查是否遗漏缩尾）" if mentions_winsor else "（极端偏态，请核查量纲/缩尾）")
                    ),
                })

    return True, findings, n_values


# ---------------------------------------------------------------------------
# Module B: Regression Table Audit (Brackets, Stars, R2, Duplicate Cols, N)
# ---------------------------------------------------------------------------

def detect_note_stat_type(notes: str, title: str) -> Tuple[str, bool]:
    """Returns (stat_type, uses_10pct_star)."""
    blob = clean_cell(f"{title} {notes}").lower()
    stat = "unknown"
    # Match strictly within the same sentence/clause around parentheses/brackets
    if re.search(r"((?:t|z)[\-\s]?(?:stat|value)s?\s+(?:are\s+)?in\s+(?:parenthes|brackets)|(?:parenthes|brackets)[^.;。；]{0,25}(?:t|z)[\-\s]?(?:stat|value)|括号内[^.;。；]{0,10}[tz]\s*值|括号内为[^.;。；]{0,8}[tz]\s*检验)", blob):
        stat = "t"
    elif re.search(r"(standard\s+errors?\s+(?:are\s+)?in\s+(?:parenthes|brackets)|(?:parenthes|brackets)[^.;。；]{0,25}standard\s+error|括号内[^.;。；]{0,12}(?:标准误|se)|\bse\b\s+(?:are\s+)?in\s+(?:parenthes|brackets)|括号内为[^.;。；]{0,10}标准误)", blob):
        stat = "se"
    elif re.search(r"(p[\-\s]?values?\s+(?:are\s+)?in\s+(?:parenthes|brackets)|(?:parenthes|brackets)[^.;。；]{0,25}p[\-\s]?value|括号内[^.;。；]{0,8}p\s*值)", blob):
        stat = "p"
    elif re.search(r"(?:parenthes|brackets|括号)[^.;。；]{0,25}(?:standard\s+error|标准误)|(?:standard\s+error|标准误)[^.;。；]{0,25}(?:parenthes|brackets|括号)", blob):
        stat = "se"
    elif re.search(r"(?:parenthes|brackets|括号)[^.;。；]{0,25}(?:t[\-\s]?stat|t[\-\s]?value|z[\-\s]?stat)|(?:t[\-\s]?stat|t[\-\s]?value|z[\-\s]?stat)[^.;。；]{0,25}(?:parenthes|brackets|括号)", blob):
        stat = "t"

    # Check if 10% single star is explicitly omitted in note
    uses_10pct = True
    has_1pct = bool(re.search(r"(\*{3}.*0\.01|1%\s*(?:level|水平)|5%\s*and\s*1%)", blob))
    has_5pct = bool(re.search(r"(\*{2}.*0\.05|5%\s*(?:level|水平|and\s*1%))", blob))
    has_10pct = bool(re.search(r"((?<!\*)\*\s*p\s*<\s*0\.1|10%\s*(?:level|水平|,|、|and))", blob))
    if has_1pct and has_5pct and not has_10pct:
        uses_10pct = False
    return stat, uses_10pct


def expected_stars_from_t(abs_t: float, uses_10pct: bool) -> str:
    if abs_t >= 2.576:
        return "***"
    if abs_t >= 1.960:
        return "**"
    if uses_10pct and abs_t >= 1.645:
        return "*"
    return ""


def expected_stars_from_p(p_val: float, uses_10pct: bool) -> str:
    if p_val < 0.01:
        return "***"
    if p_val < 0.05:
        return "**"
    if uses_10pct and p_val < 0.10:
        return "*"
    return ""


def audit_regression_table(
    tbl: Dict[str, Any], default_stat: str = "unknown", default_10pct: bool = True
) -> Dict[str, Any]:
    rows = tbl["rows"]
    max_cols = max((len(r) for r in rows), default=0)
    findings: List[Dict[str, Any]] = []
    pairs: List[Dict[str, Any]] = []
    col_signatures: Dict[int, List[Tuple[str, str]]] = {}
    n_by_col: Dict[int, int] = {}
    has_lag_var = False
    r2_values: List[Tuple[int, float, str]] = []

    # Check rows for coef + bracket pairs (both stacked rows and same-cell)
    r = 0
    while r < len(rows):
        row = rows[r]
        label_cell = row[0] if row else ""
        if re.search(r"(^l1?[_.\s]|lagged|滞后|t\s*-\s*1)", label_cell, re.I):
            has_lag_var = True

        # Sample size row (support bilingual labels like "观测值 (Observations)")
        if re.search(r"^(n|obs\.?|observations?|sample\s*size|样本量|观测值|观测数)(?:\s*[\(（][^\)\）]{1,20}[\)）])?$", label_cell.strip(), re.I):
            for c in range(1, len(row)):
                v = parse_float(row[c])
                if v is not None and v >= 10 and abs(v - round(v)) < 1e-6:
                    n_by_col[c] = int(round(v))

        # Skip diagnostic test statistic rows (not regression coefficients)
        is_diag_row = bool(re.search(
            r"(sobel|hausman|kleibergen|cragg|hansen|sargan|wald|f[\-\s]?stat|lm[\-\s]?stat|p[\-\s]?value|经验\s*p|bootstrap|u[\-\s]?test|ar\s*\(|diff)",
            label_cell, re.I
        ))

        # R-squared row
        if re.search(r"(^r[\s^2²\-]*squared|^adj\.?\s*r|^pseudo\s*r|^within\s*r|^r2$|^r²$|r\^2|拟合优度)", label_cell.strip(), re.I):
            for c in range(1, len(row)):
                v = parse_float(row[c])
                if v is not None:
                    r2_values.append((c, v, label_cell))

        # Same-cell coef*** (stat)
        if not is_diag_row:
            for c in range(1, len(row)):
                m_same = COEF_WITH_BRACKET_RE.match(row[c])
                if m_same:
                    coef_f = parse_float(m_same.group("num"))
                    stat_f = parse_float(m_same.group("stat"))
                    if coef_f is not None and stat_f is not None:
                        stars = m_same.group("stars") or ""
                        pairs.append({
                            "row": r + 1, "col": c, "var": label_cell,
                            "coef": coef_f, "stat": stat_f, "stars": stars,
                            "raw_coef": m_same.group("num") + stars, "raw_stat": m_same.group("stat"),
                        })
                        col_signatures.setdefault(c, []).append((m_same.group("num") + stars, m_same.group("stat")))

        # Stacked row: row r has coef, row r+1 has (stat)
        if not is_diag_row and r + 1 < len(rows):
            next_row = rows[r + 1]
            # Check if next_row has bracket-only values
            bracket_hits = 0
            for c in range(1, min(len(row), len(next_row))):
                mc = COEF_RE.match(row[c])
                mb = BRACKET_ONLY_RE.match(next_row[c])
                if mc and mb:
                    coef_f = parse_float(mc.group("num"))
                    stat_f = parse_float(mb.group("stat"))
                    if coef_f is not None and stat_f is not None:
                        bracket_hits += 1
                        stars = mc.group("stars") or ""
                        pairs.append({
                            "row": r + 1, "col": c, "var": label_cell,
                            "coef": coef_f, "stat": stat_f, "stars": stars,
                            "raw_coef": mc.group("num") + stars, "raw_stat": mb.group("stat"),
                        })
                        col_signatures.setdefault(c, []).append((mc.group("num") + stars, mb.group("stat")))
            if bracket_hits > 0:
                r += 2
                continue
        r += 1

    is_reg = len(pairs) >= 3 or (len(r2_values) >= 1 and len(n_by_col) >= 1)
    if not is_reg:
        return {"is_reg": False, "findings": [], "n_by_col": n_by_col, "pairs_count": 0, "col_signatures": {}, "has_lag_var": False}

    # Analyze bracket type vs table note
    note_stat, uses_10pct = detect_note_stat_type(tbl["notes"], tbl["title"])
    inherited_note = False
    if note_stat == "unknown" and default_stat != "unknown":
        if re.search(r"(同表|同上表|same\s+as\s+table|notes?\s+as\s+in\s+table)", tbl["notes"], re.I):
            note_stat = default_stat
            uses_10pct = default_10pct
            inherited_note = True
    neg_stats = sum(1 for p in pairs if p["stat"] < 0)
    starred_pairs = [p for p in pairs if p["stars"]]
    all_stats_in_01 = len(pairs) >= 4 and all(0.0 <= p["stat"] <= 1.0 for p in pairs)
    starred_all_p_like = len(starred_pairs) >= 3 and all(0.0 <= p["stat"] <= 0.11 for p in starred_pairs)

    if len(pairs) >= 3 and note_stat == "unknown":
        findings.append({
            "severity": "MEDIUM",
            "code": "REG_MISSING_BRACKET_NOTE",
            "table": tbl["label"],
            "line": tbl["line_start"],
            "detail": f"检测到 {len(pairs)} 个回归系数及括号统计量，但表注未明确声明括号内是 SE、t 值还是 p 值",
        })

    # Detect empirical bracket type mismatch
    inferred_stat = note_stat
    if neg_stats >= max(2, int(0.15 * len(pairs))):
        if note_stat == "se":
            findings.append({
                "severity": "HIGH",
                "code": "REG_BRACKET_MISMATCH",
                "table": tbl["label"],
                "line": tbl["line_start"],
                "detail": f"表注声明括号内为标准误(SE)，但表内有 {neg_stats}/{len(pairs)} 个括号数值为负数（实为 t/z 值）",
            })
        elif note_stat == "unknown":
            inferred_stat = "t"
    elif all_stats_in_01 and starred_all_p_like:
        # Distinguish p-value from small SE: check if |coef|/stat would match stars as SE
        se_ok = 0
        p_ok = 0
        for p in pairs:
            if p["stat"] > 0:
                if expected_stars_from_t(abs(p["coef"]) / p["stat"], uses_10pct) == p["stars"]:
                    se_ok += 1
            if expected_stars_from_p(p["stat"], uses_10pct) == p["stars"]:
                p_ok += 1
        if p_ok > se_ok + max(2, int(0.2 * len(pairs))):
            if note_stat in ("t", "se"):
                findings.append({
                    "severity": "HIGH",
                    "code": "REG_BRACKET_MISMATCH",
                    "table": tbl["label"],
                    "line": tbl["line_start"],
                    "detail": (
                        f"表注声明括号内为 {note_stat.upper()}，但表内括号数值全部在 [0,1] 且与 p 值星号高度吻合"
                        f"（按 p 值吻合 {p_ok}/{len(pairs)}，按 {note_stat.upper()} 仅吻合 {se_ok}/{len(pairs)}）"
                    ),
                })
            inferred_stat = "p"

    # Star consistency check (only when stat type is known/inferred reliably)
    checked_stars = 0
    star_mismatches = 0
    star_borderline = 0
    if inferred_stat in ("se", "t", "p"):
        for p in pairs:
            if inferred_stat == "se":
                if p["stat"] <= 0:
                    continue
                abs_t = abs(p["coef"]) / p["stat"]
                exp = expected_stars_from_t(abs_t, uses_10pct)
                # Guardrail for small-cluster t-distribution df: 2.576 <= |t| <= 2.95 marked **
                if exp == "***" and p["stars"] == "**" and 2.576 <= abs_t <= 2.95:
                    star_borderline += 1
                    findings.append({
                        "severity": "LOW",
                        "code": "STAR_BORDERLINE_DF",
                        "table": tbl["label"],
                        "line": tbl["line_start"],
                        "detail": (
                            f"Col({p['col']}) `{p['var']}`: {p['raw_coef']} ({p['raw_stat']}) -> "
                            f"|t|={abs_t:.2f} 标为 **（若采用少聚类维度小自由度则合理，仅作复核提示）"
                        ),
                    })
                    checked_stars += 1
                    continue
                # Rounding tolerance near cutoffs (within 2% of threshold)
                if exp != p["stars"]:
                    near_cut = any(abs(abs_t - c) <= 0.04 for c in (1.645, 1.960, 2.576))
                    if not near_cut:
                        star_mismatches += 1
                        findings.append({
                            "severity": "HIGH",
                            "code": "STAR_MISMATCH",
                            "table": tbl["label"],
                            "line": tbl["line_start"],
                            "detail": (
                                f"Col({p['col']}) `{p['var']}`: {p['raw_coef']} (SE={p['raw_stat']}) -> "
                                f"|t|={abs_t:.2f}，应标 `{exp or '无星'}`，实际标 `{p['stars'] or '无星'}`"
                            ),
                        })
                checked_stars += 1
            elif inferred_stat == "t":
                abs_t = abs(p["stat"])
                exp = expected_stars_from_t(abs_t, uses_10pct)
                if exp == "***" and p["stars"] == "**" and 2.576 <= abs_t <= 2.95:
                    star_borderline += 1
                    findings.append({
                        "severity": "LOW",
                        "code": "STAR_BORDERLINE_DF",
                        "table": tbl["label"],
                        "line": tbl["line_start"],
                        "detail": (
                            f"Col({p['col']}) `{p['var']}`: {p['raw_coef']} (t={p['raw_stat']}) -> "
                            f"|t|={abs_t:.2f} 标为 **（少聚类小自由度边界，仅作复核提示）"
                        ),
                    })
                    checked_stars += 1
                    continue
                if exp != p["stars"]:
                    near_cut = any(abs(abs_t - c) <= 0.02 for c in (1.645, 1.960, 2.576))
                    if not near_cut:
                        star_mismatches += 1
                        findings.append({
                            "severity": "HIGH",
                            "code": "STAR_MISMATCH",
                            "table": tbl["label"],
                            "line": tbl["line_start"],
                            "detail": (
                                f"Col({p['col']}) `{p['var']}`: {p['raw_coef']} (t={p['raw_stat']}) -> "
                                f"应标 `{exp or '无星'}`，实际标 `{p['stars'] or '无星'}`"
                            ),
                        })
                checked_stars += 1
            elif inferred_stat == "p":
                pv = p["stat"]
                if 0.0 <= pv <= 1.0:
                    exp = expected_stars_from_p(pv, uses_10pct)
                    if exp != p["stars"]:
                        near_cut = any(abs(pv - c) <= 0.0005 for c in (0.01, 0.05, 0.10))
                        if not near_cut:
                            star_mismatches += 1
                            findings.append({
                                "severity": "HIGH",
                                "code": "STAR_MISMATCH",
                                "table": tbl["label"],
                                "line": tbl["line_start"],
                                "detail": (
                                    f"Col({p['col']}) `{p['var']}`: {p['raw_coef']} (p={p['raw_stat']}) -> "
                                    f"应标 `{exp or '无星'}`，实际标 `{p['stars'] or '无星'}`"
                                ),
                            })
                    checked_stars += 1

    # R2 checks
    for c, v, lbl in r2_values:
        if v >= 0.99 or v < -0.1:
            findings.append({
                "severity": "HIGH",
                "code": "ABNORMAL_R2",
                "table": tbl["label"],
                "line": tbl["line_start"],
                "detail": f"Col({c}) `{lbl}` = {v}（异常接近 1 或大幅为负，请核查设定或 2SLS 拟合优度）",
            })

    # Duplicate adjacent columns inside same table
    sorted_cols = sorted(col_signatures.keys())
    for idx in range(len(sorted_cols) - 1):
        c1, c2 = sorted_cols[idx], sorted_cols[idx + 1]
        s1, s2 = col_signatures[c1][:6], col_signatures[c2][:6]
        if len(s1) >= 3 and s1 == s2:
            findings.append({
                "severity": "HIGH",
                "code": "DUPLICATE_COLUMN",
                "table": tbl["label"],
                "line": tbl["line_start"],
                "detail": f"表内 Col({c1}) 与 Col({c2}) 前 {len(s1)} 个回归系数及括号统计量逐位完全一致",
            })

    # Check if table has many "-" empty placeholders (>50% data cells)
    data_cells = [cell for row in rows[1:] for cell in row[1:]]
    if len(data_cells) >= 8:
        dash_cnt = sum(1 for c in data_cells if c in ("-", "--", "—", "xxx", "TBD"))
        if dash_cnt / len(data_cells) > 0.5:
            findings.append({
                "severity": "HIGH",
                "code": "EMPTY_PLACEHOLDER_TABLE",
                "table": tbl["label"],
                "line": tbl["line_start"],
                "detail": f"表格中 {dash_cnt}/{len(data_cells)} 个数据单元格为空占位符（如 `-`），请核查是否未填完",
            })

    return {
        "is_reg": True,
        "findings": findings,
        "n_by_col": n_by_col,
        "pairs_count": len(pairs),
        "checked_stars": checked_stars,
        "star_mismatches": star_mismatches,
        "star_borderline": star_borderline,
        "col_signatures": col_signatures,
        "has_lag_var": has_lag_var,
        "title": tbl["title"],
        "label": tbl["label"],
        "line": tbl["line_start"],
        "resolved_stat": inferred_stat,
        "uses_10pct": uses_10pct,
    }


# ---------------------------------------------------------------------------
# Module C & D: Cross-table Sample Size, Duplicates, Placeholders, Hygiene
# ---------------------------------------------------------------------------

PLACEHOLDER_PATTERNS = [
    (re.compile(r"to\s+be\s+completed", re.I), "残留草稿提示 `to be completed`"),
    (re.compile(r"\bTBD\b|\bTODO\b"), "残留草稿标记 `TBD/TODO`"),
    (re.compile(r"\[待补\]|\[待填\]|【待补】|【待填】"), "残留中文待补占位符"),
    (re.compile(r"(?:\b\d+,)?\bxxx\b", re.I), "残留数字占位符 `xxx`"),
    (re.compile(r"\bEnago\s*/\s*AJE\b", re.I), "残留润色模板占位符"),
]

CHINGLISH_PATTERNS = [
    (re.compile(r"cathay\s+pacific\s+(?:database|data|csmar)?", re.I), "疑似将“国泰安(CSMAR)”误译为 Cathay Pacific（国泰航空）"),
    (re.compile(r"high[\s\-]+latitude\s+fixed\s+effect", re.I), "疑似将“高维固定效应”误译为 High latitude fixed effects（高纬度）"),
    (re.compile(r"\btool\s+variable\b", re.I), "疑似将“工具变量(instrumental variable)”误译为 Tool variable"),
    (re.compile(r"\bdemocratic\s+concern\b", re.I), "疑似将“公众关注(public concern)”误译为 democratic concern"),
    (re.compile(r"year[\-\s]end\s+responsible\b", re.I), "疑似将“年末总负债(liabilities)”误译为 responsible"),
]


def audit_manuscript_text(text: str, tables: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    findings: List[Dict[str, Any]] = []
    lines = text.splitlines()

    # 1. Placeholders & Chinglish
    for lineno, line in enumerate(lines, 1):
        for pat, desc in PLACEHOLDER_PATTERNS:
            if pat.search(line):
                findings.append({
                    "severity": "HIGH",
                    "code": "DRAFT_PLACEHOLDER",
                    "table": "Body/Text",
                    "line": lineno,
                    "detail": f"{desc}: `{line.strip()[:100]}`",
                })
        for pat, desc in CHINGLISH_PATTERNS:
            if pat.search(line):
                findings.append({
                    "severity": "MEDIUM",
                    "code": "CHINGLISH_MISTRANSLATION",
                    "table": "Body/Text",
                    "line": lineno,
                    "detail": f"{desc}: `{line.strip()[:100]}`",
                })

    # 2. Check table placeholder density in non-regression tables too (e.g., Table 1 sample screening)
    for tbl in tables:
        rows = tbl["rows"]
        data_cells = [cell for row in rows[1:] for cell in row[1:]]
        if len(data_cells) >= 6:
            dash_cnt = sum(1 for c in data_cells if c in ("-", "--", "—", "xxx", "TBD"))
            if dash_cnt / len(data_cells) > 0.5:
                findings.append({
                    "severity": "HIGH",
                    "code": "EMPTY_PLACEHOLDER_TABLE",
                    "table": tbl["label"],
                    "line": tbl["line_start"],
                    "detail": f"表格中 {dash_cnt}/{len(data_cells)} 个数据单元格为 `-` 占位符，请核查是否未补齐数据",
                })

    # 3. Check variable-definition table for duplicate adjacent variable names (row-shift signal)
    for tbl in tables:
        rows = tbl["rows"]
        if len(rows) >= 5 and re.search(r"(variable\s+def|definition|变量定义|变量说明)", tbl["title"] + " " + " ".join(rows[0]), re.I):
            seen: Dict[str, int] = {}
            for r_idx, row in enumerate(rows[1:], 2):
                v = row[0].strip() if row else ""
                if len(v) >= 2 and not re.match(r"^(dependent|independent|control|mediat|moderat|因变量|自变量|控制变量|中介|调节)", v, re.I):
                    if v in seen:
                        findings.append({
                            "severity": "HIGH",
                            "code": "DEF_TABLE_DUPLICATE_VAR",
                            "table": tbl["label"],
                            "line": tbl["line_start"],
                            "detail": f"变量定义表第 {seen[v]} 行与第 {r_idx} 行出现重复名称 `{v}`，疑似错行/错贴",
                        })
                    else:
                        seen[v] = r_idx

    # 4. English manuscript references mixing Chinese GB/T 7714 tags [J] / [J/OL]
    ref_match = re.search(r"(?:^|\n)#+\s*(References|参考文献)\s*\n(.*)", text, re.S | re.I)
    if ref_match:
        ref_heading = ref_match.group(1)
        ref_body = ref_match.group(2)
        if ref_heading.lower() == "references":
            gb_hits = re.findall(r"\[J(?:/OL)?\]|\[M\]|\[D\]", ref_body)
            if gb_hits:
                findings.append({
                    "severity": "MEDIUM",
                    "code": "REF_MIXED_GB7714",
                    "table": "References",
                    "line": text[: ref_match.start()].count("\n") + 1,
                    "detail": f"英文参考文献区混入 {len(gb_hits)} 处中文 GB/T 7714 文献类型标记（如 [J]/[J/OL]）",
                })

    # 5. Table cross-reference check (detect referenced Table N exceeding max existing table number)
    existing_nums = set()
    for tbl in tables:
        m = re.search(r"(?:Table|表)\s*(\d+)", tbl["label"], re.I)
        if m:
            existing_nums.add(int(m.group(1)))
    if existing_nums:
        max_tbl = max(existing_nums)
        ref_nums = set(int(x) for x in re.findall(r"(?:Table|表)\s*(\d+)\b", text))
        ghost = sorted(x for x in ref_nums if x > max_tbl and x <= max_tbl + 10)
        if ghost:
            findings.append({
                "severity": "MEDIUM",
                "code": "GHOST_TABLE_REF",
                "table": "Body/Text",
                "line": 1,
                "detail": f"正文引用了 Table/表 {ghost}，但全文识别到的最大表号仅为 {max_tbl}，请核查是否存在表号错位",
            })

    return findings


def run_audit(md_path: Path) -> Dict[str, Any]:
    text = md_path.read_text(encoding="utf-8", errors="replace")
    mentions_winsor = bool(re.search(r"(winsor|缩尾)", text, re.I))
    tables = extract_tables(text)

    all_findings: List[Dict[str, Any]] = []
    desc_tables_count = 0
    reg_tables_count = 0
    total_pairs = 0
    total_checked_stars = 0
    total_star_mismatches = 0
    total_star_borderline = 0
    sample_summary: List[Dict[str, Any]] = []
    all_n_candidates: List[int] = []
    reg_results: List[Dict[str, Any]] = []

    last_stat = "unknown"
    last_10pct = True
    for tbl in tables:
        is_desc, d_findings, d_ns = audit_descriptive_table(tbl, mentions_winsor)
        if is_desc:
            desc_tables_count += 1
            all_findings.extend(d_findings)
            if d_ns:
                all_n_candidates.extend(d_ns)
                sample_summary.append({
                    "table": tbl["label"],
                    "type": "descriptive",
                    "line": tbl["line_start"],
                    "n_values": sorted(set(d_ns)),
                })

        r_res = audit_regression_table(tbl, default_stat=last_stat, default_10pct=last_10pct)
        if r_res["is_reg"]:
            if r_res.get("resolved_stat") in ("se", "t", "p"):
                last_stat = r_res["resolved_stat"]
                last_10pct = r_res.get("uses_10pct", True)
            reg_tables_count += 1
            reg_results.append(r_res)
            all_findings.extend(r_res["findings"])
            total_pairs += r_res["pairs_count"]
            total_checked_stars += r_res["checked_stars"]
            total_star_mismatches += r_res["star_mismatches"]
            total_star_borderline += r_res["star_borderline"]
            if r_res["n_by_col"]:
                ns = list(r_res["n_by_col"].values())
                all_n_candidates.extend(ns)
                sample_summary.append({
                    "table": tbl["label"],
                    "type": "regression",
                    "line": tbl["line_start"],
                    "n_by_col": r_res["n_by_col"],
                })

    # Determine baseline N_max (largest N appearing >= 2 times, or overall max from descriptive/first reg table)
    baseline_n = None
    if all_n_candidates:
        freq: Dict[int, int] = {}
        for x in all_n_candidates:
            freq[x] = freq.get(x, 0) + 1
        repeated = [k for k, v in freq.items() if v >= 2]
        baseline_n = max(repeated) if repeated else max(all_n_candidates)

    # Cross-table checks: subsample overflow, lag zero loss, cross-table identical column
    if baseline_n is not None:
        for r_res in reg_results:
            ns = list(r_res["n_by_col"].values())
            # Lag variable zero-loss check
            if r_res["has_lag_var"] and any(x == baseline_n for x in ns):
                all_findings.append({
                    "severity": "HIGH",
                    "code": "LAG_ZERO_LOSS",
                    "table": r_res["label"],
                    "line": r_res["line"],
                    "detail": f"表格含滞后变量，但观测值 N 仍等于基准全样本 {baseline_n}（零损耗），请核查实跑设定",
                })
            # Heterogeneity subsample sum overflow check (smart partition: prefer 2-way pairs, handle 2+2+3 tails)
            is_het = bool(re.search(r"(heterogen|subsample|group|异质|分组|区域|密集|产权|污染)", r_res["title"], re.I))
            if is_het and len(ns) >= 2:
                sub_ns = [x for x in ns if x < baseline_n]
                if len(sub_ns) in (2, 3):
                    if sum(sub_ns) > baseline_n:
                        all_findings.append({
                            "severity": "HIGH",
                            "code": "SUBSAMPLE_OVERFLOW",
                            "table": r_res["label"],
                            "line": r_res["line"],
                            "detail": (
                                f"异质性子样本列之和 {sub_ns} = {sum(sub_ns)} 反超基准全样本 {baseline_n}"
                                f"（溢出 +{sum(sub_ns) - baseline_n}），存在样本重复或口径冲突"
                            ),
                        })
                elif len(sub_ns) >= 4:
                    # Try greedy partition into non-overflowing 2-col pairs; flag overflowing pairs or remaining 3-col group
                    idx_p = 0
                    while idx_p < len(sub_ns):
                        rem = len(sub_ns) - idx_p
                        if rem == 3:
                            grp = sub_ns[idx_p : idx_p + 3]
                            if sum(grp) > baseline_n:
                                all_findings.append({
                                    "severity": "HIGH",
                                    "code": "SUBSAMPLE_OVERFLOW",
                                    "table": r_res["label"],
                                    "line": r_res["line"],
                                    "detail": (
                                        f"异质性三分组子样本 {grp} 之和 = {sum(grp)} 反超基准全样本 {baseline_n}"
                                        f"（溢出 +{sum(grp) - baseline_n}）"
                                    ),
                                })
                            break
                        elif rem >= 2:
                            grp = sub_ns[idx_p : idx_p + 2]
                            if sum(grp) > baseline_n:
                                all_findings.append({
                                    "severity": "HIGH",
                                    "code": "SUBSAMPLE_OVERFLOW",
                                    "table": r_res["label"],
                                    "line": r_res["line"],
                                    "detail": (
                                        f"异质性二分组子样本 {grp} 之和 = {sum(grp)} 反超基准全样本 {baseline_n}"
                                        f"（溢出 +{sum(grp) - baseline_n}）"
                                    ),
                                })
                            idx_p += 2
                        else:
                            break

    # Cross-table identical column detection (signature of >= 4 coef+stat pairs)
    seen_sigs: Dict[Tuple[Tuple[str, str], ...], Tuple[str, int]] = {}
    for r_res in reg_results:
        for col, sig in r_res["col_signatures"].items():
            if len(sig) >= 4:
                key = tuple(sig[:5])
                if key in seen_sigs and seen_sigs[key][0] != r_res["label"]:
                    prev_tbl, prev_col = seen_sigs[key]
                    all_findings.append({
                        "severity": "MEDIUM",
                        "code": "CROSS_TABLE_IDENTICAL_COL",
                        "table": r_res["label"],
                        "line": r_res["line"],
                        "detail": f"Col({col}) 前 {len(key)} 个系数及括号值与 {prev_tbl} Col({prev_col}) 逐位完全相同，请核查是否为对照展示或伪回归/错贴",
                    })
                else:
                    seen_sigs[key] = (r_res["label"], col)

    # Text-level checks
    all_findings.extend(audit_manuscript_text(text, tables))

    # Deduplicate identical findings
    dedup: List[Dict[str, Any]] = []
    seen_f = set()
    for f in all_findings:
        k = (f["severity"], f["code"], f["table"], f["line"], f["detail"])
        if k not in seen_f:
            seen_f.add(k)
            dedup.append(f)

    return {
        "file": str(md_path),
        "stats": {
            "tables_total": len(tables),
            "descriptive_tables": desc_tables_count,
            "regression_tables": reg_tables_count,
            "coef_bracket_pairs": total_pairs,
            "stars_checked": total_checked_stars,
            "star_mismatches": total_star_mismatches,
            "star_borderline_df": total_star_borderline,
            "baseline_n_inferred": baseline_n,
            "mentions_winsor": mentions_winsor,
        },
        "sample_summary": sample_summary,
        "findings": dedup,
    }


def format_report(res: Dict[str, Any]) -> str:
    st = res["stats"]
    out = [
        f"# 自动化表格与文稿预审报告",
        f"- **文件**：`{res['file']}`",
        f"- **表格识别**：共 {st['tables_total']} 张（描述性统计表 {st['descriptive_tables']} 张，回归表 {st['regression_tables']} 张）",
        f"- **回归单元格核验**：共提取 {st['coef_bracket_pairs']} 个系数-括号对，完成星号自动验算 {st['stars_checked']} 处（硬冲突 {st['star_mismatches']} 处，少聚类边界复核提示 {st['star_borderline_df']} 处）",
        f"- **推算基准样本量**：`{st['baseline_n_inferred']}` | **正文提及缩尾**：`{st['mentions_winsor']}`",
        "",
    ]

    if res["sample_summary"]:
        out.append("## 一、跨表样本量总览（仅供核对实质逻辑冲突，常规自然缩减免审）")
        for s in res["sample_summary"]:
            if s["type"] == "descriptive":
                out.append(f"- `{s['table']}` (L{s['line']}, 描述表): N = {s['n_values']}")
            else:
                cols_str = ", ".join(f"Col({c})={v}" for c, v in sorted(s["n_by_col"].items()))
                out.append(f"- `{s['table']}` (L{s['line']}, 回归表): {cols_str}")
        out.append("")

    for sev, title in [
        ("HIGH", "## 二、高危硬伤预警（HIGH — 须 data-auditor 人工复核确认）"),
        ("MEDIUM", "## 三、中危核查项（MEDIUM）"),
        ("LOW", "## 四、低优先级复核提示（LOW — 含少聚类小自由度边界等）"),
    ]:
        items = [f for f in res["findings"] if f["severity"] == sev]
        out.append(title)
        if not items:
            out.append("- 无检出项（通过）。")
        else:
            for item in items:
                out.append(f"- **[{item['code']}]** `{item['table']}` (L{item['line']}): {item['detail']}")
        out.append("")

    return "\n".join(out)


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description="Audit empirical economics tables & manuscript hygiene.")
    parser.add_argument("input_md", help="Path to manuscript Markdown file")
    parser.add_argument("--json", dest="json_out", help="Optional path to save JSON report")
    args = parser.parse_args()

    md_path = Path(args.input_md)
    if not md_path.exists():
        print(f"ERROR: File not found: {md_path}", file=sys.stderr)
        sys.exit(1)

    res = run_audit(md_path)
    print(format_report(res))
    if args.json_out:
        Path(args.json_out).write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    main()
