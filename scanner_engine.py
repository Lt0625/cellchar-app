"""Independent Excel cell character scanner (no workbooklens dependency).

Classifies every character in every text cell and returns rows located at
exact worksheet + cell coordinate. Used by the desktop GUI app.
"""

from __future__ import annotations

import unicodedata
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from openpyxl import load_workbook

# Character-class definitions (identical to the validated cellchar rule).
_CJK_RANGES = (
    (0x3400, 0x4DBF),    # CJK Extension A
    (0x4E00, 0x9FFF),    # CJK Unified Ideographs
    (0xF900, 0xFAFF),    # CJK Compatibility
    (0x20000, 0x2FA1F),  # CJK Extension B-F
    (0x30000, 0x323AF),  # CJK Extension G-H
)
# Only true emoji pictographs belong here. Arrows (U+2190-21FF), dingbats
# (U+2700-27BF) and misc symbols (U+2600-27BF, e.g. star U+2605, check U+2713)
# are ordinary symbols, not emoji.
_EMOJI_RANGES = (
    (0x1F000, 0x1FAFF),  # pictographs, emoticons, transport, flags, supplemental
)

# Format / zero-width characters that must be reported on their own.
_INVISIBLE_CHARS = frozenset(
    "\u200b\u200c\u200d\u200e\u200f\u2060\ufeff"                # zero-width, joiners, bidi marks, BOM
    "\u00ad\u034f\u061c\u180e\u202a\u202b\u202c\u202d\u202e"    # soft hyphen, CGJ, ALM, bidi embeds
    "\u2066\u2067\u2068\u2069"                                  # bidi isolates
)
# Variation selectors (VS1-16) modify the preceding char, they are not characters
# of their own; counting them would inflate the emoji tally.
_VARIATION_SELECTORS = ((0xFE00, 0xFE0F),)

TYPE_LABELS = {
    "chinese": "中文",
    "english": "英文",
    "punctuation": "标点",
    "whitespace": "空格/空白",
    "invisible": "不可见/格式符",
    "symbol": "符号",
    "emoji": "表情符号",
    "digit": "数字",
    "other": "其他",
}
ALL_TYPES = tuple(TYPE_LABELS.keys())
# Only these three are checked by default; everything else is opt-in in 高级规则.
DEFAULT_TYPES = ("chinese", "punctuation", "whitespace")


def _in_ranges(cp: int, ranges: tuple[tuple[int, int], ...]) -> bool:
    return any(start <= cp <= end for start, end in ranges)


def classify_char(ch: str) -> str:
    """Classify one character into a named class."""
    cp = ord(ch)
    if ch in _INVISIBLE_CHARS or _in_ranges(cp, _VARIATION_SELECTORS):
        return "invisible"
    category = unicodedata.category(ch)
    if category == "Cf":
        return "invisible"
    if _in_ranges(cp, _EMOJI_RANGES):
        return "emoji"
    if _in_ranges(cp, _CJK_RANGES):
        return "chinese"
    if ("A" <= ch <= "Z") or ("a" <= ch <= "z"):
        return "english"
    if ch.isdigit() or category == "Nd":
        return "digit"
    if category.startswith("P"):
        return "punctuation"
    if category.startswith("Z") or ch in "\t\n\r":
        return "whitespace"
    if category.startswith("S"):
        return "symbol"
    return "other"


@dataclass
class ScanRow:
    workbook: str
    sheet: str
    cell: str
    char_type: str
    count: int
    samples: str
    codepoints: str
    value: str
    index: int = 0  # position of the first hit char inside `value`, -1 if unknown


@dataclass
class ScanResult:
    rows: list[ScanRow]
    files: int
    sheets: int
    cells: int
    errors: list[str]
    sheets_by_workbook: dict[str, list[str]] = field(default_factory=dict)
    cancelled: bool = False


def _codepoint_str(chars: list[str]) -> str:
    seen, out = set(), []
    for ch in chars:
        cp = f"U+{ord(ch):04X}"
        if cp not in seen:
            seen.add(cp)
            out.append(cp)
        if len(out) >= 8:
            break
    return " ".join(out)


def scan_files(
    paths: list[str],
    enabled_types: tuple[str, ...] = DEFAULT_TYPES,
    sheets_by_file: dict[str, tuple[str, ...]] | None = None,
    scan_formulas: bool = False,
    skip_rows: int = 0,
    progress: Callable[[int, int, str], None] | None = None,
    cancel: object | None = None,
) -> ScanResult:
    """Scan one or more workbooks.

    `sheets_by_file` maps each entry of `paths` (verbatim) to the sheet names the
    caller ticked; None means every sheet. Worksheets not listed are ignored.

    progress(done, total, message) advances per cell inside the current file so
    that a single large workbook still shows movement. `cancel` may be any object
    exposing is_set(); when it does, the scan stops and returns partial results
    with cancelled=True.

    skip_rows drops the first N rows of every worksheet (header/template rows),
    so only row N+1 downwards is checked, counted and reported in the progress
    totals. Cell coordinates stay the real worksheet addresses (e.g. A7).
    """
    skip_rows = max(0, int(skip_rows or 0))
    rows: list[ScanRow] = []
    errors: list[str] = []
    sheet_count = 0
    cell_count = 0
    total = len(paths)
    sheets_by_workbook: dict[str, list[str]] = {}
    cancelled = False

    for idx, raw in enumerate(paths, start=1):
        if cancel is not None and cancel.is_set():
            cancelled = True
            break
        path = Path(raw)
        if progress:
            progress(0, 1, f"正在打开 {path.name}（{idx}/{total}）")
        try:
            wb = load_workbook(path, read_only=True, data_only=False)
        except Exception as exc:  # noqa: BLE001
            errors.append(f"{path.name}: 无法打开 ({exc})")
            continue

        if sheets_by_file is None:
            sheets = list(wb.worksheets)
        else:
            allowed = set(sheets_by_file.get(raw, ()))
            sheets = [ws for ws in wb.worksheets if ws.title in allowed]
        estimate = sum(
            max(max(getattr(ws, "max_row", 0) or 0, 0) - skip_rows, 0)
            * max(getattr(ws, "max_column", 0) or 0, 0)
            for ws in sheets
        )
        file_total = max(estimate, 1)
        file_done = 0
        last_report = 0
        step = max(1, file_total // 100)

        for ws in sheets:
            if cancel is not None and cancel.is_set():
                cancelled = True
                break
            sheet_count += 1
            sheets_by_workbook.setdefault(path.name, []).append(ws.title)
            if progress:
                progress(min(file_done, file_total), file_total,
                         f"正在扫描 {path.name} · {ws.title}（文件 {idx}/{total}）")
            for row in ws.iter_rows(min_row=skip_rows + 1):
                if cancel is not None and cancel.is_set():
                    cancelled = True
                    break
                file_done += len(row)
                if progress and file_done - last_report >= step:
                    last_report = file_done
                    progress(min(file_done, file_total), file_total,
                             f"正在扫描 {path.name} · {ws.title}（文件 {idx}/{total}）")
                for cell in row:
                    value = cell.value
                    if value is None or not isinstance(value, str) or value == "":
                        continue
                    if getattr(cell, "data_type", None) == "f" and not scan_formulas:
                        continue
                    cell_count += 1
                    counts: dict[str, int] = {}
                    samples: dict[str, list[str]] = {}
                    for ch in value:
                        t = classify_char(ch)
                        counts[t] = counts.get(t, 0) + 1
                        bucket = samples.setdefault(t, [])
                        if ch not in bucket and len(bucket) < 8:
                            bucket.append(ch)
                    text = value[:500].replace("\n", " ⏎ ")
                    for t in enabled_types:
                        if counts.get(t, 0) == 0:
                            continue
                        rows.append(
                            ScanRow(
                                workbook=path.name,
                                sheet=ws.title,
                                cell=cell.coordinate,
                                char_type=t,
                                count=counts[t],
                                samples="".join(samples[t]),
                                codepoints=_codepoint_str(samples[t]),
                                value=text,
                                # First occurrence of this class inside the clipped text.
                                index=text.find(samples[t][0]),
                            )
                        )
            if cancelled:
                break
        wb.close()
        if cancelled:
            break
        if progress:
            progress(file_total, file_total, f"已完成 {path.name}（{idx}/{total}）")

    return ScanResult(rows=rows, files=total, sheets=sheet_count, cells=cell_count,
                      errors=errors, sheets_by_workbook=sheets_by_workbook, cancelled=cancelled)


def export_csv(result: ScanResult, target: str) -> None:
    import csv

    with open(target, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh)
        writer.writerow(["文件", "工作表", "单元格", "类型", "数量", "字符样本", "Unicode码点", "原文"])
        for r in result.rows:
            writer.writerow(
                [r.workbook, r.sheet, r.cell, TYPE_LABELS.get(r.char_type, r.char_type),
                 r.count, r.samples, r.codepoints, r.value]
            )


def export_excel(result: ScanResult, target: str) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "字符检测报告"
    headers = ["文件", "工作表", "单元格", "类型", "数量", "字符样本", "Unicode码点", "原文"]
    ws.append(headers)
    fill = PatternFill("solid", fgColor="305496")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = fill
    for r in result.rows:
        ws.append([r.workbook, r.sheet, r.cell, TYPE_LABELS.get(r.char_type, r.char_type),
                   r.count, r.samples, r.codepoints, r.value])
    widths = [22, 18, 10, 12, 8, 16, 30, 50]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + i)].width = w
    ws.freeze_panes = "A2"
    wb.save(target)
