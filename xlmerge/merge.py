"""취합(결과 파일 저장)과 미리보기 표 만들기."""

from __future__ import annotations

import os
from contextlib import closing
from copy import copy
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Iterable

import openpyxl
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles.cell_style import StyleArray
from openpyxl.worksheet.cell_range import CellRange

from .errors import AppError
from .options import Options
from .reader import SheetData, read_sheet, row_is_blank
from .recover import Recoverer
from .sources import SheetPlan, Source, plan_sheets, resolve

FILENAME_HEADER = "원본 파일명"
PREVIEW_FILES = 3
PREVIEW_ROWS = 2

Progress = Callable[[str], None]


def _open(src: Source):
    try:
        return openpyxl.load_workbook(src.readable, read_only=True, data_only=True)
    except Exception as e:
        raise AppError(f"'{src.name}' 파일을 열 수 없습니다.\n\n원인: {e}") from e


class StyleCopier:
    """원본 셀의 서식을 결과 통합 문서에 등록한다. 원본 서식 번호마다 한 번만 만든다."""

    def __init__(self, out_ws):
        self._probe = WriteOnlyCell(out_ws)
        self._cache: dict[int, StyleArray | None] = {}

    def __call__(self, cell) -> StyleArray | None:
        sid = getattr(cell, "_style_id", 0)
        if not sid:
            return None
        hit = self._cache.get(sid, False)
        if hit is not False:
            return hit
        p = self._probe
        p._style = StyleArray()
        p.font = copy(cell.font)
        p.border = copy(cell.border)
        p.fill = copy(cell.fill)
        p.number_format = cell.number_format
        p.protection = copy(cell.protection)
        p.alignment = copy(cell.alignment)
        result = copy(p._style)
        self._cache[sid] = result
        return result


@dataclass
class _Chunk:
    data: SheetData
    filename: str


@dataclass
class _OutSheet:
    name: str
    chunks: list[_Chunk] = field(default_factory=list)


@dataclass(frozen=True)
class MergeReport:
    files: int
    rows: dict[str, int]       # 결과 시트별 행 수


def merge_files(paths: list[str], opts: Options, out_path: str | Path,
                progress: Progress | None = None) -> MergeReport:
    say = progress or (lambda s: None)
    say("파일을 확인하고 있습니다...")
    with Recoverer() as rec:
        sources = resolve(paths, rec.recover)
    plan = plan_sheets(sources, opts)

    wb = openpyxl.Workbook(write_only=True)
    out_ws = [wb.create_sheet(title=n) for n in plan.out_names]
    sheets = [_OutSheet(n) for n in plan.out_names]

    total = len(sources)
    for k, (src, targets) in enumerate(zip(sources, plan.targets), start=1):
        say(f"취합 중  {k}/{total}개 ({k * 100 // total}%)  -  {src.name}")
        with closing(_open(src)) as book:
            styler = StyleCopier(out_ws[0]) if opts.keep_format else None
            for out, sheet_name in zip(sheets, targets):
                data = read_sheet(book[sheet_name], opts.title_rows, opts.stop_row,
                                  take_header=(k == 1), style=styler)
                out.chunks.append(_Chunk(data, src.name))

    say("저장 중...")
    rows = {}
    for ws, out in zip(out_ws, sheets):
        rows[out.name] = _write_sheet(ws, out, opts)
    try:
        f = open(out_path, "wb")       # 파일을 먼저 열어, 저장할 수 없으면 쓰기 전에 알아챈다
    except OSError as e:
        _discard(wb)
        if isinstance(e, PermissionError):
            raise AppError("결과 파일을 저장하지 못했습니다.\n"
                           "같은 이름의 파일이 엑셀에서 열려 있으면 닫고 다시 시도해 주세요.", "저장 실패") from e
        raise AppError(f"결과 파일을 저장하지 못했습니다.\n\n원인: {e}", "저장 실패") from e
    with f:
        wb.save(f)
    return MergeReport(total, rows)


def _discard(wb) -> None:
    """저장하지 못한 쓰기 전용 문서의 임시 스트림을 닫는다."""
    for ws in wb.worksheets:
        try:
            ws.close()
        except Exception:
            pass


def _write_sheet(ws, out: _OutSheet, opts: Options) -> int:
    width = max((c.data.width for c in out.chunks), default=0)
    name_col = width + 1 if opts.add_filename else None
    row_no = 0
    for chunk in out.chunks:
        d = chunk.data
        base = row_no
        for i, (values, styles) in enumerate(d.header):
            label = FILENAME_HEADER if i == len(d.header) - 1 else None
            ws.append(_cells(ws, values, styles, name_col, label))
            row_no += 1
        for values, styles in d.data:
            label = None if row_is_blank(values) else chunk.filename
            ws.append(_cells(ws, values, styles, name_col, label))
            row_no += 1
        for min_col, a, max_col, b in d.merges:
            ws.merged_cells.add(CellRange(min_col=min_col, min_row=base + a + 1,
                                          max_col=max_col, max_row=base + b + 1))
    return row_no


def _cells(ws, values, styles, name_col, label) -> list:
    out = []
    for i, v in enumerate(values):
        st = styles[i] if styles else None
        if st is None and not (isinstance(v, str) and v.startswith("=")):
            out.append(v)
            continue
        c = WriteOnlyCell(ws, v)
        if isinstance(v, str) and v.startswith("="):
            c.data_type = "s"           # 계산된 값이 '='로 시작하는 글자면 수식으로 바뀌지 않게
        if st is not None:
            c._style = st
        out.append(c)
    if name_col is not None and label is not None:
        out.extend([None] * (name_col - 1 - len(out)))
        out.append(label)
    return out


# ───────── 미리보기 ─────────

@dataclass(frozen=True)
class PreviewRow:
    values: tuple
    tag: str = ""          # "", "file_sep", "sheet_sep"


@dataclass(frozen=True)
class Preview:
    columns: tuple[str, ...]
    rows: tuple[PreviewRow, ...]


def build_preview(paths: list[str], opts: Options, progress: Progress | None = None) -> Preview:
    """앞쪽 파일 몇 개로 결과 모양을 보여 준다. 제목행은 결과처럼 첫 파일에서만 가져온다."""
    say = progress or (lambda s: None)
    say("미리보기 만드는 중...")
    with Recoverer() as rec:
        sources = resolve(paths[:PREVIEW_FILES], rec.recover)
    plan = plan_sheets(sources, opts)

    blocks = []            # (파일명, 결과 시트명, SheetData)
    for k, (src, targets) in enumerate(zip(sources, plan.targets)):
        with closing(_open(src)) as book:
            for out_name, sheet_name in zip(plan.out_names, targets):
                d = read_sheet(book[sheet_name], opts.title_rows, opts.stop_row,
                               take_header=(k == 0), limit=PREVIEW_ROWS)
                del d.data[PREVIEW_ROWS:]
                blocks.append((src.name, out_name, d))

    width = max((d.width for _, _, d in blocks), default=0)
    cols = ["행", "시트명"] + [str(i) for i in range(1, width + 1)]
    if opts.add_filename:
        cols.append("원본파일명")
    n = len(cols)

    def line(row_no, sheet, values, label):
        vals = [str(row_no), sheet] + ["" if v is None else v for v in values]
        vals += [""] * (2 + width - len(vals))
        if opts.add_filename:
            vals.append(label or "")
        return PreviewRow(tuple(vals))

    rows: list[PreviewRow] = []
    prev_file = None
    for fname, sheet, d in blocks:
        if prev_file is not None and fname != prev_file:
            rows.append(PreviewRow(("", f"=== [파일: {fname}] ===") + ("",) * (n - 2), "file_sep"))
        prev_file = fname
        rows.append(PreviewRow(("", f"[{sheet}]") + ("",) * (n - 2), "sheet_sep"))
        for i, (values, _) in enumerate(d.header, start=1):
            rows.append(line(i, sheet, values, FILENAME_HEADER if i == len(d.header) else None))
        for i, (values, _) in enumerate(d.data, start=d.data_start):
            rows.append(line(i, sheet, values, None if row_is_blank(values) else fname))
    return Preview(tuple(cols), tuple(rows))
