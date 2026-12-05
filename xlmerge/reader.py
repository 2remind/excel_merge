"""시트 하나를 한 번만 훑어 제목행·데이터행·병합 정보를 읽는다.

openpyxl 읽기 전용 모드로 열린 시트를 받는다. 값은 수식이 아닌 계산된 값이다.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Callable

from openpyxl.utils.cell import range_boundaries

_MERGE_RE = re.compile(rb'<(?:\w+:)?mergeCell\b[^>]*?\bref="([^"]+)"')

# 한 행: (값들, 서식들). 서식을 가져오지 않으면 서식들은 None.
Row = tuple[tuple[Any, ...], tuple[Any, ...] | None]


def is_blank(v: Any) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def row_is_blank(values: tuple) -> bool:
    return all(is_blank(v) for v in values)


@dataclass
class SheetData:
    header: list[Row] = field(default_factory=list)   # 제목행(가져올 때만)
    data: list[Row] = field(default_factory=list)     # 제목행 다음부터 값이 있는 마지막 행까지
    data_start: int = 1                               # data[0]의 원본 행 번호
    merges: list[tuple[int, int, int, int]] = field(default_factory=list)
    # merges: (min_col, 첫 행, max_col, 끝 행). 행은 header+data를 이어 붙인 목록에서의 0부터 센 위치

    @property
    def width(self) -> int:
        return max((len(v) for v, _ in self.header + self.data), default=0)


def read_merges(ws) -> list[tuple[int, int, int, int]]:
    """읽기 전용 시트는 병합 정보를 주지 않으므로 시트 XML에서 직접 찾는다."""
    with ws._get_source() as src:
        xml = src.read()
    return [range_boundaries(m.decode()) for m in _MERGE_RE.findall(xml)]


def read_sheet(ws, title_rows: int, stop_row: int | None, *, take_header: bool,
               style: Callable[[Any], Any] | None = None, limit: int | None = None) -> SheetData:
    """시트를 읽는다.

    style: 원본 셀을 받아 결과 파일용 서식을 돌려주는 함수. None이면 값만 읽는다.
    limit: 데이터 행을 이만큼만 필요로 할 때(미리보기). 충분히 읽으면 멈춘다.
    """
    ws.reset_dimensions()       # 잘못 적힌 크기 정보 때문에 행이 잘리지 않도록
    max_row = stop_row - 1 if stop_row else None
    values_only = style is None
    out = SheetData(data_start=title_rows + 1)
    last = -1                   # 값이 있는 마지막 데이터 행의 위치

    if max_row is None or max_row >= 1:
        for r, row in enumerate(ws.iter_rows(min_row=1, max_row=max_row, values_only=values_only), start=1):
            if values_only:
                item = (tuple(row), None)
            else:
                item = (tuple(c.value for c in row), tuple(style(c) for c in row))
            if r <= title_rows:
                if take_header:
                    out.header.append(item)
                continue
            out.data.append(item)
            if not row_is_blank(item[0]):
                last = len(out.data) - 1
                if limit is not None and last >= limit - 1:
                    break

    del out.data[last + 1:]
    if take_header:
        out.header.extend([((), None if values_only else ())] * (title_rows - len(out.header)))

    if style is not None:
        out.merges = _map_merges(read_merges(ws), title_rows, take_header, len(out.data))
    return out


def _map_merges(merges, title_rows: int, take_header: bool, n_data: int):
    """원본 행 번호를 header+data 목록의 위치로 바꾸고, 가져오지 않는 행에 걸친 병합은 버린다."""
    def pos(r: int) -> int | None:
        if r <= title_rows:
            return r - 1 if take_header else None
        i = r - title_rows - 1
        if i >= n_data:
            return None
        return i + (title_rows if take_header else 0)

    out = []
    for min_col, min_row, max_col, max_row in merges:
        a, b = pos(min_row), pos(max_row)
        if a is not None and b is not None:
            out.append((min_col, a, max_col, b))
    return out
