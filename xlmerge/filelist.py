"""파일 목록 순서 바꾸기(화면과 떼어 놓아 테스트할 수 있게)."""

from __future__ import annotations

import os
from typing import Sequence


def move_block(items: Sequence, selected: Sequence[int], step: int) -> tuple[list, list[int]] | None:
    """선택한 항목들을 한 칸(step=±1) 옮긴다. 끝에 막히면 None."""
    sel = sorted(set(selected))
    if not sel or step not in (1, -1):
        return None
    if sel[0] + step < 0 or sel[-1] + step >= len(items):
        return None
    out = list(items)
    for i in (reversed(sel) if step == 1 else sel):
        out[i], out[i + step] = out[i + step], out[i]
    return out, [i + step for i in sel]


def sort_by_name(items: Sequence[str], reverse: bool = False) -> list[str]:
    return sorted(items, key=lambda p: os.path.basename(p), reverse=reverse)
