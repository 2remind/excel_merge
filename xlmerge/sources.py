"""취합할 파일 받기, 시트 이름 읽기, 파일별로 가져올 시트 정하기."""

from __future__ import annotations

import os
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable
from xml.etree import ElementTree

from .errors import AppError
from .options import Options

EXTENSIONS = (".xlsx", ".xlsm", ".xls")
MAX_SHEET_NAME = 31
SHEET_ERROR = "시트 확인"


def accept_paths(existing: Iterable[str], new: Iterable[str]) -> list[str]:
    """new 가운데 목록에 넣을 파일만 골라 돌려준다. (엑셀 임시 파일·중복·다른 형식 제외)"""
    seen = {os.path.normcase(os.path.abspath(p)) for p in existing}
    out = []
    for p in new:
        p = str(p)
        name = os.path.basename(p)
        if name.startswith("~$") or not name.lower().endswith(EXTENSIONS):
            continue
        key = os.path.normcase(os.path.abspath(p))
        if key not in seen:
            seen.add(key)
            out.append(p)
    return out


def read_sheet_names(path: str | Path) -> list[str] | None:
    """xlsx 안의 workbook.xml만 읽어 시트 이름을 순서대로 돌려준다. 읽을 수 없으면 None."""
    try:
        with zipfile.ZipFile(path) as z:
            root = ElementTree.fromstring(z.read("xl/workbook.xml"))
    except (OSError, KeyError, zipfile.BadZipFile, ElementTree.ParseError):
        return None
    names = [el.get("name") for el in root.iter() if el.tag.rsplit("}", 1)[-1] == "sheet"]
    return names if names and all(names) else None


@dataclass(frozen=True)
class Source:
    path: str            # 사용자가 고른 원본
    readable: Path       # 실제로 읽을 파일(원본 또는 임시 폴더의 변환본)
    sheet_names: tuple[str, ...]

    @property
    def name(self) -> str:
        return os.path.basename(self.path)


def resolve(paths: Iterable[str], recover: Callable[[str], Path]) -> list[Source]:
    """파일마다 시트 이름을 읽는다. 바로 읽을 수 없는 파일은 recover로 변환한다."""
    out = []
    for p in paths:
        if not os.path.exists(p):
            raise AppError(f"'{os.path.basename(p)}' 파일을 찾을 수 없습니다.", "파일 없음")
        readable = Path(p)
        names = read_sheet_names(readable) if readable.suffix.lower() != ".xls" else None
        if names is None:
            readable = recover(p)
            names = read_sheet_names(readable)
            if names is None:
                raise AppError(f"'{os.path.basename(p)}' 파일의 시트를 읽을 수 없습니다.")
        out.append(Source(p, readable, tuple(names)))
    return out


@dataclass(frozen=True)
class SheetPlan:
    out_names: tuple[str, ...]              # 결과 파일의 시트 이름
    targets: tuple[tuple[str, ...], ...]    # 파일별로 가져올 시트 이름(out_names와 같은 순서)


def plan_sheets(sources: list[Source], opts: Options) -> SheetPlan:
    if not sources:
        raise AppError("취합할 파일이 없습니다.", "안내")
    first = sources[0]
    multi = len(opts.sheets) > 1
    targets = []
    if opts.sheet_mode == "index":
        for idx in opts.sheets:
            if idx >= len(first.sheet_names):
                raise AppError(f"첫 번째 파일에 {idx + 1}번째 시트가 없습니다. (총 {len(first.sheet_names)}개)",
                               SHEET_ERROR)
        for s in sources:
            if multi and len(s.sheet_names) != len(first.sheet_names):
                raise AppError("순번으로 여러 시트를 취합할 때는 모든 파일의 시트 개수가 같아야 합니다.\n"
                               f"기준 파일({first.name}): {len(first.sheet_names)}개\n"
                               f"대상 파일({s.name}): {len(s.sheet_names)}개", SHEET_ERROR)
            missing = [i + 1 for i in opts.sheets if i >= len(s.sheet_names)]
            if missing:
                raise AppError(f"'{s.name}' 파일에 {missing[0]}번째 시트가 없습니다.", SHEET_ERROR)
            targets.append(tuple(s.sheet_names[i] for i in opts.sheets))
        out = [first.sheet_names[i] for i in opts.sheets]
    else:
        for s in sources:
            missing = [n for n in opts.sheets if n not in s.sheet_names]
            if missing:
                which = "첫 번째 파일" if s is first else f"'{s.name}' 파일"
                raise AppError(f"{which}에 '{missing[0]}' 시트가 없습니다.", SHEET_ERROR)
            targets.append(tuple(opts.sheets))
        out = list(opts.sheets)
    return SheetPlan(tuple(safe_sheet_names(out)), tuple(targets))


def safe_sheet_names(names: Iterable[str]) -> list[str]:
    """엑셀 시트 이름 규칙(31자, 대소문자 무시 중복 불가)에 맞춘다."""
    out, used = [], set()
    for n in names:
        base = n[:MAX_SHEET_NAME]
        cand, k = base, 2
        while cand.lower() in used:
            suffix = f"({k})"
            cand = base[:MAX_SHEET_NAME - len(suffix)] + suffix
            k += 1
        used.add(cand.lower())
        out.append(cand)
    return out
