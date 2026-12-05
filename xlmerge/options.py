"""취합 설정과 입력값 검사."""

from __future__ import annotations

from dataclasses import dataclass

from .errors import AppError

INPUT_ERROR = "입력 오류"
INDEX_EXAMPLE = "예: 1-3, 5, 8"
NAME_EXAMPLE = "예: 1월, 2월, 3월"


@dataclass(frozen=True)
class Options:
    title_rows: int = 1                 # 0이면 제목행 없음(모든 파일의 모든 행을 가져옴)
    stop_row: int | None = None         # 이 행부터는 가져오지 않음
    sheet_mode: str = "index"           # "index"(순번) / "name"(시트명)
    sheets: tuple = (0,)                # 순번이면 0부터 센 번호, 시트명이면 이름
    keep_format: bool = True
    add_filename: bool = True


def _positive_int(text: str, what: str) -> int:
    t = str(text).strip()
    if not t.isdigit() or int(t) < 1:
        raise AppError(f"{what}은 1 이상의 숫자로 입력해 주세요.", INPUT_ERROR)
    return int(t)


def parse_rows(use_header: bool, title_text: str, use_stop: bool, stop_text: str) -> tuple[int, int | None]:
    """(제목행 수, 미취합 행)을 돌려준다."""
    title = _positive_int(title_text, "제목행") if use_header else 0
    stop = None
    if use_stop:
        stop = _positive_int(stop_text, "미취합 행")
        if stop <= title:
            raise AppError("미취합 행은 제목행보다 큰 숫자여야 합니다.", INPUT_ERROR)
    return title, stop


def parse_sheets(mode: str, text: str) -> tuple:
    """시트 지정 입력을 해석한다. 순번은 0부터 센 번호로, 중복은 처음 것만 남긴다."""
    text = str(text).strip()
    parts = [p.strip() for p in text.split(",") if p.strip()]
    if mode == "name":
        if not parts:
            raise AppError(f"취합할 시트명을 입력해 주세요.  ({NAME_EXAMPLE})", INPUT_ERROR)
        return tuple(dict.fromkeys(parts))

    if not parts:
        raise AppError(f"취합할 시트 순번을 입력해 주세요.  ({INDEX_EXAMPLE})", INPUT_ERROR)
    bad = AppError(f"시트 순번 입력이 올바르지 않습니다.  ({INDEX_EXAMPLE})", INPUT_ERROR)
    out: list[int] = []
    for p in parts:
        lo, sep, hi = p.partition("-")
        lo, hi = lo.strip(), hi.strip()
        if not lo.isdigit() or (sep and not hi.isdigit()):
            raise bad
        a = int(lo)
        b = int(hi) if sep else a
        if a < 1 or b < a:
            raise bad
        out.extend(range(a - 1, b))
    return tuple(dict.fromkeys(out))


def build_options(*, use_header: bool, title_text: str, use_stop: bool, stop_text: str,
                  sheet_mode: str, sheet_text: str, keep_format: bool, add_filename: bool) -> Options:
    title, stop = parse_rows(use_header, title_text, use_stop, stop_text)
    return Options(title, stop, sheet_mode, parse_sheets(sheet_mode, sheet_text), keep_format, add_filename)
