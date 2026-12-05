"""새 버전 확인. 인터넷이 안 되거나 응답이 이상하면 조용히 None."""

from __future__ import annotations

import json
import re
import urllib.request
from dataclasses import dataclass
from typing import Callable

UPDATE_URL = "https://raw.githubusercontent.com/2remind/excel_merge/main/version.json"
TIMEOUT_SECONDS = 5


@dataclass(frozen=True)
class UpdateInfo:
    version: str
    download_url: str
    notes: str


def parse_version(s: str) -> tuple[int, ...]:
    nums = re.findall(r"\d+", str(s))
    return tuple(int(n) for n in nums) if nums else (0,)


def _fetch() -> bytes:
    req = urllib.request.Request(UPDATE_URL, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=TIMEOUT_SECONDS) as res:
        return res.read()


def check_update(current: str, fetch: Callable[[], bytes] | None = None) -> UpdateInfo | None:
    try:
        data = json.loads((fetch or _fetch)().decode("utf-8"))
        latest = str(data.get("version", "")).strip()
        if not latest or parse_version(latest) <= parse_version(current):
            return None
        return UpdateInfo(latest, str(data.get("download_url", "")).strip(), str(data.get("notes", "")).strip())
    except Exception:
        return None


def update_message(current: str, info: UpdateInfo) -> str:
    msg = f"새 버전이 나왔습니다.\n\n현재 버전: {current}\n최신 버전: {info.version}\n"
    if info.notes:
        msg += f"\n[변경 내용]\n{info.notes}\n"
    return msg + "\n지금 다운로드 페이지를 여시겠습니까?\n(예를 누르면 프로그램이 종료됩니다.)"
