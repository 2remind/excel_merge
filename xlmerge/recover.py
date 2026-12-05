"""openpyxl로 열 수 없는 파일(xls, 손상 파일)을 엑셀로 xlsx로 바꾼다.

바꾼 파일은 원본 폴더가 아닌 임시 폴더에 만들고, 프로그램을 닫으면 지운다.
엑셀은 처음 필요할 때 한 번만 실행해 여러 파일에 다시 쓴다.
"""

from __future__ import annotations

import atexit
import shutil
import tempfile
from pathlib import Path

from .errors import AppError

XLSX_FORMAT = 51            # xlOpenXMLWorkbook
CORRUPT_REPAIR = 1          # xlRepairFile
FORCE_DISABLE_MACROS = 3    # msoAutomationSecurityForceDisable

_tmp_root: Path | None = None
_cache: dict[str, Path] = {}     # 원본 경로 → 변환본 (프로그램이 켜져 있는 동안 재사용)


def _tmp_dir() -> Path:
    global _tmp_root
    if _tmp_root is None:
        _tmp_root = Path(tempfile.mkdtemp(prefix="excel_merge_"))
        atexit.register(shutil.rmtree, _tmp_root, True)
    return _tmp_root


class Recoverer:
    """with 블록 안에서 recover()를 부른다. 블록을 나가면 엑셀을 닫는다."""

    def __init__(self):
        self._excel = None
        self._com = False

    def __enter__(self) -> "Recoverer":
        return self

    def __exit__(self, *exc) -> None:
        self.close()

    def _start(self):
        if self._excel is None:
            try:
                import pythoncom
                import win32com.client
            except ImportError as e:
                raise AppError("엑셀 자동 변환 기능을 쓸 수 없습니다.") from e
            pythoncom.CoInitialize()        # 백그라운드 스레드에서 부르므로 필요
            self._com = True
            try:
                excel = win32com.client.DispatchEx("Excel.Application")
            except Exception as e:
                raise AppError("Microsoft Excel을 실행할 수 없습니다.\n"
                               "xls 파일이나 손상된 파일을 읽으려면 엑셀이 설치되어 있어야 합니다.") from e
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.AskToUpdateLinks = False
            excel.AutomationSecurity = FORCE_DISABLE_MACROS
            self._excel = excel
        return self._excel

    def recover(self, path: str | Path) -> Path:
        key = str(Path(path).resolve())
        cached = _cache.get(key)
        if cached is not None and cached.exists():
            return cached
        excel = self._start()
        out = Path(tempfile.mkdtemp(dir=_tmp_dir())) / (Path(path).stem + ".xlsx")
        wb = None
        try:
            wb = excel.Workbooks.Open(key, UpdateLinks=0, ReadOnly=True, CorruptLoad=CORRUPT_REPAIR)
            wb.SaveAs(str(out), FileFormat=XLSX_FORMAT)
        except Exception as e:
            raise AppError(f"'{Path(path).name}' 파일을 열 수 없습니다.\n엑셀로 자동 복구도 하지 못했습니다.\n\n원인: {e}") from e
        finally:
            if wb is not None:
                try:
                    wb.Close(False)
                except Exception:
                    pass
        _cache[key] = out
        return out

    def close(self) -> None:
        if self._excel is not None:
            try:
                self._excel.Quit()
            except Exception:
                pass
            self._excel = None
        if self._com:
            import pythoncom
            pythoncom.CoUninitialize()
            self._com = False
