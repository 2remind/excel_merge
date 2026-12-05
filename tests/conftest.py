import re
import shutil
import zipfile
from pathlib import Path

import openpyxl
import pytest


def make_book(path: Path, sheets: dict, merges: dict | None = None, styles: dict | None = None) -> Path:
    """sheets: {시트명: [[값, ...], ...]}, merges: {시트명: ["A1:B1", ...]},
    styles: {시트명: {"A2": callable(cell)}}"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r, row in enumerate(rows, start=1):
            for c, v in enumerate(row, start=1):
                if v is not None:
                    ws.cell(r, c, v)
        for rng in (merges or {}).get(name, []):
            ws.merge_cells(rng)
        for coord, fn in (styles or {}).get(name, {}).items():
            fn(ws[coord])
    wb.save(path)
    return path


def set_cached_values(path: Path, values: dict[str, str], sheet_index: int = 1) -> None:
    """openpyxl은 수식의 계산값을 저장하지 않으므로, 엑셀이 저장한 것처럼 <v>를 채운다."""
    tmp = path.with_suffix(".tmp")
    member = f"xl/worksheets/sheet{sheet_index}.xml"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == member:
                xml = data.decode()
                for coord, v in values.items():
                    xml = re.sub(rf'(<c r="{coord}"[^>]*>\s*<f>[^<]*</f>)\s*(<v\s*/>|<v>[^<]*</v>)?',
                                 rf"\1<v>{v}</v>", xml)
                data = xml.encode()
            zout.writestr(item, data)
    shutil.move(tmp, path)


def excel_available() -> bool:
    try:
        import win32com.client
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Excel.Application"))
        return True
    except Exception:
        return False


@pytest.fixture
def book(tmp_path):
    def _make(name, sheets, **kw):
        return str(make_book(tmp_path / name, sheets, **kw))
    return _make
