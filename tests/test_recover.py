"""실제 엑셀로 xls를 만들어 변환·취합까지 확인한다. 엑셀이 없는 PC에서는 건너뛴다."""

import threading

import openpyxl
import pytest

from conftest import excel_available
from xlmerge.merge import merge_files
from xlmerge.options import Options

pytestmark = pytest.mark.skipif(not excel_available(), reason="Microsoft Excel 없음")


def make_xls(src_xlsx, dst_xls):
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(src_xlsx))
        wb.SaveAs(str(dst_xls), FileFormat=56)      # xlExcel8
        wb.Close(False)
    finally:
        excel.Quit()
        pythoncom.CoUninitialize()


def test_xls_is_converted_in_temp_folder_from_worker_thread(book, tmp_path):
    a = book("a.xlsx", {"S": [["h"], ["xlsx"]]})
    seed = book("seed.xlsx", {"S": [["h"], ["xls"]]})
    xls = tmp_path / "old.xls"
    make_xls(seed, xls)
    before = set(tmp_path.iterdir())
    out = tmp_path / "o.xlsx"
    errors = []

    def work():         # 화면에서처럼 백그라운드 스레드에서 돌린다(COM 초기화 확인)
        try:
            merge_files([a, str(xls)], Options(), out)
        except Exception as e:
            errors.append(e)

    t = threading.Thread(target=work)
    t.start()
    t.join(120)
    assert not errors
    rows = [list(r) for r in openpyxl.load_workbook(out).active.iter_rows(values_only=True)]
    assert rows == [["h", "원본 파일명"], ["xlsx", "a.xlsx"], ["xls", "old.xls"]]
    assert set(tmp_path.iterdir()) - before == {out}       # 원본 폴더에 복구본을 남기지 않음
