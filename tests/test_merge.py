import datetime as dt

import openpyxl
import pytest
from openpyxl.styles import Font, PatternFill

from conftest import set_cached_values
from xlmerge.errors import AppError
from xlmerge.merge import build_preview, merge_files
from xlmerge.options import Options


def rows_of(path, sheet=None):
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    return [list(r) for r in ws.iter_rows(values_only=True)], ws


def test_basic_merge(book, tmp_path):
    a = book("a.xlsx", {"S": [["이름", "점수"], ["갑", 1], [None, None], ["을", 2], [None, None], [None]]})
    b = book("b.xlsx", {"T": [["NAME", "SCORE", "비고"], ["병", 3, "x"]]})
    out = tmp_path / "out.xlsx"
    report = merge_files([a, b], Options(keep_format=False), out)
    rows, ws = rows_of(out)
    assert ws.title == "S"
    assert rows == [
        ["이름", "점수", None, "원본 파일명"],      # 제목행은 첫 파일에서만
        ["갑", 1, None, "a.xlsx"],
        [None, None, None, None],                    # 중간 빈 행은 그대로, 파일명 없음
        ["을", 2, None, "a.xlsx"],                   # 뒤쪽 빈 행은 버림
        ["병", 3, "x", "b.xlsx"],                    # 파일명 열은 가장 넓은 열 다음에 맞춤
    ]
    assert report.files == 2 and report.rows == {"S": 5}


def test_no_header_no_filename_stop_row(book, tmp_path):
    a = book("a.xlsx", {"S": [["h"], [1], [2], ["합계"]]})
    b = book("b.xlsx", {"S": [["h"], [3], [4], ["합계"]]})
    out = tmp_path / "o.xlsx"
    merge_files([a, b], Options(title_rows=0, stop_row=4, add_filename=False, keep_format=False), out)
    assert rows_of(out)[0] == [["h"], [1], [2], ["h"], [3], [4]]


def test_header_rows_padded_when_file_is_short(book, tmp_path):
    a = book("a.xlsx", {"S": [["only"]]})
    b = book("b.xlsx", {"S": [["x"], ["y"], ["z"], ["data"]]})
    out = tmp_path / "o.xlsx"
    merge_files([a, b], Options(title_rows=3, keep_format=False), out)
    rows = rows_of(out)[0]
    assert rows[0][0] == "only" and rows[2] == [None, "원본 파일명"] and rows[3] == ["data", "b.xlsx"]


def test_formulas_become_values(book, tmp_path):
    p = book("a.xlsx", {"S": [["a", "b", "합"], [1, 2, "=A2+B2"], [3, 4, "=A3+B3"]]})
    set_cached_values(tmp_path / "a.xlsx", {"C2": "3", "C3": "7"})
    out = tmp_path / "o.xlsx"
    merge_files([p, p], Options(keep_format=True, add_filename=False), out)
    assert [r[2] for r in rows_of(out)[0]] == ["합", 3, 7, 3, 7]


def test_text_starting_with_equals_stays_text(book, tmp_path):
    p = book("a.xlsx", {"S": [["h"], ["x"]]})
    wb = openpyxl.load_workbook(p)
    wb["S"]["A2"].value = "=A1"
    wb["S"]["A2"].data_type = "s"
    wb.save(p)
    out = tmp_path / "o.xlsx"
    merge_files([p], Options(keep_format=False, add_filename=False), out)
    wb2 = openpyxl.load_workbook(out)
    assert wb2.active["A2"].value == "=A1" and wb2.active["A2"].data_type == "s"


def test_styles_and_merges(book, tmp_path):
    bold = lambda c: setattr(c, "font", Font(bold=True, color="FF0000"))
    fill = lambda c: setattr(c, "fill", PatternFill("solid", fgColor="FFFF00"))
    datefmt = lambda c: setattr(c, "number_format", "yyyy-mm-dd")
    a = book("a.xlsx", {"S": [["제목", None], ["갑", dt.datetime(2026, 1, 2)], ["을", None]]},
             merges={"S": ["A1:B1", "A3:B3"]}, styles={"S": {"A1": bold, "B2": datefmt, "A3": fill}})
    b = book("b.xlsx", {"S": [["제목", None], ["병", 1], ["정", 2], [None, None]]},
             merges={"S": ["A1:B1", "A2:A3", "A4:B4"]}, styles={"S": {"A2": bold}})
    out = tmp_path / "o.xlsx"
    merge_files([a, b], Options(keep_format=True, add_filename=False), out)
    _, ws = rows_of(out)
    assert sorted(str(r) for r in ws.merged_cells.ranges) == ["A1:B1", "A3:B3", "A4:A5"]
    assert ws["A1"].font.b and ws["A1"].font.color.rgb == "00FF0000"
    assert ws["B2"].number_format == "yyyy-mm-dd" and ws["B2"].value == dt.datetime(2026, 1, 2)
    assert ws["A3"].fill.fgColor.rgb == "00FFFF00"
    assert ws["A4"].font.b and not ws["A5"].font.b


def test_keep_format_off_drops_merges_and_styles(book, tmp_path):
    a = book("a.xlsx", {"S": [["h", None], [1, 2]]}, merges={"S": ["A1:B1"]},
             styles={"S": {"A2": lambda c: setattr(c, "font", Font(bold=True))}})
    out = tmp_path / "o.xlsx"
    merge_files([a], Options(keep_format=False), out)
    _, ws = rows_of(out)
    assert not ws.merged_cells.ranges and not ws["A2"].font.b


def test_multi_sheet(book, tmp_path):
    a = book("a.xlsx", {"1월": [["h"], ["a1"]], "2월": [["h"], ["a2"]]})
    b = book("b.xlsx", {"1월": [["h"], ["b1"]], "2월": [["h"], ["b2"]]})
    out = tmp_path / "o.xlsx"
    merge_files([a, b], Options(sheet_mode="name", sheets=("2월", "1월"), add_filename=False), out)
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["2월", "1월"]
    assert [r[0] for r in wb["1월"].iter_rows(values_only=True)] == ["h", "a1", "b1"]


def test_wrong_dimension_tag_does_not_truncate(book, tmp_path):
    import re, shutil, zipfile
    p = tmp_path / "a.xlsx"
    book("a.xlsx", {"S": [["h"], [1], [2], [3]]})
    tmp = tmp_path / "t.xlsx"
    with zipfile.ZipFile(p) as zin, zipfile.ZipFile(tmp, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = re.sub(rb'<dimension ref="[^"]+"', b'<dimension ref="A1"', data)
            zout.writestr(item, data)
    shutil.move(tmp, p)
    out = tmp_path / "o.xlsx"
    merge_files([str(p)], Options(add_filename=False), out)
    assert rows_of(out)[0] == [["h"], [1], [2], [3]]


def test_save_error_is_friendly(book, tmp_path):
    a = book("a.xlsx", {"S": [["h"]]})
    with pytest.raises(AppError, match="저장하지 못했습니다"):
        merge_files([a], Options(), tmp_path / "nofolder" / "o.xlsx")


def test_unreadable_file_names_the_file(book, tmp_path):
    a = book("a.xlsx", {"S": [["h"]]})
    bad = tmp_path / "깨짐.xlsx"
    bad.write_bytes(b"junk")

    import xlmerge.merge as m

    class NoExcel:
        def __enter__(self): return self
        def __exit__(self, *a): pass
        def recover(self, p): raise AppError(f"'{bad.name}' 파일을 열 수 없습니다.")

    orig = m.Recoverer
    m.Recoverer = NoExcel
    try:
        with pytest.raises(AppError, match="깨짐.xlsx"):
            merge_files([a, str(bad)], Options(), tmp_path / "o.xlsx")
    finally:
        m.Recoverer = orig


def test_preview(book):
    a = book("a.xlsx", {"S": [["이름", "점수"], ["갑", 1], [None, None], ["을", 2]]})
    b = book("b.xlsx", {"S": [["이름", "점수"], [None, None], [None, None]]})       # 데이터 없음
    c = book("c.xlsx", {"S": [["이름", "점수", "비고"], [None], ["병", 3, "z"], ["정", 4]]})
    d = book("d.xlsx", {"S": [["x"], ["안 보임"]]})                                  # 4번째 파일은 제외
    p = build_preview([a, b, c, d], Options())
    assert p.columns == ("행", "시트명", "1", "2", "3", "원본파일명")
    assert [(r.tag, r.values) for r in p.rows] == [
        ("sheet_sep", ("", "[S]", "", "", "", "")),
        ("", ("1", "S", "이름", "점수", "", "원본 파일명")),
        ("", ("2", "S", "갑", 1, "", "a.xlsx")),
        ("", ("3", "S", "", "", "", "")),
        ("file_sep", ("", "=== [파일: b.xlsx] ===", "", "", "", "")),
        ("sheet_sep", ("", "[S]", "", "", "", "")),
        ("file_sep", ("", "=== [파일: c.xlsx] ===", "", "", "", "")),
        ("sheet_sep", ("", "[S]", "", "", "", "")),
        ("", ("2", "S", "", "", "", "")),
        ("", ("3", "S", "병", 3, "z", "c.xlsx")),
    ]
