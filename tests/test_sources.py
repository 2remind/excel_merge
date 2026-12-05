from pathlib import Path

import pytest

from xlmerge.errors import AppError
from xlmerge.options import Options
from xlmerge.sources import Source, accept_paths, plan_sheets, read_sheet_names, resolve, safe_sheet_names


def src(name, *sheets):
    return Source(name, Path(name), tuple(sheets))


def test_accept_paths():
    existing = ["C:/a/1.xlsx"]
    new = ["C:/a/1.xlsx", "C:\\a\\1.XLSX", "C:/a/~$2.xlsx", "C:/a/3.csv", "C:/a/4.xls", "C:/a/5.xlsm", "C:/a/4.xls"]
    assert accept_paths(existing, new) == ["C:/a/4.xls", "C:/a/5.xlsm"]


def test_read_sheet_names(book, tmp_path):
    p = book("a.xlsx", {"첫째": [[1]], "둘 & 셋": [[2]]})
    assert read_sheet_names(p) == ["첫째", "둘 & 셋"]
    bad = tmp_path / "bad.xlsx"
    bad.write_bytes(b"not a zip")
    assert read_sheet_names(bad) is None


def test_resolve_uses_recover_only_when_needed(book, tmp_path):
    good = book("a.xlsx", {"S": [[1]]})
    bad = tmp_path / "b.xls"
    bad.write_bytes(b"old format")
    called = []

    def recover(p):
        called.append(p)
        return Path(good)

    out = resolve([good, str(bad)], recover)
    assert called == [str(bad)]
    assert out[1].readable == Path(good) and out[1].sheet_names == ("S",) and out[1].name == "b.xls"


def test_resolve_missing_file(tmp_path):
    with pytest.raises(AppError):
        resolve([str(tmp_path / "x.xlsx")], lambda p: p)


def test_plan_index_single_ignores_sheet_count():
    plan = plan_sheets([src("a", "x", "y"), src("b", "p")], Options(sheets=(0,)))
    assert plan.out_names == ("x",)
    assert plan.targets == (("x",), ("p",))


def test_plan_index_multi_requires_same_count():
    plan = plan_sheets([src("a", "x", "y"), src("b", "p", "q")], Options(sheets=(1, 0)))
    assert plan.out_names == ("y", "x") and plan.targets == (("y", "x"), ("q", "p"))
    with pytest.raises(AppError, match="시트 개수"):
        plan_sheets([src("a", "x", "y", "z"), src("b", "p", "q")], Options(sheets=(0, 1)))


def test_plan_index_missing():
    with pytest.raises(AppError, match="첫 번째 파일에 3번째"):
        plan_sheets([src("a", "x")], Options(sheets=(2,)))
    with pytest.raises(AppError, match="'b' 파일에 2번째"):
        plan_sheets([src("a", "x", "y"), src("b", "p")], Options(sheets=(1,)))


def test_plan_name_never_substitutes():
    opts = Options(sheet_mode="name", sheets=("1월", "2월"))
    plan = plan_sheets([src("a", "1월", "2월"), src("b", "2월", "기타", "1월")], opts)
    assert plan.targets == (("1월", "2월"), ("1월", "2월"))
    with pytest.raises(AppError, match="'b' 파일에 '2월'"):
        plan_sheets([src("a", "1월", "2월"), src("b", "1월", "3월")], opts)


def test_safe_sheet_names():
    long = "가" * 40
    out = safe_sheet_names([long, long, "Data", "data"])
    assert out[0] == "가" * 31 and out[1] == "가" * 28 + "(2)" and out[3] == "data(2)"
    assert all(len(n) <= 31 for n in out)
