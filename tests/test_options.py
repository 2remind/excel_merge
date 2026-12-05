import pytest

from xlmerge.errors import AppError
from xlmerge.options import parse_rows, parse_sheets


def test_rows():
    assert parse_rows(True, "2", False, "") == (2, None)
    assert parse_rows(False, "x", True, "5") == (0, 5)
    assert parse_rows(True, " 1 ", True, "50") == (1, 50)


@pytest.mark.parametrize("args", [(True, "0", False, ""), (True, "a", False, ""), (True, "", False, ""),
                                  (False, "", True, "-1"), (True, "3", True, "3")])
def test_rows_invalid(args):
    with pytest.raises(AppError):
        parse_rows(*args)


def test_index_sheets():
    assert parse_sheets("index", "1-3, 5, 8") == (0, 1, 2, 4, 7)
    assert parse_sheets("index", "2, 2, 1 - 2") == (1, 0)
    assert parse_sheets("index", "1,") == (0,)


@pytest.mark.parametrize("text", ["", "0", "3-1", "a", "1-", "-2", "1-2-3", "1.5"])
def test_index_invalid(text):
    with pytest.raises(AppError):
        parse_sheets("index", text)


def test_name_sheets():
    assert parse_sheets("name", " 1월, 2월 ,1월") == ("1월", "2월")
    with pytest.raises(AppError):
        parse_sheets("name", " , ")
