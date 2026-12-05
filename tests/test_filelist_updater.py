import urllib.error

import pytest

from xlmerge.filelist import move_block, sort_by_name
from xlmerge.updater import UpdateInfo, check_update, parse_version, update_message


def test_move_block():
    items = list("abcde")
    assert move_block(items, [1, 3], 1) == (list("acbed"), [2, 4])
    assert move_block(items, [0, 1], -1) is None
    assert move_block(items, [4], 1) is None
    assert move_block(items, [2, 3], -1) == (list("acdbe"), [1, 2])


def test_sort_by_name():
    paths = ["C:/z/b.xlsx", "C:/a/c.xlsx", "C:/y/a.xlsx"]
    assert sort_by_name(paths) == ["C:/y/a.xlsx", "C:/z/b.xlsx", "C:/a/c.xlsx"]
    assert sort_by_name(paths, reverse=True)[0] == "C:/a/c.xlsx"


def test_newer_version():
    data = b'{"version": "2.1.0", "download_url": "https://x", "notes": "n"}'
    assert check_update("2.0.0", fetch=lambda: data) == UpdateInfo("2.1.0", "https://x", "n")
    assert check_update("2.1.0", fetch=lambda: data) is None
    assert "최신 버전: 2.1.0" in update_message("2.0.0", UpdateInfo("2.1.0", "", "n"))


@pytest.mark.parametrize("fetch", [lambda: (_ for _ in ()).throw(urllib.error.URLError("x")),
                                   lambda: b"not json", lambda: b"{}"])
def test_silent_on_failure(fetch):
    assert check_update("2.0.0", fetch=fetch) is None


def test_parse_version():
    assert parse_version("2.0.10") > parse_version("2.0.9")
