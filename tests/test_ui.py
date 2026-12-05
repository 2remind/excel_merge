import time

import openpyxl
import pytest

from xlmerge import __version__
from xlmerge.ui import App


@pytest.fixture
def app():
    a = App()
    a.update()
    yield a
    a.destroy()


def wait_idle(app, timeout=20):
    end = time.time() + timeout
    while time.time() < end:
        app.update()
        if not app._busy:
            return
        time.sleep(0.02)
    raise AssertionError("작업이 끝나지 않음")


def test_title(app):
    assert app.title() == f"엑셀 취합 도우미 v{__version__}"


def test_file_list(app, book):
    a, b, c = book("b.xlsx", {"S": [[1]]}), book("a.xlsx", {"S": [[1]]}), book("c.xlsx", {"S": [[1]]})
    app.add_files([a, b, a, "x.csv"])
    app.add_files([c])
    assert list(app.listbox.get(0, "end")) == ["b.xlsx", "a.xlsx", "c.xlsx"]
    app.sort_files(False)
    assert list(app.listbox.get(0, "end")) == ["a.xlsx", "b.xlsx", "c.xlsx"]
    app.listbox.selection_set(0)
    app.remove_selected()
    assert app.files == [a, c]


def test_preview_and_merge_run_in_background(app, book, tmp_path, monkeypatch):
    a = book("a.xlsx", {"S": [["h"], [1]]})
    b = book("b.xlsx", {"S": [["h"], [2]]})
    app.add_files([a, b])

    app.preview()
    assert app._busy
    wait_idle(app)
    # [S], 제목, a의 1행, 파일 구분, [S], b의 1행
    assert len(app.tree.get_children()) == 6

    out = tmp_path / "out.xlsx"
    monkeypatch.setattr("xlmerge.ui.filedialog.asksaveasfilename", lambda **k: str(out))
    asked = []
    monkeypatch.setattr("xlmerge.ui.messagebox.askyesno", lambda *a, **k: asked.append(a) or False)
    app.consolidate()
    wait_idle(app)
    assert asked and asked[0][0] == "완료"
    assert [r for r in openpyxl.load_workbook(out).active.iter_rows(values_only=True)] == [
        ("h", "원본 파일명"), (1, "a.xlsx"), (2, "b.xlsx")]


def test_input_error_shows_message(app, book, monkeypatch):
    app.add_files([book("a.xlsx", {"S": [[1]]})])
    app.title_row.delete(0, "end")
    app.title_row.insert(0, "0")
    shown = []
    monkeypatch.setattr("xlmerge.ui.messagebox.showerror", lambda *a, **k: shown.append(a))
    app.preview()
    assert shown and "제목행" in shown[0][1] and not app._busy
