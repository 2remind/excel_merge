"""화면. 구성은 v1.0.2와 같고, 취합·미리보기는 백그라운드 스레드에서 돈다."""

from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
import traceback
import webbrowser
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk

from . import __version__
from .errors import AppError
from .filelist import move_block, sort_by_name
from .merge import Preview, build_preview, merge_files
from .options import INDEX_EXAMPLE, NAME_EXAMPLE, build_options
from .sources import accept_paths
from .updater import check_update, update_message

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except Exception:          # 끌어다 놓기 없이도 동작한다
    DND_FILES = None
    TkinterDnD = None

APP_NAME = "엑셀 취합 도우미"
BG = "#EEF1F6"
NAVY = "#1F2A44"
NAVY_L = "#2B3A5C"
BLUE = "#3B8ED0"
GREEN = "#2F9E7A"
GREEN_H = "#25805F"
GRAY = "#8A94A6"
GRAY_H = "#6F7A8E"
RED = "#E74C3C"
RED_H = "#C0392B"
TEXT_SUB = "#667085"
PLACEHOLDER = "#A0A8B8"
FONT = "Malgun Gothic"

READY = "준비됨"
POLL_MS = 100
SHIFT, CTRL = 0x0001, 0x0004
DRAG_THRESHOLD = 3


def text_width(value) -> int:
    """미리보기 열 너비(픽셀) 어림값. 한글은 영문의 1.8배로 본다."""
    s = "" if value is None else str(value)
    return int(sum(1.8 if ord(c) > 127 else 1 for c in s) * 8) + 15


_Base = (ctk.CTk, TkinterDnD.DnDWrapper) if TkinterDnD is not None else (ctk.CTk,)


class App(*_Base):
    def __init__(self):
        super().__init__()
        self._dnd = False
        if TkinterDnD is not None:
            try:
                self.TkdndVersion = TkinterDnD._require(self)
                self._dnd = True
            except Exception:
                pass

        self.title(f"{APP_NAME} v{__version__}")
        self.geometry("1180x820")
        self.minsize(1000, 720)
        self.configure(fg_color=BG)

        self.files: list[str] = []
        self._events: queue.Queue = queue.Queue()
        self._busy = False
        self._drag: dict | None = None

        self.build_ui()
        if self._dnd:
            self.register_drop_targets(self)

        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self._poll_id = self.after(POLL_MS, self._poll)
        self._update_id = self.after(600, self._start_update_check)

    # ───────── 화면 만들기 ─────────
    def build_ui(self) -> None:
        self._build_sidebar()
        main = ctk.CTkFrame(self, corner_radius=0, fg_color=BG)
        main.pack(side="left", fill="both", expand=True)

        bar = ctk.CTkFrame(main, height=36, fg_color="white", corner_radius=0)
        bar.pack(side="bottom", fill="x")
        self.status = ctk.CTkLabel(bar, text=READY, text_color=TEXT_SUB, anchor="w")
        self.status.pack(side="left", padx=16)

        ctk.CTkLabel(main, text=APP_NAME, anchor="w",
                     font=ctk.CTkFont(size=22, weight="bold")).pack(fill="x", padx=28, pady=(24, 0))
        ctk.CTkLabel(main, text="여러 엑셀 파일을 목록에 담고 순서를 정해 하나의 엑셀 파일로 합칩니다. "
                                "파일을 창 위로 끌어다 놓아도 추가됩니다.",
                     anchor="w", justify="left", text_color=TEXT_SUB).pack(fill="x", padx=28, pady=(2, 14))

        body = ctk.CTkFrame(main, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=28, pady=(0, 14))
        self._build_options(body)

        btns = ctk.CTkFrame(body, fg_color="transparent")
        btns.pack(fill="x", pady=(0, 10))
        self.btn_preview = ctk.CTkButton(btns, text="🔍 데이터 미리보기", command=self.preview, height=42,
                                         fg_color=GRAY, hover_color=GRAY_H)
        self.btn_preview.pack(side="left", padx=(0, 6), expand=True, fill="x")
        self.btn_run = ctk.CTkButton(btns, text="🚀 취합 실행하기", command=self.consolidate, height=42,
                                     font=ctk.CTkFont(size=15, weight="bold"), fg_color=GREEN, hover_color=GREEN_H)
        self.btn_run.pack(side="right", padx=(6, 0), expand=True, fill="x")

        ctk.CTkLabel(body, text="미리보기", font=ctk.CTkFont(size=13, weight="bold"),
                     anchor="w").pack(fill="x", pady=(2, 4))
        self._build_tree(body)

    def _build_sidebar(self) -> None:
        side = ctk.CTkFrame(self, width=300, corner_radius=0, fg_color=NAVY)
        side.pack(side="left", fill="y")
        side.pack_propagate(False)

        ctk.CTkLabel(side, text="취합 대상 파일", text_color="white", anchor="w",
                     font=ctk.CTkFont(size=18, weight="bold")).pack(fill="x", padx=16, pady=(28, 10))
        ctk.CTkButton(side, text="＋ 엑셀 파일 추가", command=self.pick_files).pack(fill="x", padx=16, pady=2)
        ctk.CTkButton(side, text="－ 엑셀 파일 제거", command=self.remove_selected,
                      fg_color=RED, hover_color=RED_H).pack(fill="x", padx=16, pady=(2, 8))

        sort = ctk.CTkFrame(side, fg_color="transparent")
        sort.pack(fill="x", padx=16, pady=2)
        ctk.CTkButton(sort, text="▲ 오름차순", width=100, command=lambda: self.sort_files(False),
                      fg_color=GRAY, hover_color=GRAY_H).pack(side="left", expand=True, fill="x", padx=(0, 2))
        ctk.CTkButton(sort, text="▼ 내림차순", width=100, command=lambda: self.sort_files(True),
                      fg_color=GRAY, hover_color=GRAY_H).pack(side="right", expand=True, fill="x", padx=(2, 0))

        ctk.CTkLabel(side, text="※ 파일을 끌어다 놓아 추가하고,\n   목록에서 끌어서 순서를 바꿀 수 있습니다.",
                     font=ctk.CTkFont(size=11), text_color="#AEB8CC", justify="left",
                     anchor="w").pack(fill="x", padx=16, pady=(10, 4))

        box = ctk.CTkFrame(side, corner_radius=10, fg_color=NAVY_L, border_width=1, border_color="#3D4C70")
        box.pack(fill="both", expand=True, padx=16, pady=(4, 16))
        self.listbox = tk.Listbox(box, selectmode=tk.EXTENDED, bd=0, bg=NAVY_L, fg="white",
                                  highlightthickness=0, activestyle="none", font=(FONT, 11),
                                  selectbackground=BLUE, selectforeground="white")
        scroll = ctk.CTkScrollbar(box, command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y", padx=(0, 2), pady=6)
        self.listbox.pack(side="left", fill="both", expand=True, padx=8, pady=8)

        for key in ("<Delete>", "<BackSpace>"):
            self.listbox.bind(key, lambda e: self.remove_selected())
        self.listbox.bind("<Button-1>", self._on_press)
        self.listbox.bind("<B1-Motion>", self._on_motion)
        self.listbox.bind("<ButtonRelease-1>", self._on_release)

    def _build_options(self, parent) -> None:
        f = ctk.CTkFrame(parent, corner_radius=12, fg_color="white")
        f.pack(fill="x", pady=(0, 12))
        note = dict(font=ctk.CTkFont(size=11), text_color=TEXT_SUB, justify="left")

        ctk.CTkLabel(f, text="취합 설정", font=ctk.CTkFont(size=15, weight="bold")).grid(
            row=0, column=0, columnspan=4, sticky="w", padx=15, pady=(12, 4))

        self.use_header = tk.BooleanVar(value=True)
        ctk.CTkSwitch(f, text="제목행", variable=self.use_header, command=self._sync_entries).grid(
            row=1, column=0, sticky="w", padx=15, pady=(8, 0))
        self.title_row = ctk.CTkEntry(f, width=80, placeholder_text="예: 1", placeholder_text_color=PLACEHOLDER)
        self.title_row.insert(0, "1")
        self.title_row.grid(row=1, column=1, sticky="w", padx=(0, 5), pady=(8, 0))
        ctk.CTkLabel(f, text="※ 목록의 첫 번째 엑셀은 전부 취합하지만 이후 엑셀은 해당 행 다음부터만 취합합니다.",
                     **note).grid(row=2, column=0, columnspan=4, sticky="w", padx=15, pady=(2, 6))

        self.use_stop = tk.BooleanVar(value=False)
        ctk.CTkSwitch(f, text="미취합 행", variable=self.use_stop, command=self._sync_entries).grid(
            row=3, column=0, sticky="w", padx=15, pady=(8, 0))
        self.stop_row = ctk.CTkEntry(f, width=80, placeholder_text="예: 50", placeholder_text_color=PLACEHOLDER)
        self.stop_row.grid(row=3, column=1, sticky="w", padx=(0, 5), pady=(8, 0))
        ctk.CTkLabel(f, text="※ 해당 행 이하는 취합하지 않습니다.", **note).grid(
            row=4, column=0, columnspan=4, sticky="w", padx=15, pady=(2, 6))

        ctk.CTkLabel(f, text="시트 선택 방식:").grid(row=5, column=0, sticky="w", padx=15, pady=(8, 0))
        self.sheet_mode = tk.StringVar(value="index")
        ctk.CTkRadioButton(f, text="순번입력", variable=self.sheet_mode, value="index",
                           command=self._sheet_mode_changed).grid(row=5, column=1, sticky="w", pady=(8, 0))
        ctk.CTkRadioButton(f, text="시트명입력", variable=self.sheet_mode, value="name",
                           command=self._sheet_mode_changed).grid(row=5, column=2, sticky="w", padx=(5, 0), pady=(8, 0))
        self.sheet_val = ctk.CTkEntry(f, width=170, placeholder_text=INDEX_EXAMPLE,
                                      placeholder_text_color=PLACEHOLDER)
        self.sheet_val.grid(row=5, column=3, sticky="w", padx=5, pady=(8, 0))
        self.sheet_val.insert(0, "1")
        ctk.CTkLabel(f, text="※ 순번으로 여러 시트를 취합할 때는 각 파일의 시트 개수가 같아야 합니다.",
                     **note).grid(row=6, column=0, columnspan=4, sticky="w", padx=15, pady=(4, 6))

        self.keep_format = tk.BooleanVar(value=True)
        ctk.CTkSwitch(f, text="원본 서식(셀 병합 등) 유지", variable=self.keep_format).grid(
            row=7, column=0, columnspan=2, sticky="w", padx=15, pady=(6, 14))
        self.add_filename = tk.BooleanVar(value=True)
        ctk.CTkSwitch(f, text="마지막 열에 원본 파일명 기재", variable=self.add_filename).grid(
            row=7, column=2, columnspan=2, sticky="w", padx=10, pady=(6, 14))
        self._sync_entries()

    def _build_tree(self, parent) -> None:
        style = ttk.Style()
        style.theme_use("default")
        style.configure("Treeview", background="white", foreground=NAVY, fieldbackground="white",
                        borderwidth=0, font=(FONT, 9), rowheight=25)
        style.configure("Treeview.Heading", background="#E4E8F0", foreground=NAVY,
                        borderwidth=1, relief="flat", font=(FONT, 9, "bold"))
        style.map("Treeview", background=[("selected", BLUE)], foreground=[("selected", "white")])
        style.map("Treeview.Heading", background=[("active", "#D5DAE3")])

        card = ctk.CTkFrame(parent, corner_radius=12, fg_color="white")
        card.pack(fill="both", expand=True)
        frame = tk.Frame(card, bg="white")
        frame.pack(fill="both", expand=True, padx=10, pady=10)
        sy = ttk.Scrollbar(frame, orient="vertical")
        sy.pack(side="right", fill="y")
        sx = ttk.Scrollbar(frame, orient="horizontal")
        sx.pack(side="bottom", fill="x")
        self.tree = ttk.Treeview(frame, yscrollcommand=sy.set, xscrollcommand=sx.set, show="headings")
        self.tree.pack(side="left", fill="both", expand=True)
        sy.config(command=self.tree.yview)
        sx.config(command=self.tree.xview)
        self.tree.tag_configure("sheet_sep", background="#DCE9F8", foreground=NAVY)
        self.tree.tag_configure("file_sep", background="#DDF1E9", foreground=NAVY)

    def _sync_entries(self) -> None:
        self.title_row.configure(state="normal" if self.use_header.get() else "disabled")
        self.stop_row.configure(state="normal" if self.use_stop.get() else "disabled")

    def _sheet_mode_changed(self) -> None:
        """순번/시트명을 바꾸면 입력칸을 비우고 예시 글씨를 보여 준다."""
        self.sheet_val.delete(0, "end")
        self.sheet_val.configure(placeholder_text=INDEX_EXAMPLE if self.sheet_mode.get() == "index" else NAME_EXAMPLE)
        try:
            self.sheet_val._activate_placeholder()
        except Exception:
            pass

    def set_status(self, text: str) -> None:
        self.status.configure(text=text)

    # ───────── 파일 목록 ─────────
    def register_drop_targets(self, widget) -> None:
        try:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self._on_drop)
        except Exception:
            pass
        for child in widget.winfo_children():
            self.register_drop_targets(child)

    def _on_drop(self, event):
        self.add_files(self.tk.splitlist(event.data))
        return event.action

    def pick_files(self) -> None:
        self.add_files(filedialog.askopenfilenames(
            parent=self, title="엑셀 파일 선택", filetypes=[("Excel files", "*.xlsx *.xlsm *.xls")]))

    def add_files(self, paths) -> None:
        self.set_files(self.files + accept_paths(self.files, paths))

    def set_files(self, files: list[str], selected=()) -> None:
        self.files = list(files)
        self.listbox.delete(0, tk.END)
        if self.files:
            self.listbox.insert(tk.END, *[os.path.basename(p) for p in self.files])
        for i in selected:
            self.listbox.selection_set(i)

    def remove_selected(self) -> None:
        sel = set(self.listbox.curselection())
        if sel:
            self.set_files([p for i, p in enumerate(self.files) if i not in sel])

    def sort_files(self, reverse: bool) -> None:
        self.set_files(sort_by_name(self.files, reverse))

    # 목록 안에서 끌어 순서 바꾸기
    def _hit(self, y: int) -> int | None:
        """y 위치에 있는 항목 번호. 항목이 없는 빈 곳이면 None."""
        i = self.listbox.nearest(y)
        box = self.listbox.bbox(i) if i >= 0 else None
        return i if box and box[1] <= y <= box[1] + box[3] else None

    def _on_press(self, event):
        i = self._hit(event.y)
        if i is None:
            self.listbox.selection_clear(0, tk.END)
            self._drag = None
            return "break"
        sel = self.listbox.curselection()
        modifier = event.state & (SHIFT | CTRL)
        self._drag = {"y": event.y, "anchor": i, "moved": False, "keep": False}
        if not modifier and len(sel) > 1 and i in sel:
            self._drag["keep"] = True          # 여러 개를 고른 채로 끌 수 있게 선택을 유지
            return "break"
        return None                             # 기본 동작으로 선택을 바꾼다

    def _on_motion(self, event):
        d = self._drag
        if d is None:
            return "break"
        if not d["moved"] and abs(event.y - d["y"]) <= DRAG_THRESHOLD:
            return "break"
        d["moved"] = True
        target = max(0, min(self.listbox.nearest(event.y), len(self.files) - 1))
        sel = list(self.listbox.curselection())
        while target != d["anchor"]:
            step = 1 if target > d["anchor"] else -1
            moved = move_block(self.files, sel, step)
            if moved is None:
                break
            files, sel = moved
            self.set_files(files, sel)
            d["anchor"] += step
        return "break"

    def _on_release(self, event):
        d, self._drag = self._drag, None
        if d and d["keep"] and not d["moved"]:     # 끌지 않고 눌렀다 떼면 그 항목 하나만 고른다
            self.listbox.selection_clear(0, tk.END)
            self.listbox.selection_set(d["anchor"])

    # ───────── 백그라운드 작업 ─────────
    def _poll(self) -> None:
        while True:
            try:
                handler, args = self._events.get_nowait()
            except queue.Empty:
                break
            handler(*args)
        self._poll_id = self.after(POLL_MS, self._poll)

    def _post(self, handler, *args) -> None:
        self._events.put((handler, args))

    def _run(self, work, on_done, error_title: str) -> None:
        """work(progress)를 백그라운드에서 돌리고, 결과를 화면 스레드의 on_done으로 넘긴다."""
        self._set_busy(True)

        def target():
            try:
                result = work(lambda text: self._post(self.set_status, text))
            except AppError as e:
                self._post(self._fail, e.title, str(e))
            except Exception as e:
                traceback.print_exc()
                self._post(self._fail, error_title, f"처리 중 오류가 발생했습니다.\n\n원인: {e}")
            else:
                self._post(self._succeed, on_done, result)

        threading.Thread(target=target, daemon=True).start()

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        state = "disabled" if busy else "normal"
        self.btn_run.configure(state=state)
        self.btn_preview.configure(state=state)
        if not busy:
            self.set_status(READY)

    def _fail(self, title: str, message: str) -> None:
        self._set_busy(False)
        messagebox.showerror(title, message, parent=self)

    def _succeed(self, on_done, result) -> None:
        self._set_busy(False)
        on_done(result)

    def _read_options(self):
        if not self.files:
            messagebox.showwarning("안내", "먼저 취합할 엑셀 파일을 추가해 주세요.", parent=self)
            return None
        try:
            return build_options(
                use_header=self.use_header.get(), title_text=self.title_row.get(),
                use_stop=self.use_stop.get(), stop_text=self.stop_row.get(),
                sheet_mode=self.sheet_mode.get(), sheet_text=self.sheet_val.get(),
                keep_format=self.keep_format.get(), add_filename=self.add_filename.get())
        except AppError as e:
            messagebox.showerror(e.title, str(e), parent=self)
            return None

    # ───────── 미리보기 ─────────
    def preview(self) -> None:
        if self._busy:
            return
        self.tree.delete(*self.tree.get_children())
        opts = self._read_options()
        if opts is None:
            return
        files = list(self.files)
        self._run(lambda say: build_preview(files, opts, say), self.show_preview, "미리보기 오류")

    def show_preview(self, p: Preview) -> None:
        self.tree.delete(*self.tree.get_children())
        cols = list(p.columns)
        self.tree["columns"] = cols
        widths = {c: text_width(c) for c in cols}
        for row in p.rows:
            self.tree.insert("", "end", values=row.values, tags=(row.tag,) if row.tag else ())
            if not row.tag:
                for c, v in zip(cols, row.values):
                    widths[c] = max(widths[c], text_width(v))
        widths["행"] = 40
        for c in cols:
            self.tree.heading(c, text=c, anchor="w")
            self.tree.column(c, anchor="w", width=min(max(widths[c], 40), 400), stretch=False)

    # ───────── 취합 ─────────
    def consolidate(self) -> None:
        if self._busy:
            return
        opts = self._read_options()
        if opts is None:
            return
        out = filedialog.asksaveasfilename(parent=self, title="취합본 저장 위치 선택", defaultextension=".xlsx",
                                           filetypes=[("Excel files", "*.xlsx")], initialfile="취합완료.xlsx")
        if not out:
            return
        if os.path.normcase(os.path.abspath(out)) in {os.path.normcase(os.path.abspath(p)) for p in self.files}:
            messagebox.showerror("저장 위치 확인", "취합할 원본 파일과 같은 이름으로는 저장할 수 없습니다.", parent=self)
            return
        files = list(self.files)
        self._run(lambda say: (merge_files(files, opts, out, say), out)[1], self._finished, "취합 오류")

    def _finished(self, out: str) -> None:
        self.set_status(f"완료: {os.path.basename(out)}")
        if messagebox.askyesno("완료", "엑셀 파일 취합이 성공적으로 완료되었습니다!\n\n결과 파일을 여시겠습니까?",
                               parent=self):
            try:
                os.startfile(out)
            except OSError as e:
                messagebox.showwarning("파일 열기 실패", f"결과 파일을 여는 데 실패했습니다.\n{out}\n{e}", parent=self)

    # ───────── 새 버전 확인 ─────────
    def _start_update_check(self) -> None:
        def work():
            info = check_update(__version__)
            if info is not None:
                self._post(self._show_update, info)
        threading.Thread(target=work, daemon=True).start()

    def _show_update(self, info) -> None:
        if messagebox.askyesno("업데이트 안내", update_message(__version__, info), parent=self):
            if info.download_url:
                webbrowser.open(info.download_url)
            self.destroy()

    def destroy(self) -> None:
        for attr in ("_poll_id", "_update_id"):
            try:
                self.after_cancel(getattr(self, attr))
            except Exception:
                pass
        super().destroy()


def main() -> None:
    try:
        ctk.ThemeManager.theme["CTkFont"]["family"] = FONT
    except Exception:
        pass
    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("blue")
    App().mainloop()
