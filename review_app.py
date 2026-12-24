"""
도면 검토 프로그램 (화면)

    python review_app.py              # 실행 후 [PDF 열기]
    python review_app.py 도면.pdf      # 바로 열고 검토

  - PDF를 열면 review.py 에 등록된 검토 항목을 전부 실행하고 결과를 보여줍니다.
  - 오른쪽 위 목록에서 항목을 고르면 도면에서 해당 위치를 강조합니다.
  - 오른쪽 아래 표(예: part list 품목)에서 행을 고르면 도면에서 그 행을 강조합니다.
  - 새 검토 항목은 review.py 에 @check 로 추가하면 이 화면에 자동으로 나타납니다.
  - 엑셀(.xlsx/.xlsm/.xlsb/.xls)을 열면 그 안에 '개체 삽입'으로 넣은 PDF 를 꺼내서 엽니다
    (여러 개면 고르는 창, 나중에 [다른 첨부 PDF] 로 바꿔 보기).
  - pip install tkinterdnd2 를 하면 PDF·엑셀 파일을 창에 끌어다 놓아 열 수 있습니다 (exe 에는 들어 있음).
"""

import os
import shutil
import subprocess
import sys
import tempfile
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, font as tkfont

import pymupdf

import apppaths
import excel_pdf
import partsdb
import review
from assembly import PartRef, check_pair_offline
from pdf_viewer import PdfViewer

try:                                   # 끌어다 놓기 (설치돼 있을 때만)
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _Base = TkinterDnD.Tk
except Exception:
    DND_FILES, _Base = None, tk.Tk

STATUS_STYLE = {"ok": ("✔ 통과", "#2b8a3e"), "warn": ("⚠ 확인 필요", "#e67700"), "fail": ("✖ 실패", "#c92a2a")}


class ReviewApp(_Base):
    def __init__(self, pdf_path=None, drawing_type=None):
        super().__init__()
        self.title("도면 검토")
        self.geometry("1500x920")
        self.doc = None
        self.pdf_path = None
        self.results = []
        self.excel_path = None          # 엑셀에서 꺼낸 PDF 를 보고 있으면 그 엑셀
        self.excel_items = []           # 그 엑셀의 PDF 개체들
        self._tmpdir = None             # 꺼낸 PDF 를 두는 임시 폴더 (끌 때 지움)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        try:                                   # 도면 종류: 인자 > 마지막으로 고른 것 > 하네스
            self.drawing_type = review.drawing_type_key(drawing_type or apppaths.load_settings().get("drawing_type"))
        except ValueError:
            self.drawing_type = review.DEFAULT_TYPE

        self._build_ui()
        if DND_FILES:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self._on_drop)
        if pdf_path:
            self.after(100, lambda: self.open_file(pdf_path))

    # =================================================================
    # 화면 구성
    # =================================================================
    def _build_ui(self):
        bar = ttk.Frame(self, padding=4)
        bar.pack(side=tk.TOP, fill=tk.X)
        ttk.Label(bar, text="도면 종류").pack(side=tk.LEFT, padx=(0, 4))
        self.type_var = tk.StringVar(value=review.DRAWING_TYPES[self.drawing_type])
        type_box = ttk.Combobox(bar, textvariable=self.type_var, values=list(review.DRAWING_TYPES.values()),
                                state="readonly", width=7)
        type_box.pack(side=tk.LEFT)
        type_box.bind("<<ComboboxSelected>>", self._on_type_change)
        ttk.Separator(bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)
        ttk.Button(bar, text="PDF·엑셀 열기", command=self.ask_open).pack(side=tk.LEFT)
        self.other_btn = ttk.Button(bar, text="다른 첨부 PDF", command=self.choose_excel_pdf, state="disabled")
        self.other_btn.pack(side=tk.LEFT, padx=(4, 0))
        ttk.Button(bar, text="다시 검토", command=self.run_review).pack(side=tk.LEFT, padx=4)
        ttk.Separator(bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)
        ttk.Button(bar, text="◀", width=3, command=lambda: self.viewer.goto_page(self.viewer.page_index - 1)).pack(side=tk.LEFT)
        self.page_var = tk.StringVar(value="- / -")
        ttk.Label(bar, textvariable=self.page_var, width=9, anchor="center").pack(side=tk.LEFT)
        ttk.Button(bar, text="▶", width=3, command=lambda: self.viewer.goto_page(self.viewer.page_index + 1)).pack(side=tk.LEFT)
        ttk.Separator(bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)
        ttk.Button(bar, text="－", width=3, command=lambda: self.viewer.set_zoom(self.viewer.zoom / 1.25)).pack(side=tk.LEFT)
        self.zoom_var = tk.StringVar(value="")
        ttk.Label(bar, textvariable=self.zoom_var, width=6, anchor="center").pack(side=tk.LEFT)
        ttk.Button(bar, text="＋", width=3, command=lambda: self.viewer.set_zoom(self.viewer.zoom * 1.25)).pack(side=tk.LEFT)
        ttk.Button(bar, text="화면 맞춤", command=lambda: self.viewer.fit_page()).pack(side=tk.LEFT, padx=4)
        self.ref_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(bar, text="기준 영역 표시", variable=self.ref_var,
                        command=self._toggle_refs).pack(side=tk.LEFT, padx=8)
        # 하네스 도면 전용 도구 (다른 도면 종류에서는 꺼 둠)
        self.harness_tools = [
            ttk.Button(bar, text="DB 엑셀 열기", command=self.open_db_excel),
            ttk.Button(bar, text="부품·전선 DB 조회", command=lambda: DbLookup(self)),
            ttk.Button(bar, text="좌표 수집기", command=self.launch_picker),
        ]
        for b in self.harness_tools:
            b.pack(side=tk.RIGHT, padx=2)
        self.file_var = tk.StringVar(value="PDF 또는 PDF가 든 엑셀을 열어주세요" + (" (창에 끌어다 놓아도 됩니다)" if DND_FILES else ""))
        info = ttk.Frame(self, padding=(6, 0, 6, 2))              # 둘째 줄: 지금 열린 파일 (엑셀이면 엑셀 › 시트 › PDF)
        info.pack(side=tk.TOP, fill=tk.X)
        ttk.Label(info, textvariable=self.file_var, foreground="#555").pack(side=tk.LEFT)

        self.status_var = tk.StringVar()
        ttk.Label(self, textvariable=self.status_var, relief=tk.SUNKEN, anchor="w",
                  padding=(6, 2)).pack(side=tk.BOTTOM, fill=tk.X)

        main = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        main.pack(fill=tk.BOTH, expand=True)

        # 왼쪽: 도면
        self.viewer = PdfViewer(main, on_page_change=self._on_page_change, on_mouse=self._on_mouse)
        main.add(self.viewer, weight=3)

        # 오른쪽: 결과
        right = ttk.PanedWindow(main, orient=tk.VERTICAL)
        main.add(right, weight=2)

        top = ttk.Frame(right, padding=4)
        ttk.Label(top, text="검토 항목", font=("", 10, "bold")).pack(anchor="w")
        self.check_tree = ttk.Treeview(top, columns=("status", "summary"), show="tree headings", height=8)
        self.check_tree.heading("#0", text="항목")
        self.check_tree.heading("status", text="결과")
        self.check_tree.heading("summary", text="요약")
        self.check_tree.column("#0", width=150)
        self.check_tree.column("status", width=90, anchor="center")
        self.check_tree.column("summary", width=360)
        for key, (_, color) in STATUS_STYLE.items():
            self.check_tree.tag_configure(key, foreground=color)
        self.check_tree.pack(fill=tk.BOTH, expand=True)
        self.check_tree.bind("<<TreeviewSelect>>", self._on_check_select)
        right.add(top, weight=1)

        bottom = ttk.Frame(right, padding=4)
        self.detail_title = tk.StringVar(value="상세")
        ttk.Label(bottom, textvariable=self.detail_title, font=("", 10, "bold")).pack(anchor="w")
        detail_panes = ttk.PanedWindow(bottom, orient=tk.VERTICAL)
        detail_panes.pack(fill=tk.BOTH, expand=True)
        tframe = ttk.Frame(detail_panes)
        detail_panes.add(tframe, weight=3)
        self.table = ttk.Treeview(tframe, show="headings")
        tv = ttk.Scrollbar(tframe, orient=tk.VERTICAL, command=self.table.yview)
        th = ttk.Scrollbar(tframe, orient=tk.HORIZONTAL, command=self.table.xview)
        self.table.configure(yscrollcommand=tv.set, xscrollcommand=th.set)
        self.table.grid(row=0, column=0, sticky="nsew")
        tv.grid(row=0, column=1, sticky="ns")
        th.grid(row=1, column=0, sticky="ew")
        tframe.rowconfigure(0, weight=1)
        tframe.columnconfigure(0, weight=1)
        self.table.bind("<<TreeviewSelect>>", self._on_row_select)

        # 표와 판정 근거의 높이도 경계선을 끌어 조절할 수 있다.
        dframe = ttk.Frame(detail_panes, padding=(0, 4, 0, 0))
        detail_panes.add(dframe, weight=2)
        self.details = tk.Text(dframe, height=8, wrap="none", font=("Consolas", 9), relief=tk.FLAT,
                               background="#f8f9fa")
        dv = ttk.Scrollbar(dframe, orient=tk.VERTICAL, command=self.details.yview)
        dh = ttk.Scrollbar(dframe, orient=tk.HORIZONTAL, command=self.details.xview)
        self.details.configure(yscrollcommand=dv.set, xscrollcommand=dh.set, state="disabled")
        self.details.grid(row=0, column=0, sticky="nsew")
        dv.grid(row=0, column=1, sticky="ns")
        dh.grid(row=1, column=0, sticky="ew")
        dframe.rowconfigure(0, weight=1)
        dframe.columnconfigure(0, weight=1)
        self._bind_detail_pan(self.table)
        self._bind_detail_pan(self.details)
        right.add(bottom, weight=2)

        self._apply_type_ui()
        self.bind("<Control-o>", lambda e: self.ask_open())
        self.bind("<F5>", lambda e: self.run_review())
        self.bind("<Prior>", lambda e: self.viewer.goto_page(self.viewer.page_index - 1))
        self.bind("<Next>", lambda e: self.viewer.goto_page(self.viewer.page_index + 1))

    # =================================================================
    # PDF 열기 / 검토 실행
    # =================================================================
    def ask_open(self):
        path = filedialog.askopenfilename(
            title="검토할 도면 (PDF 또는 PDF가 든 엑셀)",
            filetypes=[("도면 PDF·엑셀", "*.pdf *.xlsx *.xlsm *.xlsb *.xls"), ("PDF 파일", "*.pdf"),
                       ("엑셀 파일", "*.xlsx *.xlsm *.xlsb *.xls"), ("모든 파일", "*.*")])
        if path:
            self.open_file(path)

    def _on_drop(self, event):
        files = self.tk.splitlist(event.data)
        ok = [f for f in files if f.lower().endswith(".pdf") or excel_pdf.is_excel(f)]
        if ok:
            self.open_file(ok[0])
        elif files:
            messagebox.showinfo("열기", "PDF 또는 엑셀(.xlsx/.xlsm/.xlsb/.xls) 파일을 놓아 주세요.")

    def open_file(self, path):
        """PDF 는 바로, 엑셀은 안에 든 PDF 개체를 꺼내서 연다."""
        if excel_pdf.is_excel(path):
            self.open_excel(path)
        else:
            self.open_pdf(path)

    def open_excel(self, path):
        self.status_var.set("엑셀에서 PDF 개체를 찾는 중...")
        self.config(cursor="watch")
        self.update_idletasks()
        try:
            items = excel_pdf.extract_pdfs(path)
        except Exception as e:                       # noqa: BLE001
            messagebox.showerror("엑셀 열기 실패", f"엑셀 파일을 읽지 못했습니다.\n{os.path.basename(path)}\n{e}")
            self.status_var.set("")
            return
        finally:
            self.config(cursor="")
        if not items:
            messagebox.showinfo("엑셀 열기", f"{os.path.basename(path)} 안에 PDF 개체가 없습니다.\n"
                                "(엑셀의 [삽입 → 개체]로 넣은 PDF 만 찾습니다. 그림으로 붙인 도면은 찾지 못합니다.)")
            self.status_var.set("")
            return
        self.excel_path, self.excel_items = path, items
        self.other_btn.configure(state="normal" if len(items) > 1 else "disabled")
        if len(items) == 1:
            self._open_excel_item(0)
        else:
            self.choose_excel_pdf()

    def choose_excel_pdf(self):
        if not self.excel_items:
            return
        idx = PdfChooser.ask(self, os.path.basename(self.excel_path), [it.label for it in self.excel_items])
        if idx is not None:
            self._open_excel_item(idx)

    def _open_excel_item(self, idx):
        item = self.excel_items[idx]
        if not self._tmpdir:
            self._tmpdir = tempfile.mkdtemp(prefix="HarnessCheck_")
        path = excel_pdf.save_pdf(item, self._tmpdir)
        where = f" › {item.sheet}" if item.sheet else ""
        self.open_pdf(path, display=f"{os.path.basename(self.excel_path)}{where} › {item.name}", from_excel=True)

    def open_pdf(self, path, display=None, from_excel=False):
        try:
            doc = pymupdf.open(path)
            if doc.page_count == 0:
                raise ValueError("페이지가 없는 PDF입니다.")
        except Exception as e:
            messagebox.showerror("열기 실패", f"PDF를 열 수 없습니다.\n{e}")
            return
        if self.doc:
            self.doc.close()
        if not from_excel:
            self.excel_path, self.excel_items = None, []
            self.other_btn.configure(state="disabled")
        self.doc, self.pdf_path = doc, path
        self.display_name = display or os.path.basename(path)
        self.file_var.set(self.display_name)
        self._set_title()
        self.viewer.set_document(doc)
        self.after(80, self.run_review)

    def _on_close(self):
        if self.doc:
            self.doc.close()
            self.doc = None
        if self._tmpdir:
            shutil.rmtree(self._tmpdir, ignore_errors=True)
        self.destroy()

    def run_review(self):
        if not self.doc:
            return
        self.status_var.set("검토 중...")
        self.config(cursor="watch")
        self.update_idletasks()
        try:
            self.results = review.run_review(self.doc, self.pdf_path, self.drawing_type)
        finally:
            self.config(cursor="")

        self.check_tree.delete(*self.check_tree.get_children())
        for i, r in enumerate(self.results):
            text, _ = STATUS_STYLE[r.status]
            self.check_tree.insert("", tk.END, iid=str(i), text=r.name, values=(text, r.summary), tags=(r.status,))

        all_overlays = [o for r in self.results for o in r.overlays]
        self.viewer.set_overlays(all_overlays, review.reference_overlays(self.doc, self.drawing_type))
        counts = {k: sum(r.status == k for r in self.results) for k in STATUS_STYLE}
        self.status_var.set(f"[{review.DRAWING_TYPES[self.drawing_type]} 도면] 검토 완료: 통과 {counts['ok']} / 확인 필요 {counts['warn']} / 실패 {counts['fail']}")
        if self.results:
            self.check_tree.selection_set("0")

    # =================================================================
    # 선택 처리
    # =================================================================
    def _current_result(self):
        sel = self.check_tree.selection()
        return self.results[int(sel[0])] if sel else None

    def _on_check_select(self, _e=None):
        r = self._current_result()
        if not r:
            return
        self.detail_title.set(f"상세 — {r.name}")
        self._fill_table(r.table)
        self._write_details([r.summary, "", *r.details])
        self.viewer.set_highlights(r.overlays[:1])

    def _write_details(self, lines):
        self.details.configure(state="normal")
        self.details.delete("1.0", tk.END)
        self.details.insert(tk.END, "\n".join(str(line) for line in lines))
        self.details.configure(state="disabled")
        self.details.xview_moveto(0)
        self.details.yview_moveto(0)

    @staticmethod
    def _bind_detail_pan(widget):
        """가운데 마우스 버튼을 누른 채 끌면 상세 표/텍스트를 좌우·상하 이동."""
        start = {}

        def press(event):
            start.update(x=event.x, y=event.y, xview=widget.xview(), yview=widget.yview())
            return "break"

        def move(event):
            if not start:
                return "break"
            for axis, current, extent, view in (
                ("x", event.x, widget.winfo_width(), widget.xview_moveto),
                ("y", event.y, widget.winfo_height(), widget.yview_moveto),
            ):
                lo, hi = start[axis + "view"]
                visible = hi - lo
                if 0 < visible < 1:
                    total = max(1, extent) / visible
                    view(max(0, min(1 - visible, lo - (current - start[axis]) / total)))
            return "break"

        def release(_event):
            start.clear()
            return "break"

        widget.bind("<ButtonPress-2>", press)
        widget.bind("<B2-Motion>", move)
        widget.bind("<ButtonRelease-2>", release)

    def _fill_table(self, data):
        t = self.table
        t.delete(*t.get_children())
        if not data:
            t["columns"] = ("info",)
            t.heading("info", text="")
            t.column("info", width=300, minwidth=60, stretch=False)
            t.xview_moveto(0)
            t.yview_moveto(0)
            return
        cols = ["#"] + [c or f"열{i + 1}" for i, c in enumerate(data.columns)]
        ids = [f"c{i}" for i in range(len(cols))]
        t["columns"] = ids
        font = tkfont.Font(root=t, font=ttk.Style(t).lookup("Treeview", "font") or "TkDefaultFont")
        # stretch=True이면 좁은 창에서 열들이 강제로 축소되어 가로 스크롤이
        # 동작하지 않는 것처럼 보인다. 실제 내용 폭을 기준으로 열을 유지한다.
        for index, (cid, name) in enumerate(zip(ids, cols)):
            t.heading(cid, text=name)
            if index == 0:
                width = max(44, font.measure(str(len(data.rows))) + 20)
            else:
                width = max(76, font.measure(name) + 24)
                cap = 720 if name in ("사유", "사양/근거") else 440
                for row in data.rows:
                    if index - 1 < len(row):
                        width = max(width, min(cap, font.measure(str(row[index - 1])[:180]) + 24))
                        if width >= cap:
                            break
            t.column(cid, width=width, minwidth=40,
                     anchor="center" if index == 0 else "w", stretch=False)
        for i, row in enumerate(data.rows):
            t.insert("", tk.END, iid=str(i), values=[i + 1] + list(row))
        t.xview_moveto(0)
        t.yview_moveto(0)

    def _on_row_select(self, _e=None):
        r = self._current_result()
        sel = self.table.selection()
        if not r or not r.table:
            return
        if not sel:
            # 선택을 해제하거나 상세 표를 바꾸면 이전 묶음의 Part List 강조를 제거한다.
            self.viewer.set_highlights([], scroll=False)
            if r.table.row_details:
                self._write_details([r.summary, "", *r.details])
            return
        idx = sorted(int(s) for s in sel)
        ovs = [r.table.row_overlays[i] for i in idx if i < len(r.table.row_overlays)]
        # 기존 도면 묶음으로 스크롤하는 동작을 유지하면서 해당 Part List 행들을
        # 같은 선택 강조 레이어(주황색)에 함께 그린다. 중복 No. 행은 한 번만 그린다.
        seen = set()
        for i in idx:
            if i >= len(r.table.row_extra_overlays):
                continue
            for overlay in r.table.row_extra_overlays[i]:
                key = (overlay.page, tuple(overlay.rect))
                if key not in seen:
                    ovs.append(overlay)
                    seen.add(key)
        self.viewer.set_highlights(ovs)
        if r.table.row_details:
            lines = [r.summary, ""]
            for i in idx:
                if i < len(r.table.row_details):
                    lines.extend([*r.table.row_details[i], ""])
            self._write_details(lines)

    # =================================================================
    # 도면 종류 (하네스 / 특주 / 공수)
    # =================================================================
    def _on_type_change(self, _e=None):
        key = review.drawing_type_key(self.type_var.get())
        if key == self.drawing_type:
            return
        self.drawing_type = key
        apppaths.save_settings(drawing_type=key)
        self._apply_type_ui()
        if self.doc:
            self.run_review()
        else:
            self.status_var.set(self._type_note())

    def _type_note(self):
        label = review.DRAWING_TYPES[self.drawing_type]
        if self.drawing_type == "harness":
            return f"{label} 도면: part list·번호 네모·조립/체결(부품·전선 DB) 검토"
        return f"{label} 도면: 아직 검토 항목이 없습니다 (하네스 전용 검토·도구는 꺼 둠)"

    def _apply_type_ui(self):
        state = "normal" if self.drawing_type == "harness" else "disabled"
        for b in self.harness_tools:
            b.configure(state=state)
        self._set_title()

    def _set_title(self):
        label = review.DRAWING_TYPES[self.drawing_type]
        name = f" - {getattr(self, 'display_name', '') or os.path.basename(self.pdf_path)}" if self.pdf_path else ""
        self.title(f"도면 검토 [{label}]{name}")

    # =================================================================
    # 도구
    # =================================================================
    def launch_picker(self):
        """좌표 수집기를 새 창(별도 프로세스)으로 연다. 저장 후 F5 를 누르면 새 좌표로 다시 검토."""
        if apppaths.FROZEN:
            args = [sys.executable]
        else:
            args = [sys.executable, os.path.join(apppaths.APP_DIR, "harness_check.py")]
        args.append("--picker")
        if self.pdf_path:
            args.append(self.pdf_path)
        try:
            subprocess.Popen(args, cwd=apppaths.APP_DIR)
        except OSError as e:
            messagebox.showerror("좌표 수집기", f"좌표 수집기를 열지 못했습니다.\n{e}")
            return
        self.status_var.set("좌표 수집기에서 저장한 뒤 F5(다시 검토)를 누르면 새 좌표로 검토합니다.")

    def open_db_excel(self):
        path = partsdb.db().path
        if not os.path.exists(path):
            messagebox.showerror("DB 엑셀", f"부품 DB 파일이 없습니다.\n{path}")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)                      # noqa: S606 (윈도우: 엑셀로 열기)
            else:
                subprocess.Popen(["xdg-open" if sys.platform.startswith("linux") else "open", path])
        except OSError as e:
            messagebox.showerror("DB 엑셀", f"엑셀을 열지 못했습니다.\n{path}\n{e}")
            return
        self.status_var.set(f"DB 엑셀: {path}  (고친 뒤 저장하고 F5 를 누르면 반영)")

    # =================================================================
    def _toggle_refs(self):
        self.viewer.show_references = self.ref_var.get()
        self.viewer.draw_overlays()

    def _on_page_change(self, idx, count, zoom):
        self.page_var.set(f"{idx + 1} / {count}")
        self.zoom_var.set(f"{zoom * 100:.0f}%")

    def _on_mouse(self, x, y):
        self.status_var.set(f"x = {x:.1f} pt   y = {y:.1f} pt")


class PdfChooser(tk.Toplevel):
    """엑셀 안 PDF 개체가 여럿일 때 하나 고르는 창."""

    def __init__(self, master, title, labels):
        super().__init__(master)
        self.title("첨부 PDF 고르기")
        self.transient(master)
        self.result = None
        frm = ttk.Frame(self, padding=8)
        frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frm, text=f"{title} 안에 PDF 가 {len(labels)}개 있습니다. 검토할 PDF 를 고르세요.").pack(anchor="w")
        self.lb = tk.Listbox(frm, height=min(12, len(labels)), width=70, activestyle="dotbox")
        for t in labels:
            self.lb.insert(tk.END, t)
        self.lb.pack(fill=tk.BOTH, expand=True, pady=6)
        self.lb.selection_set(0)
        self.lb.bind("<Double-Button-1>", lambda _e: self._ok())
        self.lb.bind("<Return>", lambda _e: self._ok())
        btns = ttk.Frame(frm)
        btns.pack(anchor="e")
        ttk.Button(btns, text="열기", command=self._ok).pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text="취소", command=self.destroy).pack(side=tk.LEFT)
        self.bind("<Escape>", lambda _e: self.destroy())
        self.lb.focus_set()

    def _ok(self):
        sel = self.lb.curselection()
        self.result = sel[0] if sel else None
        self.destroy()

    @classmethod
    def ask(cls, master, title, labels):
        dlg = cls(master, title, labels)
        dlg.grab_set()
        master.wait_window(dlg)
        return dlg.result


class DbLookup(tk.Toplevel):
    """내장 부품·전선 DB 조회 창: 품번(또는 전선 표기) 하나는 정보, 두 개는 체결 판정."""

    def __init__(self, master):
        super().__init__(master)
        self.title("부품·전선 DB 조회")
        self.geometry("760x420")
        frm = ttk.Frame(self, padding=8)
        frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frm, text="부품 A (품번 또는 'ILSAN UL1007 22AWG' 같은 전선 표기)").grid(row=0, column=0, sticky="w")
        ttk.Label(frm, text="부품 B (비우면 A 정보만)").grid(row=0, column=1, sticky="w")
        self.a, self.b = tk.StringVar(), tk.StringVar()
        ea = ttk.Entry(frm, textvariable=self.a, width=44)
        eb = ttk.Entry(frm, textvariable=self.b, width=44)
        ea.grid(row=1, column=0, sticky="ew", padx=(0, 6))
        eb.grid(row=1, column=1, sticky="ew")
        ttk.Button(frm, text="조회", command=self.lookup).grid(row=1, column=2, padx=6)
        self.out = tk.Text(frm, wrap="word", font=("Consolas", 10), background="#f8f9fa", relief=tk.FLAT)
        self.out.grid(row=2, column=0, columnspan=3, sticky="nsew", pady=(8, 0))
        scroll = ttk.Scrollbar(frm, orient=tk.VERTICAL, command=self.out.yview)
        scroll.grid(row=2, column=3, sticky="ns", pady=(8, 0))
        self.out.configure(yscrollcommand=scroll.set)
        frm.columnconfigure(0, weight=1)
        frm.columnconfigure(1, weight=1)
        frm.rowconfigure(2, weight=1)
        for e in (ea, eb):
            e.bind("<Return>", lambda _e: self.lookup())
        ea.focus_set()
        d = partsdb.db()
        d.load()
        n_w = sum(len(v) for v in d.wires.values())
        self._write(d.error or f"활성 DB: {d.dataset_summary}\n전선 본 DB {n_w}개\n{d.path}\nEtch DB에서는 구 전선 DB는 참고 조회 전용입니다.")

    def _write(self, text):
        self.out.configure(state="normal")
        self.out.delete("1.0", tk.END)
        self.out.insert(tk.END, text)
        self.out.configure(state="disabled")

    @staticmethod
    def _ref(no, spec):
        d = partsdb.db()
        ref = PartRef(no, spec, None)
        ref.db = d.find(spec)
        if not ref.db:
            state, reason = d.lookup_issue(spec)
            ref.error = state + ": " + reason
            if state == "미등록 / 확인 필요":
                ref.wire = d.find_wire(spec)
        return ref

    @staticmethod
    def _describe(ref):
        if ref.db:
            d = partsdb.db()
            if d.etch is not None:
                return "\n".join(d.etch.part_details(ref.db))
            return f"{ref.db.label} — {ref.db.summary}"
        if ref.wire:
            return f"[전선] {ref.wire.label} — {ref.wire.summary}"
        return ref.error or "내장 DB에 없음"

    def lookup(self):
        a, b = self.a.get().strip(), self.b.get().strip()
        if not a:
            return
        ra = self._ref("A", a)
        d = partsdb.db()
        lines = [f"활성 DB: {d.dataset_summary}", f"DB 파일: {d.path}", "",
                 f"A: {a}\n   → {self._describe(ra)}"]
        if b:
            rb = self._ref("B", b)
            lines.append(f"B: {b}\n   → {self._describe(rb)}")
            r = check_pair_offline(ra, rb)
            if r:
                label = {"ok": "기구호환 OK", "ng": "체결 불가", "unknown": "확인 필요"}[r[0]]
                lines.append(f"\n판정: {label}")
                lines += [f"  - {w}" for w in r[1]]
            else:
                lines.append("\n판정: 내장 DB로 판정할 근거가 없음 (두 부품 중 하나가 DB에 없거나 이 조합 규칙이 없음)")
        self._write("\n".join(lines))


if __name__ == "__main__":
    ReviewApp(sys.argv[1] if len(sys.argv) > 1 else None).mainloop()
