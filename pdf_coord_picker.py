"""
도면 PDF 좌표 수집기
--------------------
PDF 도면을 열고 마우스로 점/영역을 찍으면, 그 좌표가 이름과 함께
coordinates.py 파일(파이썬 코드)에 저장됩니다.
검토 프로그램에서는 `from coordinates import COORDINATES` 로 바로 불러와 쓰면 됩니다.

조작법
  - 왼쪽 클릭           : 점 좌표 추가
  - 왼쪽 드래그          : 사각 영역 좌표 추가
  - 마우스 휠            : 위/아래 스크롤 (Shift+휠: 좌우)
  - Ctrl+휠, +/- 버튼    : 확대/축소
  - PageUp / PageDown    : 이전/다음 페이지
  - 목록 더블클릭        : 해당 좌표가 있는 페이지로 이동 + 강조
  - Delete               : 목록에서 선택한 좌표 삭제

좌표계
  - "rect" / "point" : PDF 포인트 단위(1pt = 1/72 inch), 페이지 왼쪽 위가 원점(0,0),
                       오른쪽(+x), 아래(+y). PyMuPDF(pymupdf.Rect)와 동일한 좌표계.
  - "norm"           : 페이지 크기 대비 비율(0~1). 도면 크기가 조금 달라도 같은 위치를 찾을 때 유용.

필요 패키지: pip install pymupdf  (tkinter는 파이썬 기본 포함)
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

import pymupdf

# 좌표가 저장될 파이썬 파일 (소스 폴더, exe 로 실행하면 exe 옆) — 읽기/쓰기는 coordio.py
from coordio import COORD_FILE, load_coordinates, save_coordinates

DRAG_THRESHOLD = 5  # 이 픽셀 이상 움직이면 '영역', 아니면 '점'
POINT_COLOR = "#e03131"
RECT_COLOR = "#1971c2"
HILITE_COLOR = "#f08c00"


# ----------------------------------------------------------------------
# 저장 / 불러오기
# ----------------------------------------------------------------------
# ----------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------
class PdfCoordPicker(tk.Tk):
    def __init__(self, pdf_path=None):
        super().__init__()
        self.title("도면 PDF 좌표 수집기")
        self.geometry("1400x900")

        self.doc = None
        self.pdf_path = None
        self.page_index = 0
        self.zoom = 1.5
        self.tk_img = None
        self.drag_start = None
        self.drag_rect_id = None
        self.highlight_name = None
        self.coords = load_coordinates()

        self._build_ui()
        self._refresh_list()
        if pdf_path:
            self.open_pdf(pdf_path)

    # ---------------- UI 구성 ----------------
    def _build_ui(self):
        top = ttk.Frame(self, padding=4)
        top.pack(side=tk.TOP, fill=tk.X)

        ttk.Button(top, text="PDF 열기", command=self.ask_open_pdf).pack(side=tk.LEFT)
        ttk.Separator(top, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)
        ttk.Button(top, text="◀ 이전", command=lambda: self.goto_page(self.page_index - 1)).pack(side=tk.LEFT)
        self.page_var = tk.StringVar(value="- / -")
        ttk.Label(top, textvariable=self.page_var, width=10, anchor="center").pack(side=tk.LEFT)
        ttk.Button(top, text="다음 ▶", command=lambda: self.goto_page(self.page_index + 1)).pack(side=tk.LEFT)
        ttk.Separator(top, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)
        ttk.Button(top, text="－", width=3, command=lambda: self.set_zoom(self.zoom / 1.25)).pack(side=tk.LEFT)
        self.zoom_var = tk.StringVar()
        ttk.Label(top, textvariable=self.zoom_var, width=7, anchor="center").pack(side=tk.LEFT)
        ttk.Button(top, text="＋", width=3, command=lambda: self.set_zoom(self.zoom * 1.25)).pack(side=tk.LEFT)
        ttk.Button(top, text="화면 맞춤", command=self.fit_page).pack(side=tk.LEFT, padx=4)

        self.file_var = tk.StringVar(value="PDF를 열어주세요")
        ttk.Label(top, textvariable=self.file_var, foreground="#555").pack(side=tk.LEFT, padx=10)

        main = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        main.pack(fill=tk.BOTH, expand=True)

        # 왼쪽: PDF 캔버스
        cframe = ttk.Frame(main)
        self.canvas = tk.Canvas(cframe, bg="#808080", cursor="crosshair", highlightthickness=0)
        vbar = ttk.Scrollbar(cframe, orient=tk.VERTICAL, command=self.canvas.yview)
        hbar = ttk.Scrollbar(cframe, orient=tk.HORIZONTAL, command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        vbar.grid(row=0, column=1, sticky="ns")
        hbar.grid(row=1, column=0, sticky="ew")
        cframe.rowconfigure(0, weight=1)
        cframe.columnconfigure(0, weight=1)
        main.add(cframe, weight=4)

        # 오른쪽: 저장된 좌표 목록
        side = ttk.Frame(main, padding=4)
        ttk.Label(side, text="저장된 좌표  (→ coordinates.py)").pack(anchor="w")
        cols = ("page", "type", "coords")
        self.tree = ttk.Treeview(side, columns=cols, show="tree headings", height=25)
        self.tree.heading("#0", text="이름")
        self.tree.heading("page", text="쪽")
        self.tree.heading("type", text="종류")
        self.tree.heading("coords", text="좌표 (pt)")
        self.tree.column("#0", width=140)
        self.tree.column("page", width=35, anchor="center")
        self.tree.column("type", width=45, anchor="center")
        self.tree.column("coords", width=230)
        self.tree.pack(fill=tk.BOTH, expand=True)
        self.tree.bind("<Double-1>", self.on_tree_double)
        self.tree.bind("<Delete>", lambda e: self.delete_selected())

        btns = ttk.Frame(side)
        btns.pack(fill=tk.X, pady=4)
        ttk.Button(btns, text="이름 변경", command=self.rename_selected).pack(side=tk.LEFT)
        ttk.Button(btns, text="삭제", command=self.delete_selected).pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text="파이썬 코드 복사", command=self.copy_selected_code).pack(side=tk.LEFT)

        self.info_var = tk.StringVar(value="")
        ttk.Label(side, textvariable=self.info_var, foreground="#555", wraplength=420,
                  justify="left").pack(anchor="w", pady=(4, 0))
        main.add(side, weight=1)

        self.status_var = tk.StringVar(value="")
        ttk.Label(self, textvariable=self.status_var, relief=tk.SUNKEN, anchor="w",
                  padding=(6, 2)).pack(side=tk.BOTTOM, fill=tk.X)

        # 이벤트
        self.canvas.bind("<ButtonPress-1>", self.on_press)
        self.canvas.bind("<B1-Motion>", self.on_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_release)
        self.canvas.bind("<Motion>", self.on_motion)
        self.canvas.bind("<MouseWheel>", self.on_wheel)                     # Windows / macOS
        self.canvas.bind("<Shift-MouseWheel>", self.on_shift_wheel)
        self.canvas.bind("<Control-MouseWheel>", self.on_ctrl_wheel)
        self.canvas.bind("<Button-4>", lambda e: self.canvas.yview_scroll(-3, "units"))  # Linux
        self.canvas.bind("<Button-5>", lambda e: self.canvas.yview_scroll(3, "units"))
        self.canvas.bind("<Control-Button-4>", lambda e: self.set_zoom(self.zoom * 1.1))
        self.canvas.bind("<Control-Button-5>", lambda e: self.set_zoom(self.zoom / 1.1))
        self.bind("<Prior>", lambda e: self.goto_page(self.page_index - 1))
        self.bind("<Next>", lambda e: self.goto_page(self.page_index + 1))
        self.bind("<Control-o>", lambda e: self.ask_open_pdf())

        self._update_zoom_label()

    # ---------------- PDF ----------------
    def ask_open_pdf(self):
        path = filedialog.askopenfilename(title="도면 PDF 선택",
                                          filetypes=[("PDF 파일", "*.pdf"), ("모든 파일", "*.*")])
        if path:
            self.open_pdf(path)

    def open_pdf(self, path):
        try:
            doc = pymupdf.open(path)
        except Exception as e:
            messagebox.showerror("열기 실패", f"PDF를 열 수 없습니다.\n{e}")
            return
        if doc.page_count == 0:
            messagebox.showerror("열기 실패", "페이지가 없는 PDF입니다.")
            return
        if self.doc:
            self.doc.close()
        self.doc = doc
        self.pdf_path = path
        self.page_index = 0
        self.file_var.set(os.path.basename(path))
        self.after(50, self.fit_page)

    def goto_page(self, idx):
        if not self.doc:
            return
        idx = max(0, min(idx, self.doc.page_count - 1))
        if idx != self.page_index:
            self.page_index = idx
            self.render()

    @property
    def page(self):
        return self.doc[self.page_index]

    def set_zoom(self, z):
        self.zoom = max(0.1, min(z, 12.0))
        self._update_zoom_label()
        self.render()

    def fit_page(self):
        if not self.doc:
            return
        self.update_idletasks()
        cw = max(self.canvas.winfo_width(), 100)
        ch = max(self.canvas.winfo_height(), 100)
        r = self.page.rect
        self.zoom = min(cw / r.width, ch / r.height) * 0.98
        self._update_zoom_label()
        self.render()

    def _update_zoom_label(self):
        self.zoom_var.set(f"{self.zoom * 100:.0f}%")

    def render(self):
        if not self.doc:
            return
        pix = self.page.get_pixmap(matrix=pymupdf.Matrix(self.zoom, self.zoom), alpha=False)
        # PPM 데이터로 Tk 이미지 생성 (Pillow 불필요)
        self.tk_img = tk.PhotoImage(data=pix.tobytes("ppm"))
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, image=self.tk_img, anchor="nw", tags="page")
        self.canvas.configure(scrollregion=(0, 0, pix.width, pix.height))
        self.page_var.set(f"{self.page_index + 1} / {self.doc.page_count}")
        r = self.page.rect
        self.info_var.set(
            f"현재 페이지 크기: {r.width:.1f} × {r.height:.1f} pt "
            f"({r.width / 72 * 25.4:.0f} × {r.height / 72 * 25.4:.0f} mm), 회전 {self.page.rotation}°"
        )
        self.draw_markers()

    # ---------------- 좌표 변환 ----------------
    def canvas_to_pdf(self, ex, ey):
        """마우스 이벤트 위치 → PDF 좌표(pt)."""
        cx, cy = self.canvas.canvasx(ex), self.canvas.canvasy(ey)
        r = self.page.rect
        x = min(max(cx / self.zoom, 0), r.width)
        y = min(max(cy / self.zoom, 0), r.height)
        return x, y

    def pdf_to_canvas(self, x, y):
        return x * self.zoom, y * self.zoom

    # 회전된 페이지 대응: 화면(회전 적용) 좌표 <-> PDF 원본(회전 전) 좌표
    #   저장은 항상 '원본' 좌표로 한다 -> page.get_text(clip=...) 등에 그대로 사용 가능
    def view_to_page(self, x, y):
        p = pymupdf.Point(x, y) * self.page.derotation_matrix
        return p.x, p.y

    def page_to_view(self, x, y):
        p = pymupdf.Point(x, y) * self.page.rotation_matrix
        return p.x, p.y

    def unrotated_size(self):
        r = self.page.rect * self.page.derotation_matrix
        return abs(r.width), abs(r.height)

    # ---------------- 마우스 ----------------
    def on_motion(self, e):
        if not self.doc:
            return
        x, y = self.canvas_to_pdf(e.x, e.y)
        r = self.page.rect
        self.status_var.set(
            f"x = {x:8.2f} pt   y = {y:8.2f} pt      (비율 {x / r.width:.4f}, {y / r.height:.4f})"
            "      | 클릭: 점 추가   드래그: 영역 추가"
        )

    def on_press(self, e):
        if not self.doc:
            return
        self.drag_start = (self.canvas.canvasx(e.x), self.canvas.canvasy(e.y), e.x, e.y)
        self.drag_rect_id = None

    def on_drag(self, e):
        if not self.drag_start:
            return
        sx, sy, _, _ = self.drag_start
        cx, cy = self.canvas.canvasx(e.x), self.canvas.canvasy(e.y)
        if self.drag_rect_id is None:
            self.drag_rect_id = self.canvas.create_rectangle(sx, sy, cx, cy, outline=HILITE_COLOR,
                                                             width=2, dash=(4, 2))
        else:
            self.canvas.coords(self.drag_rect_id, sx, sy, cx, cy)
        self.on_motion(e)

    def on_release(self, e):
        if not self.drag_start:
            return
        _, _, ex0, ey0 = self.drag_start
        self.drag_start = None
        moved = abs(e.x - ex0) > DRAG_THRESHOLD or abs(e.y - ey0) > DRAG_THRESHOLD

        if moved:
            x0, y0 = self.view_to_page(*self.canvas_to_pdf(ex0, ey0))
            x1, y1 = self.view_to_page(*self.canvas_to_pdf(e.x, e.y))
            rect = (round(min(x0, x1), 2), round(min(y0, y1), 2),
                    round(max(x0, x1), 2), round(max(y0, y1), 2))
            self.add_entry("rect", rect)
        else:
            x, y = self.view_to_page(*self.canvas_to_pdf(e.x, e.y))
            self.add_entry("point", (round(x, 2), round(y, 2)))

        if self.drag_rect_id is not None:
            self.canvas.delete(self.drag_rect_id)
            self.drag_rect_id = None

    def on_wheel(self, e):
        self.canvas.yview_scroll(int(-e.delta / 40) or (-1 if e.delta > 0 else 1), "units")

    def on_shift_wheel(self, e):
        self.canvas.xview_scroll(int(-e.delta / 40) or (-1 if e.delta > 0 else 1), "units")

    def on_ctrl_wheel(self, e):
        self.set_zoom(self.zoom * (1.1 if e.delta > 0 else 1 / 1.1))

    # ---------------- 좌표 저장 ----------------
    def add_entry(self, kind, value):
        label = "영역" if kind == "rect" else "점"
        default = f"{label}_{len(self.coords) + 1}"
        name = simpledialog.askstring(
            "좌표 이름",
            f"{label} 좌표: {value}\n\n이 좌표의 이름을 입력하세요 (예: 표제란, 도면번호, 축척):",
            initialvalue=default, parent=self,
        )
        if not name:
            self.draw_markers()
            return
        name = name.strip()
        if name in self.coords and not messagebox.askyesno(
                "덮어쓰기", f"'{name}' 이(가) 이미 있습니다. 덮어쓸까요?"):
            self.draw_markers()
            return
        memo = simpledialog.askstring("메모 (선택)", "검토 내용 등 메모 (없으면 비워두세요):",
                                      parent=self) or ""

        w, h = self.unrotated_size()
        entry = {"type": kind, "page": self.page_index + 1}
        if kind == "rect":
            entry["rect"] = value
            entry["norm"] = (round(value[0] / w, 5), round(value[1] / h, 5),
                             round(value[2] / w, 5), round(value[3] / h, 5))
        else:
            entry["point"] = value
            entry["norm"] = (round(value[0] / w, 5), round(value[1] / h, 5))
        entry["page_size"] = (round(w, 2), round(h, 2))
        if self.page.rotation:
            entry["page_rotation"] = self.page.rotation
        entry["source"] = os.path.basename(self.pdf_path)
        if memo:
            entry["memo"] = memo

        self.coords[name] = entry
        self._persist()
        self.highlight_name = name
        self._refresh_list(select=name)
        self.draw_markers()

    def _persist(self):
        try:
            save_coordinates(self.coords)
            self.status_var.set(f"저장됨 → {COORD_FILE}")
        except Exception as e:
            messagebox.showerror("저장 실패", str(e))

    def _selected_name(self):
        sel = self.tree.selection()
        return sel[0] if sel else None

    def delete_selected(self):
        name = self._selected_name()
        if name and messagebox.askyesno("삭제", f"'{name}' 좌표를 삭제할까요?"):
            del self.coords[name]
            self._persist()
            self._refresh_list()
            self.draw_markers()

    def rename_selected(self):
        old = self._selected_name()
        if not old:
            return
        new = simpledialog.askstring("이름 변경", "새 이름:", initialvalue=old, parent=self)
        if not new or new.strip() == old:
            return
        new = new.strip()
        if new in self.coords:
            messagebox.showwarning("이름 변경", f"'{new}' 은(는) 이미 있는 이름입니다.")
            return
        # 순서 유지하며 키 변경
        self.coords = {(new if k == old else k): v for k, v in self.coords.items()}
        self._persist()
        self._refresh_list(select=new)
        self.draw_markers()

    def copy_selected_code(self):
        name = self._selected_name()
        if not name:
            return
        c = self.coords[name]
        if c["type"] == "rect":
            code = f"{name!r}: pymupdf.Rect{tuple(c['rect'])}  # page {c['page']}"
        else:
            code = f"{name!r}: pymupdf.Point{tuple(c['point'])}  # page {c['page']}"
        self.clipboard_clear()
        self.clipboard_append(code)
        self.status_var.set(f"클립보드에 복사: {code}")

    def _refresh_list(self, select=None):
        self.tree.delete(*self.tree.get_children())
        for name, c in self.coords.items():
            val = c.get("rect") if c["type"] == "rect" else c.get("point")
            txt = ", ".join(f"{v:.1f}" for v in val)
            self.tree.insert("", tk.END, iid=name, text=name,
                             values=(c["page"], "영역" if c["type"] == "rect" else "점", txt))
        if select and select in self.coords:
            self.tree.selection_set(select)
            self.tree.see(select)

    def on_tree_double(self, _e):
        name = self._selected_name()
        if not name or not self.doc:
            return
        c = self.coords[name]
        self.highlight_name = name
        if c["page"] - 1 != self.page_index and c["page"] <= self.doc.page_count:
            self.page_index = c["page"] - 1
            self.render()
        else:
            self.draw_markers()
        # 해당 위치로 스크롤
        if c["type"] == "rect":
            ax, ay = self.page_to_view(*c["rect"][:2])
            bx, by = self.page_to_view(*c["rect"][2:])
            x, y = min(ax, bx), min(ay, by)
        else:
            x, y = self.page_to_view(*c["point"])
        sr = self.canvas.bbox("page")
        if sr:
            self.canvas.xview_moveto(max(0, (x * self.zoom - 100) / sr[2]))
            self.canvas.yview_moveto(max(0, (y * self.zoom - 100) / sr[3]))

    # ---------------- 마커 그리기 ----------------
    def draw_markers(self):
        self.canvas.delete("marker")
        if not self.doc:
            return
        for name, c in self.coords.items():
            if c["page"] != self.page_index + 1:
                continue
            hl = name == self.highlight_name
            if c["type"] == "rect":
                ax, ay = self.page_to_view(*c["rect"][:2])
                bx, by = self.page_to_view(*c["rect"][2:])
                x0, y0 = self.pdf_to_canvas(min(ax, bx), min(ay, by))
                x1, y1 = self.pdf_to_canvas(max(ax, bx), max(ay, by))
                color = HILITE_COLOR if hl else RECT_COLOR
                self.canvas.create_rectangle(x0, y0, x1, y1, outline=color, width=3 if hl else 2,
                                             tags="marker")
                self.canvas.create_text(x0 + 3, y0 - 2, text=name, anchor="sw", fill=color,
                                        font=("맑은 고딕", 10, "bold"), tags="marker")
            else:
                x, y = self.pdf_to_canvas(*self.page_to_view(*c["point"]))
                color = HILITE_COLOR if hl else POINT_COLOR
                s = 6
                self.canvas.create_line(x - s, y, x + s, y, fill=color, width=2, tags="marker")
                self.canvas.create_line(x, y - s, x, y + s, fill=color, width=2, tags="marker")
                self.canvas.create_oval(x - 3, y - 3, x + 3, y + 3, outline=color, tags="marker")
                self.canvas.create_text(x + 8, y - 4, text=name, anchor="sw", fill=color,
                                        font=("맑은 고딕", 10, "bold"), tags="marker")


if __name__ == "__main__":
    app = PdfCoordPicker(sys.argv[1] if len(sys.argv) > 1 else None)
    app.mainloop()
