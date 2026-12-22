"""
PDF 보기 위젯 (tkinter)
  - 페이지 이동, 확대/축소, 스크롤
  - 도면 위에 사각형(Overlay)과 번호 검사용 벡터선 표시: 일반 / 기준 영역(점선) / 강조
  - 좌표는 PyMuPDF 원본 페이지 좌표(pt). 회전된 페이지도 화면에 맞게 변환해서 그림.
"""

import tkinter as tk
from tkinter import ttk

import pymupdf

HILITE_COLOR = "#f08c00"
RED_BOX_COLOR = "#e03131"


class PdfViewer(ttk.Frame):
    def __init__(self, master, on_page_change=None, on_mouse=None):
        super().__init__(master)
        self.doc = None
        self.page_index = 0
        self.zoom = 1.0
        self._img = None
        self.overlays = []        # 검토 결과 표시
        self.references = []      # 기준 영역 (점선)
        self.highlights = []      # 선택한 항목 강조
        self.show_references = True
        self.show_vector_lines = True
        self.show_red_boxes = True
        self.on_page_change = on_page_change
        self.on_mouse = on_mouse

        self.canvas = tk.Canvas(self, bg="#808080", highlightthickness=0)
        vbar = ttk.Scrollbar(self, orient=tk.VERTICAL, command=self.canvas.yview)
        hbar = ttk.Scrollbar(self, orient=tk.HORIZONTAL, command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        vbar.grid(row=0, column=1, sticky="ns")
        hbar.grid(row=1, column=0, sticky="ew")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)

        c = self.canvas
        c.bind("<MouseWheel>", lambda e: c.yview_scroll(-1 if e.delta > 0 else 1, "units"))
        c.bind("<Shift-MouseWheel>", lambda e: c.xview_scroll(-1 if e.delta > 0 else 1, "units"))
        c.bind("<Control-MouseWheel>", lambda e: self.set_zoom(self.zoom * (1.1 if e.delta > 0 else 1 / 1.1)))
        c.bind("<Button-4>", lambda e: c.yview_scroll(-3, "units"))      # Linux
        c.bind("<Button-5>", lambda e: c.yview_scroll(3, "units"))
        c.bind("<Control-Button-4>", lambda e: self.set_zoom(self.zoom * 1.1))
        c.bind("<Control-Button-5>", lambda e: self.set_zoom(self.zoom / 1.1))
        c.bind("<ButtonPress-2>", lambda e: c.scan_mark(e.x, e.y))        # 휠 버튼 드래그로 이동
        c.bind("<B2-Motion>", lambda e: c.scan_dragto(e.x, e.y, gain=1))
        c.bind("<Motion>", self._on_motion)

    # ---------------- 문서 / 페이지 ----------------
    def set_document(self, doc):
        self.doc = doc
        self.page_index = 0
        self.overlays, self.references, self.highlights = [], [], []
        self.after(30, self.fit_page)

    @property
    def page(self):
        return self.doc[self.page_index]

    def goto_page(self, idx):
        if not self.doc:
            return
        idx = max(0, min(idx, self.doc.page_count - 1))
        if idx != self.page_index:
            self.page_index = idx
            self.render()

    def set_zoom(self, z):
        self.zoom = max(0.1, min(z, 12.0))
        self.render()

    def fit_page(self):
        if not self.doc:
            return
        self.update_idletasks()
        cw, ch = max(self.canvas.winfo_width(), 100), max(self.canvas.winfo_height(), 100)
        r = self.page.rect
        self.zoom = min(cw / r.width, ch / r.height) * 0.98
        self.render()

    # ---------------- 표시 ----------------
    def set_overlays(self, overlays=None, references=None):
        if overlays is not None:
            self.overlays = overlays
        if references is not None:
            self.references = references
        self.draw_overlays()

    def set_highlights(self, overlays, scroll=True):
        """overlays 를 강조하고, 첫 번째 것이 있는 페이지/위치로 이동."""
        self.highlights = [o for o in overlays if o is not None]
        if self.doc and scroll and self.highlights:
            o = self.highlights[0]
            if o.page != self.page_index:
                self.page_index = o.page
                self.render()
            self.scroll_to(o.rect)
        self.draw_overlays()

    def render(self):
        if not self.doc:
            return
        pix = self.page.get_pixmap(matrix=pymupdf.Matrix(self.zoom, self.zoom), alpha=False)
        self._img = tk.PhotoImage(data=pix.tobytes("ppm"))
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, image=self._img, anchor="nw", tags="page")
        self.canvas.configure(scrollregion=(0, 0, pix.width, pix.height))
        self.draw_overlays()
        if self.on_page_change:
            self.on_page_change(self.page_index, self.doc.page_count, self.zoom)

    def to_canvas(self, rect):
        """원본 페이지 좌표 Rect → 캔버스 좌표 (x0, y0, x1, y1)."""
        r = (pymupdf.Rect(rect) * self.page.rotation_matrix).normalize()
        z = self.zoom
        return r.x0 * z, r.y0 * z, r.x1 * z, r.y1 * z

    def draw_overlays(self):
        c = self.canvas
        c.delete("ov")
        if not self.doc:
            return
        font = ("맑은 고딕", 9, "bold")
        # 주황색 벡터선은 다른 검토 표시보다 먼저 그려 박스/라벨을 가리지 않게 한다.
        layers = []
        if self.show_vector_lines:
            layers.append(([o for o in self.overlays if o.kind == "vector_line"], {}, None))
        if self.show_references:
            layers.append((self.references, dict(dash=(4, 3)), None))
        layers.append(([o for o in self.overlays if o.kind != "vector_line"], {}, None))
        layers.append((self.highlights, {}, HILITE_COLOR))
        for items, extra, force_color in layers:
            for o in items:
                if o.page != self.page_index:
                    continue
                # 빨간 검토 박스와 해당 라벨/선택 강조만 숨긴다.
                # 원본 PDF, 주황 벡터선, 다른 색 검토 결과는 그대로 유지한다.
                if not self.show_red_boxes and o.kind == "rect" and o.color.lower() == RED_BOX_COLOR:
                    continue
                # 선택 강조색(주황색)으로 후보 파란선/빈 구간/번호 표지를 덮어쓰지 않는다.
                diagnostic = o.kind in ("candidate_line", "candidate_gap", "candidate_target")
                color = o.color if diagnostic else (force_color or o.color)
                x0, y0, x1, y1 = self.to_canvas(o.rect)
                w = o.width if diagnostic else o.width + (1 if force_color else 0)
                if o.kind in ("candidate_line", "candidate_gap"):
                    options = dict(extra)
                    if o.kind == "candidate_gap":
                        options["dash"] = (6, 4)
                    c.create_line(x0, y0, x1, y1, fill=color, width=w, tags="ov", **options)
                    continue
                if o.kind == "vector_line":
                    if self.show_vector_lines:
                        c.create_line(x0, y0, x1, y1, fill=color, width=w, tags="ov", **extra)
                    continue
                if x1 - x0 < 2 and y1 - y0 < 2:       # 점
                    c.create_oval(x0 - 4, y0 - 4, x0 + 4, y0 + 4, outline=color, width=w, tags="ov", **extra)
                else:
                    c.create_rectangle(x0, y0, x1, y1, outline=color, width=w, tags="ov", **extra)
                if o.label:
                    c.create_text(x0 + 2, y0 - 2, text=o.label, anchor="sw", fill=color, font=font, tags="ov")

    def scroll_to(self, rect):
        x0, y0, x1, y1 = self.to_canvas(rect)
        bbox = self.canvas.bbox("page")
        if not bbox:
            return
        W, H = bbox[2], bbox[3]
        vw, vh = self.canvas.winfo_width(), self.canvas.winfo_height()
        cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
        self.canvas.xview_moveto(max(0, (cx - vw / 2) / W))
        self.canvas.yview_moveto(max(0, (cy - vh / 2) / H))

    # ---------------- 마우스 위치 ----------------
    def _on_motion(self, e):
        if not self.doc or not self.on_mouse:
            return
        x, y = self.canvas.canvasx(e.x) / self.zoom, self.canvas.canvasy(e.y) / self.zoom
        p = pymupdf.Point(x, y) * self.page.derotation_matrix   # 원본 좌표로
        self.on_mouse(p.x, p.y)
