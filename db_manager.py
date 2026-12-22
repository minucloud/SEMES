"""Separate DB manager: python db_manager.py. No Git command required."""
import hashlib
import os
from pathlib import Path
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from db_catalog import Catalog, CatalogError, template
from db_provider import DigiKey, MAX_BATCH, update


def open_local(path):
    path = str(Path(path).resolve())
    if sys.platform.startswith('win'):
        os.startfile(path)
    else:
        subprocess.Popen(['open' if sys.platform == 'darwin' else 'xdg-open', path])


class Manager(tk.Toplevel):
    def __init__(self, master, catalog=None):
        super().__init__(master)
        self.catalog = catalog or Catalog()
        self.title('SEMES - 미등록 품목 / DB 업데이트')
        self.geometry('1180x760')
        self.busy, self.events, self.cancel = False, queue.Queue(), threading.Event()
        self.controls, self.records = [], {}
        self.protocol('WM_DELETE_WINDOW', self.close)
        bar = ttk.Frame(self, padding=6)
        bar.pack(fill='x')
        for label, action in [('도면 수집', self.collect), ('품목 추가', self.add), ('제조사/품번 확인', self.confirm), ('새로고침', self.refresh), ('엑셀 열기', self.excel), ('입력 양식', self.make_template), ('승인 자료 가져오기', self.import_file)]:
            button = ttk.Button(bar, text=label, command=action)
            button.pack(side='left', padx=2)
            self.controls.append(button)
        self.summary = tk.StringVar()
        ttk.Label(self, textvariable=self.summary, padding=6).pack(fill='x')
        frame = ttk.Frame(self, padding=6)
        frame.pack(fill='both', expand=True)
        columns = ('maker', 'raw', 'mpn', 'confirmed', 'status', 'count')
        self.tree = ttk.Treeview(frame, columns=columns, show='headings', selectmode='extended')
        for name, label in zip(columns, ['제조사', '도면 원문', '조회 품번', '확인', '상태', '도면 수']):
            self.tree.heading(name, text=label)
            self.tree.column(name, width=300 if name == 'raw' else 175 if name in ('maker', 'mpn') else 85)
        sy = ttk.Scrollbar(frame, orient='vertical', command=self.tree.yview)
        sx = ttk.Scrollbar(frame, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        sy.grid(row=0, column=1, sticky='ns')
        sx.grid(row=1, column=0, sticky='ew')
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        self.tree.bind('<<TreeviewSelect>>', self.select)
        self.tree.bind('<Double-1>', lambda event: self.confirm())
        auth = ttk.LabelFrame(self, text='DigiKey API - 키는 현재 세션에만 유지', padding=6)
        auth.pack(fill='x', padx=6)
        self.fields = []
        definitions = [('Client ID', 'DIGIKEY_CLIENT_ID'), ('Client Secret', 'DIGIKEY_CLIENT_SECRET'), ('Account ID', 'DIGIKEY_ACCOUNT_ID'), ('DB 저장/일괄조회 별도 허가 근거', 'DIGIKEY_DB_PERMISSION_REF')]
        for i, (label, env) in enumerate(definitions):
            ttk.Label(auth, text=label).grid(row=i//2, column=(i%2)*2, padx=4, pady=3, sticky='w')
            var = tk.StringVar(value=os.environ.get(env, ''))
            entry = ttk.Entry(auth, textvariable=var, width=36, show='*' if i == 1 else '')
            entry.grid(row=i//2, column=(i%2)*2+1, padx=4, sticky='ew')
            self.fields.append(var)
            self.controls.append(entry)
        self.company = tk.BooleanVar(value=False)
        check = ttk.Checkbutton(auth, text='선택 품번의 외부 전송이 회사에서 승인됨', variable=self.company)
        check.grid(row=2, column=0, columnspan=4, sticky='w')
        self.controls.append(check)
        ttk.Label(auth, text='기본 API 약관은 자체 DB 구축을 제한합니다. 허가 근거 입력은 실제 허가를 대신하지 않습니다.').grid(row=3, column=0, columnspan=4, sticky='w')
        actions = ttk.Frame(self, padding=6)
        actions.pack(fill='x')
        button = ttk.Button(actions, text=f'DB 업데이트 (선택 {MAX_BATCH}개 이하)', command=self.update_db)
        button.pack(side='left')
        self.controls.append(button)
        ttk.Button(actions, text='중단', command=self.cancel.set).pack(side='left', padx=6)
        self.status = tk.StringVar(value='일반 검토는 오프라인. 사양 저장은 결합 OK 판정이 아닙니다.')
        ttk.Label(actions, textvariable=self.status).pack(side='left')
        self.log = tk.Text(self, height=8, wrap='word')
        self.log.pack(fill='x', padx=6, pady=6)
        self.refresh()
        self.timer = self.after(100, self.poll)

    def show(self, value):
        self.log.delete('1.0', 'end')
        self.log.insert('end', str(value))

    def safe(self, action):
        try:
            value = action()
            self.refresh()
            if value is not None:
                self.show(value)
        except Exception as exc:
            messagebox.showerror('DB', str(exc), parent=self)

    def refresh(self):
        try:
            data = self.catalog.read()
            self.records = {r['id']: r for r in data['MissingParts']}
            seen = {}
            for r in data['_Seen']:
                seen.setdefault(r['id'], set()).add(r['drawing_hash'])
            names = {'pending': '미등록', 'updated': '사양 저장', 'needs_review': '확인 필요', 'not_found': '검색 없음', 'error': '오류'}
            self.tree.delete(*self.tree.get_children())
            for r in self.records.values():
                self.tree.insert('', 'end', iid=r['id'], values=(r['query_manufacturer'], r['raw_spec'], r['query_mpn'], r['confirmed'], names.get(r['status'], r['status']), len(seen.get(r['id'], ()))))
            self.summary.set(f"누적 {len(self.records)} / 사양 {len(data['Parts'])} / 결합 관계 {len(data['Relations'])} | {self.catalog.path}")
        except Exception as exc:
            self.show(exc)

    def select(self, _event=None):
        ids = self.tree.selection()
        if ids and ids[0] in self.records:
            r = self.records[ids[0]]
            self.show(f"{r['raw_spec']}\n{r['message']}\n결합 관계는 Relations 시트에서 출처와 조건을 확인한 후 승인하세요.")

    def confirm(self):
        if self.busy:
            return
        ids = self.tree.selection()
        if len(ids) != 1:
            messagebox.showinfo('DB', '품목 하나를 선택하세요.', parent=self)
            return
        r = self.records[ids[0]]
        maker = simpledialog.askstring('DB', '정확한 제조사명 (DigiKey 표기)', initialvalue=r['query_manufacturer'], parent=self)
        if maker is None:
            return
        mpn = simpledialog.askstring('DB', '설명 없이 제조사 품번만 입력', initialvalue=r['query_mpn'], parent=self)
        if mpn is not None:
            self.safe(lambda: self.catalog.confirm(r['id'], maker, mpn))

    def add(self):
        spec = simpledialog.askstring('DB', '품번 / 사양 원문', parent=self)
        if not spec:
            return
        maker = simpledialog.askstring('DB', '제조사 (모르면 빈 칸)', parent=self)
        if maker is not None:
            source_hash = hashlib.sha256(('manual:' + repr((maker, spec))).encode()).hexdigest()
            self.safe(lambda: self.catalog.collect([{'spec': spec, 'maker': maker}], source_hash))

    def excel(self):
        def action():
            self.catalog.read()
            open_local(self.catalog.path)
        self.safe(action)

    def make_template(self):
        path = filedialog.asksaveasfilename(parent=self, defaultextension='.xlsx', initialfile='spec_import.xlsx', filetypes=[('Excel', '*.xlsx')])
        if path:
            self.safe(lambda: template(path))

    def import_file(self):
        path = filedialog.askopenfilename(parent=self, filetypes=[('Approved specifications', '*.xlsx')])
        if path and messagebox.askyesno('DB', '저장 권한이 있는 자료인가요? 기존 DB를 백업하고 반영합니다.', parent=self):
            self.start(lambda: self.catalog.import_file(path))

    def collect(self):
        path = filedialog.askopenfilename(parent=self, filetypes=[('PDF / Excel containing PDFs', '*.pdf *.xlsx *.xls')])
        if path:
            from db_integration import collect_file
            self.safe(lambda: collect_file(path, self.catalog))  # PyMuPDF stays on the UI thread.

    def update_db(self):
        ids = list(self.tree.selection())
        provider = DigiKey(*(v.get() for v in self.fields), company=self.company.get())
        try:
            provider.preflight()
            data = self.catalog.read()
            rows = [r for r in data['MissingParts'] if r['id'] in ids]
            if not 1 <= len(rows) <= MAX_BATCH or len(rows) != len(ids) or any(r['confirmed'] != 'yes' for r in rows):
                raise CatalogError('제조사와 전체 품번을 확인한 항목 1~25개를 선택하세요.')
            preview = '\n'.join(r['query_manufacturer'] + ' / ' + r['query_mpn'] for r in rows)
            if messagebox.askyesno('DigiKey 외부 전송 확인', preview + '\n\n위 품번만 조회합니다. 진행할까요?', parent=self):
                self.start(lambda: update(self.catalog, provider, ids, self.cancel, lambda i, total, pn, status: self.events.put(('progress', f'{i}/{total} {pn}: {status}'))))
        except Exception as exc:
            messagebox.showerror('DB', str(exc), parent=self)

    def start(self, action):
        if self.busy:
            return
        self.busy = True
        self.cancel.clear()
        for control in self.controls:
            control.configure(state='disabled')
        self.status.set('처리 중...')
        def run():
            try:
                self.events.put(('done', action()))
            except Exception as exc:
                self.events.put(('error', str(exc)))
        threading.Thread(target=run, daemon=False).start()

    def poll(self):
        try:
            while True:
                event, value = self.events.get_nowait()
                if event == 'progress':
                    self.status.set(value)
                else:
                    self.busy = False
                    for control in self.controls:
                        control.configure(state='normal')
                    self.refresh()
                    self.status.set('완료' if event == 'done' else '오류: 아래 내용 확인')
                    self.show(value)
        except queue.Empty:
            pass
        self.timer = self.after(100, self.poll)

    def close(self):
        if self.busy:
            self.cancel.set()
            messagebox.showinfo('DB', '중단 요청됨. 현재 항목 저장 완료 후 닫아주세요.', parent=self)
            return
        self.after_cancel(self.timer)
        self.destroy()


def main():
    root = tk.Tk()
    root.withdraw()
    manager = Manager(root)
    manager.bind('<Destroy>', lambda event: root.destroy() if event.widget is manager else None)
    root.mainloop()


if __name__ == '__main__':
    main()
