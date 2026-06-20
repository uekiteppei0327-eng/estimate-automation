"""内装業 見積自動化ツール — メインアプリケーション"""

import json
import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from pathlib import Path

from pdf_reader import extract_estimate_from_pdf
from estimate_builder import build_excel_estimate

CONFIG_FILE = Path(__file__).parent / 'config.json'

DEFAULT_CONFIG = {
    'api_key': '',
    'company': {'name': '株式会社〇〇'},
    'settings': {
        'profit_rate': 20,
        'management_rate': 10,
        'tax_rate': 10,
        'labor_hours': 0,
        'labor_rate': 5000,
    },
}


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('内装業 見積自動化ツール')
        self.geometry('1150x760')
        self.minsize(900, 620)
        self.configure(bg='#f0f4f8')

        self._cfg = self._load_cfg()
        self._folder = tk.StringVar()
        self._pdf_files: list[Path] = []
        self._log_q: queue.Queue = queue.Queue()

        self._apply_styles()
        self._build_ui()
        self._poll_log()

    # ── Config ──────────────────────────────────────────────────────────

    def _load_cfg(self):
        if CONFIG_FILE.exists():
            try:
                with open(CONFIG_FILE, encoding='utf-8') as f:
                    return json.load(f)
            except Exception:
                pass
        return DEFAULT_CONFIG.copy()

    def _save_cfg(self):
        self._cfg['api_key'] = self._api_key.get().strip()
        self._cfg.setdefault('company', {})['name'] = self._co_name.get().strip()
        s = self._cfg.setdefault('settings', {})
        for key, var in [
            ('profit_rate',     self._profit),
            ('management_rate', self._mgmt),
            ('tax_rate',        self._tax),
            ('labor_hours',     self._labor_h),
            ('labor_rate',      self._labor_r),
        ]:
            try:
                s[key] = float(var.get().replace(',', ''))
            except ValueError:
                pass
        with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
            json.dump(self._cfg, f, ensure_ascii=False, indent=2)

    def _get_settings(self) -> dict:
        s = self._cfg.get('settings', {})
        return {
            'profit_rate':     s.get('profit_rate', 20)     / 100,
            'management_rate': s.get('management_rate', 10) / 100,
            'tax_rate':        s.get('tax_rate', 10)        / 100,
            'labor_hours':     s.get('labor_hours', 0),
            'labor_rate':      s.get('labor_rate', 5000),
            'company_name':    self._cfg.get('company', {}).get('name', ''),
        }

    # ── Styles ──────────────────────────────────────────────────────────

    def _apply_styles(self):
        st = ttk.Style()
        st.theme_use('clam')
        st.configure('TLabelframe',       background='#f0f4f8')
        st.configure('TLabelframe.Label', font=('メイリオ', 9, 'bold'),
                     foreground='#2e6da4', background='#f0f4f8')
        st.configure('TLabel',     font=('メイリオ', 9),  background='#f0f4f8')
        st.configure('TEntry',     font=('メイリオ', 9),  padding=4)
        st.configure('TButton',    font=('メイリオ', 9),  padding=5)
        st.configure('Treeview',   font=('メイリオ', 9),  rowheight=22)
        st.configure('Treeview.Heading', font=('メイリオ', 9, 'bold'))
        st.map('Treeview', background=[('selected', '#2e6da4')])

    # ── UI ──────────────────────────────────────────────────────────────

    def _build_ui(self):
        # Top bar
        bar = tk.Frame(self, bg='#1a3a5c', pady=10)
        bar.pack(fill='x')
        tk.Label(bar, text='内装業 見積自動化ツール',
                 font=('メイリオ', 15, 'bold'), fg='white', bg='#1a3a5c').pack(side='left', padx=20)
        tk.Label(bar, text='業者PDF → 自社見積Excel 自動生成',
                 font=('メイリオ', 9), fg='#9ec5e8', bg='#1a3a5c').pack(side='left')

        # Body
        body = tk.Frame(self, bg='#f0f4f8')
        body.pack(fill='both', expand=True, padx=10, pady=8)
        body.columnconfigure(0, weight=3)
        body.columnconfigure(1, weight=2)
        body.rowconfigure(0, weight=1)

        self._build_files_panel(body)
        self._build_settings_panel(body)
        self._build_bottom()

    def _build_files_panel(self, parent):
        frm = ttk.LabelFrame(parent, text='  業者見積PDFファイル  ', padding=10)
        frm.grid(row=0, column=0, sticky='nsew', padx=(0, 5))
        frm.rowconfigure(1, weight=1)
        frm.columnconfigure(0, weight=1)

        # Folder row
        top = tk.Frame(frm, bg='#f0f4f8')
        top.grid(row=0, column=0, sticky='ew', pady=(0, 8))
        top.columnconfigure(0, weight=1)
        ttk.Entry(top, textvariable=self._folder, state='readonly').grid(
            row=0, column=0, sticky='ew', padx=(0, 6))
        ttk.Button(top, text='フォルダー選択', command=self._pick_folder).grid(row=0, column=1)
        ttk.Button(top, text='更新', command=self._refresh).grid(row=0, column=2, padx=(4, 0))

        # Treeview
        tree_frm = tk.Frame(frm, bg='#f0f4f8')
        tree_frm.grid(row=1, column=0, sticky='nsew')
        tree_frm.rowconfigure(0, weight=1)
        tree_frm.columnconfigure(0, weight=1)

        self._tree = ttk.Treeview(tree_frm, columns=('name', 'size', 'status'),
                                   show='headings', height=18)
        self._tree.heading('name',   text='ファイル名')
        self._tree.heading('size',   text='サイズ')
        self._tree.heading('status', text='状態')
        self._tree.column('name',   width=260)
        self._tree.column('size',   width=70,  anchor='e')
        self._tree.column('status', width=90,  anchor='center')

        vsb = ttk.Scrollbar(tree_frm, orient='vertical', command=self._tree.yview)
        self._tree.configure(yscrollcommand=vsb.set)
        self._tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')

        # Tags for colors
        self._tree.tag_configure('done',  foreground='#2e7d32')
        self._tree.tag_configure('error', foreground='#c62828')
        self._tree.tag_configure('proc',  foreground='#1565c0')

    def _build_settings_panel(self, parent):
        frm = ttk.LabelFrame(parent, text='  設定  ', padding=12)
        frm.grid(row=0, column=1, sticky='nsew', padx=(5, 0))
        frm.columnconfigure(1, weight=1)

        s = self._cfg.get('settings', {})
        row = 0

        def section(label):
            nonlocal row
            ttk.Label(frm, text=label,
                      font=('メイリオ', 9, 'bold'), foreground='#2e6da4',
                      background='#f0f4f8').grid(
                row=row, column=0, columnspan=2, sticky='w', pady=(8, 3))
            row += 1

        def field(label, attr, default, show=None):
            nonlocal row
            ttk.Label(frm, text=label).grid(row=row, column=0, sticky='w', pady=2)
            var = tk.StringVar(value=str(default))
            setattr(self, attr, var)
            e = ttk.Entry(frm, textvariable=var, show=show or '', width=18)
            e.grid(row=row, column=1, sticky='ew', pady=2)
            row += 1

        # API key
        section('Gemini API キー')
        field('API Key', '_api_key', self._cfg.get('api_key', ''), show='*')
        tk.Label(frm, text='  ※ APIキーはローカルのconfig.jsonに保存されます',
                 font=('メイリオ', 7), fg='#888', bg='#f0f4f8').grid(
            row=row, column=0, columnspan=2, sticky='w')
        row += 1

        ttk.Separator(frm).grid(row=row, column=0, columnspan=2, sticky='ew', pady=6); row += 1

        # Company
        section('自社情報')
        field('会社名', '_co_name', self._cfg.get('company', {}).get('name', ''))

        ttk.Separator(frm).grid(row=row, column=0, columnspan=2, sticky='ew', pady=6); row += 1

        # Calculation
        section('計算設定')
        field('利益率 (%)',      '_profit',  s.get('profit_rate', 20))
        field('管理費率 (%)',    '_mgmt',    s.get('management_rate', 10))
        field('消費税率 (%)',    '_tax',     s.get('tax_rate', 10))

        ttk.Separator(frm).grid(row=row, column=0, columnspan=2, sticky='ew', pady=6); row += 1

        section('自社工数')
        field('工数 (時間)',     '_labor_h', s.get('labor_hours', 0))
        field('時間単価 (円/h)', '_labor_r', s.get('labor_rate', 5000))

        ttk.Button(frm, text='設定を保存', command=self._save_cfg).grid(
            row=row, column=0, columnspan=2, sticky='e', pady=(12, 0))

    def _build_bottom(self):
        bot = tk.Frame(self, bg='#f0f4f8')
        bot.pack(fill='x', padx=10, pady=(0, 8))

        btn_row = tk.Frame(bot, bg='#f0f4f8')
        btn_row.pack(fill='x', pady=(0, 6))

        self._gen_btn = tk.Button(
            btn_row,
            text='見積書を作成',
            command=self._on_generate,
            bg='#1e7e34', fg='white',
            font=('メイリオ', 13, 'bold'),
            padx=28, pady=10,
            relief='flat', cursor='hand2',
            activebackground='#145a24',
            activeforeground='white',
        )
        self._gen_btn.pack(side='left')

        self._progress = ttk.Progressbar(btn_row, mode='indeterminate', length=250)
        self._progress.pack(side='left', padx=14)

        self._status = tk.StringVar(value='フォルダーを選択して「見積書を作成」を押してください')
        ttk.Label(btn_row, textvariable=self._status).pack(side='left')

        # Log
        log_frm = ttk.LabelFrame(bot, text='  処理ログ  ', padding=6)
        log_frm.pack(fill='both', expand=True)

        self._log = scrolledtext.ScrolledText(
            log_frm, height=8,
            font=('Consolas', 9),
            bg='#1b2a3b', fg='#a8d8a8',
            insertbackground='white', relief='flat',
            state='disabled',
        )
        self._log.pack(fill='both', expand=True)

    # ── File operations ─────────────────────────────────────────────────

    def _pick_folder(self):
        folder = filedialog.askdirectory(title='業者見積PDFが入ったフォルダーを選択')
        if folder:
            self._folder.set(folder)
            self._refresh()

    def _refresh(self):
        folder = self._folder.get()
        if not folder:
            return
        self._pdf_files = sorted(Path(folder).glob('*.pdf'))
        for item in self._tree.get_children():
            self._tree.delete(item)
        for f in self._pdf_files:
            size_kb = f'{f.stat().st_size // 1024:,} KB'
            self._tree.insert('', 'end', iid=f.name,
                              values=(f.name, size_kb, '待機中'))
        self._log_write(f'✓ {len(self._pdf_files)} 件のPDFを検出')

    def _set_row_status(self, fname: str, status: str, tag: str = ''):
        try:
            vals = list(self._tree.item(fname, 'values'))
            vals[2] = status
            self._tree.item(fname, values=vals, tags=(tag,) if tag else ())
        except Exception:
            pass

    # ── Logging ─────────────────────────────────────────────────────────

    def _log_write(self, msg: str):
        self._log_q.put(msg)

    def _poll_log(self):
        while not self._log_q.empty():
            msg = self._log_q.get()
            self._log.configure(state='normal')
            self._log.insert('end', msg + '\n')
            self._log.see('end')
            self._log.configure(state='disabled')
        self.after(100, self._poll_log)

    # ── Generation ──────────────────────────────────────────────────────

    def _on_generate(self):
        if not self._pdf_files:
            messagebox.showwarning('警告', 'PDFファイルが見つかりません。\nフォルダーを選択してください。')
            return
        api_key = self._api_key.get().strip()
        if not api_key:
            messagebox.showwarning('警告', 'Claude APIキーを入力してください。')
            return

        self._save_cfg()
        self._gen_btn.configure(state='disabled')
        self._progress.start(10)
        self._status.set('処理中...')

        threading.Thread(
            target=self._run,
            args=(api_key, self._get_settings()),
            daemon=True,
        ).start()

    def _run(self, api_key: str, settings: dict):
        all_estimates = []

        for pdf in self._pdf_files:
            self._log_write(f'[読込中] {pdf.name}')
            self.after(0, lambda n=pdf.name: self._set_row_status(n, '処理中...', 'proc'))
            try:
                data = extract_estimate_from_pdf(str(pdf), api_key)
                n_items = len(data.get('items', []))
                all_estimates.append({'file': pdf.name, 'data': data})
                self._log_write(f'[完了]   {pdf.name}  → {n_items} 項目')
                self.after(0, lambda n=pdf.name: self._set_row_status(n, '完了 ✓', 'done'))
            except Exception as e:
                self._log_write(f'[エラー] {pdf.name}: {e}')
                self.after(0, lambda n=pdf.name: self._set_row_status(n, 'エラー', 'error'))

        if not all_estimates:
            self._log_write('[失敗] 処理できたファイルがありません。')
            self.after(0, self._done)
            return

        out = Path(self._folder.get()) / '自社見積書.xlsx'
        self._log_write('[生成中] Excelファイルを作成中...')
        try:
            build_excel_estimate(all_estimates, settings, str(out))
            self._log_write(f'[完了]   {out}')
            self.after(0, lambda: self._status.set(f'完了: {out.name}'))
            self.after(0, lambda: messagebox.showinfo(
                '見積書を作成しました',
                f'保存先:\n{out}\n\n「自社見積書」シートを客先提出用、\n「業者別原価明細」シートを社内管理用にご利用ください。'
            ))
            os.startfile(str(out))
        except Exception as e:
            self._log_write(f'[エラー] Excel生成失敗: {e}')
            self.after(0, lambda: messagebox.showerror('エラー', str(e)))

        self.after(0, self._done)

    def _done(self):
        self._gen_btn.configure(state='normal')
        self._progress.stop()


if __name__ == '__main__':
    app = App()
    app.mainloop()
