
# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import locale
import os
import queue
import shlex
import subprocess
import sys
import shutil
import stat
import threading
import time
import tempfile
import re
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import Any

APP_TITLE_BASE = 'Merge Tool Excel V32 GUI 2026/07/21'
APP_SUBTITLE = '（テキスト + Excel 一気通貫実行 / A・B・C → D）'
# InputBottomNoteOuterScroll0721: 入力タブ最下部の説明文を外側スクロールだけで全文表示
# TextPairThresholdGui0715
DEFAULT_MAIN = 'merge_main_excel_release.py'
MAIN_EXE = 'merge_main_excel_release.exe'
# テキスト競合確認画面。開発フォルダにより旧名称が残る場合もあるため候補で探索する。
TEXT_CONFLICT_VIEWER_PY_CANDIDATES = ['conflict_viewer_excel_release.py', 'conflict_viewer_text_release.py']
CONFLICT_VIEWER_EXE = 'ConflictViewer.exe'
# Excel差分・競合確認画面
EXCEL_VIEWER_PY = 'excel_diff_viewer_release.py'
EXCEL_VIEWER_EXE = 'ExcelDiffViewer.exe'

# Backport Fix28: PyInstaller onefile の一時展開先(_MEIxxxx)ではなく、
# ユーザーごとの永続領域にGUI設定を保存する。
def _persistent_gui_root() -> Path:
    local_appdata = os.environ.get('LOCALAPPDATA', '').strip()
    if local_appdata:
        return Path(local_appdata) / 'MergeToolExcel'
    return Path.home() / '.merge_tool_excel'


PERSISTENT_GUI_ROOT = _persistent_gui_root()
SETTINGS_FILE = PERSISTENT_GUI_ROOT / 'merge_gui_excel_last_settings.json'
GUI_STATE_FILE = PERSISTENT_GUI_ROOT / 'gui_state.json'
PROFILE_DIR = PERSISTENT_GUI_ROOT / 'profiles'

# 旧配置との互換参照用。永続設定がまだ無い場合だけExcel設定を移行する。
LEGACY_SETTINGS_FILE = Path(__file__).with_name('merge_gui_last_settings.json')
LEGACY_EXCEL_SETTINGS_FILE = Path(__file__).with_name('merge_gui_excel_last_settings.json')
LEGACY_PROFILE_DIR = Path(__file__).with_name('merge_gui_profiles')
LEGACY_EXCEL_PROFILE_DIR = Path(__file__).with_name('merge_gui_excel_profiles')
MARKER = '.generated_d_marker'
TRISTATE_LABELS = [('継承', 'inherit'), ('有効', 'on'), ('無効', 'off')]
LABEL_TO_VALUE = {label: value for label, value in TRISTATE_LABELS}
VALUE_TO_LABEL = {value: label for label, value in TRISTATE_LABELS}


def shell_join(cmd):
    if os.name == 'nt':
        return subprocess.list2cmdline(cmd)
    return shlex.join(cmd)

def decode_best_effort(data: bytes) -> str:
    """
    子プロセスの標準出力デコード用
    方針:
      1. UTF-8 系を最優先
      2. ダメなら Windows 既定 / cp932 系
      3. 最後は replace
    """
    candidates = []

    # まず UTF-8 を優先
    candidates.extend(['utf-8', 'utf-8-sig'])

    # その次に OS 既定
    pref = locale.getpreferredencoding(False)
    if pref:
        candidates.append(pref)

    # Windows 日本語環境の保険
    if os.name == 'nt':
        candidates.extend(['cp932', 'shift_jis'])

    # 重複除去
    seen = set()
    ordered = []
    for enc in candidates:
        if enc and enc not in seen:
            ordered.append(enc)
            seen.add(enc)

    for enc in ordered:
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            pass

    return data.decode(ordered[0] if ordered else 'utf-8', errors='replace')



# 差し替え　削除対象
def decode_best_effort_old(data: bytes) -> str:
    candidates = []
    pref = locale.getpreferredencoding(False)
    if pref:
        candidates.append(pref)
    if os.name == 'nt':
        candidates.extend(['utf-8', 'utf-8-sig', 'cp932', 'shift_jis'])
    else:
        candidates.extend(['utf-8', 'utf-8-sig'])
    seen = set(); ordered = []
    for c in candidates:
        if c not in seen:
            ordered.append(c); seen.add(c)
    for enc in ordered:
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            pass
    return data.decode(ordered[0] if ordered else 'utf-8', errors='replace')


# ============================================================
# Fix8 UI: 生成物フォルダ削除時の読み取り専用属性対策
# ============================================================
def _make_output_path_writable(path: Path) -> None:
    """削除対象として安全確認済みの生成物側だけを書き込み可能にする。"""
    try:
        path.chmod(path.stat().st_mode | stat.S_IWRITE)
    except FileNotFoundError:
        return
    except Exception:
        # 権限や特殊ファイルで失敗しても、元の削除処理側に判断させる。
        return


def _rmtree_retry_writable(func, path, _exc_info) -> None:
    target = Path(path)
    _make_output_path_writable(target)
    func(path)


def safe_rmtree_generated(path: Path) -> None:
    shutil.rmtree(path, onerror=_rmtree_retry_writable)


class App(tk.Tk):
    _instance_serial = 0

    def __init__(self):
        super().__init__()
        App._instance_serial += 1
        self.instance_serial = App._instance_serial
        self.title(f'{APP_TITLE_BASE} {APP_SUBTITLE}  #{self.instance_serial}')
        # 画面拡大率が 125% / 150% の環境でも下が見切れにくい初期サイズ
        self.geometry('1360x820')
        self.minsize(1100, 700)
        self.proc = None; self.worker = None; self.q = queue.Queue(); self.start_time = None
        self.stop_requested = False
        # 実行ログ自動保存用。実行中にGUIログ欄へ出した内容を report_dir/run_logs に保存する。
        self._run_log_path = None
        self._run_log_final_path = None
        self._run_log_temp_path = None
        self._run_log_buffer = []
        self._capture_run_log = False
        self.settings_path = SETTINGS_FILE
        self.gui_state_path = GUI_STATE_FILE
        self._gui_state = self._read_gui_state()
        self._autosave_after_id = None; self._loading_settings = False

        self.main_py = tk.StringVar(value=str(Path(DEFAULT_MAIN).resolve()) if Path(DEFAULT_MAIN).exists() else DEFAULT_MAIN)
        self.dir_a = tk.StringVar(); self.dir_b = tk.StringVar(); self.dir_c = tk.StringVar()
        self.out_d = tk.StringVar(); self.report_dir = tk.StringVar(); self.sample_d = tk.StringVar()
        # V28 Fix8B UI: テキスト版と同じA/B/C共通除外設定
        # テキスト版GUIに合わせ、除外拡張子は空欄、除外フォルダは SDK を初期値にする。
        self.exclude_exts = tk.StringVar(value='')
        self.exclude_dirs = tk.StringVar(value='SDK')

        # 旧コード・旧設定との互換用エイリアス。
        # 以降の処理で古い exclude_exts_a/b/c を参照しても、同じ共通値を見るようにする。
        self.exclude_exts_a = self.exclude_exts
        self.exclude_dirs_a = self.exclude_dirs
        self.exclude_exts_b = self.exclude_exts
        self.exclude_dirs_b = self.exclude_dirs
        self.exclude_exts_c = self.exclude_exts
        self.exclude_dirs_c = self.exclude_dirs
    
        self.merge_mode = tk.StringVar(value='smart')
        self.winmerge_exe = tk.StringVar(); self.winmerge_ini = tk.StringVar()
        # TextPairThresholdGui0715: WinMerge自動切替サイズ（MiB）
        self.text_pair_winmerge_threshold_mib = tk.StringVar(value='1.0')
        self.auto_open_winmerge = tk.BooleanVar(value=False); self.keep_temp = tk.BooleanVar(value=True); self.autosave_enabled = tk.BooleanVar(value=True)
        # VBA差分確認は処理時間が大きくなりやすいため、通常運用ではOFFを初期値にする。
        self.excel_vba_diff_enabled = tk.BooleanVar(value=False)
        # Object差分確認は排他的な3択。既定は、位置・サイズ等の変更差分を避ける「追加/削除のみ」。
        # off / add_delete_only / full
        self.excel_object_diff_mode = tk.StringVar(value='add_delete_only')
        self.wm_ignore_space_mode = tk.StringVar(value='inherit'); self.wm_ignore_case_mode = tk.StringVar(value='inherit')
        self.wm_ignore_blank_lines_mode = tk.StringVar(value='inherit'); self.wm_ignore_eol_mode = tk.StringVar(value='inherit')

        # デバッグ用
        self.debug_single_target_var = tk.BooleanVar(value=False)
        self.debug_folder_mode_var = tk.BooleanVar(value=False)
        self.debug_target_rel_var = tk.StringVar(value='')
        # Excel差分だけを短時間で確認する際、テキスト向け後処理を省略する開発用設定
        self.debug_skip_post_mismatch_var = tk.BooleanVar(value=False)

        # V28 Fix8B UI: 処理対象モード
        # excel: テキスト＋Excel（通常）
        # text : テキストのみ（テキスト版互換）
        self.process_target_mode = tk.StringVar(value='excel')

        # self._vars = [
        #     self.main_py, self.dir_a, self.dir_b, self.dir_c, self.out_d, self.report_dir, self.sample_d,
        #     self.exclude_exts, self.exclude_dirs, self.merge_mode,
        #     self.winmerge_exe, self.winmerge_ini, self.auto_open_winmerge, self.keep_temp, self.autosave_enabled,
        #     self.wm_ignore_space_mode, self.wm_ignore_case_mode, self.wm_ignore_blank_lines_mode, self.wm_ignore_eol_mode,
        #     self.debug_single_target_var, self.debug_target_rel_var,
        # ]

        self._vars = [
            self.main_py, self.dir_a, self.dir_b, self.dir_c, self.out_d, self.report_dir, self.sample_d,

            self.exclude_exts, self.exclude_dirs,

            self.merge_mode,
            self.winmerge_exe, self.winmerge_ini, self.text_pair_winmerge_threshold_mib,
            self.auto_open_winmerge, self.keep_temp, self.autosave_enabled,
            self.excel_vba_diff_enabled, self.excel_object_diff_mode,
            self.wm_ignore_space_mode, self.wm_ignore_case_mode, self.wm_ignore_blank_lines_mode, self.wm_ignore_eol_mode,
            self.debug_single_target_var, self.debug_folder_mode_var, self.debug_target_rel_var, self.debug_skip_post_mismatch_var,
            self.process_target_mode,
        ]

        self._ui(); self._bind_var_traces(); self.load_last_settings(silent=True); self.after(150, self._poll); self.protocol('WM_DELETE_WINDOW', self.on_close)
        try:
            ico = Path(__file__).with_name('merge_tool.ico')
            if ico.exists() and os.name == 'nt':
                self.iconbitmap(default=str(ico))
        except Exception:
            pass

    def _ui(self):
        top = ttk.Frame(self, padding=12); top.pack(fill='x')
        ttk.Label(top, text=APP_TITLE_BASE, font=('Yu Gothic UI', 15, 'bold')).pack(side='left')
        ttk.Label(top, text=APP_SUBTITLE, padding=(8, 2, 0, 0)).pack(side='left')
        ttk.Label(top, text='状態:', padding=(18, 0, 4, 0)).pack(side='left')
        self.status = ttk.Label(top, text='設定待ち'); self.status.pack(side='left')
        ttk.Label(top, text='進捗:', padding=(18, 0, 4, 0)).pack(side='left')
        self.progress = ttk.Progressbar(top, orient='horizontal', mode='determinate', length=260, maximum=100)
        self.progress.pack(side='left', padx=(0, 6))
        self.progress_label = ttk.Label(top, text='0%')
        self.progress_label.pack(side='left')

        bar = ttk.Frame(self, padding=(12, 0, 12, 8)); bar.pack(fill='x')
        ttk.Button(bar, text='設定読込', command=self.load_settings_dialog).pack(side='left')
        ttk.Button(bar, text='設定保存', command=self.save_settings_dialog).pack(side='left', padx=6)
        ttk.Button(bar, text='前回設定読込', command=lambda: self.load_last_settings(silent=False)).pack(side='left', padx=6)
        ttk.Button(bar, text='新規ウィンドウ', command=self.open_new_window).pack(side='left', padx=6)
        ttk.Button(bar, text='実行前確認', command=self.open_confirm_tab).pack(side='left', padx=(16, 0))
        ttk.Button(bar, text='新規 out_d 提案', command=self.suggest_outd).pack(side='left', padx=6)
        ttk.Button(bar, text='実行', command=self.run).pack(side='left', padx=6)
        ttk.Button(bar, text='停止', command=self.stop).pack(side='left', padx=6)
        ttk.Checkbutton(bar, text='自動保存', variable=self.autosave_enabled).pack(side='right')

        nb = ttk.Notebook(self); nb.pack(fill='both', expand=True, padx=12, pady=4); self.nb = nb
        self.t1 = ttk.Frame(nb, padding=12); self.t2 = ttk.Frame(nb, padding=12); self.t3 = ttk.Frame(nb, padding=12); self.t4 = ttk.Frame(nb, padding=12)
        nb.add(self.t1, text='1. 入力'); nb.add(self.t2, text='2. WinMerge'); nb.add(self.t3, text='3. 実行前確認'); nb.add(self.t4, text='4. ログ')

        # 入力タブは項目が多いため、縦スクロール対応にする。
        self.input_scroll_frame = self._make_scrollable_tab(self.t1)
        self._inputs(self.input_scroll_frame)
        self._winmerge(self.t2)
        self.confirm = self._make_text_with_scrollbar(self.t3, wrap='none')
        self.log = self._make_text_with_scrollbar(self.t4, wrap='none')

        # タブを直接クリックした場合にも「実行前確認」を自動更新する
        nb.bind('<<NotebookTabChanged>>', self._on_notebook_tab_changed, add='+')




    def _make_text_with_scrollbar(self, parent, *, wrap='none'):
        """
        Text ウィジェットに縦・横スクロールバーを常時表示して返す。
        長いログ/コマンド/パスを、折り返さず横スクロールで確認できるようにする。
        """
        container = ttk.Frame(parent)
        container.pack(fill='both', expand=True)

        text_widget = tk.Text(
            container,
            wrap=wrap,
            undo=False,
        )

        yscroll = ttk.Scrollbar(
            container,
            orient='vertical',
            command=text_widget.yview,
        )
        xscroll = ttk.Scrollbar(
            container,
            orient='horizontal',
            command=text_widget.xview,
        )

        text_widget.configure(
            yscrollcommand=yscroll.set,
            xscrollcommand=xscroll.set,
        )

        # gridで配置し、下側に横スクロールバー、右側に縦スクロールバーを固定表示する
        text_widget.grid(row=0, column=0, sticky='nsew')
        yscroll.grid(row=0, column=1, sticky='ns')
        xscroll.grid(row=1, column=0, sticky='ew')

        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)

        return text_widget

    def _make_scrollable_tab(self, parent: ttk.Frame) -> ttk.Frame:
        """Notebook のタブ内に、スクロール可能な Frame を作る。"""
        outer = ttk.Frame(parent)
        outer.pack(fill='both', expand=True)

        canvas = tk.Canvas(outer, highlightthickness=0)
        scrollbar = ttk.Scrollbar(outer, orient='vertical', command=canvas.yview)
        scroll_frame = ttk.Frame(canvas, padding=(0, 0, 8, 0))

        window_id = canvas.create_window((0, 0), window=scroll_frame, anchor='nw')
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')

        def _update_scrollregion(_event=None):
            canvas.configure(scrollregion=canvas.bbox('all'))

        def _sync_frame_width(event):
            canvas.itemconfigure(window_id, width=event.width)

        def _on_mousewheel(event):
            if getattr(event, 'num', None) == 4:
                canvas.yview_scroll(-3, 'units')
            elif getattr(event, 'num', None) == 5:
                canvas.yview_scroll(3, 'units')
            else:
                delta = int(-1 * (event.delta / 120)) if event.delta else 0
                canvas.yview_scroll(delta * 3, 'units')

        scroll_frame.bind('<Configure>', _update_scrollregion)
        canvas.bind('<Configure>', _sync_frame_width)

        def _bind_mousewheel(_event=None):
            canvas.bind_all('<MouseWheel>', _on_mousewheel)
            canvas.bind_all('<Button-4>', _on_mousewheel)
            canvas.bind_all('<Button-5>', _on_mousewheel)

        def _unbind_mousewheel(_event=None):
            canvas.unbind_all('<MouseWheel>')
            canvas.unbind_all('<Button-4>')
            canvas.unbind_all('<Button-5>')

        outer.bind('<Enter>', _bind_mousewheel)
        outer.bind('<Leave>', _unbind_mousewheel)
        return scroll_frame

    def _add(self, parent, row, label, var, dir_mode=False):
        """
        パス入力欄を追加する。
        長い main パス / A/B/C フォルダ / report_dir でも確認しやすいように、
        Entry の下に横スクロールバーを付ける。
        """
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky='w', pady=6)

        entry_frame = ttk.Frame(parent)
        entry_frame.grid(row=row, column=1, sticky='ew', padx=8)
        entry_frame.grid_columnconfigure(0, weight=1)

        entry = ttk.Entry(entry_frame, textvariable=var, width=96)
        xscroll = ttk.Scrollbar(entry_frame, orient='horizontal', command=entry.xview)
        entry.configure(xscrollcommand=xscroll.set)

        entry.grid(row=0, column=0, sticky='ew')
        xscroll.grid(row=1, column=0, sticky='ew')

        parent.grid_columnconfigure(1, weight=1)
        # Fix8 UI: Entry下の横スクロールバーに引かれて参照ボタンが下がらないよう、
        # 入力欄の上端へ合わせる。
        ttk.Button(
            parent,
            text='参照',
            command=lambda v=var, d=dir_mode: self._browse(v, d),
        ).grid(row=row, column=2, sticky='n', pady=(0, 0))


    def _browse(self, var, dir_mode):
        p = filedialog.askdirectory() if dir_mode else filedialog.askopenfilename()
        if p: var.set(p)

    def _inputs(self, p):
        self._add(p, 0, 'main（開発用・exe版では使用しません）', self.main_py, False)
        self._add(p, 1, 'A フォルダ', self.dir_a, True)
        self._add(p, 2, 'B フォルダ', self.dir_b, True)
        self._add(p, 3, 'C フォルダ', self.dir_c, True)
        self._add(p, 4, '出力 D（新規 or 空フォルダ推奨）', self.out_d, True)
        self._add(p, 5, 'report_dir', self.report_dir, True)
        self._add(p, 6, 'sample D (任意)', self.sample_d, True)
        ttk.Label(p, text='除外拡張子（A/B/C共通・カンマ区切り）').grid(row=7, column=0, sticky='w', pady=6)
        ttk.Entry(p, textvariable=self.exclude_exts, width=96).grid(row=7, column=1, sticky='ew', padx=8)

        ttk.Label(p, text='除外フォルダ（A/B/C共通・カンマ区切り）').grid(row=8, column=0, sticky='w', pady=6)
        ttk.Entry(p, textvariable=self.exclude_dirs, width=96).grid(row=8, column=1, sticky='ew', padx=8)

        process_frame = ttk.LabelFrame(p, text='処理対象')
        process_frame.grid(row=9, column=0, columnspan=3, sticky='ew', padx=8, pady=(8, 4))
        ttk.Radiobutton(
            process_frame,
            text='テキスト＋Excel（通常）',
            variable=self.process_target_mode,
            value='excel',
        ).grid(row=0, column=0, sticky='w', padx=8, pady=6)
        ttk.Radiobutton(
            process_frame,
            text='テキストのみ（テキスト版互換）',
            variable=self.process_target_mode,
            value='text',
        ).grid(row=0, column=1, sticky='w', padx=(24, 8), pady=6)
        ttk.Label(
            process_frame,
            text='「テキストのみ」では Excel/画像を自動除外し、Excel差分・VBA比較は行いません。',
            foreground='#555555',
        ).grid(row=1, column=0, columnspan=2, sticky='w', padx=8, pady=(0, 6))

        ttk.Label(p, text='マージモード').grid(row=13, column=0, sticky='w', pady=6)
        ttk.Combobox(
            p,
            textvariable=self.merge_mode,
            values=['smart', 'conservative', 'c_changed_only'],
            state='readonly',
            width=26
        ).grid(row=13, column=1, sticky='w', padx=8)

        ttk.Label(
            p,
            text='smart=通常モード / c_changed_only=C変更箇所限定モード　　通常実行ではテキスト＋Excelを一気通貫処理します。',
            foreground='#555555'
        ).grid(row=13, column=1, sticky='w', padx=(260, 8))

        excel_keep_frame = ttk.LabelFrame(p, text='Excel確認データ（統合実行時は常時保存）')
        excel_keep_frame.grid(row=14, column=0, columnspan=3, sticky='ew', padx=8, pady=(8, 4))
        ttk.Label(
            excel_keep_frame,
            text='Excelの値・数式詳細、書式詳細、Obj詳細の確認データを保存します。\n'
                 'VBA差分確認・Object差分確認は処理時間がかかるため、必要範囲を選択してください。',
            foreground='#555555',
            wraplength=1000,
        ).grid(row=0, column=0, sticky='w', padx=8, pady=(6, 3))
        ttk.Checkbutton(
            excel_keep_frame,
            text='Excel詳細比較用データを保存する（必須・常時ON）',
            variable=self.keep_temp,
            state='disabled',
        ).grid(row=1, column=0, sticky='w', padx=8, pady=(0, 3))
        ttk.Checkbutton(
            excel_keep_frame,
            text='VBA差分確認を行う（時間がかかります）',
            variable=self.excel_vba_diff_enabled,
        ).grid(row=2, column=0, sticky='w', padx=8, pady=(0, 2))
        ttk.Label(
            excel_keep_frame,
            text='※ OFFの場合、VBA差分は検出されません。VBAまで確認する場合はONにしてください。',
            foreground='#AA0000',
            wraplength=1000,
        ).grid(row=3, column=0, sticky='w', padx=26, pady=(0, 6))

        object_frame = ttk.LabelFrame(excel_keep_frame, text='Object差分確認')
        object_frame.grid(row=4, column=0, sticky='ew', padx=8, pady=(4, 8))
        ttk.Radiobutton(
            object_frame,
            text='Object差分を確認しない（最速 / コメント・図形・OLEObject等は検出対象外）',
            variable=self.excel_object_diff_mode,
            value='off',
        ).grid(row=0, column=0, sticky='w', padx=8, pady=(5, 1))
        ttk.Radiobutton(
            object_frame,
            text='追加/削除のみ確認する（位置・サイズ等の変更差分は確認しない）',
            variable=self.excel_object_diff_mode,
            value='add_delete_only',
        ).grid(row=1, column=0, sticky='w', padx=8, pady=1)
        ttk.Radiobutton(
            object_frame,
            text='全Object差分を確認する（従来通り / 時間がかかります）',
            variable=self.excel_object_diff_mode,
            value='full',
        ).grid(row=2, column=0, sticky='w', padx=8, pady=(1, 5))
        ttk.Label(
            object_frame,
            text='※ Objectにはコメント・図形・ボタン・OLEObject等が含まれます。必要に応じて全Object差分へ戻せます。',
            foreground='#AA0000',
            wraplength=1000,
        ).grid(row=3, column=0, sticky='w', padx=26, pady=(0, 6))

        # ----------------------------
        # デバッグ設定
        # ----------------------------
        if not self.debug_target_rel_var.get():
            self.debug_target_rel_var.set('documents/設定マップ.xlsm')

        debug_frame = ttk.LabelFrame(p, text='詳細設定・デバッグ実行（開発・調査用 / 通常使用しません）')

        debug_frame.grid(row=15, column=0, columnspan=3, sticky='ew', padx=8, pady=(10, 4))

        debug_note = ttk.Label(
            debug_frame,
            text='通常運用ではすべてOFFのまま使用してください。Excel差分を特定ファイルまたは特定フォルダだけで評価する場合に使用します。',
            foreground='#666666',
            wraplength=900,
        )
        debug_note.grid(row=0, column=0, columnspan=2, sticky='w', padx=6, pady=(6, 2))

        self.debug_single_target_cb = ttk.Checkbutton(
            debug_frame,
            text='対象を限定して実行する（通常OFF）',
            variable=self.debug_single_target_var,
            command=self.on_debug_toggle,
        )
        self.debug_single_target_cb.grid(row=1, column=0, columnspan=2, sticky='w', padx=6, pady=(4, 4))

        self.debug_folder_mode_cb = ttk.Checkbutton(
            debug_frame,
            text='指定フォルダ配下だけを評価する（例: documents / QIQ/src）',
            variable=self.debug_folder_mode_var,
        )

        self.debug_folder_mode_cb.grid(row=2, column=0, columnspan=2, sticky='w', padx=6, pady=(0, 4))


        ttk.Label(debug_frame, text='対象相対パス / 対象フォルダ（Aフォルダ基準）').grid(row=3, column=0, sticky='w', padx=6, pady=(2, 6))

        self.debug_target_rel_entry = ttk.Entry(
            debug_frame,
            textvariable=self.debug_target_rel_var,
            width=80,
            state='disabled',
        )
        self.debug_target_rel_entry.grid(row=3, column=1, sticky='ew', padx=6, pady=(2, 6))

        debug_buttons = ttk.Frame(debug_frame)
        debug_buttons.grid(row=4, column=1, sticky='w', padx=6, pady=(0, 5))
        ttk.Button(
            debug_buttons,
            text='A内の対象ファイルを選択',
            command=self.select_debug_file_from_a,
        ).pack(side='left')
        ttk.Button(
            debug_buttons,
            text='A内の対象フォルダを選択',
            command=self.select_debug_folder_from_a,
        ).pack(side='left', padx=(8, 0))

        ttk.Checkbutton(
            debug_frame,
            text='Excel差分の確認のみ行う（テキスト向け後処理を省略）',
            variable=self.debug_skip_post_mismatch_var,
        ).grid(row=5, column=0, columnspan=2, sticky='w', padx=6, pady=(2, 6))

        ttk.Label(
            debug_frame,
            text='例: documents/設定マップ.xlsm のみ、または documents 配下のみを短時間で評価できます。',
            foreground='#666666',
        ).grid(row=6, column=0, columnspan=2, sticky='w', padx=6, pady=(0, 6))

        debug_frame.columnconfigure(1, weight=1)
        self.on_debug_toggle()

        # InputBottomNoteOuterScroll0721:
        # 説明文を Text の固定高さ領域に入れると、入力タブ全体の縦スクロールに加えて
        # 説明欄内部でもスクロールが必要になる。説明文全体を通常の Label として展開し、
        # 右側の入力タブ全体スクロールバーだけで最終行まで確認できるようにする。
        note_text = (
            'Excel版 Fix8B UI版\n'
            '- 処理対象で「テキスト＋Excel（通常）」または「テキストのみ（テキスト版互換）」を選択できます。\n'
            '- テキストのみでは、Excel/画像を自動除外し、Excel差分・VBA比較は行いません。\n'
            '- Excel比較用データ（値・数式 / 書式 / Obj）は保存します。VBA差分はスイッチON時のみ抽出します。\n'
            '- 実行後は「テキストコンフリクト確認」と「Excel差分・競合確認」から確認します。\n'
            '- デバッグ設定では、1ファイルまたは指定フォルダ配下だけを評価できます。\n'
            '- マージモード smart / conservative / c_changed_only を選択可能です。\n'
            '- 停止時は中間ファイル・生成途中データ・ログを保持します。\n\n'
            '運用メモ\n'
            '- テキスト版GUIの参照ボタン位置改善をExcel版にも反映しています。\n'
            '- 複数起動時は out_d と report_dir を分けてください。'
        )
        note = ttk.Label(
            p,
            text=note_text,
            justify='left',
            anchor='nw',
            foreground='#333333',
        )
        note.grid(row=16, column=0, columnspan=3, sticky='ew', padx=8, pady=(10, 20))

        # ウィンドウ幅・DPI倍率に合わせて折り返し幅を更新する。
        # Label の内容全体が scroll_frame の高さに含まれるため、外側スクロール領域も更新される。
        def _sync_input_note_wrap(event=None):
            width = getattr(event, 'width', 0) or p.winfo_width()
            note.configure(wraplength=max(480, width - 32))

        p.bind('<Configure>', _sync_input_note_wrap, add='+')
        p.after_idle(_sync_input_note_wrap)


    def _tri_combo(self, parent, row, label, var):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky='w', pady=6)
        combo = ttk.Combobox(parent, state='readonly', width=26, values=[label for label, _ in TRISTATE_LABELS])
        combo.grid(row=row, column=1, sticky='w', padx=8)
        combo.set(VALUE_TO_LABEL.get(var.get(), '継承'))
        def on_selected(_event=None): var.set(LABEL_TO_VALUE[combo.get()])
        combo.bind('<<ComboboxSelected>>', on_selected)
        def sync(*_):
            desired = VALUE_TO_LABEL.get(var.get(), '継承')
            if combo.get() != desired: combo.set(desired)
        var.trace_add('write', sync)

    def _winmerge(self, p):
        self._add(p, 0, 'WinMerge.exe', self.winmerge_exe, False)
        self._add(p, 1, 'WinMerge ini', self.winmerge_ini, False)

        ttk.Label(p, text='WinMerge自動切替サイズ').grid(row=2, column=0, sticky='w', pady=6)
        threshold_frame = ttk.Frame(p)
        threshold_frame.grid(row=2, column=1, columnspan=2, sticky='w', padx=8, pady=6)
        ttk.Spinbox(
            threshold_frame,
            textvariable=self.text_pair_winmerge_threshold_mib,
            from_=0.1,
            to=100.0,
            increment=0.1,
            width=10,
        ).pack(side='left')
        ttk.Label(
            threshold_frame,
            text='MiB  （A/B/Cのいずれかがこの値以上ならWinMerge。既定1.0）',
            foreground='#555555',
        ).pack(side='left', padx=(8, 0))

        ttk.Checkbutton(p, text='完了後に WinMerge を開く', variable=self.auto_open_winmerge).grid(row=3, column=1, sticky='w')

        result_frame = ttk.LabelFrame(p, text='実行結果の確認')
        result_frame.grid(row=4, column=0, columnspan=3, sticky='ew', pady=(12, 10))
        ttk.Button(
            result_frame,
            text='テキストコンフリクト確認',
            command=self.open_conflict_viewer,
        ).grid(row=0, column=0, padx=8, pady=8, sticky='w')
        ttk.Button(
            result_frame,
            text='Excel差分・競合確認',
            command=self.open_excel_viewer,
        ).grid(row=0, column=1, padx=8, pady=8, sticky='w')
        ttk.Button(
            result_frame,
            text='生成Dフォルダを開く',
            command=lambda: self.open_configured_folder(self.out_d, '生成Dフォルダ'),
        ).grid(row=0, column=2, padx=8, pady=8, sticky='w')
        ttk.Button(
            result_frame,
            text='レポートフォルダを開く',
            command=lambda: self.open_configured_folder(self.report_dir, 'レポートフォルダ'),
        ).grid(row=0, column=3, padx=8, pady=8, sticky='w')

        ttk.Label(
            result_frame,
            text='テキストの判断対象はテキストコンフリクト確認、Excelの判断対象はExcel差分・競合確認から開きます。',
            foreground='#555555',
        ).grid(row=1, column=0, columnspan=4, sticky='w', padx=8, pady=(0, 8))

        self._tri_combo(p, 8, '空白差分を無視', self.wm_ignore_space_mode)
        self._tri_combo(p, 5, '大文字小文字差分を無視', self.wm_ignore_case_mode)
        self._tri_combo(p, 6, '空行差分を無視', self.wm_ignore_blank_lines_mode)
        self._tri_combo(p, 7, '改行コード差分を無視', self.wm_ignore_eol_mode)
        help_text = tk.Text(p, height=8, wrap='word')
        help_text.grid(row=9, column=0, columnspan=3, sticky='nsew', pady=(12, 0))
        help_text.insert('1.0',
            'WinMerge 設定の優先順\n'
            '1. UI が「有効 / 無効」にされた項目\n'
            '2. WinMerge ini の元設定\n'
            '3. WinMerge の標準値\n\n'
            '「継承」を選ぶと .ini の値をそのまま使います。\n'
            '「有効 / 無効」を選ぶと、その実行だけ一時 ini を作って上書きします。')
        help_text.configure(state='disabled')


    def open_conflict_viewer_old(self):
        """
        D生成メインGUIから、コンフリクト専用ビューアを別画面で起動する。
        生成D本体とは切り離し、report_dir と WinMerge パスだけを引き渡す。
        """
        report_dir = self.report_dir.get().strip().strip('"')
        if not report_dir:
            messagebox.showwarning(
                'report_dir確認',
                'report_dir が指定されていません。\n\n先に入力タブで report_dir を指定してください。'
            )
            return

        report_path = Path(report_dir)
        if not report_path.exists():
            messagebox.showwarning(
                'report_dir確認',
                f'report_dir が存在しません。\n\n{report_path}'
            )
            return

        viewer_path = Path(__file__).with_name(CONFLICT_VIEWER)
        if not viewer_path.exists():
            messagebox.showerror(
                'コンフリクトビューア確認',
                f'{CONFLICT_VIEWER} が見つかりません。\n\n'
                f'以下のフォルダに conflict_viewer_v18_git3way_index_fix.py を置いてください。\n\n'
                f'{Path(__file__).parent}'
            )
            return

        py_exe = sys.executable
        # pythonw.exeで起動している場合も、そのまま使う。GUIなので問題なし。
        # ただし debug用途でpython.exeから起動している場合も別プロセスとして起動する。
        cmd = [
            py_exe,
            str(viewer_path),
            '--report-dir', str(report_path),
        ]

        winmerge = self.winmerge_exe.get().strip().strip('"')
        if winmerge:
            cmd += ['--winmerge', winmerge]

        try:
            subprocess.Popen(cmd, cwd=str(Path(__file__).parent))
            self._append('[ConflictViewer] 起動しました')
            self._append('  ' + shell_join(cmd))
        except Exception as e:
            messagebox.showerror('コンフリクトビューア起動エラー', str(e))

    def _excel_profile_default_name(self) -> str:
        """Excel版専用の設定ファイル名を返す。"""
        mode = (self.merge_mode.get() or 'smart').strip() or 'smart'
        if mode not in ('smart', 'c_changed_only'):
            mode = 'smart'
        return f'excel_UI_{mode}.json'

    def _normalize_excel_loaded_settings(self) -> None:
        """
        V28 Fix8B UI settings fix:
          Text版設定を誤って読み込んだ場合でも、Excel版GUIでは main 表示を
          merge_main_excel_release.py に戻す。
          exe版では main欄は実行に使わないが、画面表示と設定混在防止のため補正する。
        """
        try:
            main_text = (self.main_py.get() or '').replace('\\', '/').lower()
            if (not main_text) or ('merge_main_text_release.py' in main_text) or ('merge_main_text_release.exe' in main_text):
                self.main_py.set(str(Path(DEFAULT_MAIN).resolve()) if Path(DEFAULT_MAIN).exists() else DEFAULT_MAIN)
        except Exception:
            pass

    def _settings_dict(self) -> dict[str, Any]:
        return {
                'main_py': self.main_py.get(),
                'dir_a': self.dir_a.get(),
                'dir_b': self.dir_b.get(),
                'dir_c': self.dir_c.get(),
                'out_d': self.out_d.get(),
                'report_dir': self.report_dir.get(),
                'sample_d': self.sample_d.get(),

                'exclude_exts': self.exclude_exts.get(),
                'exclude_dirs': self.exclude_dirs.get(),

                # 旧GUI設定ファイルとの互換用にも同じ値を保存しておく
                'exclude_exts_a': self.exclude_exts.get(),
                'exclude_dirs_a': self.exclude_dirs.get(),
                'exclude_exts_b': self.exclude_exts.get(),
                'exclude_dirs_b': self.exclude_dirs.get(),
                'exclude_exts_c': self.exclude_exts.get(),
                'exclude_dirs_c': self.exclude_dirs.get(),

                'merge_mode': self.merge_mode.get(),
                # 旧GUI設定ファイルとの互換用にも保存しておく
                'text_merge_mode': self.merge_mode.get(),
                'winmerge_exe': self.winmerge_exe.get(),
                'winmerge_ini': self.winmerge_ini.get(),
                'text_pair_winmerge_threshold_mib': self.text_pair_winmerge_threshold_mib.get(),

                'auto_open_winmerge': bool(self.auto_open_winmerge.get()),
                'keep_temp': bool(self.keep_temp.get()),
                'autosave_enabled': bool(self.autosave_enabled.get()),
                'excel_vba_diff_enabled': bool(self.excel_vba_diff_enabled.get()),
                'excel_object_diff_mode': self.excel_object_diff_mode.get(),

                'wm_ignore_space_mode': self.wm_ignore_space_mode.get(),
                'wm_ignore_case_mode': self.wm_ignore_case_mode.get(),
                'wm_ignore_blank_lines_mode': self.wm_ignore_blank_lines_mode.get(),
                'wm_ignore_eol_mode': self.wm_ignore_eol_mode.get(),

                'debug_single_target': bool(self.debug_single_target_var.get()),
                'debug_target_rel': self.debug_target_rel_var.get(),
                'debug_folder_mode': bool(self.debug_folder_mode_var.get()),
                'debug_skip_post_mismatch': bool(self.debug_skip_post_mismatch_var.get()),
                'process_target_mode': self.process_target_mode.get(),

                'saved_at': time.strftime('%Y-%m-%d %H:%M:%S'),
                'gui_version': 'excel-v28-fix8b-ui-text-layout-aligned'
                
            }


    def open_conflict_viewer(self):
        """
        D生成メインGUIから、コンフリクト専用ビューアを別画面で起動する。

        Python実行時:
            conflict_viewer_text_release.py を python/pythonw で起動する。

        exe実行時:
            MergeToolGUI.exe と同じフォルダにある ConflictViewer.exe を起動する。
        """
        report_dir = self.report_dir.get().strip().strip('"')
        if not report_dir:
            messagebox.showwarning(
                'report_dir確認',
                'report_dir が指定されていません。\n\n先に入力タブで report_dir を指定してください。'
            )
            return

        report_path = Path(report_dir)
        if not report_path.exists():
            messagebox.showwarning(
                'report_dir確認',
                f'report_dir が存在しません。\n\n{report_path}'
            )
            return

        # ------------------------------------------------------------
        # exe実行時とPython実行時で、Viewerの探し方を分ける
        # ------------------------------------------------------------
        if getattr(sys, 'frozen', False):
            # PyInstaller exe実行時:
            # sys.executable = MergeToolGUI.exe
            # その隣にある ConflictViewer.exe を起動する
            app_dir = Path(sys.executable).resolve().parent
            viewer_path = app_dir / CONFLICT_VIEWER_EXE
            is_exe = True
        else:
            # Python実行時:
            # この .py と同じフォルダにある conflict_viewer_text_release.py を起動する
            app_dir = Path(__file__).resolve().parent
            viewer_path = next(
                (app_dir / name for name in TEXT_CONFLICT_VIEWER_PY_CANDIDATES if (app_dir / name).exists()),
                app_dir / TEXT_CONFLICT_VIEWER_PY_CANDIDATES[0],
            )
            is_exe = False

        if not viewer_path.exists():
            expected_name = CONFLICT_VIEWER_EXE if getattr(sys, 'frozen', False) else ' / '.join(TEXT_CONFLICT_VIEWER_PY_CANDIDATES)
            messagebox.showerror(
                'コンフリクトビューア確認',
                f'{expected_name} が見つかりません。\n\n'
                f'以下のフォルダに配置してください。\n\n'
                f'{app_dir}'
            )
            return

        # ------------------------------------------------------------
        # 起動コマンド作成
        # ------------------------------------------------------------
        if is_exe:
            cmd = [
                str(viewer_path),
                '--report-dir', str(report_path),
            ]
        else:
            cmd = [
                sys.executable,
                str(viewer_path),
                '--report-dir', str(report_path),
            ]

        winmerge = self.winmerge_exe.get().strip().strip('"')
        if winmerge:
            cmd += ['--winmerge', winmerge]

        try:
            subprocess.Popen(
                cmd,
                cwd=str(app_dir),
                shell=False,
            )
            self._append('[ConflictViewer] 起動しました')
            self._append('  ' + shell_join(cmd))
        except Exception as e:
            messagebox.showerror(
                'コンフリクトビューア起動エラー',
                f'ConflictViewer の起動に失敗しました。\n\n'
                f'{viewer_path}\n\n'
                f'{e}'
            )


    def open_excel_viewer(self):
        """
        生成済み report_dir を用いて、Excel差分・競合確認画面を起動する。
        Python実行中は excel_diff_viewer_release.py、exe版では ExcelDiffViewer.exe を使用する。
        """
        if self._is_text_only_compat_mode():
            messagebox.showinfo(
                'Excel差分・競合確認',
                '現在は「テキストのみ（テキスト版互換）」モードのため、Excel差分確認は使用しません。\n\n'
                'テキストの確認は「テキストコンフリクト確認」を使用してください。'
            )
            return

        report_dir = self.report_dir.get().strip().strip('"')
        if not report_dir:
            messagebox.showwarning('report_dir確認', 'report_dir が指定されていません。')
            return

        report_path = Path(report_dir)
        index_path = report_path / 'excel_compare_index.csv'
        if not report_path.exists():
            messagebox.showwarning('report_dir確認', f'report_dir が存在しません。\n\n{report_path}')
            return
        if not index_path.exists():
            messagebox.showwarning(
                'Excel差分・競合確認',
                'Excel比較一覧が見つかりません。\n\n'
                '先にExcelを含む差分実行を行ってください。\n\n'
                f'{index_path}'
            )
            return

        if getattr(sys, 'frozen', False):
            app_dir = Path(sys.executable).resolve().parent
            viewer_path = app_dir / EXCEL_VIEWER_EXE
            cmd = [str(viewer_path), '--report-dir', str(report_path)]
        else:
            app_dir = Path(__file__).resolve().parent
            viewer_path = app_dir / EXCEL_VIEWER_PY
            cmd = [sys.executable, str(viewer_path), '--report-dir', str(report_path)]

        if not viewer_path.exists():
            messagebox.showerror(
                'Excel差分・競合確認',
                f'{viewer_path.name} が見つかりません。\n\n配置フォルダ:\n{app_dir}'
            )
            return

        try:
            subprocess.Popen(cmd, cwd=str(app_dir), shell=False)
            self._append('[ExcelViewer] 起動しました')
            self._append('  ' + shell_join(cmd))
        except Exception as e:
            messagebox.showerror('Excel差分・競合確認 起動エラー', str(e))

    def open_configured_folder(self, var: tk.StringVar, label: str) -> None:
        """設定済みの生成Dまたはreport_dirをエクスプローラーで開く。"""
        value = var.get().strip().strip('"')
        if not value:
            messagebox.showwarning(label, f'{label} が指定されていません。')
            return
        path = Path(value)
        if not path.exists():
            messagebox.showwarning(label, f'{label} が存在しません。\n\n{path}')
            return
        try:
            if os.name == 'nt':
                os.startfile(str(path))
            else:
                subprocess.Popen(['xdg-open', str(path)])
        except Exception as e:
            messagebox.showerror(label, str(e))

    def _debug_path_from_a(self, selected_path: str, *, folder_mode: bool) -> None:
        """
        Aフォルダ内で選択したファイル/フォルダを、mainが受け取る相対パスへ変換する。
        """
        a_text = self.dir_a.get().strip().strip('"')
        if not a_text:
            messagebox.showwarning('Aフォルダ確認', '先に A フォルダを指定してください。')
            return
        try:
            a_root = Path(a_text).resolve()
            selected = Path(selected_path).resolve()
            rel = selected.relative_to(a_root).as_posix()
        except Exception:
            messagebox.showwarning(
                '対象選択',
                '選択対象は A フォルダ配下から選んでください。\n\n'
                f'Aフォルダ: {a_text}\n選択対象: {selected_path}'
            )
            return

        self.debug_single_target_var.set(True)
        self.debug_folder_mode_var.set(folder_mode)
        self.debug_target_rel_var.set(rel)
        self.on_debug_toggle()

    def select_debug_file_from_a(self) -> None:
        a_text = self.dir_a.get().strip().strip('"')
        if not a_text or not Path(a_text).exists():
            messagebox.showwarning('Aフォルダ確認', '先に存在する A フォルダを指定してください。')
            return
        selected = filedialog.askopenfilename(
            title='Aフォルダ内から評価対象ファイルを選択',
            initialdir=a_text,
            filetypes=[('Excel files', '*.xls *.xlsx *.xlsm *.xlsb'), ('All files', '*.*')],
        )
        if selected:
            self._debug_path_from_a(selected, folder_mode=False)

    def select_debug_folder_from_a(self) -> None:
        a_text = self.dir_a.get().strip().strip('"')
        if not a_text or not Path(a_text).exists():
            messagebox.showwarning('Aフォルダ確認', '先に存在する A フォルダを指定してください。')
            return
        selected = filedialog.askdirectory(
            title='Aフォルダ内から評価対象フォルダを選択',
            initialdir=a_text,
        )
        if selected:
            self._debug_path_from_a(selected, folder_mode=True)

    def _apply_settings(self, data: dict[str, Any]) -> None:
        self._loading_settings = True
        try:
            self.main_py.set(data.get('main_py', self.main_py.get()))
            self.dir_a.set(data.get('dir_a', ''))
            self.dir_b.set(data.get('dir_b', ''))
            self.dir_c.set(data.get('dir_c', ''))

            self.out_d.set(data.get('out_d', ''))
            self.report_dir.set(data.get('report_dir', ''))
            self.sample_d.set(data.get('sample_d', ''))

            # V28 Fix8B UI: A/B/C共通除外設定
            # 新設定 exclude_exts/exclude_dirs があればそれを使用。
            # 旧設定 exclude_exts_a/b/c, exclude_dirs_a/b/c の場合は、値を統合して共通欄へ反映する。
            if 'exclude_exts' in data:
                self.exclude_exts.set(data.get('exclude_exts', ''))
            else:
                ext_values = [
                    data.get('exclude_exts_a', ''),
                    data.get('exclude_exts_b', ''),
                    data.get('exclude_exts_c', ''),
                ]
                merged_exts = []
                for v in ext_values:
                    for part in str(v or '').split(','):
                        s = part.strip()
                        if s and s.lower() not in [x.lower() for x in merged_exts]:
                            merged_exts.append(s)
                self.exclude_exts.set(','.join(merged_exts))

            if 'exclude_dirs' in data:
                self.exclude_dirs.set(data.get('exclude_dirs', ''))
            else:
                dir_values = [
                    data.get('exclude_dirs_a', ''),
                    data.get('exclude_dirs_b', 'SDK' if not any(k.startswith('exclude_dirs_') for k in data.keys()) else ''),
                    data.get('exclude_dirs_c', ''),
                ]
                merged_dirs = []
                for v in dir_values:
                    for part in str(v or '').split(','):
                        s = part.strip()
                        if s and s.lower() not in [x.lower() for x in merged_dirs]:
                            merged_dirs.append(s)
                self.exclude_dirs.set(','.join(merged_dirs))

            self.merge_mode.set(data.get('merge_mode', data.get('text_merge_mode', 'smart')))
            self.winmerge_exe.set(data.get('winmerge_exe', ''))
            self.winmerge_ini.set(data.get('winmerge_ini', ''))
            self.text_pair_winmerge_threshold_mib.set(
                str(data.get('text_pair_winmerge_threshold_mib', '1.0'))
            )

            self.auto_open_winmerge.set(bool(data.get('auto_open_winmerge', False)))
            # Excel確認用の詳細データは統合UIでは必須のため、設定値にかかわらず常時ON。
            self.keep_temp.set(True)
            self.autosave_enabled.set(bool(data.get('autosave_enabled', True)))
            # 新規設定が無い既存設定ファイルでは、処理時間短縮を優先してOFFを初期値とする。
            self.excel_vba_diff_enabled.set(bool(data.get('excel_vba_diff_enabled', False)))
            self.excel_object_diff_mode.set(str(data.get('excel_object_diff_mode', 'add_delete_only') or 'add_delete_only'))

            self.wm_ignore_space_mode.set(data.get('wm_ignore_space_mode', 'inherit'))
            self.wm_ignore_case_mode.set(data.get('wm_ignore_case_mode', 'inherit'))
            self.wm_ignore_blank_lines_mode.set(data.get('wm_ignore_blank_lines_mode', 'inherit'))
            self.wm_ignore_eol_mode.set(data.get('wm_ignore_eol_mode', 'inherit'))

            self.debug_single_target_var.set(bool(data.get('debug_single_target', False)))
            self.debug_folder_mode_var.set(bool(data.get('debug_folder_mode', False)))
            self.debug_skip_post_mismatch_var.set(bool(data.get('debug_skip_post_mismatch', False)))
            loaded_process_mode = data.get('process_target_mode', 'excel')
            self.process_target_mode.set(loaded_process_mode if loaded_process_mode in {'excel', 'text'} else 'excel')
            self.debug_target_rel_var.set(
                data.get(
                    'debug_target_rel',
                    self.debug_target_rel_var.get() or 'QIQ/src/tdisp/mm_gamen/gbxxtb_tool.xls'
                )
            )

            if hasattr(self, 'debug_target_rel_entry'):
                self.on_debug_toggle()

        finally:
            self._loading_settings = False

    def _read_gui_state(self) -> dict[str, Any]:
        """Backport Fix28: 最後に使用した設定フォルダ等を永続領域から読む。"""
        path = getattr(self, 'gui_state_path', GUI_STATE_FILE)
        try:
            if not path.exists():
                return {}
            data = json.loads(path.read_text(encoding='utf-8'))
            return data if isinstance(data, dict) else {}
        except Exception:
            # GUI起動を妨げない。壊れたstateは既定値へフォールバック。
            return {}

    def _write_gui_state(self) -> None:
        """Backport Fix28: GUI固有stateを _MEI ではなく固定領域へ保存する。"""
        try:
            self.gui_state_path.parent.mkdir(parents=True, exist_ok=True)
            self.gui_state_path.write_text(
                json.dumps(self._gui_state, ensure_ascii=False, indent=2),
                encoding='utf-8'
            )
        except Exception:
            # 設定保存/読込本体を失敗させないため、state保存失敗は非致命扱い。
            pass

    def _remember_settings_dir(self, selected_path: Path) -> None:
        """保存/読込に成功した設定ファイルの親フォルダを次回用に記憶する。"""
        try:
            folder = selected_path if selected_path.is_dir() else selected_path.parent
            folder = folder.expanduser().resolve()
        except Exception:
            folder = selected_path.parent
        self._gui_state['last_settings_dir'] = str(folder)
        self._write_gui_state()

    def _settings_dialog_initial_dir(self) -> Path:
        """
        Backport Fix28の初期表示優先順位:
          1. 前回、設定保存/読込に成功したフォルダ
          2. 固定profilesフォルダ (%LOCALAPPDATA%\\MergeToolExcel\\profiles)
          3. 旧profilesフォルダ（開発互換）
        """
        last_dir = str(self._gui_state.get('last_settings_dir', '') or '').strip()
        if last_dir:
            p = Path(last_dir).expanduser()
            if p.exists() and p.is_dir():
                return p

        PROFILE_DIR.mkdir(parents=True, exist_ok=True)
        if any(PROFILE_DIR.glob('*.json')):
            return PROFILE_DIR

        for legacy in (LEGACY_EXCEL_PROFILE_DIR, LEGACY_PROFILE_DIR):
            try:
                if legacy.exists() and legacy.is_dir() and any(legacy.glob('*.json')):
                    return legacy
            except Exception:
                pass
        return PROFILE_DIR

    def _save_settings_to_path(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True); path.write_text(json.dumps(self._settings_dict(), ensure_ascii=False, indent=2), encoding='utf-8')

    def _load_settings_from_path(self, path: Path) -> bool:
        if not path.exists(): return False
        try: data = json.loads(path.read_text(encoding='utf-8'))
        except Exception as e:
            messagebox.showerror('設定読込エラー', f'設定ファイルを読めませんでした。\n{path}\n\n{e}'); return False
        self._apply_settings(data)
        self._normalize_excel_loaded_settings()
        return True

    def save_last_settings(self, silent: bool = True) -> None:
        try:
            self._save_settings_to_path(self.settings_path)
            if not silent: self.status.config(text=f'前回設定を保存: {self.settings_path.name}')
        except Exception as e:
            if not silent: messagebox.showerror('設定保存エラー', str(e))

    def load_last_settings(self, silent: bool = True) -> None:
        # Excel版は Text版と前回設定ファイルを分離する。
        # Backport Fix28: 永続領域を優先し、_MEI配下には依存しない。
        ok = self._load_settings_from_path(self.settings_path)

        # 開発実行等の互換用。永続設定がまだ無い場合のみ旧Excel設定を1回取り込む。
        if not ok and LEGACY_EXCEL_SETTINGS_FILE != self.settings_path:
            try:
                if LEGACY_EXCEL_SETTINGS_FILE.exists():
                    ok = self._load_settings_from_path(LEGACY_EXCEL_SETTINGS_FILE)
                    if ok:
                        self.save_last_settings(silent=True)
            except Exception:
                pass

        if ok and not silent:
            self.status.config(text=f'前回設定を読込: {self.settings_path.name}')
        elif (not ok) and (not silent):
            messagebox.showinfo('前回設定', f'Excel版の前回設定ファイルがありません。\n{self.settings_path}')

    def save_settings_dialog(self) -> None:
        initial_dir = self._settings_dialog_initial_dir()
        path = filedialog.asksaveasfilename(
            title='Excel版 設定保存',
            initialdir=str(initial_dir),
            initialfile=self._excel_profile_default_name(),
            defaultextension='.json',
            filetypes=[('JSON files', '*.json'), ('All files', '*.*')]
        )
        if not path: return
        selected = Path(path)
        self._normalize_excel_loaded_settings()
        self._save_settings_to_path(selected)
        self._remember_settings_dir(selected)
        self.save_last_settings(silent=True)
        self.status.config(text=f'設定保存: {selected.name}')

    def load_settings_dialog(self) -> None:
        initial_dir = self._settings_dialog_initial_dir()
        path = filedialog.askopenfilename(
            title='Excel版 設定読込',
            initialdir=str(initial_dir),
            filetypes=[('JSON files', '*.json'), ('All files', '*.*')]
        )
        if not path: return
        selected = Path(path)
        if selected.name.lower().startswith('text_ui_'):
            messagebox.showwarning(
                'Excel版設定確認',
                'Excel版では Text版設定ファイルは読み込めません。\n\n'
                f'選択ファイル: {selected.name}\n\n'
                'Excel版では excel_UI_smart.json / excel_UI_c_changed_only.json を使用してください。'
            )
            self.status.config(text=f'設定読込キャンセル: {selected.name}')
            return
        if self._load_settings_from_path(selected):
            self._remember_settings_dir(selected)
            self.save_last_settings(silent=True)
            self.status.config(text=f'設定読込: {selected.name}')

    def _bind_var_traces(self):
        for var in self._vars: var.trace_add('write', self._on_var_changed)

    def _on_var_changed(self, *_):
        if self._loading_settings or not self.autosave_enabled.get(): return
        if self._autosave_after_id: self.after_cancel(self._autosave_after_id)
        self._autosave_after_id = self.after(600, lambda: self.save_last_settings(silent=True))

    def suggest_outd(self):
        base = self.report_dir.get().strip() or self.dir_c.get().strip() or str(Path.cwd())
        root = Path(base).resolve().parent if Path(base).exists() else Path.cwd(); stamp = time.strftime('%Y%m%d_%H%M%S')
        candidate = root / f'generated_D_output_{stamp}_{self.instance_serial:02d}'; i = 1
        while candidate.exists(): candidate = root / f'generated_D_output_{stamp}_{self.instance_serial:02d}_{i:02d}'; i += 1
        self.out_d.set(str(candidate)); self.status.config(text='新規 out_d を提案しました')

    def open_new_window(self):
        try:
            env = os.environ.copy(); env.setdefault('PYTHONUTF8', '1'); env.setdefault('PYTHONIOENCODING', 'utf-8')
            subprocess.Popen([sys.executable, str(Path(__file__).resolve())], env=env); self.status.config(text='新規ウィンドウを起動しました')
        except Exception as e: messagebox.showerror('新規ウィンドウ起動エラー', str(e))

    def _dangerous_outd(self):
        if not self.out_d.get().strip(): return 'out_d 未入力'
        outd = Path(self.out_d.get()).resolve(); dangerous = {str(Path.cwd().resolve()), str(Path(__file__).resolve().parent), outd.anchor}
        for p in [self.dir_a.get(), self.dir_b.get(), self.dir_c.get(), self.report_dir.get()]:
            if p: dangerous.add(str(Path(p).resolve()))
        if str(outd) in dangerous: return f'危険な out_d です: {outd}'
        if not outd.exists():
            if not outd.parent.exists(): return f'out_d の親フォルダが存在しません: {outd.parent}'
            return ''
        if not outd.is_dir(): return f'out_d がフォルダではありません: {outd}'
        if (outd / MARKER).exists(): return ''
        if next(outd.iterdir(), None) is None: return ''
        return f'既存 out_d は非空フォルダで、{MARKER} がありません: {outd}'

    def _is_text_only_compat_mode(self) -> bool:
        """テキストのみ（テキスト版互換）モードかどうかを返す。"""
        try:
            return self.process_target_mode.get() == 'text'
        except Exception:
            return False

    def _merged_exclude_exts_for_current_mode(self) -> str:
        """
        GUI入力の除外拡張子に、処理対象モード別の自動除外を統合して返す。

        テキストのみ（テキスト版互換）では、入力ミスを避けるため、
        xls/xlsx/xlsm/png を自動除外する。
        """
        values = []
        try:
            raw = self.exclude_exts.get()
        except Exception:
            raw = ''
        for part in str(raw or '').split(','):
            s = part.strip()
            if s and s.lower() not in [x.lower() for x in values]:
                values.append(s)

        if self._is_text_only_compat_mode():
            for s in ['xls', 'xlsx', 'xlsm', 'png']:
                if s.lower() not in [x.lower() for x in values]:
                    values.append(s)

        return ','.join(values)

    def _process_target_label(self) -> str:
        return 'テキストのみ（テキスト版互換）' if self._is_text_only_compat_mode() else 'テキスト＋Excel（通常）'

    def build_cmd(self):
        """
        D生成メイン処理の起動コマンドを作成する。

        Python実行時:
            python -X utf8 merge_main_excel_release.py ... で起動する。

        exe実行時:
            MergeToolGUI.exe 自身ではなく、同じフォルダにある
            merge_main_excel_release.exe を起動する。

        重要:
            exe実行時の sys.executable は Python ではなく GUI exe 自身を指すため、
            そのまま sys.executable を使うと GUI がもう一つ起動してしまう。
        """
        text_only_mode = self._is_text_only_compat_mode()

        common_args = [
            '--dir-a', self.dir_a.get().strip(),
            '--dir-b', self.dir_b.get().strip(),
            '--dir-c', self.dir_c.get().strip(),
            '--out-d', self.out_d.get().strip(),
            '--report-dir', self.report_dir.get().strip(),
            '--merge-base', 'c',
            '--diff-source', 'a_to_b',
            '--content-scope', 'text' if text_only_mode else 'text-binary-excel',
            '--generate-pair-html',
            '--keep-temp',
        ]

        if not text_only_mode:
            # Excel差分・競合確認に必要な詳細データを生成する。
            # VBA差分確認は時間がかかるため、GUIスイッチでON/OFFする。
            excel_vba_mode = 'export_text' if bool(self.excel_vba_diff_enabled.get()) else 'off'
            excel_object_mode = (self.excel_object_diff_mode.get() or 'add_delete_only').strip()
            if excel_object_mode not in ('off', 'add_delete_only', 'full'):
                excel_object_mode = 'add_delete_only'
            common_args += [
                '--excel-extract-objects',
                '--excel-object-mode', 'slow',
                '--excel-object-diff-mode', excel_object_mode,
                '--excel-vba-diff-mode', excel_vba_mode,
            ]

        common_args += [
            '--merge-mode', self.merge_mode.get(),
            '--wm-ignore-space-mode', self.wm_ignore_space_mode.get(),
            '--wm-ignore-case-mode', self.wm_ignore_case_mode.get(),
            '--wm-ignore-blank-lines-mode', self.wm_ignore_blank_lines_mode.get(),
            '--wm-ignore-eol-mode', self.wm_ignore_eol_mode.get(),
        ]

        # exe実行時とPython実行時で、メイン処理の起動方法を分ける
        if getattr(sys, 'frozen', False):
            app_dir = Path(sys.executable).resolve().parent
            main_exe = app_dir / MAIN_EXE

            if not main_exe.exists():
                raise FileNotFoundError(
                    f'D生成メインEXEが見つかりません。\n\n'
                    f'{main_exe}\n\n'
                    f'releaseフォルダ内に {MAIN_EXE} があるか確認してください。'
                )

            cmd = [str(main_exe)] + common_args
        else:
            cmd = [
                sys.executable,
                '-X',
                'utf8',
                self.main_py.get().strip(),
            ] + common_args

        # V28 Fix8B UI: A/B/C共通除外設定
        # main側の共通引数 --exclude-exts / --exclude-dirs を使用する。
        merged_exclude_exts = self._merged_exclude_exts_for_current_mode()
        if merged_exclude_exts.strip():
            cmd += ['--exclude-exts', merged_exclude_exts.strip()]
        if self.exclude_dirs.get().strip():
            cmd += ['--exclude-dirs', self.exclude_dirs.get().strip()]

        # デバッグモード
        if self.debug_single_target_var.get():
            rel = self.debug_target_rel_var.get().strip()
            if rel:
                cmd.append('--debug-single-target')

                if hasattr(self, 'debug_folder_mode_var') and self.debug_folder_mode_var.get():
                    cmd += ['--debug-target-prefix', rel]
                else:
                    cmd += ['--debug-target-rel', rel]

        if self.sample_d.get().strip():
            cmd += ['--sample-d', self.sample_d.get().strip()]
        if self.winmerge_exe.get().strip():
            cmd += ['--winmerge-exe', self.winmerge_exe.get().strip()]
        if self.winmerge_ini.get().strip():
            cmd += ['--winmerge-ini', self.winmerge_ini.get().strip()]
        cmd += [
            '--text-pair-winmerge-threshold-mib',
            self.text_pair_winmerge_threshold_mib.get().strip() or '1.0',
        ]
        if self.auto_open_winmerge.get():
            cmd += ['--open-winmerge']
        # Excelを含む統合実行では --keep-temp は common_args で常時指定済み。
        if self.debug_single_target_var.get() and self.debug_skip_post_mismatch_var.get():
            cmd += ['--no-post-mismatch-check']

        return cmd

    def _on_notebook_tab_changed(self, _event=None):
        """
        タブを直接クリックして「3. 実行前確認」を開いた場合にも、
        実行前確認内容を自動更新する。
        """
        try:
            selected = self.nb.select()
            if selected == str(self.t3):
                self.refresh_confirm()
                self.status.config(text='実行前確認を表示')
        except Exception:
            pass


    def open_confirm_tab(self):
        self.refresh_confirm()
        self.nb.select(self.t3)
        self.status.config(text='実行前確認を表示')


    def refresh_confirm(self):
        lines = [
            f'main        : {self.main_py.get()}',
            f'A           : {self.dir_a.get()}',
            f'B           : {self.dir_b.get()}',
            f'C           : {self.dir_c.get()}',
            f'out_d       : {self.out_d.get()}',
            f'report_dir  : {self.report_dir.get()}',
            f'sample_d    : {self.sample_d.get()}',
            '',
            f'process target: {self._process_target_label()}',
            f'excl common ext : {self._merged_exclude_exts_for_current_mode()}',
            f'excl common dir : {self.exclude_dirs.get()}',
            '',
            f'merge mode  : {self.merge_mode.get()}',
            f'content     : {"text（テキスト版互換）" if self._is_text_only_compat_mode() else "text-binary-excel（テキスト + Excel 一気通貫）"}',
            f'excel detail: {"OFF（テキスト版互換）" if self._is_text_only_compat_mode() else "HTML / Obj(slow COM) = ON"}',
            f'excel VBA diff: {"OFF（VBA差分は検出対象外）" if (self._is_text_only_compat_mode() or not self.excel_vba_diff_enabled.get()) else "ON（VBA全文抽出あり）"}',
            f'excel Object diff: {"OFF（Object差分は検出対象外）" if self._is_text_only_compat_mode() or self.excel_object_diff_mode.get() == "off" else ("追加/削除のみ" if self.excel_object_diff_mode.get() == "add_delete_only" else "FULL（全Object差分）")}',
            f'keep temp   : True',
            f'auto open WM: {self.auto_open_winmerge.get()}',
            f'WM threshold: {self.text_pair_winmerge_threshold_mib.get()} MiB',
            f'debug mode  : {self.debug_single_target_var.get()}',
            f'target scope mode: {getattr(self, "debug_folder_mode_var", tk.BooleanVar(value=False)).get()}',
            f'debug rel   : {self.debug_target_rel_var.get()}',
            f'skip post   : {self.debug_skip_post_mismatch_var.get()}',
        ]
        self.confirm.delete('1.0', tk.END)
        self.confirm.insert('1.0', '\n'.join(lines))

    def _safe_remove_generated_dir(self, path_str: str, *, label: str, allow_empty_without_marker: bool = True):
        """
        生成物フォルダを安全に削除する。
        - MARKER がある場合のみ削除可
        - ただし空フォルダは allow_empty_without_marker=True なら削除可
        """
        path_str = (path_str or '').strip()
        if not path_str:
            return True, ''

        p = Path(path_str)
        if not p.exists():
            return True, ''

        if not p.is_dir():
            return False, f'{label} がフォルダではありません: {p}'

        marker = p / MARKER
        if marker.exists():
            safe_rmtree_generated(p)
            return True, f'{label} を削除しました: {p}'

        if allow_empty_without_marker:
            try:
                if not any(p.iterdir()):
                    safe_rmtree_generated(p)
                    return True, f'{label} を削除しました(空フォルダ): {p}'
            except Exception:
                pass

        return False, f'{label} を削除できません: {p} ({MARKER} が無い既存非空フォルダ)'
    

    def _cleanup_before_run(self) -> bool:
        """
        実行前に out_d / report_dir を掃除する。
        """
        ok, msg = self._safe_remove_generated_dir(
            self.out_d.get(),
            label='out_d',
            allow_empty_without_marker=True,
        )
        if not ok:
            messagebox.showerror('クリーンアップ失敗', msg)
            return False
        if msg:
            self._append(msg)

        ok, msg = self._safe_remove_generated_dir(
            self.report_dir.get(),
            label='report_dir',
            allow_empty_without_marker=True,
        )
        if not ok:
            messagebox.showerror('クリーンアップ失敗', msg)
            return False
        if msg:
            self._append(msg)

        return True

    def _cleanup_after_stop(self) -> None:
        """
        停止後の後処理。

        以前は停止後に out_d / report_dir を削除していたが、
        要件に合わせて、停止時は中間ファイル・生成途中D・ログを残す。
        次回実行開始時の「実行前クリーン」で安全に削除する。
        """
        self._append('[STOP] 停止後クリーンアップは実施しません。')
        self._append('[STOP] 調査用に生成途中データ・中間ファイル・ログを残します。')
        if self.out_d.get().strip():
            self._append(f'[STOP] out_d      : {self.out_d.get().strip()}')
        if self.report_dir.get().strip():
            self._append(f'[STOP] report_dir : {self.report_dir.get().strip()}')

    def _reset_run_log_capture(self) -> None:
        """1回の実行ログ自動保存状態を初期化する。"""
        self._run_log_path = None
        self._run_log_final_path = None
        self._run_log_temp_path = None
        self._run_log_buffer = []
        self._capture_run_log = True

    def _start_run_log_file(self) -> None:
        """
        実行中ログの一時保存を開始する。

        重要:
          main 側は起動直後に report_dir を安全初期化する。
          その前に GUI が report_dir/run_logs を作ると、report_dir が
          「.generated_d_marker が無い非空フォルダ」になり、main 側の
          誤削除防止チェックで停止する。

        そのため、実行中はOS一時フォルダへ保存し、main終了後に
        report_dir/run_logs/merge_run_YYYYMMDD_HHMMSS.log へコピーする。
        """
        report_text = self.report_dir.get().strip()
        if not report_text:
            self._append('[LOG] report_dir が未指定のため、実行ログの自動保存は行いません。')
            return

        try:
            stamp = time.strftime('%Y%m%d_%H%M%S')
            temp_dir = Path(tempfile.gettempdir()) / 'merge_tool_excel_run_logs'
            temp_dir.mkdir(parents=True, exist_ok=True)
            self._run_log_temp_path = temp_dir / f'merge_run_{stamp}_{os.getpid()}.log'
            self._run_log_final_path = Path(report_text) / 'run_logs' / f'merge_run_{stamp}.log'
            self._run_log_path = self._run_log_temp_path

            buffered = list(getattr(self, '_run_log_buffer', []) or [])
            with self._run_log_path.open('w', encoding='utf-8', newline='') as f:
                for line in buffered:
                    f.write(line + '\n')

            # 以降は一時ログへ直接追記するので、二重書き込み防止のためバッファを空にする。
            self._run_log_buffer = []
            self._append(f'[LOG] 実行ログ一時保存: {self._run_log_path}')
            self._append(f'[LOG] 実行完了後に保存予定: {self._run_log_final_path}')
        except Exception as e:
            self._run_log_path = None
            self._append(f'[WARN] 実行ログ自動保存の開始に失敗しました: {e}')

    def _finalize_run_log_file(self) -> None:
        """一時ログを report_dir/run_logs へコピーして保存完了にする。"""
        src = getattr(self, '_run_log_path', None)
        final_path = getattr(self, '_run_log_final_path', None)
        if not src or not final_path:
            return

        try:
            src = Path(src)
            final_path = Path(final_path)
            final_path.parent.mkdir(parents=True, exist_ok=True)

            # 保存完了メッセージ自身も最終ログに含めるため、先に一時ログへ追記する。
            done_line = f'[LOG] 実行ログ保存完了: {final_path}'
            try:
                with src.open('a', encoding='utf-8', newline='') as f:
                    f.write(done_line + '\n')
            except Exception:
                pass

            shutil.copy2(src, final_path)
            self._run_log_path = final_path
            self._append(done_line)
        except Exception as e:
            self._append(f'[WARN] 実行ログの最終保存に失敗しました: {e}')

    def _write_run_log_line(self, s: str) -> None:
        """GUIログ欄へ出した1行を実行ログファイルにも保存する。"""
        if not getattr(self, '_capture_run_log', False):
            return

        line = s or ''
        path = getattr(self, '_run_log_path', None)
        if path is None:
            self._run_log_buffer.append(line)
            return

        try:
            with Path(path).open('a', encoding='utf-8', newline='') as f:
                f.write(line + '\n')
        except Exception:
            # ログ保存失敗でGUI表示や本処理を止めない。
            pass

    def _validate_text_pair_threshold_and_winmerge(self) -> bool:
        """GUIのしきい値とWinMergeパスを実行前に確認する。"""
        raw = (self.text_pair_winmerge_threshold_mib.get() or '').strip()
        try:
            value = float(raw)
        except ValueError:
            messagebox.showerror(
                'WinMerge自動切替サイズ',
                'WinMerge自動切替サイズには数値を入力してください。\n\n例: 0.5 / 1 / 2',
            )
            return False

        if value != value or value <= 0 or value > 100:
            messagebox.showerror(
                'WinMerge自動切替サイズ',
                'WinMerge自動切替サイズは0より大きく100以下の値を指定してください。',
            )
            return False

        self.text_pair_winmerge_threshold_mib.set(f'{value:g}')

        configured = (self.winmerge_exe.get() or '').strip().strip('"')
        if not configured:
            return messagebox.askyesno(
                'WinMerge未設定',
                'WinMerge実行ファイルが設定されていません。\n\n'
                'このまま続行すると、ファイルサイズに関係なくPython内部HTMLで差分を生成します。\n'
                '大きなテキストでは非常に長い時間がかかる可能性があります。\n\n'
                'Pythonで続行しますか？',
                default='no',
            )

        try:
            valid = Path(configured).is_file()
        except OSError:
            valid = False

        if not valid:
            return messagebox.askyesno(
                'WinMergeパス不正',
                '指定されたWinMerge実行ファイルを確認できません。\n\n'
                f'{configured}\n\n'
                'このまま続行すると、ファイルサイズに関係なくPython内部HTMLで差分を生成します。\n'
                '大きなテキストでは非常に長い時間がかかる可能性があります。\n\n'
                'Pythonで続行しますか？',
                default='no',
            )

        return True

    def run(self):
        warn = self._dangerous_outd()
        if warn:
            self.refresh_confirm()
            messagebox.showerror('out_d NG', warn)
            return

        # デバッグモード時は、対象相対パスが必須
        if self.debug_single_target_var.get() and not self.debug_target_rel_var.get().strip():
            messagebox.showwarning(
                '入力不足',
                'デバッグモードでは「対象相対パス / 対象スコープ名」を入力してください。'
            )
            return

        if not self._validate_text_pair_threshold_and_winmerge():
            return

        self.stop_requested = False
        cmd = self.build_cmd()
        if getattr(sys, 'frozen', False):
            # exe実行時は GUI exe / main exe / viewer exe が同じreleaseフォルダにある想定
            cwd = str(Path(sys.executable).resolve().parent)
        else:
            cwd = str(Path(self.main_py.get()).resolve().parent)

        self.save_last_settings(silent=True)
        self.start_time = time.time()
        self._reset_run_log_capture()
        self.log.delete('1.0', tk.END)
        if hasattr(self, 'progress'):
            self.progress.configure(maximum=100)
            self.progress['value'] = 0
        if hasattr(self, 'progress_label'):
            self.progress_label.config(text='0%')

        self._append(f'{APP_TITLE_BASE} 実行開始')
        self._append('=' * 70)
        self._append(f'command: {shell_join(cmd)}')
        self._append(f'cwd    : {cwd}')
        self._append('実行前クリーンアップを開始します。')

        # 実行前クリーン
        if not self._cleanup_before_run():
            self.status.config(text='クリーンアップ失敗')
            return

        self._start_run_log_file()
        self._append('')
        self.nb.select(self.t4)
        self.status.config(text='実行中')

        def worker():
            try:
                env = os.environ.copy()
                env.setdefault('PYTHONUTF8', '1')
                env.setdefault('PYTHONIOENCODING', 'utf-8')

                creationflags = 0
                if os.name == 'nt':
                    # Backport Fix27: 停止ボタンでmainプロセスツリーを確実に終了できるよう、
                    # Windowsでは独立したプロセスグループで起動する。
                    creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
                    creationflags |= getattr(subprocess, 'CREATE_NEW_PROCESS_GROUP', 0)

                self.proc = subprocess.Popen(
                    cmd,
                    cwd=cwd,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    text=False,
                    env=env,
                    creationflags=creationflags,
                )

                assert self.proc.stdout is not None

                for raw in iter(self.proc.stdout.readline, b''):
                    self.q.put(decode_best_effort(raw).rstrip('\r\n'))

                rc = self.proc.wait()
                self.q.put(f'終了コード: {rc}')
                self.q.put(f'実行時間  : {time.time() - self.start_time:.2f} 秒')
                self.q.put('__DONE__')

            except Exception as e:
                self.q.put(f'実行エラー: {e}')
                self.q.put('__DONE__')

            finally:
                self.proc = None

        self.worker = threading.Thread(target=worker, daemon=True)
        self.worker.start()

    def _force_stop_main_process_tree(self) -> bool:
        """
        Backport Fix27: 実行中の merge_main プロセスを停止する。

        Windowsでは subprocess.terminate() だけでは PyInstaller exe / Excel COM / WinMerge
        絡みの処理中に止まり切らないことがあるため、taskkill /T /F でプロセスツリーごと
        停止する。停止後も out_d / report_dir / _runtime_temp / run log は削除しない。
        """
        proc = getattr(self, 'proc', None)
        if proc is None:
            return False
        if proc.poll() is not None:
            return False

        pid = getattr(proc, 'pid', None)
        if not pid:
            return False

        if os.name == 'nt':
            try:
                self._append(f'[STOP] mainプロセスを強制停止します: pid={pid}')
                flags = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
                completed = subprocess.run(
                    ['taskkill', '/PID', str(pid), '/T', '/F'],
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    text=True,
                    encoding='cp932',
                    errors='replace',
                    creationflags=flags,
                )
                out = (completed.stdout or '').strip()
                if out:
                    for line in out.splitlines():
                        self._append(f'[STOP] taskkill: {line}')
                self._append(f'[STOP] taskkill returncode={completed.returncode}')

                try:
                    proc.wait(timeout=10)
                except subprocess.TimeoutExpired:
                    self._append('[STOP] taskkill後も終了しないため、process.kill()を実行します。')
                    try:
                        proc.kill()
                    except Exception as e:
                        self._append(f'[STOP] process.kill()失敗: {e}')
                return True
            except Exception as e:
                self._append(f'[STOP] taskkillによる停止に失敗しました: {e}')
                try:
                    proc.kill()
                    self._append('[STOP] process.kill()を実行しました。')
                    return True
                except Exception as e2:
                    self._append(f'[STOP] process.kill()にも失敗しました: {e2}')
                    return False

        # Windows以外のフォールバック
        try:
            self._append(f'[STOP] mainプロセスへterminateを送信します: pid={pid}')
            proc.terminate()
            try:
                proc.wait(timeout=10)
            except subprocess.TimeoutExpired:
                self._append('[STOP] terminate後も終了しないため、process.kill()を実行します。')
                proc.kill()
            return True
        except Exception as e:
            self._append(f'[STOP] 停止処理に失敗しました: {e}')
            return False

    def stop(self):
        self.stop_requested = True

        if self.proc and self.proc.poll() is None:
            stopped = self._force_stop_main_process_tree()
            if stopped:
                self._append('停止要求を送信しました。中間ファイル・生成途中データ・ログは削除せず残します。')
                self._append('[STOP] 停止後にEXCEL.EXEやWinMergeU.exeが残る場合は、手動で終了してください。')
                self.status.config(text='停止要求中')
            else:
                self._append('停止要求を送信しましたが、mainプロセスを停止できませんでした。タスクマネージャーで確認してください。')
                self.status.config(text='停止失敗')
        else:
            self._append('実行中プロセスはありません。中間ファイル・生成途中データ・ログは削除しません。')
            self._cleanup_after_stop()
            self.status.config(text='停止済み')

    def _handle_progress_message(self, msg: str) -> None:
        """main側の [PROGRESS] ログからUI進捗バーを更新する。"""
        # 形式例:
        # [PROGRESS] 120/1519 (7.90%) HMI/xxx.cpp
        # [PROGRESS] 対象 120/1519 (7.90%) HMI/xxx.cpp
        # [PROGRESS] target files=1519 raw_candidates=4052  は総数通知のみなので無視する
        if not msg.startswith('[PROGRESS]'):
            return

        # [PROGRESS] の後に「対象」などの文字が入っても拾えるようにする。
        m = re.search(r'\[PROGRESS\]\s+(?:[^0-9\r\n]+\s+)?(\d+)\s*/\s*(\d+)', msg)
        if not m:
            return

        current = int(m.group(1))
        total = int(m.group(2))
        if total <= 0:
            return

        percent = current / total * 100.0

        if hasattr(self, 'progress'):
            self.progress.configure(maximum=total)
            self.progress['value'] = current

        if hasattr(self, 'progress_label'):
            self.progress_label.config(text=f'{percent:.1f}%  ({current}/{total})')


    def _poll(self):
        try:
            while True:
                msg = self.q.get_nowait()

                if msg == '__DONE__':
                    if self.stop_requested:
                        self._append('停止要求を検知しました。生成途中データ・中間ファイル・ログは削除せず残します。')
                        self._cleanup_after_stop()
                        self.status.config(text='停止済み')
                    else:
                        if hasattr(self, 'progress'):
                            self.progress['value'] = self.progress['maximum']
                        if hasattr(self, 'progress_label'):
                            self.progress_label.config(text='100%')
                        self.status.config(text='完了')

                    self._finalize_run_log_file()
                    self.save_last_settings(silent=True)
                else:
                    self._handle_progress_message(msg)
                    self._append(msg)

        except queue.Empty:
            pass

        self.after(150, self._poll)


    def _append(self, s: str):
        msg = (s or '').strip()

        # WinMerge が「同一ファイル」と判定した時の標準出力はログに出さない
        if msg.startswith('WinMerge:') and '選択されたファイルは同一です' in msg:
            return

        self.log.insert(tk.END, s + '\n')
        self.log.see(tk.END)
        self._write_run_log_line(s)
    def on_close(self): self.save_last_settings(silent=True); self.destroy()

    def on_debug_toggle(self):
        """
        デバッグモードON/OFF時に、対象相対パス入力欄を有効/無効化する
        """
        if self.debug_single_target_var.get():
            self.debug_target_rel_entry.config(state='normal')
        else:
            self.debug_target_rel_entry.config(state='disabled')
            self.debug_folder_mode_var.set(False)
            self.debug_skip_post_mismatch_var.set(False)

if __name__ == '__main__':
    App().mainloop()

