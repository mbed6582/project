# -*- coding: utf-8 -*-
"""
conflict_viewer_v1.py

コンフリクト専用ビューア。

目的:
  D生成メインGUIから分離し、D生成後に残った CHECK_CONFLICT を
  お客様PDFに近い専用画面で確認・編集する。

主な機能:
  - report_dir 内の generated_d_rule_check.csv / conflict_report.csv を読み込む
  - 左ペインにコンフリクト一覧
  - 右上に 生成Dの直接編集エディタ
  - 右下に .patch ビューア
  - patch方向: A→B / A→C / C→D / D→B
  - context数指定
  - 前へ/次へで patch hunk / D側候補行へジャンプ
  - D保存、確認済み✓管理、確認ログ出力
  - WinMerge 3-way C/D/B, A/C/B 起動

注意:
  このツールはD生成本体ではありません。
  D生成済み report_dir と D_path を使って、手動コンフリクト解決を支援します。
"""

from __future__ import annotations

import argparse
import csv
import difflib
import hashlib
import os
import re
import subprocess
import sys
import tempfile
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# >>> PATCH_GIT_MARKER_CHECKBOX_V3_BEGIN
# Git 3-way 候補保存時のコンフリクトマーカー除去 ON/OFF 追加
# 対象は report/_git3way_candidates 配下のみ。生成D本体には触らない。
def _cv_git_marker_patch_strip_conflict_markers_in_file(path):
    """Git conflict marker 行だけを削除する。本文は残す。"""
    try:
        from pathlib import Path as _Path
        p = _Path(path)
        if not p.is_file():
            return 0
        try:
            data = p.read_text(encoding="utf-8")
            enc = "utf-8"
        except UnicodeDecodeError:
            data = p.read_text(encoding="cp932", errors="replace")
            enc = "cp932"
        lines = data.splitlines(keepends=True)
        out = []
        removed = 0
        for line in lines:
            s = line.lstrip()
            if s.startswith("<<<<<<<") or s.startswith("=======") or s.startswith(">>>>>>>"):
                removed += 1
                continue
            out.append(line)
        if removed:
            p.write_text("".join(out), encoding=enc, errors="replace")
        return removed
    except Exception:
        return 0


def _cv_git_marker_patch_is_marker_strip_enabled(self):
    """チェック状態を取得。未作成時はOFF。"""
    try:
        v = getattr(self, "git_marker_strip_var", None)
        if v is None:
            return False
        return bool(v.get())
    except Exception:
        return False


def _cv_git_marker_patch_find_report_dir(self):
    """report_dir を可能な限り推定。"""
    candidates = []
    for name in (
        "report_dir", "report_dir_path", "current_report_dir", "report_path",
        "report_dir_var", "report_var", "report_entry_var"
    ):
        if hasattr(self, name):
            try:
                obj = getattr(self, name)
                if hasattr(obj, "get"):
                    candidates.append(obj.get())
                else:
                    candidates.append(obj)
            except Exception:
                pass
    # Entry ウィジェットらしきものも拾う
    for name in dir(self):
        if "report" in name.lower():
            try:
                obj = getattr(self, name)
                if hasattr(obj, "get"):
                    val = obj.get()
                    if isinstance(val, str):
                        candidates.append(val)
            except Exception:
                pass
    from pathlib import Path as _Path
    for c in candidates:
        try:
            if not c:
                continue
            p = _Path(str(c).strip())
            if p.exists() and p.is_dir():
                return p
        except Exception:
            pass
    return None


def _cv_git_marker_patch_strip_candidates_if_enabled(self):
    """チェックONなら _git3way_candidates 配下のマーカー行を削除。"""
    if not _cv_git_marker_patch_is_marker_strip_enabled(self):
        return
    try:
        from pathlib import Path as _Path
        report = _cv_git_marker_patch_find_report_dir(self)
        if report is None:
            return
        cand = report / "_git3way_candidates"
        if not cand.exists():
            return
        removed_total = 0
        file_count = 0
        for p in cand.rglob("*"):
            if not p.is_file():
                continue
            # バイナリっぽいものは対象外
            if p.suffix.lower() in {".exe", ".dll", ".lib", ".zip", ".png", ".jpg", ".jpeg", ".gif", ".xls", ".xlsx", ".xlsm"}:
                continue
            n = _cv_git_marker_patch_strip_conflict_markers_in_file(p)
            if n:
                removed_total += n
                file_count += 1
        try:
            if hasattr(self, "_append_log"):
                self._append_log(f"[Git 3way候補] コンパイル用にGitマーカー除去: files={file_count}, removed_lines={removed_total}\n")
            elif hasattr(self, "log_text"):
                self.log_text.insert("end", f"[Git 3way候補] コンパイル用にGitマーカー除去: files={file_count}, removed_lines={removed_total}\n")
        except Exception:
            pass
    except Exception:
        pass


def _cv_git_marker_patch_add_checkbox(self):
    """ConflictViewer UI にチェックボックスを追加。見つからない場合も左側へ強制配置。"""
    try:
        import tkinter as tk
        from tkinter import ttk
    except Exception:
        return
    try:
        if hasattr(self, "git_marker_strip_var"):
            return
        self.git_marker_strip_var = tk.BooleanVar(value=False)

        text = "コンパイル用にGitマーカー除去"
        cb = None

        # まず「Git 3way候補」付近の Frame / LabelFrame を探す
        roots = []
        for name in dir(self):
            try:
                obj = getattr(self, name)
                if hasattr(obj, "winfo_children"):
                    roots.append(obj)
            except Exception:
                pass

        target_parent = None
        for root in roots:
            try:
                klass = root.winfo_class().lower()
                label_text = ""
                try:
                    label_text = str(root.cget("text"))
                except Exception:
                    pass
                name_text = str(root)
                joined = (klass + " " + label_text + " " + name_text).lower()
                if "git" in joined or "3way" in joined or "3-way" in joined:
                    target_parent = root
                    break
            except Exception:
                pass

        # 次に、左側の既存ボタン近辺に置くための候補を探す
        if target_parent is None:
            for root in roots:
                try:
                    # 子要素に C/D/B, A/C/B, D/C などのWinMerge補助ボタンがあれば左パネルと推定
                    child_texts = []
                    for ch in root.winfo_children():
                        try:
                            child_texts.append(str(ch.cget("text")))
                        except Exception:
                            pass
                    joined = " ".join(child_texts)
                    if "D/C" in joined or "A/C/B" in joined or "D/B" in joined or "Git" in joined:
                        target_parent = root
                        break
                except Exception:
                    pass

        # それでもダメなら root/master に置く
        if target_parent is None:
            target_parent = getattr(self, "root", None) or getattr(self, "master", None)
        if target_parent is None:
            return

        try:
            cb = ttk.Checkbutton(target_parent, text=text, variable=self.git_marker_strip_var)
        except Exception:
            cb = tk.Checkbutton(target_parent, text=text, variable=self.git_marker_strip_var)

        # grid / pack のどちらでも置けるようにする
        try:
            info = target_parent.grid_size()
            row = info[1] if isinstance(info, tuple) else 99
            cb.grid(row=row, column=0, columnspan=4, sticky="w", padx=6, pady=(4, 2))
        except Exception:
            try:
                cb.pack(anchor="w", padx=6, pady=(4, 2))
            except Exception:
                try:
                    cb.place(x=8, y=8)
                except Exception:
                    pass
        self.git_marker_strip_checkbox = cb
    except Exception:
        pass
# <<< PATCH_GIT_MARKER_CHECKBOX_V3_END





# <<< PATCH_GIT_MARKER_CHECKBOX_V6_HOOK_SAVE_START
#def # _cv_git_marker_patch_wrap_git_candidate_methods(self)  # disabled by V8 per-file patch:
    """Git 3way候補作成後に、チェックONなら _git3way_candidates のマーカー行を除去する。

    V5まではチェックボックス表示までは成功していたが、候補保存処理後の除去フックが
    呼ばれていない環境があったため、Git候補系メソッドを実行後フックする。
    """
    try:
        if getattr(self, "_git_marker_strip_methods_wrapped", False):
            return
        self._git_marker_strip_methods_wrapped = True

        import types

        def should_wrap(name, func):
            low = str(name).lower()
            if "patch" in low or "strip" in low or "marker" in low:
                return False
            # Git候補作成・保存系のメソッドを広めに拾う
            if "git" in low and ("candidate" in low or "candidates" in low or "3way" in low or "3_way" in low):
                return True
            if "candidate" in low and ("save" in low or "create" in low or "make" in low):
                return True
            return False

        wrapped_count = 0
        for name in list(dir(self)):
            try:
                func = getattr(self, name)
            except Exception:
                continue
            if not callable(func):
                continue
            if not should_wrap(name, func):
                continue
            try:
                original = func

                def make_wrapper(orig, method_name):
                    def _wrapped(*args, **kwargs):
                        result = orig(*args, **kwargs)
                        try:
                            v = getattr(self, "git_marker_strip_var", None)
                            if v is not None and bool(v.get()):
                                if "_cv_git_marker_patch_strip_candidates_if_enabled" in globals():
                                    _cv_git_marker_patch_strip_candidates_if_enabled(self)
                                else:
                                    # 念のため、この関数が無い場合でも直接削除する
                                    from pathlib import Path
                                    report_dir = Path(self.report_dir_var.get().strip())
                                    cand = report_dir / "_git3way_candidates"
                                    removed_total = 0
                                    file_count = 0
                                    if cand.exists():
                                        for p in cand.rglob("*"):
                                            if not p.is_file():
                                                continue
                                            try:
                                                data = p.read_text(encoding="utf-8", errors="surrogateescape").splitlines(True)
                                                new = [line for line in data if not (line.startswith("<<<<<<<") or line.startswith("=======") or line.startswith(">>>>>>>"))]
                                                removed = len(data) - len(new)
                                                if removed:
                                                    p.write_text("".join(new), encoding="utf-8", errors="surrogateescape")
                                                    removed_total += removed
                                                    file_count += 1
                                            except Exception:
                                                pass
                                    try:
                                        self._append_log(f"[Git 3way候補] コンパイル用にGitマーカー除去: files={file_count}, removed_lines={removed_total}\n")
                                    except Exception:
                                        pass
                        except Exception:
                            pass
                        return result
                    _wrapped.__name__ = getattr(orig, "__name__", method_name)
                    return _wrapped

                setattr(self, name, make_wrapper(original, name))
                wrapped_count += 1
            except Exception:
                pass

        try:
            self._append_log(f"[Git 3way候補] マーカー除去フック設定: wrapped_methods={wrapped_count}\n")
        except Exception:
            pass
    except Exception:
        pass
# <<< PATCH_GIT_MARKER_CHECKBOX_V6_HOOK_SAVE_END

# >>> PATCH_GIT_MARKER_PER_FILE_V8_START
def _cv_git_marker_v8_is_enabled(self):
    try:
        v = getattr(self, "git_marker_strip_var", None)
        return bool(v is not None and v.get())
    except Exception:
        return False


def _cv_git_marker_v8_strip_one_file(path):
    """Git conflict marker 行だけを削除する。本文は残す。"""
    try:
        from pathlib import Path as _Path
        p = _Path(path)
        if not p.exists() or not p.is_file():
            return 0
        data = p.read_bytes()
        # 改行と文字コードをできるだけ壊さないため bytes 行単位で処理する。
        lines = data.splitlines(keepends=True)
        out = []
        removed = 0
        for line in lines:
            s = line.lstrip()
            if s.startswith(b"<<<<<<<") or s.startswith(b"=======") or s.startswith(b">>>>>>>"):
                removed += 1
                continue
            out.append(line)
        if removed:
            p.write_bytes(b"".join(out))
        return removed
    except Exception:
        return 0


def _cv_git_marker_v8_log(self, msg):
    try:
        if hasattr(self, "_append_log"):
            self._append_log(msg)
        elif hasattr(self, "log_text"):
            self.log_text.insert("end", msg)
    except Exception:
        pass
# <<< PATCH_GIT_MARKER_PER_FILE_V8_END


# >>> PATCH_GIT_MARKER_V8D_GLOBAL_OVERRIDE_BEGIN
def _cv_git_marker_patch_strip_conflict_markers_in_one_file_v8d(path):
    """Git conflict marker 行だけを1ファイルから削除する。本文は残す。"""
    try:
        from pathlib import Path as _Path
        p = _Path(path)
        if not p.exists() or not p.is_file():
            return 0

        data = p.read_bytes()
        enc_used = None
        text_data = None
        for enc in ("utf-8", "utf-8-sig", "cp932", "shift_jis", "mbcs"):
            try:
                text_data = data.decode(enc)
                enc_used = enc
                break
            except Exception:
                pass
        if text_data is None:
            return 0

        out = []
        removed = 0
        for line in text_data.splitlines(keepends=True):
            s = line.lstrip()
            if s.startswith("<<<<<<<") or s.startswith("=======") or s.startswith(">>>>>>>"):
                removed += 1
                continue
            out.append(line)

        if removed:
            p.write_text("".join(out), encoding=enc_used, newline="")
        return removed
    except Exception:
        return 0


def _cv_git_marker_patch_strip_candidates_if_enabled(self):
    """V8D: 旧仕様のフォルダ全体処理は無効化。個別処理は create_git3way_candidate_for_selected 側で行う。"""
    return


def _cv_git_marker_patch_strip_candidates(self):
    """V8D: 旧仕様のフォルダ全体処理は無効化。"""
    return
# <<< PATCH_GIT_MARKER_V8D_GLOBAL_OVERRIDE_END


APP_TITLE = "Conflict Viewer V22"

# 左ペインをこれ以上狭くしない。
# 中央の境界線を左へ寄せすぎても、ボタンや一覧が潰れないようにする。
LEFT_PANE_MIN_WIDTH = 460


TEXT_LIKE_EXTS = {
    ".c", ".h", ".cpp", ".hpp", ".cc", ".cxx", ".hh",
    ".py", ".pyw", ".java", ".cs", ".js", ".ts", ".json", ".xml",
    ".ini", ".cfg", ".conf", ".txt", ".csv", ".tsv", ".sql",
    ".bat", ".cmd", ".ps1", ".vbs", ".sh", ".mk", ".mak",
    ".pro", ".pri", ".qrc", ".ui", ".rc", ".def", ".s", ".asm",
    ".yml", ".yaml", ".html", ".htm", ".css", ".md",
    ".mot",
}
EXCEL_EXTS = {".xls", ".xlsx", ".xlsm", ".xlsb"}


def shell_join(cmd: list[str]) -> str:
    return " ".join(f'"{x}"' if " " in str(x) else str(x) for x in cmd)


class ConflictViewer(tk.Tk):
    def __init__(self, report_dir: str = "", winmerge: str = ""):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1700x980")
        self.minsize(1250, 780)

        self.report_dir_var = tk.StringVar(value=report_dir)
        self.winmerge_var = tk.StringVar(value=winmerge or self._default_winmerge())
        self.patch_direction_display_var = tk.StringVar(value="A→B")
        self.patch_direction_var = tk.StringVar(value="a_to_b")
        self.patch_context_var = tk.IntVar(value=3)
        self.text_only_var = tk.BooleanVar(value=True)
        self.encoding_mode_var = tk.StringVar(value="auto")

        # V19:
        # Git 3way候補の状態を画面に表示し、危険な候補のD反映をガードする。
        self.git_candidate_status_var = tk.StringVar(value="Git候補ステータス: 未確認")

        self.rows: list[dict[str, str]] = []
        self.editor_path = ""
        self.editor_encoding = "utf-8"
        self.editor_mojibake_warning = False
        self.editor_hash_before = ""
        self.editor_mtime_before = ""
        self._last_editor_red_lines: list[int] = []
        self._last_editor_orange_lines: list[int] = []
        self._jump_index = -1

        # V20:
        # Git候補をDへ上書き反映する前にDを自動バックアップし、
        # 直前の反映を取り消せるようにする。
        self._last_git_apply_backup: dict[str, str] | None = None

        self._build_ui()

        if report_dir:
            self.after(100, self.load_conflicts)

    # ------------------------------------------------------------------
    # UI
    # ------------------------------------------------------------------

# <<< PATCH_GIT_MARKER_CHECKBOX_FORCE_CALL_V5 >>>
        try:
            _cv_git_marker_patch_add_checkbox(self)
        except Exception as e:
            try:
                print(f"[Git marker checkbox patch] add checkbox failed: {e}")
            except Exception:
                pass
# <<< PATCH_GIT_MARKER_CHECKBOX_FORCE_CALL_V5_END >>>
    def _build_ui(self):
        """
        V21:
          右側の生成D編集欄 / patch欄を上まで広げるレイアウトへ変更。

          画面全体:
            上段: report_dirのみ
            中段: 左=操作+コンフリクト一覧+Git操作 / 右=生成D編集+patch表示
            下段: ステータスのみ

          狙い:
            - 右上の無駄な空白をなくす
            - 生成D編集欄とpatch/差分ビューアを最大化
            - お客様が実際に修正・確認しやすい画面にする
        """
        self.rowconfigure(1, weight=1)
        self.columnconfigure(0, weight=1)

        # --------------------
        # 上段: report_dirのみ
        # --------------------
        top = ttk.Frame(self, padding=(8, 4))
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(0, weight=1)

        report = ttk.LabelFrame(top, text="report_dir", padding=(6, 3))
        report.grid(row=0, column=0, sticky="ew")
        report.columnconfigure(1, weight=1)

        ttk.Label(report, text="report_dir").grid(row=0, column=0, sticky="w")
        ttk.Entry(report, textvariable=self.report_dir_var).grid(row=0, column=1, sticky="ew", padx=(6, 6))
        ttk.Button(report, text="参照", command=self.browse_report_dir).grid(row=0, column=2, padx=(0, 6))
        ttk.Button(report, text="一覧読込", command=self.load_conflicts).grid(row=0, column=3, padx=(0, 6))
        ttk.Button(report, text="report_dir", command=self.open_report_dir).grid(row=0, column=4)

        # --------------------
        # 中央: 左操作+一覧 / 右編集
        # --------------------
        # 左右分割は tk.PanedWindow を使用する。
        # 理由:
        #   ttk.Panedwindow は環境によって左ペインの最小幅制限が効きにくく、
        #   中央線を動かした際に左側操作パネルが消えることがあるため。
        #
        # tk.PanedWindow の minsize で、左ペインを一定幅より潰れないようにする。
        self.body_pane = tk.PanedWindow(
            self,
            orient=tk.HORIZONTAL,
            sashwidth=6,
            sashrelief=tk.RAISED,
            showhandle=False,
        )
        body = self.body_pane
        body.grid(row=1, column=0, sticky="nsew", padx=8, pady=(0, 4))

        left = ttk.Frame(body, width=LEFT_PANE_MIN_WIDTH)
        right = ttk.Frame(body)

        self._build_left_v21(left)
        self._build_right(right)

        # 左は操作ボタン・一覧があるため minsize を設定。
        # 右も最低限の表示幅を確保する。
        body.add(left, minsize=LEFT_PANE_MIN_WIDTH)
        body.add(right, minsize=500)

        # 初期位置を明示する。
        self.after(150, self._set_initial_body_sash)

        # --------------------
        # 下段: ステータス
        # --------------------
        self.status = ttk.Label(self, text="report_dir を指定して一覧読込してください", anchor="w")
        self.status.grid(row=2, column=0, sticky="ew", padx=8, pady=(0, 4))

    def _set_initial_body_sash(self):
        """
        左右分割の初期位置を設定する。
        tk.PanedWindow の minsize が左縮小制限を担当するため、
        ここでは初期表示時の見た目だけを整える。
        """
        try:
            body = getattr(self, "body_pane", None)
            if body is None:
                return
            body.sash_place(0, LEFT_PANE_MIN_WIDTH, 0)
        except Exception:
            pass

    def _enforce_body_pane_min_width(self, _event=None):
        """
        互換用に残している補助関数。
        現在は tk.PanedWindow.add(..., minsize=LEFT_PANE_MIN_WIDTH) で
        左ペイン最小幅を制御しているため、通常は何もしない。
        """
        try:
            body = getattr(self, "body_pane", None)
            if body is None:
                return
            x, y = body.sash_coord(0)
            if x < LEFT_PANE_MIN_WIDTH:
                body.sash_place(0, LEFT_PANE_MIN_WIDTH, y)
        except Exception:
            pass

    def _build_left_v21(self, parent):
        """
        V21:
          左側に操作系を集約し、右側の編集領域を上まで広げる。
        """
        parent.rowconfigure(3, weight=1)
        parent.columnconfigure(0, weight=1)

        # --------------------
        # 基本操作
        # --------------------
        basic = ttk.LabelFrame(parent, text="基本操作", padding=(6, 4))
        basic.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        for i in range(6):
            basic.columnconfigure(i, weight=1)

        ttk.Button(basic, text="D読込", command=self.load_selected_d_into_editor).grid(row=0, column=0, sticky="ew", padx=(0, 4))
        ttk.Button(basic, text="D保存", command=self.save_editor_to_d).grid(row=0, column=1, sticky="ew", padx=(0, 4))
        ttk.Button(basic, text="確認", command=self.mark_selected_confirmed).grid(row=0, column=2, sticky="ew", padx=(0, 4))
        ttk.Button(basic, text="ログ", command=self.open_manual_log).grid(row=0, column=3, sticky="ew", padx=(0, 4))
        ttk.Button(basic, text="✓復元", command=self.restore_confirmed_marks).grid(row=0, column=4, sticky="ew", padx=(0, 4))
        ttk.Button(basic, text="relコピー", command=self.copy_selected_relpath).grid(row=0, column=5, sticky="ew")

        # --------------------
        # patch設定
        # --------------------
        # 左ペインを小さくした時にも潰れにくいよう、2段に分けて配置する。
        patch = ttk.LabelFrame(parent, text="patch設定", padding=(6, 4))
        patch.grid(row=1, column=0, sticky="ew", pady=(0, 4))
        for i in range(8):
            patch.columnconfigure(i, weight=0)
        patch.columnconfigure(7, weight=1)

        ttk.Label(patch, text="方向").grid(row=0, column=0, sticky="w")
        self.patch_combo = ttk.Combobox(
            patch,
            textvariable=self.patch_direction_display_var,
            state="readonly",
            width=6,
            values=["A→B", "A→C", "C→D", "D→B"],
        )
        self.patch_combo.grid(row=0, column=1, sticky="w", padx=(4, 8))
        self.patch_combo.bind("<<ComboboxSelected>>", self.on_patch_direction_changed)

        ttk.Label(patch, text="ctx").grid(row=0, column=2, sticky="e")
        ttk.Spinbox(
            patch,
            from_=0,
            to=20,
            width=4,
            textvariable=self.patch_context_var,
            command=self.refresh_patch_view,
        ).grid(row=0, column=3, padx=(4, 8))

        ttk.Button(
            patch,
            text="patch生成",
            width=10,
            command=self.generate_patches_for_loaded_conflicts,
        ).grid(row=0, column=4, padx=(0, 8), sticky="w")

        ttk.Checkbutton(
            patch,
            text="テキストのみ",
            variable=self.text_only_var,
            command=self.load_conflicts,
        ).grid(row=0, column=5, columnspan=2, sticky="w")

        ttk.Label(patch, text="文字").grid(row=1, column=0, sticky="w", pady=(4, 0))
        ttk.Combobox(
            patch,
            textvariable=self.encoding_mode_var,
            state="readonly",
            width=9,
            values=["auto", "ansi(mbcs)", "cp932", "shift_jis", "utf-8", "utf-8-sig", "euc_jp", "iso2022_jp"],
        ).grid(row=1, column=1, sticky="w", padx=(4, 8), pady=(4, 0))
        ttk.Button(patch, text="再読込", width=8, command=self.reload_d_with_selected_encoding).grid(row=1, column=2, columnspan=2, sticky="w", padx=(0, 6), pady=(4, 0))
        ttk.Button(patch, text="文字診断", width=8, command=self.diagnose_selected_encoding).grid(row=1, column=4, sticky="w", padx=(0, 8), pady=(4, 0))

        # --------------------
        # 差分移動 / WinMerge
        # --------------------
        tools = ttk.Frame(parent)
        tools.grid(row=2, column=0, sticky="ew", pady=(0, 4))
        tools.columnconfigure(1, weight=1)

        nav = ttk.LabelFrame(tools, text="差分移動 / 表示", padding=(6, 4))
        nav.grid(row=0, column=0, sticky="w")
        ttk.Button(nav, text="前へ", width=8, command=lambda: self.jump_diff(-1)).grid(row=0, column=0, padx=(0, 6))
        ttk.Button(nav, text="次へ", width=8, command=lambda: self.jump_diff(1)).grid(row=0, column=1, padx=(0, 8))
        self.jump_label = ttk.Label(nav, text="差分: - / -")
        self.jump_label.grid(row=0, column=2, padx=(0, 12))
        ttk.Button(nav, text="凡例", width=8, command=self.show_color_legend).grid(row=0, column=3, sticky="w")

        wm = ttk.LabelFrame(tools, text="WinMerge / 補助", padding=(6, 4))
        wm.grid(row=1, column=0, sticky="ew", pady=(4, 0))
        wm.columnconfigure(0, weight=1)

        # 1段目: WinMergeパス
        ttk.Entry(wm, textvariable=self.winmerge_var, width=30).grid(row=0, column=0, columnspan=4, sticky="ew", padx=(0, 6))
        ttk.Button(wm, text="参照", width=7, command=self.browse_winmerge).grid(row=0, column=4, sticky="w")

        # 2段目: 比較ボタン。左ペインが狭くても収まるように短いラベルにする。
        ttk.Button(wm, text="C/D/B", width=8, command=lambda: self.open_winmerge("cdb")).grid(row=1, column=0, sticky="w", padx=(0, 4), pady=(4, 0))
        ttk.Button(wm, text="A/C/B", width=8, command=lambda: self.open_winmerge("acb")).grid(row=1, column=1, sticky="w", padx=(0, 4), pady=(4, 0))
        ttk.Button(wm, text="D/C", width=7, command=lambda: self.open_winmerge("dc")).grid(row=1, column=2, sticky="w", padx=(0, 4), pady=(4, 0))
        ttk.Button(wm, text="D/B", width=7, command=lambda: self.open_winmerge("db")).grid(row=1, column=3, sticky="w", pady=(4, 0))

        # --------------------
        # コンフリクト一覧
        # --------------------
        list_frame = ttk.LabelFrame(parent, text="コンフリクト一覧", padding=(4, 4))
        list_frame.grid(row=3, column=0, sticky="nsew")
        list_frame.rowconfigure(0, weight=1)
        list_frame.columnconfigure(0, weight=1)

        cols = ("rel_path",)
        self.tree = ttk.Treeview(list_frame, columns=cols, show="headings", selectmode="browse")
        self.tree.heading("rel_path", text="rel_path")
        self.tree.column("rel_path", width=760, minwidth=500, anchor="w", stretch=True)

        y = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree.yview)
        x = ttk.Scrollbar(list_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y.set, xscrollcommand=x.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        y.grid(row=0, column=1, sticky="ns")
        x.grid(row=1, column=0, sticky="ew", pady=(2, 0))
        self.tree.bind("<<TreeviewSelect>>", self.on_select_row)
        self.tree.bind("<Double-1>", lambda _e: self.load_selected_d_into_editor())

        # --------------------
        # Git 3way候補
        # --------------------
        gitf = ttk.LabelFrame(parent, text="Git 3way候補", padding=(6, 4))
        gitf.grid(row=4, column=0, sticky="ew", pady=(4, 0))
        gitf.columnconfigure(3, weight=1)

        self.btn_create_git3way = ttk.Button(
            gitf,
            text="Git候補作成",
            command=self.create_git3way_candidate_for_selected,
        )
        self.btn_create_git3way.grid(row=0, column=0, padx=(0, 6))

        self.btn_git_vs_d = ttk.Button(
            gitf,
            text="D vs Git",
            command=self.open_git_candidate_vs_d,
        )
        self.btn_git_vs_d.grid(row=0, column=1, padx=(0, 6))

        self.btn_open_git_candidate = ttk.Button(
            gitf,
            text="Git候補開く",
            command=self.open_git_candidate_file,
        )
        self.btn_open_git_candidate.grid(row=0, column=2, padx=(0, 6))

        self.git_candidate_status_label = ttk.Label(
            gitf,
            textvariable=self.git_candidate_status_var,
            foreground="#555555",
        )
        self.git_candidate_status_label.grid(row=0, column=3, sticky="w", padx=(4, 0))

        danger = ttk.Frame(gitf)
        danger.grid(row=1, column=0, columnspan=4, sticky="ew", pady=(6, 0))
        danger.columnconfigure(0, weight=1)

        ttk.Label(
            danger,
            text="※Dへ上書き反映すると生成Dが変更されます。反映前にバックアップを自動作成します。",
            foreground="#555555",
        ).grid(row=0, column=0, sticky="w")

        self.btn_apply_git_candidate = ttk.Button(
            danger,
            text="Git候補→D反映",
            command=self.apply_git_candidate_to_d,
        )
        self.btn_apply_git_candidate.grid(row=0, column=1, padx=(8, 6), sticky="e")

        self.btn_undo_git_apply = ttk.Button(
            danger,
            text="D反映取消",
            command=self.undo_last_git_candidate_apply,
            state="disabled",
        )
        self.btn_undo_git_apply.grid(row=0, column=2, sticky="e")


    def _make_left_labeled_entry(self, parent, row: int, label: str, var: tk.StringVar, *, button_text: str | None = None, button_cmd=None):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=(0, 2))
        entry = ttk.Entry(parent, textvariable=var)
        entry.grid(row=row + 1, column=0, sticky="ew", pady=(0, 4))
        if button_text:
            ttk.Button(parent, text=button_text, command=button_cmd).grid(row=row + 1, column=1, sticky="w", padx=(6, 0), pady=(0, 4))
        return entry

    def _build_left(self, parent):
        """
        V7: 左はコンフリクト一覧専用。
        """
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)

        list_frame = ttk.LabelFrame(parent, text="コンフリクト一覧", padding=(4, 4))
        list_frame.grid(row=0, column=0, sticky="nsew")
        list_frame.rowconfigure(0, weight=1)
        list_frame.columnconfigure(0, weight=1)

        cols = ("rel_path",)
        self.tree = ttk.Treeview(list_frame, columns=cols, show="headings", selectmode="browse")
        self.tree.heading("rel_path", text="rel_path")
        self.tree.column("rel_path", width=760, minwidth=760, anchor="w", stretch=False)

        y = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree.yview)
        x = ttk.Scrollbar(list_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y.set, xscrollcommand=x.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        y.grid(row=0, column=1, sticky="ns")
        x.grid(row=1, column=0, sticky="ew", pady=(2, 0))
        self.tree.bind("<<TreeviewSelect>>", self.on_select_row)
        self.tree.bind("<Double-1>", lambda _e: self.load_selected_d_into_editor())

    def _build_right(self, parent):
        """
        V21:
          生成D編集欄とpatch/差分ビューアを右側全面に配置。
          上部の無駄な空白をなくし、縦方向はPanedwindowで自由調整可能にする。
        """
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)

        right_pane = ttk.Panedwindow(parent, orient="vertical")
        right_pane.grid(row=0, column=0, sticky="nsew")

        # --------------------
        # 上: 生成D編集
        # --------------------
        editor_frame = ttk.LabelFrame(right_pane, text="生成D 編集", padding=(4, 4))
        editor_frame.rowconfigure(1, weight=1)
        editor_frame.columnconfigure(0, weight=1)

        self.editor_label = ttk.Label(editor_frame, text="Dファイル未読込")
        self.editor_label.grid(row=0, column=0, sticky="w", pady=(0, 3))

        editor_container = ttk.Frame(editor_frame)
        editor_container.grid(row=1, column=0, sticky="nsew")
        editor_container.rowconfigure(0, weight=1)
        editor_container.columnconfigure(0, weight=1)

        self.editor = tk.Text(editor_container, wrap="none", undo=True)
        ey = ttk.Scrollbar(editor_container, orient="vertical", command=self.editor.yview)
        ex = ttk.Scrollbar(editor_container, orient="horizontal", command=self.editor.xview)
        self.editor.configure(yscrollcommand=ey.set, xscrollcommand=ex.set)
        self.editor.grid(row=0, column=0, sticky="nsew")
        ey.grid(row=0, column=1, sticky="ns")
        ex.grid(row=1, column=0, sticky="ew")

        # --------------------
        # 下: patch / 差分ビューア
        # --------------------
        patch_frame = ttk.LabelFrame(
            right_pane,
            text="patch / 差分ビューア  ※境界線をドラッグして編集欄/patch欄の高さを調整できます",
            padding=(4, 4),
        )
        patch_frame.rowconfigure(0, weight=1)
        patch_frame.columnconfigure(0, weight=1)

        self.detail = tk.Text(patch_frame, wrap="none", undo=False)
        dy = ttk.Scrollbar(patch_frame, orient="vertical", command=self.detail.yview)
        dx = ttk.Scrollbar(patch_frame, orient="horizontal", command=self.detail.xview)
        self.detail.configure(yscrollcommand=dy.set, xscrollcommand=dx.set)
        self.detail.grid(row=0, column=0, sticky="nsew")
        dy.grid(row=0, column=1, sticky="ns")
        dx.grid(row=1, column=0, sticky="ew")

        right_pane.add(editor_frame, weight=3)
        right_pane.add(patch_frame, weight=2)

    # ------------------------------------------------------------------
    # CSV / Load    # ------------------------------------------------------------------
    # CSV / Load
    # ------------------------------------------------------------------
    def browse_report_dir(self):
        p = filedialog.askdirectory(title="report_dirを選択", initialdir=self.report_dir_var.get() or os.getcwd())
        if p:
            self.report_dir_var.set(p)

    def browse_winmerge(self):
        p = filedialog.askopenfilename(
            title="WinMergeU.exeを選択",
            filetypes=[("WinMergeU.exe", "WinMergeU.exe"), ("Executable", "*.exe"), ("All files", "*.*")],
        )
        if p:
            self.winmerge_var.set(p)

    def _read_csv(self, path: Path) -> list[dict[str, str]]:
        if not path.exists():
            return []
        for enc in ("utf-8-sig", "utf-8", "cp932", "shift_jis"):
            try:
                with path.open("r", encoding=enc, newline="") as f:
                    return [dict(r) for r in csv.DictReader(f)]
            except Exception:
                continue
        return []

    def _norm_rel(self, s: str) -> str:
        return (s or "").replace("\\", "/").strip("/")

    def _infer_kind(self, rel: str) -> str:
        ext = Path(rel).suffix.lower()
        if ext in EXCEL_EXTS:
            return "excel"
        if ext in TEXT_LIKE_EXTS or not ext:
            return "text"
        return "other"

    def _is_text_row(self, row: dict[str, str]) -> bool:
        rel = self._norm_rel(row.get("rel_path") or row.get("rel_path_norm") or "")
        ext = Path(rel).suffix.lower()
        kind = (row.get("kind") or row.get("conflict_kind") or "").lower().strip()
        if ext in EXCEL_EXTS or kind == "excel":
            return False
        if kind == "text":
            return True
        return ext in TEXT_LIKE_EXTS or not ext

    def load_conflicts(self):
        report = Path(self.report_dir_var.get().strip())
        if not report.exists():
            messagebox.showwarning("report_dir確認", f"report_dirが存在しません。\n{report}")
            return

        for item in self.tree.get_children():
            self.tree.delete(item)
        self.rows = []

        candidates = [
            report / "generated_d_rule_check.csv",
            report / "generated_d_rule_check_recheck.csv",
            report / "conflict_report.csv",
        ]

        all_rows = []
        check_rows = []
        source_name = ""

        for csv_path in candidates:
            rows0 = self._read_csv(csv_path)
            if csv_path.name.startswith("generated_d_rule_check"):
                check_rows.extend(rows0)
            if not rows0:
                continue

            picked = []
            for r in rows0:
                rel = self._norm_rel(r.get("rel_path") or r.get("rel_path_norm") or "")
                check = (r.get("check_result") or r.get("rule_check_result") or "").strip().upper()
                action = (r.get("action") or "").strip().lower()
                is_conflict = (
                    check == "CHECK_CONFLICT"
                    or "CONFLICT" in check
                    or action == "conflict"
                    or (csv_path.name == "conflict_report.csv" and rel)
                )
                if is_conflict:
                    rr = dict(r)
                    rr["rel_path"] = rel
                    if not rr.get("kind"):
                        rr["kind"] = self._infer_kind(rel)
                    picked.append(rr)
            if picked:
                all_rows = picked
                source_name = csv_path.name
                break

        # path補完
        path_map = {}
        for r in check_rows:
            rel = self._norm_rel(r.get("rel_path") or r.get("rel_path_norm") or "")
            if rel:
                path_map[rel] = r

        merged = []
        for r in all_rows:
            rel = self._norm_rel(r.get("rel_path") or r.get("rel_path_norm") or "")
            base = dict(path_map.get(rel, {}))
            base.update(r)
            base["rel_path"] = rel
            if not base.get("kind"):
                base["kind"] = self._infer_kind(rel)
            merged.append(base)

        if self.text_only_var.get():
            merged = [r for r in merged if self._is_text_row(r)]

        self.rows = merged

        for idx, r in enumerate(self.rows):
            rel = self._norm_rel(r.get("rel_path") or "")
            kind = r.get("kind") or self._infer_kind(rel)
            abc = r.get("abc_state") or r.get("analysis_abc_state") or r.get("rule_abc_state") or ""
            action = r.get("action") or ""
            self.tree.insert("", "end", iid=str(idx), values=(rel,))

        # 初期方向patchを生成
        for r in self.rows:
            try:
                self._write_patch_for_row(r)
            except Exception:
                pass

        self.restore_confirmed_marks()
        self.status.config(text=f"{source_name or 'report'} から {len(self.rows)} 件を読込")
        if not self.rows:
            self.detail.delete("1.0", tk.END)
            self.detail.insert("1.0", "コンフリクトが見つかりませんでした。\nreport_dirやテキストのみ表示の設定を確認してください。")

    # ------------------------------------------------------------------
    # Selection / Paths
    # ------------------------------------------------------------------
    def selected_row(self) -> dict[str, str] | None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("選択なし", "左ペインからコンフリクトファイルを選択してください。")
            return None
        try:
            return self.rows[int(sel[0])]
        except Exception:
            return None

    def on_select_row(self, _event=None):
        row = self.selected_row_silent()
        if not row:
            return
        rel = self._norm_rel(row.get("rel_path") or "")
        d = self._path_from_row(row, "D_path")
        self.editor_label.config(text=f"選択中: {rel}   D_path={d}")
        self.update_git_candidate_status(row)

    def selected_row_silent(self) -> dict[str, str] | None:
        sel = self.tree.selection()
        if not sel:
            return None
        try:
            return self.rows[int(sel[0])]
        except Exception:
            return None

    def _path_from_row(self, row: dict[str, str], key: str) -> str:
        v = (row.get(key) or "").strip()
        if v:
            return v
        aliases = {
            "A_path": ["a_path", "path_A", "physical_A_path"],
            "B_path": ["b_path", "path_B", "physical_B_path"],
            "C_path": ["c_path", "path_C", "physical_C_path"],
            "D_path": ["d_path", "path_D", "generated_D_path", "Generated_D_path"],
        }.get(key, [])
        for a in aliases:
            v = (row.get(a) or "").strip()
            if v:
                return v
        return ""

    # ------------------------------------------------------------------
    # File read/write/hash/log
    # ------------------------------------------------------------------

    def _encoding_mode_to_codec(self, mode: str) -> str:
        if mode == "ansi(mbcs)":
            return "mbcs"
        return mode

    def _available_encoding_candidates(self, candidates: list[str]) -> list[str]:
        """
        mbcs はWindows専用。非Windowsでは使えないため除外する。
        """
        out = []
        for enc in candidates:
            if enc == "mbcs" and os.name != "nt":
                continue
            if enc not in out:
                out.append(enc)
        return out

    def _mojibake_score(self, s: str) -> int:
        """
        文字化けっぽさをざっくりスコア化する。
        """
        score = 0
        score += s.count('\ufffd') * 20
        for token in ('���', '�', '縺', '繧', '譁', '蜿', '螟'):
            score += s.count(token) * 8
        score += sum(1 for ch in s if ord(ch) < 32 and ch not in '\r\n\t') * 2
        return score

    def _read_text_file(self, path_str: str) -> tuple[str, str]:
        """
        D編集用の読み込み。
        複数encoding候補を試し、文字化けスコアが最も低いものを採用する。
        """
        p = Path(path_str)
        data = p.read_bytes()
        ext = p.suffix.lower()

        mode = self.encoding_mode_var.get().strip()
        mode_codec = self._encoding_mode_to_codec(mode)
        if mode and mode != "auto":
            try:
                body = data.decode(mode_codec)
                self.editor_mojibake_warning = self._mojibake_score(body) >= 20
                return body, mode
            except Exception:
                body = data.decode(mode_codec, errors="replace")
                self.editor_mojibake_warning = True
                return body, mode + "-replace"

        if data.startswith(b'\xef\xbb\xbf'):
            try:
                body = data.decode('utf-8-sig')
                self.editor_mojibake_warning = self._mojibake_score(body) >= 20
                return body, 'utf-8-sig'
            except Exception:
                pass

        legacy_exts = {'.s', '.asm', '.mot', '.c', '.h', '.cpp', '.hpp', '.ui', '.qrc', '.rc', '.txt'}
        if ext in legacy_exts:
            candidates = self._available_encoding_candidates(['mbcs', 'cp932', 'shift_jis', 'utf-8', 'utf-8-sig', 'euc_jp', 'iso2022_jp'])
        else:
            candidates = self._available_encoding_candidates(['utf-8-sig', 'utf-8', 'mbcs', 'cp932', 'shift_jis', 'euc_jp', 'iso2022_jp'])

        results: list[tuple[int, str, str]] = []
        for enc in candidates:
            try:
                body = data.decode(enc)
                results.append((self._mojibake_score(body), enc, body))
            except UnicodeDecodeError:
                continue

        if results:
            results.sort(key=lambda x: x[0])
            score, enc, body = results[0]
            self.editor_mojibake_warning = score >= 20
            return body, enc

        body = data.decode('utf-8', errors='replace')
        self.editor_mojibake_warning = True
        return body, 'utf-8-replace'

    def _safe_lines(self, path_str: str) -> list[str]:
        if not path_str or not Path(path_str).exists():
            return []
        try:
            body, _ = self._read_text_file(path_str)
            return body.splitlines()
        except Exception:
            return []

    def _sha256(self, path_str: str) -> str:
        try:
            p = Path(path_str)
            if not p.exists() or not p.is_file():
                return ""
            h = hashlib.sha256()
            with p.open("rb") as f:
                for chunk in iter(lambda: f.read(1024 * 1024), b""):
                    h.update(chunk)
            return h.hexdigest()
        except Exception:
            return ""

    def _mtime(self, path_str: str) -> str:
        try:
            p = Path(path_str)
            if not p.exists():
                return ""
            return datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            return ""

    def _manual_log_path(self) -> Path:
        return Path(self.report_dir_var.get().strip()) / "manual_conflict_resolve_log.csv"

    def _append_log(self, event: str, row: dict[str, str], mode: str = "", command: list[str] | None = None):
        log = self._manual_log_path()
        log.parent.mkdir(parents=True, exist_ok=True)
        rel = self._norm_rel(row.get("rel_path") or "")
        a = self._path_from_row(row, "A_path")
        b = self._path_from_row(row, "B_path")
        c = self._path_from_row(row, "C_path")
        d = self._path_from_row(row, "D_path")
        rec = {
            "event": event,
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "rel_path": rel,
            "mode": mode,
            "patch_direction": self.patch_direction_var.get(),
            "patch_context": self._patch_context(),
            "kind": row.get("kind", ""),
            "abc_state": row.get("abc_state") or row.get("analysis_abc_state") or row.get("rule_abc_state") or "",
            "action": row.get("action", ""),
            "check_result": row.get("check_result", ""),
            "A_path": a,
            "B_path": b,
            "C_path": c,
            "D_path": d,
            "D_mtime": self._mtime(d),
            "D_sha256": self._sha256(d),
            "patch_path": str(self._patch_path_for_row(row) or ""),
            "command": shell_join(command) if command else "",
        }
        fields = list(rec.keys())
        write_header = not log.exists()
        with log.open("a", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=fields)
            if write_header:
                w.writeheader()
            w.writerow(rec)

    # ------------------------------------------------------------------
    # Patch
    # ------------------------------------------------------------------
    def _direction_display_to_value(self, display: str) -> str:
        return {
            "A→B": "a_to_b",
            "A→C": "a_to_c",
            "C→D": "c_to_d",
            "D→B": "d_to_b",
            # 旧表示も互換で受ける
            "A→B 特注差分": "a_to_b",
            "A→C 最新標準差分": "a_to_c",
            "C→D 生成D差分": "c_to_d",
            "D→B Bとの差分": "d_to_b",
        }.get(display, display or "a_to_b")

    def _direction_label(self, direction: str | None = None) -> str:
        direction = direction or self.patch_direction_var.get()
        return {
            "a_to_b": "A→B 特注差分",
            "a_to_c": "A→C 最新標準差分",
            "c_to_d": "C→D 生成D差分",
            "d_to_b": "D→B Bとの差分",
        }.get(direction, direction)

    def on_patch_direction_changed(self, _event=None):
        self.patch_direction_var.set(self._direction_display_to_value(self.patch_direction_display_var.get()))
        self.refresh_patch_view()

    def _patch_context(self) -> int:
        try:
            return max(0, min(20, int(self.patch_context_var.get())))
        except Exception:
            return 3

    def _patch_dir(self, direction: str | None = None) -> Path:
        direction = direction or self.patch_direction_var.get()
        return Path(self.report_dir_var.get().strip()) / "conflict_patches" / direction

    def _patch_rel_name(self, rel: str) -> str:
        safe = re.sub(r"[^0-9A-Za-z_.-]+", "_", self._norm_rel(rel))
        return (safe or "unknown") + ".patch"

    def _patch_endpoints(self, row: dict[str, str], direction: str | None = None) -> tuple[str, str, str, str]:
        direction = direction or self.patch_direction_var.get()
        a = self._path_from_row(row, "A_path")
        b = self._path_from_row(row, "B_path")
        c = self._path_from_row(row, "C_path")
        d = self._path_from_row(row, "D_path")
        if direction == "a_to_b":
            return a, b, "A old standard", "B custom"
        if direction == "a_to_c":
            return a, c, "A old standard", "C latest standard"
        if direction == "c_to_d":
            return c, d, "C latest standard", "D generated"
        if direction == "d_to_b":
            return d, b, "D generated", "B custom"
        return a, b, "A old standard", "B custom"

    def _make_patch_text(self, row: dict[str, str], direction: str | None = None) -> str:
        direction = direction or self.patch_direction_var.get()
        rel = self._norm_rel(row.get("rel_path") or "")
        left, right, left_label, right_label = self._patch_endpoints(row, direction)
        ctx = self._patch_context()

        if not left or not Path(left).exists():
            return f"# PATCH生成不可: LEFT が存在しません: {left}\n"
        if not right or not Path(right).exists():
            return f"# PATCH生成不可: RIGHT が存在しません: {right}\n"

        diff = list(difflib.unified_diff(
            self._safe_lines(left),
            self._safe_lines(right),
            fromfile=f"{left_label}/{rel}",
            tofile=f"{right_label}/{rel}",
            lineterm="",
            n=ctx,
        ))

        header = [
            "# conflict viewer patch",
            "# purpose: manual conflict resolve viewer",
            f"# direction: {direction} ({self._direction_label(direction)})",
            f"# context  : {ctx}",
            f"# rel_path : {rel}",
            f"# LEFT     : {left}",
            f"# RIGHT    : {right}",
            "",
        ]
        if not diff:
            return "\n".join(header + ["# 差分なし"]) + "\n"
        return "\n".join(header + diff) + "\n"

    def _write_patch_for_row(self, row: dict[str, str], direction: str | None = None) -> Path | None:
        direction = direction or self.patch_direction_var.get()
        if not self._is_text_row(row):
            return None
        rel = self._norm_rel(row.get("rel_path") or "")
        if not rel:
            return None
        pdir = self._patch_dir(direction)
        pdir.mkdir(parents=True, exist_ok=True)
        p = pdir / self._patch_rel_name(rel)
        p.write_text(self._make_patch_text(row, direction), encoding="utf-8", newline="\n")
        row[f"patch_path_{direction}"] = str(p)
        row["patch_path"] = str(p)
        return p

    def _patch_path_for_row(self, row: dict[str, str], direction: str | None = None) -> Path | None:
        direction = direction or self.patch_direction_var.get()
        rel = self._norm_rel(row.get("rel_path") or "")
        if not rel:
            return None
        p0 = row.get(f"patch_path_{direction}")
        if p0 and Path(p0).exists():
            return Path(p0)
        expected = self._patch_dir(direction) / self._patch_rel_name(rel)
        if expected.exists():
            row[f"patch_path_{direction}"] = str(expected)
            row["patch_path"] = str(expected)
            return expected
        return self._write_patch_for_row(row, direction)

    def _read_patch_for_row(self, row: dict[str, str]) -> str:
        p = self._patch_path_for_row(row)
        if not p or not p.exists():
            return "[patch未生成]\n"
        return p.read_text(encoding="utf-8", errors="replace")

    def generate_patches_for_loaded_conflicts(self):
        if not self.rows:
            messagebox.showinfo("patch生成", "コンフリクト一覧が空です。")
            return
        direction = self.patch_direction_var.get()
        count = skipped = errors = 0
        for r in self.rows:
            try:
                p = self._write_patch_for_row(r, direction)
                if p:
                    count += 1
                else:
                    skipped += 1
            except Exception:
                errors += 1
        self.status.config(text=f"{direction} patch生成: {count}件 / skip={skipped} / error={errors} / context={self._patch_context()}")
        self.refresh_patch_view()

    # ------------------------------------------------------------------
    # Editor / Detail
    # ------------------------------------------------------------------


    def diagnose_selected_encoding(self):
        """
        選択中Dファイルについて、複数encodingで読み比べる。
        すべて文字化けする場合、Dファイル自体がすでに文字化け保存済みの可能性が高い。
        """
        row = self.selected_row()
        if not row:
            return
        d = self._path_from_row(row, "D_path")
        if not d or not Path(d).exists():
            messagebox.showwarning("Dファイル確認", f"D_pathが存在しません。\n{d}")
            return

        data = Path(d).read_bytes()
        candidates = self._available_encoding_candidates([
            "mbcs", "cp932", "shift_jis", "utf-8", "utf-8-sig", "euc_jp", "iso2022_jp",
        ])

        lines = []
        lines.append("【文字コード診断】")
        lines.append(f"D_path: {d}")
        lines.append("")
        lines.append("score が低いほど文字化けの可能性が低いです。")
        lines.append("全候補で � や ??? が出る場合、Dファイル自体がすでに文字化け保存済みの可能性があります。")
        lines.append("")

        best = None
        for enc in candidates:
            try:
                body = data.decode(enc)
                score = self._mojibake_score(body)
                err = ""
            except Exception as e:
                body = data.decode(enc, errors="replace")
                score = self._mojibake_score(body) + 1000
                err = f" decode_error={type(e).__name__}"

            sample = body[:500].replace("\r", "\\r").replace("\n", "\\n")
            rec = (score, enc, sample, err)
            if best is None or score < best[0]:
                best = rec
            lines.append(f"[{enc}] score={score}{err}")
            lines.append(sample)
            lines.append("-" * 80)

        if best:
            lines.insert(5, f"推定候補: {best[1]}  score={best[0]}")
            lines.insert(6, "")

        self.detail.delete("1.0", tk.END)
        self.detail.insert("1.0", "\n".join(lines))
        self.status.config(text=f"文字コード診断を表示しました: {self._norm_rel(row.get('rel_path') or '')}")

    def reload_d_with_selected_encoding(self):
        """
        文字化け時に、左の文字コード選択を変えてDを再読込する。
        """
        self.load_selected_d_into_editor()

    def load_selected_d_into_editor(self):
        row = self.selected_row()
        if not row:
            return
        if not self._is_text_row(row):
            messagebox.showinfo("対象外", "UI内編集はテキストファイル向けです。ExcelはHTML差分で確認してください。")
            return

        d = self._path_from_row(row, "D_path")
        if not d or not Path(d).exists():
            messagebox.showwarning("Dファイル確認", f"D_pathが存在しません。\n{d}")
            return

        body, enc = self._read_text_file(d)
        self.editor.delete("1.0", tk.END)
        self.editor.insert("1.0", body)
        self.editor.edit_reset()

        self.editor_path = d
        self.editor_encoding = enc
        self.editor_hash_before = self._sha256(d)
        self.editor_mtime_before = self._mtime(d)
        rel = self._norm_rel(row.get("rel_path") or "")
        warn = "  ※文字化け疑いあり" if self.editor_mojibake_warning else ""
        self.editor_label.config(text=f"D編集中: {rel}   encoding={enc}   mtime={self.editor_mtime_before}{warn}")

        if self.editor_mojibake_warning:
            messagebox.showwarning(
                "文字化け確認",
                "このファイルは文字化けの可能性があります。\n\n"
                f"encoding={enc}\n"
                f"{rel}\n\n"
                "表示内容を確認してから保存してください。\n"
                "全ての文字コードで直らない場合、Dファイル自体が既に文字化け保存済みの可能性があります。"
            )

        self._apply_editor_highlight(row)
        self._update_detail_view(row)
        self.status.config(text=f"DをUIに読み込みました: {rel}")

    def save_editor_to_d(self):
        row = self.selected_row()
        if not row:
            return
        d = self._path_from_row(row, "D_path")
        if not d or not Path(d).exists():
            messagebox.showwarning("Dファイル確認", f"D_pathが存在しません。\n{d}")
            return

        if self.editor_path and str(Path(self.editor_path)) != str(Path(d)):
            if not messagebox.askyesno("D保存確認", f"UI読込中のDと選択Dが違います。\n\nUI: {self.editor_path}\n選択: {d}\n\n選択Dへ保存しますか？"):
                return

        rel = self._norm_rel(row.get("rel_path") or "")

        if self.editor_mojibake_warning:
            if not messagebox.askyesno(
                "文字化け疑いあり",
                "このファイルは文字化けしている可能性があります。\n"
                "このまま保存すると、Dファイルを文字化け状態で上書きする恐れがあります。\n\n"
                f"{rel}\n"
                f"encoding={self.editor_encoding}\n\n"
                "それでも保存しますか？"
            ):
                return

        if not messagebox.askyesno("D保存", f"UI内エディタの内容でDファイルを上書き保存します。\n\n{rel}\n\n続行しますか？"):
            return

        before_mtime = self._mtime(d)
        before_hash = self._sha256(d)

        body = self.editor.get("1.0", "end-1c")
        Path(d).write_text(body, encoding=self.editor_encoding or "utf-8", newline="")

        after_mtime = self._mtime(d)
        after_hash = self._sha256(d)
        self._append_log("save_d_from_ui", row, mode="ui_editor_save")

        detail_log = self._manual_log_path().with_name("manual_conflict_edit_detail_log.csv")
        fields = ["timestamp", "rel_path", "D_path", "encoding", "D_mtime_before", "D_sha256_before", "D_mtime_after", "D_sha256_after"]
        write_header = not detail_log.exists()
        with detail_log.open("a", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=fields)
            if write_header:
                w.writeheader()
            w.writerow({
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "rel_path": rel,
                "D_path": d,
                "encoding": self.editor_encoding,
                "D_mtime_before": before_mtime,
                "D_sha256_before": before_hash,
                "D_mtime_after": after_mtime,
                "D_sha256_after": after_hash,
            })

        self.editor_label.config(text=f"D保存済み: {rel}   encoding={self.editor_encoding}   mtime={after_mtime}")
        self._apply_editor_highlight(row)
        self._update_detail_view(row)
        self.status.config(text=f"Dへ保存しました: {rel}")

    def _changed_lines_vs_ref(self, ref_path: str, d_lines: list[str]) -> set[int]:
        ref_lines = self._safe_lines(ref_path)
        if not ref_lines or not d_lines:
            return set()
        sm = difflib.SequenceMatcher(None, ref_lines, d_lines, autojunk=False)
        out = set()
        for tag, _i1, _i2, j1, j2 in sm.get_opcodes():
            if tag in ("replace", "insert"):
                out.update(range(j1 + 1, j2 + 1))
        return out

    def _marker_lines(self, lines: list[str]) -> set[int]:
        markers = ("<<<<<<<", "=======", ">>>>>>>")
        return {i for i, line in enumerate(lines, start=1) if any(line.strip().startswith(m) for m in markers)}

    def _apply_editor_highlight(self, row: dict[str, str]):
        body = self.editor.get("1.0", "end-1c")
        lines = body.splitlines()

        self.editor.tag_delete("conflict_red")
        self.editor.tag_delete("apply_orange")
        self.editor.tag_configure("conflict_red", background="#ffd6d6", foreground="#7f1d1d")
        self.editor.tag_configure("apply_orange", background="#ffedd5")

        c_path = self._path_from_row(row, "C_path")
        orange = sorted(self._changed_lines_vs_ref(c_path, lines))
        red = sorted(self._marker_lines(lines))

        for n in orange:
            self.editor.tag_add("apply_orange", f"{n}.0", f"{n}.end")
        for n in red:
            self.editor.tag_add("conflict_red", f"{n}.0", f"{n}.end")

        self._last_editor_orange_lines = orange
        self._last_editor_red_lines = red

    def _update_detail_view(self, row: dict[str, str]):
        rel = self._norm_rel(row.get("rel_path") or "")
        a = self._path_from_row(row, "A_path")
        b = self._path_from_row(row, "B_path")
        c = self._path_from_row(row, "C_path")
        d = self._path_from_row(row, "D_path")
        patch_path = self._patch_path_for_row(row)

        red = self._last_editor_red_lines
        orange = self._last_editor_orange_lines

        def short(nums):
            if not nums:
                return "-"
            s = ", ".join(map(str, nums[:60]))
            if len(nums) > 60:
                s += f", ... ({len(nums)} lines)"
            return s

        header = [
            "【選択ファイル】",
            f"rel_path        : {rel}",
            f"abc_state       : {row.get('abc_state') or row.get('analysis_abc_state') or row.get('rule_abc_state') or ''}",
            f"action          : {row.get('action', '')}",
            f"check_result    : {row.get('check_result', '')}",
            f"A_path          : {a}",
            f"B_path          : {b}",
            f"C_path          : {c}",
            f"D_path          : {d}",
            f"patch_direction : {self.patch_direction_var.get()} ({self._direction_label()})",
            f"patch_context   : {self._patch_context()}",
            f"patch_path      : {patch_path or ''}",
            f"encoding        : {self.editor_encoding}",
            f"mojibake_warn   : {self.editor_mojibake_warning}",
            "",
            "【簡易ミニマップ】",
            f"赤: conflict marker行       : {short(red)}",
            f"橙: C→Dで変更/追加されたD行 : {short(orange)}",
            "",
            "============================================================",
            f"patchビューア {self.patch_direction_var.get()} / {self._direction_label()}",
            "============================================================",
            "",
        ]

        body = "\n".join(header) + self._read_patch_for_row(row)
        self.detail.delete("1.0", tk.END)
        self.detail.insert("1.0", body)
        self._colorize_detail()
        self._jump_index = -1
        self._update_jump_label()

    def refresh_patch_view(self):
        row = self.selected_row_silent()
        if not row:
            return
        try:
            self._write_patch_for_row(row)
            self._apply_editor_highlight(row)
            self._update_detail_view(row)
        except Exception as e:
            messagebox.showerror("patch表示更新エラー", str(e))

    def _colorize_detail(self):
        for tag in ("diff_add", "diff_del", "diff_hdr", "current_patch_hunk"):
            self.detail.tag_delete(tag)
        self.detail.tag_configure("diff_add", background="#dcfce7")
        self.detail.tag_configure("diff_del", background="#fee2e2")
        self.detail.tag_configure("diff_hdr", background="#e0f2fe")
        line_count = int(self.detail.index("end-1c").split(".")[0])
        for n in range(1, line_count + 1):
            line = self.detail.get(f"{n}.0", f"{n}.end")
            if line.startswith("+") and not line.startswith("+++"):
                self.detail.tag_add("diff_add", f"{n}.0", f"{n}.end")
            elif line.startswith("-") and not line.startswith("---"):
                self.detail.tag_add("diff_del", f"{n}.0", f"{n}.end")
            elif line.startswith("@@") or line.startswith("--- ") or line.startswith("+++ "):
                self.detail.tag_add("diff_hdr", f"{n}.0", f"{n}.end")

    # ------------------------------------------------------------------
    # Jump
    # ------------------------------------------------------------------
    def _patch_hunk_lines(self) -> list[int]:
        """
        右下の patch / 差分ビューア(self.detail)内のジャンプ対象行を返す。

        対象:
          - @@ で始まる hunk 行
          - + で始まる追加行。ただし +++ ヘッダは除外
          - - で始まる削除行。ただし --- ヘッダは除外

        注意:
          差分移動ボタンは右下 patch / 差分ビューア専用。
          右上の生成D編集欄(self.editor)は移動対象にしない。
        """
        out: list[int] = []
        try:
            line_count = int(self.detail.index("end-1c").split(".")[0])
            for n in range(1, line_count + 1):
                line = self.detail.get(f"{n}.0", f"{n}.end")
                if line.startswith("@@ "):
                    out.append(n)
                elif line.startswith("+") and not line.startswith("+++"):
                    out.append(n)
                elif line.startswith("-") and not line.startswith("---"):
                    out.append(n)
        except Exception:
            pass
        return out

    def _editor_targets(self) -> list[int]:
        """
        右上の生成D編集欄側の候補行。

        互換のため関数は残すが、差分移動ボタンでは使用しない。
        差分移動は右下 patch / 差分ビューアだけを対象にする。
        """
        return sorted(set(self._last_editor_red_lines + self._last_editor_orange_lines))

    def _update_jump_label(self):
        patch_targets = self._patch_hunk_lines()
        total = len(patch_targets)
        if total <= 0:
            self.jump_label.config(text="差分: - / -")
            return
        idx = max(0, min(getattr(self, "_jump_index", 0), total - 1))
        self._jump_index = idx
        self.jump_label.config(text=f"差分: {idx + 1} / {total}")

    def jump_diff(self, step: int):
        """
        差分移動 前へ/次へ。

        対象は右下の patch / 差分ビューア(self.detail)のみ。
        右上の生成D編集欄(self.editor)はスクロール・フォーカス移動しない。
        """
        patch_targets = self._patch_hunk_lines()
        total = len(patch_targets)
        if total <= 0:
            messagebox.showinfo("差分ジャンプ", "右下のpatch/差分ビューアにジャンプ対象がありません。")
            return

        cur = getattr(self, "_jump_index", -1)
        cur = (cur + step) % total if cur >= 0 else (0 if step >= 0 else total - 1)
        self._jump_index = cur

        line = patch_targets[cur]
        self.detail.see(f"{line}.0")
        self.detail.mark_set("insert", f"{line}.0")
        self.detail.focus_set()

        self.detail.tag_delete("current_patch_hunk")
        self.detail.tag_configure("current_patch_hunk", background="#fde68a")
        self.detail.tag_add("current_patch_hunk", f"{line}.0", f"{line}.end")

        self._update_jump_label()


    # ------------------------------------------------------------------
    # Confirm / WinMerge / Misc
    # ------------------------------------------------------------------
    def _confirmed_relpaths(self) -> set[str]:
        log = self._manual_log_path()
        if not log.exists():
            return set()
        out = set()
        for r in self._read_csv(log):
            if (r.get("event") or "") in {"confirmed", "save_d_from_ui"}:
                rel = self._norm_rel(r.get("rel_path") or "")
                if rel:
                    out.add(rel)
        return out

    def restore_confirmed_marks(self):
        confirmed = self._confirmed_relpaths()
        count = 0
        for iid in self.tree.get_children():
            vals = list(self.tree.item(iid, "values"))
            if len(vals) < 1:
                continue
            rel = self._norm_rel(str(vals[0]).replace("✓ ", "", 1))
            if rel in confirmed and not str(vals[0]).startswith("✓ "):
                vals[0] = "✓ " + str(vals[0])
                self.tree.item(iid, values=vals)
                count += 1
        self.status.config(text=f"確認済み✓を復元しました: {count}件")

    def mark_selected_confirmed(self):
        row = self.selected_row()
        if not row:
            return
        rel = self._norm_rel(row.get("rel_path") or "")
        if not messagebox.askyesno("確認済み", f"このコンフリクトを確認済みとして記録しますか？\n\n{rel}"):
            return
        self._append_log("confirmed", row, mode="manual_confirmed")
        sel = self.tree.selection()
        if sel:
            vals = list(self.tree.item(sel[0], "values"))
            if len(vals) >= 1 and not str(vals[0]).startswith("✓ "):
                vals[0] = "✓ " + str(vals[0])
                self.tree.item(sel[0], values=vals)
        self.status.config(text=f"確認済みにしました: {rel}")

    def open_manual_log(self):
        p = self._manual_log_path()
        if not p.exists():
            messagebox.showinfo("確認ログ", f"確認ログはまだありません。\n{p}")
            return
        self._open_path(p)

    def _default_winmerge(self) -> str:
        for p in [r"C:\Program Files\WinMerge\WinMergeU.exe", r"C:\Program Files (x86)\WinMerge\WinMergeU.exe"]:
            if Path(p).exists():
                return p
        return "WinMergeU.exe"



    def show_color_legend(self):
        messagebox.showinfo(
            "色凡例",
            "【右上: 生成D 編集】\n"
            "橙: C→D変更候補\n"
            "赤: conflict marker\n"
            "黄: 現在行\n\n"
            "【右下: patch / 差分ビューア】\n"
            "赤: 削除行 (-)\n"
            "緑: 追加行 (+)\n"
            "青: hunk行 (@@)\n"
            "黄: 現在ジャンプ行"
        )

    # ------------------------------------------------------------------
    # Git 3way candidate
    # ------------------------------------------------------------------
    def _git_candidate_root(self) -> Path:
        return Path(self.report_dir_var.get().strip()) / "_git3way_candidates"

    def _git_candidate_path_for_row(self, row: dict[str, str]) -> Path:
        rel = self._norm_rel(row.get("rel_path") or "")
        return self._git_candidate_root() / rel

    def _git3way_report_path(self) -> Path:
        return Path(self.report_dir_var.get().strip()) / "git3way_candidate_report.csv"

    def _has_conflict_marker_bytes(self, data: bytes) -> bool:
        """
        V22:
          Git標準の conflict marker だけでなく、コメント化された marker も検出する。

          通常:
            <<<<<<<
            =======
            >>>>>>>

          C/C++コメント化された例:
            /*<<<< ours */
            /* ==== */
            /* >>>> theirs */

          WinMergeではコメント無視設定等により「同一」と表示されることがあるため、
          Viewer側では安全側で検出する。
        """
        if not data:
            return False

        # Git標準marker
        if b"<<<<<<<" in data or b"=======" in data or b">>>>>>>" in data:
            return True

        # コメント化/短縮されたmarkerも見る
        text = data.decode("utf-8", errors="replace")
        return bool(self._extract_conflict_marker_lines_from_text(text, max_lines=1))

    def _extract_conflict_marker_lines_from_text(self, text: str, *, max_lines: int = 50) -> list[tuple[int, str, str]]:
        """
        V22:
          conflict marker らしき行を抽出する。

        戻り値:
          [(line_no, marker_type, line_text), ...]

        marker_type:
          ours
          separator
          theirs
          marker
        """
        out: list[tuple[int, str, str]] = []
        if not text:
            return out

        for i, line in enumerate(text.splitlines(), start=1):
            s = line.strip()

            marker_type = ""
            # Git標準 / コメント化の両方を拾う。
            if re.search(r"<{4,}", s):
                marker_type = "ours" if "ours" in s.lower() else "marker"
            elif re.search(r">{4,}", s):
                marker_type = "theirs" if "theirs" in s.lower() else "marker"
            elif re.search(r"={4,}", s):
                marker_type = "separator"

            if marker_type:
                out.append((i, marker_type, line))
                if len(out) >= max_lines:
                    break

        return out

    def _marker_lines_from_file(self, path: Path | None, *, max_lines: int = 50) -> list[tuple[int, str, str]]:
        if not path or not path.exists() or not path.is_file():
            return []
        try:
            data = path.read_bytes()
        except Exception:
            return []
        text = data.decode("utf-8", errors="replace")
        return self._extract_conflict_marker_lines_from_text(text, max_lines=max_lines)

    def _line_looks_like_comment_marker(self, line: str) -> bool:
        """
        V22:
          markerがコメント化されているかをざっくり判定する。
        """
        s = line.strip()
        return (
            s.startswith("/*")
            or s.startswith("*")
            or s.startswith("//")
            or s.endswith("*/")
            or "/*" in s
            or "*/" in s
        )

    def _git_candidate_compare_summary(self, row: dict[str, str]) -> dict[str, object]:
        """
        V22:
          WinMergeの表示結果とは独立して、DとGit候補を厳密チェックする。

        見るもの:
          - バイト完全一致
          - SHA256
          - D側marker有無
          - Git候補側marker有無
          - コメント内markerの有無
        """
        rel = self._norm_rel(row.get("rel_path") or "")
        d_text = self._path_from_row(row, "D_path")
        d_path = Path(d_text) if d_text else None
        status, note, candidate_path = self._git_candidate_status_for_row(row)

        d_exists = bool(d_path and d_path.exists() and d_path.is_file())
        c_exists = bool(candidate_path and candidate_path.exists() and candidate_path.is_file())

        d_sha = self._sha256(str(d_path)) if d_exists else ""
        cand_sha = self._sha256(str(candidate_path)) if c_exists else ""

        strict_same = bool(d_exists and c_exists and d_sha and cand_sha and d_sha == cand_sha)

        d_markers = self._marker_lines_from_file(d_path, max_lines=50) if d_exists else []
        cand_markers = self._marker_lines_from_file(candidate_path, max_lines=50) if c_exists else []

        d_comment_marker = any(self._line_looks_like_comment_marker(line) for _no, _typ, line in d_markers)
        cand_comment_marker = any(self._line_looks_like_comment_marker(line) for _no, _typ, line in cand_markers)

        return {
            "rel_path": rel,
            "status": status,
            "note": note,
            "d_path": d_path,
            "candidate_path": candidate_path,
            "d_exists": d_exists,
            "candidate_exists": c_exists,
            "d_sha": d_sha,
            "candidate_sha": cand_sha,
            "strict_same": strict_same,
            "d_markers": d_markers,
            "candidate_markers": cand_markers,
            "d_has_marker": bool(d_markers),
            "candidate_has_marker": bool(cand_markers),
            "d_comment_marker": d_comment_marker,
            "candidate_comment_marker": cand_comment_marker,
        }

    def _format_marker_lines_for_detail(self, markers: list[tuple[int, str, str]], *, limit: int = 12) -> list[str]:
        if not markers:
            return ["  なし"]
        out = []
        for line_no, marker_type, line in markers[:limit]:
            out.append(f"  L{line_no} [{marker_type}] {line[:180]}")
        if len(markers) > limit:
            out.append(f"  ... 他 {len(markers) - limit} 行")
        return out

    def _git_candidate_compare_summary_lines(self, row: dict[str, str]) -> list[str]:
        """
        V22:
          detail欄に表示する厳密チェック結果。
        """
        s = self._git_candidate_compare_summary(row)

        strict_same = "YES" if s["strict_same"] else "NO"
        d_marker = "YES" if s["d_has_marker"] else "NO"
        cand_marker = "YES" if s["candidate_has_marker"] else "NO"
        d_comment = "YES" if s["d_comment_marker"] else "NO"
        cand_comment = "YES" if s["candidate_comment_marker"] else "NO"

        lines = [
            "【D vs Git候補 厳密チェック】",
            "※WinMergeの「同一」表示とは独立して、Viewer側でバイト比較とmarker検出を行います。",
            f"rel_path              : {s['rel_path']}",
            f"Git候補status         : {s['status']}",
            f"Dファイル存在         : {'YES' if s['d_exists'] else 'NO'}",
            f"Git候補存在           : {'YES' if s['candidate_exists'] else 'NO'}",
            f"バイト完全一致/SHA一致: {strict_same}",
            f"D側marker             : {d_marker}",
            f"Git候補側marker       : {cand_marker}",
            f"D側コメント内marker   : {d_comment}",
            f"Git候補コメント内marker: {cand_comment}",
            f"D_sha256              : {s['d_sha']}",
            f"Git_sha256            : {s['candidate_sha']}",
            "",
        ]

        if s["strict_same"] and (s["d_has_marker"] or s["candidate_has_marker"]):
            lines += [
                "【判定】",
                "DとGit候補はバイト完全一致していますが、markerらしき行があります。",
                "WinMergeで「同一」と表示されても、Gitが迷った痕跡が残っている可能性があります。",
                "コメント内markerの場合、ビルド上は問題にならない場合もありますが、確認対象として扱ってください。",
                "",
            ]
        elif s["candidate_has_marker"]:
            lines += [
                "【判定】",
                "Git候補側にmarkerらしき行があります。",
                "Git候補をそのままDへ上書き反映する場合は、Dにmarkerが入る可能性があります。",
                "",
            ]
        elif not s["strict_same"]:
            lines += [
                "【判定】",
                "DとGit候補は厳密には一致していません。",
                "WinMerge設定で一部差分が無視される可能性があるため、必要に応じて設定も確認してください。",
                "",
            ]
        else:
            lines += [
                "【判定】",
                "DとGit候補はバイト完全一致し、markerらしき行も見つかりませんでした。",
                "",
            ]

        lines += [
            "【D側 marker行】",
            *self._format_marker_lines_for_detail(s["d_markers"]),
            "",
            "【Git候補側 marker行】",
            *self._format_marker_lines_for_detail(s["candidate_markers"]),
            "",
        ]

        return lines

    def _check_git_available(self) -> bool:
        try:
            r = subprocess.run(["git", "--version"], capture_output=True, text=True)
            return r.returncode == 0
        except Exception:
            return False

    def _run_git_bytes(self, args: list[str], cwd: Path) -> subprocess.CompletedProcess:
        return subprocess.run(["git"] + args, cwd=str(cwd), capture_output=True)

    def _append_git3way_report(
        self,
        *,
        row: dict[str, str],
        status: str,
        candidate_path: str = "",
        git_returncode: str = "",
        has_conflict_marker: bool = False,
        note: str = "",
        stdout: bytes = b"",
        stderr: bytes = b"",
        git_command_history: list[str] | None = None,
        git_3way_command: str = "",
    ) -> None:
        report = self._git3way_report_path()
        report.parent.mkdir(parents=True, exist_ok=True)
        rec = {
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "rel_path": self._norm_rel(row.get("rel_path") or ""),
            "status": status,
            "candidate_path": candidate_path,
            "A_path": self._path_from_row(row, "A_path"),
            "B_path": self._path_from_row(row, "B_path"),
            "C_path": self._path_from_row(row, "C_path"),
            "D_path": self._path_from_row(row, "D_path"),
            "git_returncode": str(git_returncode),
            "has_conflict_marker": "1" if has_conflict_marker else "0",
            "note": note,
            # V17 evidence fields:
            "実行方式": "Git apply --3way方式",
            "処理フロー": "Aをbase commit -> A/B差分patch作成 -> Cへgit apply --3way適用 -> Git候補保存",
            "Gitコマンド履歴": " | ".join(git_command_history or []),
            "Git_3wayコマンド": git_3way_command,
            "stdout": stdout.decode("utf-8", errors="replace")[-2000:] if stdout else "",
            "stderr": stderr.decode("utf-8", errors="replace")[-2000:] if stderr else "",
        }
        fields = list(rec.keys())
        write_header = not report.exists()
        with report.open("a", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
            if write_header:
                w.writeheader()
            w.writerow(rec)

    def _make_git3way_candidate(self, row: dict[str, str]) -> tuple[str, Path | None, str]:
        """
        V18:
          選択中1ファイルについてGit 3way候補を作成する。

        処理フロー:
          1. 一時Git repo作成
          2. Aをbase commit
          3. Bとの差分から A→B patch をgit diffで作成
          4. Cをworking treeへ配置
          5. git add . でC状態をindexに反映
             - これにより git apply --3way 時の "does not match index" を防ぐ
          6. git apply --ignore-whitespace --3way patch
          7. 結果をGit候補として保存

        注意:
          この時点では生成Dは上書きしない。
        """
        rel = self._norm_rel(row.get("rel_path") or "")
        a_path = Path(self._path_from_row(row, "A_path"))
        b_path = Path(self._path_from_row(row, "B_path"))
        c_path = Path(self._path_from_row(row, "C_path"))
        d_path = Path(self._path_from_row(row, "D_path"))

        git_command_history: list[str] = []

        def git_3way_command_text() -> str:
            return next((c for c in git_command_history if " apply " in c and " --3way" in c), "")

        def append_report(
            *,
            status: str,
            candidate_path_text: str = "",
            git_returncode: str = "",
            has_conflict_marker: bool = False,
            note: str = "",
            stdout: bytes = b"",
            stderr: bytes = b"",
        ) -> None:
            self._append_git3way_report(
                row=row,
                status=status,
                candidate_path=candidate_path_text,
                git_returncode=git_returncode,
                has_conflict_marker=has_conflict_marker,
                note=note,
                stdout=stdout,
                stderr=stderr,
                git_command_history=git_command_history,
                git_3way_command=git_3way_command_text(),
            )

        missing = []
        for label, p in (("A", a_path), ("B", b_path), ("C", c_path), ("D", d_path)):
            if not str(p) or not p.exists() or not p.is_file():
                missing.append(f"{label}: {p}")
        if missing:
            append_report(status="MISSING_PATH", note=" | ".join(missing))
            return "MISSING_PATH", None, "必要ファイルが見つかりません: " + " | ".join(missing)

        if not self._check_git_available():
            append_report(status="NO_GIT", note="gitコマンドが見つかりません")
            return "NO_GIT", None, "gitコマンドが見つかりません。"

        candidate_path = self._git_candidate_path_for_row(row)
        candidate_path.parent.mkdir(parents=True, exist_ok=True)

        tmp_obj = tempfile.TemporaryDirectory(prefix="conflict_viewer_git3way_")
        tmp_dir = Path(tmp_obj.name)
        stdout_all = b""
        stderr_all = b""

        def record_git_command(args: list[str]) -> None:
            try:
                cmd_text = shell_join(["git"] + args)
            except Exception:
                cmd_text = "git " + " ".join(str(x) for x in args)
            git_command_history.append(cmd_text)
            print(f"[Git3Way] execute: {cmd_text}")

        def run_git(args: list[str]) -> subprocess.CompletedProcess:
            nonlocal stdout_all, stderr_all
            record_git_command(args)
            r = self._run_git_bytes(args, tmp_dir)
            stdout_all += r.stdout or b""
            stderr_all += r.stderr or b""
            return r

        try:
            work_file = tmp_dir / rel
            work_file.parent.mkdir(parents=True, exist_ok=True)

            r = run_git(["init"])
            if r.returncode != 0:
                append_report(status="GIT_FAILED", git_returncode=r.returncode, note="git init failed", stdout=stdout_all, stderr=stderr_all)
                return "GIT_FAILED", None, "git init failed"

            run_git(["config", "user.email", "conflict-viewer@local"])
            run_git(["config", "user.name", "ConflictViewer"])

            # 1. Aをbase commit
            work_file.write_bytes(a_path.read_bytes())
            r = run_git(["add", "."])
            if r.returncode != 0:
                append_report(status="GIT_FAILED", git_returncode=r.returncode, note="git add A failed", stdout=stdout_all, stderr=stderr_all)
                return "GIT_FAILED", None, "git add A failed"

            r = run_git(["commit", "-m", "base_A"])
            if r.returncode != 0:
                append_report(status="GIT_FAILED", git_returncode=r.returncode, note="git commit base_A failed", stdout=stdout_all, stderr=stderr_all)
                return "GIT_FAILED", None, "git commit base_A failed"

            # 2. A→B patchをGit自身で生成
            work_file.write_bytes(b_path.read_bytes())
            diff_args = ["diff", "--binary", "--full-index", "--no-ext-diff", "--", rel.replace("\\", "/")]
            r = run_git(diff_args)
            if r.returncode != 0:
                append_report(status="GIT_FAILED", git_returncode=r.returncode, note="git diff A_to_B failed", stdout=stdout_all, stderr=stderr_all)
                return "GIT_FAILED", None, "git diff A_to_B failed"

            patch_bytes = r.stdout or b""
            if not patch_bytes.strip():
                candidate_path.write_bytes(c_path.read_bytes())
                if _cv_git_marker_v8_is_enabled(self):
                    _removed = _cv_git_marker_v8_strip_one_file(candidate_path)
                    _cv_git_marker_v8_log(self, f"[Git 3way候補] コンパイル用にGitマーカー除去(今回ファイルのみ): file={candidate_path}, removed_lines={_removed}\n")

                append_report(
                    status="OK_NO_DIFF",
                    candidate_path_text=str(candidate_path),
                    git_returncode=0,
                    note="A/B差分なし。Cを候補として保存。",
                    stdout=stdout_all,
                    stderr=stderr_all,
                )
                return "OK_NO_DIFF", candidate_path, "A/B差分なし。CをGit候補として保存しました。"

            patch_file = tmp_dir / "_a_to_b.patch"
            patch_file.write_bytes(patch_bytes)

            # 3. working treeをいったんAに戻し、Cを配置
            r = run_git(["reset", "--hard", "HEAD"])
            if r.returncode != 0:
                append_report(status="GIT_FAILED", git_returncode=r.returncode, note="git reset failed", stdout=stdout_all, stderr=stderr_all)
                return "GIT_FAILED", None, "git reset failed"

            work_file.write_bytes(c_path.read_bytes())

            # 4. C状態をindexへ反映
            #    git apply --3way はindex状態を参照するため、これを行わないと
            #    "does not match index" になりやすい。
            r = run_git(["add", "."])
            if r.returncode != 0:
                append_report(status="GIT_FAILED", git_returncode=r.returncode, note="git add C failed", stdout=stdout_all, stderr=stderr_all)
                return "GIT_FAILED", None, "git add C failed"

            # 5. A→B patchをC状態へ3way適用
            apply_args = ["apply", "--ignore-whitespace", "--3way", str(patch_file)]
            r = run_git(apply_args)

            if not work_file.exists():
                append_report(status="GIT_FAILED", git_returncode=r.returncode, note="result file missing", stdout=stdout_all, stderr=stderr_all)
                return "GIT_FAILED", None, "git apply後の結果ファイルが見つかりません。"

            result_bytes = work_file.read_bytes()
            has_marker = self._has_conflict_marker_bytes(result_bytes)

            if has_marker:
                candidate_path.write_bytes(result_bytes)
                if _cv_git_marker_v8_is_enabled(self):
                    _removed = _cv_git_marker_v8_strip_one_file(candidate_path)
                    _cv_git_marker_v8_log(self, f"[Git 3way候補] コンパイル用にGitマーカー除去(今回ファイルのみ): file={candidate_path}, removed_lines={_removed}\n")

                append_report(
                    status="CONFLICT_MARKER",
                    candidate_path_text=str(candidate_path),
                    git_returncode=r.returncode,
                    has_conflict_marker=True,
                    note="Git結果にコンフリクトマーカーあり。候補は確認用に保存。",
                    stdout=stdout_all,
                    stderr=stderr_all,
                )
                return "CONFLICT_MARKER", candidate_path, "Git結果にコンフリクトマーカーがあります。候補ファイルは保存しました。"

            # returncode != 0 の場合、マーカーが無くてもgit applyが失敗している可能性が高い。
            # ただし結果ファイルは確認用として保存する。
            candidate_path.write_bytes(result_bytes)
            if _cv_git_marker_v8_is_enabled(self):
                    _removed = _cv_git_marker_v8_strip_one_file(candidate_path)
                    _cv_git_marker_v8_log(self, f"[Git 3way候補] コンパイル用にGitマーカー除去(今回ファイルのみ): file={candidate_path}, removed_lines={_removed}\n")


            if r.returncode == 0:
                append_report(
                    status="OK",
                    candidate_path_text=str(candidate_path),
                    git_returncode=r.returncode,
                    has_conflict_marker=False,
                    note="Git 3way候補作成成功",
                    stdout=stdout_all,
                    stderr=stderr_all,
                )
                return "OK", candidate_path, "Git 3way候補作成成功"

            append_report(
                status="GIT_APPLY_FAILED",
                candidate_path_text=str(candidate_path),
                git_returncode=r.returncode,
                has_conflict_marker=False,
                note=f"git apply --3way failed. returncode={r.returncode}. 候補は確認用に保存。",
                stdout=stdout_all,
                stderr=stderr_all,
            )
            return "GIT_APPLY_FAILED", candidate_path, f"git apply --3way が失敗しました。returncode={r.returncode}。候補は確認用に保存しました。"

        except Exception as e:
            append_report(status="GIT_FAILED", note=f"exception: {e}", stdout=stdout_all, stderr=stderr_all)
            return "GIT_FAILED", None, f"例外: {e}"

        finally:
            try:
                tmp_obj.cleanup()
            except Exception:
                pass


    def _git3way_report_rows_for_rel(self, rel: str) -> list[dict[str, str]]:
        """
        V19:
          git3way_candidate_report.csv から、選択rel_pathに対応する履歴を取得する。
          同一ファイルで複数回候補作成している場合は、末尾を最新扱いにする。
        """
        report = self._git3way_report_path()
        if not report.exists():
            return []

        rel_norm = self._norm_rel(rel)
        rows = []
        for r in self._read_csv(report):
            r_rel = self._norm_rel(r.get("rel_path") or "")
            if r_rel == rel_norm:
                rows.append(r)
        return rows

    def _latest_git3way_report_for_row(self, row: dict[str, str]) -> dict[str, str] | None:
        rel = self._norm_rel(row.get("rel_path") or "")
        rows = self._git3way_report_rows_for_rel(rel)
        return rows[-1] if rows else None

    def _candidate_has_conflict_marker(self, candidate_path: Path | None) -> bool:
        if not candidate_path or not candidate_path.exists() or not candidate_path.is_file():
            return False
        try:
            return self._has_conflict_marker_bytes(candidate_path.read_bytes())
        except Exception:
            return False

    def _git_candidate_status_for_row(self, row: dict[str, str]) -> tuple[str, str, Path | None]:
        """
        V19:
          選択行のGit候補状態を返す。

        戻り値:
          (status, note, candidate_path)

        status例:
          NOT_CREATED
          OK
          OK_NO_DIFF
          CONFLICT_MARKER
          GIT_APPLY_FAILED
          GIT_FAILED
          MISSING_PATH
          NO_GIT
        """
        candidate_path = self._git_candidate_path_for_row(row)
        latest = self._latest_git3way_report_for_row(row)

        if latest:
            status = (latest.get("status") or "").strip() or "UNKNOWN"
            note = latest.get("note") or ""
            cand_text = (latest.get("candidate_path") or "").strip()
            if cand_text:
                candidate_path = Path(cand_text)

            # report上OKでも、候補ファイルにmarkerが残っていれば安全側でCONFLICT_MARKER扱いにする。
            has_marker_report = (latest.get("has_conflict_marker") or "").strip() in {"1", "true", "True", "TRUE", "yes", "YES"}
            if has_marker_report or self._candidate_has_conflict_marker(candidate_path):
                return "CONFLICT_MARKER", note or "Git候補にコンフリクトマーカーがあります。", candidate_path

            return status, note, candidate_path

        if candidate_path.exists():
            if self._candidate_has_conflict_marker(candidate_path):
                return "CONFLICT_MARKER", "Git候補ファイルにコンフリクトマーカーがあります。", candidate_path
            return "UNKNOWN", "Git候補ファイルはありますが、git3way_candidate_report.csvに履歴がありません。", candidate_path

        return "NOT_CREATED", "Git候補はまだ作成されていません。", None

    def _is_git_candidate_apply_allowed(self, status: str) -> bool:
        """
        V20:
          通常反映として安全に扱えるGit候補ステータス。
          CONFLICT_MARKER等は「強制反映」扱いにし、2段階警告を出す。
        """
        return status in {"OK", "OK_NO_DIFF"}

    def _is_git_candidate_force_apply_status(self, status: str) -> bool:
        """
        V20:
          候補ファイルが存在する場合に、警告付きでDへ上書き反映できる状態。
          Git失敗系でも候補ファイルが保存されているケースはあるため、
          最終的には候補ファイルの存在確認と2段階警告で制御する。
        """
        return status in {"CONFLICT_MARKER", "GIT_APPLY_FAILED", "UNKNOWN"}

    def update_git_candidate_status(self, row: dict[str, str] | None = None):
        """
        V19:
          画面下部にGit候補ステータスを表示し、
          Git候補をDへ反映ボタンを安全側に制御する。
        """
        if row is None:
            row = self.selected_row_silent()

        if not row:
            self.git_candidate_status_var.set("Git候補ステータス: 未選択")
            if hasattr(self, "btn_apply_git_candidate"):
                self.btn_apply_git_candidate.configure(state="disabled")
            return

        if not self._is_text_row(row):
            self.git_candidate_status_var.set("Git候補ステータス: 対象外（テキスト以外）")
            if hasattr(self, "btn_apply_git_candidate"):
                self.btn_apply_git_candidate.configure(state="disabled")
            return

        status, note, candidate_path = self._git_candidate_status_for_row(row)
        allowed = self._is_git_candidate_apply_allowed(status)
        force_allowed = self._is_git_candidate_force_apply_status(status) and bool(candidate_path and candidate_path.exists())

        if hasattr(self, "btn_apply_git_candidate"):
            self.btn_apply_git_candidate.configure(state=("normal" if (allowed or force_allowed) else "disabled"))

        if status == "NOT_CREATED":
            fg = "#555555"
            label = "Git候補ステータス: 未作成"
        elif status in {"OK", "OK_NO_DIFF"}:
            fg = "#166534"
            label = f"Git候補ステータス: {status} / D反映可"
        elif status == "CONFLICT_MARKER":
            fg = "#b91c1c"
            label = "Git候補ステータス: CONFLICT_MARKER / 強制反映は要注意"
        elif force_allowed:
            fg = "#b45309"
            label = f"Git候補ステータス: {status} / 強制反映は要注意"
        else:
            fg = "#b45309"
            label = f"Git候補ステータス: {status} / D反映不可"

        if candidate_path:
            label += f"  ({candidate_path.name})"

        # V22: WinMerge表示とは別に、D/Git候補の厳密一致とmarker有無を短く表示
        try:
            summary = self._git_candidate_compare_summary(row)
            if summary.get("candidate_exists"):
                label += f" / 厳密一致={'YES' if summary.get('strict_same') else 'NO'}"
                if summary.get("d_has_marker") or summary.get("candidate_has_marker"):
                    label += " / markerあり"
        except Exception:
            pass

        self.git_candidate_status_var.set(label)
        if hasattr(self, "git_candidate_status_label"):
            self.git_candidate_status_label.configure(foreground=fg)

    def _show_git_candidate_status_detail(self, row: dict[str, str]):
        """
        V19:
          detail欄にGit候補ステータスの説明を表示する。
        """
        rel = self._norm_rel(row.get("rel_path") or "")
        status, note, candidate_path = self._git_candidate_status_for_row(row)
        latest = self._latest_git3way_report_for_row(row)

        lines = [
            "【Git候補ステータス】",
            f"rel_path : {rel}",
            f"status   : {status}",
            f"candidate: {candidate_path or ''}",
            f"note     : {note}",
            "",
        ]

        # V22: WinMergeの同一表示に頼らない厳密チェックを先に表示
        lines += self._git_candidate_compare_summary_lines(row)

        if status == "CONFLICT_MARKER":
            lines += [
                "【重要】",
                "Git 3wayでも自動解決できず、候補ファイルに conflict marker が残っています。",
                "通常は、このGit候補をそのまま生成Dへ反映することは推奨しません。",
                "ただし、V20では確認目的でDへ上書き反映できます。実行前にDバックアップを自動作成します。",
                "生成D vs Git候補、生成D vs 最新C、A/B/Cの値を確認し、必要に応じて手修正してください。",
                "",
            ]
        elif status in {"OK", "OK_NO_DIFF"}:
            lines += [
                "【判定】",
                "Git候補はDへ反映可能な状態です。",
                "ただし、反映前に「生成D vs Git候補」で内容確認することを推奨します。",
                "",
            ]
        elif status == "NOT_CREATED":
            lines += [
                "【判定】",
                "Git候補はまだ作成されていません。",
                "必要な場合は「Git 3way候補作成」を実行してください。",
                "",
            ]
        else:
            lines += [
                "【判定】",
                "Git候補作成に失敗または不完全な状態です。",
                "この候補のD反映は安全のため禁止しています。",
                "",
            ]

        if latest:
            lines += [
                "【最新のGit実行証跡】",
                f"Git_3wayコマンド : {latest.get('Git_3wayコマンド', '')}",
                f"git_returncode   : {latest.get('git_returncode', '')}",
                f"has_marker       : {latest.get('has_conflict_marker', '')}",
                f"stderr           : {(latest.get('stderr', '') or '')[:1000]}",
                "",
                f"report           : {self._git3way_report_path()}",
            ]

        self.detail.delete("1.0", tk.END)
        self.detail.insert("1.0", "\n".join(lines))

    def create_git3way_candidate_for_selected(self):
        row = self.selected_row()
        if not row:
            return
        if not self._is_text_row(row):
            messagebox.showinfo("対象外", "Git 3way候補作成はテキストファイル向けです。")
            return

        rel = self._norm_rel(row.get("rel_path") or "")
        status, candidate, note = self._make_git3way_candidate(row)

        # >>> PATCH_GIT_MARKER_PER_FILE_AFTER_MAKE_BEGIN
        # V8D:
        # チェックONの場合のみ、今回作成したGit候補ファイルだけ marker 行を削除する。
        # 既存の別ファイルは変更しない。
        try:
            v = getattr(self, "git_marker_strip_var", None)
            if v is not None and bool(v.get()) and candidate:
                removed = _cv_git_marker_patch_strip_conflict_markers_in_one_file_v8d(candidate)
                try:
                    if hasattr(self, "_append_log"):
                        self._append_log(
                            f"[Git 3way候補] コンパイル用にGitマーカー除去(今回ファイルのみ): file={candidate}, removed_lines={removed}\n"
                        )
                    elif hasattr(self, "log_text"):
                        self.log_text.insert(
                            "end",
                            f"[Git 3way候補] コンパイル用にGitマーカー除去(今回ファイルのみ): file={candidate}, removed_lines={removed}\n"
                        )
                except Exception:
                    pass
        except Exception as e:
            try:
                if hasattr(self, "_append_log"):
                    self._append_log(f"[Git 3way候補] Gitマーカー除去エラー: {e}\n")
            except Exception:
                pass
        # <<< PATCH_GIT_MARKER_PER_FILE_AFTER_MAKE_END

        # PATCH_GIT_MARKER_CHECKBOX_V7_DIRECT_HOOK:
        # Git候補作成直後に、チェックONなら report/_git3way_candidates 配下の
        # conflict marker 行だけを削除する。生成D本体には触らない。
        try:
            _v = getattr(self, "git_marker_strip_var", None)
            if _v is not None and bool(_v.get()):
                _cv_git_marker_patch_strip_candidates_if_enabled(self)
                # マーカー除去後の状態を再評価するため、表示ステータス更新は後続でも行う。
        except Exception as _e:
            try:
                self._append_log(f"[Git 3way候補] Gitマーカー除去フック失敗: {_e}\n")
            except Exception:
                pass

        lines = [
            "【Git 3way候補作成結果】",
            f"rel_path : {rel}",
            f"status   : {status}",
            f"candidate: {candidate or ''}",
            f"note     : {note}",
            "",
            "【Git実行証跡】",
            "方式     : Git apply --3way方式",
            "flow     : Aをbase commit → A/B patch作成 → Cへgit apply --3way",
            "command  : git apply --ignore-whitespace --3way _a_to_b.patch",
            "",
            "候補作成だけでは生成Dは上書きしていません。",
            "確認する場合は「生成D vs Git候補」を押してください。",
            "良ければ「Git候補をDへ反映」で生成Dへコピーできます。",
            "",
            f"report   : {self._git3way_report_path()}",
        ]
        self.detail.delete("1.0", tk.END)
        self.detail.insert("1.0", "\n".join(lines))
        self.status.config(text=f"Git 3way候補作成: {rel} status={status}")
        self.update_git_candidate_status(row)

        if status.startswith("OK"):
            messagebox.showinfo("Git 3way候補作成", f"Git候補を作成しました。\n\n{candidate}")
        elif status == "CONFLICT_MARKER":
            messagebox.showwarning("Git 3way候補作成", f"Git結果にコンフリクトマーカーがあります。\n候補は確認用に保存しました。\n\n{candidate}")
        else:
            messagebox.showwarning("Git 3way候補作成", f"Git候補作成に失敗しました。\n\nstatus={status}\n{note}")

    def _existing_git_candidate_for_selected(self) -> tuple[dict[str, str] | None, Path | None]:
        row = self.selected_row()
        if not row:
            return None, None
        p = self._git_candidate_path_for_row(row)
        if not p.exists():
            self.update_git_candidate_status(row)
            messagebox.showinfo(
                "Git候補なし",
                "Git候補ファイルがまだありません。\n\n先に「Git 3way候補作成」を実行してください。"
            )
            return row, None
        self.update_git_candidate_status(row)
        return row, p

    def open_git_candidate_vs_d(self):
        row, cand = self._existing_git_candidate_for_selected()
        if not row or not cand:
            return
        d = self._path_from_row(row, "D_path")
        if not d or not Path(d).exists():
            messagebox.showwarning("Dファイル確認", f"D_pathが存在しません。\n{d}")
            return

        # V22:
        # WinMerge起動前にViewer側の厳密チェックをdetail欄へ表示する。
        # WinMerge設定によってコメント内markerが「同一」扱いになることがあるため。
        self.update_git_candidate_status(row)
        self._show_git_candidate_status_detail(row)

        summary = self._git_candidate_compare_summary(row)
        if summary.get("strict_same") and (summary.get("d_has_marker") or summary.get("candidate_has_marker")):
            messagebox.showwarning(
                "D vs Git候補 厳密チェック",
                "DとGit候補はバイト完全一致していますが、markerらしき行があります。\n\n"
                "WinMergeで「同一」と表示されても、コメント化された conflict marker 等が残っている可能性があります。\n"
                "右下のdetail欄の「D vs Git候補 厳密チェック」を確認してください。"
            )
        elif summary.get("candidate_has_marker"):
            messagebox.showwarning(
                "D vs Git候補 厳密チェック",
                "Git候補側にmarkerらしき行があります。\n\n"
                "WinMergeの表示結果に関わらず、右下のdetail欄の厳密チェックを確認してください。"
            )

        winmerge = self.winmerge_var.get().strip() or "WinMergeU.exe"
        cmd = [
            winmerge,
            "/e", "/u",
            "/dl", "D 生成D",
            "/dr", "Git 3way候補",
            str(d),
            str(cand),
        ]
        subprocess.Popen(cmd)
        self._append_log("open_git_candidate_vs_d", row, mode="git3way_candidate_compare", command=cmd)
        self.status.config(text=f"生成D vs Git候補 をWinMerge起動: {self._norm_rel(row.get('rel_path') or '')}")

    def open_git_candidate_file(self):
        row, cand = self._existing_git_candidate_for_selected()
        if not row or not cand:
            return
        self._open_path(cand)
        self.status.config(text=f"Git候補を開きました: {cand}")

    def _git_apply_backup_root(self) -> Path:
        return Path(self.report_dir_var.get().strip()) / "_git3way_d_backups"

    def _make_backup_path_for_d(self, row: dict[str, str], d_path: str) -> Path:
        rel = self._norm_rel(row.get("rel_path") or "")
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_rel = rel or Path(d_path).name
        return self._git_apply_backup_root() / (safe_rel + f".{stamp}.bak")

    def _remember_git_apply_backup(self, *, row: dict[str, str], d_path: Path, backup_path: Path, candidate_path: Path, status: str):
        self._last_git_apply_backup = {
            "rel_path": self._norm_rel(row.get("rel_path") or ""),
            "D_path": str(d_path),
            "backup_path": str(backup_path),
            "candidate_path": str(candidate_path),
            "status": status,
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        if hasattr(self, "btn_undo_git_apply"):
            self.btn_undo_git_apply.configure(state="normal")

    def apply_git_candidate_to_d(self):
        """
        V20:
          Git候補を生成Dへ上書き反映する。

          - status=OK / OK_NO_DIFF は通常確認1回で反映
          - CONFLICT_MARKER / GIT_APPLY_FAILED / UNKNOWN は強制反映扱い
            2段階警告を出したうえで、Dバックアップ作成後に反映する
          - 反映後は「直前のD反映を取り消し」でバックアップから戻せる
        """
        row, cand = self._existing_git_candidate_for_selected()
        if not row or not cand:
            return

        d = self._path_from_row(row, "D_path")
        if not d or not Path(d).exists():
            messagebox.showwarning("Dファイル確認", f"D_pathが存在しません。\n{d}")
            return

        rel = self._norm_rel(row.get("rel_path") or "")
        status, note, _candidate_path = self._git_candidate_status_for_row(row)
        self.update_git_candidate_status(row)

        is_normal_ok = self._is_git_candidate_apply_allowed(status)
        is_force = not is_normal_ok

        if is_force:
            # 候補ファイルが存在しないものは反映不可
            if not cand.exists():
                messagebox.showwarning(
                    "Git候補をDへ上書き反映できません",
                    "Git候補ファイルが存在しないため、生成Dへ反映できません。\n\n"
                    f"rel_path: {rel}\n"
                    f"status  : {status}\n"
                    f"note    : {note}"
                )
                return

            # 1段階目の強警告
            if not messagebox.askyesno(
                "Git候補をDへ上書き反映（注意）",
                "このGit候補は通常の安全反映対象ではありません。\n\n"
                f"rel_path: {rel}\n"
                f"status  : {status}\n"
                f"note    : {note}\n\n"
                "特に CONFLICT_MARKER の場合、Dファイル内に以下のような行が残る可能性があります。\n"
                "<<<<<<<\n=======\n>>>>>>>\n"
                "またはコメント化された /*<<<< ours */ / /* >>>> theirs */ など。\n\n"
                "WinMergeで同一と表示されても、コメント内markerが残っている場合があります。\n"
                "通常はWinMerge等で確認し、必要箇所だけ手修正する運用を推奨します。\n\n"
                "それでもGit候補で生成Dを上書きしますか？"
            ):
                return

            # 2段階目の最終確認
            if not messagebox.askyesno(
                "最終確認: 生成Dを上書きします",
                "生成DファイルをGit候補で上書きします。\n"
                "反映前にDバックアップを自動作成しますが、Dの内容は即時変更されます。\n\n"
                f"Git候補: {cand}\n"
                f"生成D   : {d}\n\n"
                "本当に続行しますか？"
            ):
                return
        else:
            if not messagebox.askyesno(
                "Git候補をDへ上書き反映",
                "Git 3way候補ファイルで生成Dを上書きします。\n"
                "反映前にDバックアップを自動作成します。\n\n"
                f"rel_path: {rel}\n\n"
                f"Git候補: {cand}\n"
                f"生成D   : {d}\n\n"
                "続行しますか？"
            ):
                return

        d_path = Path(d)
        backup_path = self._make_backup_path_for_d(row, d)
        backup_path.parent.mkdir(parents=True, exist_ok=True)
        backup_path.write_bytes(d_path.read_bytes())

        d_path.write_bytes(cand.read_bytes())
        self._remember_git_apply_backup(
            row=row,
            d_path=d_path,
            backup_path=backup_path,
            candidate_path=cand,
            status=status,
        )

        event_name = "force_apply_git3way_candidate_to_d" if is_force else "apply_git3way_candidate_to_d"
        report_status = "FORCE_APPLIED_TO_D" if is_force else "APPLIED_TO_D"

        self._append_log(event_name, row, mode="git3way_candidate_apply", command=["copy", str(cand), str(d_path)])
        self._append_git3way_report(
            row=row,
            status=report_status,
            candidate_path=str(cand),
            note=f"Git候補をDへ上書き反映。original_status={status}; backup={backup_path}",
        )

        sel = self.tree.selection()
        if sel:
            vals = list(self.tree.item(sel[0], "values"))
            if len(vals) >= 1 and not str(vals[0]).startswith("✓ "):
                vals[0] = "✓ " + str(vals[0])
                self.tree.item(sel[0], values=vals)

        self.load_selected_d_into_editor()
        self.update_git_candidate_status(row)
        self.status.config(text=f"Git候補をDへ上書き反映しました: {rel}")
        messagebox.showinfo(
            "Git候補をDへ上書き反映",
            "反映しました。\n\n"
            f"Dバックアップ:\n{backup_path}\n\n"
            "戻す場合は「直前のD反映を取り消し」を押してください。"
        )

    def undo_last_git_candidate_apply(self):
        """
        V20:
          直前にGit候補をDへ上書き反映した操作を取り消す。
          反映前に自動作成したDバックアップをD_pathへ戻す。
        """
        info = self._last_git_apply_backup
        if not info:
            messagebox.showinfo("取り消し", "取り消し可能な直前のD反映がありません。")
            return

        backup_path = Path(info.get("backup_path", ""))
        d_path = Path(info.get("D_path", ""))
        rel = info.get("rel_path", "")

        if not backup_path.exists():
            messagebox.showwarning("取り消し不可", f"バックアップファイルが見つかりません。\n\n{backup_path}")
            return
        if not d_path.parent.exists():
            messagebox.showwarning("取り消し不可", f"D_pathの親フォルダが見つかりません。\n\n{d_path.parent}")
            return

        if not messagebox.askyesno(
            "直前のD反映を取り消し",
            "直前のGit候補D反映を取り消し、バックアップからDを復元します。\n\n"
            f"rel_path : {rel}\n"
            f"backup  : {backup_path}\n"
            f"D_path  : {d_path}\n\n"
            "続行しますか？"
        ):
            return

        d_path.write_bytes(backup_path.read_bytes())

        row = self.selected_row_silent()
        if row:
            self._append_log("undo_git3way_candidate_apply", row, mode="git3way_candidate_apply_undo", command=["copy", str(backup_path), str(d_path)])
            self._append_git3way_report(
                row=row,
                status="UNDO_APPLIED_TO_D",
                candidate_path=info.get("candidate_path", ""),
                note=f"Git候補D反映を取り消し。restore_from_backup={backup_path}",
            )
            self.load_selected_d_into_editor()
            self.update_git_candidate_status(row)

        self._last_git_apply_backup = None
        if hasattr(self, "btn_undo_git_apply"):
            self.btn_undo_git_apply.configure(state="disabled")

        self.status.config(text=f"直前のD反映を取り消しました: {rel}")
        messagebox.showinfo("直前のD反映を取り消し", f"Dをバックアップから復元しました。\n\n{d_path}")

    def open_winmerge(self, mode: str):
        row = self.selected_row()
        if not row:
            return
        if not self._is_text_row(row):
            messagebox.showinfo("対象外", "WinMerge 3-wayはテキスト向けです。")
            return

        a = self._path_from_row(row, "A_path")
        b = self._path_from_row(row, "B_path")
        c = self._path_from_row(row, "C_path")
        d = self._path_from_row(row, "D_path")

        if mode == "cdb":
            paths = [c, d, b]
            labels = ["C 最新標準", "D 生成D", "B 特注"]
        elif mode == "acb":
            paths = [a, c, b]
            labels = ["A 旧標準", "C 最新標準", "B 特注"]
        elif mode == "dc":
            paths = [d, c]
            labels = ["D 生成D", "C 最新標準"]
        elif mode == "db":
            paths = [d, b]
            labels = ["D 生成D", "B 特注"]
        else:
            return

        missing = [p for p in paths if not p or not Path(p).exists()]
        if missing:
            messagebox.showwarning("ファイル確認", "WinMergeで開くファイルが見つかりません。\n\n" + "\n".join(missing))
            return

        cmd = [self.winmerge_var.get().strip() or "WinMergeU.exe", "/e", "/u"]
        if len(paths) == 3:
            cmd += ["/dl", labels[0], "/dm", labels[1], "/dr", labels[2]]
        else:
            cmd += ["/dl", labels[0], "/dr", labels[1]]
        cmd += paths

        subprocess.Popen(cmd)
        self._append_log("open_winmerge", row, mode=mode, command=cmd)
        self.status.config(text=f"WinMerge起動: {self._norm_rel(row.get('rel_path') or '')}")

    def open_report_dir(self):
        p = Path(self.report_dir_var.get().strip())
        if p.exists():
            self._open_path(p)

    def _open_path(self, p: Path):
        if os.name == "nt":
            os.startfile(str(p))
        else:
            subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(p)])

    def copy_selected_relpath(self):
        row = self.selected_row()
        if not row:
            return
        rel = self._norm_rel(row.get("rel_path") or "")
        self.clipboard_clear()
        self.clipboard_append(rel)
        self.status.config(text=f"rel_pathコピー: {rel}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--report-dir", default="")
    ap.add_argument("--winmerge", default="")
    args = ap.parse_args()

    app = ConflictViewer(report_dir=args.report_dir, winmerge=args.winmerge)
    app.mainloop()


if __name__ == "__main__":
    main()
