# -*- coding: utf-8 -*-
"""
excel_diff_viewer_release.py

Excel差分専用ビューア 初期改良版。

主な機能:
  - Excel差分HTMLを A vs B / A vs C / B vs C ごとに整理表示
  - 値 / 書式 / オブジェクト / VBA の差分有無を一覧表示
      ○ = 差分なし
      × = 差分あり
      - = 差分HTMLなし / 取得不可
  - 右側プレビュー内で「前の差分」「次の差分」へジャンプ
  - HTMLはブラウザで開いて正確な表示を確認可能

想定HTMLファイル名:
  a_vs_b_values.html
  a_vs_b_formats.html
  a_vs_b_objects.html
  a_vs_b_vba.html

  a_vs_c_values.html
  a_vs_c_formats.html
  a_vs_c_objects.html
  a_vs_c_vba.html

  b_vs_c_values.html
  b_vs_c_formats.html
  b_vs_c_objects.html
  b_vs_c_vba.html
"""

from __future__ import annotations

import argparse
import csv
import os
import re
import subprocess
import sys
import webbrowser
import shutil
import tempfile
import hashlib
from html import unescape
from urllib.parse import unquote
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox


APP_TITLE = "Excel Diff Viewer Release"

PAIRS = [
    ("a_vs_b", "A vs B"),
    ("a_vs_c", "A vs C"),
    ("b_vs_c", "B vs C"),
]

TREE_KINDS = [
    ("values", "値"),
    ("formats", "書式"),
    ("objects", "Obj"),
    ("vba", "VBA"),
]

KINDS = [
    ("review_values", "要確認：値・数式"),
    ("review_formats", "要確認：書式"),
    ("values", "全差分：値・数式"),
    ("formats", "全差分：書式"),
    ("objects", "Obj詳細"),
    ("vba", "VBA全文比較"),
]

EXCEL_TAB_HELP_TEXT = """【まず確認するタブ】
通常確認では、まず「要確認：値・数式」「要確認：書式」を確認してください。
ここに表示される内容は、生成Dのマージ結果として確認が必要な箇所です。
生成Dの内容が意図通りかを確認し、必要に応じて生成Dを手修正してください。

【要確認：値・数式】
生成Dのマージ結果として確認が必要な値・数式の差分です。
Bお客様特注（変更候補）／C最新標準（現状）／生成D（現在値）を並べて表示します。
ここに表示された内容は、生成Dの内容確認が必要です。

【要確認：書式】
生成Dのマージ結果として確認が必要な書式差分です。
セル色、罫線、フォント、表示形式などについて、
Bお客様特注／C最新標準／生成Dを並べて確認します。
ここに表示された内容は、生成Dの内容確認が必要です。

【全差分：値・数式】
左側で選択した比較ペア（A vs B / A vs C / B vs C）の値・数式差分をすべて表示します。
生成Dの確認対象に限らず、比較ペア間の差分調査用として表示します。

【全差分：書式】
左側で選択した比較ペアの書式差分をすべて表示します。
セル色、罫線、フォント、表示形式などの変更内容を調査するためのタブです。

【Obj詳細】
図形、ボタン、フォーム部品、OLEObject、ChartObjectなどのオブジェクト差分を表示します。
位置、サイズ、表示文字、OnActionなどを確認できます。
左側で選択した比較ペアの差分調査用です。

【VBA全文比較】
VBAコードをテキスト化し、全文比較用のHTMLを表示します。
詳細確認は「VBAをWinMerge」ボタンでWinMerge表示することを推奨します。
左側で選択した比較ペアの差分調査用です。

【要確認タブと全差分タブの違い】
要確認タブは、生成Dの内容が正しいかを確認するためのマージ確認用タブです。
全差分タブは、左側で選択した A vs B / A vs C / B vs C の通常差分を調査するためのタブです。

そのため、全差分タブに差分が多数表示されても、要確認タブには表示されない場合があります。
その場合、その差分は生成Dのマージ結果として確認が必要な差分ではない、という意味です。"""

# 一覧表示記号
NO_DIFF_MARK = "○"   # 差分なし
HAS_DIFF_MARK = "×"  # 差分あり
NO_DATA_MARK = "-"   # 取得不可 / HTMLなし


def _open_path(path: Path) -> None:
    """OS標準の方法でファイル/フォルダを開く。"""
    path = Path(path)
    if os.name == "nt":
        os.startfile(str(path))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


def _html_to_text_for_preview(text: str) -> str:
    """
    HTMLから簡易プレビュー用テキストを作る。
    完全なHTMLレンダリングではなく、差分ジャンプしやすいテキスト化を目的とする。
    """
    text = re.sub(r"(?is)<script.*?</script>", "", text)
    text = re.sub(r"(?is)<style.*?</style>", "", text)

    # テーブル・行・セルの境界をなるべく残す
    text = re.sub(r"(?i)</tr\s*>", "\n", text)
    text = re.sub(r"(?i)<tr[^>]*>", "\n", text)
    text = re.sub(r"(?i)</t[dh]\s*>", " | ", text)
    text = re.sub(r"(?i)<br\s*/?>", "\n", text)
    text = re.sub(r"(?i)</(p|div|h1|h2|h3|li|table)>", "\n", text)

    text = re.sub(r"(?s)<[^>]+>", " ", text)
    text = unescape(text)

    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t\f\v]+", " ", text)
    text = re.sub(r" *\| *", " | ", text)
    text = re.sub(r"\n\s+", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip() or "（プレビュー可能なテキストがありません。HTMLを開いて確認してください）"


def _load_html_text(path: Path) -> str:
    return path.read_text(encoding="utf-8", errors="replace")


def _detect_diff_status_from_html(path: Path) -> tuple[str, str]:
    """
    HTML内容から差分有無を推定する。

    戻り値:
      (mark, reason)
        ○: 差分なし
        ×: 差分あり
        -: 取得不可

    代表パターン:
      - 変更サマリ: 追加 0 削除 0 変更 45
      - 変更サマリ: Add 0 Delete 0 Change 0
      - 差分なし / no differences
      - diff系classや +/- 行
    """
    if not path.exists():
        return NO_DATA_MARK, "HTMLなし"

    try:
        html = _load_html_text(path)
    except Exception as e:
        return NO_DATA_MARK, f"HTML読込不可: {type(e).__name__}"

    text = _html_to_text_for_preview(html)

    # 明示的な差分なし表現
    no_diff_patterns = [
        r"差分なし",
        r"差異なし",
        r"変更なし",
        r"no\s+differences?",
        r"no\s+diff",
        r"no\s+changes?",
    ]
    if any(re.search(pat, text, flags=re.IGNORECASE) for pat in no_diff_patterns):
        return NO_DIFF_MARK, "差分なし表記あり"

    # 日本語サマリ: 追加 0 削除 0 変更 45
    m = re.search(r"追加\s*(\d+)\s*削除\s*(\d+)\s*変更\s*(\d+)", text)
    if m:
        nums = [int(x) for x in m.groups()]
        if any(n > 0 for n in nums):
            return HAS_DIFF_MARK, f"追加/削除/変更={nums}"
        return NO_DIFF_MARK, "追加/削除/変更=0"

    # 英語サマリ
    m = re.search(r"(?:add|added)\s*(\d+).*?(?:delete|deleted|remove|removed)\s*(\d+).*?(?:change|changed|modified)\s*(\d+)", text, flags=re.IGNORECASE | re.DOTALL)
    if m:
        nums = [int(x) for x in m.groups()]
        if any(n > 0 for n in nums):
            return HAS_DIFF_MARK, f"add/delete/change={nums}"
        return NO_DIFF_MARK, "add/delete/change=0"

    # HTMLのclassや文言から差分らしさを見る
    diff_indicators = [
        "diff", "changed", "modified", "added", "deleted",
        "追加", "削除", "変更", "差分", "差異",
        "LEFT", "RIGHT",
    ]
    if any(token.lower() in html.lower() for token in diff_indicators):
        # ただしファイルタイトルだけにdiffがあるケースもあるため、弱い推定
        # 空っぽに近いHTMLでなければ差分あり寄りにする
        if len(text) > 200:
            return HAS_DIFF_MARK, "差分らしいHTML内容あり"

    # HTMLはあるが判断できない場合は、確認可能データとして差分なし寄りではなく取得不可にする
    return NO_DATA_MARK, "差分有無を判定できません"


def _find_diff_lines(preview: str) -> list[int]:
    """
    プレビュー内の差分らしい行番号を抽出する。
    1始まりの行番号を返す。
    """
    targets: list[int] = []
    keywords = [
        "追加", "削除", "変更", "差分", "差異",
        "LEFT", "RIGHT", "left", "right",
        "Add", "Added", "Delete", "Deleted", "Change", "Changed", "Modified",
        "Cell", "セル", "Sheet", "シート",
        "Object", "Button", "Shape", "OLEObject", "ChartObject",
        "VBA", "Module", "Procedure",
    ]

    for idx, line in enumerate(preview.splitlines(), start=1):
        s = line.strip()
        if not s:
            continue

        # サマリ行も対象
        if re.search(r"追加\s*\d+\s*削除\s*\d+\s*変更\s*\d+", s):
            targets.append(idx)
            continue

        # テーブル行っぽい差分行
        if any(k in s for k in keywords):
            targets.append(idx)
            continue

        # +/- 行
        if s.startswith("+") or s.startswith("-"):
            targets.append(idx)
            continue

    # 重複排除
    out: list[int] = []
    seen = set()
    for n in targets:
        if n not in seen:
            out.append(n)
            seen.add(n)
    return out



def _inject_diff_nav_html(html: str) -> str:
    """
    HTMLブラウザ表示用にナビゲーションツールバーを埋め込む。

    v6:
      - 値/書式/Obj向けに「前シート」「次シート」「シート選択」を追加
      - 補足内の「0件取得」行を非表示にするボタンを追加
      - VBA向け差分ジャンプは、色付き差分class中心に絞る
      - 元HTMLは変更せず、拡張コピー側だけに注入する
    """
    if "excel-diff-nav-toolbar" in html:
        return html

    injection = """
<style id="excel-diff-nav-style">
  .excel-diff-nav-toolbar {
    position: fixed;
    right: 18px;
    bottom: 18px;
    z-index: 999999;
    background: rgba(17, 24, 39, 0.94);
    color: #fff;
    border-radius: 10px;
    padding: 10px 12px;
    box-shadow: 0 4px 18px rgba(0,0,0,.25);
    font-family: Meiryo, "Yu Gothic UI", Arial, sans-serif;
    font-size: 13px;
    max-width: 620px;
  }
  .excel-diff-nav-toolbar button,
  .excel-diff-nav-toolbar select {
    margin: 2px 3px;
    padding: 5px 9px;
    border: 1px solid #d1d5db;
    border-radius: 6px;
    background: #fff;
    color: #111827;
    cursor: pointer;
    font-size: 13px;
  }
  .excel-diff-nav-toolbar button:hover { background: #e5e7eb; }
  .excel-diff-nav-title {
    cursor: move;
    font-weight: 700;
    color: #fde68a;
    margin-bottom: 4px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 12px;
  }
  .excel-diff-nav-title span {
    font-size: 12px;
    color: #e5e7eb;
    font-weight: 400;
  }
  .excel-diff-nav-mini button {
    padding: 2px 6px;
    margin-left: 4px;
    font-size: 12px;
  }
  .excel-diff-nav-toolbar.collapsed .excel-diff-nav-row {
    display: none !important;
  }
  .excel-diff-nav-toolbar.collapsed {
    padding: 6px 8px;
    opacity: 0.82;
  }
  .excel-diff-nav-toolbar.collapsed:hover {
    opacity: 1;
  }
  .excel-diff-current {
    outline: 3px solid #f97316 !important;
    box-shadow: 0 0 0 3px rgba(249,115,22,.22) !important;
  }
  .excel-sheet-current {
    outline: 3px solid #2563eb !important;
    box-shadow: 0 0 0 3px rgba(37,99,235,.22) !important;
  }
  .excel-diff-nav-count {
    display: inline-block;
    min-width: 96px;
    text-align: center;
    margin-left: 6px;
    color: #fde68a;
    font-weight: 700;
  }
  .excel-sheet-count {
    display: inline-block;
    min-width: 96px;
    text-align: center;
    color: #bfdbfe;
    font-weight: 700;
  }
  .excel-zero-hidden { display: none !important; }
</style>
<script id="excel-diff-nav-script">
(function(){
  let diffTargets = [];
  let diffCurrent = -1;
  let sheetTargets = [];
  let sheetCurrent = -1;
  let zeroHidden = true;

  function isVisible(el) {
    const style = window.getComputedStyle(el);
    return style.display !== 'none' && style.visibility !== 'hidden';
  }

  function getY(el) {
    return el.getBoundingClientRect().top + window.scrollY;
  }

  function looksZeroInfo(s) {
    if (!s) return false;
    const t = s.replace(/\\s+/g, '');
    // 補足で大量に出る「Shapes 0件取得」「Buttons 0件取得」等を隠す
    return /0件取得/.test(t) || /0個取得/.test(t) || /0items?/.test(t.toLowerCase());
  }

  function collectDiffTargets() {
    const selectors = [
      '.diff_add', '.diff_chg', '.diff_sub',
      'tr.add', 'tr.del', 'tr.chg',
      'td.diff_add', 'td.diff_chg', 'td.diff_sub',
      'span.diff_add', 'span.diff_chg', 'span.diff_sub'
    ];
    const set = new Set();

    selectors.forEach(sel => {
      document.querySelectorAll(sel).forEach(el => {
        const row = el.closest('tr') || el;
        if (isVisible(row)) set.add(row);
      });
    });

    // 一覧HTMLの changed / left_only / right_only 行だけ拾う。
    // same行や0件取得の補足行は拾わない。
    document.querySelectorAll('tr').forEach(tr => {
      const s = (tr.innerText || '').trim();
      if (/\\bchanged\\b|\\bleft_only\\b|\\bright_only\\b/i.test(s)) {
        if (isVisible(tr)) set.add(tr);
      }
    });

    diffTargets = Array.from(set).sort((a,b) => getY(a) - getY(b));
  }

  function collectSheetTargets() {
    const set = new Set();

    // 既存のシートナビがあれば最優先
    document.querySelectorAll('.sheet-nav a[href^="#"]').forEach(a => {
      const id = decodeURIComponent(a.getAttribute('href').slice(1));
      const el = document.getElementById(id);
      if (el) set.add(el);
    });

    // h2/h3/h4やid付き要素も候補
    document.querySelectorAll('h1[id], h2[id], h3[id], h4[id], section[id], div[id]').forEach(el => {
      const s = (el.innerText || el.id || '').trim();
      if (!s) return;
      if (/sheet|シート|Sheet|設定|マップ|xls|xlsx|xlsm/i.test(s) || el.id) {
        set.add(el);
      }
    });

    sheetTargets = Array.from(set)
      .filter(isVisible)
      .sort((a,b) => getY(a) - getY(b));
  }

  function updateCounts() {
    const d = document.getElementById('excel-diff-nav-count');
    if (d) {
      if (!diffTargets.length) d.textContent = '差分: - / -';
      else if (diffCurrent < 0) d.textContent = '差分: 0 / ' + diffTargets.length;
      else d.textContent = '差分: ' + (diffCurrent + 1) + ' / ' + diffTargets.length;
    }

    const s = document.getElementById('excel-sheet-count');
    if (s) {
      if (!sheetTargets.length) s.textContent = 'シート: - / -';
      else if (sheetCurrent < 0) s.textContent = 'シート: 0 / ' + sheetTargets.length;
      else s.textContent = 'シート: ' + (sheetCurrent + 1) + ' / ' + sheetTargets.length;
    }
  }

  function jumpIn(listName, step) {
    const isSheet = listName === 'sheet';
    const targets = isSheet ? sheetTargets : diffTargets;
    if (!targets.length) {
      if (isSheet) collectSheetTargets(); else collectDiffTargets();
    }
    const list = isSheet ? sheetTargets : diffTargets;
    if (!list.length) {
      alert(isSheet ? '移動対象のシートが見つかりません。' : '移動対象の差分が見つかりません。');
      updateCounts();
      return;
    }

    let cur = isSheet ? sheetCurrent : diffCurrent;
    const cls = isSheet ? 'excel-sheet-current' : 'excel-diff-current';
    if (cur >= 0 && list[cur]) list[cur].classList.remove(cls);

    if (cur < 0) cur = step >= 0 ? 0 : list.length - 1;
    else cur = (cur + step + list.length) % list.length;

    const el = list[cur];
    el.classList.add(cls);
    el.scrollIntoView({behavior: 'smooth', block: 'start', inline: 'nearest'});

    if (isSheet) {
      sheetCurrent = cur;
      syncSheetSelect();
    } else {
      diffCurrent = cur;
    }
    updateCounts();
  }

  function syncSheetSelect() {
    const sel = document.getElementById('excel-sheet-select');
    if (!sel) return;
    if (sheetCurrent >= 0) sel.value = String(sheetCurrent);
  }

  function rebuildSheetSelect() {
    const sel = document.getElementById('excel-sheet-select');
    if (!sel) return;
    sel.innerHTML = '';
    if (!sheetTargets.length) {
      const opt = document.createElement('option');
      opt.textContent = 'シートなし';
      opt.value = '-1';
      sel.appendChild(opt);
      return;
    }

    sheetTargets.forEach((el, idx) => {
      const opt = document.createElement('option');
      const raw = (el.innerText || el.id || ('sheet-' + (idx+1))).trim().replace(/\\s+/g, ' ');
      opt.textContent = raw.length > 36 ? raw.slice(0, 36) + '…' : raw;
      opt.value = String(idx);
      sel.appendChild(opt);
    });
  }

  function jumpSheetSelect() {
    const sel = document.getElementById('excel-sheet-select');
    if (!sel) return;
    const idx = parseInt(sel.value, 10);
    if (isNaN(idx) || idx < 0 || idx >= sheetTargets.length) return;

    if (sheetCurrent >= 0 && sheetTargets[sheetCurrent]) {
      sheetTargets[sheetCurrent].classList.remove('excel-sheet-current');
    }
    sheetCurrent = idx;
    const el = sheetTargets[sheetCurrent];
    el.classList.add('excel-sheet-current');
    el.scrollIntoView({behavior: 'smooth', block: 'start', inline: 'nearest'});
    updateCounts();
  }

  function hideZeroRows() {
    document.querySelectorAll('tr, li, p, div').forEach(el => {
      const s = (el.innerText || '').trim();
      if (looksZeroInfo(s)) {
        el.classList.add('excel-zero-hidden');
      }
    });
  }

  function showZeroRows() {
    document.querySelectorAll('.excel-zero-hidden').forEach(el => {
      el.classList.remove('excel-zero-hidden');
    });
  }

  function toggleZeroRows() {
    zeroHidden = !zeroHidden;
    if (zeroHidden) hideZeroRows();
    else showZeroRows();

    const btn = document.getElementById('excel-toggle-zero');
    if (btn) btn.textContent = zeroHidden ? '0件表示' : '0件非表示';

    collectDiffTargets();
    collectSheetTargets();
    rebuildSheetSelect();
    updateCounts();
  }

  function buildToolbar() {
    if (document.getElementById('excel-diff-nav-toolbar')) return;
    const bar = document.createElement('div');
    bar.id = 'excel-diff-nav-toolbar';
    bar.className = 'excel-diff-nav-toolbar';
    bar.innerHTML =
      '<div id="excel-diff-nav-title" class="excel-diff-nav-title">' +
        '<div>Excel差分ナビ <span>ドラッグで移動</span></div>' +
        '<div class="excel-diff-nav-mini"><button id="excel-diff-nav-collapse" title="折りたたみ">－</button></div>' +
      '</div>' +
      '<div class="excel-diff-nav-row">' +
      '<button id="excel-sheet-prev">前シート</button>' +
      '<button id="excel-sheet-next">次シート</button>' +
      '<select id="excel-sheet-select" title="シート選択"></select>' +
      '<span id="excel-sheet-count" class="excel-sheet-count">シート: - / -</span>' +
      '</div>' +
      '<div class="excel-diff-nav-row">' +
      '<button id="excel-diff-prev">前の差分</button>' +
      '<button id="excel-diff-next">次の差分</button>' +
      '<button id="excel-toggle-zero">0件表示</button>' +
      '<span id="excel-diff-nav-count" class="excel-diff-nav-count">差分: - / -</span>' +
      '</div>';
    document.body.appendChild(bar);

    // 位置を復元
    try {
      const saved = localStorage.getItem('excelDiffNavPos');
      if (saved) {
        const pos = JSON.parse(saved);
        if (typeof pos.left === 'number' && typeof pos.top === 'number') {
          bar.style.left = pos.left + 'px';
          bar.style.top = pos.top + 'px';
          bar.style.right = 'auto';
          bar.style.bottom = 'auto';
        }
      }
      const collapsed = localStorage.getItem('excelDiffNavCollapsed') === '1';
      if (collapsed) {
        bar.classList.add('collapsed');
        const btn = document.getElementById('excel-diff-nav-collapse');
        if (btn) btn.textContent = '＋';
      }
    } catch(e) {}

    // ドラッグ移動
    (function enableDrag(){
      const title = document.getElementById('excel-diff-nav-title');
      if (!title) return;
      let dragging = false;
      let offsetX = 0;
      let offsetY = 0;

      title.addEventListener('mousedown', function(e) {
        if (e.target && e.target.tagName === 'BUTTON') return;
        dragging = true;
        const rect = bar.getBoundingClientRect();
        offsetX = e.clientX - rect.left;
        offsetY = e.clientY - rect.top;
        e.preventDefault();
      });

      document.addEventListener('mousemove', function(e) {
        if (!dragging) return;
        let left = e.clientX - offsetX;
        let top = e.clientY - offsetY;
        left = Math.max(0, Math.min(window.innerWidth - bar.offsetWidth, left));
        top = Math.max(0, Math.min(window.innerHeight - bar.offsetHeight, top));
        bar.style.left = left + 'px';
        bar.style.top = top + 'px';
        bar.style.right = 'auto';
        bar.style.bottom = 'auto';
      });

      document.addEventListener('mouseup', function() {
        if (!dragging) return;
        dragging = false;
        const rect = bar.getBoundingClientRect();
        try {
          localStorage.setItem('excelDiffNavPos', JSON.stringify({left: rect.left, top: rect.top}));
        } catch(e) {}
      });
    })();

    // 折りたたみ
    function applyCollapsedState(collapsed) {
      const rows = bar.querySelectorAll('.excel-diff-nav-row');
      rows.forEach(function(row) {
        row.style.display = collapsed ? 'none' : 'block';
      });
      bar.classList.toggle('collapsed', collapsed);
      const btn = document.getElementById('excel-diff-nav-collapse');
      if (btn) btn.textContent = collapsed ? '＋' : '－';
      try { localStorage.setItem('excelDiffNavCollapsed', collapsed ? '1' : '0'); } catch(e) {}
    }

    const collapseBtn = document.getElementById('excel-diff-nav-collapse');
    if (collapseBtn) {
      collapseBtn.addEventListener('click', function(e) {
        e.preventDefault();
        e.stopPropagation();
        applyCollapsedState(!bar.classList.contains('collapsed'));
      });
    }

    // 保存済み状態がcollapsedなら、CSS依存ではなく直接非表示にする
    try {
      if (localStorage.getItem('excelDiffNavCollapsed') === '1') {
        applyCollapsedState(true);
      }
    } catch(e) {}

    document.getElementById('excel-sheet-prev').addEventListener('click', function(){ jumpIn('sheet', -1); });
    document.getElementById('excel-sheet-next').addEventListener('click', function(){ jumpIn('sheet', 1); });
    document.getElementById('excel-sheet-select').addEventListener('change', jumpSheetSelect);

    document.getElementById('excel-diff-prev').addEventListener('click', function(){ jumpIn('diff', -1); });
    document.getElementById('excel-diff-next').addEventListener('click', function(){ jumpIn('diff', 1); });
    document.getElementById('excel-toggle-zero').addEventListener('click', toggleZeroRows);

    document.addEventListener('keydown', function(e) {
      if (e.altKey && e.key === 'ArrowDown') jumpIn('diff', 1);
      if (e.altKey && e.key === 'ArrowUp') jumpIn('diff', -1);
      if (e.altKey && e.key === 'ArrowRight') jumpIn('sheet', 1);
      if (e.altKey && e.key === 'ArrowLeft') jumpIn('sheet', -1);
    });
  }

  function init() {
    buildToolbar();
    hideZeroRows();
    collectDiffTargets();
    collectSheetTargets();
    rebuildSheetSelect();
    updateCounts();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
</script>
"""

    if re.search(r"</body\s*>", html, flags=re.IGNORECASE):
        return re.sub(
            r"</body\s*>",
            lambda _m: injection + "\n</body>",
            html,
            count=1,
            flags=re.IGNORECASE,
        )
    return html + injection

def _safe_copy_or_enhance(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    if src.suffix.lower() in {".html", ".htm"}:
        html = src.read_text(encoding="utf-8", errors="replace")
        dst.write_text(_inject_diff_nav_html(html), encoding="utf-8")
    else:
        shutil.copy2(src, dst)


def _build_enhanced_html_tree(selected_html: Path) -> Path:
    """
    選択HTMLと同じフォルダ配下のHTML/関連ファイルを一時フォルダへコピーし、
    HTMLには差分移動ツールバーを注入する。

    v4修正:
      元HTMLと同じフォルダ配下に _excel_viewer_enhanced_html を作る方式だと、
      パスが長い場合や日本語/特殊文字を含む場合にブラウザ側で
      「ファイルが見つかりません」と出ることがある。

      そのため、Windowsの一時フォルダ配下に短いASCII名の作業フォルダを作り、
      そこへHTML一式をコピーしてから開く。
    """
    selected_html = selected_html.resolve()
    source_root = selected_html.parent

    key = hashlib.md5(str(source_root).encode("utf-8", errors="ignore")).hexdigest()[:12]
    out_root = Path(tempfile.gettempdir()) / "excel_diff_viewer_enhanced_html" / key

    if out_root.exists():
        shutil.rmtree(out_root, ignore_errors=True)
    out_root.mkdir(parents=True, exist_ok=True)

    copied_selected: Path | None = None

    for src in source_root.rglob("*"):
        if not src.is_file():
            continue

        # 念のため、過去方式の出力フォルダはコピー対象から外す
        if "_excel_viewer_enhanced_html" in src.parts:
            continue

        try:
            rel = src.relative_to(source_root)
            dst = out_root / rel
            _safe_copy_or_enhance(src, dst)

            if src.resolve() == selected_html:
                copied_selected = dst
        except Exception:
            # 個別ファイルの失敗で全体を止めない
            pass

    # rglobで拾えなかった場合の保険
    if copied_selected is None:
        copied_selected = out_root / selected_html.name
        _safe_copy_or_enhance(selected_html, copied_selected)

    if not copied_selected.exists():
        raise FileNotFoundError(f"差分移動付きHTMLを作成できませんでした: {copied_selected}")

    return copied_selected




def _clean_html_cell(s: str) -> str:
    """HTMLセル内テキストをWinMerge比較用の素のテキストに戻す。"""
    s = re.sub(r"(?i)<br\s*/?>", "\n", s)
    s = re.sub(r"(?s)<[^>]+>", "", s)
    s = unescape(s)
    s = s.replace("\xa0", " ")
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    return s.rstrip("\n")


def _extract_side_texts_from_diff_html(diff_html: Path) -> tuple[str, str]:
    """
    difflib.HtmlDiff形式のHTMLからLEFT/RIGHTテキストを復元する。

    VBA個別差分HTMLをWinMergeで開くための補助処理。
    完全な元ファイル復元ではなく、画面比較しやすいテキスト化が目的。
    """
    html = diff_html.read_text(encoding="utf-8", errors="replace")

    rows = re.findall(r"(?is)<tr[^>]*>(.*?)</tr>", html)
    left_lines: list[str] = []
    right_lines: list[str] = []

    for row in rows:
        cells = re.findall(r"(?is)<t[dh][^>]*>(.*?)</t[dh]>", row)
        if not cells:
            continue

        # difflib.HtmlDiff 標準:
        # diff_next, from_line_no, from_text, diff_next, to_line_no, to_text
        if len(cells) >= 6:
            left_no = _clean_html_cell(cells[1]).strip()
            left_text = _clean_html_cell(cells[2])
            right_no = _clean_html_cell(cells[4]).strip()
            right_text = _clean_html_cell(cells[5])
        elif len(cells) >= 4:
            left_no = _clean_html_cell(cells[0]).strip()
            left_text = _clean_html_cell(cells[1])
            right_no = _clean_html_cell(cells[2]).strip()
            right_text = _clean_html_cell(cells[3])
        else:
            continue

        # ヘッダ行は除外
        if left_no.lower() in {"", "line", "行"} and right_no.lower() in {"", "line", "行"}:
            continue

        if left_no or left_text.strip():
            left_lines.append(left_text)
        else:
            left_lines.append("")

        if right_no or right_text.strip():
            right_lines.append(right_text)
        else:
            right_lines.append("")

    if not left_lines and not right_lines:
        txt = _html_to_text_for_preview(html)
        return txt, txt

    return "\n".join(left_lines) + "\n", "\n".join(right_lines) + "\n"


def _find_vba_detail_htmls(vba_index_html: Path) -> list[Path]:
    """
    VBA一覧HTMLから、個別モジュール差分HTMLへのリンクを収集する。
    例:
      a_vs_b_vba_files/マップ_TBL生成.bas.html
    """
    if not vba_index_html.exists():
        return []

    html = vba_index_html.read_text(encoding="utf-8", errors="replace")
    links = re.findall(r"(?is)<a\s+[^>]*href=[\"']([^\"']+\.html?)[\"'][^>]*>(.*?)</a>", html)

    out: list[Path] = []
    seen: set[Path] = set()

    for href, label in links:
        href = unquote(href)
        if href.startswith("#") or re.match(r"^[a-zA-Z]+://", href):
            continue

        p = (vba_index_html.parent / href).resolve()
        if not p.exists():
            continue
        if p == vba_index_html.resolve():
            continue

        if p not in seen:
            out.append(p)
            seen.add(p)

    return out


def _default_winmerge_exe() -> str:
    candidates = [
        r"C:\Program Files\WinMerge\WinMergeU.exe",
        r"C:\Program Files (x86)\WinMerge\WinMergeU.exe",
    ]
    for c in candidates:
        if Path(c).exists():
            return c
    return candidates[0]


def _open_winmerge_pair(winmerge_exe: str, left_file: Path, right_file: Path) -> None:
    exe = Path(winmerge_exe)
    if not exe.exists():
        raise FileNotFoundError(f"WinMergeU.exe が見つかりません: {exe}")

    subprocess.Popen([str(exe), str(left_file), str(right_file)])



class ExcelDiffViewer(tk.Tk):
    def __init__(self, report_dir: str = ""):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1450x880")
        self.minsize(1120, 720)

        self.report_dir_var = tk.StringVar(value=report_dir)
        self.status_var = tk.StringVar(value="HTMLフォルダまたはreport_dirを指定して「一覧読込」を押してください。")
        self.winmerge_var = tk.StringVar(value=_default_winmerge_exe())

        self.html_map: dict[tuple[str, str], Path] = {}
        self.status_map: dict[tuple[str, str], tuple[str, str]] = {}
        self.current_pair = "a_vs_b"

        # merge_main_excel_release.py が生成する excel_compare_index.csv の内容
        self.excel_index_rows: list[dict[str, str]] = []
        self.current_excel_row: dict[str, str] | None = None
        self.binary_only_excluded_count = 0
        self.excel_index_loaded = False
        self.target_excel_var = tk.StringVar(value="")

        self.diff_line_map: dict[str, list[int]] = {kind: [] for kind, _ in KINDS}
        self.diff_index_map: dict[str, int] = {kind: -1 for kind, _ in KINDS}
        self.diff_label_vars: dict[str, tk.StringVar] = {}

        # VBA全文選択画面は、WinMergeを連続で開く間も表示したままにする。
        self._vba_select_window: tk.Toplevel | None = None

        self._build_ui()

        if report_dir:
            self.after(100, self.load_html_reports)

    # ------------------------------------------------------------------
    # UI
    # ------------------------------------------------------------------

    def show_tab_help(self):
        """Excel差分ビューアの各タブの意味を表示する。"""
        messagebox.showinfo("Excel差分タブ説明", EXCEL_TAB_HELP_TEXT)


    def apply_excel_tab_style(self):
        """Notebookタブの選択状態を見やすくする。"""
        try:
            style = ttk.Style()

            # Windows標準テーマではタブ背景色の反映が弱い場合があるため、
            # 色指定が効きやすい clam テーマへ切り替える。
            # 失敗してもビューア動作には影響させない。
            try:
                current_theme = style.theme_use()
                if current_theme in ("vista", "xpnative", "winnative"):
                    style.theme_use("clam")
            except Exception:
                pass

            # タブ同士が詰まって見えるため、余白を増やす。
            style.configure("TNotebook", tabmargins=(4, 4, 4, 0))
            style.configure(
                "TNotebook.Tab",
                padding=(16, 7),
                font=("Yu Gothic UI", 10),
            )
            style.map(
                "TNotebook.Tab",
                background=[
                    ("selected", "#2F5597"),
                    ("active", "#D9EAF7"),
                    ("!selected", "#F2F2F2"),
                ],
                foreground=[
                    ("selected", "#FFFFFF"),
                    ("!selected", "#000000"),
                ],
            )
        except Exception as e:
            print(f"[WARN] Excel tab style apply failed: {e}")

    def _build_ui(self):
        self.apply_excel_tab_style()
        self.rowconfigure(1, weight=1)
        self.columnconfigure(0, weight=1)

        top = ttk.LabelFrame(self, text="report_dir / Excel HTMLフォルダ", padding=(8, 6))
        top.grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 4))
        top.columnconfigure(1, weight=1)

        ttk.Label(top, text="フォルダ").grid(row=0, column=0, sticky="w")
        ttk.Entry(top, textvariable=self.report_dir_var).grid(row=0, column=1, sticky="ew", padx=(6, 6))
        ttk.Button(top, text="参照", command=self.browse_report_dir).grid(row=0, column=2, padx=(0, 6))
        ttk.Button(top, text="一覧読込", command=self.load_html_reports).grid(row=0, column=3, padx=(0, 6))
        ttk.Button(top, text="フォルダを開く", command=self.open_report_dir).grid(row=0, column=4)
        ttk.Button(top, text="？ タブ説明", command=self.show_tab_help).grid(row=0, column=5, padx=(6, 0))

        ttk.Label(top, text="WinMerge").grid(row=1, column=0, sticky="w", pady=(4, 0))
        ttk.Entry(top, textvariable=self.winmerge_var).grid(row=1, column=1, sticky="ew", padx=(6, 6), pady=(4, 0))
        ttk.Button(top, text="参照", command=self.browse_winmerge).grid(row=1, column=2, padx=(0, 6), pady=(4, 0))

        ttk.Label(top, text="対象Excel").grid(row=2, column=0, sticky="w", pady=(6, 0))
        self.target_excel_combo = ttk.Combobox(
            top,
            textvariable=self.target_excel_var,
            state="readonly",
        )
        self.target_excel_combo.grid(row=2, column=1, sticky="ew", padx=(6, 6), pady=(6, 0))
        self.target_excel_combo.bind("<<ComboboxSelected>>", self.on_select_excel_target)
        ttk.Button(top, text="ExcelをWinMergeで比較", command=self.open_excel_winmerge).grid(
            row=2, column=2, columnspan=2, sticky="w", padx=(0, 6), pady=(6, 0)
        )

        body = ttk.PanedWindow(self, orient="horizontal")
        body.grid(row=1, column=0, sticky="nsew", padx=8, pady=(0, 4))

        left = ttk.Frame(body)
        right = ttk.Frame(body)
        body.add(left, weight=1)
        body.add(right, weight=4)

        self._build_left(left)
        self._build_right(right)

        status = ttk.Label(self, textvariable=self.status_var, anchor="w")
        status.grid(row=2, column=0, sticky="ew", padx=8, pady=(0, 6))

    def _build_left(self, parent):
        parent.rowconfigure(1, weight=1)
        parent.columnconfigure(0, weight=1)

        info = ttk.LabelFrame(parent, text="比較ペア", padding=(6, 6))
        info.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        info.columnconfigure(0, weight=1)

        ttk.Label(
            info,
            text="記号: ○=差分なし / ×=差分あり / -=取得不可\n基本確認は「ExcelをWinMergeで比較」を使用します。",
            foreground="#555555",
        ).grid(row=0, column=0, sticky="w")

        list_frame = ttk.LabelFrame(parent, text="Excel差分一覧", padding=(4, 4))
        list_frame.grid(row=1, column=0, sticky="nsew")
        list_frame.rowconfigure(0, weight=1)
        list_frame.columnconfigure(0, weight=1)

        cols = ("pair", "values", "formats", "objects", "vba")
        self.tree = ttk.Treeview(list_frame, columns=cols, show="headings", selectmode="browse")
        self.tree.heading("pair", text="比較")
        self.tree.heading("values", text="値")
        self.tree.heading("formats", text="書式")
        self.tree.heading("objects", text="Obj")
        self.tree.heading("vba", text="VBA")

        self.tree.column("pair", width=90, anchor="w", stretch=False)
        self.tree.column("values", width=45, anchor="center", stretch=False)
        self.tree.column("formats", width=45, anchor="center", stretch=False)
        self.tree.column("objects", width=45, anchor="center", stretch=False)
        self.tree.column("vba", width=45, anchor="center", stretch=False)

        y = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=y.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        y.grid(row=0, column=1, sticky="ns")

        self.tree.bind("<<TreeviewSelect>>", self.on_select_pair)
        self.tree.bind("<Double-1>", lambda _e: self.open_current_kind_html())

        help_frame = ttk.LabelFrame(parent, text="使い方", padding=(6, 6))
        help_frame.grid(row=2, column=0, sticky="ew", pady=(6, 0))
        ttk.Label(
            help_frame,
            text=(
                "左で比較ペアを選び、右のタブで\n"
                "最初に「要確認」タブで競合箇所を確認します。\n必要に応じて全差分・Obj・VBAも確認します。\n"
                "「次の差分」「前の差分」でプレビュー内を移動します。\n"
                "正確な表示はHTMLをブラウザで開いてください。"
            ),
            foreground="#555555",
            justify="left",
        ).grid(row=0, column=0, sticky="w")

    def _build_right(self, parent):
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)

        self.nb = ttk.Notebook(parent)
        self.nb.grid(row=0, column=0, sticky="nsew")

        self.tab_texts: dict[str, tk.Text] = {}
        self.tab_paths: dict[str, tk.StringVar] = {}

        for kind, label in KINDS:
            frame = ttk.Frame(self.nb)
            frame.rowconfigure(2, weight=1)
            frame.columnconfigure(0, weight=1)

            self.nb.add(frame, text=label)

            path_var = tk.StringVar(value="")
            self.tab_paths[kind] = path_var

            toolbar = ttk.Frame(frame, padding=(4, 4))
            toolbar.grid(row=0, column=0, sticky="ew")
            toolbar.columnconfigure(1, weight=1)

            ttk.Label(toolbar, text="HTML").grid(row=0, column=0, sticky="w")
            ttk.Entry(toolbar, textvariable=path_var, state="readonly").grid(row=0, column=1, sticky="ew", padx=(6, 6))
            ttk.Button(toolbar, text="HTMLを開く", command=lambda k=kind: self.open_html(k)).grid(row=0, column=2, padx=(0, 6))
            if kind == "vba":
                ttk.Button(toolbar, text="VBAをWinMerge", command=self.open_vba_winmerge).grid(row=0, column=3, padx=(0, 6))
                nav_col = 4
            else:
                nav_col = 3
            ttk.Button(toolbar, text="前の差分", command=lambda k=kind: self.jump_diff(k, -1)).grid(row=0, column=nav_col, padx=(0, 4))
            ttk.Button(toolbar, text="次の差分", command=lambda k=kind: self.jump_diff(k, 1)).grid(row=0, column=nav_col + 1, padx=(0, 6))

            label_var = tk.StringVar(value="差分: - / -")
            self.diff_label_vars[kind] = label_var
            ttk.Label(toolbar, textvariable=label_var, width=12).grid(row=0, column=nav_col + 2, padx=(0, 6))

            ttk.Button(toolbar, text="再読込", command=self.refresh_current_pair).grid(row=0, column=nav_col + 3)

            if kind == "review_values":
                note_text = "お客様の確認が必要な値・数式競合だけを表示します。B側の内容は生成Dへ一旦反映済みです。"
            elif kind == "review_formats":
                note_text = "お客様の確認が必要な書式競合だけを表示します。B側の内容は生成Dへ一旦反映済みです。"
            elif kind == "values":
                note_text = "A/B等の全ての値・数式差分を表示します。確認必要箇所は「要確認」タブで確認してください。"
            elif kind == "formats":
                note_text = "A/B等の全ての書式差分を表示します。確認必要箇所は「要確認」タブで確認してください。"
            elif kind == "objects":
                note_text = "本画面では、OnAction・位置・サイズ・OLEObject等のObj詳細を確認します。"
            else:
                note_text = "VBAの詳細確認は「VBAをWinMerge」を使用し、抽出済みのVBA全文を比較表示します。"

            note = ttk.Label(
                frame,
                text=note_text,
                foreground="#666666",
                anchor="w",
            )
            note.grid(row=1, column=0, sticky="ew", padx=4, pady=(0, 4))

            text = tk.Text(frame, wrap="none", undo=False)
            y = ttk.Scrollbar(frame, orient="vertical", command=text.yview)
            x = ttk.Scrollbar(frame, orient="horizontal", command=text.xview)
            text.configure(yscrollcommand=y.set, xscrollcommand=x.set)
            text.grid(row=2, column=0, sticky="nsew")
            y.grid(row=2, column=1, sticky="ns")
            x.grid(row=3, column=0, sticky="ew")

            text.tag_configure("diff_line", background="#fff2cc")
            text.tag_configure("current_diff", background="#ffd966")

            self.tab_texts[kind] = text

        self.nb.bind("<<NotebookTabChanged>>", lambda _e: self.refresh_current_pair())

    # ------------------------------------------------------------------
    # Folder / loading
    # ------------------------------------------------------------------
    def browse_report_dir(self):
        p = filedialog.askdirectory(
            title="report_dir または Excel HTMLフォルダを選択",
            initialdir=self.report_dir_var.get() or os.getcwd(),
        )
        if p:
            self.report_dir_var.set(p)

    def browse_winmerge(self):
        initial = self.winmerge_var.get().strip()
        initialdir = str(Path(initial).parent) if initial else os.getcwd()
        p = filedialog.askopenfilename(
            title="WinMergeU.exe を選択",
            initialdir=initialdir,
            filetypes=[("WinMergeU.exe", "WinMergeU.exe"), ("exe", "*.exe"), ("all", "*.*")]
        )
        if p:
            self.winmerge_var.set(p)

    def open_report_dir(self):
        p = Path(self.report_dir_var.get().strip())
        if not p.exists():
            messagebox.showwarning("フォルダ確認", f"フォルダが存在しません。\n{p}")
            return
        _open_path(p)

    def _find_excel_index_csv(self, root: Path) -> Path | None:
        """
        report_dir または、その近傍から excel_compare_index.csv を探す。
        """
        candidates = [
            root / "excel_compare_index.csv",
            root.parent / "excel_compare_index.csv",
            root.parent.parent / "excel_compare_index.csv",
        ]
        for p in candidates:
            if p.exists() and p.is_file():
                return p

        try:
            hits = list(root.rglob("excel_compare_index.csv"))
            if hits:
                return hits[0]
        except Exception:
            pass
        return None

    def _load_excel_index(self, root: Path) -> bool:
        """
        mainが生成した excel_compare_index.csv を読み込む。
        見つからない場合は従来どおり単一HTMLフォルダ表示で動かす。
        """
        index_csv = self._find_excel_index_csv(root)
        self.excel_index_rows = []
        self.binary_only_excluded_count = 0
        self.excel_index_loaded = False
        self.current_excel_row = None
        self.target_excel_combo["values"] = []
        self.target_excel_var.set("")

        if not index_csv:
            return False

        try:
            with index_csv.open("r", encoding="utf-8-sig", newline="") as f:
                all_rows = list(csv.DictReader(f))
            # 値・書式・Obj・VBA全文がすべて差分なしで、
            # mainが内部バイナリ差のみと判定したExcelは、お客様確認一覧から除外する。
            self.binary_only_excluded_count = sum(
                1 for row in all_rows if str(row.get("binary_only_diff", "0")).strip() == "1"
            )
            self.excel_index_rows = [
                row for row in all_rows
                if str(row.get("binary_only_diff", "0")).strip() != "1"
            ]
            self.excel_index_loaded = True
        except Exception as e:
            messagebox.showwarning("Excel一覧", f"excel_compare_index.csv の読み込みに失敗しました。\n{e}")
            return False

        labels = [row.get("rel_path", "") for row in self.excel_index_rows]
        self.target_excel_combo["values"] = labels

        if labels:
            self.target_excel_combo.current(0)
            self.target_excel_var.set(labels[0])
            self.current_excel_row = self.excel_index_rows[0]

        # excel_compare_index.csv を正常に読み込めた場合は、
        # 全行が内部差のみとして除外され labels が0件でも True を返す。
        # これにより、report_dir直下のHTMLを単一フォルダ表示として再表示しない。
        return True

    def on_select_excel_target(self, _event=None):
        """対象Excel変更時に、そのファイルの詳細HTMLを再読み込みする。"""
        idx = self.target_excel_combo.current()
        if idx < 0 or idx >= len(self.excel_index_rows):
            return

        self.current_excel_row = self.excel_index_rows[idx]
        self._load_html_for_current_target()

    def _current_html_root(self, fallback_root: Path) -> Path:
        if self.current_excel_row:
            pair_dir = self.current_excel_row.get("pair_diff_dir", "").strip()
            if pair_dir:
                p = Path(pair_dir)
                if p.exists():
                    return p
        return fallback_root

    def _pair_excel_paths(self) -> tuple[Path | None, Path | None]:
        """選択中の比較ペアに対応するExcel本体の左右パスを返す。"""
        if not self.current_excel_row:
            return None, None

        map_keys = {
            "a_vs_b": ("a_path", "b_path"),
            "a_vs_c": ("a_path", "c_path"),
            "b_vs_c": ("b_path", "c_path"),
            "c_vs_d": ("c_path", "d_path"),
        }
        left_key, right_key = map_keys.get(self.current_pair, ("a_path", "b_path"))
        left_s = self.current_excel_row.get(left_key, "").strip()
        right_s = self.current_excel_row.get(right_key, "").strip()
        left = Path(left_s) if left_s else None
        right = Path(right_s) if right_s else None
        return left, right

    def open_excel_winmerge(self):
        """
        選択中のExcel本体をWinMergeで比較表示する。
        WinMerge側のMS-Excel展開プラグインで、値・コメント・シート概要を確認する。
        """
        if not self.current_excel_row:
            messagebox.showinfo(
                "Excel WinMerge",
                "Excel比較一覧が読み込まれていません。\n"
                "merge_main_excel_release.py 実行後の report_dir を指定してください。"
            )
            return

        left, right = self._pair_excel_paths()
        if not left or not right or not left.exists() or not right.exists():
            messagebox.showwarning(
                "Excel WinMerge",
                "選択した比較ペアのExcelファイルが存在しません。\n\n"
                f"LEFT: {left or ''}\nRIGHT: {right or ''}"
            )
            return

        try:
            _open_winmerge_pair(self.winmerge_var.get().strip(), left, right)
        except Exception as e:
            messagebox.showerror("Excel WinMerge", f"ExcelをWinMergeで開けませんでした。\n\n{type(e).__name__}: {e}")

    def _load_html_for_current_target(self):
        root = Path(self.report_dir_var.get().strip())
        html_root = self._current_html_root(root)

        self.html_map.clear()
        self.status_map.clear()

        # indexは存在するが、全対象が binary_only_diff として除外された場合。
        # report_dir配下のHTMLを再度表示すると「除外したのに詳細が見える」状態に
        # なるため、確認対象なしの案内表示だけを行う。
        if self.excel_index_loaded and not self.current_excel_row:
            self.tree.delete(*self.tree.get_children())
            self.target_excel_var.set("")
            for kind, _label in KINDS:
                self.tab_paths[kind].set("")
                text_widget = self.tab_texts[kind]
                text_widget.delete("1.0", tk.END)
                text_widget.tag_delete("diff_line")
                text_widget.tag_delete("current_diff")
                self.diff_line_map[kind] = []
                self.diff_index_map[kind] = -1
                self._update_diff_label(kind)
                text_widget.insert(
                    "1.0",
                    "確認対象のExcelはありません。\n\n"
                    f"内部差のみとして除外したExcel: {self.binary_only_excluded_count}件\n\n"
                    "値・数式／書式／Obj／VBA全文の確認可能な項目が"
                    "すべて差分なしだったため、\n"
                    "お客様確認一覧から除外しています。\n"
                    "除外内容は excel_binary_only_diff_report.csv で確認できます。"
                )
            return

        for pair, _pair_label in PAIRS:
            for kind, _kind_label in KINDS:
                p = self._find_html(html_root, pair, kind)
                if p:
                    self.html_map[(pair, kind)] = p

                if kind == "vba":
                    # VBAの○/×はHTMLの見た目ではなく、全文ファイルの実差分で判定する。
                    self.status_map[(pair, kind)] = self._vba_status_for_pair(pair, p)
                elif p:
                    self.status_map[(pair, kind)] = _detect_diff_status_from_html(p)
                else:
                    self.status_map[(pair, kind)] = (NO_DATA_MARK, "HTMLなし")

        self.tree.delete(*self.tree.get_children())
        for pair, label in PAIRS:
            vals = []
            for kind, _ in TREE_KINDS:
                mark, _reason = self.status_map.get((pair, kind), (NO_DATA_MARK, "未確認"))
                vals.append(mark)
            self.tree.insert("", "end", iid=pair, values=(label, *vals))

        if self.tree.get_children():
            target_pair = self.current_pair if self.current_pair in self.tree.get_children() else self.tree.get_children()[0]
            self.tree.selection_set(target_pair)
            self.tree.focus(target_pair)
            self.current_pair = target_pair

        self.refresh_current_pair()


    def _candidate_dirs(self, root: Path) -> list[Path]:
        """
        HTMLを探す候補フォルダ。
        """
        names = [
            "",
            "excel_html",
            "converted_html",
            "excel_diff_html",
            "diff_html",
            "html",
            "winmerge_html",
            "_runtime_temp",
            "_runtime_temp/pair_diffs",
        ]
        out: list[Path] = []
        for name in names:
            p = root / name if name else root
            if p.exists() and p.is_dir() and p not in out:
                out.append(p)
        return out

    def _find_html(self, root: Path, pair: str, kind: str) -> Path | None:
        special = {
            "review_values": "review_required_values.html",
            "review_formats": "review_required_formats.html",
        }
        expected = special.get(kind, f"{pair}_{kind}.html")

        # 直下・候補フォルダ優先
        for d in self._candidate_dirs(root):
            p = d / expected
            if p.exists():
                return p

        # 指定フォルダ以下を緩く探索
        try:
            for p in root.rglob("*.html"):
                if p.name.lower() == expected.lower():
                    return p
        except Exception:
            pass

        return None

    def load_html_reports(self):
        root = Path(self.report_dir_var.get().strip())
        if not root.exists():
            messagebox.showwarning("フォルダ確認", f"フォルダが存在しません。\n{root}")
            return

        has_index = self._load_excel_index(root)
        self._load_html_for_current_target()

        found = len(self.html_map)
        diff_count = sum(1 for mark, _ in self.status_map.values() if mark == HAS_DIFF_MARK)
        no_diff_count = sum(1 for mark, _ in self.status_map.values() if mark == NO_DIFF_MARK)
        no_data_count = sum(1 for mark, _ in self.status_map.values() if mark == NO_DATA_MARK)
        if has_index:
            mode = f"Excel確認対象={len(self.excel_index_rows)}件 / 内部差のみ除外={self.binary_only_excluded_count}件"
        else:
            mode = "単一HTMLフォルダ表示"
        self.status_var.set(
            f"{mode} / HTML読込={found}件 / 差分あり={diff_count} / "
            f"差分なし={no_diff_count} / 取得不可={no_data_count} / フォルダ={root}"
        )

    def on_select_pair(self, _event=None):
        sel = self.tree.selection()
        if not sel:
            return
        self.current_pair = str(sel[0])
        self.refresh_current_pair()

    # ------------------------------------------------------------------
    # Display / open
    # ------------------------------------------------------------------
    def _current_kind(self) -> str:
        try:
            idx = self.nb.index(self.nb.select())
            return KINDS[idx][0]
        except Exception:
            return "values"

    def refresh_current_pair(self):
        pair = getattr(self, "current_pair", "a_vs_b")
        for kind, label in KINDS:
            p = self.html_map.get((pair, kind))
            mark, reason = self.status_map.get((pair, kind), (NO_DATA_MARK, "未確認"))
            self.tab_paths[kind].set(str(p) if p else "")

            text = self.tab_texts[kind]
            text.delete("1.0", tk.END)
            text.tag_delete("diff_line")
            text.tag_delete("current_diff")
            text.tag_configure("diff_line", background="#fff2cc")
            text.tag_configure("current_diff", background="#ffd966")

            self.diff_line_map[kind] = []
            self.diff_index_map[kind] = -1

            pair_label = "生成D反映確認" if kind in {"review_values", "review_formats"} else dict(PAIRS).get(pair, pair)
            header = [
                f"【{pair_label} / {label}】",
                f"判定: {mark}  （○=差分なし / ×=差分あり / -=取得不可）",
                f"理由: {reason}",
                "",
            ]

            if not p:
                if kind == "vba" and mark in {NO_DIFF_MARK, HAS_DIFF_MARK}:
                    header += [
                        "VBAはHTMLではなく、抽出済みの全文ファイルで比較しています。",
                        "詳細を確認する場合は「VBAをWinMerge」を使用してください。",
                    ]
                elif kind in {"review_values", "review_formats"}:
                    header += [
                        "要確認HTMLがありません。",
                        "Fix14以降のメインでレポートを再生成してください。",
                    ]
                else:
                    header += [
                        "HTMLファイルが見つかりません。",
                        "",
                        "想定ファイル名:",
                        f"  {pair}_{kind}.html",
                        "",
                        "report_dirまたはExcel HTMLフォルダを確認してください。",
                    ]
                body = "\n".join(header)
                text.insert("1.0", body)
                self._update_diff_label(kind)
                continue

            try:
                html = _load_html_text(p)
                preview = _html_to_text_for_preview(html)
            except Exception as e:
                preview = f"HTML読み込みに失敗しました。\n{type(e).__name__}: {e}"

            if kind == "vba":
                header += [
                    "※ VBA列の○/×は、抽出済みVBA全文ファイルの内容比較で判定しています。",
                    "※ 下記HTMLは補助レポート表示です。詳細確認は「VBAをWinMerge」を使用してください。",
                    f"HTML: {p}",
                    "",
                    "------------------------------------------------------------",
                    "補助プレビュー",
                    "------------------------------------------------------------",
                    "",
                ]
            else:
                header += [
                    f"HTML: {p}",
                    "",
                    "------------------------------------------------------------",
                    "簡易プレビュー",
                    "------------------------------------------------------------",
                    "",
                ]

            body = "\n".join(header) + preview
            text.insert("1.0", body)

            # 差分行を抽出・ハイライト
            header_line_count = len(header)
            # VBAは全文比較が正式判定のため、HTML内のLEFT/RIGHTパス等を
            # 「差分移動」の対象にしない。
            diff_lines = [] if kind == "vba" else _find_diff_lines(preview)
            # preview内行番号をText全体の行番号へ変換
            actual_lines = [header_line_count + n for n in diff_lines]
            self.diff_line_map[kind] = actual_lines
            self.diff_index_map[kind] = -1

            for line_no in actual_lines:
                try:
                    text.tag_add("diff_line", f"{line_no}.0", f"{line_no}.end")
                except Exception:
                    pass

            self._update_diff_label(kind)

    def _update_diff_label(self, kind: str):
        total = len(self.diff_line_map.get(kind, []))
        idx = self.diff_index_map.get(kind, -1)
        if total <= 0:
            self.diff_label_vars[kind].set("差分: - / -")
        elif idx < 0:
            self.diff_label_vars[kind].set(f"差分: 0 / {total}")
        else:
            self.diff_label_vars[kind].set(f"差分: {idx + 1} / {total}")

    def jump_diff(self, kind: str, step: int):
        lines = self.diff_line_map.get(kind, [])
        text = self.tab_texts[kind]

        if not lines:
            messagebox.showinfo("差分移動", "このタブ内に移動対象の差分行がありません。")
            return

        cur = self.diff_index_map.get(kind, -1)
        cur = (cur + step) % len(lines) if cur >= 0 else (0 if step >= 0 else len(lines) - 1)
        self.diff_index_map[kind] = cur

        line_no = lines[cur]
        text.tag_delete("current_diff")
        text.tag_configure("current_diff", background="#ffd966")
        text.tag_add("current_diff", f"{line_no}.0", f"{line_no}.end")
        text.mark_set("insert", f"{line_no}.0")
        text.see(f"{line_no}.0")
        text.focus_set()

        self._update_diff_label(kind)

    def _pair_sides(self) -> tuple[str, str]:
        pair = getattr(self, "current_pair", "a_vs_b")
        mapping = {
            "a_vs_b": ("a", "b"),
            "a_vs_c": ("a", "c"),
            "b_vs_c": ("b", "c"),
            "c_vs_d": ("c", "d"),
        }
        return mapping.get(pair, ("a", "b"))

    def _vba_extract_roots(self) -> list[Path]:
        """
        VBA全文抽出フォルダ候補を返す。

        基本:
          report_dir/excel_vba_extract

        ただし、HTMLフォルダを直接指定している場合もあるため、
        指定フォルダおよび親フォルダ側も探索する。
        """
        roots: list[Path] = []

        def add(p: Path):
            try:
                p = p.resolve()
            except Exception:
                pass
            if p.exists() and p.is_dir() and p not in roots:
                roots.append(p)

        base = Path(self.report_dir_var.get().strip())
        candidates = [
            base / "excel_vba_extract",
            base.parent / "excel_vba_extract",
            base.parent.parent / "excel_vba_extract",
        ]

        # VBA HTMLが見つかっている場合、その周辺も見る
        vba_index = self.html_map.get((getattr(self, "current_pair", "a_vs_b"), "vba"))
        if vba_index:
            candidates.extend([
                vba_index.parent / "excel_vba_extract",
                vba_index.parent.parent / "excel_vba_extract",
            ])

        for c in candidates:
            add(c)

        return roots

    def _find_full_vba_diffs(self) -> tuple[list[dict[str, object]], bool]:
        """
        VBA全文抽出ファイルを左右比較し、差分のあるものだけを返す。

        戻り値:
          (差分項目一覧, VBA全文抽出ファイルが存在したか)

        状態:
          changed : 左右に存在し、内容が異なる
          added   : 右側だけに存在する（左→右で追加）
          deleted : 左側だけに存在する（左→右で削除）

        内容が完全一致するVBAは、お客様の確認対象ではないため一覧に出さない。
        """
        left_side, right_side = self._pair_sides()
        exts = {".bas", ".cls", ".frm", ".txt"}
        out: list[dict[str, object]] = []
        seen: set[tuple[str, str, str]] = set()
        full_extract_found = False

        for root in self._vba_extract_roots():
            left_root = root / left_side
            right_root = root / right_side

            # 対象Excelが選択されている場合、そのブックの抽出フォルダだけに絞る。
            if self.current_excel_row and self.current_excel_row.get("rel_path", "").strip():
                selected_rel = Path(self.current_excel_row["rel_path"]).with_suffix("")
                selected_key = str(selected_rel).replace("\\", "__").replace("/", "__")
                left_root = left_root / selected_key
                right_root = right_root / selected_key

            if not left_root.exists() and not right_root.exists():
                continue

            full_extract_found = True

            def collect_files(base: Path) -> dict[str, tuple[str, Path]]:
                if not base.exists():
                    return {}
                items: dict[str, tuple[str, Path]] = {}
                for p in base.rglob("*"):
                    if not p.is_file() or p.suffix.lower() not in exts:
                        continue
                    rel_text = str(p.relative_to(base)).replace("\\", "/")
                    items[rel_text.lower()] = (rel_text, p)
                return items

            left_files = collect_files(left_root)
            right_files = collect_files(right_root)

            for rel_key in sorted(set(left_files) | set(right_files)):
                left_item = left_files.get(rel_key)
                right_item = right_files.get(rel_key)
                label = left_item[0] if left_item else right_item[0]
                left_file = left_item[1] if left_item else None
                right_file = right_item[1] if right_item else None

                unique_key = (str(root.resolve()), left_side, rel_key)
                if unique_key in seen:
                    continue
                seen.add(unique_key)

                if left_file is not None and right_file is not None:
                    try:
                        same = hashlib.sha256(left_file.read_bytes()).digest() == hashlib.sha256(right_file.read_bytes()).digest()
                    except Exception:
                        same = False
                    if same:
                        # 同一VBAは選択一覧に表示しない。
                        continue
                    state = "changed"
                    state_label = "変更"
                elif left_file is None and right_file is not None:
                    state = "added"
                    state_label = f"追加（{right_side.upper()}側のみ）"
                elif left_file is not None and right_file is None:
                    state = "deleted"
                    state_label = f"削除（{left_side.upper()}側のみ）"
                else:
                    continue

                out.append({
                    "state": state,
                    "state_label": state_label,
                    "label": label,
                    "left_file": left_file,
                    "right_file": right_file,
                })

        return out, full_extract_found

    def _vba_status_for_pair(self, pair: str, vba_html: Path | None) -> tuple[str, str]:
        """
        VBA列の○/×判定は、HTML内の見た目やパス差分ではなく、
        VBA全文抽出ファイル同士の実内容比較を正式な判定とする。

        これにより、HTML内の LEFT/RIGHT パス表記などを理由に
        「×」となる誤表示を防ぐ。
        """
        previous_pair = getattr(self, "current_pair", "a_vs_b")
        try:
            self.current_pair = pair
            full_items, full_extract_found = self._find_full_vba_diffs()
        finally:
            self.current_pair = previous_pair

        if full_extract_found:
            if full_items:
                counts = {"changed": 0, "added": 0, "deleted": 0}
                for item in full_items:
                    state = str(item.get("state", ""))
                    if state in counts:
                        counts[state] += 1
                detail = []
                if counts["changed"]:
                    detail.append(f'変更 {counts["changed"]}')
                if counts["added"]:
                    detail.append(f'追加 {counts["added"]}')
                if counts["deleted"]:
                    detail.append(f'削除 {counts["deleted"]}')
                return HAS_DIFF_MARK, "VBA全文差分: " + " / ".join(detail)
            return NO_DIFF_MARK, "VBA全文を比較した結果、差分なし"

        # VBA全文抽出データが無い過去レポートのみ、従来HTML判定へフォールバック
        if vba_html and vba_html.exists():
            mark, reason = _detect_diff_status_from_html(vba_html)
            return mark, f"全文抽出なし・HTML判定: {reason}"
        return NO_DATA_MARK, "VBA全文抽出ファイル／HTMLなし"

    def _make_empty_vba_side_file(self, missing_side: str, label: str) -> Path:
        """
        追加/削除VBAをWinMergeで確認する際の空ファイルを作成する。
        """
        work_root = Path(tempfile.gettempdir()) / "excel_diff_viewer_vba_empty"
        work_root.mkdir(parents=True, exist_ok=True)
        safe_label = re.sub(r'[<>:"/\\|?*]', "_", label)
        empty_file = work_root / f"__EMPTY_{missing_side.upper()}__{safe_label}"
        empty_file.write_text("", encoding="utf-8")
        return empty_file

    def _close_vba_select_window(self) -> None:
        """VBA選択画面を閉じ、管理参照を解除する。"""
        if self._vba_select_window is not None:
            try:
                if self._vba_select_window.winfo_exists():
                    self._vba_select_window.destroy()
            except Exception:
                pass
        self._vba_select_window = None

    def _prepare_vba_select_window(self, title: str, geometry: str) -> tk.Toplevel:
        """
        VBA選択画面を作成する。
        既に選択画面がある場合は、古い画面を閉じて現在の比較ペア用に作り直す。
        モーダルにはせず、WinMergeを開いた後もそのまま残す。
        """
        self._close_vba_select_window()

        dlg = tk.Toplevel(self)
        self._vba_select_window = dlg
        dlg.title(title)
        dlg.geometry(geometry)
        dlg.transient(self)
        dlg.protocol("WM_DELETE_WINDOW", self._close_vba_select_window)
        dlg.rowconfigure(1, weight=1)
        dlg.columnconfigure(0, weight=1)
        return dlg

    def _show_vba_full_pair_window(self, items: list[dict[str, object]]) -> None:
        """
        差分のあるVBA全文ファイルだけを一覧表示する。

        - 同一内容のVBAは一覧に出さない
        - 変更 / 追加 / 削除 を明示する
        - WinMergeを開いても一覧画面は閉じず、続けて確認できる
        """
        if not items:
            return

        dlg = self._prepare_vba_select_window("VBA全文差分を選択", "900x520")
        left_side, right_side = self._pair_sides()

        ttk.Label(
            dlg,
            text=(
                f"差分のあるVBAのみ表示しています。比較: {left_side.upper()} vs {right_side.upper()}\n"
                "「変更」「追加」「削除」から対象を選択し、連続してWinMergeで確認できます。"
            ),
            padding=(8, 6),
        ).grid(row=0, column=0, sticky="ew")

        frame = ttk.Frame(dlg, padding=(8, 0))
        frame.grid(row=1, column=0, sticky="nsew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        tree = ttk.Treeview(frame, columns=("state", "path"), show="headings", selectmode="browse")
        tree.heading("state", text="状態")
        tree.heading("path", text="VBAファイル")
        tree.column("state", width=145, stretch=False, anchor="w")
        tree.column("path", width=680, stretch=True, anchor="w")

        y = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        x = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=y.set, xscrollcommand=x.set)

        for i, item in enumerate(items):
            tree.insert(
                "",
                "end",
                iid=str(i),
                values=(str(item["state_label"]), str(item["label"])),
            )

        tree.grid(row=0, column=0, sticky="nsew")
        y.grid(row=0, column=1, sticky="ns")
        x.grid(row=1, column=0, sticky="ew")

        status_var = tk.StringVar(value=f"差分のあるVBA: {len(items)}件　対象を選択して「WinMergeで開く」を押してください。")
        ttk.Label(dlg, textvariable=status_var, padding=(8, 4), foreground="#555555").grid(
            row=2, column=0, sticky="ew"
        )

        def open_selected() -> None:
            selected = tree.selection()
            if not selected:
                messagebox.showinfo("VBA全文差分", "対象を選択してください。", parent=dlg)
                return

            item = items[int(selected[0])]
            label = str(item["label"])
            state_label = str(item["state_label"])
            left_file = item.get("left_file")
            right_file = item.get("right_file")

            if left_file is None:
                left_file = self._make_empty_vba_side_file(left_side, label)
            if right_file is None:
                right_file = self._make_empty_vba_side_file(right_side, label)

            try:
                _open_winmerge_pair(self.winmerge_var.get().strip(), Path(left_file), Path(right_file))
                status_var.set(f"WinMerge表示中: {state_label}　{label}　　続けて別のVBAを選択できます。")
            except Exception as e:
                messagebox.showerror(
                    "VBA WinMerge",
                    f"VBA全文ファイルをWinMergeで開けませんでした。\n\n{type(e).__name__}: {e}",
                    parent=dlg,
                )

        btns = ttk.Frame(dlg, padding=(8, 8))
        btns.grid(row=3, column=0, sticky="e")
        ttk.Button(btns, text="WinMergeで開く", command=open_selected).grid(row=0, column=0, padx=(0, 6))
        ttk.Button(btns, text="閉じる", command=self._close_vba_select_window).grid(row=0, column=1)

        tree.bind("<Double-1>", lambda _e: open_selected())
        first = tree.get_children()
        if first:
            tree.selection_set(first[0])
            tree.focus(first[0])
            tree.focus_set()
        dlg.lift()

    def _show_vba_detail_html_window(self, detail_htmls: list[Path]) -> None:
        """
        全文抽出ファイルが無い場合のフォールバック選択画面。
        個別差分HTMLをテキスト化してWinMerge表示する。
        この画面も連続確認できるよう開いたままにする。
        """
        if not detail_htmls:
            return

        dlg = self._prepare_vba_select_window("VBA差分を選択（HTML復元）", "820x500")

        ttk.Label(
            dlg,
            text=(
                "VBA全文抽出ファイルが無いため、個別差分HTMLから復元してWinMerge表示します。\n"
                "選択画面は開いたままです。続けて別のVBAを確認できます。"
            ),
            padding=(8, 6),
        ).grid(row=0, column=0, sticky="ew")

        frame = ttk.Frame(dlg, padding=(8, 0))
        frame.grid(row=1, column=0, sticky="nsew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        lb = tk.Listbox(frame, exportselection=False)
        y = ttk.Scrollbar(frame, orient="vertical", command=lb.yview)
        x = ttk.Scrollbar(frame, orient="horizontal", command=lb.xview)
        lb.configure(yscrollcommand=y.set, xscrollcommand=x.set)

        for p in detail_htmls:
            lb.insert(tk.END, p.name)

        lb.grid(row=0, column=0, sticky="nsew")
        y.grid(row=0, column=1, sticky="ns")
        x.grid(row=1, column=0, sticky="ew")

        status_var = tk.StringVar(value="対象を選択して「WinMergeで開く」を押してください。")
        ttk.Label(dlg, textvariable=status_var, padding=(8, 4), foreground="#555555").grid(
            row=2, column=0, sticky="ew"
        )

        def open_selected() -> None:
            sel = lb.curselection()
            if not sel:
                messagebox.showinfo("VBA差分選択", "対象を選択してください。", parent=dlg)
                return

            target = detail_htmls[int(sel[0])]
            try:
                left_text, right_text = _extract_side_texts_from_diff_html(target)

                work_root = Path(tempfile.gettempdir()) / "excel_diff_viewer_vba_winmerge"
                work_root.mkdir(parents=True, exist_ok=True)

                stem = target.name[:-5] if target.name.lower().endswith(".html") else target.name
                left_file = work_root / f"{stem}.LEFT.txt"
                right_file = work_root / f"{stem}.RIGHT.txt"

                left_file.write_text(left_text, encoding="utf-8", errors="replace")
                right_file.write_text(right_text, encoding="utf-8", errors="replace")
                _open_winmerge_pair(self.winmerge_var.get().strip(), left_file, right_file)
                status_var.set(f"WinMerge表示中: {target.name}　　続けて別のVBAを選択できます。")
            except Exception as e:
                messagebox.showerror(
                    "VBA WinMerge",
                    f"VBA差分をWinMergeで開けませんでした。\n\n{type(e).__name__}: {e}",
                    parent=dlg,
                )

        btns = ttk.Frame(dlg, padding=(8, 8))
        btns.grid(row=3, column=0, sticky="e")
        ttk.Button(btns, text="WinMergeで開く", command=open_selected).grid(row=0, column=0, padx=(0, 6))
        ttk.Button(btns, text="閉じる", command=self._close_vba_select_window).grid(row=0, column=1)

        lb.bind("<Double-1>", lambda _e: open_selected())
        lb.selection_set(0)
        lb.focus_set()
        dlg.lift()

    def open_vba_winmerge(self):
        """
        VBA差分をWinMergeで確認する。

        優先順位:
          1. VBA全文抽出ファイルを直接比較し、差分のあるものだけ一覧表示
          2. 全文抽出ファイルが無い場合のみ、個別差分HTMLから復元して比較
        """
        pair = getattr(self, "current_pair", "a_vs_b")

        # 正式方針: VBA全文抽出ファイルを優先する。
        full_items, full_extract_found = self._find_full_vba_diffs()
        if full_extract_found:
            if full_items:
                self._show_vba_full_pair_window(full_items)
            else:
                left_side, right_side = self._pair_sides()
                messagebox.showinfo(
                    "VBA WinMerge",
                    f"{left_side.upper()} vs {right_side.upper()} に差分のあるVBA全文ファイルはありません。"
                )
            return

        # フォールバック: 全文抽出ファイルが無い場合のみ、HTML復元方式を使う。
        vba_index = self.html_map.get((pair, "vba"))
        if not vba_index or not vba_index.exists():
            messagebox.showwarning(
                "VBA WinMerge",
                "VBA全文抽出ファイル、およびVBA差分HTMLが見つかりません。"
            )
            return

        detail_htmls = _find_vba_detail_htmls(vba_index)
        if detail_htmls:
            self._show_vba_detail_html_window(detail_htmls)
            return

        messagebox.showwarning(
            "VBA WinMerge",
            "VBA全文抽出ファイル、およびVBA個別差分HTMLが見つかりません。\n\n"
            "正式運用では、Excel差分生成側で以下を保存してください。\n"
            "  report_dir/excel_vba_extract/a,b,c,d/<workbook>/<module>.bas/.cls"
        )


    def open_html(self, kind: str):
        pair = getattr(self, "current_pair", "a_vs_b")
        p = self.html_map.get((pair, kind))
        if not p or not p.exists():
            messagebox.showwarning("HTML確認", f"HTMLファイルが見つかりません。\n{pair}_{kind}.html")
            return

        try:
            # ブラウザ側でも「前の差分」「次の差分」が使えるよう、
            # 元HTMLは変更せず、ツールバー注入済みHTMLを一時生成して開く。
            enhanced = _build_enhanced_html_tree(p)

            if not enhanced.exists():
                raise FileNotFoundError(f"生成HTMLが存在しません: {enhanced}")

            # Windowsでは file:// URI より os.startfile の方が、
            # 日本語パス・長いパス・空白入りパスで安定しやすい。
            if os.name == "nt":
                _open_path(enhanced)
            else:
                webbrowser.open(enhanced.resolve().as_uri())
        except Exception as e:
            messagebox.showwarning(
                "HTML確認",
                f"差分移動付きHTMLの生成に失敗しました。\n元HTMLを開きます。\n\n{type(e).__name__}: {e}"
            )
            try:
                webbrowser.open(p.resolve().as_uri())
            except Exception:
                _open_path(p)

    def open_current_kind_html(self):
        self.open_html(self._current_kind())


def main():
    parser = argparse.ArgumentParser(description="Excel差分HTMLビューア")
    parser.add_argument("--report-dir", default="", help="report_dir または Excel HTMLフォルダ")
    args = parser.parse_args()

    app = ExcelDiffViewer(report_dir=args.report_dir)
    app.mainloop()


if __name__ == "__main__":
    main()
