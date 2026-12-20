
# -*- coding: utf-8 -*-
from __future__ import annotations

import argparse
import configparser
import csv
import difflib
import hashlib
import html
import locale
import os
import shutil
import stat
import subprocess
import tempfile
import time
import zipfile
from datetime import datetime
from dataclasses import dataclass, field
from pathlib import Path
import unicodedata
from typing import Any, Optional, Tuple
from copy import copy
import re

try:
    import openpyxl
except Exception:  # pragma: no cover
    openpyxl = None

try:
    import xlrd  # .xls 読み取り用
except Exception:  # pragma: no cover
    xlrd = None

# Excel版追加:
# VBA差分は全文保存 + WinMerge表示を正式方針にする。
# この補助モジュールが同じsourceフォルダにある場合、Excel処理時に
# report_dir/excel_vba_extract/a,b,c,d/... へVBA全文を保存する。
try:
    from excel_vba_full_extract_utils import (
        extract_vba_for_abcd,
        write_vba_extract_log,
    )
except Exception as _vba_extract_import_error:  # pragma: no cover
    extract_vba_for_abcd = None
    write_vba_extract_log = None
    VBA_FULL_EXTRACT_IMPORT_ERROR = _vba_extract_import_error
else:
    VBA_FULL_EXTRACT_IMPORT_ERROR = None


APP_VERSION = 'Merge Tool Excel Integrated V28 Fix8B Excel-Full Writable CurrentOptimizations + AlarmRichTextRestore0629 + HMI Fix26 + TextPairAuto1MiBWarnPython0714 + TextPairThresholdArgGUI0715 + ExecutionTimeLog0717 + ObjectFunctionalLayoutSplit0719 + ManualReviewList0719'

# テキスト pair HTML 自動切替の既定しきい値。
# GUI / CLI から --text-pair-winmerge-threshold-mib を指定しない場合は 1.0 MiB。
# main() の引数解析後に、実行時の TEXT_PAIR_WINMERGE_THRESHOLD_BYTES へ反映する。
TEXT_PAIR_WINMERGE_THRESHOLD_MIB_DEFAULT = 1.0
TEXT_PAIR_WINMERGE_THRESHOLD_BYTES = int(TEXT_PAIR_WINMERGE_THRESHOLD_MIB_DEFAULT * 1024 * 1024)

TEXT_EXTS = {
    '.txt', '.csv', '.ini', '.cfg', '.conf', '.json', '.xml', '.yaml', '.yml',
    '.md', '.log', '.py', '.c', '.cpp', '.h', '.hpp', '.java', '.js', '.ts',
    '.html', '.htm', '.css', '.bat', '.cmd', '.ps1', '.vbs', '.sh',
    '.s', '.glade', '.def',
    # Qt / build / resource 系。いずれも中身はテキストなので Step1 の対象にする。
    '.i', '.in', '.pro', '.qrc', '.rc', '.ui', '.user',
}

TEXT_FILE_NAMES = {'makefile', 'version',}
EXCEL_EXTS = {'.xlsm', '.xlsx', '.xls'}

# ============================================================
# Step切替設定
# ============================================================
# Step1中は True にして、実行引数やGUI/wrapperが誤って
# --content-scope text-binary-excel を渡しても、必ずテキストのみで動かす。
# Step2（全ファイル対象）へ移行するときは False に変更し、
# --content-scope text-binary-excel で実行する。
FORCE_STEP1_TEXT_ONLY = False

CONFIRMED_DOCUMENTS_TARGETS = {
    'documents/アドレスマップ.xls',
    'documents/アラームテーブル.xls',
    'documents/トグルテーブル.xls',
    'documents/メッセージ表.xls',
    'documents/モニタテーブル.xls',
    'documents/機種コード表.xls',
    'documents/設定マップ.xlsm',
    'documents/単位系テーブル.xls',
}
SYSBLD_EXCLUDED_SUBTREES = (
    'sysbld/src/imm_model/',
    'sysbld/src/krnl/',
    'sysbld/src/libtoyo/',
)
PENDING_SCOPE_MEMOS = {
    
}

# ------------------------------------------------------------
# HMI scope (V26 customer-corrected physical layout)
# ------------------------------------------------------------
# HMIは `HMI/...` という単一物理フォルダではなく、
# K06xxxx 直下に配置された下記複数項目の論理スコープとして扱う。
# お客様確認: HMI以外は変更なし。HMI内のバイナリおよび .zip は対象外。
HMI_INCLUDE_DIRS = {
    'hmi800/',
    'mkhmi/',
    'Pdiskoffline/',
    'replace_dialog/',
    'replace_wait/',
    'starthmi/',
    'unziphmi/',
}

HMI_INCLUDE_FILES = {
    'CMakeLists.txt',
    'hmi800.sln',
    'hmi800_cmake_build.bat',
    'NextGenHMI.smproj',
    'smcmd.xml',
    'uwffilter64.cpp',
}

# HMI論理スコープで明示提示されたが、成果物／IDE管理ファイルのため対象外とするルート直下ファイル。
HMI_EXCLUDE_FILES = {
    'hmi800.sdf',
    'hmi800.v12.suo',
    'hmi800.zip',
    'uwffilter64.exe',
}

# HMI対象フォルダ配下にも同種の成果物が存在し得るため、HMIスコープ限定で除外する。
# Excel (.xls/.xlsx/.xlsm) は将来のExcel対応対象になり得るため、ここには含めない。
HMI_EXCLUDE_EXTS = {
    '.exe', '.dll', '.lib', '.zip', '.sdf', '.suo', '.pdb', '.obj',
}

HMI_EXCLUDE_DIRS = set()


QIQ_INCLUDE_DIRS = {
    # ディレクトリ丸ごと対象
    'QIQ/src/tapp/cslt/',
    'QIQ/src/tapp/eu63/',
    'QIQ/src/tapp/inetcnt/',
    'QIQ/src/tdisp/mm_1cyggrf/',
    'QIQ/src/tdisp/mm_1cylgrf/',
    'QIQ/src/tdisp/mm_injgrf/',
    'QIQ/src/tdisp/mm_plstgrf/',
}

QIQ_INCLUDE_FILES = {
    # top階層
    'QIQ/Makefile',

    # Master/TOYO/config は個別ファイル指定
    'QIQ/Master/TOYO/config/mm_gameninfo.def',
    'QIQ/Master/TOYO/config/version',

    # src/include は個別ファイル指定
    'QIQ/src/include/d_key.c',
    'QIQ/src/include/d_mcod.c',
    'QIQ/src/include/d_ucb.c',
    'QIQ/src/include/etx.h',
    'QIQ/src/include/etx_cf.h',
    'QIQ/src/include/mm_com.h',
    'QIQ/src/include/mm_dtlib.h',
    'QIQ/src/include/mm_gamen_def.h',
    'QIQ/src/include/t_shm_lib.h',

    # src/lib/libgamen は個別ファイル指定
    'QIQ/src/lib/libgamen/mm_gamen_period_commwk.c',

    # src/lib/libhtk は個別ファイル指定
    'QIQ/src/lib/libhtk/htkmain.h',

    # src/tdisp/mm_gamen は個別ファイル指定
    'QIQ/src/tdisp/mm_gamen/data_memory.c',
    'QIQ/src/tdisp/mm_gamen/gb000.glade',
    'QIQ/src/tdisp/mm_gamen/gb001.glade',
    'QIQ/src/tdisp/mm_gamen/gb002.glade',
    'QIQ/src/tdisp/mm_gamen/gb003.glade',
    'QIQ/src/tdisp/mm_gamen/gb00tb.xls',
    'QIQ/src/tdisp/mm_gamen/gb01tb.xls',
    'QIQ/src/tdisp/mm_gamen/gb02tb.xls',
}

QIQ_EXCLUDE_EXTS = {'.d', '.o', '.so'}


MARKER = '.generated_d_marker'
COVERAGE_TREE_DEFAULTS = ('HMI.txt', 'QIQ.txt')
TREE_LINE_RE = re.compile(r'^(?P<prefix>(?:[│ ]{4})*)(?:├── |└── )(?P<name>.+?)\s*$')

def split_csv_like(text, *, for_ext=False):
    """
    カンマ / セミコロン / 改行区切りを list 化する。
    """
    if text is None:
        return []

    s = str(text).strip()
    if not s:
        return []

    parts = re.split(r"[,\n;]+", s)
    out = []

    for p in parts:
        x = p.strip()
        if not x:
            continue

        x = x.replace("\\", "/")

        if for_ext:
            if not x.startswith("."):
                x = "." + x
            x = x.lower()
        else:
            x = x.strip("/")

        if x:
            out.append(x)

    return out


def normalize_rel_path(rel_path):
    if rel_path is None:
        return ''
    s = str(rel_path).replace("\\", "/").strip()
    while s.startswith("./"):
        s = s[2:]
    return s.strip("/")


def build_root_exclude_rules(args):
    """
    共通除外 + A/B/C 個別除外を root別ルールにする。
    """
    common_exts = split_csv_like(getattr(args, 'exclude_exts', ''), for_ext=True)
    common_dirs = split_csv_like(getattr(args, 'exclude_dirs', ''), for_ext=False)

    a_exts = split_csv_like(getattr(args, 'exclude_exts_a', ''), for_ext=True)
    b_exts = split_csv_like(getattr(args, 'exclude_exts_b', ''), for_ext=True)
    c_exts = split_csv_like(getattr(args, 'exclude_exts_c', ''), for_ext=True)

    a_dirs = split_csv_like(getattr(args, 'exclude_dirs_a', ''), for_ext=False)
    b_dirs = split_csv_like(getattr(args, 'exclude_dirs_b', ''), for_ext=False)
    c_dirs = split_csv_like(getattr(args, 'exclude_dirs_c', ''), for_ext=False)

    def uniq_keep_order(items):
        seen = set()
        out = []
        for x in items:
            k = x.lower()
            if k in seen:
                continue
            seen.add(k)
            out.append(x)
        return out

    return {
        'A': {
            'exts': set(common_exts + a_exts),
            'dirs': uniq_keep_order(common_dirs + a_dirs),
        },
        'B': {
            'exts': set(common_exts + b_exts),
            'dirs': uniq_keep_order(common_dirs + b_dirs),
        },
        'C': {
            'exts': set(common_exts + c_exts),
            'dirs': uniq_keep_order(common_dirs + c_dirs),
        },
    }


def is_excluded_for_root(rel_path, root_key, exclude_rules):
    rel_norm = normalize_rel_path(rel_path)
    rel_norm_l = rel_norm.lower()

    rule = exclude_rules.get(root_key, {})
    exts = rule.get('exts', set())
    dirs = rule.get('dirs', [])

    _, ext = os.path.splitext(rel_norm_l)
    if ext in exts:
        return True

    for d in dirs:
        d_norm = normalize_rel_path(d).lower()
        if not d_norm:
            continue
        if rel_norm_l == d_norm or rel_norm_l.startswith(d_norm + '/'):
            return True

    return False


def exclusion_reason_for_root(rel_path, root_key, exclude_rules):
    rel_norm = normalize_rel_path(rel_path)
    rel_norm_l = rel_norm.lower()

    rule = exclude_rules.get(root_key, {})
    exts = rule.get('exts', set())
    dirs = rule.get('dirs', [])

    _, ext = os.path.splitext(rel_norm_l)
    if ext in exts:
        return f'{root_key}個別拡張子除外: {ext}'

    for d in dirs:
        d_norm = normalize_rel_path(d).lower()
        if not d_norm:
            continue
        if rel_norm_l == d_norm or rel_norm_l.startswith(d_norm + '/'):
            return f'{root_key}個別フォルダ除外: {d}'

    return ''


# ============================================================
# sysbld相当フォルダ 論理パスマッピング
# ============================================================
# お客様資料より、世代によって同じ意味の領域が以下の3種類で存在する。
#   K03xxxx        -> sys500
#   K04xxx         -> sys600
#   K05/K06/K07    -> sysbld
# 比較・マージ判定ではすべて logical path = sysbld/... として扱い、
# 実ファイル参照時だけ A/B/C 各rootの物理フォルダへ戻す。
SYSBLD_LOGICAL_ROOT = 'sysbld'
SYSBLD_PHYSICAL_ROOTS = ('sysbld', 'sys600', 'sys500')


def detect_sysbld_physical_root(root_dir: Path) -> str:
    """
    A/B/C 各rootで sysbld相当フォルダを検出する。
    直下に複数候補がある場合は sysbld > sys600 > sys500 の順で優先する。
    見つからない場合は、出力先の既定として sysbld を返す。
    """
    for name in SYSBLD_PHYSICAL_ROOTS:
        if (root_dir / name).is_dir():
            return name
    return SYSBLD_LOGICAL_ROOT


def to_logical_rel_path(rel_path: str) -> str:
    """
    物理rel_pathを比較用の論理rel_pathへ変換する。
    sys500/src/x.c, sys600/src/x.c, sysbld/src/x.c はすべて
    sysbld/src/x.c として扱う。
    """
    rel = normalize_rel_path(rel_path)
    rel_l = rel.lower()
    for physical in SYSBLD_PHYSICAL_ROOTS:
        physical_l = physical.lower()
        if rel_l == physical_l:
            return SYSBLD_LOGICAL_ROOT
        prefix_l = physical_l + '/'
        if rel_l.startswith(prefix_l):
            return SYSBLD_LOGICAL_ROOT + '/' + rel[len(physical) + 1:]
    return rel


def logical_to_physical_rel_for_root(logical_rel_path: str, sysbld_physical_root: str) -> str:
    """
    論理rel_pathを、指定rootの物理rel_pathへ戻す。
    DはCベースなので、C側の検出結果を渡せばC側構成に合わせた出力先になる。
    """
    rel = normalize_rel_path(logical_rel_path)
    physical = sysbld_physical_root or SYSBLD_LOGICAL_ROOT
    if rel == SYSBLD_LOGICAL_ROOT:
        return physical
    if rel.startswith(SYSBLD_LOGICAL_ROOT + '/'):
        return physical + '/' + rel[len(SYSBLD_LOGICAL_ROOT) + 1:]
    return rel


def build_logical_file_index(root_dir: Path, root_key: str, exclude_rules) -> dict[str, str]:
    """
    {logical_rel_path: physical_rel_path} を作る。
    A/B/Cで sys500/sys600/sysbld の名前が違っても、同じ logical rel に揃える。
    root個別除外は physical rel に対して適用する。
    """
    out: dict[str, str] = {}
    if not root_dir.exists():
        return out

    preferred_sys_root = detect_sysbld_physical_root(root_dir)

    def score_physical_rel(physical_rel: str) -> int:
        rel = normalize_rel_path(physical_rel)
        # 検出されたrootを最優先し、次に sysbld/sys600/sys500 の順で優先する。
        if rel == preferred_sys_root or rel.startswith(preferred_sys_root + '/'):
            return 0
        for i, name in enumerate(SYSBLD_PHYSICAL_ROOTS, start=1):
            if rel == name or rel.startswith(name + '/'):
                return i
        return 99

    for fp in root_dir.rglob('*'):
        if not fp.is_file():
            continue
        physical_rel = normalize_rel_path(str(fp.relative_to(root_dir)))
        if is_excluded_for_root(physical_rel, root_key, exclude_rules):
            continue
        logical_rel = to_logical_rel_path(physical_rel)

        old = out.get(logical_rel)
        if old is None or score_physical_rel(physical_rel) < score_physical_rel(old):
            out[logical_rel] = physical_rel

    return out


def _scope_root_selected(args, scope_root: str) -> bool:
    """デバッグ対象が指定された場合、必要なトップスコープだけを探索する。

    HMI は物理的には hmi800 / mkhmi / Pdiskoffline 等の複数ルートだが、
    内部スコープ名は 'HMI' として扱っている。
    そのため debug_target_prefix に hmi800/... を指定した場合も
    HMIスコープを探索対象に含める。
    """
    if not getattr(args, 'debug_single_target', False):
        return True
    requested = normalize_rel_path(
        getattr(args, 'debug_target_prefix', '') or getattr(args, 'debug_target_rel', '')
    )
    if not requested:
        return True

    requested_norm = requested.strip('/')
    top = requested_norm.split('/', 1)[0].lower()
    scope_norm = scope_root.lower()

    if scope_norm == 'hmi':
        if top == 'hmi':
            return True
        # hmi800/DataManager/... のようなHMI配下物理パス指定を許可する。
        if is_hmi_declared_path(requested_norm):
            return True

    return top == scope_norm


def _update_logical_index_with_file(
    out: dict[str, str],
    *,
    root_dir: Path,
    root_key: str,
    fp: Path,
    exclude_rules,
    preferred_sys_root: str,
) -> None:
    """探索済みの1ファイルを論理indexへ登録する。"""
    if not fp.exists() or not fp.is_file():
        return
    physical_rel = normalize_rel_path(str(fp.relative_to(root_dir)))
    if is_excluded_for_root(physical_rel, root_key, exclude_rules):
        return

    # V26: HMI論理スコープではバイナリ／.zipをindex登録前に除外する。
    # 大きな成果物を後段の読み込み・初期コピー対象にしない。
    if is_hmi_declared_path(physical_rel):
        hmi_ok, hmi_reason = is_hmi_target(physical_rel)
        if not hmi_ok:
            print(f'[EXCLUDE] HMI skipped before scan/copy: reason={hmi_reason} path={physical_rel}')
            return

    logical_rel = to_logical_rel_path(physical_rel)

    def score_physical_rel(physical: str) -> int:
        rel = normalize_rel_path(physical)
        if rel == preferred_sys_root or rel.startswith(preferred_sys_root + '/'):
            return 0
        for i, name in enumerate(SYSBLD_PHYSICAL_ROOTS, start=1):
            if rel == name or rel.startswith(name + '/'):
                return i
        return 99

    old = out.get(logical_rel)
    if old is None or score_physical_rel(physical_rel) < score_physical_rel(old):
        out[logical_rel] = physical_rel


def _walk_scope_dir(
    out: dict[str, str],
    *,
    root_dir: Path,
    root_key: str,
    base_dir: Path,
    exclude_rules,
    preferred_sys_root: str,
    sysbld_mode: bool = False,
) -> None:
    """
    対象として定義されたディレクトリ配下だけを探索する。
    共通除外フォルダとsysbld固有除外サブツリーには最初から入らない。
    """
    if not base_dir.exists() or not base_dir.is_dir():
        return

    for current, dirs, files in os.walk(base_dir, topdown=True):
        current_path = Path(current)

        kept_dirs = []
        for dirname in dirs:
            candidate_dir = current_path / dirname
            rel_for_check = normalize_rel_path(str((candidate_dir / '__dir_probe__').relative_to(root_dir)))
            if is_excluded_for_root(rel_for_check, root_key, exclude_rules):
                print(f'[EXCLUDE] skipped before scan/copy: root={root_key} dir={candidate_dir}')
                continue
            logical_dir = to_logical_rel_path(
                normalize_rel_path(str(candidate_dir.relative_to(root_dir)))
            ).rstrip('/') + '/'
            if sysbld_mode and is_sysbld_excluded_subtree(logical_dir):
                print(f'[SCOPE] sysbld excluded subtree not scanned: {logical_dir}')
                continue
            kept_dirs.append(dirname)
        dirs[:] = kept_dirs

        for filename in files:
            fp = current_path / filename
            _update_logical_index_with_file(
                out,
                root_dir=root_dir,
                root_key=root_key,
                fp=fp,
                exclude_rules=exclude_rules,
                preferred_sys_root=preferred_sys_root,
            )


def build_scope_first_logical_file_index(root_dir: Path, root_key: str, exclude_rules, args) -> dict[str, str]:
    """
    V25: 定義済み対象スコープだけを探索して logical index を作る。

    confirmed scope:
      - sysbld: sysbld相当/src のみ。固有除外サブツリーには入らない。
      - documents: CONFIRMED_DOCUMENTS_TARGETS の個別ファイルのみ。
      - HMI: HMI_INCLUDE_FILES / HMI_INCLUDE_DIRS のみ。
      - QIQ: QIQ_INCLUDE_FILES / QIQ_INCLUDE_DIRS のみ。

    scope_profile=all は後方互換のため従来の全体indexを使用する。
    """
    if getattr(args, 'scope_profile', '') == 'all':
        return build_logical_file_index(root_dir, root_key, exclude_rules)

    out: dict[str, str] = {}
    if not root_dir.exists():
        return out

    preferred_sys_root = detect_sysbld_physical_root(root_dir)

    def add_logical_file(logical_rel: str) -> None:
        physical_rel = logical_to_physical_rel_for_root(logical_rel, preferred_sys_root)
        _update_logical_index_with_file(
            out,
            root_dir=root_dir,
            root_key=root_key,
            fp=root_dir / physical_rel,
            exclude_rules=exclude_rules,
            preferred_sys_root=preferred_sys_root,
        )

    def walk_logical_dir(logical_dir: str, *, sysbld_mode: bool = False) -> None:
        physical_rel = logical_to_physical_rel_for_root(logical_dir.rstrip('/'), preferred_sys_root)
        _walk_scope_dir(
            out,
            root_dir=root_dir,
            root_key=root_key,
            base_dir=root_dir / physical_rel,
            exclude_rules=exclude_rules,
            preferred_sys_root=preferred_sys_root,
            sysbld_mode=sysbld_mode,
        )

    if _scope_root_selected(args, 'sysbld'):
        walk_logical_dir('sysbld/src/', sysbld_mode=True)

    if _scope_root_selected(args, 'documents'):
        for rel in sorted(CONFIRMED_DOCUMENTS_TARGETS):
            add_logical_file(rel)

    if _scope_root_selected(args, 'HMI'):
        for rel in sorted(HMI_INCLUDE_FILES):
            add_logical_file(rel)
        for rel in sorted(HMI_INCLUDE_DIRS):
            walk_logical_dir(rel)

    if _scope_root_selected(args, 'QIQ'):
        for rel in sorted(QIQ_INCLUDE_FILES):
            add_logical_file(rel)
        for rel in sorted(QIQ_INCLUDE_DIRS):
            walk_logical_dir(rel)

    return out


def copy_scope_first_c_base_to_generated_d(
    *,
    dir_c: Path,
    out_d: Path,
    c_logical_index: dict[str, str],
    logical_rels_to_copy: list[str],
    report_dir: Path,
    emit_scope_reports: bool,
) -> None:
    """
    Cの対象スコープファイルだけを生成Dへコピーする。
    スコープ外ファイルを一度コピーしてから削除する処理は行わない。
    """
    out_d.mkdir(parents=True, exist_ok=True)
    rows: list[dict[str, str]] = []

    for logical_rel in sorted(set(logical_rels_to_copy)):
        physical_rel = c_logical_index.get(logical_rel)
        if not physical_rel:
            continue
        src = dir_c / physical_rel
        if not src.exists() or not src.is_file():
            continue
        dst = out_d / physical_rel
        ensure_parent(dst)
        shutil.copy2(src, dst)
        # C原本の属性はDへ保持する。
        # Dで実際に変更・追加・削除する対象だけ、後段でwritable化する。
        rows.append({'logical_rel_path': logical_rel, 'physical_rel_path': physical_rel})
        print(f'[D-COPY] copied scope file: {physical_rel}')

    (out_d / MARKER).write_text('generated_D safe output directory', encoding='utf-8')

    if emit_scope_reports:
        debug_dir = report_dir / '_scope_debug'
        debug_dir.mkdir(parents=True, exist_ok=True)
        with (debug_dir / 'initial_scope_copy_report.csv').open('w', encoding='utf-8-sig', newline='') as f:
            writer = csv.DictWriter(f, fieldnames=['logical_rel_path', 'physical_rel_path'])
            writer.writeheader()
            writer.writerows(rows)
        (debug_dir / 'initial_scope_copy_summary.txt').write_text(
            f'app_name={APP_VERSION}\n'
            f'copy_mode=scope_first\n'
            f'copied_c_files={len(rows)}\n',
            encoding='utf-8',
        )


def indexed_path(root_dir: Path, logical_index: dict[str, str], logical_rel_path: str) -> Optional[Path]:
    physical_rel = logical_index.get(normalize_rel_path(logical_rel_path))
    if not physical_rel:
        return None
    p = root_dir / physical_rel
    return p if p.is_file() else None


def read_indexed_file_bytes(root_dir: Path, logical_index: dict[str, str], logical_rel_path: str) -> Optional[bytes]:
    p = indexed_path(root_dir, logical_index, logical_rel_path)
    if p is None:
        return None
    return p.read_bytes()


def output_rel_for_d(logical_rel_path: str, c_logical_index: dict[str, str], c_sysbld_physical_root: str) -> str:
    """
    D側の実出力rel_pathを返す。
    Cに存在するファイルはCの物理relをそのまま使う。
    Bのみ追加などCに存在しないファイルは、C側sysbld相当フォルダ名に合わせる。
    """
    logical_rel = normalize_rel_path(logical_rel_path)
    if logical_rel in c_logical_index:
        return normalize_rel_path(c_logical_index[logical_rel])
    return logical_to_physical_rel_for_root(logical_rel, c_sysbld_physical_root)


def remove_logical_rel_from_out(out_d: Path, logical_rel_path: str, c_logical_index: dict[str, str], c_sysbld_physical_root: str) -> None:
    remove_rel_from_out(out_d, output_rel_for_d(logical_rel_path, c_logical_index, c_sysbld_physical_root))

def apply_debug_filter_to_rels(all_rels, args):
    """
    debug-target-rel / debug-target-prefix を rel 一覧に反映する。
    - debug_single_target=True かつ debug_target_rel が完全一致 → 1件
    - debug_target_prefix があれば prefix 展開
    - どちらも無ければ全件

    V28 Fix2:
      HMI は物理的な HMI/ 親フォルダを持たない論理スコープ。
      raw_rels は hmi800/... / mkhmi/... / CMakeLists.txt のようなルート直下relになるため、
      debug_target_prefix=HMI を単純な prefix 一致で処理すると count=0 になる。
      HMI 指定時は is_hmi_target() で論理スコープ対象を抽出する。

    Fix15:
      HMI配下の日本語ファイル名指定で、完全prefix一致が取れない場合でも、
      Unicode正規化・大小文字無視・ファイル名一致で単体抽出できるようにする。
    """
    rels = sorted({normalize_rel_path(r) for r in all_rels if r})

    if not getattr(args, 'debug_single_target', False):
        return rels

    debug_rel = normalize_rel_path(getattr(args, 'debug_target_rel', ''))
    debug_prefix = normalize_rel_path(getattr(args, 'debug_target_prefix', ''))

    def _loose_norm(value: str) -> str:
        v = normalize_rel_path(value or '').replace('\\', '/').strip().strip('"').strip("'").strip('/')
        v = unicodedata.normalize('NFC', v)
        return v.casefold()

    def _basename(value: str) -> str:
        return _loose_norm(value).split('/')[-1]

    def _is_hmi_request(value: str) -> bool:
        v = normalize_rel_path(value).strip('/')
        if v.casefold() == 'hmi':
            return True
        # hmi800/DataManager/... のようなHMI物理パス指定もHMI指定として扱う。
        return is_hmi_declared_path(v)

    def _matches_debug_request(rel: str, request: str) -> bool:
        rel_norm = normalize_rel_path(rel).strip('/')
        req_norm = normalize_rel_path(request).strip('/')

        if rel_norm == req_norm or rel_norm.startswith(req_norm + '/'):
            return True

        rel_l = _loose_norm(rel_norm)
        req_l = _loose_norm(req_norm)

        if rel_l == req_l or rel_l.startswith(req_l + '/'):
            return True

        # HMI論理スコープ内の物理パス指定に対応。
        # 例: request=hmi800/DataManager/次世代HMI_パラメータ一覧.xlsm
        if is_hmi_declared_path(req_norm) and is_hmi_target(rel_norm)[0]:
            if rel_l == req_l or rel_l.endswith('/' + req_l):
                return True
            # フルパス一致が取れない環境差に備え、HMI対象内ではファイル名一致も許可する。
            # 同名が複数ある場合は後段で複数件になり、ログ上 count で分かる。
            if _basename(rel_norm) and _basename(rel_norm) == _basename(req_norm):
                return True

        return False

    def _filter_by_request(request: str):
        matched = [r for r in rels if _matches_debug_request(r, request)]
        if matched:
            return matched

        # HMI指定だけは、prefix表記差で0件になると確認効率が悪いため、
        # 最後にHMI対象内のファイル名一致で救済する。
        req_norm = normalize_rel_path(request).strip('/')
        if is_hmi_declared_path(req_norm):
            req_base = _basename(req_norm)
            matched = [
                r for r in rels
                if is_hmi_target(r)[0] and _basename(r) == req_base
            ]
            if matched:
                print(f'[DEBUG] HMI loose filename match: request={req_norm} count={len(matched)}')
                for r in matched[:20]:
                    print(f'[DEBUG] HMI loose matched: {r}')
            return matched

        return matched

    if debug_prefix:
        if _is_hmi_request(debug_prefix) and normalize_rel_path(debug_prefix).strip('/').casefold() == 'hmi':
            return [r for r in rels if is_hmi_target(r)[0]]
        return _filter_by_request(debug_prefix)

    if debug_rel:
        if debug_rel in rels:
            return [debug_rel]

        if _is_hmi_request(debug_rel) and normalize_rel_path(debug_rel).strip('/').casefold() == 'hmi':
            return [r for r in rels if is_hmi_target(r)[0]]

        # 単一ファイルで見つからなければ prefix 扱いも許可
        return _filter_by_request(debug_rel)

    return rels


def read_file_bytes_if_effective(root_dir, rel_path, root_key, exclude_rules):
    """
    root別除外を反映した「有効存在」で bytes を返す。
    除外なら None = 存在しない扱い。
    """
    rel_path = normalize_rel_path(rel_path)

    if is_excluded_for_root(rel_path, root_key, exclude_rules):
        return None

    full_path = Path(root_dir) / rel_path
    if not full_path.is_file():
        return None

    return full_path.read_bytes()



@dataclass
class Decision:
    rel_path: str
    action: str
    reason: str
    note: str = ''


@dataclass
class ExcelBasicMergeResult:
    """xlsx/xlsm のセル基本属性を C ベースDへ反映した結果。"""
    supported: bool
    applied_count: int = 0
    conflict_applied_count: int = 0
    skipped_by_mode_count: int = 0
    pending_count: int = 0
    rows: list[dict[str, str]] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    large_diff_sheet_rows: list[dict[str, str]] = field(default_factory=list)
    # 大量差分シートの構造調査用。正式なD反映判定には使用しない。
    large_diff_pattern_rows: list[dict[str, str]] = field(default_factory=list)
    large_diff_transition_rows: list[dict[str, str]] = field(default_factory=list)
    # Fix25: gc03tb PageHotrunner 一括書式反映試験の代表セル検証ログ
    bulk_format_trial_rows: list[dict[str, str]] = field(default_factory=list)
    # Fix26: 保存後のB/D全範囲書式検証ログ
    bulk_format_full_verify_rows: list[dict[str, str]] = field(default_factory=list)

    @property
    def needs_review(self) -> bool:
        return self.conflict_applied_count > 0 or self.pending_count > 0


@dataclass
class DiffSummary:
    compared_as: str
    left: Path
    right: Path
    html_paths: list[Path]
    notes: list[str] = field(default_factory=list)


@dataclass
class CellInfo:
    value: str
    formula: str
    fill_rgb: str
    border_sig: str


@dataclass
class ObjectInfo:
    source: str
    obj_type: str
    name: str
    text: str
    on_action: str
    left: float
    top: float
    width: float
    height: float
    # Excel COM の Shape/OLEObject 位置情報。
    # コメント/メモの場合、必ずしもコメント元セルと完全一致するとは限らないため、
    # HTMLでは「位置セル目安」として表示する。
    top_left_cell: str = ''
    bottom_right_cell: str = ''
    # コメント/メモ由来のShapeの場合、Worksheet.Commentsからコメント元セルを逆引きする。
    # 取れない場合は空欄。
    comment_cell: str = ''
    comment_text_preview: str = ''


@dataclass
class WorkbookSnapshot:
    sheets: dict[str, dict[str, CellInfo]]
    notes: list[str]
    objects_by_sheet: dict[str, list[ObjectInfo]] = field(default_factory=dict)


def parse_tree_txt(tree_path: Path) -> tuple[str, set[str]]:
    """
    tree.txt から (root_name, file_paths) を返す。
    root_name は 'HMI' / 'QIQ' など。
    file_paths は 'QIQ/Makefile' のような「ファイルだけ」の相対パス集合。
    """
    # BOM を吸収
    lines = tree_path.read_text(encoding='utf-8-sig', errors='replace').splitlines()

    # root 名を取得
    root_name = ''
    for line in lines:
        s = line.strip()
        if not s:
            continue
        if 'directories' in s and 'files' in s:
            continue
        if '├──' not in s and '└──' not in s:
            root_name = s
            break

    if not root_name:
        raise RuntimeError(f'root 名が読み取れません: {tree_path}')

    nodes: list[tuple[int, str]] = []

    for raw_line in lines:
        # NBSP やタブを普通のスペースへ寄せる
        line = raw_line.replace('\u00A0', ' ').replace('\t', '    ')

        marker_pos = line.find('├── ')
        if marker_pos < 0:
            marker_pos = line.find('└── ')
        if marker_pos < 0:
            continue

        prefix = line[:marker_pos]
        name = line[marker_pos + 4:].strip()
        if not name:
            continue

        # tree の prefix は 4 文字単位（"│   " / "    "）
        depth = len(prefix) // 4 + 1
        nodes.append((depth, name))

    file_paths: set[str] = set()
    ancestors: list[str] = []

    for i, (depth, name) in enumerate(nodes):
        # ancestors の長さを depth-1 に合わせる
        while len(ancestors) >= depth:
            ancestors.pop()

        current_path = '/'.join([root_name] + ancestors + [name])

        # 次のノードが自分より深ければ directory
        next_depth = nodes[i + 1][0] if i + 1 < len(nodes) else 0
        is_dir = next_depth > depth

        if is_dir:
            ancestors.append(name)
        else:
            file_paths.add(normalize_rel(current_path))

    return root_name, file_paths



def load_expected_files_by_scope(
    script_dir: Path,
    rels: list[str],
    all_rel_keys: set[str],
    scope_profile: str,
) -> dict[str, set[str]]:
    """
    期待対象ファイル一覧を scope ごとに返す。
    HMI/QIQ は HMI.txt / QIQ.txt があればそれを優先。
    documents/sysbld はコードルールから動的生成。
    """
    expected: dict[str, set[str]] = {
        'sysbld': set(),
        'documents': set(),
        'HMI': set(),
        'QIQ': set(),
    }

    # まずコードルールで期待対象を作る
    for rel in rels:
        scope_name, scope_status, _ = evaluate_scope(rel, all_rel_keys, scope_profile)
        if scope_name in expected and scope_status == 'in_scope':
            expected[scope_name].add(normalize_rel(rel))

    # documents は固定リストが正
    expected['documents'] |= {normalize_rel(x) for x in CONFIRMED_DOCUMENTS_TARGETS}

    # HMI/QIQ は tree があればそちらで上書き
    for fname in COVERAGE_TREE_DEFAULTS:
        p = script_dir / fname
        if not p.exists():
            continue
        root_name, files = parse_tree_txt(p)
        print(f'[DEBUG] coverage tree loaded: {p.name} root={root_name} files={len(files)}')
        for sample in sorted(list(files))[:10]:
            print(f'[DEBUG] coverage tree sample: {sample}')
        if root_name in expected:
            expected[root_name] = files

    return expected

def read_validate_status_map(report_dir: Path) -> dict[str, str]:
    out: dict[str, str] = {}
    csv_path = report_dir / 'validate_report.csv'
    if not csv_path.exists():
        return out

    try:
        with csv_path.open('r', encoding='utf-8-sig', newline='') as f:
            reader = csv.DictReader(f)
            for row in reader:
                rel = normalize_rel(row.get('rel_path', ''))
                status = row.get('validate', '')

                if not rel:
                    continue

                # extra_in_generated は、生成D側にだけ存在する余分ファイル。
                # Step1のmismatch集計ではノイズになりやすいため除外する。
                if status == 'extra_in_generated':
                    continue

                out[rel] = status

    except Exception:
        pass

    return out


###  前のバージョン
def read_validate_status_map_prev(report_dir: Path) -> dict[str, str]:
    out: dict[str, str] = {}
    csv_path = report_dir / 'validate_report.csv'
    if not csv_path.exists():
        return out

    try:
        with csv_path.open('r', encoding='utf-8-sig', newline='') as f:
            reader = csv.DictReader(f)
            for row in reader:
                rel = normalize_rel(row.get('rel_path', ''))
                status = row.get('validate', '')
                if rel:
                    out[rel] = status
    except Exception:
        pass

    return out


def write_target_coverage_report(expected_files_by_scope, seen_in_scope_by_scope, report_dir: Path):
    """
    expected_files_by_scope:
        { 'HMI': set(...), 'QIQ': set(...) }

    seen_in_scope_by_scope:
        { 'HMI': set(...), 'QIQ': set(...) }

    expected は「最終的に今回の run で対象とみなすべき rel」
    seen は「実際に in_scope として処理した rel」
    """
    import csv

    cov_dir = report_dir / '_coverage'
    cov_dir.mkdir(parents=True, exist_ok=True)

    rows = []
    summary_lines = []

    grand_expected = 0
    grand_seen = 0
    grand_missing = 0

    scopes = sorted(expected_files_by_scope.keys())

    for scope in scopes:
        expected = set(expected_files_by_scope.get(scope, set()))
        seen = set(seen_in_scope_by_scope.get(scope, set()))

        missing = sorted(expected - seen)
        extra = sorted(seen - expected)

        expected_count = len(expected)
        seen_count = len(seen)
        missing_count = len(missing)

        grand_expected += expected_count
        grand_seen += seen_count
        grand_missing += missing_count

        summary_lines.append(f'[{scope}]')
        summary_lines.append(f'expected_total={expected_count}')
        summary_lines.append(f'seen_in_run={seen_count}')
        summary_lines.append(f'missing_in_run={missing_count}')
        if extra:
            summary_lines.append(f'extra_in_run={len(extra)}')
        summary_lines.append('')

        for rel in sorted(expected):
            rows.append({
                'source_scope': scope,
                'rel_path': rel,
                'expected': '1',
                'seen_in_run': '1' if rel in seen else '0',
                'missing_in_run': '1' if rel in missing else '0',
            })

        for rel in extra:
            rows.append({
                'source_scope': scope,
                'rel_path': rel,
                'expected': '0',
                'seen_in_run': '1',
                'missing_in_run': '0',
            })

    summary_lines.append('[TOTAL]')
    summary_lines.append(f'expected_total={grand_expected}')
    summary_lines.append(f'seen_in_run={grand_seen}')
    summary_lines.append(f'missing_in_run={grand_missing}')
    summary_lines.append('')

    report_csv = cov_dir / 'target_coverage_report.csv'
    report_txt = cov_dir / 'target_coverage_summary.txt'

    fieldnames = ['source_scope', 'rel_path', 'expected', 'seen_in_run', 'missing_in_run']
    with open(report_csv, 'w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    report_txt.write_text('\n'.join(summary_lines), encoding='utf-8')


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b''):
            h.update(chunk)
    return h.hexdigest()


def same_file(p1: Optional[Path], p2: Optional[Path]) -> bool:
    if p1 is None or p2 is None or not p1.exists() or not p2.exists():
        return False
    if p1.stat().st_size != p2.stat().st_size:
        return False
    return sha256_file(p1) == sha256_file(p2)


def is_text_path(path: Path) -> bool:
    return path.suffix.lower() in TEXT_EXTS


def is_excel_path(path: Path) -> bool:
    return path.suffix.lower() in EXCEL_EXTS


def classify_path(path: Path) -> str:
    if is_excel_path(path):
        return 'excel'
    if path.name.lower() in TEXT_FILE_NAMES:
        return 'text'
    if is_text_path(path):
        return 'text'
    return 'binary'


# ============================================================
# VBA高速スキップ判定
# ============================================================
# A/B/C/D や pair 比較で同じExcelが何度も現れるため、
# 「このブックにVBAプロジェクトがあるか」の確認結果をキャッシュする。
_VBA_PRESENCE_CACHE: dict[str, tuple[Optional[bool], str]] = {}


def _vba_presence_cache_key(path: Path) -> str:
    try:
        return f'{path.suffix.lower()}:{sha256_file(path)}'
    except Exception:
        try:
            st = path.stat()
            return f'{path.resolve()}:{st.st_size}:{st.st_mtime_ns}'
        except Exception:
            return str(path.resolve())


def workbook_has_vba_project_fast(excel_path: Optional[Path]) -> tuple[Optional[bool], str]:
    """
    VBA全文抽出を始める前に、VBAを持ち得るブックかを高速判定する。

    Returns:
      (False, reason): VBA処理を直ちにスキップできる
      (True, reason) : VBA抽出対象
      (None, reason) : 安全のため従来抽出処理を継続

    判定方針:
      - .xlsx はVBAを保持しない形式なのでCOMを起動せずスキップ
      - .xlsm はZIPパッケージ内の xl/vbaProject.bin 有無でCOM前に判定
      - .xls は旧バイナリ形式のため Excel COM の HasVBProject を利用するが、
        同一内容のA/B/C/Dはキャッシュで再確認を抑止する
    """
    if excel_path is None:
        return False, 'missing_path'

    p = Path(excel_path)
    if not p.exists():
        return False, 'missing_file'

    suffix = p.suffix.lower()
    if suffix == '.xlsx':
        return False, 'xlsx_has_no_vba'

    key = _vba_presence_cache_key(p)
    if key in _VBA_PRESENCE_CACHE:
        has_vba, reason = _VBA_PRESENCE_CACHE[key]
        return has_vba, f'cached:{reason}'

    if suffix == '.xlsm':
        try:
            with zipfile.ZipFile(p, 'r') as zf:
                names = {name.lower() for name in zf.namelist()}
            has_vba = 'xl/vbaproject.bin' in names
            reason = 'xlsm_vba_project_bin_found' if has_vba else 'xlsm_without_vba_project_bin'
            _VBA_PRESENCE_CACHE[key] = (has_vba, reason)
            return has_vba, reason
        except Exception as e:
            result = (None, f'xlsm_package_check_failed={type(e).__name__}')
            _VBA_PRESENCE_CACHE[key] = result
            return result

    if suffix == '.xls':
        # 旧形式はpackageを直接確認しにくいため、Excel COMのHasVBProjectで一度だけ確認する。
        try:
            result = workbook_has_vba_project_via_com(p)
        except Exception as e:
            result = (None, f'xls_hasvbproject_check_failed={type(e).__name__}: {e}')
        _VBA_PRESENCE_CACHE[key] = result
        return result

    return False, f'non_vba_candidate_extension={suffix}'


def _vba_candidate_or_none(path: Optional[Path], side: str, skipped: list[str]) -> Optional[Path]:
    if path is None:
        return None
    has_vba, reason = workbook_has_vba_project_fast(path)
    if has_vba is False:
        skipped.append(f'{side}:{reason}')
        return None
    # 判定不能の場合は取りこぼし防止のため抽出側へ渡す。
    if has_vba is None:
        skipped.append(f'{side}:presence_unknown_continue:{reason}')
    return path


def extract_vba_full_for_excel_rel(
    *,
    rel: str,
    report_dir: Path,
    dir_a: Path,
    dir_b: Path,
    dir_c: Path,
    out_d: Path,
    a_path: Optional[Path],
    b_path: Optional[Path],
    c_path: Optional[Path],
    d_path: Optional[Path],
) -> str:
    """
    Excel対象ファイルについて、A/B/C/DのVBA全文を保存する。

    保存先:
      report_dir/excel_vba_extract/a/<rel_without_ext>/...
      report_dir/excel_vba_extract/b/<rel_without_ext>/...
      report_dir/excel_vba_extract/c/<rel_without_ext>/...
      report_dir/excel_vba_extract/d/<rel_without_ext>/...

    戻り値:
      merge_report.csv の note に追記する短いサマリ文字列。
    """
    if extract_vba_for_abcd is None or write_vba_extract_log is None:
        return f'vba_full_extract_skipped: helper import failed: {VBA_FULL_EXTRACT_IMPORT_ERROR}'

    try:
        skipped: list[str] = []
        filtered_a = _vba_candidate_or_none(a_path, 'a', skipped)
        filtered_b = _vba_candidate_or_none(b_path, 'b', skipped)
        filtered_c = _vba_candidate_or_none(c_path, 'c', skipped)
        filtered_d = _vba_candidate_or_none(d_path, 'd', skipped)

        if not any((filtered_a, filtered_b, filtered_c, filtered_d)):
            return 'vba_full_extract_skipped=' + ','.join(skipped or ['no_vba_candidate'])

        results = extract_vba_for_abcd(
            report_dir=report_dir,
            a_path=filtered_a,
            b_path=filtered_b,
            c_path=filtered_c,
            d_path=filtered_d,
            a_root=dir_a,
            b_root=dir_b,
            c_root=dir_c,
            d_root=out_d,
            rel_path=rel,
            excel_visible=False,
        )

        write_vba_extract_log(report_dir, results)

        if not results:
            return 'vba_full_extract_skipped=' + ','.join(skipped or ['no_vba_candidate'])

        summary = ','.join(
            f'{r.side}:{r.status}:{r.module_count}'
            for r in results
        )
        skip_note = f"; skipped={','.join(skipped)}" if skipped else ''
        return f'vba_full_extract={summary}{skip_note}'

    except Exception as e:
        return f'vba_full_extract_failed={type(e).__name__}: {e}'


def is_text_rel(rel_path: str) -> bool:
    """
    相対パスだけを見て「テキスト差分対象か」を判定する。

    Step1(text-only) では、この関数で coverage の expected と
    実際の処理対象を同じ条件に絞る。
    """
    p = Path(normalize_rel(rel_path))
    return p.name.lower() in TEXT_FILE_NAMES or p.suffix.lower() in TEXT_EXTS


def filter_scope_files_by_content_scope(
    files_by_scope: dict[str, set[str]],
    content_scope: str,
) -> dict[str, set[str]]:
    """
    coverage の expected を content-scope に合わせて絞る。

    - text-only: テキストファイルだけを期待対象にする
    - text-binary-excel: 全ファイルを期待対象にする
    """
    if content_scope != 'text-only':
        return files_by_scope

    return {
        scope: {rel for rel in relset if is_text_rel(rel)}
        for scope, relset in files_by_scope.items()
    }


def iter_rel_paths(*roots: Path) -> list[str]:
    s = set()
    for root in roots:
        if not root.exists():
            continue
        for p in root.rglob('*'):
            if p.is_file():
                s.add(str(p.relative_to(root)).replace('\\', '/'))
    return sorted(s)


def ensure_parent(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)


def _win_long_path(path: Path) -> str:
    # Windows の MAX_PATH(260文字)対策。
    # PyInstaller EXE環境では、長い report_dir 配下の sample_D フィルタコピーで
    # FileNotFoundError として落ちることがあるため、必要時は \\?\ プレフィックスを付ける。
    s = str(path)
    if os.name != 'nt':
        return s
    if s.startswith('\\\\?\\'):
        return s
    try:
        s = str(path.resolve(strict=False))
    except Exception:
        s = str(path.absolute())
    if s.startswith('\\\\?\\'):
        return s
    if s.startswith('\\\\'):
        return '\\\\?\\UNC\\' + s.lstrip('\\\\')
    return '\\\\?\\' + s


def safe_copy2_for_runtime(src: Path, dst: Path, *, context: str) -> bool:
    # レポート用 / runtime用コピーは、失敗してもマージ本体を落とさない。
    # ただしまず通常コピーを試し、Windowsの長いパスだけフォールバックする。
    try:
        ensure_parent(dst)
        shutil.copy2(src, dst)
        return True
    except FileNotFoundError as e:
        if os.name == 'nt':
            try:
                ensure_parent(dst)
                shutil.copy2(_win_long_path(src), _win_long_path(dst))
                print(f'[RUNTIME-COPY-LONGPATH] copied with long-path prefix: context={context} src={src} dst={dst}')
                return True
            except Exception as e2:
                print(f'[RUNTIME-COPY-WARN] skipped copy after long-path retry failed: context={context} src={src} dst={dst} error={e2!r}')
                return False
        print(f'[RUNTIME-COPY-WARN] skipped copy: context={context} src={src} dst={dst} error={e!r}')
        return False
    except OSError as e:
        if os.name == 'nt':
            try:
                ensure_parent(dst)
                shutil.copy2(_win_long_path(src), _win_long_path(dst))
                print(f'[RUNTIME-COPY-LONGPATH] copied with long-path prefix: context={context} src={src} dst={dst}')
                return True
            except Exception as e2:
                print(f'[RUNTIME-COPY-WARN] skipped copy after long-path retry failed: context={context} src={src} dst={dst} error={e2!r}')
                return False
        print(f'[RUNTIME-COPY-WARN] skipped copy: context={context} src={src} dst={dst} error={e!r}')
        return False


def assert_safe_out_dir(out_d: Path, dir_a: Path, dir_b: Path, dir_c: Path, report_dir: Path) -> None:
    dangerous = {
        out_d.resolve().anchor,
        str(Path.cwd().resolve()),
        str(Path(__file__).resolve().parent),
        str(dir_a.resolve()),
        str(dir_b.resolve()),
        str(dir_c.resolve()),
        str(report_dir.resolve()),
    }
    if str(out_d.resolve()) in dangerous:
        raise RuntimeError(
            f'危険な out_d です: {out_d}\n'
            'out_d には専用の新規フォルダ、空フォルダ、またはマーカー付き generated_D フォルダを指定してください。'
        )
    if not out_d.exists() and not out_d.parent.exists():
        raise RuntimeError(f'out_d の親フォルダが存在しません: {out_d.parent}')


def is_empty_dir(path: Path) -> bool:
    return path.exists() and path.is_dir() and next(path.iterdir(), None) is None


def _make_output_path_writable(path: Path) -> None:
    """
    生成物側のパスだけを書き込み可能にする。
    A/B/C の入力側属性は変更しない。
    """
    try:
        path.chmod(path.stat().st_mode | stat.S_IWRITE)
    except FileNotFoundError:
        return


def _rmtree_retry_writable(func, path, _exc_info) -> None:
    """生成物削除時に読み取り専用属性を解除して削除を再試行する。"""
    target = Path(path)
    _make_output_path_writable(target)
    func(path)


def safe_rmtree_generated(path: Path) -> None:
    """読み取り専用ファイルを含む生成物フォルダを安全に削除する。"""
    shutil.rmtree(path, onerror=_rmtree_retry_writable)


def make_modified_d_target_writable(path: Path, *, reason: str) -> None:
    """
    Dで実際に変更・追加・削除する対象だけを書き込み可能にする。
    keep_c / skipped のような未変更ファイルの属性は維持する。
    """
    if not path.exists():
        return
    _make_output_path_writable(path)
    if reason.startswith('remove') or reason == 'delete_in_d':
        print(f'[D-REMOVE] readonly released before removal: reason={reason} path={path}')
    elif reason == 'add_from_b':
        print(f'[D-ADD] writable for added file: path={path}')
    else:
        print(f'[D-APPLY] writable for reflected change: reason={reason} path={path}')




def safe_save_openpyxl_workbook_to_d(wb, d_path: Path, *, rel_path: str = '') -> str:
    """
    openpyxl の .xlsx/.xlsm 保存を、D側ファイルロック/readonly に強めにする。

    通常保存が PermissionError になる場合、同じフォルダに一時ファイルとして保存し、
    既存Dを writable 化してから os.replace で置き換える。
    A/B/C 側は一切変更しない。

    戻り値は保存方式のメモ。
    """
    d_path = Path(d_path)
    _make_output_path_writable(d_path)

    last_error = None
    for attempt in range(1, 4):
        try:
            wb.save(d_path)
            return 'openpyxl_save_direct'
        except PermissionError as e:
            last_error = e
            print(f'[EXCEL-SAVE-RETRY] direct save PermissionError attempt={attempt} rel={rel_path} path={d_path}: {e}')
            _make_output_path_writable(d_path)
            time.sleep(0.5 * attempt)
        except Exception:
            raise

    # 直接保存がだめな場合、一時ファイルへ保存して置換する。
    # openpyxl は拡張子で形式を見るため、tmpにも元拡張子を付ける。
    tmp_path = d_path.with_name(f'{d_path.stem}.__tmp_openpyxl_save_{os.getpid()}__{d_path.suffix}')
    try:
        if tmp_path.exists():
            _make_output_path_writable(tmp_path)
            tmp_path.unlink()
    except Exception:
        pass

    try:
        wb.save(tmp_path)
        _make_output_path_writable(d_path)
        for attempt in range(1, 4):
            try:
                os.replace(str(tmp_path), str(d_path))
                _make_output_path_writable(d_path)
                print(f'[EXCEL-SAVE-REPLACE] temp saved and replaced rel={rel_path} path={d_path}')
                return 'openpyxl_save_temp_replace'
            except PermissionError as e:
                last_error = e
                print(f'[EXCEL-SAVE-RETRY] temp replace PermissionError attempt={attempt} rel={rel_path} path={d_path}: {e}')
                _make_output_path_writable(d_path)
                time.sleep(0.5 * attempt)
        raise last_error if last_error is not None else PermissionError(f'cannot replace {d_path}')
    finally:
        try:
            if tmp_path.exists():
                _make_output_path_writable(tmp_path)
                tmp_path.unlink()
        except Exception:
            pass

def _physical_debug_prefix_for_c(src_c: Path, debug_copy_prefix: str) -> str:
    """
    デバッグ対象prefixを、C側の実フォルダ名へ解決する。
    logical sysbld 指定時は、C側の sysbld/sys600/sys500 に合わせる。
    """
    prefix = normalize_rel_path(debug_copy_prefix)
    if prefix == SYSBLD_LOGICAL_ROOT or prefix.startswith(SYSBLD_LOGICAL_ROOT + '/'):
        physical_root = detect_sysbld_physical_root(src_c)
        tail = prefix[len(SYSBLD_LOGICAL_ROOT):]
        return physical_root + tail
    return prefix


def copy_c_base_to_generated_d_v24_legacy(src_c: Path, out_d: Path, *, debug_copy_prefix: Optional[str] = None) -> None:
    """
    Cを生成Dの土台としてコピーする。

    通常実行:
        C全体をDへコピーする。

    デバッグの対象スコープ/フォルダprefix指定時:
        指定したC配下だけをDへコピーする。
        例: sysbld指定なら Dへsysbld相当フォルダだけをコピー。
    """
    if not debug_copy_prefix:
        shutil.copytree(src_c, out_d)
        for copied_path in out_d.rglob('*'):
            if copied_path.is_file():
                _make_output_path_writable(copied_path)
        print('[D-COPY] full C base copied to generated_D')
        return

    physical_prefix = _physical_debug_prefix_for_c(src_c, debug_copy_prefix)
    src_part = src_c / physical_prefix
    dst_part = out_d / physical_prefix

    if not src_part.exists():
        raise RuntimeError(f'デバッグコピー対象がCに存在しません: {src_part}')

    out_d.mkdir(parents=True, exist_ok=True)
    if src_part.is_dir():
        shutil.copytree(src_part, dst_part)
        for copied_path in dst_part.rglob('*'):
            if copied_path.is_file():
                _make_output_path_writable(copied_path)
    else:
        ensure_parent(dst_part)
        shutil.copy2(src_part, dst_part)
        _make_output_path_writable(dst_part)

    print(
        f'[D-COPY] debug prefix only: requested={normalize_rel_path(debug_copy_prefix)} '
        f'physical={physical_prefix} src={src_part} dst={dst_part}'
    )


def safe_remove_generated_dir(path: Path, *, label: str, allow_empty_without_marker: bool = True) -> None:
    """
    生成物フォルダを安全に削除する。
    - MARKER がある場合は削除可
    - 空フォルダは allow_empty_without_marker=True なら削除可
    - V24: 削除する生成物内に読み取り専用ファイルがあっても削除可能にする。
    """
    if not path.exists():
        return

    if not path.is_dir():
        raise RuntimeError(f'{label} がフォルダではありません: {path}')

    marker = path / MARKER
    if marker.exists():
        safe_rmtree_generated(path)
        return

    if allow_empty_without_marker and is_empty_dir(path):
        safe_rmtree_generated(path)
        return

    raise RuntimeError(
        f'既存 {label} を削除できません: {path}\n'
        f'{MARKER} が無い既存非空フォルダは誤削除防止のため上書きしません。\n'
        '別の新しいフォルダを指定するか、空フォルダ / 専用 generated フォルダを指定してください。'
    )


def safe_prepare_out_dir_v24_legacy(
    src_c: Path,
    out_d: Path,
    dir_a: Path,
    dir_b: Path,
    dir_c: Path,
    report_dir: Path,
    *,
    debug_copy_prefix: Optional[str] = None,
) -> None:
    assert_safe_out_dir(out_d, dir_a, dir_b, dir_c, report_dir)
    safe_remove_generated_dir(out_d, label='out_d', allow_empty_without_marker=True)

    # Cの属性は生成Dへ保持する。実際に差分反映するDファイルだけ後段で解除する。
    copy_c_base_to_generated_d_v24_legacy(src_c, out_d, debug_copy_prefix=debug_copy_prefix)
    (out_d / MARKER).write_text('generated_D safe output directory', encoding='utf-8')


def safe_prepare_report_dir(report_dir: Path, dir_a: Path, dir_b: Path, dir_c: Path, out_d: Path) -> None:
    """
    report_dir も実行前に掃除してから作り直す。
    """
    assert_safe_out_dir(report_dir, dir_a, dir_b, dir_c, out_d)
    safe_remove_generated_dir(report_dir, label='report_dir', allow_empty_without_marker=True)
    report_dir.mkdir(parents=True, exist_ok=True)
    (report_dir / MARKER).write_text('generated_report safe output directory', encoding='utf-8')


def parse_csv_list(raw: str) -> list[str]:
    if not raw:
        return []
    out = []
    for item in raw.replace('\n', ',').split(','):
        token = item.strip()
        if token:
            out.append(token)
    return out


def normalize_exclude_exts(raw: str) -> set[str]:
    exts = set()
    for item in parse_csv_list(raw):
        token = item.lower()
        if not token.startswith('.'):
            token = '.' + token
        exts.add(token)
    return exts


def normalize_exclude_dirs(raw: str) -> set[str]:
    return {item.strip().lower() for item in parse_csv_list(raw) if item.strip()}


def is_excluded_rel(rel_path: str, exclude_exts: set[str], exclude_dirs: set[str]) -> Tuple[bool, str]:
    rel_norm = rel_path.replace('\\', '/')
    path_obj = Path(rel_norm)
    suffix = path_obj.suffix.lower()
    if suffix and suffix in exclude_exts:
        return True, f'拡張子除外: {suffix}'
    parts = [p.lower() for p in path_obj.parts[:-1]]
    for part in parts:
        if part in exclude_dirs:
            return True, f'フォルダ除外: {part}'
    return False, ''


def normalize_rel(path: str) -> str:
    return path.replace('\\', '/').strip('/')


def normalize_key(path: str) -> str:
    return normalize_rel(path).casefold()


def path_is_under(rel_path: str, dir_path: str) -> bool:
    rel_key = normalize_key(rel_path)
    dir_key = normalize_key(dir_path).rstrip('/') + '/'
    return rel_key.startswith(dir_key)


def is_documents_source_generate(rel_path: str) -> bool:
    return normalize_key(rel_path).startswith(normalize_key('documents/source_generate/'))


def is_confirmed_documents_target(rel_path: str) -> bool:
    rel_key = normalize_key(rel_path)
    return rel_key in {normalize_key(x) for x in CONFIRMED_DOCUMENTS_TARGETS}


def excel_candidate_rels_for_c(rel_path: str) -> list[str]:
    p = Path(rel_path)
    if p.suffix.lower() != '.c':
        return []
    stem = p.with_suffix('')
    return [normalize_rel(str(stem.with_suffix(ext))) for ext in sorted(EXCEL_EXTS)]


def is_excel_generated_c_by_physical_companion(
    rel_path: str,
    *,
    dir_a: Path,
    dir_b: Path,
    dir_c: Path,
    sysbld_root_a: str,
    sysbld_root_b: str,
    sysbld_root_c: str,
) -> bool:
    """
    テキスト版互換モード用:
    同名Excelが存在する sysbld/src 配下の .c は、Excel由来生成物として対象外にする。

    注意:
      text-onlyでは xls/xlsx/xlsm を除外してindex作成することがあるため、
      all_rel_keys だけでは同名Excelの存在を判定できない。
      そのため、A/B/Cの実ファイルを直接見て判定する。
    """
    rel = normalize_rel(rel_path)
    if not rel.startswith('sysbld/src/'):
        return False
    if Path(rel).suffix.lower() != '.c':
        return False

    for candidate in excel_candidate_rels_for_c(rel):
        checks = (
            (dir_a, sysbld_root_a),
            (dir_b, sysbld_root_b),
            (dir_c, sysbld_root_c),
        )
        for root_dir, sys_root in checks:
            physical_candidate = logical_to_physical_rel_for_root(candidate, sys_root)
            if (root_dir / physical_candidate).is_file():
                return True
    return False


def is_text_compat_excluded_rel(
    rel_path: str,
    *,
    args,
    dir_a: Path,
    dir_b: Path,
    dir_c: Path,
    sysbld_root_a: str,
    sysbld_root_b: str,
    sysbld_root_c: str,
) -> bool:
    """テキストのみ（テキスト版互換）で追加除外するrelかどうか。"""
    if getattr(args, 'content_scope', '') != 'text-only':
        return False
    return is_excel_generated_c_by_physical_companion(
        rel_path,
        dir_a=dir_a,
        dir_b=dir_b,
        dir_c=dir_c,
        sysbld_root_a=sysbld_root_a,
        sysbld_root_b=sysbld_root_b,
        sysbld_root_c=sysbld_root_c,
    )


def is_sysbld_excluded_subtree(rel_path: str) -> bool:
    rel_key = normalize_key(rel_path)
    return any(rel_key.startswith(normalize_key(x)) for x in SYSBLD_EXCLUDED_SUBTREES)


def is_excel_generated_c(rel_path: str, all_rel_keys: set[str]) -> bool:
    rel = normalize_rel(rel_path)
    if not rel.startswith('sysbld/src/'):
        return False
    for cand in excel_candidate_rels_for_c(rel):
        if normalize_key(cand) in all_rel_keys:
            return True
    return False


def is_hmi_declared_path(rel_path: str) -> bool:
    """HMI論理スコープとして宣言されたルート直下項目に含まれるか。

    Backport Fix26:
      debug-target-prefix=hmi800 のように HMI対象フォルダそのものを
      指定した場合も、HMIスコープとして扱う。
      従来は path_is_under('hmi800', 'hmi800/') が False になるため、
      hmi800 直指定時にHMIスコープが探索されず count=0 になっていた。
    """
    rel_norm = normalize_rel(rel_path)
    rel_key = normalize_key(rel_norm)
    if rel_key in {normalize_key(x) for x in HMI_INCLUDE_FILES | HMI_EXCLUDE_FILES}:
        return True

    for d in HMI_INCLUDE_DIRS:
        d_norm = normalize_rel(d)
        # 対象フォルダそのもの、またはその配下をHMI宣言パスとして扱う。
        if rel_key == normalize_key(d_norm) or path_is_under(rel_norm, d_norm):
            return True
    return False


def is_hmi_target(rel_path: str) -> tuple[bool, str]:
    """
    V26: K06xxxx直下のHMI論理スコープ判定。
    物理的な `HMI/` 親フォルダは前提としない。
    """
    rel_norm = normalize_rel(rel_path)
    rel_key = normalize_key(rel_norm)

    if not is_hmi_declared_path(rel_norm):
        return False, 'hmi_not_declared_scope'

    if rel_key in {normalize_key(x) for x in HMI_EXCLUDE_FILES}:
        return False, 'hmi_explicit_exclude_binary_or_zip_file'

    if Path(rel_norm).suffix.lower() in HMI_EXCLUDE_EXTS:
        return False, 'hmi_explicit_exclude_binary_or_zip_ext'

    for d in HMI_EXCLUDE_DIRS:
        if path_is_under(rel_norm, d):
            return False, 'hmi_explicit_exclude_dir'

    if rel_key in {normalize_key(x) for x in HMI_INCLUDE_FILES}:
        return True, 'hmi_root_explicit_include_file'

    for d in HMI_INCLUDE_DIRS:
        if path_is_under(rel_norm, d):
            return True, 'hmi_root_explicit_include_dir'

    return False, 'hmi_not_whitelisted'


def is_qiq_target(rel_path: str) -> tuple[bool, str]:
    rel_norm = normalize_rel(rel_path)
    rel_key = normalize_key(rel_norm)

    if Path(rel_norm).suffix.lower() in QIQ_EXCLUDE_EXTS:
        return False, 'qiq_explicit_exclude_ext'

    if rel_key in {normalize_key(x) for x in QIQ_INCLUDE_FILES}:
        return True, 'qiq_explicit_include_file'

    for d in QIQ_INCLUDE_DIRS:
        if path_is_under(rel_norm, d):
            return True, 'qiq_explicit_include_dir'

    return False, 'qiq_not_whitelisted'


def evaluate_scope(rel_path: str, all_rel_keys: set[str], scope_profile: str) -> tuple[str, str, str]:
    rel = normalize_rel(rel_path)
    if scope_profile == 'all':
        return 'all', 'in_scope', 'all_scope_profile'
    if rel.startswith('sysbld/src/'):
        if is_sysbld_excluded_subtree(rel):
            return 'sysbld', 'excluded_scope', 'sysbld_subtree_out_of_scope'
        if is_excel_generated_c(rel, all_rel_keys):
            return 'sysbld', 'excluded_scope', 'excel_generated_c'
        return 'sysbld', 'in_scope', 'under_sysbld_src'
    if is_documents_source_generate(rel):
        return 'documents', 'excluded_scope', 'documents_source_generate_out_of_scope'
    if is_confirmed_documents_target(rel):
        return 'documents', 'in_scope', 'listed_documents_target_under_documents_root'
    if is_hmi_declared_path(rel):
        ok, reason = is_hmi_target(rel)
        return ('HMI', 'in_scope', reason) if ok else ('HMI', 'out_of_scope', reason)
    if rel.startswith('QIQ/'):
        ok, reason = is_qiq_target(rel)
        return ('QIQ', 'in_scope', reason) if ok else ('QIQ', 'out_of_scope', reason)
    return 'other', 'out_of_scope', 'not_confirmed_scope'


def build_scope_pending_rows(scope_profile: str) -> list[dict[str, str]]:
    if scope_profile == 'all':
        return []
    return [{'scope': scope, 'scope_status': 'pending_scope', 'reason': 'scope_pending', 'detail': memo} for scope, memo in PENDING_SCOPE_MEMOS.items()]


def write_scope_reports(debug_dir: Path, dir_a: Path, dir_b: Path, dir_c: Path, rels: list[str], in_scope_rows: int, excluded_rows: list[dict[str, str]], pending_rows: list[dict[str, str]], scope_profile: str) -> None:
    debug_dir.mkdir(parents=True, exist_ok=True)
    with (debug_dir / 'scope_excluded_report.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=['scope', 'rel_path', 'exclude_reason', 'detail'])
        writer.writeheader(); writer.writerows(excluded_rows)
    with (debug_dir / 'scope_pending_report.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=['scope', 'scope_status', 'reason', 'detail'])
        writer.writeheader(); writer.writerows(pending_rows)
    lines = [
    f'app_name={APP_VERSION}', 'scope_report_version=v1', f'scope_profile={scope_profile}',
    f'dir_a={dir_a}', f'dir_b={dir_b}', f'dir_c={dir_c}',
    f'total_rel_paths={len(rels)}', f'in_scope_rows={in_scope_rows}', f'excluded_rows={len(excluded_rows)}',
    f'pending_scopes={",".join(PENDING_SCOPE_MEMOS.keys()) if scope_profile != "all" else ""}', '',
    '[confirmed_scope]', 'sysbld = sysbld/src/** except excluded subtrees and excel-generated .c',
    'documents = fixed target excel list under documents/', 'HMI = explicit whitelist (dirs/files)',
    'QIQ = explicit whitelist (dirs/files) with excluded extensions (*.d, *.o, *.so)',
]
    (debug_dir / 'scope_summary.txt').write_text('\n'.join(lines), encoding='utf-8')


def remove_rel_from_out(out_d: Path, rel_path: str) -> None:
    p = out_d / rel_path
    if p.exists() and p.is_file():
        try: p.unlink()
        except Exception: pass


def decide_text(a: Optional[Path], b: Optional[Path], c: Optional[Path], *, merge_mode: str = 'smart') -> Decision:
    a_exists = a is not None and a.exists()
    b_exists = b is not None and b.exists()
    c_exists = c is not None and c.exists()
    rel = str((a or b or c).as_posix())

    if a_exists and b_exists and c_exists:
        if same_file(a, b):
            return Decision(rel, 'keep_c', 'A と B が同一。A->B 差分なしなので C を維持')
        if same_file(a, c):
            if merge_mode == 'c_changed_only':
                return Decision(rel, 'keep_c', 'CはAと同一。C側に変更が無いため、A→B差分はDへ反映しない', 'merge_mode=c_changed_only')
            return Decision(rel, 'apply_b_change_to_c', 'C は A と同一。A->B 差分を安全に適用可能')
        if same_file(b, c):
            return Decision(rel, 'keep_c', 'B と C が同一。結果として C を維持')
        return Decision(rel, 'conflict', 'A/B/C がすべて異なるため自動判定しない', 'manual_text_merge_required')

    if a_exists and b_exists and not c_exists:
        if same_file(a, b):
            return Decision(rel, 'keep_deleted_in_c', 'A と B が同一で C に無い。C 側の削除を維持')
        return Decision(rel, 'conflict', 'A->B で変更あり、かつ C では削除されている', 'changed_in_b_but_deleted_in_c')

    if a_exists and not b_exists and c_exists:
        if merge_mode == 'c_changed_only':
            if same_file(a, c):
                return Decision(rel, 'keep_c', 'A→Bでは削除されているが、CはAと同一でC変更なし。C変更箇所限定モードのためB側削除はDへ反映しない', 'merge_mode=c_changed_only')
            return Decision(rel, 'conflict', 'A→Bでは削除、かつCはAから変更あり。C変更箇所限定モードでは確認対象', 'merge_mode=c_changed_only; deleted_in_b_but_changed_in_c')
        return Decision(rel, 'delete_in_d', 'A->B で削除されたとみなし、C ベースの D から削除')

    if not a_exists and b_exists and c_exists:
        if same_file(b, c):
            return Decision(rel, 'keep_c', 'A には無いが B/C で同一。C を維持')
        return Decision(rel, 'conflict', 'A には無く B/C 両方にあるが内容が異なる', 'added_independently_in_b_and_c')

    if not a_exists and b_exists and not c_exists:
        if merge_mode == 'c_changed_only':
            return Decision(rel, 'keep_deleted_in_c', 'A/Cに無くBのみ存在。C側変更ではないため、C変更箇所限定モードではDへ追加しない', 'merge_mode=c_changed_only')
        return Decision(rel, 'add_from_b', 'A/C に無く B にのみ存在。A->B の追加として D に追加')

    if not a_exists and not b_exists and c_exists:
        return Decision(rel, 'keep_c', 'A/B に無く C にのみ存在。C ベースの追加を維持')

    if a_exists and not b_exists and not c_exists:
        return Decision(rel, 'keep_deleted_in_c', 'A にのみ存在。B/C とも削除されているため D に残さない')

    return Decision(rel, 'conflict', '未定義パターン', 'unexpected_pattern')


def decide_binary(a: Optional[Path], b: Optional[Path], c: Optional[Path]) -> Decision:
    rel = str((a or b or c).as_posix())
    d = decide_text(a, b, c)
    if d.action == 'conflict':
        d.note = 'manual_binary_merge_required'
        d.reason = d.reason.replace('自動判定しない', 'バイナリのため自動マージしない')
    return d


def _resolve_override(mode: str) -> Optional[bool]:
    mode = (mode or 'inherit').strip().lower()
    if mode == 'inherit':
        return None
    if mode == 'on':
        return True
    if mode == 'off':
        return False
    return None


def read_text_with_fallback(path: Path) -> Tuple[str, str]:
    encodings = []
    pref = locale.getpreferredencoding(False)
    if pref:
        encodings.append(pref)
    encodings.extend(['utf-8-sig', 'utf-8', 'cp932', 'shift_jis', 'latin-1'])
    seen = set()
    ordered = []
    for enc in encodings:
        if enc not in seen:
            ordered.append(enc)
            seen.add(enc)
    raw = path.read_bytes()
    last_error = None
    for enc in ordered:
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError as e:
            last_error = e
    raise UnicodeDecodeError(
        last_error.encoding if last_error else 'utf-8',
        last_error.object if last_error else raw,
        last_error.start if last_error else 0,
        last_error.end if last_error else 1,
        last_error.reason if last_error else 'failed to decode text with fallback encodings',
    )



# ============================================================
# Text encoding helpers for generated D
# ============================================================

def _encoding_candidates_for_text(path: Path) -> list[str]:
    """
    生成Dの文字化け防止用 encoding 候補。
    WindowsのANSI系資産では cp932/mbcs が必要になるため、
    UTF-8固定や errors=replace は避ける。
    """
    candidates: list[str] = []

    # Windows ANSI code page。日本語Windowsでは概ね cp932。
    if os.name == 'nt':
        candidates.append('mbcs')

    suffix = path.suffix.lower()

    # レガシー資産系はcp932/shift_jisを先に見る
    legacy_exts = {'.s', '.asm', '.mot', '.c', '.h', '.cpp', '.hpp', '.ui', '.qrc', '.rc', '.txt', '.ini', '.def', '.glade'}
    if suffix in legacy_exts or path.name.lower() in TEXT_FILE_NAMES:
        candidates.extend(['cp932', 'shift_jis', 'utf-8-sig', 'utf-8', 'euc_jp', 'iso2022_jp'])
    else:
        candidates.extend(['utf-8-sig', 'utf-8', 'cp932', 'shift_jis', 'euc_jp', 'iso2022_jp'])

    out: list[str] = []
    for enc in candidates:
        if enc == 'mbcs' and os.name != 'nt':
            continue
        if enc not in out:
            out.append(enc)
    return out


def _mojibake_score_for_merge(text: str) -> int:
    """
    文字化けっぽさを簡易スコア化する。
    低いほど正常の可能性が高い。
    """
    score = 0
    score += text.count('\ufffd') * 100
    for token in ('���', '�', '縺', '繧', '譁', '蜿', '螟', '邱', '髱'):
        score += text.count(token) * 10
    score += sum(1 for ch in text if ord(ch) < 32 and ch not in '\r\n\t') * 5
    return score


def read_text_preserve_encoding(path: Path) -> tuple[str, str, int]:
    """
    テキストファイルを複数encoding候補で読み、最も文字化けが少ない候補を返す。

    return:
        text, encoding, mojibake_score
    """
    raw = path.read_bytes()

    # BOM優先
    if raw.startswith(b'\xef\xbb\xbf'):
        text0 = raw.decode('utf-8-sig')
        return text0, 'utf-8-sig', _mojibake_score_for_merge(text0)

    best: tuple[int, str, str] | None = None
    for enc in _encoding_candidates_for_text(path):
        try:
            decoded = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        score = _mojibake_score_for_merge(decoded)
        if best is None or score < best[0]:
            best = (score, enc, decoded)

    if best is not None:
        score, enc, decoded = best
        return decoded, enc, score

    # 最後の保険。ここに来た場合は警告を出す。
    fallback = 'cp932' if os.name == 'nt' else 'utf-8'
    decoded = raw.decode(fallback, errors='replace')
    return decoded, fallback + '-replace', _mojibake_score_for_merge(decoded)


def read_text_lines_preserve_encoding(path: Path) -> tuple[list[str], str, int]:
    text0, enc, score = read_text_preserve_encoding(path)
    return text0.splitlines(keepends=True), enc, score


def choose_d_output_encoding_for_text(a_path: Optional[Path], b_path: Optional[Path], c_path: Optional[Path]) -> tuple[str, str]:
    """
    D保存時のencodingを決める。

    原則:
      DはCベースなので、Cが存在する場合はCのencodingを使う。
      Cが無い場合のみB、Bが無い場合のみAを使う。
    """
    for label, p in (('C', c_path), ('B', b_path), ('A', a_path)):
        if p is not None and p.exists() and p.is_file():
            try:
                _text0, enc, score = read_text_preserve_encoding(p)
                if score >= 50:
                    print(f'[ENCODING-WARN] {label} encoding candidate may be mojibake: path={p} enc={enc} score={score}')
                return enc.replace('-replace', ''), label
            except Exception as e:
                print(f'[ENCODING-WARN] failed to detect encoding from {label}: {p} error={e}')
    return 'utf-8', 'default'


def write_text_preserve_encoding_for_d(
    out_path: Path,
    text0: str,
    *,
    a_path: Optional[Path],
    b_path: Optional[Path],
    c_path: Optional[Path],
) -> tuple[str, str]:
    """
    生成Dを書き込む。
    UTF-8固定にせず、C/B/Aの順で元encodingを引き継ぐ。
    """
    enc, source_label = choose_d_output_encoding_for_text(a_path, b_path, c_path)
    ensure_parent(out_path)

    try:
        with out_path.open('w', encoding=enc, newline='') as f:
            f.write(text0)
    except UnicodeEncodeError as e:
        # 混在encodingなどで元encodingに書けない場合はログを出し、
        # 旧処理のように無言で壊すのではなく、明示的にreplaceで継続する。
        print(f'[ENCODING-WARN] encode failed. retry with errors=replace: out={out_path} enc={enc} source={source_label} error={e}')
        with out_path.open('w', encoding=enc, errors='replace', newline='') as f:
            f.write(text0)

    print(f'[ENCODING] save D text: {out_path} encoding={enc} source={source_label}')
    return enc, source_label



def load_configparser_with_fallback(base_ini: Path) -> Tuple[configparser.RawConfigParser, str]:
    parser = configparser.RawConfigParser()
    parser.optionxform = str
    text, enc = read_text_with_fallback(base_ini)
    parser.read_string(text, source=str(base_ini))
    return parser, enc


def build_effective_winmerge_ini(
    *,
    base_ini: Optional[Path],
    ignore_space_mode: str,
    ignore_case_mode: str,
    ignore_blank_lines_mode: str,
    ignore_eol_mode: str,
    temp_dir: Optional[Path] = None,
) -> Optional[Path]:
    """
    WinMerge実行用の有効INIを作成する。

    WinMerge の mysettings.ini は、Python の configparser では読めない形式を含むことがある。
    例:
        - 同一セクション内の重複キー
        - key=value 形式ではない特殊行
        - WinMerge独自の設定形式

    そのため、この関数では configparser を使わず、INIをテキストとして読み込み、
    [WinMerge] セクション内の対象キーだけを文字列ベースで差し替える。
    """
    overrides = {
        'Settings/IgnoreSpace': _resolve_override(ignore_space_mode),
        'Settings/IgnoreCase': _resolve_override(ignore_case_mode),
        'Settings/IgnoreBlankLines': _resolve_override(ignore_blank_lines_mode),
        'Settings/IgnoreEol': _resolve_override(ignore_eol_mode),
    }

    # すべて継承の場合は、INIを加工しない。
    # 既存動作に合わせて、base_ini が存在すればそのまま返す。
    if all(v is None for v in overrides.values()):
        return base_ini if base_ini and base_ini.exists() else None

    output_encoding = 'cp932' if os.name == 'nt' else 'utf-8'
    text = ''

    # base_ini は configparser で解析せず、テキストとして読む。
    # これにより DuplicateOptionError / ParsingError を回避する。
    if base_ini and base_ini.exists():
        read_ok = False
        for enc in ('cp932', 'utf-8-sig', 'utf-8'):
            try:
                text = base_ini.read_text(encoding=enc)
                output_encoding = enc
                read_ok = True
                break
            except UnicodeDecodeError:
                continue
            except Exception:
                continue

        if not read_ok:
            fallback_enc = 'cp932' if os.name == 'nt' else 'utf-8'
            text = base_ini.read_text(encoding=fallback_enc, errors='replace')
            output_encoding = fallback_enc

    lines = text.splitlines()

    target_section_name = 'WinMerge'
    out_lines: list[str] = []
    in_target_section = False
    target_section_found = False
    
    # キーの比較は大文字小文字を無視する。最終的に出力する名前は「正しい表記」に統一する
    override_key_map = {key.lower(): key for key in overrides.keys()}
    written_keys: set[str] = set()

    def value_to_text(value: bool) -> str:
        return '1' if value else '0'

    def append_missing_override_keys() -> None:
        """
        [WinMerge] セクションを抜ける直前、またはファイル末尾で、
        まだ出力していない override キーを追記する。
        """
        for key, value in overrides.items():
            if value is None:
                continue
            if key in written_keys:
                continue
            out_lines.append(f'{key}={value_to_text(value)}')
            written_keys.add(key)

    for line in lines:
        stripped = line.strip()

        # セクション行
        if stripped.startswith('[') and stripped.endswith(']'):
            # [WinMerge] セクションを抜ける直前に、未出力キーを追記
            if in_target_section:
                append_missing_override_keys()

            section_name = stripped[1:-1].strip()
            in_target_section = section_name.lower() == target_section_name.lower()
            if in_target_section:
                target_section_found = True

            out_lines.append(line)
            continue

        # [WinMerge] セクション内の key=value 行だけ差し替え対象にする
        if in_target_section and '=' in line:
            key_part = line.split('=', 1)[0].strip()
            key_lower = key_part.lower()

            if key_lower in override_key_map:
                canonical_key = override_key_map[key_lower]
                value = overrides[canonical_key]

                if value is None:
                    # 継承の場合は元行を残す
                    out_lines.append(line)
                else:
                    # 重複キーがある場合でも、最初の1回だけ出力する
                    # 2回目以降の同一キーはスキップし、一時INI側では整理する
                    if canonical_key not in written_keys:
                        out_lines.append(f'{canonical_key}={value_to_text(value)}')
                        written_keys.add(canonical_key)
                continue

        # それ以外の行は、configparser では読めない特殊行も含めてそのまま残す
        out_lines.append(line)

    # ファイル末尾が [WinMerge] セクションだった場合
    if in_target_section:
        append_missing_override_keys()

    # [WinMerge] セクションが無かった場合は末尾に追加
    if not target_section_found:
        out_lines.append('')
        out_lines.append(f'[{target_section_name}]')
        for key, value in overrides.items():
            if value is None:
                continue
            out_lines.append(f'{key}={value_to_text(value)}')

    if temp_dir is None:
        temp_dir = Path(tempfile.mkdtemp(prefix='merge_tool_wm_'))
    else:
        temp_dir.mkdir(parents=True, exist_ok=True)

    out_ini = temp_dir / f'winmerge_effective_{int(time.time())}.ini'
    out_ini.write_text(
        '\n'.join(out_lines) + '\n',
        encoding=output_encoding,
        errors='replace',
    )
    return out_ini

def launch_winmerge(winmerge_exe: str, left: str, right: str, ini: Optional[str] = None) -> None:
    cmd = [winmerge_exe]
    if ini:
        cmd += ['/inifile', ini]
    cmd += [left, right]
    subprocess.Popen(cmd)


def build_text_diff_html_via_winmerge(
    left: Path,
    right: Path,
    output_html: Path,
    *,
    winmerge_exe: str,
    ini: Optional[Path] = None,
) -> DiffSummary:
    if not winmerge_exe:
        raise RuntimeError('WinMerge 実行ファイルが指定されていません。')
    ensure_parent(output_html)
    cmd = [winmerge_exe]
    if ini and Path(ini).exists():
        cmd += ['/inifile', str(ini)]
    cmd += ['/noninteractive', '/minimize', '/u', '/t', 'Text', str(left), str(right), '/or', str(output_html)]
    subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,check=True)
    if not output_html.exists():
        raise RuntimeError(f'WinMerge レポートが生成されませんでした: {output_html}')
    return DiffSummary('text_winmerge_report', left, right, [output_html], [f'winmerge_report={output_html.name}'])


def derive_vba_index_path(out_html: Path) -> Path:
    return out_html.with_name(out_html.stem + '_vba.html')


def sanitize_component_stem(name: str) -> str:
    safe = []
    for ch in name:
        safe.append(ch if (ch.isalnum() or ch in ('-', '_', '.')) else '_')
    return ''.join(safe).strip('._') or 'component'

def workbook_has_vba_project_via_com(excel_path: Path) -> tuple[Optional[bool], str]:
    """
    Returns:
        (True,  'has_vba_project')      -> VBAあり
        (False, 'no_vba_project')       -> VBAなし
        (None,  'reason...')            -> 判定不能（Excel未インストール、pywin32無し等）
    """
    if excel_path.suffix.lower() not in {'.xls', '.xlsm'}:
        return False, 'not_macro_candidate_format'

    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except Exception as e:
        return None, f'hasvbproject_check_skipped_pywin32_unavailable={e}'

    pythoncom.CoInitialize()
    app = None
    wb = None
    try:
        app = win32com.client.DispatchEx('Excel.Application')
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False

        wb = app.Workbooks.Open(str(excel_path), ReadOnly=True, UpdateLinks=0, AddToMru=False)

        try:
            has_vba = bool(wb.HasVBProject)
            return has_vba, 'has_vba_project' if has_vba else 'no_vba_project'
        except Exception as e:
            return None, f'hasvbproject_check_failed={e}'

    finally:
        try:
            if wb is not None:
                wb.Close(False)
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()

def export_vba_sources_via_com(excel_path: Path, out_dir: Path) -> tuple[bool, str, list[str]]:
    # COM起動前にVBA有無を確認する。.xlsx / VBA無し.xlsm / VBA無し.xls は早期終了。
    has_vba, reason = workbook_has_vba_project_fast(excel_path)
    if has_vba is False:
        return False, f'vba_diff_skipped_no_vba_project:{reason}', []
    if has_vba is None:
        return False, reason, []

    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except Exception as e:
        return False, f'vba_diff_skipped_pywin32_unavailable={e}', []

    pythoncom.CoInitialize()
    app = None
    wb = None
    exported = []

    try:
        app = win32com.client.DispatchEx('Excel.Application')
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False

        wb = app.Workbooks.Open(str(excel_path), ReadOnly=True, UpdateLinks=0, AddToMru=False)

        try:
            vbproj = wb.VBProject
        except Exception:
            return False, 'vba_diff_skipped_trust_center_disabled', []

        out_dir.mkdir(parents=True, exist_ok=True)

        for comp in vbproj.VBComponents:
            comp_name = str(getattr(comp, 'Name', 'UnknownComponent'))
            comp_type = int(getattr(comp, 'Type', 0))

            ext = '.cls'
            if comp_type == 1:
                ext = '.bas'
            elif comp_type == 3:
                ext = '.frm'

            code_module = getattr(comp, 'CodeModule', None)
            code_text = ''
            if code_module is not None:
                try:
                    code_text = code_module.Lines(1, code_module.CountOfLines)
                except Exception:
                    code_text = ''

            fname = f'{sanitize_component_stem(comp_name)}{ext}'
            (out_dir / fname).write_text(code_text or '', encoding='utf-8')
            exported.append(fname)

        return True, 'vba_exported', sorted(exported)

    finally:
        try:
            if wb is not None:
                wb.Close(False)
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def build_excel_vba_diff_html(left: Path, right: Path, out_html: Path, *, mode: str, winmerge_exe: str = '', winmerge_ini: Optional[Path] = None) -> tuple[Optional[Path], list[str]]:
    notes = []
    if mode == 'off':
        notes.append('VBA コード差分は off 指定のためスキップしました。')
        return None, notes
    excel_macro_candidates = {'.xlsm', '.xls'}
    if left.suffix.lower() not in excel_macro_candidates and right.suffix.lower() not in excel_macro_candidates:
        return None, notes

    index_html = derive_vba_index_path(out_html)
    temp_root = out_html.parent / f'{out_html.stem}_vba_src'
    left_dir = temp_root / 'left'; right_dir = temp_root / 'right'
    ok_left, note_left, exported_left = export_vba_sources_via_com(left, left_dir)
    ok_right, note_right, exported_right = export_vba_sources_via_com(right, right_dir)
    notes.extend([note_left, note_right])
    rows = []
    component_reports = index_html.parent / f'{index_html.stem}_files'
    component_reports.mkdir(parents=True, exist_ok=True)
    for name in sorted(set(exported_left) | set(exported_right)):
        lp = left_dir / name; rp = right_dir / name
        if lp.exists() and rp.exists():
            if same_file(lp, rp):
                rows.append({'status': 'same', 'component': name, 'report': ''})
            else:
                comp_html = component_reports / f'{sanitize_component_stem(name)}.html'
                if winmerge_exe:
                    build_text_diff_html_via_winmerge(lp, rp, comp_html, winmerge_exe=winmerge_exe, ini=winmerge_ini)
                else:
                    build_text_diff_html(lp, rp, comp_html)
                rows.append({'status': 'changed', 'component': name, 'report': comp_html.name})
        elif lp.exists():
            rows.append({'status': 'left_only', 'component': name, 'report': ''})
        elif rp.exists():
            rows.append({'status': 'right_only', 'component': name, 'report': ''})
    note_html = '<br>'.join(html.escape(x) for x in notes if x) if notes else '-'
    body = [
        '<div class="card"><div class="summary-grid">',
        '<div class="label">比較形式</div><div>Excel VBA コード差分</div>',
        f'<div class="label">LEFT</div><div class="mono">{html.escape(str(left))}</div>',
        f'<div class="label">RIGHT</div><div class="mono">{html.escape(str(right))}</div>',
        f'<div class="label">補足</div><div>{note_html}</div>',
        '</div></div>',
        '<div class="card"><table class="sheet-table">',
        '<thead><tr><th>状態</th><th>コンポーネント</th><th>差分レポート</th></tr></thead><tbody>'
    ]
    if rows:
        for row in rows:
            report_cell = '-'
            if row['report']:
                href = component_reports.name + '/' + row['report']
                report_cell = f'<a href="{html.escape(href)}">{html.escape(row["report"])}</a>'
            body.append('<tr>' + f'<td>{html.escape(row["status"])}</td>' + f'<td class="mono">{html.escape(row["component"])}</td>' + f'<td>{report_cell}</td>' + '</tr>')
    else:
        body.append('<tr><td colspan="3">VBA コンポーネント差分はありません。</td></tr>')
    body.append('</tbody></table></div>')
    write_html(index_html, f'Excel VBA diff: {left.name} vs {right.name}', '\n'.join(body))
    return index_html, notes


def is_text_rel_path(rel_path: str) -> bool:
    """
    相対パスが Step1 のテキスト対象かどうかを判定する。

    Path.suffix だけでは Makefile / version のような拡張子なしファイルを
    判定できないため、TEXT_FILE_NAMES も見る。
    """
    p = Path(normalize_rel(rel_path))
    return p.name.lower() in TEXT_FILE_NAMES or p.suffix.lower() in TEXT_EXTS



def _is_d_file_readonly_or_not_writable(path: Path) -> tuple[bool, bool, str]:
    """
    生成Dファイルの属性確認。
    戻り値:
      readonly_attr, writable_by_mode, note
    """
    try:
        st = path.stat()
    except FileNotFoundError:
        return False, False, 'missing'

    try:
        readonly_attr = not bool(st.st_mode & stat.S_IWRITE)
    except Exception as e:
        return False, False, f'stat_mode_check_failed={type(e).__name__}: {e}'

    try:
        writable_by_mode = os.access(path, os.W_OK)
    except Exception:
        writable_by_mode = not readonly_attr

    return readonly_attr, writable_by_mode, ''


def write_generated_d_output_integrity_check(
    *,
    out_d: Path,
    report_dir: Path,
    effective_rel_set: set[str],
    logical_index_c: dict[str, str],
    c_sysbld_physical_root: str,
    args,
    dir_a: Path,
    dir_b: Path,
    dir_c: Path,
    sysbld_root_a: str,
    sysbld_root_b: str,
    sysbld_root_c: str,
) -> None:
    """
    生成Dの整合性チェックを出力する。

    Fix8 方針:
      - チェック処理では生成Dの属性を変更しない。
      - CからDへコピーされただけの未変更ファイルは readonly のままでもOK。
      - readonly確認は merge_report.csv 上で実際にDへ自動反映・conflict patch反映する action のみ。
      - text-only時は、生成D全体に Excel/PNG/Excel由来.c が混入していないかを確認する。
      - デバッグ指定時だけ、指定範囲外ファイルの混入を確認する。
    """
    report_dir.mkdir(parents=True, exist_ok=True)

    rows: list[dict[str, str]] = []
    summary: dict[str, int] = {}

    def add_summary(status: str) -> None:
        summary[status] = summary.get(status, 0) + 1

    def add_row(
        *,
        logical_rel: str,
        physical_rel: str,
        expected_in_d: str,
        actual_in_d: str,
        readonly: str,
        writable: str,
        status: str,
        note: str = '',
    ) -> None:
        rows.append({
            'logical_rel_path': logical_rel,
            'physical_rel_path': physical_rel,
            'expected_in_d': expected_in_d,
            'actual_in_d': actual_in_d,
            'readonly': readonly,
            'writable': writable,
            'status': status,
            'note': note,
        })
        add_summary(status)

    def read_modified_logical_rels_from_merge_report() -> set[str]:
        """
        D側が実際に自動変更・自動追加・conflict/Excel Phase1反映されるrelだけを抽出する。

        keep_c / keep_deleted_in_c / skip 系はreadonlyでも正常。
        conflict は、このmainで CベースにA→B特注差分を可能な限り反映するため、
        readonly確認対象に含める。
        delete_in_d はDに残らないのが正常なので、readonly確認対象にはしない。
        """
        modified_actions = {
            'apply_b_change_to_c',
            'add_from_b',
            'conflict',
            'excel_basic_merged',
        }
        out_rels: set[str] = set()
        merge_csv = report_dir / 'merge_report.csv'
        if not merge_csv.exists():
            return out_rels
        try:
            with merge_csv.open('r', encoding='utf-8-sig', newline='') as f:
                reader = csv.DictReader(f)
                for row in reader:
                    rel = normalize_rel_path(row.get('rel_path', ''))
                    action = str(row.get('action', '')).strip()
                    if rel and action in modified_actions:
                        out_rels.add(rel)
        except Exception as e:
            print(f'[D-INTEGRITY-CHECK-WARN] merge_report.csv read failed: {e}')
        return out_rels

    actual_physical: set[str] = set()
    if out_d.exists():
        for p in out_d.rglob('*'):
            if p.is_file():
                rel = normalize_rel_path(str(p.relative_to(out_d)))
                if rel == MARKER:
                    continue
                actual_physical.add(rel)

    debug_single = bool(getattr(args, 'debug_single_target', False))
    debug_rel = normalize_rel_path(getattr(args, 'debug_target_rel', '') or '')
    debug_prefix = normalize_rel_path(getattr(args, 'debug_target_prefix', '') or '')
    text_only = getattr(args, 'content_scope', '') == 'text-only'

    # 1) 実際にD変更・追加・手修正対象となるファイルだけreadonly確認。
    modified_logical_rels = read_modified_logical_rels_from_merge_report()
    conflict_logical_rels: set[str] = set()
    merge_csv = report_dir / 'merge_report.csv'
    if merge_csv.exists():
        try:
            with merge_csv.open('r', encoding='utf-8-sig', newline='') as f:
                reader = csv.DictReader(f)
                for row in reader:
                    rel = normalize_rel_path(row.get('rel_path', ''))
                    action = str(row.get('action', '')).strip()
                    if rel and action == 'conflict':
                        conflict_logical_rels.add(rel)
        except Exception as e:
            print(f'[D-INTEGRITY-CHECK-WARN] conflict read failed: {e}')

    for logical_rel in sorted(modified_logical_rels):
        physical_rel = output_rel_for_d(logical_rel, logical_index_c, c_sysbld_physical_root)
        d_path = out_d / physical_rel

        if not (d_path.exists() and d_path.is_file()):
            add_row(
                logical_rel=logical_rel,
                physical_rel=physical_rel,
                expected_in_d='1',
                actual_in_d='0',
                readonly='',
                writable='',
                status='CHECK_MODIFIED_TARGET_MISSING_IN_D',
                note='modified/check target is not present in generated D; may require rule_check confirmation',
            )
            continue

        readonly_attr, writable_by_mode, note = _is_d_file_readonly_or_not_writable(d_path)
        if readonly_attr or not writable_by_mode:
            add_row(
                logical_rel=logical_rel,
                physical_rel=physical_rel,
                expected_in_d='1',
                actual_in_d='1',
                readonly='1' if readonly_attr else '0',
                writable='1' if writable_by_mode else '0',
                status='NG_READONLY_MODIFIED_TARGET',
                note=note or 'modified/check target in generated D is readonly or not writable',
            )
        else:
            add_row(
                logical_rel=logical_rel,
                physical_rel=physical_rel,
                expected_in_d='1',
                actual_in_d='1',
                readonly='0',
                writable='1',
                status='OK_MODIFIED_TARGET',
                note='',
            )

    # conflict は modified_logical_rels 側で readonly確認対象として扱う。

    # 2) text-only時の明確な禁止ファイル混入チェック。
    #    これは生成D全体を対象にする。
    for physical_rel in sorted(actual_physical):
        logical_rel = to_logical_rel_path(physical_rel)

        forbidden_note = ''
        if text_only:
            suffix = Path(physical_rel).suffix.lower()
            if suffix in {'.xls', '.xlsx', '.xlsm', '.png'}:
                forbidden_note = f'text-compatible excluded extension remains: {suffix}'
            elif is_text_compat_excluded_rel(
                logical_rel,
                args=args,
                dir_a=dir_a,
                dir_b=dir_b,
                dir_c=dir_c,
                sysbld_root_a=sysbld_root_a,
                sysbld_root_b=sysbld_root_b,
                sysbld_root_c=sysbld_root_c,
            ):
                forbidden_note = 'text-compatible excluded excel-generated .c remains'

        if forbidden_note:
            d_path = out_d / physical_rel
            readonly_attr, writable_by_mode, note = _is_d_file_readonly_or_not_writable(d_path)
            notes = [forbidden_note]
            if note:
                notes.append(note)
            add_row(
                logical_rel=logical_rel,
                physical_rel=physical_rel,
                expected_in_d='0',
                actual_in_d='1',
                readonly='1' if readonly_attr else '0',
                writable='1' if writable_by_mode else '0',
                status='NG_FORBIDDEN_TEXT_COMPAT_FILE',
                note='; '.join(notes),
            )

    # 3) デバッグ指定時だけ、指定範囲外ファイル混入チェック。
    if debug_single:
        for physical_rel in sorted(actual_physical):
            logical_rel = to_logical_rel_path(physical_rel)

            debug_match = True
            if debug_rel:
                debug_match = normalize_rel_path(logical_rel) == debug_rel or normalize_rel_path(physical_rel) == debug_rel
            elif debug_prefix:
                debug_match = (
                    normalize_rel_path(logical_rel).startswith(debug_prefix.rstrip('/') + '/')
                    or normalize_rel_path(logical_rel) == debug_prefix
                    or normalize_rel_path(physical_rel).startswith(debug_prefix.rstrip('/') + '/')
                    or normalize_rel_path(physical_rel) == debug_prefix
                )

            if not debug_match:
                d_path = out_d / physical_rel
                readonly_attr, writable_by_mode, note = _is_d_file_readonly_or_not_writable(d_path)
                add_row(
                    logical_rel=logical_rel,
                    physical_rel=physical_rel,
                    expected_in_d='0',
                    actual_in_d='1',
                    readonly='1' if readonly_attr else '0',
                    writable='1' if writable_by_mode else '0',
                    status='NG_UNEXPECTED_FILE',
                    note='outside debug target' + (f'; {note}' if note else ''),
                )

    csv_path = report_dir / 'generated_d_output_integrity_check.csv'
    fieldnames = [
        'logical_rel_path',
        'physical_rel_path',
        'expected_in_d',
        'actual_in_d',
        'readonly',
        'writable',
        'status',
        'note',
    ]
    with csv_path.open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    summary_path = report_dir / 'generated_d_output_integrity_check_summary.csv'
    with summary_path.open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=['status', 'count'])
        writer.writeheader()
        for status in sorted(summary.keys()):
            writer.writerow({'status': status, 'count': summary[status]})

    total = sum(summary.values())
    print(
        '[D-INTEGRITY-CHECK] '
        f'total={total} '
        f'OK_MODIFIED_TARGET={summary.get("OK_MODIFIED_TARGET", 0)} '
        f'CHECK_MODIFIED_TARGET_MISSING_IN_D={summary.get("CHECK_MODIFIED_TARGET_MISSING_IN_D", 0)} '
        f'NG_READONLY_MODIFIED_TARGET={summary.get("NG_READONLY_MODIFIED_TARGET", 0)} '
        f'NG_FORBIDDEN_TEXT_COMPAT_FILE={summary.get("NG_FORBIDDEN_TEXT_COMPAT_FILE", 0)} '
        f'NG_UNEXPECTED_FILE={summary.get("NG_UNEXPECTED_FILE", 0)}'
    )
    print(f'[D-INTEGRITY-CHECK] report={csv_path}')



def validate_against_sample_d(
    out_d: Path,
    sample_d: Path,
    report_dir: Path,
    *,
    content_scope: str = 'text-binary-excel',
    active_rel_set: Optional[set[str]] = None,
) -> None:
    """
    generated_D(out_d) と sample_D(sample_d) の一致確認レポートを出す。

    Step1(text-only) では、ここもテキスト対象だけに絞る。
    これにより .xls / .xlsm / .ttf などが validate_report.csv に出ず、
    coverage / merge_report / validate_report の見え方がそろう。

    Step2(text-binary-excel) では従来どおり全ファイルを検証する。
    """
    rows = []
    rels = iter_rel_paths(out_d, sample_d)

    if content_scope == 'text-only':
        rels = [rel for rel in rels if is_text_rel_path(rel)]

    if active_rel_set is not None:
        active_norm = {normalize_rel_path(r) for r in active_rel_set}
        rels = [rel for rel in rels if normalize_rel_path(to_logical_rel_path(rel)) in active_norm]

    skipped_extra_in_generated = 0
    for rel in rels:
        p_out = out_d / rel
        p_sample = sample_d / rel
        out_exists = p_out.exists()
        sample_exists = p_sample.exists()

        if out_exists and sample_exists:
            status = 'match' if same_file(p_out, p_sample) else 'mismatch'
        elif out_exists and not sample_exists:
            status = 'extra_in_generated'
        else:
            status = 'missing_in_generated'

        # extra_in_generated は validate_report.csv には書かない
        if status == 'extra_in_generated':
            skipped_extra_in_generated += 1
            continue

        rows.append({'rel_path': rel, 'validate': status})

    with (report_dir / 'validate_report.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=['rel_path', 'validate'])
        writer.writeheader()
        writer.writerows(rows)

    print(f'[VALIDATE] skipped extra_in_generated: {skipped_extra_in_generated}')


def cleanup_runtime_temp(report_dir: Path, keep_temp: bool) -> None:
    runtime_dir = report_dir / '_runtime_temp'
    if not keep_temp and runtime_dir.exists():
        shutil.rmtree(runtime_dir, ignore_errors=True)


def html_page(title: str, body: str) -> str:
    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(title)}</title>
<style>
body {{ font-family: Segoe UI, Meiryo, Arial, sans-serif; margin: 0; background: #f3f5f7; color: #222; }}
header {{ padding: 16px 20px; background: #1f2937; color: #fff; position: sticky; top: 0; z-index: 10; }}
main {{ padding: 18px; }}
.card {{ background: #fff; border: 1px solid #d8dee4; border-radius: 8px; padding: 14px 16px; margin-bottom: 16px; box-shadow: 0 1px 2px rgba(0,0,0,.04); }}
.summary-grid {{ display: grid; grid-template-columns: 220px 1fr; gap: 8px 12px; }}
.label {{ font-weight: 700; color: #374151; }}
.mono {{ font-family: Consolas, Menlo, monospace; white-space: pre-wrap; word-break: break-word; }}
.badge {{ display: inline-block; border-radius: 999px; padding: 3px 8px; font-size: 12px; font-weight: 700; margin-right: 8px; }}
.add {{ background: #dcfce7; color: #166534; }}
.del {{ background: #fee2e2; color: #991b1b; }}
.chg {{ background: #fef3c7; color: #92400e; }}
.eq  {{ background: #e5e7eb; color: #374151; }}
table {{ border-collapse: collapse; width: 100%; background: #fff; table-layout: fixed; }}
th, td {{ border: 1px solid #d8dee4; padding: 6px 8px; vertical-align: top; word-break: break-word; }}
th {{ background: #eef2f7; position: sticky; top: 64px; z-index: 1; }}
tr.add td {{ background: #f0fdf4; }}
tr.del td {{ background: #fef2f2; }}
tr.chg td {{ background: #fffbeb; }}
.small {{ font-size: 12px; color: #555; }}
.warn {{ color: #92400e; font-weight: 700; }}
.ok {{ color: #166534; font-weight: 700; }}
.sheet-nav a {{ margin-right: 10px; }}
.diff-html table.diff {{ width: 100%; border-collapse: collapse; table-layout: fixed; }}
.diff-html .diff_header {{ background: #eef2f7; color: #111827; font-weight: 700; }}
.diff-html td, .diff-html th {{ border: 1px solid #d8dee4; padding: 4px 6px; font-family: Consolas, Menlo, monospace; font-size: 13px; word-break: break-word; }}
.diff-html .diff_add {{ background: #dcfce7; }}
.diff-html .diff_chg {{ background: #fef3c7; }}
.diff-html .diff_sub {{ background: #fee2e2; }}
.diff-html .diff_next {{ background: #f8fafc; }}
</style>
</head>
<body>
<header><div style="font-size:20px;font-weight:700;">{html.escape(title)}</div></header>
<main>{body}</main>
</body>
</html>
"""


def write_html(path: Path, title: str, body: str) -> None:
    ensure_parent(path)
    path.write_text(html_page(title, body), encoding='utf-8')


def safe_html_stem(text: str) -> str:
    out = []
    for ch in text:
        if ch.isalnum() or ch in ('-', '_', '.'):
            out.append(ch)
        else:
            out.append('_')
    return ''.join(out).strip('_') or 'item'


def derive_output_paths(out_html: Path) -> tuple[Path, Path, Path]:
    parent = out_html.parent
    stem = out_html.stem
    return (
        parent / f'{stem}_values.html',
        parent / f'{stem}_formats.html',
        parent / f'{stem}_objects.html',
    )


def normalize_value(v: Any) -> str:
    if v is None:
        return ''
    if isinstance(v, float):
        return f'{v:.15g}'
    return str(v)


def coord_sort_key(coord: str) -> tuple[int, int]:
    col = 0
    row_part = ''
    for ch in coord:
        if ch.isalpha():
            col = col * 26 + (ord(ch.upper()) - ord('A') + 1)
        else:
            row_part += ch
    row = int(row_part) if row_part else 0
    return row, col


def border_side_sig(side: Any) -> str:
    if side is None:
        return ''
    style = getattr(side, 'style', None) or ''
    color = getattr(getattr(side, 'color', None), 'rgb', None) or ''
    return f'{style}:{color}'


def border_sig(cell: Any) -> str:
    try:
        b = cell.border
        return '|'.join([
            border_side_sig(getattr(b, 'left', None)),
            border_side_sig(getattr(b, 'right', None)),
            border_side_sig(getattr(b, 'top', None)),
            border_side_sig(getattr(b, 'bottom', None)),
        ])
    except Exception:
        return ''


# ------------------------------------------------------------------
# Excel詳細HTML 表示用の日本語化・簡略化ヘルパー
# ------------------------------------------------------------------
COLOR_NAMES = {
    # openpyxl/Excelの保存状態により ARGB の先頭が FF / 00 の両形式になり得る。
    '00FFF2CC': '薄い黄色',
    '00FF99CC': '薄いピンク',
    '00C6E0B4': '薄い緑',
    'FFFFF2CC': '薄い黄色',
    'FFFFFF00': '黄色',
    'FFFFC000': '濃い黄色',
    'FFFF99CC': '薄いピンク',
    'FFC6E0B4': '薄い緑',
    'FFFF0000': '赤',
    'FF00FF00': '緑',
    'FF0000FF': '青',
    'FF1F4E79': '濃い青',
    'FFFFFFFF': '白',
    'FF000000': '黒',
}

BORDER_STYLE_NAMES = {
    'thin': '細線',
    'medium': '中線',
    'thick': '太線',
    'double': '二重線',
    'dashed': '破線',
    'dotted': '点線',
    'dashDot': '一点鎖線',
    'dashDotDot': '二点鎖線',
    'mediumDashed': '中破線',
    'mediumDashDot': '中一点鎖線',
    'mediumDashDotDot': '中二点鎖線',
    'hair': '極細線',
    'slantDashDot': '斜め一点鎖線',
}

BORDER_POS_NAMES = ['左', '右', '上', '下']


def blank_text(value: Any) -> str:
    """空欄を画面上で判断しやすい表記にする。"""
    s = '' if value is None else str(value)
    return s if s else '（空欄）'


def human_color(color: str) -> str:
    """ARGB色コードを、お客様が読みやすい色名へ変換する。"""
    value = (color or '').upper()
    if not value:
        return 'なし'
    name = COLOR_NAMES.get(value)
    if name:
        return name
    shown = value[2:] if len(value) == 8 and value.startswith('FF') else value
    return f'色コード #{shown}'


def parse_border_part(part: str) -> tuple[str, str]:
    if ':' in (part or ''):
        style, color = part.split(':', 1)
    else:
        style, color = part or '', ''
    return style, color


def has_border(sig: str) -> bool:
    """内部表現 :|:|:|: のような「罫線なし」を False と判定する。"""
    if not sig:
        return False
    return any(parse_border_part(part)[0] for part in sig.split('|'))


def human_border(sig: str) -> str:
    """内部罫線表現を日本語へ変換する。"""
    if not has_border(sig):
        return 'なし'

    parts = (sig or '').split('|')
    while len(parts) < 4:
        parts.append('')

    visible: list[str] = []
    for pos, part in zip(BORDER_POS_NAMES, parts[:4]):
        style, color = parse_border_part(part)
        if not style:
            continue
        style_name = BORDER_STYLE_NAMES.get(style, style)
        if color:
            visible.append(f'{pos}: {style_name}（{human_color(color)}）')
        else:
            visible.append(f'{pos}: {style_name}')
    return ' / '.join(visible) if visible else 'なし'


def changed_line(label: str, left_value: str, right_value: str) -> str:
    return f'{label}: {blank_text(left_value)} → {blank_text(right_value)}'


def existing_line(label: str, value: str) -> str:
    return f'{label}: {blank_text(value)}'


def filter_display_notes(notes: list[str]) -> list[str]:
    """
    HTML画面を簡潔にするため、0件取得の補足は表示から除く。
    抽出自体の判定ロジックやログは変更しない。
    """
    return [note for note in notes if '0件取得' not in note]


def filter_value_format_display_notes(notes: list[str]) -> list[str]:
    """値・数式／書式画面では、Obj取得ログやVBA方式案内を表示しない。"""
    out: list[str] = []
    for note in filter_display_notes(notes):
        if re.search(r'\\b(?:Shapes|Buttons|OLEObjects|ChartObjects)\\b.*?件取得', note):
            continue
        if 'objects_html' in note or 'COM object extraction' in note:
            continue
        if 'VBA コード差分モード' in note:
            continue
        out.append(note)
    out.append('値・数式／書式の変更がある項目のみ表示しています。')
    return out


def get_fill_rgb(cell: Any) -> str:
    try:
        fill = cell.fill
        if not fill or fill.patternType is None:
            return ''
        fg = fill.fgColor
        if fg is None:
            return ''
        if fg.type == 'rgb' and fg.rgb:
            return fg.rgb
        return ''
    except Exception:
        return ''


def build_text_diff_html(left: Path, right: Path, output_html: Path) -> DiffSummary:
    left_text, left_enc = read_text_with_fallback(left)
    right_text, right_enc = read_text_with_fallback(right)
    left_lines = left_text.splitlines()
    right_lines = right_text.splitlines()

    hd = difflib.HtmlDiff(tabsize=4, wrapcolumn=120)
    diff_table = hd.make_table(
        fromlines=left_lines,
        tolines=right_lines,
        fromdesc=f'LEFT: {left.name} ({left_enc})',
        todesc=f'RIGHT: {right.name} ({right_enc})',
        context=True,
        numlines=2,
    )

    sm = difflib.SequenceMatcher(None, left_lines, right_lines)
    add_count = del_count = chg_count = eq_count = 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == 'equal':
            eq_count += max(i2 - i1, j2 - j1)
        elif tag == 'replace':
            chg_count += max(i2 - i1, j2 - j1)
        elif tag == 'delete':
            del_count += (i2 - i1)
        elif tag == 'insert':
            add_count += (j2 - j1)

    body = f"""
<div class="card">
  <div class="summary-grid">
    <div class="label">比較形式</div><div>テキスト差分</div>
    <div class="label">LEFT</div><div class="mono">{html.escape(str(left))}</div>
    <div class="label">RIGHT</div><div class="mono">{html.escape(str(right))}</div>
    <div class="label">変更サマリ</div>
    <div>
      <span class="badge add">追加 {add_count}</span>
      <span class="badge del">削除 {del_count}</span>
      <span class="badge chg">変更 {chg_count}</span>
      <span class="badge eq">同一 {eq_count}</span>
    </div>
  </div>
</div>
<div class="card diff-html">{diff_table}</div>
"""
    write_html(output_html, f'WinMerge風差分: {left.name} vs {right.name}', body)
    return DiffSummary('text', left, right, [output_html], [f'left_encoding={left_enc}', f'right_encoding={right_enc}'])


def snapshot_workbook_openpyxl(path: Path) -> WorkbookSnapshot:
    if openpyxl is None:
        raise RuntimeError('openpyxl が利用できません。xlsx/xlsm の比較には openpyxl が必要です。')

    wb = openpyxl.load_workbook(path, data_only=False, keep_vba=(path.suffix.lower() == '.xlsm'), read_only=False)
    sheets: dict[str, dict[str, CellInfo]] = {}
    notes: list[str] = []

    if path.suffix.lower() == '.xlsm':
        try:
            with zipfile.ZipFile(path, 'r') as zf:
                has_vba = any(name.lower() == 'xl/vbaproject.bin' for name in zf.namelist())
            notes.append(f'{path.name}: vba_project={"present" if has_vba else "not_detected"}')
        except Exception as e:
            notes.append(f'{path.name}: vba_project=check_failed ({e})')

    for ws in wb.worksheets:
        cell_map: dict[str, CellInfo] = {}
        for row in ws.iter_rows():
            for cell in row:
                value = normalize_value(cell.value)
                formula = cell.value if isinstance(cell.value, str) and cell.value.startswith('=') else ''
                fill_rgb = get_fill_rgb(cell)
                b_sig = border_sig(cell)
                if value == '' and formula == '' and fill_rgb == '' and b_sig == '':
                    continue
                cell_map[cell.coordinate] = CellInfo(
                    value=value,
                    formula=formula,
                    fill_rgb=fill_rgb,
                    border_sig=b_sig,
                )
        sheets[ws.title] = cell_map
    return WorkbookSnapshot(sheets=sheets, notes=notes)

def snapshot_workbook_xls_xlrd(path: Path) -> WorkbookSnapshot:
    if xlrd is None:
        raise RuntimeError('.xls のセル差分には xlrd が必要です。pip install xlrd を実行してください。')

    notes: list[str] = []
    sheets: dict[str, dict[str, CellInfo]] = {}

    # formatting_info=True により .xls の書式情報も参照可能
    wb = xlrd.open_workbook(str(path), formatting_info=True)

    def col_to_letters(col_idx_zero: int) -> str:
        n = col_idx_zero + 1
        out = []
        while n:
            n, rem = divmod(n - 1, 26)
            out.append(chr(ord('A') + rem))
        return ''.join(reversed(out))

    def coord(row_idx_zero: int, col_idx_zero: int) -> str:
        return f'{col_to_letters(col_idx_zero)}{row_idx_zero + 1}'

    for sh in wb.sheets():
        cell_map: dict[str, CellInfo] = {}

        for r in range(sh.nrows):
            for c in range(sh.ncols):
                cell = sh.cell(r, c)

                value = normalize_value(cell.value)
                formula = ''  # xlrd では .xls の数式文字列そのものは取りづらいため、まずは値差分中心
                fill_rgb = ''
                border_sig_text = ''

                try:
                    xf_index = sh.cell_xf_index(r, c)
                    if xf_index is not None and xf_index >= 0:
                        xf = wb.xf_list[xf_index]

                        border = getattr(xf, 'border', None)
                        if border is not None:
                            border_sig_text = '|'.join([
                                str(getattr(border, 'left_line_style', '')),
                                str(getattr(border, 'right_line_style', '')),
                                str(getattr(border, 'top_line_style', '')),
                                str(getattr(border, 'bottom_line_style', '')),
                            ])

                        bg = getattr(xf, 'background', None)
                        if bg is not None:
                            colour_index = getattr(bg, 'pattern_colour_index', None)
                            if colour_index is None or colour_index == 0x40:
                                colour_index = getattr(bg, 'background_colour_index', None)

                            if colour_index is not None:
                                rgb = wb.colour_map.get(colour_index)
                                if rgb:
                                    fill_rgb = ''.join(f'{x:02X}' for x in rgb)

                except Exception as e:
                    notes.append(f'[NOTE] xls 書式取得失敗: sheet={sh.name} cell={coord(r, c)} detail={e}')

                cell_map[coord(r, c)] = CellInfo(
                    value=value,
                    formula=formula,
                    fill_rgb=fill_rgb,
                    border_sig=border_sig_text,
                )

        sheets[sh.name] = cell_map

    return WorkbookSnapshot(sheets=sheets, notes=notes)



def _safe_float(v: Any) -> float:
    try:
        return round(float(v), 2)
    except Exception:
        return 0.0


def _safe_text(v: Any) -> str:
    try:
        if v is None:
            return ''
        return str(v)
    except Exception:
        return ''


def _shape_text(obj: Any) -> str:
    try:
        caption = getattr(obj, 'Caption', None)
        if caption:
            return str(caption)
    except Exception:
        pass
    try:
        tf = getattr(obj, 'TextFrame', None)
        if tf is not None and hasattr(tf, 'Characters'):
            chars = tf.Characters()
            return _safe_text(getattr(chars, 'Text', ''))
    except Exception:
        pass
    return ''


def _excel_range_address(cell: Any) -> str:
    """Excel COM Range.Address を、できるだけ相対表記で取得する。"""
    if cell is None:
        return ''
    try:
        # RowAbsolute=False, ColumnAbsolute=False
        return _safe_text(cell.Address(False, False))
    except Exception:
        try:
            return _safe_text(getattr(cell, 'Address', ''))
        except Exception:
            return ''


def _object_cell_hint(obj: Any) -> tuple[str, str]:
    """Shape/OLEObject の表示位置セル目安を返す。

    TopLeftCell / BottomRightCell は、コメント/メモの場合に
    「コメント元セル」ではなく「表示枠の位置セル」を返すことがある。
    そのため、HTML上では断定的な「セル位置」ではなく
    「位置セル目安」として表示する。
    """
    top_left = ''
    bottom_right = ''
    try:
        top_left = _excel_range_address(getattr(obj, 'TopLeftCell', None))
    except Exception:
        top_left = ''
    try:
        bottom_right = _excel_range_address(getattr(obj, 'BottomRightCell', None))
    except Exception:
        bottom_right = ''
    return top_left, bottom_right


def _preview_comment_text(text: str, limit: int = 80) -> str:
    """HTML一覧に出すコメント本文の短縮表示。"""
    s = _safe_text(text).replace('\r\n', '\n').replace('\r', '\n')
    # 改行だらけだと表が縦に伸びるため、短縮列では空白に寄せる。
    s = ' '.join(part.strip() for part in s.split('\n') if part.strip())
    if len(s) > limit:
        return s[:limit] + '…'
    return s


def _build_comment_anchor_index(ws: Any, sheet_name: str, notes: list[str]) -> dict[str, tuple[str, str]]:
    """Worksheet.Comments から、Comment Shape名 -> (コメント元セル, 本文プレビュー) を作る。

    Shape.TopLeftCell はコメントの表示枠位置を返す場合があるため、
    コメント/メモについては Worksheet.Comments 側から元セルを取得する。
    古いExcelコメントでは comment.Shape.Name が Obj詳細の Shape名
    （例: Comment 1111）と一致することが多い。
    """
    index: dict[str, tuple[str, str]] = {}
    try:
        comments = getattr(ws, 'Comments', None)
        if comments is None:
            return index
        try:
            total = comments.Count
        except Exception:
            total = 0
        for i in range(1, int(total) + 1):
            try:
                c = comments.Item(i)
                shape = getattr(c, 'Shape', None)
                shape_name = _safe_text(getattr(shape, 'Name', ''))
                if not shape_name:
                    continue
                parent = getattr(c, 'Parent', None)
                cell_addr = _excel_range_address(parent)
                comment_text = ''
                try:
                    comment_text = _safe_text(c.Text())
                except Exception:
                    comment_text = _safe_text(getattr(c, 'Text', ''))
                index[shape_name] = (cell_addr, _preview_comment_text(comment_text))
            except Exception as e:
                notes.append(f'[NOTE] {sheet_name} Comments[{i}] 取得失敗: {e}')
    except Exception as e:
        notes.append(f'[NOTE] {sheet_name} Comments取得失敗: {e}')
    return index


def _append_shape_like_objects(
    items: list[ObjectInfo],
    seen: set[tuple],
    sheet_name: str,
    iterable: Any,
    source: str,
    notes: list[str],
    comment_anchor_index: dict[str, tuple[str, str]] | None = None,
    object_diff_mode: str = 'full',
) -> None:
    count = 0
    try:
        total = iterable.Count
    except Exception as e:
        notes.append(f'[NOTE] {sheet_name} {source}取得失敗: {e}')
        return

    for i in range(1, total + 1):
        try:
            obj = iterable.Item(i)
            obj_name = _safe_text(getattr(obj, 'Name', ''))
            obj_type = _safe_text(getattr(obj, 'Type', ''))

            # add_delete_only では、追加/削除判定に必要な最小情報だけを取得する。
            # 位置・サイズ・表示文字・マクロ割当などの変更属性取得を避け、COMアクセス回数を減らす。
            if is_excel_object_add_delete_only(object_diff_mode):
                info = ObjectInfo(
                    source=source,
                    obj_type=obj_type,
                    name=obj_name,
                    text='',
                    on_action='',
                    left=0.0,
                    top=0.0,
                    width=0.0,
                    height=0.0,
                    top_left_cell='',
                    bottom_right_cell='',
                    comment_cell='',
                    comment_text_preview='',
                )
                key = (info.source, info.obj_type, info.name)
            else:
                top_left_cell, bottom_right_cell = _object_cell_hint(obj)
                comment_cell = ''
                comment_text_preview = ''
                if source == 'Shapes' and comment_anchor_index:
                    comment_cell, comment_text_preview = comment_anchor_index.get(obj_name, ('', ''))
                info = ObjectInfo(
                    source=source,
                    obj_type=obj_type,
                    name=obj_name,
                    text=_shape_text(obj),
                    on_action=_safe_text(getattr(obj, 'OnAction', '')),
                    left=_safe_float(getattr(obj, 'Left', 0)),
                    top=_safe_float(getattr(obj, 'Top', 0)),
                    width=_safe_float(getattr(obj, 'Width', 0)),
                    height=_safe_float(getattr(obj, 'Height', 0)),
                    top_left_cell=top_left_cell,
                    bottom_right_cell=bottom_right_cell,
                    comment_cell=comment_cell,
                    comment_text_preview=comment_text_preview,
                )
                key = (
                    info.source, info.name, info.left, info.top, info.width, info.height,
                    info.top_left_cell, info.bottom_right_cell, info.comment_cell,
                    info.comment_text_preview, info.on_action, info.text,
                )
            if key not in seen:
                seen.add(key)
                items.append(info)
                count += 1
        except Exception as e:
            notes.append(f'[NOTE] {sheet_name} {source}[{i}] 取得失敗: {e}')
    notes.append(f'[INFO] {sheet_name} {source} {count}件取得')


def snapshot_objects_via_com(path: Path, object_diff_mode: str = 'full') -> tuple[dict[str, list[ObjectInfo]], list[str]]:
    notes: list[str] = []
    objects_by_sheet: dict[str, list[ObjectInfo]] = {}

    if os.name != 'nt':
        notes.append('COM object extraction skipped: Windows only')
        return objects_by_sheet, notes

    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except Exception as e:
        notes.append(f'COM object extraction skipped: pywin32 import failed ({e})')
        return objects_by_sheet, notes

    app = None
    wb = None
    pythoncom.CoInitialize()
    try:
        app = win32com.client.DispatchEx('Excel.Application')
        app.Visible = False
        app.DisplayAlerts = False
        app.AskToUpdateLinks = False
        wb = app.Workbooks.Open(str(path), ReadOnly=True)

        for ws in wb.Worksheets:
            sheet_name = _safe_text(ws.Name)
            items: list[ObjectInfo] = []
            seen: set[tuple] = set()

            comment_anchor_index = {}
            if not is_excel_object_add_delete_only(object_diff_mode):
                comment_anchor_index = _build_comment_anchor_index(ws, sheet_name, notes)

            shapes_ok = True
            try:
                _append_shape_like_objects(items, seen, sheet_name, ws.Shapes, 'Shapes', notes, comment_anchor_index, object_diff_mode=object_diff_mode)
            except Exception as e:
                shapes_ok = False
                notes.append(f'[NOTE] {path.name}:{sheet_name} Shapes取得失敗: {e}')

            for getter_name in ('Buttons', 'OLEObjects', 'ChartObjects'):
                try:
                    coll = getattr(ws, getter_name)()
                    _append_shape_like_objects(items, seen, sheet_name, coll, getter_name, notes, comment_anchor_index, object_diff_mode=object_diff_mode)
                except Exception as e:
                    if not shapes_ok:
                        notes.append(f'[NOTE] {path.name}:{sheet_name} {getter_name}フォールバック取得失敗: {e}')
                    else:
                        notes.append(f'[NOTE] {path.name}:{sheet_name} {getter_name}取得失敗: {e}')

            if items:
                objects_by_sheet[sheet_name] = items

    except Exception as e:
        notes.append(f'COM object extraction failed: {e}')
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

    return objects_by_sheet, notes

def snapshot_workbook(path: Path, extract_objects: bool, object_diff_mode: str = 'full') -> WorkbookSnapshot:
    suffix = path.suffix.lower()

    if suffix in {'.xlsx', '.xlsm'}:
        snap = snapshot_workbook_openpyxl(path)
    elif suffix == '.xls':
        # .xls は xlrd でセル差分を取得
        snap = snapshot_workbook_xls_xlrd(path)
    else:
        raise RuntimeError(f'Excel 形式ではありません: {path}')

    # オブジェクト差分は COM 取得。必要な場合だけ追加する。
    if extract_objects:
        try:
            objects_by_sheet, obj_notes = snapshot_objects_via_com(path, object_diff_mode=object_diff_mode)
            snap.objects_by_sheet = objects_by_sheet
            snap.notes.extend(obj_notes)
        except Exception as e:
            snap.notes.append(f'[NOTE] オブジェクト取得をスキップ: {e}')

    return snap


def compare_workbook_values(left_snap: WorkbookSnapshot, right_snap: WorkbookSnapshot) -> list[dict[str, Any]]:
    """
    値・数式詳細:
      変更された属性だけを「A側 → B側」形式で表示する。
      WinMergeで見えにくい、結果値が同じで数式のみ異なるケースも明示する。
    """
    out: list[dict[str, Any]] = []
    for sheet_name in sorted(set(left_snap.sheets) | set(right_snap.sheets)):
        left_map = left_snap.sheets.get(sheet_name, {})
        right_map = right_snap.sheets.get(sheet_name, {})
        rows = []
        add_count = del_count = chg_count = 0
        for coord in sorted(set(left_map) | set(right_map), key=coord_sort_key):
            l = left_map.get(coord)
            r = right_map.get(coord)
            lv = '' if l is None else l.value
            rv = '' if r is None else r.value
            lf = '' if l is None else l.formula
            rf = '' if r is None else r.formula

            detail_lines: list[str] = []
            if l is not None and r is None:
                status = 'del'
                del_count += 1
                if lv:
                    detail_lines.append(existing_line('削除された値', lv))
                if lf:
                    detail_lines.append(existing_line('削除された数式', lf))
            elif l is None and r is not None:
                status = 'add'
                add_count += 1
                if rv:
                    detail_lines.append(existing_line('追加された値', rv))
                if rf:
                    detail_lines.append(existing_line('追加された数式', rf))
            elif lv != rv or lf != rf:
                status = 'chg'
                chg_count += 1
                if lv != rv:
                    detail_lines.append(changed_line('値', lv, rv))
                if lf != rf:
                    detail_lines.append(changed_line('数式', lf, rf))
            else:
                continue

            if not detail_lines:
                detail_lines.append('空欄セルの追加・削除')
            rows.append({
                'coord': coord,
                'status': status,
                'detail': detail_lines,
            })

        if rows:
            out.append({
                'sheet_name': sheet_name,
                'rows': rows,
                'add_count': add_count,
                'del_count': del_count,
                'chg_count': chg_count,
            })
    return out

def compare_workbook_formats(left_snap: WorkbookSnapshot, right_snap: WorkbookSnapshot) -> list[dict[str, Any]]:
    """
    書式詳細:
      - :|:|:|: のような内部表現は表示しない
      - 罫線なし等、意味のない属性は追加/削除時に出さない
      - 実際に変わった書式だけを日本語で表示する
    """
    out: list[dict[str, Any]] = []
    for sheet_name in sorted(set(left_snap.sheets) | set(right_snap.sheets)):
        left_map = left_snap.sheets.get(sheet_name, {})
        right_map = right_snap.sheets.get(sheet_name, {})
        rows = []
        add_count = del_count = chg_count = 0

        for coord in sorted(set(left_map) | set(right_map), key=coord_sort_key):
            l = left_map.get(coord)
            r = right_map.get(coord)
            l_fill = '' if l is None else l.fill_rgb
            r_fill = '' if r is None else r.fill_rgb
            l_border_raw = '' if l is None else l.border_sig
            r_border_raw = '' if r is None else r.border_sig
            l_border = l_border_raw if has_border(l_border_raw) else ''
            r_border = r_border_raw if has_border(r_border_raw) else ''

            detail_lines: list[str] = []

            if l is not None and r is None:
                # 片側だけのセルは、実在する書式だけを表示する。
                if l_fill:
                    detail_lines.append(f'塗り: {human_color(l_fill)}')
                if l_border:
                    detail_lines.append(f'罫線: {human_border(l_border)}')
                if not detail_lines:
                    continue
                status = 'del'
                del_count += 1
            elif l is None and r is not None:
                if r_fill:
                    detail_lines.append(f'塗り: {human_color(r_fill)}')
                if r_border:
                    detail_lines.append(f'罫線: {human_border(r_border)}')
                if not detail_lines:
                    continue
                status = 'add'
                add_count += 1
            else:
                if l_fill != r_fill:
                    detail_lines.append(f'塗り: {human_color(l_fill)} → {human_color(r_fill)}')
                if l_border != r_border:
                    detail_lines.append(f'罫線: {human_border(l_border)} → {human_border(r_border)}')
                if not detail_lines:
                    continue
                status = 'chg'
                chg_count += 1

            rows.append({
                'coord': coord,
                'status': status,
                'detail': detail_lines,
            })

        if rows:
            out.append({
                'sheet_name': sheet_name,
                'rows': rows,
                'add_count': add_count,
                'del_count': del_count,
                'chg_count': chg_count,
            })
    return out

def object_identity(obj: ObjectInfo) -> tuple[str, str, str]:
    """
    オブジェクトの同一性判定。
    表示文字・位置・OnActionは変更項目なのでidentityには含めない。
    """
    return obj.source, obj.obj_type, obj.name


def normalize_excel_object_diff_mode(mode: str) -> str:
    """Excel Object差分確認モードを正規化する。

    off             : Object差分確認なし
    add_delete_only : Object追加/削除のみ確認。位置・サイズ等の変更差分は取得しない。
    full            : Objectの全属性差を取得して表示する。
                      ただし Left / Top / Width / Height だけの変更は
                      環境依存レイアウト差として合否判定から除外する。
                      追加・削除・種類・名前・表示文字・マクロ割当は機能差として扱う。
    """
    mode = (mode or 'full').strip().lower().replace('-', '_')
    if mode in {'none', 'no', 'false', '0'}:
        return 'off'
    if mode in {'add_delete', 'adddel', 'add_del', 'add_delete_only'}:
        return 'add_delete_only'
    if mode in {'all', 'slow', 'full'}:
        return 'full'
    return 'full'


def is_excel_object_diff_enabled(mode: str) -> bool:
    return normalize_excel_object_diff_mode(mode) != 'off'


def is_excel_object_add_delete_only(mode: str) -> bool:
    return normalize_excel_object_diff_mode(mode) == 'add_delete_only'


def short_number(value: float) -> str:
    try:
        return f'{float(value):g}'
    except Exception:
        return str(value)


def _object_position_label(obj: ObjectInfo | None) -> str:
    if obj is None:
        return ''
    start = getattr(obj, 'top_left_cell', '') or ''
    end = getattr(obj, 'bottom_right_cell', '') or ''
    if start and end and start != end:
        return f'{start}～{end}'
    return start or end or ''


def object_position_hint(left_obj: ObjectInfo | None, right_obj: ObjectInfo | None) -> str:
    """Obj詳細HTMLに出す位置セル目安。

    追加/削除は対象側の位置を表示する。変更は、比較元/比較先で
    位置セル目安が変わる場合に「A側 → B側」のように表示する。
    """
    left_label = _object_position_label(left_obj)
    right_label = _object_position_label(right_obj)
    if left_obj and right_obj:
        if left_label and right_label and left_label != right_label:
            return f'{left_label} → {right_label}'
        return right_label or left_label
    return right_label or left_label


def object_comment_cell_hint(left_obj: ObjectInfo | None, right_obj: ObjectInfo | None) -> str:
    """コメント/メモの元セルを表示する。

    Worksheet.Comments から逆引きできた場合だけ表示する。
    変更時に左右で異なる場合は「A側 → B側」形式で出す。
    """
    left_cell = getattr(left_obj, 'comment_cell', '') if left_obj else ''
    right_cell = getattr(right_obj, 'comment_cell', '') if right_obj else ''
    if left_obj and right_obj:
        if left_cell and right_cell and left_cell != right_cell:
            return f'{left_cell} → {right_cell}'
        return right_cell or left_cell
    return right_cell or left_cell


def object_comment_text_preview(left_obj: ObjectInfo | None, right_obj: ObjectInfo | None) -> str:
    """コメント/メモ本文の先頭を表示する。"""
    right_text = getattr(right_obj, 'comment_text_preview', '') if right_obj else ''
    left_text = getattr(left_obj, 'comment_text_preview', '') if left_obj else ''
    return right_text or left_text


def compare_workbook_objects(left_snap: WorkbookSnapshot, right_snap: WorkbookSnapshot, object_diff_mode: str = 'full') -> list[dict[str, Any]]:
    """
    Obj詳細を比較し、機能差と環境依存レイアウト差を分離する。

    機能差（合否対象）:
      - Objectの追加 / 削除
      - Objectの種類 / 名前の変化（identity差のため追加+削除として表現）
      - 表示文字 / マクロ割当の変更

    環境依存レイアウト差（合否対象外）:
      - Left / Top / Width / Height だけの変更

    レイアウト差はHTMLへ記録するが、binary-only判定や手動確認対象には
    影響させない。機能差とレイアウト差が同じObjectで同時に発生した場合は、
    安全側で機能差として扱う。
    """
    out: list[dict[str, Any]] = []
    for sheet_name in sorted(set(left_snap.objects_by_sheet) | set(right_snap.objects_by_sheet)):
        left_items = {object_identity(x): x for x in left_snap.objects_by_sheet.get(sheet_name, [])}
        right_items = {object_identity(x): x for x in right_snap.objects_by_sheet.get(sheet_name, [])}
        rows = []
        add_count = del_count = chg_count = 0
        functional_change_count = 0
        layout_environment_change_count = 0

        for key in sorted(set(left_items) | set(right_items), key=lambda x: (x[1], x[2], x[0])):
            l = left_items.get(key)
            r = right_items.get(key)
            detail_lines: list[str] = []
            diff_class = 'functional'

            if l and not r:
                status = 'del'
                del_count += 1
                obj = l
                if obj.text:
                    detail_lines.append(existing_line('表示文字', obj.text))
                if obj.on_action:
                    detail_lines.append(existing_line('マクロ割当', obj.on_action))
                detail_lines.append(f'位置: 左 {short_number(obj.left)} / 上 {short_number(obj.top)}')
                detail_lines.append(f'サイズ: 幅 {short_number(obj.width)} / 高さ {short_number(obj.height)}')
            elif not l and r:
                status = 'add'
                add_count += 1
                obj = r
                if obj.text:
                    detail_lines.append(existing_line('表示文字', obj.text))
                if obj.on_action:
                    detail_lines.append(existing_line('マクロ割当', obj.on_action))
                detail_lines.append(f'位置: 左 {short_number(obj.left)} / 上 {short_number(obj.top)}')
                detail_lines.append(f'サイズ: 幅 {short_number(obj.width)} / 高さ {short_number(obj.height)}')
            elif l and r:
                if is_excel_object_add_delete_only(object_diff_mode):
                    continue
                status = 'chg'
                obj = r
                functional_lines: list[str] = []
                layout_lines: list[str] = []

                if l.text != r.text:
                    functional_lines.append(changed_line('表示文字', l.text, r.text))
                if l.on_action != r.on_action:
                    functional_lines.append(changed_line('マクロ割当', l.on_action, r.on_action))
                if l.left != r.left:
                    layout_lines.append(f'左位置: {short_number(l.left)} → {short_number(r.left)}')
                if l.top != r.top:
                    layout_lines.append(f'上位置: {short_number(l.top)} → {short_number(r.top)}')
                if l.width != r.width:
                    layout_lines.append(f'幅: {short_number(l.width)} → {short_number(r.width)}')
                if l.height != r.height:
                    layout_lines.append(f'高さ: {short_number(l.height)} → {short_number(r.height)}')

                if not functional_lines and not layout_lines:
                    continue

                detail_lines.extend(functional_lines)
                detail_lines.extend(layout_lines)
                chg_count += 1

                if functional_lines:
                    # 機能差とレイアウト差が同時にある場合も、安全側で機能差。
                    functional_change_count += 1
                    diff_class = 'functional'
                else:
                    layout_environment_change_count += 1
                    diff_class = 'layout_environment'
            else:
                continue

            rows.append({
                'status': status,
                'diff_class': (
                    '機能差（合否対象）'
                    if diff_class == 'functional'
                    else '環境依存レイアウト差（合否対象外）'
                ),
                'diff_class_code': diff_class,
                'source': obj.source,
                'obj_type': obj.obj_type,
                'name': obj.name,
                'comment_cell': object_comment_cell_hint(l, r),
                'comment_text_preview': object_comment_text_preview(l, r),
                'position': object_position_hint(l, r),
                'detail': detail_lines,
            })

        if rows:
            out.append({
                'sheet_name': sheet_name,
                'rows': rows,
                'add_count': add_count,
                'del_count': del_count,
                'chg_count': chg_count,
                'functional_change_count': functional_change_count,
                'layout_environment_change_count': layout_environment_change_count,
            })
    return out


def summarize_object_diff_classes(diffs: list[dict[str, Any]]) -> dict[str, int]:
    """Object差分HTMLと機械判定で共用する分類別件数を返す。"""
    return {
        'functional_add': sum(int(x.get('add_count', 0) or 0) for x in diffs),
        'functional_delete': sum(int(x.get('del_count', 0) or 0) for x in diffs),
        'functional_change': sum(int(x.get('functional_change_count', 0) or 0) for x in diffs),
        'layout_environment_change': sum(int(x.get('layout_environment_change_count', 0) or 0) for x in diffs),
    }

def render_sheet_sections(diffs: list[dict[str, Any]], headers: list[tuple[str, str]], max_rows_per_sheet: int) -> str:
    if not diffs:
        return '<div class="card"><div class="ok">差分はありません。</div></div>'

    nav = ' '.join(
        f'<a href="#sheet-{html.escape(d["sheet_name"])}">{html.escape(d["sheet_name"])}</a>'
        for d in diffs
    )
    parts = [f'<div class="card sheet-nav"><div style="font-weight:700;margin-bottom:8px;">シート移動</div>{nav}</div>']

    for diff in diffs:
        total_rows = len(diff['rows'])
        shown_rows = diff['rows'][:max_rows_per_sheet]
        extra_note = '<div class="small">件数が多いため先頭のみ表示しています。</div>' if total_rows > max_rows_per_sheet else ''

        badges: list[str] = []
        if diff['add_count']:
            badges.append(f'<span class="badge add">追加 {diff["add_count"]}</span>')
        if diff['del_count']:
            badges.append(f'<span class="badge del">削除 {diff["del_count"]}</span>')
        if diff['chg_count']:
            badges.append(f'<span class="badge chg">変更 {diff["chg_count"]}</span>')
        functional_change_count = int(diff.get('functional_change_count', 0) or 0)
        layout_environment_change_count = int(diff.get('layout_environment_change_count', 0) or 0)
        if functional_change_count:
            badges.append(f'<span class="badge del">機能変更 {functional_change_count}</span>')
        if layout_environment_change_count:
            badges.append(
                f'<span class="badge eq">環境依存レイアウト差 {layout_environment_change_count}（合否対象外）</span>'
            )
        badges.append(f'<span class="badge eq">表示 {len(shown_rows)} / 全 {total_rows}</span>')

        parts.append(
            f'<div class="card" id="sheet-{html.escape(diff["sheet_name"])}">'
            f'<div style="font-size:18px;font-weight:700;margin-bottom:8px;">Sheet: {html.escape(diff["sheet_name"])}</div>'
            f'<div style="margin-bottom:10px;">{"".join(badges)}</div>'
            + extra_note
            + '<table><thead><tr>'
            + ''.join(f'<th>{html.escape(h)}</th>' for _, h in headers)
            + '</tr></thead><tbody>'
        )

        for row in shown_rows:
            label = {'add': '追加', 'del': '削除', 'chg': '変更'}[row['status']]
            tr = [f'<td>{label}</td>']
            for key, _ in headers[1:]:
                value = row.get(key, '')
                if isinstance(value, list):
                    cell_html = '<br>'.join(html.escape(str(v)) for v in value)
                else:
                    cell_html = html.escape(str(value))
                tr.append(f'<td class="mono">{cell_html}</td>')
            parts.append(f'<tr class="{row["status"]}">' + ''.join(tr) + '</tr>')

        parts.append('</tbody></table></div>')

    return '\n'.join(parts)

def write_excel_category_html(
    title_prefix: str,
    output_html: Path,
    left: Path,
    right: Path,
    diffs: list[dict[str, Any]],
    notes: list[str],
    headers: list[tuple[str, str]],
    max_rows_per_sheet: int,
    *,
    left_label: str = 'LEFT',
    right_label: str = 'RIGHT',
) -> None:
    total_add = sum(x['add_count'] for x in diffs)
    total_del = sum(x['del_count'] for x in diffs)
    total_chg = sum(x['chg_count'] for x in diffs)
    note_html = '<br>'.join(html.escape(x) for x in notes) if notes else '-'

    object_summary_html = ''
    object_machine_marker = ''
    is_object_category = title_prefix.startswith('Excel Obj')
    if is_object_category:
        obj_summary = summarize_object_diff_classes(diffs)
        object_machine_marker = (
            '<!-- OBJECT_DIFF_SUMMARY '
            f'functional_add={obj_summary["functional_add"]} '
            f'functional_delete={obj_summary["functional_delete"]} '
            f'functional_change={obj_summary["functional_change"]} '
            f'layout_environment_change={obj_summary["layout_environment_change"]} -->'
        )
        object_summary_html = (
            '<div class="label">Object判定サマリ</div>'
            '<div>'
            f'<span class="badge add">機能追加 {obj_summary["functional_add"]}</span>'
            f'<span class="badge del">機能削除 {obj_summary["functional_delete"]}</span>'
            f'<span class="badge chg">機能変更 {obj_summary["functional_change"]}</span>'
            f'<span class="badge eq">環境依存レイアウト差 {obj_summary["layout_environment_change"]}（合否対象外）</span>'
            '</div>'
        )

    body = [
        object_machine_marker,
        '<div class="card"><div class="summary-grid">',
        f'<div class="label">比較形式</div><div>{html.escape(title_prefix)}</div>',
        f'<div class="label">比較元</div><div><b>{html.escape(left_label)}</b><br><span class="mono">{html.escape(str(left))}</span></div>',
        f'<div class="label">比較先</div><div><b>{html.escape(right_label)}</b><br><span class="mono">{html.escape(str(right))}</span></div>',
        '<div class="label">変更サマリ</div>',
        f'<div><span class="badge add">追加 {total_add}</span>'
        f'<span class="badge del">削除 {total_del}</span>'
        f'<span class="badge chg">変更 {total_chg}</span></div>',
        object_summary_html,
        f'<div class="label">補足</div><div>{note_html}</div>',
        '</div></div>',
        render_sheet_sections(diffs, headers, max_rows_per_sheet),
    ]
    write_html(output_html, f'{title_prefix}: {left.name} vs {right.name}', '\n'.join(body))

def write_excel_review_required_htmls(
    *,
    rel_path: str,
    output_dir: Path,
    d_path: Path,
    merge_rows: list[dict[str, str]],
) -> tuple[Path, Path, int, int]:
    """
    Excel Phase 1で「確認必要」と判定したセル属性だけを表示するHTMLを生成する。
    全差分HTMLは従来どおり保持し、お客様向け初期表示はこちらを使用する。
    """
    value_props = {'値・数式'}
    format_props = {'塗り', '罫線', '表示形式', 'フォント'}

    review_rows = [r for r in merge_rows if str(r.get('needs_review', '')).strip() == '1']
    auto_count = sum(
        1 for r in merge_rows
        if str(r.get('result', '')).strip() in {'Dへ反映', 'Cに既に反映済み'}
    )
    skipped_count = sum(
        1 for r in merge_rows
        if str(r.get('result', '')).strip() == '反映なし'
    )

    def to_diffs(allowed_props: set[str]) -> tuple[list[dict[str, Any]], int]:
        by_sheet: dict[str, list[dict[str, Any]]] = {}
        for row in review_rows:
            prop = str(row.get('property', '')).strip()
            if prop not in allowed_props:
                continue
            sheet = str(row.get('sheet', '')).strip() or '(シート不明)'
            by_sheet.setdefault(sheet, []).append({
                'status': 'chg',
                'coord': str(row.get('cell', '')),
                'property': prop,
                'b_value': str(row.get('b_value', '')),
                'c_value': str(row.get('c_value', '')),
                'd_value': str(row.get('d_value', '')),
                'reason': str(row.get('reason', '')),
            })

        diffs: list[dict[str, Any]] = []
        total = 0
        for sheet in sorted(by_sheet):
            rows = sorted(by_sheet[sheet], key=lambda r: coord_sort_key(r.get('coord', '')))
            total += len(rows)
            diffs.append({
                'sheet_name': sheet,
                'rows': rows,
                'add_count': 0,
                'del_count': 0,
                'chg_count': len(rows),
            })
        return diffs, total

    values_diffs, values_count = to_diffs(value_props)
    formats_diffs, formats_count = to_diffs(format_props)

    notes = [
        '【要確認タブの見方】このタブは、左側の A vs B / A vs C / B vs C の比較ペア選択とは独立した「マージ確認用」の表示です。',
        'B お客様特注（変更候補） / C 最新標準（現状） / 生成D（現在値）の3者を並べて表示します。',
        'この画面は、お客様の確認が必要な競合箇所のみを表示しています。',
        '競合箇所は、B側の内容を生成Dへ一旦反映済みです。B/Cのどちらを採用するか確認してください。',
        f'自動反映済み・既反映: {auto_count}件 / モードにより反映なし: {skipped_count}件',
        'A vs B / A vs C / B vs C の比較ペアごとの全差分を確認する場合は「全差分」タブを使用してください。',
    ]

    values_path = output_dir / 'review_required_values.html'
    formats_path = output_dir / 'review_required_formats.html'

    write_excel_category_html(
        '要確認：値・数式（マージ確認：B/C/生成D）',
        values_path,
        Path(rel_path),
        d_path,
        values_diffs,
        notes,
        headers=[
            ('status', '状態'),
            ('coord', 'セル'),
            ('property', '属性'),
            ('b_value', 'B お客様特注（変更候補）'),
            ('c_value', 'C 最新標準（現状）'),
            ('d_value', '生成D（現在値）'),
            ('reason', '確認理由'),
        ],
        max_rows_per_sheet=300,
        left_label='B お客様特注（変更候補）',
        right_label='生成D（現在値）',
    )

    write_excel_category_html(
        '要確認：書式（マージ確認：B/C/生成D）',
        formats_path,
        Path(rel_path),
        d_path,
        formats_diffs,
        notes,
        headers=[
            ('status', '状態'),
            ('coord', 'セル'),
            ('property', '属性'),
            ('b_value', 'B お客様特注（変更候補）'),
            ('c_value', 'C 最新標準（現状）'),
            ('d_value', '生成D（現在値）'),
            ('reason', '確認理由'),
        ],
        max_rows_per_sheet=300,
        left_label='B お客様特注（変更候補）',
        right_label='生成D（現在値）',
    )

    return values_path, formats_path, values_count, formats_count


def build_excel_diff_htmls(
    left: Path,
    right: Path,
    out_html: Path,
    extract_objects: bool,
    max_rows_per_sheet: int,
    excel_vba_diff_mode: str = 'export_text',
    excel_object_diff_mode: str = 'full',
    winmerge_exe: str = '',
    winmerge_ini: Optional[Path] = None,
    left_label: str = '比較元',
    right_label: str = '比較先',
) -> DiffSummary:
    values_html, formats_html, objects_html = derive_output_paths(out_html)

    notes = [
        'Excel 比較は WinMerge を主、セル差分は workbook snapshot を使って補助表示します。',
        'objects_html は COM 抽出を有効にした場合、ボタン位置や OnAction を表示します。',
        f'VBA コード差分モード: {excel_vba_diff_mode}',
    ]

    # ここで .xls を早期 return しない
    object_diff_mode = normalize_excel_object_diff_mode(excel_object_diff_mode)
    left_snap = snapshot_workbook(left, extract_objects=extract_objects, object_diff_mode=object_diff_mode)
    right_snap = snapshot_workbook(right, extract_objects=extract_objects, object_diff_mode=object_diff_mode)

    value_diffs = compare_workbook_values(left_snap, right_snap)
    format_diffs = compare_workbook_formats(left_snap, right_snap)
    object_diffs = compare_workbook_objects(left_snap, right_snap, object_diff_mode=object_diff_mode) if extract_objects else []

    shared_notes = filter_display_notes(left_snap.notes + right_snap.notes + notes)
    shared_notes.append('変更がある項目のみ表示しています。')
    value_format_notes = filter_value_format_display_notes(left_snap.notes + right_snap.notes + notes)

    write_excel_category_html(
        'Excel 値・数式詳細',
        values_html,
        left,
        right,
        value_diffs,
        value_format_notes,
        headers=[
            ('status', '状態'),
            ('coord', 'セル'),
            ('detail', f'変更内容（{left_label} → {right_label}）'),
        ],
        max_rows_per_sheet=max_rows_per_sheet,
        left_label=left_label,
        right_label=right_label,
    )

    write_excel_category_html(
        'Excel 書式詳細',
        formats_html,
        left,
        right,
        format_diffs,
        value_format_notes,
        headers=[
            ('status', '状態'),
            ('coord', 'セル'),
            ('detail', f'変更内容（{left_label} → {right_label}）'),
        ],
        max_rows_per_sheet=max_rows_per_sheet,
        left_label=left_label,
        right_label=right_label,
    )

    object_note = 'COM object extraction は無効です。Object差分は検出対象外です。'
    if extract_objects:
        if object_diff_mode == 'add_delete_only':
            object_note = 'COM object extraction を有効化しています。ただし高速化のため、Objectの追加/削除のみ表示し、位置・サイズ・表示文字等の変更差分は確認対象外です。'
        else:
            object_note = 'COM object extraction を有効化しています。Buttons / Shapes / OLEObjects / ChartObjects の差分を表示します。Objectの追加・削除・種類・名前・表示文字・マクロ割当は機能差として合否対象にします。Left / Top / Width / Height だけの変更はPC・Excel環境依存のレイアウト差として記録しますが、合否判定から除外します。Obj詳細の「コメント元セル」はWorksheet.Commentsから取得できた場合のみ表示します。「コメント本文先頭」はコメント内容の先頭部分を確認用に表示します。'

    write_excel_category_html(
        'Excel Obj詳細',
        objects_html,
        left,
        right,
        object_diffs,
        shared_notes + [object_note],
        headers=[
            ('status', '状態'),
            ('diff_class', '判定区分'),
            ('source', '取得元'),
            ('obj_type', '種別'),
            ('name', '名前'),
            ('comment_cell', 'コメント元セル'),
            ('comment_text_preview', 'コメント本文先頭'),
            ('detail', f'変更内容（{left_label} → {right_label}）'),
        ],
        max_rows_per_sheet=max_rows_per_sheet,
        left_label=left_label,
        right_label=right_label,
    )

    vba_index_html, vba_notes = build_excel_vba_diff_html(
        left,
        right,
        out_html,
        mode=excel_vba_diff_mode,
        winmerge_exe=winmerge_exe,
        winmerge_ini=winmerge_ini,
    )

    html_paths = [values_html, formats_html, objects_html] + ([vba_index_html] if vba_index_html else [])
    return DiffSummary('excel', left, right, html_paths, shared_notes + vba_notes)

def _existing_file_size(path: Optional[Path]) -> int:
    """存在する通常ファイルのサイズを返す。取得不能・未存在は0。"""
    if path is None:
        return 0
    try:
        return path.stat().st_size if path.is_file() else 0
    except OSError:
        return 0


def _classify_winmerge_executable(winmerge_exe: str) -> tuple[str, str]:
    """WinMerge設定を valid / invalid / blank に分類する。

    戻り値:
        (status, configured_path)

    status:
        valid   : 設定があり、通常ファイルとして存在する
        invalid : 設定はあるが、指定先を通常ファイルとして確認できない
        blank   : 設定が空白
    """
    configured = str(winmerge_exe or '').strip()
    if not configured:
        return 'blank', ''

    try:
        if Path(configured).is_file():
            return 'valid', configured
    except OSError:
        pass

    return 'invalid', configured


def _winmerge_executable_available(winmerge_exe: str) -> bool:
    """WinMerge実行ファイルとして指定されたパスが使用可能かを確認する。"""
    status, _ = _classify_winmerge_executable(winmerge_exe)
    return status == 'valid'


def _print_text_pair_winmerge_preflight(
    *,
    text_report_engine: str,
    winmerge_exe: str,
    pair_html_enabled: bool,
) -> None:
    """pair HTML開始前に、WinMerge設定状態とauto時の動作をログへ出す。

    GUIダイアログではなくmainの事前ログである。no-console版でもGUIが
    標準出力を表示・保存する構成なら、実行開始前の警告として確認できる。
    """
    if not pair_html_enabled:
        print(
            '[TEXT-PAIR-PREFLIGHT] pair_html_enabled=false '
            'action=no_pair_html_engine_selection',
            flush=True,
        )
        return

    status, configured = _classify_winmerge_executable(winmerge_exe)

    if text_report_engine == 'internal_html':
        print(
            '[TEXT-PAIR-PREFLIGHT] requested=internal_html '
            'action=python_all_sizes warning=large_files_may_take_a_long_time',
            flush=True,
        )
        return

    if text_report_engine == 'winmerge':
        if status == 'valid':
            print(
                f'[TEXT-PAIR-PREFLIGHT] requested=winmerge winmerge_status=valid '
                f'configured_path={configured} action=winmerge_all_sizes',
                flush=True,
            )
        elif status == 'blank':
            print(
                '[TEXT-PAIR-PREFLIGHT-WARNING] requested=winmerge '
                'winmerge_status=blank action=winmerge_requested_but_not_configured',
                flush=True,
            )
        else:
            print(
                f'[TEXT-PAIR-PREFLIGHT-WARNING] requested=winmerge '
                f'winmerge_status=invalid configured_path={configured} '
                'action=winmerge_requested_but_path_invalid',
                flush=True,
            )
        return

    # auto
    if status == 'valid':
        print(
            f'[TEXT-PAIR-PREFLIGHT] requested=auto winmerge_status=valid '
            f'configured_path={configured} '
            f'action=auto_switch_python_below_{TEXT_PAIR_WINMERGE_THRESHOLD_BYTES}_bytes_'
            'winmerge_at_or_above_threshold',
            flush=True,
        )
    elif status == 'invalid':
        print(
            f'[TEXT-PAIR-PREFLIGHT-WARNING] requested=auto winmerge_status=invalid '
            f'configured_path={configured} action=python_all_sizes '
            'warning=しきい値以上のテキストでもPython内部HTMLを使用するため、'
            'ファイル内容によっては非常に長い時間がかかる可能性があります。',
            flush=True,
        )
    else:
        print(
            '[TEXT-PAIR-PREFLIGHT-WARNING] requested=auto winmerge_status=blank '
            'action=python_all_sizes '
            'warning=しきい値以上のテキストでもPython内部HTMLを使用するため、'
            'ファイル内容によっては非常に長い時間がかかる可能性があります。',
            flush=True,
        )


def _select_text_pair_engine_for_logical_file(
    *,
    a: Optional[Path],
    b: Optional[Path],
    c: Optional[Path],
    requested_engine: str,
    winmerge_exe: str,
) -> tuple[str, int, str]:
    """論理ファイル単位でテキストpair HTML生成方式を決める。

    戻り値:
        (effective_engine, max_abc_size, reason)

    requested_engine:
        internal_html : サイズに関係なくPython内部HTML
        winmerge      : サイズに関係なくWinMerge（従来の明示指定）
        auto          : WinMerge設定状態とA/B/C最大サイズで自動切替

    autoの仕様:
        WinMergeパスが正常:
            設定しきい値未満 -> internal_html
            設定しきい値以上 -> winmerge
        WinMergeパスが空白または不正:
            サイズに関係なく internal_html
    """
    max_size = max(
        _existing_file_size(a),
        _existing_file_size(b),
        _existing_file_size(c),
    )

    if requested_engine == 'internal_html':
        return 'internal_html', max_size, 'explicit_internal_html'

    if requested_engine == 'winmerge':
        return 'winmerge', max_size, 'explicit_winmerge'

    winmerge_status, _ = _classify_winmerge_executable(winmerge_exe)

    if winmerge_status == 'blank':
        return 'internal_html', max_size, 'winmerge_path_blank_python_all_sizes'

    if winmerge_status == 'invalid':
        return 'internal_html', max_size, 'winmerge_path_invalid_python_all_sizes'

    if max_size < TEXT_PAIR_WINMERGE_THRESHOLD_BYTES:
        return 'internal_html', max_size, 'valid_winmerge_but_max_abc_size_below_threshold'

    return 'winmerge', max_size, 'valid_winmerge_and_max_abc_size_at_least_threshold'

def emit_all_pair_reports(
    rel: str,
    report_dir: Path,
    a: Optional[Path],
    b: Optional[Path],
    c: Optional[Path],
    compare_as: str,
    extract_objects: bool,
    max_rows_per_sheet: int,
    text_report_engine: str,
    winmerge_exe: str,
    winmerge_ini: Optional[Path],
    excel_vba_diff_mode: str,
    excel_object_diff_mode: str = 'full',
) -> dict[str, bool]:
    """
    A-B / A-C / B-C の3種類の pair diff を生成する。

    text + auto の場合、WinMergeパスが正常なら論理ファイル単位で
    A/B/Cの最大サイズを確認し、設定しきい値未満はPython内部HTML、
    設定しきい値以上はWinMergeへ自動切替する。WinMergeパスが空白または
    不正な場合は、サイズに関係なくPython内部HTMLを使用する。

    戻り値:
      {
        'a_vs_b': True/False,
        'a_vs_c': True/False,
        'b_vs_c': True/False,
      }
    """
    result = {'a_vs_b': False, 'a_vs_c': False, 'b_vs_c': False}
    pair_dir = report_dir / '_runtime_temp' / 'pair_diffs' / safe_html_stem(rel)

    effective_text_engine = text_report_engine
    max_abc_size = 0
    engine_reason = 'not_text'
    if compare_as == 'text':
        effective_text_engine, max_abc_size, engine_reason = _select_text_pair_engine_for_logical_file(
            a=a,
            b=b,
            c=c,
            requested_engine=text_report_engine,
            winmerge_exe=winmerge_exe,
        )
        winmerge_status, configured_winmerge_path = _classify_winmerge_executable(winmerge_exe)
        print(
            f'[TEXT-PAIR-ENGINE] rel={rel} requested={text_report_engine} '
            f'effective={effective_text_engine} winmerge_status={winmerge_status} '
            f'max_abc_size={max_abc_size} threshold={TEXT_PAIR_WINMERGE_THRESHOLD_BYTES} '
            f'reason={engine_reason}',
            flush=True,
        )
        if (
            text_report_engine == 'auto'
            and effective_text_engine == 'internal_html'
            and max_abc_size >= TEXT_PAIR_WINMERGE_THRESHOLD_BYTES
            and winmerge_status in {'blank', 'invalid'}
        ):
            configured_part = (
                f' configured_path={configured_winmerge_path}'
                if configured_winmerge_path
                else ''
            )
            print(
                f'[TEXT-PAIR-LARGE-INTERNAL-WARNING] rel={rel} '
                f'winmerge_status={winmerge_status}{configured_part} '
                f'max_abc_size={max_abc_size} '
                'action=use_internal_html warning=processing_may_take_a_long_time',
                flush=True,
            )

    pairs = [
        ('a_vs_b', a, b, 'A 旧標準', 'B お客様特注'),
        ('a_vs_c', a, c, 'A 旧標準', 'C 最新標準'),
        ('b_vs_c', b, c, 'B お客様特注', 'C 最新標準'),
    ]

    for label, left, right, left_label, right_label in pairs:
        if not (left and right and left.exists() and right.exists()):
            continue

        out_html = pair_dir / f'{label}.html'


        generate_pair_diff_reports(
            left, right, out_html,
            compare_as=compare_as,
            extract_objects=extract_objects,
            max_rows_per_sheet=max_rows_per_sheet,
            text_report_engine=effective_text_engine,
            winmerge_exe=winmerge_exe,
            winmerge_ini=winmerge_ini,
            excel_vba_diff_mode=excel_vba_diff_mode,
            excel_object_diff_mode=excel_object_diff_mode,
            left_label=left_label,
            right_label=right_label,
        )
        result[label] = True

    return result


def generate_pair_diff_reports(
    left: Path,
    right: Path,
    out_base: Path,
    compare_as: str,
    extract_objects: bool,
    max_rows_per_sheet: int,
    *,
    text_report_engine: str = 'auto',
    winmerge_exe: str = '',
    winmerge_ini: Optional[Path] = None,
    excel_vba_diff_mode: str = 'export_text',
    excel_object_diff_mode: str = 'full',
    left_label: str = '比較元',
    right_label: str = '比較先',
) -> list[Path]:
    ensure_parent(out_base)

    # Step1中の二重安全ガード。
    # main側でスキップするが、将来別経路からこの関数が呼ばれても
    # text以外のHTMLを作らないようにする。
    if FORCE_STEP1_TEXT_ONLY and compare_as != 'text':
        return []

    if compare_as == 'excel':
        result = build_excel_diff_htmls(left, right, out_base, extract_objects=extract_objects, max_rows_per_sheet=max_rows_per_sheet, excel_vba_diff_mode=excel_vba_diff_mode, excel_object_diff_mode=excel_object_diff_mode, winmerge_exe=winmerge_exe, winmerge_ini=winmerge_ini, left_label=left_label, right_label=right_label)
    elif compare_as == 'text':
        use_winmerge = text_report_engine == 'winmerge' or (text_report_engine == 'auto' and bool(winmerge_exe))
        if use_winmerge:
            result = build_text_diff_html_via_winmerge(left, right, out_base, winmerge_exe=winmerge_exe, ini=winmerge_ini)
        else:
            result = build_text_diff_html(left, right, out_base)
    else:
        return []
    return result.html_paths


# ============================================================
# Excel binary-only diff classification
# ============================================================

def _excel_html_diff_status(path: Path) -> tuple[str, str]:
    """
    生成済みの値・書式・Obj HTMLから same / diff / unavailable を返す。

    Obj HTMLに新しい OBJECT_DIFF_SUMMARY がある場合は、
    追加・削除・機能変更だけを合否対象にする。Left / Top / Width / Height
    だけの環境依存レイアウト差は、HTMLへ残しつつ same として扱う。
    旧HTMLにはマーカーが無いため、従来どおり変更サマリを厳密判定する。
    """
    if not path.exists():
        return 'unavailable', f'HTMLなし: {path.name}'
    try:
        raw = path.read_text(encoding='utf-8', errors='replace')
        plain = re.sub(r'<[^>]+>', ' ', html.unescape(raw))
        # Obj等の抽出に失敗してサマリが0件となった場合は、差分なしとは判定しない。
        # お客様確認対象から除外できるのは、取得成功かつ機能差分0件の場合だけ。
        lower_plain = plain.lower()
        failure_markers = (
            '取得失敗', '取得不可', '読込失敗', '比較失敗',
            'com object extraction failed', 'com object extraction skipped',
            'オブジェクト取得をスキップ',
        )
        if any(marker.lower() in lower_plain for marker in failure_markers):
            return 'unavailable', f'取得失敗/未実施を検出: {path.name}'

        if path.name.lower().endswith('_objects.html'):
            marker = re.search(
                r'OBJECT_DIFF_SUMMARY\s+'
                r'functional_add=(\d+)\s+'
                r'functional_delete=(\d+)\s+'
                r'functional_change=(\d+)\s+'
                r'layout_environment_change=(\d+)',
                raw,
            )
            if marker:
                f_add, f_del, f_chg, layout_chg = (int(x) for x in marker.groups())
                if f_add or f_del or f_chg:
                    return (
                        'diff',
                        f'{path.name}=機能追加{f_add}/機能削除{f_del}/機能変更{f_chg}'
                        f'/環境依存レイアウト差{layout_chg}',
                    )
                if layout_chg:
                    return (
                        'same',
                        f'{path.name}=機能差なし/環境依存レイアウト差{layout_chg}件は合否対象外',
                    )
                return 'same', f'{path.name}=Object機能差なし'

        m = re.search(r'追加\s*(\d+).*?削除\s*(\d+).*?変更\s*(\d+)', plain, flags=re.DOTALL)
        if not m:
            return 'unavailable', f'変更サマリ判定不可: {path.name}'
        counts = tuple(int(x) for x in m.groups())
        if any(counts):
            return 'diff', f'{path.name}=追加{counts[0]}/削除{counts[1]}/変更{counts[2]}'
        return 'same', f'{path.name}=差分なし'
    except Exception as e:
        return 'unavailable', f'{path.name}=読込失敗({type(e).__name__})'

def _excel_vba_key_for_rel(rel_path: str) -> str:
    key = str(Path(rel_path).with_suffix('')).replace('\\', '__').replace('/', '__')
    key = re.sub(r'[<>:"|?*\x00-\x1f]', '_', key).strip(' .')
    return (key or '_')[:120]


def _collect_vba_full_files(base: Path) -> dict[str, Path]:
    if not base.exists():
        return {}
    allowed = {'.bas', '.cls', '.frm', '.txt'}
    out: dict[str, Path] = {}
    for p in base.rglob('*'):
        if p.is_file() and p.suffix.lower() in allowed:
            out[str(p.relative_to(base)).replace('\\', '/').lower()] = p
    return out


def _excel_vba_pair_status(
    *,
    report_dir: Path,
    rel_path: str,
    left_side: str,
    right_side: str,
    left_path: Optional[Path],
    right_path: Optional[Path],
) -> tuple[str, str]:
    """
    VBA全文抽出ファイルの実内容比較で same / diff / unavailable を返す。
    VBAを持たない両ファイルは same とする。
    """
    if left_path is None or right_path is None:
        return 'unavailable', f'VBA比較不可: {left_side}/{right_side} の一方が存在しない'

    left_has, left_reason = workbook_has_vba_project_fast(left_path)
    right_has, right_reason = workbook_has_vba_project_fast(right_path)
    if left_has is None or right_has is None:
        return 'unavailable', f'VBA有無判定不可: {left_side}={left_reason}, {right_side}={right_reason}'

    if not left_has and not right_has:
        return 'same', f'vba_{left_side}_vs_{right_side}=両側VBAなし'
    if bool(left_has) != bool(right_has):
        return 'diff', f'vba_{left_side}_vs_{right_side}=VBA有無差あり'

    key = _excel_vba_key_for_rel(rel_path)
    root = report_dir / 'excel_vba_extract'
    left_files = _collect_vba_full_files(root / left_side / key)
    right_files = _collect_vba_full_files(root / right_side / key)
    if not left_files and not right_files:
        return 'unavailable', f'vba_{left_side}_vs_{right_side}=全文抽出ファイルなし'

    if set(left_files) != set(right_files):
        return 'diff', f'vba_{left_side}_vs_{right_side}=モジュール追加/削除あり'

    for rel_key in sorted(left_files):
        try:
            if sha256_file(left_files[rel_key]) != sha256_file(right_files[rel_key]):
                return 'diff', f'vba_{left_side}_vs_{right_side}=本文差分あり({rel_key})'
        except Exception as e:
            return 'unavailable', f'vba_{left_side}_vs_{right_side}=比較失敗({type(e).__name__})'
    return 'same', f'vba_{left_side}_vs_{right_side}=全文差分なし'


def classify_excel_binary_only_diff(
    *,
    rel_path: str,
    report_dir: Path,
    pair_dir: Path,
    a_path: Optional[Path],
    b_path: Optional[Path],
    c_path: Optional[Path],
    html_generated: bool,
    objects_enabled: bool,
    vba_enabled: bool = True,
) -> tuple[bool, str]:
    """
    お客様確認対象から除外してよい「内部バイナリ差のみ」を判定する。

    除外条件:
      - 値・数式 / 書式 / Object機能差 / VBA全文を確認できること
      - 存在する全比較ペアで、上記4分類がすべて差分なしであること
      - ObjectのLeft/Top/Width/Heightだけの差は環境依存レイアウト差として許容すること

    取得不可・抽出失敗・Obj未実行の場合は安全側で False を返す。
    """
    if not html_generated:
        return False, 'binary_only判定不可: HTML詳細未生成'
    if not objects_enabled:
        return False, 'binary_only判定不可: Obj抽出未実行'
    if not vba_enabled:
        return False, 'binary_only判定不可: VBA差分確認OFF'

    pairs = [
        ('a_vs_b', 'a', 'b', a_path, b_path),
        ('a_vs_c', 'a', 'c', a_path, c_path),
        ('b_vs_c', 'b', 'c', b_path, c_path),
    ]
    checked: list[str] = []

    for pair_name, left_side, right_side, left_path, right_path in pairs:
        if left_path is None or right_path is None or not left_path.exists() or not right_path.exists():
            continue

        for suffix, label in (('_values.html', '値・数式'), ('_formats.html', '書式'), ('_objects.html', 'Obj')):
            status, detail = _excel_html_diff_status(pair_dir / f'{pair_name}{suffix}')
            checked.append(f'{pair_name}/{label}:{status}')
            if status != 'same':
                return False, f'binary_only対象外: {detail}'

        vba_status, vba_detail = _excel_vba_pair_status(
            report_dir=report_dir,
            rel_path=rel_path,
            left_side=left_side,
            right_side=right_side,
            left_path=left_path,
            right_path=right_path,
        )
        checked.append(f'{pair_name}/VBA:{vba_status}')
        if vba_status != 'same':
            return False, f'binary_only対象外: {vba_detail}'

    if not checked:
        return False, 'binary_only判定不可: 比較ペアなし'
    return True, '値・数式/書式/Object機能/VBA全文の全比較ペアで実質差分なし（Object位置・寸法のみは環境差として除外）: ' + ', '.join(checked)


def create_excel_input_snapshot(
    *,
    rel_path: str,
    report_dir: Path,
    a_path: Optional[Path],
    b_path: Optional[Path],
    c_path: Optional[Path],
) -> tuple[Optional[Path], Optional[Path], Optional[Path]]:
    """
    Excel COM / VBA抽出 / Obj抽出 / HTML比較が入力元A/B/Cを直接開かないよう、
    実行開始時点のExcel入力を report_dir 配下へコピーする。

    特に旧形式 .xls は、確認目的でExcel COMから開いた場合でも、
    保存形式内部の状態が変わり得るため、原本保護を優先する。
    """
    snapshot_root = report_dir / '_runtime_temp' / 'excel_input_snapshot' / safe_html_stem(rel_path)

    def copy_side(side: str, src: Optional[Path]) -> Optional[Path]:
        if src is None or not src.exists():
            return None
        dst = snapshot_root / side / src.name
        ensure_parent(dst)
        shutil.copy2(src, dst)
        return dst

    snap_a = copy_side('a', a_path)
    snap_b = copy_side('b', b_path)
    snap_c = copy_side('c', c_path)
    return snap_a, snap_b, snap_c


def decide_excel(
    a: Optional[Path],
    b: Optional[Path],
    c: Optional[Path],
    *,
    report_dir: Path,
    rel_path: str,
    extract_objects: bool,
    max_rows_per_sheet: int,
    generate_html: bool,
    excel_vba_diff_mode: str,
    excel_object_diff_mode: str,
    winmerge_exe: str,
    winmerge_ini: Optional[Path],
    merge_mode: str = 'smart',
) -> Decision:
    a_exists = a is not None and a.exists()
    b_exists = b is not None and b.exists()
    c_exists = c is not None and c.exists()
    report_notes: list[str] = []
    safe_rel = safe_html_stem(rel_path)

    def pair_html(name: str, left: Path, right: Path) -> None:
        if not generate_html:
            return
        out_base = report_dir / '_runtime_temp' / 'pair_diffs' / safe_rel / f'{name}.html'
        try:
            generate_pair_diff_reports(
                left, right, out_base,
                compare_as='excel',
                extract_objects=extract_objects,
                max_rows_per_sheet=max_rows_per_sheet,
                text_report_engine='auto',
                winmerge_exe=winmerge_exe,
                winmerge_ini=winmerge_ini,
                excel_vba_diff_mode=excel_vba_diff_mode,
                excel_object_diff_mode=excel_object_diff_mode,
            )
        except Exception as e:
            report_notes.append(f'{name}_html_failed={e}')

    if a_exists and b_exists and c_exists:
        pair_html('a_vs_b', a, b)
        if same_file(a, b):
            return Decision(rel_path, 'keep_c', 'Excel: A と B が同一。A->B 差分なしなので C を維持', '; '.join(report_notes))
        pair_html('a_vs_c', a, c)
        if same_file(a, c):
            if merge_mode == 'c_changed_only':
                return Decision(
                    rel_path,
                    'keep_c',
                    'Excel: C は A と同一。C変更箇所限定モードのため A→B 差分は D へ反映しない',
                    '; '.join(report_notes + ['merge_mode=c_changed_only']),
                )
            return Decision(rel_path, 'apply_b_change_to_c', 'Excel: C は A と同一。B をそのまま D に適用', '; '.join(report_notes))
        pair_html('b_vs_c', b, c)
        if same_file(b, c):
            return Decision(rel_path, 'keep_c', 'Excel: B と C が同一。結果として C を維持', '; '.join(report_notes))
        note = '; '.join(report_notes + [
            'Excel: A/B/C がファイル単位で不一致。セル基本属性は C ベースDへ三方向反映を試行し、'
            '同一属性競合はB側を一旦反映して確認対象にします。Obj/VBA/未対応属性は後続確認対象です。'
        ])
        return Decision(rel_path, 'conflict', 'Excel: A/B/C が競合。セル基本属性の三方向反映を試行', note)

    if a_exists and b_exists and not c_exists:
        pair_html('a_vs_b', a, b)
        if same_file(a, b):
            return Decision(rel_path, 'keep_deleted_in_c', 'Excel: A と B が同一で C に無い。C 側の削除を維持', '; '.join(report_notes))
        note = '; '.join(report_notes + ['Excel: C に存在しないため自動復元せず conflict にしています。'])
        return Decision(rel_path, 'conflict', 'Excel: A->B で変更あり、かつ C では削除されている', note)

    if a_exists and not b_exists and c_exists:
        pair_html('a_vs_c', a, c)
        return Decision(rel_path, 'delete_in_d', 'Excel: A->B で削除されたとみなし、C ベースの D から削除', '; '.join(report_notes))

    if not a_exists and b_exists and c_exists:
        pair_html('b_vs_c', b, c)
        if same_file(b, c):
            return Decision(rel_path, 'keep_c', 'Excel: A には無いが B/C で同一。C を維持', '; '.join(report_notes))
        return Decision(rel_path, 'conflict', 'Excel: A には無く B/C 両方にあるが内容が異なる', '; '.join(report_notes))

    if not a_exists and b_exists and not c_exists:
        if generate_html:
            pair_html('b_only', b, b)
        return Decision(rel_path, 'add_from_b', 'Excel: A/C に無く B にのみ存在。A->B の追加として D に追加', '; '.join(report_notes))

    if not a_exists and not b_exists and c_exists:
        return Decision(rel_path, 'keep_c', 'Excel: A/B に無く C にのみ存在。C ベースの追加を維持')

    if a_exists and not b_exists and not c_exists:
        return Decision(rel_path, 'keep_deleted_in_c', 'Excel: A にのみ存在。B/C とも削除されているため D に残さない')

    return Decision(rel_path, 'conflict', 'Excel: 未定義パターン', 'unexpected_excel_pattern')


def apply_decision(decision: Decision, rel_path: str, b: Optional[Path], out_d: Path, *, output_rel_path: Optional[str] = None) -> None:
    dst = out_d / normalize_rel_path(output_rel_path or rel_path)

    if decision.action in ('keep_c', 'keep_deleted_in_c', 'conflict', 'skip_non_text', 'skip_excluded'):
        return

    if decision.action == 'apply_b_change_to_c' and b and b.exists():
        ensure_parent(dst)
        # 既存Dがreadonlyの場合に備え、置換前にD側だけ解除する。
        make_modified_d_target_writable(dst, reason='apply_b_change_to_c:before_replace')
        shutil.copy2(b, dst)
        # copy2はB側の属性もコピーするため、置換後にもD側だけ解除する。
        make_modified_d_target_writable(dst, reason='apply_b_change_to_c:after_replace')
        return

    if decision.action == 'delete_in_d':
        if dst.exists():
            make_modified_d_target_writable(dst, reason='delete_in_d')
            dst.unlink()
        return

    if decision.action == 'add_from_b' and b and b.exists():
        ensure_parent(dst)
        shutil.copy2(b, dst)
        # 追加元Bがreadonlyでも、生成Dの追加ファイルは編集可能にする。
        make_modified_d_target_writable(dst, reason='add_from_b')
        return



def apply_excel_decision(decision: Decision, rel_path: str, b: Optional[Path], out_d: Path, *, output_rel_path: Optional[str] = None) -> None:
    apply_decision(decision, rel_path, b, out_d, output_rel_path=output_rel_path)


# ============================================================
# Excel basic three-way merge helpers (Phase 1: xlsx/xlsm cell attributes)
# ============================================================

EXCEL_BASIC_MERGE_PROPS = (
    ('content', '値・数式'),
    ('fill', '塗り'),
    ('border', '罫線'),
    ('number_format', '表示形式'),
    ('font', 'フォント'),
)


def _excel_color_signature(color: Any) -> str:
    if color is None:
        return ''
    try:
        color_type = str(getattr(color, 'type', '') or '')
        value = (
            getattr(color, 'rgb', None)
            or getattr(color, 'indexed', None)
            or getattr(color, 'theme', None)
            or ''
        )
        tint = getattr(color, 'tint', None)
        return f'{color_type}:{value}:{tint}'
    except Exception:
        return str(color)


def _excel_font_signature(cell: Any) -> tuple[Any, ...]:
    f = cell.font
    return (
        f.name, f.sz, bool(f.bold), bool(f.italic), str(f.underline or ''),
        bool(f.strike), _excel_color_signature(f.color),
    )


def _excel_fill_signature(cell: Any) -> tuple[Any, ...]:
    f = cell.fill
    return (
        str(f.fill_type or ''),
        _excel_color_signature(f.fgColor),
        _excel_color_signature(f.bgColor),
    )


def _excel_border_signature(cell: Any) -> tuple[Any, ...]:
    b = cell.border
    def side(s: Any) -> tuple[str, str]:
        return (str(getattr(s, 'style', '') or ''), _excel_color_signature(getattr(s, 'color', None)))
    return (
        side(b.left), side(b.right), side(b.top), side(b.bottom),
        side(b.diagonal), bool(getattr(b, 'diagonalUp', False)), bool(getattr(b, 'diagonalDown', False)),
    )


def _excel_property_signature(cell: Any, prop: str) -> Any:
    if prop == 'content':
        return cell.value
    if prop == 'fill':
        return _excel_fill_signature(cell)
    if prop == 'border':
        return _excel_border_signature(cell)
    if prop == 'number_format':
        return str(cell.number_format or '')
    if prop == 'font':
        return _excel_font_signature(cell)
    raise KeyError(prop)


def _apply_excel_property(dst_cell: Any, source_cell: Any, prop: str) -> None:
    if prop == 'content':
        dst_cell.value = source_cell.value
    elif prop == 'fill':
        dst_cell.fill = copy(source_cell.fill)
    elif prop == 'border':
        dst_cell.border = copy(source_cell.border)
    elif prop == 'number_format':
        dst_cell.number_format = source_cell.number_format
    elif prop == 'font':
        dst_cell.font = copy(source_cell.font)
    else:
        raise KeyError(prop)


def _meaningful_excel_coords(ws: Any) -> set[str]:
    """
    openpyxl がロードした実セルだけを対象にする。
    巨大な max_row/max_column 全域走査を避け、実データのあるセルと
    書式セルのみを三方向比較する。
    """
    coords: set[str] = set()
    try:
        for row_col in ws._cells.keys():  # openpyxl の読込済みセル辞書
            row, col = row_col
            coords.add(ws.cell(row=row, column=col).coordinate)
    except Exception:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None or cell.has_style:
                    coords.add(cell.coordinate)
    return coords


def _human_excel_value(value: Any) -> str:
    if value is None or value == '':
        return '（空欄）'
    return str(value)


def _human_excel_property_value(cell: Any, prop: str) -> str:
    if prop == 'content':
        return _human_excel_value(cell.value)
    if prop == 'fill':
        try:
            color = get_fill_rgb(cell)
            return human_color(color) if color else 'なし'
        except Exception:
            return str(_excel_fill_signature(cell))
    if prop == 'border':
        try:
            return human_border(border_sig(cell))
        except Exception:
            return str(_excel_border_signature(cell))
    if prop == 'number_format':
        return str(cell.number_format or '標準')
    if prop == 'font':
        f = cell.font
        color = _excel_color_signature(f.color)
        attrs = [str(f.name or '')]
        if f.sz:
            attrs.append(f'{f.sz}pt')
        if f.bold:
            attrs.append('太字')
        if f.italic:
            attrs.append('斜体')
        if color:
            attrs.append(color)
        return ' / '.join(x for x in attrs if x) or '標準'
    return ''


def _excel_merge_row(
    *,
    rel_path: str,
    sheet_name: str,
    cell_coord: str,
    prop_label: str,
    a_text: str,
    b_text: str,
    c_text: str,
    d_text: str,
    result: str,
    needs_review: bool,
    reason: str,
) -> dict[str, str]:
    return {
        'rel_path': rel_path,
        'sheet': sheet_name,
        'cell': cell_coord,
        'property': prop_label,
        'a_value': a_text,
        'b_value': b_text,
        'c_value': c_text,
        'd_value': d_text,
        'result': result,
        'needs_review': '1' if needs_review else '0',
        'reason': reason,
    }


# ============================================================
# Excel basic three-way merge helpers for legacy .xls via Excel COM
# ============================================================

# .xls は openpyxl で保存できないため、Excel COM を使用して
# Cコピー済みのDへ値・数式／基本書式を直接書き戻す。
# VBA/Obj/コメント等はこの段階では反映対象外であり、確認画面で扱う。
XL_EDGE_LEFT = 7
XL_EDGE_TOP = 8
XL_EDGE_BOTTOM = 9
XL_EDGE_RIGHT = 10
XL_CALCULATION_MANUAL = -4135
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
EXCEL_COM_BASIC_MAX_CELLS = 2_000_000
# 調査版: .xls で属性候補がこの件数以上のシートは、
# 1属性ずつのCOM反映を行わず「大量差分シート」として記録する。
# 0を指定するとガード無効（Fix16相当の通常反映）。
EXCEL_LARGE_DIFF_SURVEY_THRESHOLD_DEFAULT = 20_000

# Fix25 試験対象:
# Fix24で PageHotrunner の書式4属性が A146:CX221 全体に存在し、
# すべて A=C / Bのみ変更の構造候補と確認された gc03tb.xls のみを対象にする。
# 正式な汎用処理ではなく、一括反映方式の妥当性確認用。
GC03_BULK_FORMAT_TRIAL_REL = 'QIQ/src/tapp/inetcnt/gc03tb.xls'
GC03_BULK_FORMAT_TRIAL_SHEET = 'PageHotrunner'
GC03_BULK_FORMAT_TRIAL_RANGE = 'A146:CX221'
GC03_BULK_FORMAT_TRIAL_EXPECTED_COUNTS = {
    'content': 876,
    'fill': 7752,
    'border': 7752,
    'number_format': 7752,
    'font': 7752,
}
GC03_BULK_FORMAT_TRIAL_STYLE_ATTR_TOTAL = 31_008
GC03_BULK_FORMAT_TRIAL_RANGE_CELL_COUNT = 7_752
GC03_BULK_FORMAT_TRIAL_VERIFY_PROPS = (
    ('fill', '塗り'),
    ('border', '罫線'),
    ('number_format', '表示形式'),
    ('font', 'フォント'),
)
GC03_BULK_FORMAT_TRIAL_SAMPLE_CELLS = (
    'A146', 'H146', 'I146', 'K146', 'AM146', 'AQ146', 'CX221'
)

# Fix27 追加試験対象:
# Fix26調査結果により、単位系ﾃｰﾌﾞﾙ!U1:AD3304 は
# 書式4属性が全て A=C / Bのみ変更の大規模コア範囲候補。
# 範囲外の少数書式候補および競合候補は通常三方向処理へ残す。
UNIT_BULK_FORMAT_TRIAL_REL = 'documents/単位系テーブル.xls'
UNIT_BULK_FORMAT_TRIAL_SHEET = '単位系ﾃｰﾌﾞﾙ'
UNIT_BULK_FORMAT_TRIAL_RANGE = 'U1:AD3304'
UNIT_BULK_FORMAT_TRIAL_EXPECTED_COUNTS = {
    'content': 228,
    'fill': 36876,
    'border': 33102,
    'number_format': 33060,
    'font': 33060,
}
UNIT_BULK_FORMAT_TRIAL_RANGE_CELL_COUNT = 33_040
UNIT_BULK_FORMAT_TRIAL_STYLE_ATTR_TOTAL = 132_160
UNIT_BULK_FORMAT_TRIAL_VERIFY_PROPS = (
    ('fill', '塗り'),
    ('border', '罫線'),
    ('number_format', '表示形式'),
    ('font', 'フォント'),
)
UNIT_BULK_FORMAT_TRIAL_SAMPLE_CELLS = (
    'U1', 'AD1', 'U2', 'AD2', 'U1652', 'AD1652', 'U3304', 'AD3304'
)
# Fix28: xlrd差異候補がこの件数を超える場合、COM全件再確認は行わない。
# Fix27では132,160件すべてをCOM確認し約27分掛かったための安全弁。
UNIT_BULK_FORMAT_COM_RECHECK_LIMIT = 1_000

# Fix29重点確認:
# Fix27 PasteSpecial試験で塗りの実不一致が確認された20セル。
UNIT_BULK_FORMAT_KNOWN_FILL_RISK_CELLS = tuple(
    f'{col}{row}'
    for row in (3216, 3234)
    for col in ('U', 'V', 'W', 'X', 'Y', 'Z', 'AA', 'AB', 'AC', 'AD')
)

# Fix27でフォント不一致サンプルとして表示されたU列セル。
UNIT_BULK_FORMAT_KNOWN_FONT_RISK_CELLS = (
    'U2631', 'U2632', 'U2678', 'U2724', 'U2742', 'U2744', 'U2745',
    'U2746', 'U2749', 'U2750', 'U2751', 'U2758', 'U2763', 'U2764',
    'U2765', 'U2766', 'U2767', 'U2768', 'U2769', 'U2770',
)

UNIT_BULK_FORMAT_TARGETED_CHECK_CELLS = tuple(dict.fromkeys(
    UNIT_BULK_FORMAT_TRIAL_SAMPLE_CELLS
    + UNIT_BULK_FORMAT_KNOWN_FILL_RISK_CELLS
    + UNIT_BULK_FORMAT_KNOWN_FONT_RISK_CELLS
))

# Fix31 追加試験対象:
# メッセージ表では、競合候補は主に12176～12192行に集中し、
# その直後の A12193:AI12918 は追加表ブロック候補として調査された。
# 今回はこの範囲の「書式一括反映の成立可否」だけを確認する。
MESSAGE_BLOCK_TRIAL_REL = 'documents/メッセージ表.xls'
MESSAGE_BLOCK_TRIAL_SHEET = 'Message_Table'
MESSAGE_BLOCK_TRIAL_RANGE = 'A12193:AI12918'
MESSAGE_BLOCK_TRIAL_ROW_START = 12193
MESSAGE_BLOCK_TRIAL_ROW_END = 12918
MESSAGE_BLOCK_TRIAL_COL_START = 1       # A
MESSAGE_BLOCK_TRIAL_COL_END = 35        # AI
MESSAGE_BLOCK_TRIAL_CELL_COUNT = 25_410
MESSAGE_BLOCK_TRIAL_STYLE_ATTR_TOTAL = 101_640
MESSAGE_BLOCK_TRIAL_EXPECTED_TOTAL_COUNTS = {
    'content': 7114,
    'fill': 67691,
    'border': 26073,
    'number_format': 25830,
    'font': 25948,
}
MESSAGE_BLOCK_TRIAL_VERIFY_PROPS = (
    ('fill', '塗り'),
    ('border', '罫線'),
    ('number_format', '表示形式'),
    ('font', 'フォント'),
)
MESSAGE_BLOCK_TRIAL_SAMPLE_CELLS = (
    'A12193', 'AI12193', 'A12194', 'AI12194',
    'D12202', 'Q12347', 'P12458', 'D12885',
    'A12918', 'AI12918',
)
# xlrdが保存後B/Dの差異候補を大量に返した場合、COM全件確認は行わない。
# 単位系テーブルでの約27分再確認を繰り返さないための安全弁。
MESSAGE_BLOCK_COM_RECHECK_LIMIT = 1_000

# Fix32 正式D候補モード:
# 高速パスで処理しきれない差分は調査保留にせず、従前のCOM三方向処理へ流す。
# 処理時間よりも、未反映差分を残さない生成D候補の作成を優先する。
FORMAL_HYBRID_D_CANDIDATE_MODE = True


def _com_scalar_signature(value: Any) -> str:
    try:
        if value is None:
            return ''
        return repr(value)
    except Exception:
        return str(value)


def _com_border_signature(cell: Any) -> tuple[Any, ...]:
    vals: list[Any] = []
    for idx in (XL_EDGE_LEFT, XL_EDGE_TOP, XL_EDGE_BOTTOM, XL_EDGE_RIGHT):
        try:
            border = cell.Borders(idx)
            vals.extend([
                _com_scalar_signature(getattr(border, 'LineStyle', '')),
                _com_scalar_signature(getattr(border, 'Weight', '')),
                _com_scalar_signature(getattr(border, 'Color', '')),
            ])
        except Exception:
            vals.extend(['', '', ''])
    return tuple(vals)


def _com_excel_property_signature(cell: Any, prop: str) -> Any:
    if prop == 'content':
        # Formula は、定数セルでは値を、数式セルでは数式を返すため、
        # 値と数式を同じ属性として比較できる。
        return _com_scalar_signature(getattr(cell, 'Formula', ''))
    if prop == 'fill':
        interior = cell.Interior
        return (
            _com_scalar_signature(getattr(interior, 'Pattern', '')),
            _com_scalar_signature(getattr(interior, 'Color', '')),
            _com_scalar_signature(getattr(interior, 'PatternColor', '')),
        )
    if prop == 'border':
        return _com_border_signature(cell)
    if prop == 'number_format':
        return str(getattr(cell, 'NumberFormat', '') or '')
    if prop == 'font':
        font = cell.Font
        return (
            str(getattr(font, 'Name', '') or ''),
            _com_scalar_signature(getattr(font, 'Size', '')),
            _com_scalar_signature(getattr(font, 'Bold', '')),
            _com_scalar_signature(getattr(font, 'Italic', '')),
            _com_scalar_signature(getattr(font, 'Underline', '')),
            _com_scalar_signature(getattr(font, 'Strikethrough', '')),
            _com_scalar_signature(getattr(font, 'Color', '')),
        )
    raise KeyError(prop)



# ============================================================
# Same-App Backport追加: mixed/rich-text font handling
# ============================================================
# Fix34互換: 文字単位Font比較では ColorIndex も保持する。
_COM_FONT_ATTRS = (
    'Name', 'Size', 'Bold', 'Italic', 'Underline', 'Strikethrough',
    'Color', 'ColorIndex',
)


def _com_font_has_mixed_attr(cell: Any) -> tuple[bool, list[str]]:
    """Excel COM Range.Font が Null(None) を返す混在属性を検出する。"""
    mixed: list[str] = []
    try:
        font = cell.Font
        for attr in _COM_FONT_ATTRS:
            try:
                if getattr(font, attr, None) is None:
                    mixed.append(attr)
            except Exception:
                mixed.append(attr)
    except Exception:
        return False, []
    return bool(mixed), mixed


# Fix33互換: pywin32環境差で Characters / GetCharacters の公開形が異なる。
_COM_CHARACTERS_ACCESS_LOGGED_METHODS: set[str] = set()


def _com_characters_slice(cell: Any, start: int, length: int = 1) -> Any:
    """pywin32 の Range.Characters 呼出し差を吸収する。start は1始まり。"""
    start_i = int(start)
    length_i = int(length)
    if start_i < 1:
        raise ValueError(f'Characters start must be >= 1: {start_i}')
    if length_i < 1:
        raise ValueError(f'Characters length must be >= 1: {length_i}')

    attempts: list[str] = []
    last_error: Optional[Exception] = None
    calls = (
        ('GetCharacters-positional', lambda: getattr(cell, 'GetCharacters')(start_i, length_i)),
        ('GetCharacters-named', lambda: getattr(cell, 'GetCharacters')(Start=start_i, Length=length_i)),
        ('Characters-named', lambda: getattr(cell, 'Characters')(Start=start_i, Length=length_i)),
        ('Characters-positional', lambda: getattr(cell, 'Characters')(start_i, length_i)),
    )
    for method, call in calls:
        try:
            result = call()
            if result is None:
                raise RuntimeError('COM Characters call returned None')
            if method not in _COM_CHARACTERS_ACCESS_LOGGED_METHODS:
                _COM_CHARACTERS_ACCESS_LOGGED_METHODS.add(method)
                print(f'[EXCEL-CHARACTERS-ACCESS-OK] method={method}', flush=True)
            return result
        except Exception as exc:
            last_error = exc
            attempts.append(f'{method}={type(exc).__name__}: {exc}')

    detail = ' | '.join(attempts)
    print(
        f'[EXCEL-CHARACTERS-ACCESS-NG] start={start_i} length={length_i} attempts={detail}',
        flush=True,
    )
    assert last_error is not None
    raise RuntimeError(
        f'Excel Characters access failed: start={start_i} length={length_i}; {detail}'
    ) from last_error


def _com_cell_text_for_character_font(cell: Any) -> str:
    """文字単位Fontコピーの対象文字列。"""
    for attr in ('Value2', 'Value'):
        try:
            value = getattr(cell, attr, None)
            if isinstance(value, str):
                return value
        except Exception:
            pass
    return ''


def _com_single_font_signature(font: Any) -> tuple[Any, ...]:
    return tuple(
        _com_scalar_signature(getattr(font, attr, None))
        for attr in _COM_FONT_ATTRS
    )


def _com_character_font_signature(cell: Any) -> Optional[tuple[tuple[Any, ...], ...]]:
    """混在Font時だけ使用する文字単位Font完全比較signature。"""
    text_value = _com_cell_text_for_character_font(cell)
    if not text_value:
        return tuple()
    sigs: list[tuple[Any, ...]] = []
    try:
        for pos in range(1, len(text_value) + 1):
            char_obj = _com_characters_slice(cell, pos, 1)
            sigs.append(_com_single_font_signature(char_obj.Font))
        return tuple(sigs)
    except Exception:
        return None


def _com_excel_property_matches(expected_cell: Any, actual_cell: Any, prop: str) -> bool:
    """
    通常は集約signature比較。Fontだけは期待側がmixed/rich-textなら
    文字単位Font signature完全一致まで確認する。
    """
    expected_sig = _com_excel_property_signature(expected_cell, prop)
    actual_sig = _com_excel_property_signature(actual_cell, prop)
    if expected_sig == actual_sig:
        return True
    if prop != 'font':
        return False
    mixed, _mixed_attrs = _com_font_has_mixed_attr(expected_cell)
    if not mixed:
        return False
    expected_chars = _com_character_font_signature(expected_cell)
    actual_chars = _com_character_font_signature(actual_cell)
    return (
        expected_chars is not None
        and actual_chars is not None
        and expected_chars == actual_chars
    )


def _com_excel_property_matches_precomputed(
    expected_cell: Any,
    actual_cell: Any,
    prop: str,
    expected_sig: Any,
    actual_sig: Any,
) -> bool:
    """
    既に取得済みのsignatureを再利用して一致判定する。

    通常属性はsignature比較だけで完了し、同じExcel COM値を再取得しない。
    Fontだけはsignature不一致かつ期待側がmixed/rich-textの場合に限り、
    文字単位Font signatureで完全一致を確認する。

    _com_excel_property_matches() と判定意味は同じだが、通常5万件ループでの
    重複COMアクセスを避けるための高速経路。
    """
    if expected_sig == actual_sig:
        return True
    if prop != 'font':
        return False

    mixed, _mixed_attrs = _com_font_has_mixed_attr(expected_cell)
    if not mixed:
        return False

    expected_chars = _com_character_font_signature(expected_cell)
    actual_chars = _com_character_font_signature(actual_cell)
    return (
        expected_chars is not None
        and actual_chars is not None
        and expected_chars == actual_chars
    )


# ============================================================
# Fix35: legacy .xls mixed RichText Font.Name safety probe
# ============================================================
# 実機診断で、アラームテーブル!V2111 は
#   文字単位 Name なし -> 再Open PASS
#   文字単位 Name のみ -> 再Open FAIL
# と切り分けられた。
# 一方、メッセージ表!Q12347 では文字単位Name保持が必要。
#
# そのためFix35では、mixed Name を含む.xls RichTextについて、
# 本番DへNameを書き込む前に「現在のDのSaveCopyAs隔離コピー」で
# 同じ文字単位Font反映を試し、保存後の再Open + 文字単位signature完全一致を
# 確認する。PASS時だけ本番Dへ適用し、FAIL/例外時はNameだけ本番Dへ
# 書かず、他属性を反映してpendingへ落とす。
#
# これにより、V2111型の破損を本番Dへ持ち込まず、Q12347型の安全な
# mixed Name は従来どおり完全反映できることを狙う。
_COM_RICH_TEXT_NAME_PROBE_CACHE: dict[tuple[Any, ...], tuple[bool, str]] = {}


def _com_capture_font_snapshot(cell: Any) -> dict[str, Any]:
    """Range.Font共通値 + 文字単位Font値をPython値へ退避する。"""
    text_value = _com_cell_text_for_character_font(cell)
    whole: dict[str, Any] = {}
    src_font = cell.Font
    for attr in _COM_FONT_ATTRS:
        try:
            whole[attr] = getattr(src_font, attr, None)
        except Exception:
            whole[attr] = None

    chars: list[dict[str, Any]] = []
    for pos in range(1, len(text_value) + 1):
        char_font = _com_characters_slice(cell, pos, 1).Font
        row: dict[str, Any] = {'pos': pos}
        for attr in _COM_FONT_ATTRS:
            try:
                row[attr] = getattr(char_font, attr, None)
            except Exception:
                row[attr] = None
        chars.append(row)
    return {'text': text_value, 'whole': whole, 'chars': chars}


def _com_font_snapshot_signature(snapshot: dict[str, Any]) -> tuple[tuple[Any, ...], ...]:
    return tuple(
        tuple(_com_scalar_signature(row.get(attr, None)) for attr in _COM_FONT_ATTRS)
        for row in snapshot.get('chars', [])
    )


def _com_apply_font_snapshot(
    dst_cell: Any,
    snapshot: dict[str, Any],
    *,
    exclude_attrs: Optional[set[str]] = None,
) -> None:
    """Fix34と同じ順序で、退避済みFont値をDへ反映する。"""
    excluded = exclude_attrs or set()
    whole = snapshot.get('whole', {})
    dst_font = dst_cell.Font

    # セル全体で共通な属性を先に反映。ColorIndexはFix34どおりColorの後。
    for attr in _COM_FONT_ATTRS:
        if attr in excluded:
            continue
        value = whole.get(attr, None)
        if value is not None:
            setattr(dst_font, attr, value)

    for row in snapshot.get('chars', []):
        pos = int(row['pos'])
        dst_char_font = _com_characters_slice(dst_cell, pos, 1).Font
        for attr in _COM_FONT_ATTRS:
            if attr in excluded:
                continue
            value = row.get(attr, None)
            if value is not None:
                setattr(dst_char_font, attr, value)


def _com_rich_text_name_probe_key(
    *,
    context: str,
    snapshot: dict[str, Any],
) -> tuple[Any, ...]:
    rel_key = str(context).split('|', 1)[0]
    whole_sig = tuple(
        _com_scalar_signature(snapshot.get('whole', {}).get(attr, None))
        for attr in _COM_FONT_ATTRS
    )
    return (
        rel_key,
        snapshot.get('text', ''),
        whole_sig,
        _com_font_snapshot_signature(snapshot),
    )


def _probe_mixed_name_on_isolated_xls_copy(
    *,
    live_wb: Any,
    live_d_path: Path,
    sheet_name: str,
    cell_coord: str,
    snapshot: dict[str, Any],
    context: str,
    win32com_client: Any,
) -> tuple[bool, str]:
    """
    本番Dは触らず、SaveCopyAs隔離コピーへFix34相当Font反映を行い、
    保存後に新規Excelインスタンスで再Open + 文字単位signature完全一致を確認する。
    """
    cache_key = _com_rich_text_name_probe_key(context=context, snapshot=snapshot)
    if cache_key in _COM_RICH_TEXT_NAME_PROBE_CACHE:
        safe, note = _COM_RICH_TEXT_NAME_PROBE_CACHE[cache_key]
        print(
            f'[EXCEL-RICH-TEXT-NAME-PROBE-CACHE] context={context} '
            f'result={"PASS" if safe else "FAIL"} note={note}',
            flush=True,
        )
        return safe, note

    enabled = str(os.environ.get('MERGE_RICH_TEXT_NAME_PROBE', '1')).strip().lower()
    if enabled in {'0', 'false', 'no', 'off'}:
        note = 'probe_disabled'
        _COM_RICH_TEXT_NAME_PROBE_CACHE[cache_key] = (False, note)
        return False, note

    keep_probe = str(os.environ.get('MERGE_RICH_TEXT_NAME_PROBE_KEEP', '0')).strip().lower() in {
        '1', 'true', 'yes', 'on'
    }
    probe_dir = Path(tempfile.mkdtemp(prefix='merge_rich_name_probe_'))
    probe_path = probe_dir / f'probe{live_d_path.suffix.lower() or ".xls"}'
    expected_sig = _com_font_snapshot_signature(snapshot)
    app_apply = wb_apply = app_verify = wb_verify = None
    safe = False
    note = ''

    print(
        f'[EXCEL-RICH-TEXT-NAME-PROBE-START] context={context} '
        f'sheet={sheet_name} cell={cell_coord} temp={probe_path}',
        flush=True,
    )

    try:
        live_wb.SaveCopyAs(str(probe_path))

        app_apply = win32com_client.DispatchEx('Excel.Application')
        app_apply.Visible = False
        app_apply.DisplayAlerts = False
        app_apply.EnableEvents = False
        app_apply.AskToUpdateLinks = False
        try:
            app_apply.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        except Exception:
            pass
        try:
            app_apply.Calculation = XL_CALCULATION_MANUAL
        except Exception:
            pass

        wb_apply = app_apply.Workbooks.Open(
            str(probe_path),
            UpdateLinks=0,
            ReadOnly=False,
            AddToMru=False,
            IgnoreReadOnlyRecommended=True,
        )
        ws_apply = _com_worksheet_map(wb_apply)[sheet_name]
        cell_apply = ws_apply.Range(cell_coord)
        _com_apply_font_snapshot(cell_apply, snapshot)
        wb_apply.Save()
        wb_apply.Close(False)
        wb_apply = None
        app_apply.Quit()
        app_apply = None

        # 保存後ファイルを別Excelインスタンスで再Openする。
        app_verify = win32com_client.DispatchEx('Excel.Application')
        app_verify.Visible = False
        app_verify.DisplayAlerts = False
        app_verify.EnableEvents = False
        app_verify.AskToUpdateLinks = False
        try:
            app_verify.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        except Exception:
            pass

        wb_verify = app_verify.Workbooks.Open(
            str(probe_path),
            UpdateLinks=0,
            ReadOnly=True,
            AddToMru=False,
            IgnoreReadOnlyRecommended=True,
        )
        ws_verify = _com_worksheet_map(wb_verify)[sheet_name]
        actual_sig = _com_character_font_signature(ws_verify.Range(cell_coord))
        if actual_sig is None:
            note = 'reopen_ok_but_character_signature_unavailable'
        elif actual_sig != expected_sig:
            mismatch_pos = 0
            for idx, (exp_sig, act_sig) in enumerate(zip(expected_sig, actual_sig), start=1):
                if exp_sig != act_sig:
                    mismatch_pos = idx
                    break
            if not mismatch_pos and len(expected_sig) != len(actual_sig):
                mismatch_pos = min(len(expected_sig), len(actual_sig)) + 1
            note = f'reopen_ok_but_signature_mismatch_at={mismatch_pos}'
        else:
            safe = True
            note = 'reopen_and_character_signature_exact'
    except Exception as exc:
        note = f'{type(exc).__name__}: {exc}'
    finally:
        if wb_apply is not None:
            try:
                wb_apply.Close(False)
            except Exception:
                pass
        if app_apply is not None:
            try:
                app_apply.Quit()
            except Exception:
                pass
        if wb_verify is not None:
            try:
                wb_verify.Close(False)
            except Exception:
                pass
        if app_verify is not None:
            try:
                app_verify.Quit()
            except Exception:
                pass

        if not keep_probe:
            try:
                shutil.rmtree(probe_dir, ignore_errors=True)
            except Exception:
                pass

    _COM_RICH_TEXT_NAME_PROBE_CACHE[cache_key] = (safe, note)
    print(
        f'[EXCEL-RICH-TEXT-NAME-PROBE-{"PASS" if safe else "FAIL"}] '
        f'context={context} note={note}'
        + (f' kept_dir={probe_dir}' if keep_probe else ''),
        flush=True,
    )
    return safe, note


def _apply_com_rich_text_font_fallback(
    *,
    dst_cell: Any,
    source_cell: Any,
    context: str,
    live_wb: Any = None,
    live_d_path: Optional[Path] = None,
    sheet_name: str = '',
    cell_coord: str = '',
    win32com_client: Any = None,
) -> tuple[bool, str]:
    """
    Fix35:
    - mixed Nameを含まないRichTextはFix34互換で文字単位コピー。
    - mixed Nameを含むlegacy .xlsは、本番DへNameを書く前に隔離コピーで
      Save -> 再Open -> 文字単位signature完全一致を確認。
    - probe PASS時だけ本番Dへ完全反映。
    - probe FAIL/例外時はNameを本番Dへ書かず、他属性だけ反映して
      Falseを返すためpending扱いになる。
    """
    mixed, mixed_attrs = _com_font_has_mixed_attr(source_cell)
    if not mixed:
        return False, 'source_font_not_mixed'

    src_text = _com_cell_text_for_character_font(source_cell)
    dst_text = _com_cell_text_for_character_font(dst_cell)
    if not src_text:
        return False, 'source_text_empty'
    if src_text != dst_text:
        return False, f'text_mismatch src_len={len(src_text)} dst_len={len(dst_text)}'

    print(
        f'[EXCEL-RICH-TEXT-FONT-FALLBACK-START] context={context} '
        f'mixed_attrs={",".join(mixed_attrs)} chars={len(src_text)}',
        flush=True,
    )

    try:
        snapshot = _com_capture_font_snapshot(source_cell)

        # Fix35 safety gate: Name混在時だけ、危険な文字単位Name書込みを
        # 本番Dより先に隔離コピーで検証する。
        if 'Name' in mixed_attrs:
            can_probe = (
                live_wb is not None
                and live_d_path is not None
                and str(live_d_path).lower().endswith('.xls')
                and sheet_name
                and cell_coord
                and win32com_client is not None
            )
            if can_probe:
                safe_name, probe_note = _probe_mixed_name_on_isolated_xls_copy(
                    live_wb=live_wb,
                    live_d_path=Path(live_d_path),
                    sheet_name=sheet_name,
                    cell_coord=cell_coord,
                    snapshot=snapshot,
                    context=context,
                    win32com_client=win32com_client,
                )
            else:
                safe_name = False
                probe_note = 'probe_context_unavailable'

            if not safe_name:
                # 実機診断でNameなしは再Open PASS。Color/ColorIndex等は維持し、
                # Nameだけ本番Dへ書かない。Falseを返して必ずpendingへ落とす。
                _com_apply_font_snapshot(dst_cell, snapshot, exclude_attrs={'Name'})
                print(
                    f'[EXCEL-RICH-TEXT-NAME-SKIP-SAFE] context={context} '
                    f'probe_note={probe_note} chars={len(src_text)}',
                    flush=True,
                )
                return False, f'mixed_name_skipped_after_probe_fail: {probe_note}'

            print(
                f'[EXCEL-RICH-TEXT-NAME-PROBE-APPROVED] context={context} '
                f'note={probe_note}',
                flush=True,
            )

        # Name混在なし、または隔離probe PASS済み。
        _com_apply_font_snapshot(dst_cell, snapshot)

        src_sig = _com_font_snapshot_signature(snapshot)
        dst_sig = _com_character_font_signature(dst_cell)
        if dst_sig is None:
            return False, 'character_signature_unavailable'
        if src_sig != dst_sig:
            mismatch_pos = 0
            for idx, (s_sig, d_sig) in enumerate(zip(src_sig, dst_sig), start=1):
                if s_sig != d_sig:
                    mismatch_pos = idx
                    break
            if not mismatch_pos and len(src_sig) != len(dst_sig):
                mismatch_pos = min(len(src_sig), len(dst_sig)) + 1
            return False, f'character_signature_mismatch_at={mismatch_pos}'

        print(
            f'[EXCEL-RICH-TEXT-FONT-FALLBACK-OK] context={context} '
            f'chars={len(src_text)} mixed_attrs={",".join(mixed_attrs)}',
            flush=True,
        )
        return True, f'character_font_exact_match chars={len(src_text)} mixed_attrs={",".join(mixed_attrs)}'
    except Exception as exc:
        print(
            f'[EXCEL-RICH-TEXT-FONT-FALLBACK-NG] context={context} '
            f'error={type(exc).__name__}: {exc}',
            flush=True,
        )
        return False, f'{type(exc).__name__}: {exc}'

def _com_color_to_display(color_value: Any) -> str:
    try:
        n = int(color_value)
        # Excel COM Color は BGR の数値として返る。
        r = n & 0xFF
        g = (n >> 8) & 0xFF
        b = (n >> 16) & 0xFF
        rgb = f'{r:02X}{g:02X}{b:02X}'
        known = {
            'FF99CC': '薄いピンク',
            'FFF2CC': '薄い黄色',
            'C6E0B4': '薄い緑',
        }
        return known.get(rgb, f'色コード #{rgb}')
    except Exception:
        return str(color_value or '')


def _human_com_excel_property_value(cell: Any, prop: str) -> str:
    if prop == 'content':
        value = getattr(cell, 'Formula', None)
        return '（空欄）' if value is None or value == '' else str(value)
    if prop == 'fill':
        try:
            pattern = getattr(cell.Interior, 'Pattern', None)
            if pattern in (None, -4142, 0):
                return 'なし'
            return _com_color_to_display(getattr(cell.Interior, 'Color', ''))
        except Exception:
            return str(_com_excel_property_signature(cell, prop))
    if prop == 'border':
        return str(_com_border_signature(cell))
    if prop == 'number_format':
        return str(getattr(cell, 'NumberFormat', '') or '標準')
    if prop == 'font':
        f = cell.Font
        attrs = [str(getattr(f, 'Name', '') or '')]
        size = getattr(f, 'Size', None)
        if size:
            attrs.append(f'{size}pt')
        if bool(getattr(f, 'Bold', False)):
            attrs.append('太字')
        if bool(getattr(f, 'Italic', False)):
            attrs.append('斜体')
        color = getattr(f, 'Color', None)
        if color not in (None, ''):
            attrs.append(_com_color_to_display(color))
        return ' / '.join(a for a in attrs if a) or '標準'
    return ''


def _apply_com_excel_property(dst_cell: Any, source_cell: Any, prop: str) -> None:
    if prop == 'content':
        # Excel COMでFormulaを書き込む際、値・数式だけを反映したいにもかかわらず、
        # .xlsでは既存の表示形式が自動的に変化することがある。
        # 例: アラームテーブル!A2083 は、Dの元表示形式が G/標準 でも、
        #     Formula='=A2082+1' を設定すると表示形式が 0 に変化した。
        #
        # 表示形式は別属性として三方向判定・反映するため、
        # content反映ではD側の現在の表示形式を必ず保持する。
        keep_number_format = getattr(dst_cell, 'NumberFormat', None)
        keep_number_format_local = getattr(dst_cell, 'NumberFormatLocal', None)

        dst_cell.Formula = source_cell.Formula

        try:
            if keep_number_format is not None:
                dst_cell.NumberFormat = keep_number_format
        except Exception:
            # 環境・ローカル形式によってNumberFormatの復元に失敗する場合は、
            # 日本語Excel側のローカル表示形式で復元する。
            if keep_number_format_local is not None:
                dst_cell.NumberFormatLocal = keep_number_format_local
        return
    if prop == 'fill':
        # Excel COMでは、塗りなし(xlPatternNone)を設定した後に Color を代入すると、
        # 「塗りなし」ではなく「白色の単色塗り」になる場合がある。
        # B側の書式状態をそのままDへ再現するため、塗りなし時は
        # Pattern だけを解除し、Color / PatternColor は書き込まない。
        src_pattern = getattr(source_cell.Interior, 'Pattern', None)
        if src_pattern in (None, -4142, 0):  # xlPatternNone
            dst_cell.Interior.Pattern = -4142
        else:
            dst_cell.Interior.Pattern = src_pattern
            dst_cell.Interior.Color = source_cell.Interior.Color
            dst_cell.Interior.PatternColor = source_cell.Interior.PatternColor
        return
    if prop == 'border':
        for idx in (XL_EDGE_LEFT, XL_EDGE_TOP, XL_EDGE_BOTTOM, XL_EDGE_RIGHT):
            src_border = source_cell.Borders(idx)
            dst_border = dst_cell.Borders(idx)
            dst_border.LineStyle = src_border.LineStyle
            if src_border.LineStyle not in (None, -4142):
                dst_border.Weight = src_border.Weight
                dst_border.Color = src_border.Color
        return
    if prop == 'number_format':
        dst_cell.NumberFormat = source_cell.NumberFormat
        return
    if prop == 'font':
        dst = dst_cell.Font
        src = source_cell.Font
        dst.Name = src.Name
        dst.Size = src.Size
        dst.Bold = src.Bold
        dst.Italic = src.Italic
        dst.Underline = src.Underline
        dst.Strikethrough = src.Strikethrough
        dst.Color = src.Color
        return
    raise KeyError(prop)


def _excel_a1_address_from_row_col(row: int, col: int) -> str:
    """Excel COMのAddress呼び出しに依存せず、1始まりの行列番号をA1形式へ変換する。"""
    if row < 1 or col < 1:
        raise ValueError(f'invalid excel coordinate: row={row}, col={col}')
    n = col
    letters: list[str] = []
    while n:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(ord('A') + rem))
    return ''.join(reversed(letters)) + str(row)


def _com_worksheet_map(wb: Any) -> dict[str, Any]:
    out: dict[str, Any] = {}
    for ws in wb.Worksheets:
        out[str(ws.Name)] = ws
    return out


def _com_union_used_bounds(*worksheets: Any) -> tuple[int, int, int, int, int]:
    min_row = min_col = None
    max_row = max_col = 0
    for ws in worksheets:
        used = ws.UsedRange
        r1 = int(used.Row)
        c1 = int(used.Column)
        r2 = r1 + int(used.Rows.Count) - 1
        c2 = c1 + int(used.Columns.Count) - 1
        min_row = r1 if min_row is None else min(min_row, r1)
        min_col = c1 if min_col is None else min(min_col, c1)
        max_row = max(max_row, r2)
        max_col = max(max_col, c2)
    if min_row is None or min_col is None:
        return 1, 1, 1, 1, 1
    total = (max_row - min_row + 1) * (max_col - min_col + 1)
    return min_row, min_col, max_row, max_col, total


def _open_xls_book_in_isolated_excel_instance(
    path: Path,
    *,
    read_only: bool,
    win32com_client: Any,
) -> tuple[Any, Any]:
    """
    A/B/C/D は通常すべて同じファイル名を持つ。
    Excelは同一インスタンス内で同名ブックを複数開けないため、
    .xls 三方向比較ではブックごとに独立した Excel.Application で開く。
    """
    app = win32com_client.DispatchEx('Excel.Application')
    app.Visible = False
    app.DisplayAlerts = False
    app.EnableEvents = False
    app.AskToUpdateLinks = False
    try:
        app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
    except Exception:
        pass
    try:
        app.Calculation = XL_CALCULATION_MANUAL
    except Exception:
        pass

    wb = app.Workbooks.Open(
        str(path),
        UpdateLinks=0,
        ReadOnly=read_only,
        AddToMru=False,
        IgnoreReadOnlyRecommended=True,
    )
    if wb is None:
        try:
            app.Quit()
        except Exception:
            pass
        raise RuntimeError(f'Excel COMでブックを開けませんでした: {path}')
    return app, wb


def _xls_xlrd_style_signature_maps(path: Path) -> dict[str, dict[str, dict[str, Any]]]:
    """
    .xls の書式差分候補抽出用。
    xlrd はCOMより高速にセル書式情報へアクセスできるため、
    塗り/罫線/表示形式/フォントのA→B変更候補座標を絞り込む用途に使用する。
    """
    if xlrd is None:
        raise RuntimeError('.xls の高速書式候補抽出には xlrd が必要です。')

    wb = xlrd.open_workbook(str(path), formatting_info=True)
    sheets: dict[str, dict[str, dict[str, Any]]] = {}
    for sh in wb.sheets():
        cell_map: dict[str, dict[str, Any]] = {}
        for row in range(sh.nrows):
            for col in range(sh.ncols):
                coord = _excel_a1_address_from_row_col(row + 1, col + 1)
                try:
                    xf = wb.xf_list[sh.cell_xf_index(row, col)]
                    bg = getattr(xf, 'background', None)
                    border = getattr(xf, 'border', None)
                    font = wb.font_list[getattr(xf, 'font_index', 0)]
                    fmt = wb.format_map.get(getattr(xf, 'format_key', -1))
                    cell_map[coord] = {
                        'fill': (
                            getattr(bg, 'fill_pattern', None),
                            getattr(bg, 'pattern_colour_index', None),
                            getattr(bg, 'background_colour_index', None),
                        ),
                        'border': (
                            getattr(border, 'left_line_style', None),
                            getattr(border, 'right_line_style', None),
                            getattr(border, 'top_line_style', None),
                            getattr(border, 'bottom_line_style', None),
                            getattr(border, 'left_colour_index', None),
                            getattr(border, 'right_colour_index', None),
                            getattr(border, 'top_colour_index', None),
                            getattr(border, 'bottom_colour_index', None),
                        ),
                        'number_format': str(getattr(fmt, 'format_str', '') or ''),
                        'font': (
                            getattr(font, 'name', None),
                            getattr(font, 'height', None),
                            getattr(font, 'bold', None),
                            getattr(font, 'italic', None),
                            getattr(font, 'underline_type', None),
                            getattr(font, 'struck_out', None),
                            getattr(font, 'colour_index', None),
                        ),
                    }
                except Exception:
                    # 読取に失敗したセルは後続COM処理へ安全に回すため、
                    # 特殊なシグネチャとして保持する。
                    cell_map[coord] = {
                        'fill': ('READ_ERROR',),
                        'border': ('READ_ERROR',),
                        'number_format': 'READ_ERROR',
                        'font': ('READ_ERROR',),
                    }
        sheets[str(sh.name)] = cell_map
    return sheets


def _com_range_matrix_value(matrix: Any, row_offset: int, col_offset: int, rows: int, cols: int) -> Any:
    """Excel COM Range.Formula のスカラー/二次元タプル両形式を吸収する。"""
    if rows == 1 and cols == 1:
        return matrix
    try:
        return matrix[row_offset][col_offset]
    except Exception:
        try:
            return matrix[row_offset]
        except Exception:
            return None


def _xls_content_candidates_from_bulk_formula(
    ws_a: Any,
    ws_b: Any,
    ws_c: Any,
    *,
    min_row: int,
    min_col: int,
    max_row: int,
    max_col: int,
) -> set[str]:
    """
    値・数式は Range.Formula を範囲一括で取得し、
    COM往復をセル単位で繰り返さず A→B変更座標だけを抽出する。
    """
    rows = max_row - min_row + 1
    cols = max_col - min_col + 1
    ra = ws_a.Range(ws_a.Cells(min_row, min_col), ws_a.Cells(max_row, max_col)).Formula
    rb = ws_b.Range(ws_b.Cells(min_row, min_col), ws_b.Cells(max_row, max_col)).Formula
    # Cの一括読取もここで済ませ、Excel側の読取タイミング差を抑える。
    _ = ws_c.Range(ws_c.Cells(min_row, min_col), ws_c.Cells(max_row, max_col)).Formula

    candidates: set[str] = set()
    for row_offset in range(rows):
        for col_offset in range(cols):
            av = _com_scalar_signature(_com_range_matrix_value(ra, row_offset, col_offset, rows, cols))
            bv = _com_scalar_signature(_com_range_matrix_value(rb, row_offset, col_offset, rows, cols))
            if av != bv:
                candidates.add(_excel_a1_address_from_row_col(min_row + row_offset, min_col + col_offset))
    return candidates


def _xls_style_candidates_from_xlrd(
    maps_a: dict[str, dict[str, dict[str, Any]]],
    maps_b: dict[str, dict[str, dict[str, Any]]],
    sheet_name: str,
    prop: str,
) -> set[str]:
    map_a = maps_a.get(sheet_name, {})
    map_b = maps_b.get(sheet_name, {})
    coords = set(map_a) | set(map_b)
    return {
        coord for coord in coords
        if map_a.get(coord, {}).get(prop) != map_b.get(coord, {}).get(prop)
    }



def _large_survey_coord_row_col(coord: str) -> tuple[int, int]:
    col = 0
    row_text = ''
    for ch in str(coord):
        if ch.isalpha():
            col = col * 26 + ord(ch.upper()) - ord('A') + 1
        elif ch.isdigit():
            row_text += ch
    return (int(row_text or 0), col)


def _large_survey_coord_stats(coords: list[str]) -> dict[str, str]:
    if not coords:
        return {
            'min_cell': '', 'max_cell': '', 'row_min': '', 'row_max': '',
            'col_min': '', 'col_max': '', 'row_count': '0',
            'horizontal_run_count': '0', 'largest_horizontal_run': '0',
            'sample_cells': '',
        }
    ordered = sorted(set(coords), key=coord_sort_key)
    parsed = [_large_survey_coord_row_col(c) for c in ordered]
    rows = [r for r, _ in parsed]
    cols = [c for _, c in parsed]

    by_row: dict[int, list[int]] = {}
    for row, col in parsed:
        by_row.setdefault(row, []).append(col)

    run_count = 0
    largest_run = 0
    for row_cols in by_row.values():
        prev = None
        current = 0
        for col in sorted(set(row_cols)):
            if prev is not None and col == prev + 1:
                current += 1
            else:
                if current:
                    largest_run = max(largest_run, current)
                run_count += 1
                current = 1
            prev = col
        largest_run = max(largest_run, current)

    return {
        'min_cell': ordered[0],
        'max_cell': ordered[-1],
        'row_min': str(min(rows)),
        'row_max': str(max(rows)),
        'col_min': str(min(cols)),
        'col_max': str(max(cols)),
        'row_count': str(len(set(rows))),
        'horizontal_run_count': str(run_count),
        'largest_horizontal_run': str(largest_run),
        'sample_cells': ', '.join(ordered[:12]),
    }


def _large_survey_short_sig(value: Any, max_len: int = 120) -> str:
    s = str(value)
    return s if len(s) <= max_len else s[:max_len - 3] + '...'


def _large_survey_change_class(a_sig: Any, b_sig: Any, c_sig: Any) -> str:
    if a_sig == b_sig:
        return '候補外相当_A=B'
    if b_sig == c_sig:
        return 'B=C_Cに既に反映済み'
    if a_sig == c_sig:
        return 'A=C_Bのみ変更'
    return 'A/B/C全差異_競合候補'


def _build_large_xls_pattern_survey(
    *,
    rel_path: str,
    sheet_name: str,
    prop_candidates: dict[str, set[str]],
    ws_a: Any,
    ws_b: Any,
    ws_c: Any,
    xls_style_a: dict[str, dict[str, dict[str, Any]]],
    xls_style_b: dict[str, dict[str, dict[str, Any]]],
    xls_style_c: dict[str, dict[str, dict[str, Any]]],
) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    """
    大量差分シートの一括反映方式設計用集計。

    注意:
      - 値・数式は Excel COM の Formula を使った三方向分類。
      - 書式は高速に構造を把握するため xlrd 内部書式シグネチャを使う。
        過去検証で xlrd とCOMの正式判定が完全一致しないケースがあるため、
        本結果は「範囲・繰返しパターン調査専用」であり、D反映判断には使用しない。
    """
    from collections import defaultdict

    class_coords: dict[tuple[str, str, str], list[str]] = defaultdict(list)
    transition_coords: dict[tuple[str, str, str, str, str, str], list[str]] = defaultdict(list)

    style_props = {'fill', 'border', 'number_format', 'font'}

    for prop, coords in prop_candidates.items():
        method = 'COM_formula' if prop == 'content' else 'xlrd_structure_only'
        for coord in sorted(coords, key=coord_sort_key):
            try:
                if prop == 'content':
                    a_sig = _com_excel_property_signature(ws_a.Range(coord), prop)
                    b_sig = _com_excel_property_signature(ws_b.Range(coord), prop)
                    c_sig = _com_excel_property_signature(ws_c.Range(coord), prop)
                elif prop in style_props:
                    a_sig = xls_style_a.get(sheet_name, {}).get(coord, {}).get(prop)
                    b_sig = xls_style_b.get(sheet_name, {}).get(coord, {}).get(prop)
                    c_sig = xls_style_c.get(sheet_name, {}).get(coord, {}).get(prop)
                else:
                    continue
            except Exception as e:
                a_sig = b_sig = c_sig = f'READ_ERROR:{type(e).__name__}'

            change_class = _large_survey_change_class(a_sig, b_sig, c_sig)
            class_coords[(prop, method, change_class)].append(coord)
            transition_coords[(
                prop,
                method,
                change_class,
                _large_survey_short_sig(a_sig),
                _large_survey_short_sig(b_sig),
                _large_survey_short_sig(c_sig),
            )].append(coord)

    pattern_rows: list[dict[str, str]] = []
    for (prop, method, change_class), coords in sorted(class_coords.items()):
        stats = _large_survey_coord_stats(coords)
        pattern_rows.append({
            'rel_path': rel_path,
            'sheet': sheet_name,
            'property': prop,
            'method': method,
            'change_class': change_class,
            'count': str(len(coords)),
            **stats,
            'note': (
                '正式D反映判断に使用可能' if method == 'COM_formula'
                else '書式構造調査用。正式反映判断にはCOM再確認が必要'
            ),
        })

    transition_rows: list[dict[str, str]] = []
    for (prop, method, change_class, a_sig, b_sig, c_sig), coords in sorted(
        transition_coords.items(), key=lambda item: (-len(item[1]), item[0])
    ):
        stats = _large_survey_coord_stats(coords)
        transition_rows.append({
            'rel_path': rel_path,
            'sheet': sheet_name,
            'property': prop,
            'method': method,
            'change_class': change_class,
            'count': str(len(coords)),
            'a_signature': a_sig,
            'b_signature': b_sig,
            'c_signature': c_sig,
            'min_cell': stats['min_cell'],
            'max_cell': stats['max_cell'],
            'horizontal_run_count': stats['horizontal_run_count'],
            'largest_horizontal_run': stats['largest_horizontal_run'],
            'sample_cells': stats['sample_cells'],
            'note': (
                '正式D反映判断に使用可能' if method == 'COM_formula'
                else '書式構造調査用。正式反映判断にはCOM再確認が必要'
            ),
        })
    return pattern_rows, transition_rows




def _paste_formats_with_retry(
    *,
    source_range: Any,
    dest_range: Any,
    source_app: Any = None,
    dest_app: Any = None,
    context: str = '',
    max_attempts: int = 3,
) -> int:
    """
    xlPasteFormats を短い待機付きで再試行する。

    Same-App backport:
      長時間batchや別Excel.Application間のclipboard連携で
      Range.PasteSpecial が失敗した実績があるため、CutCopyModeを毎回解除し、
      Copyからやり直す。成功した試行番号を返す。
      最終失敗は呼び出し側へ送出し、特殊高速パスを通常三方向処理へ
      フォールバックさせる。
    """
    attempts = max(1, int(max_attempts))
    last_error: Optional[Exception] = None
    for attempt in range(1, attempts + 1):
        for app in (source_app, dest_app):
            try:
                if app is not None:
                    app.CutCopyMode = False
            except Exception:
                pass
        try:
            source_range.Copy()
            if attempt > 1:
                time.sleep(min(0.25 * attempt, 1.0))
            dest_range.PasteSpecial(Paste=-4122)  # xlPasteFormats
            for app in (source_app, dest_app):
                try:
                    if app is not None:
                        app.CutCopyMode = False
                except Exception:
                    pass
            if attempt > 1:
                print(
                    f'[EXCEL-PASTESPECIAL-RETRY-OK] context={context} attempt={attempt}/{attempts}',
                    flush=True,
                )
            return attempt
        except Exception as e:
            last_error = e
            print(
                f'[EXCEL-PASTESPECIAL-RETRY] context={context} attempt={attempt}/{attempts} '
                f'error={type(e).__name__}: {e}',
                flush=True,
            )
            time.sleep(min(0.25 * attempt, 1.0))
    assert last_error is not None
    raise last_error

def _is_gc03_bulk_format_trial_target(
    *,
    rel_path: str,
    sheet_name: str,
    prop_candidates: dict[str, set[str]],
    merge_mode: str,
) -> bool:
    if merge_mode != 'smart':
        return False
    if normalize_rel_path(rel_path).lower() != normalize_rel_path(GC03_BULK_FORMAT_TRIAL_REL).lower():
        return False
    if sheet_name != GC03_BULK_FORMAT_TRIAL_SHEET:
        return False
    return all(
        len(prop_candidates.get(prop, set())) == expected
        for prop, expected in GC03_BULK_FORMAT_TRIAL_EXPECTED_COUNTS.items()
    )


def _apply_gc03_bulk_format_trial(
    *,
    rel_path: str,
    sheet_name: str,
    ws_b: Any,
    ws_d: Any,
    app_d: Any,
) -> tuple[list[dict[str, str]], bool]:
    """
    Fix25限定試験:
    PageHotrunner!A146:CX221 の「書式のみ」をExcelの範囲コピーで反映する。

    PasteSpecial(xlPasteFormats=-4122) は塗り/罫線/表示形式/フォントに加えて、
    Excelが定義する書式全体をコピーする。このため本処理は正式版ではなく、
    実データD・期待値Dとの一致性を評価するための限定試験である。
    """
    source_range = ws_b.Range(GC03_BULK_FORMAT_TRIAL_RANGE)
    dest_range = ws_d.Range(GC03_BULK_FORMAT_TRIAL_RANGE)

    t0 = time.perf_counter()
    _paste_formats_with_retry(
        source_range=source_range,
        dest_range=dest_range,
        source_app=getattr(ws_b, 'Application', None),
        dest_app=app_d,
        context=f'{rel_path}|{sheet_name}|{GC03_BULK_FORMAT_TRIAL_RANGE}',
        max_attempts=3,
    )
    apply_sec = time.perf_counter() - t0

    rows: list[dict[str, str]] = []
    all_samples_ok = True
    for coord in GC03_BULK_FORMAT_TRIAL_SAMPLE_CELLS:
        for prop, prop_label in (
            ('fill', '塗り'),
            ('border', '罫線'),
            ('number_format', '表示形式'),
            ('font', 'フォント'),
        ):
            b_sig = _com_excel_property_signature(ws_b.Range(coord), prop)
            d_sig = _com_excel_property_signature(ws_d.Range(coord), prop)
            matched = (b_sig == d_sig)
            all_samples_ok = all_samples_ok and matched
            rows.append({
                'rel_path': rel_path,
                'sheet': sheet_name,
                'range': GC03_BULK_FORMAT_TRIAL_RANGE,
                'sample_cell': coord,
                'property': prop_label,
                'b_value': _human_com_excel_property_value(ws_b.Range(coord), prop),
                'd_value': _human_com_excel_property_value(ws_d.Range(coord), prop),
                'sample_check': 'OK' if matched else 'NG',
                'apply_seconds': f'{apply_sec:.2f}',
                'note': (
                    '代表セルでB/D一致を確認。一括書式反映の正式採用には期待値D比較と追加検証が必要'
                    if matched else
                    '代表セルでB/D不一致。一括書式反映試験は不採用'
                ),
            })
    return rows, all_samples_ok



def _gc03_bulk_format_range_signatures_xlrd(
    path: Path,
) -> dict[str, dict[str, Any]]:
    """
    PageHotrunner!A146:CX221 の書式4属性だけを xlrd で読み取る。
    ブック全セルのマップ化を避け、保存後全件検証の時間を抑える。
    """
    if xlrd is None:
        raise RuntimeError('gc03一括書式全範囲検証には xlrd が必要です。')

    wb = xlrd.open_workbook(str(path), formatting_info=True)
    sh = wb.sheet_by_name(GC03_BULK_FORMAT_TRIAL_SHEET)
    out: dict[str, dict[str, Any]] = {}

    # A146:CX221 = row 146..221 / col 1..102
    for row_1based in range(146, 222):
        for col_1based in range(1, 103):
            row = row_1based - 1
            col = col_1based - 1
            coord = _excel_a1_address_from_row_col(row_1based, col_1based)
            try:
                xf = wb.xf_list[sh.cell_xf_index(row, col)]
                bg = getattr(xf, 'background', None)
                border = getattr(xf, 'border', None)
                font = wb.font_list[getattr(xf, 'font_index', 0)]
                fmt = wb.format_map.get(getattr(xf, 'format_key', -1))
                out[coord] = {
                    'fill': (
                        getattr(bg, 'fill_pattern', None),
                        getattr(bg, 'pattern_colour_index', None),
                        getattr(bg, 'background_colour_index', None),
                    ),
                    'border': (
                        getattr(border, 'left_line_style', None),
                        getattr(border, 'right_line_style', None),
                        getattr(border, 'top_line_style', None),
                        getattr(border, 'bottom_line_style', None),
                        getattr(border, 'left_colour_index', None),
                        getattr(border, 'right_colour_index', None),
                        getattr(border, 'top_colour_index', None),
                        getattr(border, 'bottom_colour_index', None),
                    ),
                    'number_format': str(getattr(fmt, 'format_str', '') or ''),
                    'font': (
                        getattr(font, 'name', None),
                        getattr(font, 'height', None),
                        getattr(font, 'bold', None),
                        getattr(font, 'italic', None),
                        getattr(font, 'underline_type', None),
                        getattr(font, 'struck_out', None),
                        getattr(font, 'colour_index', None),
                    ),
                }
            except Exception as e:
                out[coord] = {
                    prop: (f'READ_ERROR:{type(e).__name__}',)
                    for prop, _ in GC03_BULK_FORMAT_TRIAL_VERIFY_PROPS
                }
    return out


def _verify_gc03_bulk_format_after_save(
    *,
    rel_path: str,
    b_path: Path,
    d_path: Path,
    ws_b: Any,
    ws_d: Any,
) -> tuple[list[dict[str, str]], bool]:
    """
    保存後Dについて、B/Dの範囲書式4属性を全件確認する。

    1) xlrd で 7,752セル × 4属性 = 31,008属性を高速比較
    2) xlrd差異が出た属性座標だけ、Excel COM で正式再確認
       （xlrd内部表現だけの差をNGにしないため）
    """
    verify_t0 = time.perf_counter()
    b_map = _gc03_bulk_format_range_signatures_xlrd(b_path)
    d_map = _gc03_bulk_format_range_signatures_xlrd(d_path)

    rows: list[dict[str, str]] = []
    all_ok = True
    total_xlrd_mismatch = 0
    total_com_confirmed = 0

    for prop, prop_label in GC03_BULK_FORMAT_TRIAL_VERIFY_PROPS:
        xlrd_mismatch_cells = [
            coord for coord in sorted(b_map, key=coord_sort_key)
            if b_map.get(coord, {}).get(prop) != d_map.get(coord, {}).get(prop)
        ]
        total_xlrd_mismatch += len(xlrd_mismatch_cells)

        com_checked = 0
        com_confirmed_cells: list[str] = []
        for coord in xlrd_mismatch_cells:
            # xlrdで差があった位置だけ、正式なCOM表現で再確認する。
            com_checked += 1
            if _com_excel_property_signature(ws_b.Range(coord), prop) != _com_excel_property_signature(ws_d.Range(coord), prop):
                com_confirmed_cells.append(coord)

        total_com_confirmed += len(com_confirmed_cells)
        if com_confirmed_cells:
            all_ok = False

        rows.append({
            'rel_path': rel_path,
            'sheet': GC03_BULK_FORMAT_TRIAL_SHEET,
            'range': GC03_BULK_FORMAT_TRIAL_RANGE,
            'property': prop_label,
            'checked_cells': str(GC03_BULK_FORMAT_TRIAL_RANGE_CELL_COUNT),
            'checked_attributes': str(GC03_BULK_FORMAT_TRIAL_RANGE_CELL_COUNT),
            'xlrd_mismatch_count': str(len(xlrd_mismatch_cells)),
            'com_recheck_count': str(com_checked),
            'com_confirmed_mismatch_count': str(len(com_confirmed_cells)),
            'mismatch_sample_cells': ', '.join(com_confirmed_cells[:20]),
            'verify_result': 'OK' if not com_confirmed_cells else 'NG',
            'verify_seconds': '',
            'note': (
                '保存後B/D一致。xlrd全件比較を実施し、差異候補のみCOM再確認'
                if not com_confirmed_cells else
                '保存後B/DにCOM確認済み書式不一致あり。一括反映試験は正式採用不可'
            ),
        })

    verify_sec = time.perf_counter() - verify_t0
    for row in rows:
        row['verify_seconds'] = f'{verify_sec:.2f}'

    print(
        f'[EXCEL-GC03-BULK-FORMAT-FULL-VERIFY] {rel_path} '
        f'sheet={GC03_BULK_FORMAT_TRIAL_SHEET}: '
        f'checked_attributes={GC03_BULK_FORMAT_TRIAL_STYLE_ATTR_TOTAL} '
        f'xlrd_mismatch={total_xlrd_mismatch} '
        f'com_confirmed_mismatch={total_com_confirmed} '
        f'all_ok={1 if all_ok else 0} time={verify_sec:.2f} sec',
        flush=True,
    )
    return rows, all_ok



def _unit_bulk_core_coords() -> set[str]:
    """単位系ﾃｰﾌﾞﾙ!U1:AD3304 のセル座標集合。"""
    return {
        _excel_a1_address_from_row_col(row_1based, col_1based)
        for row_1based in range(1, 3305)
        for col_1based in range(21, 31)
    }


def _is_unit_bulk_format_trial_target(
    *,
    rel_path: str,
    sheet_name: str,
    prop_candidates: dict[str, set[str]],
    merge_mode: str,
) -> bool:
    """
    調査済みの単位系テーブルだけを限定試験対象とする。
    候補件数が調査値から変化した場合は一括反映しない。
    さらに、コア範囲33,040セルが書式4属性すべての候補に含まれることを確認する。
    """
    if merge_mode != 'smart':
        return False
    if normalize_rel_path(rel_path).lower() != normalize_rel_path(UNIT_BULK_FORMAT_TRIAL_REL).lower():
        return False
    if sheet_name != UNIT_BULK_FORMAT_TRIAL_SHEET:
        return False
    if not all(
        len(prop_candidates.get(prop, set())) == expected
        for prop, expected in UNIT_BULK_FORMAT_TRIAL_EXPECTED_COUNTS.items()
    ):
        return False

    core_coords = _unit_bulk_core_coords()
    return all(
        core_coords.issubset(prop_candidates.get(prop, set()))
        for prop, _ in UNIT_BULK_FORMAT_TRIAL_VERIFY_PROPS
    )


def _apply_unit_bulk_format_trial(
    *,
    rel_path: str,
    sheet_name: str,
    ws_b: Any,
    ws_d: Any,
    app_d: Any,
) -> tuple[list[dict[str, str]], bool]:
    """
    Fix28限定試験:
    調査結果では、単位系ﾃｰﾌﾞﾙ!U1:AD3304 のB側書式4属性は
    全33,040セルで標準/未設定側への同一遷移パターンだった。
    Fix27の PasteSpecial Formats では保存後に195属性不一致となったため、
    今回はD側範囲の書式を一括クリアしてBの標準/未設定状態を再現できるか試す。

    これは単位系テーブルの既知範囲専用の試験であり、
    他ファイルの一般処理には使用しない。
    """
    dest_range = ws_d.Range(UNIT_BULK_FORMAT_TRIAL_RANGE)

    t0 = time.perf_counter()
    dest_range.ClearFormats()

    # Fix28確認結果:
    # ClearFormats後は塗り/罫線/表示形式の代表セルは一致したが、
    # フォント名が B=ＭＳ ゴシック / D=ＭＳ Ｐゴシック となった。
    # そこで、書式クリア後にフォント名だけをB側基準で範囲設定する。
    source_font_name = ws_b.Range('U1').Font.Name
    dest_range.Font.Name = source_font_name

    # Fix29の重点確認で、残った不一致は次の塗り20セルのみだった。
    # ClearFormatsで消えたB側の色を、塗り属性だけ個別に復元する。
    # 20セルのみなのでCOM個別反映でも処理時間への影響は軽微。
    for coord in UNIT_BULK_FORMAT_KNOWN_FILL_RISK_CELLS:
        _apply_com_excel_property(ws_d.Range(coord), ws_b.Range(coord), 'fill')

    try:
        app_d.CutCopyMode = False
    except Exception:
        pass
    apply_sec = time.perf_counter() - t0

    rows: list[dict[str, str]] = []
    all_samples_ok = True
    for coord in UNIT_BULK_FORMAT_TARGETED_CHECK_CELLS:
        for prop, prop_label in UNIT_BULK_FORMAT_TRIAL_VERIFY_PROPS:
            b_sig = _com_excel_property_signature(ws_b.Range(coord), prop)
            d_sig = _com_excel_property_signature(ws_d.Range(coord), prop)
            matched = (b_sig == d_sig)
            all_samples_ok = all_samples_ok and matched
            rows.append({
                'rel_path': rel_path,
                'sheet': sheet_name,
                'range': UNIT_BULK_FORMAT_TRIAL_RANGE,
                'sample_cell': coord,
                'property': prop_label,
                'b_value': _human_com_excel_property_value(ws_b.Range(coord), prop),
                'd_value': _human_com_excel_property_value(ws_d.Range(coord), prop),
                'sample_check': 'OK' if matched else 'NG',
                'apply_seconds': f'{apply_sec:.2f}',
                'note': (
                    '単位系テーブルClearFormats+Font.Name+既知塗り補正試験: 代表・既知リスクセルでB/D一致を確認。保存後も同セルを再確認する'
                    if matched else
                    '単位系テーブルClearFormats+Font.Name+既知塗り補正試験: 代表・既知リスクセルでB/D不一致。試験は不採用'
                ),
            })
    return rows, all_samples_ok


def _unit_bulk_format_range_signatures_xlrd(
    path: Path,
) -> dict[str, dict[str, Any]]:
    """
    単位系ﾃｰﾌﾞﾙ!U1:AD3304 の書式4属性だけを xlrd で高速読取する。
    """
    if xlrd is None:
        raise RuntimeError('単位系テーブル一括書式全範囲検証には xlrd が必要です。')

    wb = xlrd.open_workbook(str(path), formatting_info=True)
    sh = wb.sheet_by_name(UNIT_BULK_FORMAT_TRIAL_SHEET)
    out: dict[str, dict[str, Any]] = {}

    # U1:AD3304 = row 1..3304 / col 21..30
    for row_1based in range(1, 3305):
        for col_1based in range(21, 31):
            row = row_1based - 1
            col = col_1based - 1
            coord = _excel_a1_address_from_row_col(row_1based, col_1based)
            try:
                xf = wb.xf_list[sh.cell_xf_index(row, col)]
                bg = getattr(xf, 'background', None)
                border = getattr(xf, 'border', None)
                font = wb.font_list[getattr(xf, 'font_index', 0)]
                fmt = wb.format_map.get(getattr(xf, 'format_key', -1))
                out[coord] = {
                    'fill': (
                        getattr(bg, 'fill_pattern', None),
                        getattr(bg, 'pattern_colour_index', None),
                        getattr(bg, 'background_colour_index', None),
                    ),
                    'border': (
                        getattr(border, 'left_line_style', None),
                        getattr(border, 'right_line_style', None),
                        getattr(border, 'top_line_style', None),
                        getattr(border, 'bottom_line_style', None),
                        getattr(border, 'left_colour_index', None),
                        getattr(border, 'right_colour_index', None),
                        getattr(border, 'top_colour_index', None),
                        getattr(border, 'bottom_colour_index', None),
                    ),
                    'number_format': str(getattr(fmt, 'format_str', '') or ''),
                    'font': (
                        getattr(font, 'name', None),
                        getattr(font, 'height', None),
                        getattr(font, 'bold', None),
                        getattr(font, 'italic', None),
                        getattr(font, 'underline_type', None),
                        getattr(font, 'struck_out', None),
                        getattr(font, 'colour_index', None),
                    ),
                }
            except Exception as e:
                out[coord] = {
                    prop: (f'READ_ERROR:{type(e).__name__}',)
                    for prop, _ in UNIT_BULK_FORMAT_TRIAL_VERIFY_PROPS
                }
    return out


def _verify_unit_bulk_format_after_save(
    *,
    rel_path: str,
    b_path: Path,
    d_path: Path,
    ws_b: Any,
    ws_d: Any,
) -> tuple[list[dict[str, str]], bool]:
    """
    Fix29限定の保存後重点確認。

    Fix27で132,160属性をCOM全件確認すると約27分掛かった。
    またxlrdは本ファイルで全属性を差異候補にしたため、高速フィルタとして機能しない。
    今回は反映方式の妥当性を短時間で確認するため、
      - 代表8セル
      - Fix27で塗り不一致だった20セル
      - Fix27で表示されたフォント不一致サンプル20セル
    の重複除去後セルについて、書式4属性を保存後COMで確認する。

    この確認がOKでも正式な全件検証完了ではない。
    """
    verify_t0 = time.perf_counter()
    check_cells = UNIT_BULK_FORMAT_TARGETED_CHECK_CELLS

    rows: list[dict[str, str]] = []
    all_ok = True
    total_mismatch = 0

    for prop, prop_label in UNIT_BULK_FORMAT_TRIAL_VERIFY_PROPS:
        mismatch_cells: list[str] = []
        for coord in check_cells:
            if not _com_excel_property_matches(
                ws_b.Range(coord), ws_d.Range(coord), prop
            ):
                mismatch_cells.append(coord)

        if mismatch_cells:
            all_ok = False
            total_mismatch += len(mismatch_cells)

        rows.append({
            'rel_path': rel_path,
            'sheet': UNIT_BULK_FORMAT_TRIAL_SHEET,
            'range': UNIT_BULK_FORMAT_TRIAL_RANGE,
            'property': prop_label,
            'checked_cells': str(len(check_cells)),
            'checked_attributes': str(len(check_cells)),
            'xlrd_mismatch_count': '',
            'com_recheck_count': str(len(check_cells)),
            'com_confirmed_mismatch_count': str(len(mismatch_cells)),
            'mismatch_sample_cells': ', '.join(mismatch_cells[:20]),
            'verify_result': 'TARGETED_OK' if not mismatch_cells else 'NG',
            'verify_seconds': '',
            'note': (
                '保存後重点確認OK。代表セルおよびFix27既知不一致セルをCOM確認。正式全件検証は未実施'
                if not mismatch_cells else
                '保存後重点確認でB/D書式不一致あり。ClearFormats+Font.Name+既知塗り補正試験は不採用'
            ),
        })

    verify_sec = time.perf_counter() - verify_t0
    for row in rows:
        row['verify_seconds'] = f'{verify_sec:.2f}'

    print(
        f'[EXCEL-UNIT-BULK-FORMAT-TARGETED-VERIFY] {rel_path} '
        f'sheet={UNIT_BULK_FORMAT_TRIAL_SHEET}: '
        f'checked_cells={len(check_cells)} '
        f'checked_attributes={len(check_cells) * len(UNIT_BULK_FORMAT_TRIAL_VERIFY_PROPS)} '
        f'com_confirmed_mismatch={total_mismatch} '
        f'all_ok={1 if all_ok else 0} time={verify_sec:.2f} sec '
        'formal_full_verify=not_done',
        flush=True,
    )
    return rows, all_ok



def _message_block_trial_coords() -> set[str]:
    return {
        _excel_a1_address_from_row_col(row_1based, col_1based)
        for row_1based in range(MESSAGE_BLOCK_TRIAL_ROW_START, MESSAGE_BLOCK_TRIAL_ROW_END + 1)
        for col_1based in range(MESSAGE_BLOCK_TRIAL_COL_START, MESSAGE_BLOCK_TRIAL_COL_END + 1)
    }


def _is_message_block_format_trial_target(
    *,
    rel_path: str,
    sheet_name: str,
    prop_candidates: dict[str, set[str]],
    merge_mode: str,
) -> bool:
    """
    Fix31は、調査済みのメッセージ表追加ブロックにだけ発動する。
    全候補件数が調査時と一致し、A12193:AI12918 の全セルが
    表示形式候補に含まれていることを安全条件とする。
    """
    if merge_mode != 'smart':
        return False
    if normalize_rel_path(rel_path).lower() != normalize_rel_path(MESSAGE_BLOCK_TRIAL_REL).lower():
        return False
    if sheet_name != MESSAGE_BLOCK_TRIAL_SHEET:
        return False
    if not all(
        len(prop_candidates.get(prop, set())) == expected
        for prop, expected in MESSAGE_BLOCK_TRIAL_EXPECTED_TOTAL_COUNTS.items()
    ):
        return False

    block_coords = _message_block_trial_coords()
    # 調査では number_format=A=C_Bのみ変更 がブロック全体25,410件と一致した。
    return block_coords.issubset(prop_candidates.get('number_format', set()))


def _apply_message_block_format_trial(
    *,
    rel_path: str,
    sheet_name: str,
    ws_b: Any,
    ws_d: Any,
    app_d: Any,
) -> tuple[list[dict[str, str]], bool, dict[str, set[str]]]:
    """
    メッセージ表の追加ブロック A12193:AI12918 に対し、Bの書式をDへ一括反映する。

    Same-App Backport追加:
      - 通常属性は代表セルで即時検証。
      - mixed/rich-text Fontだけの不一致は高速化全体を捨てず、
        そのセル/属性だけ通常三方向処理へ延期する。
    """
    source_range = ws_b.Range(MESSAGE_BLOCK_TRIAL_RANGE)
    dest_range = ws_d.Range(MESSAGE_BLOCK_TRIAL_RANGE)

    t0 = time.perf_counter()
    _paste_formats_with_retry(
        source_range=source_range,
        dest_range=dest_range,
        source_app=getattr(ws_b, 'Application', None),
        dest_app=app_d,
        context=f'{rel_path}|{sheet_name}|{MESSAGE_BLOCK_TRIAL_RANGE}',
        max_attempts=3,
    )
    apply_sec = time.perf_counter() - t0

    rows: list[dict[str, str]] = []
    hard_all_ok = True
    deferred: dict[str, set[str]] = {
        prop: set() for prop, _ in MESSAGE_BLOCK_TRIAL_VERIFY_PROPS
    }

    for coord in MESSAGE_BLOCK_TRIAL_SAMPLE_CELLS:
        for prop, prop_label in MESSAGE_BLOCK_TRIAL_VERIFY_PROPS:
            b_cell = ws_b.Range(coord)
            d_cell = ws_d.Range(coord)
            matched = _com_excel_property_matches(b_cell, d_cell, prop)
            deferred_mixed_font = False

            if not matched and prop == 'font':
                mixed, mixed_attrs = _com_font_has_mixed_attr(b_cell)
                if mixed:
                    deferred['font'].add(coord)
                    deferred_mixed_font = True
                    print(
                        f'[EXCEL-MESSAGE-BLOCK-RICHTEXT-DEFER] {rel_path} sheet={sheet_name} '
                        f'cell={coord} property=font mixed_attrs={",".join(mixed_attrs)} '
                        '=> このFontだけ通常三方向処理へ延期',
                        flush=True,
                    )

            if not matched and not deferred_mixed_font:
                hard_all_ok = False
                print(
                    f'[EXCEL-MESSAGE-BLOCK-SAMPLE-HARD-NG] {rel_path} sheet={sheet_name} '
                    f'cell={coord} property={prop}',
                    flush=True,
                )

            rows.append({
                'rel_path': rel_path,
                'sheet': sheet_name,
                'range': MESSAGE_BLOCK_TRIAL_RANGE,
                'sample_cell': coord,
                'property': prop_label,
                'b_value': _human_com_excel_property_value(b_cell, prop),
                'd_value': _human_com_excel_property_value(d_cell, prop),
                'sample_check': (
                    'DEFER_RICHTEXT' if deferred_mixed_font else ('OK' if matched else 'NG')
                ),
                'apply_seconds': f'{apply_sec:.2f}',
                'note': (
                    'メッセージ表追加ブロック書式試験: mixed/rich-text Fontのため通常処理へ延期'
                    if deferred_mixed_font else
                    'メッセージ表追加ブロック書式試験: 代表セルでB/D一致。保存後検証を実施'
                    if matched else
                    'メッセージ表追加ブロック書式試験: 代表セルでB/D不一致。高速化全体は不採用'
                ),
            })

    return rows, hard_all_ok, deferred


def _message_block_range_signatures_xlrd(path: Path) -> dict[str, dict[str, Any]]:
    """
    Message_Table!A12193:AI12918 の書式4属性をxlrdで高速読取する。
    """
    if xlrd is None:
        raise RuntimeError('メッセージ表追加ブロック検証には xlrd が必要です。')

    wb = xlrd.open_workbook(str(path), formatting_info=True)
    sh = wb.sheet_by_name(MESSAGE_BLOCK_TRIAL_SHEET)
    out: dict[str, dict[str, Any]] = {}

    for row_1based in range(MESSAGE_BLOCK_TRIAL_ROW_START, MESSAGE_BLOCK_TRIAL_ROW_END + 1):
        for col_1based in range(MESSAGE_BLOCK_TRIAL_COL_START, MESSAGE_BLOCK_TRIAL_COL_END + 1):
            row = row_1based - 1
            col = col_1based - 1
            coord = _excel_a1_address_from_row_col(row_1based, col_1based)
            try:
                xf = wb.xf_list[sh.cell_xf_index(row, col)]
                bg = getattr(xf, 'background', None)
                border = getattr(xf, 'border', None)
                font = wb.font_list[getattr(xf, 'font_index', 0)]
                fmt = wb.format_map.get(getattr(xf, 'format_key', -1))
                out[coord] = {
                    'fill': (
                        getattr(bg, 'fill_pattern', None),
                        getattr(bg, 'pattern_colour_index', None),
                        getattr(bg, 'background_colour_index', None),
                    ),
                    'border': (
                        getattr(border, 'left_line_style', None),
                        getattr(border, 'right_line_style', None),
                        getattr(border, 'top_line_style', None),
                        getattr(border, 'bottom_line_style', None),
                        getattr(border, 'left_colour_index', None),
                        getattr(border, 'right_colour_index', None),
                        getattr(border, 'top_colour_index', None),
                        getattr(border, 'bottom_colour_index', None),
                    ),
                    'number_format': str(getattr(fmt, 'format_str', '') or ''),
                    'font': (
                        getattr(font, 'name', None),
                        getattr(font, 'height', None),
                        getattr(font, 'bold', None),
                        getattr(font, 'italic', None),
                        getattr(font, 'underline_type', None),
                        getattr(font, 'struck_out', None),
                        getattr(font, 'colour_index', None),
                    ),
                }
            except Exception as e:
                out[coord] = {
                    prop: (f'READ_ERROR:{type(e).__name__}',)
                    for prop, _ in MESSAGE_BLOCK_TRIAL_VERIFY_PROPS
                }
    return out


def _verify_message_block_format_after_save(
    *,
    rel_path: str,
    b_path: Path,
    d_path: Path,
    ws_b: Any,
    ws_d: Any,
) -> tuple[list[dict[str, str]], bool]:
    """
    保存後にメッセージ表追加ブロックの書式を確認する。

    まず代表セルをCOMで再確認する。代表NGなら即不採用。
    次にxlrdで101,640属性を高速比較する。
    xlrd差異候補が1,000件以内なら候補だけCOMで正式再確認する。
    1,000件超なら、長時間化を防ぐためCOM全件確認は行わず、
    「全件検証方式の再設計が必要」として試験未確定扱いにする。
    """
    verify_t0 = time.perf_counter()
    rows: list[dict[str, str]] = []

    # 保存後の代表セルCOM確認
    sample_mismatches: dict[str, list[str]] = {prop: [] for prop, _ in MESSAGE_BLOCK_TRIAL_VERIFY_PROPS}
    for prop, prop_label in MESSAGE_BLOCK_TRIAL_VERIFY_PROPS:
        for coord in MESSAGE_BLOCK_TRIAL_SAMPLE_CELLS:
            if not _com_excel_property_matches(
                ws_b.Range(coord), ws_d.Range(coord), prop
            ):
                sample_mismatches[prop].append(coord)

    if any(sample_mismatches.values()):
        verify_sec = time.perf_counter() - verify_t0
        for prop, prop_label in MESSAGE_BLOCK_TRIAL_VERIFY_PROPS:
            mismatches = sample_mismatches[prop]
            rows.append({
                'rel_path': rel_path,
                'sheet': MESSAGE_BLOCK_TRIAL_SHEET,
                'range': MESSAGE_BLOCK_TRIAL_RANGE,
                'property': prop_label,
                'checked_cells': str(len(MESSAGE_BLOCK_TRIAL_SAMPLE_CELLS)),
                'checked_attributes': str(len(MESSAGE_BLOCK_TRIAL_SAMPLE_CELLS)),
                'xlrd_mismatch_count': '',
                'com_recheck_count': str(len(MESSAGE_BLOCK_TRIAL_SAMPLE_CELLS)),
                'com_confirmed_mismatch_count': str(len(mismatches)),
                'mismatch_sample_cells': ', '.join(mismatches[:20]),
                'verify_result': 'NG_SAMPLE',
                'verify_seconds': f'{verify_sec:.2f}',
                'note': '保存後代表セルでB/D不一致。追加ブロック書式一括反映試験は不採用',
            })
        print(
            f'[EXCEL-MESSAGE-BLOCK-FORMAT-VERIFY-NG] {rel_path} sheet={MESSAGE_BLOCK_TRIAL_SHEET}: '
            f'sample_mismatch={sum(len(v) for v in sample_mismatches.values())} '
            f'time={verify_sec:.2f} sec',
            flush=True,
        )
        return rows, False

    b_map = _message_block_range_signatures_xlrd(b_path)
    d_map = _message_block_range_signatures_xlrd(d_path)

    mismatch_by_prop: dict[str, list[str]] = {}
    total_xlrd_mismatch = 0
    for prop, prop_label in MESSAGE_BLOCK_TRIAL_VERIFY_PROPS:
        cells = [
            coord for coord in sorted(b_map, key=coord_sort_key)
            if b_map.get(coord, {}).get(prop) != d_map.get(coord, {}).get(prop)
        ]
        mismatch_by_prop[prop] = cells
        total_xlrd_mismatch += len(cells)
        print(
            f'[EXCEL-MESSAGE-BLOCK-VERIFY-CANDIDATE] {rel_path} property={prop_label} '
            f'checked={MESSAGE_BLOCK_TRIAL_CELL_COUNT} xlrd_mismatch={len(cells)}',
            flush=True,
        )

    if total_xlrd_mismatch > MESSAGE_BLOCK_COM_RECHECK_LIMIT:
        verify_sec = time.perf_counter() - verify_t0
        for prop, prop_label in MESSAGE_BLOCK_TRIAL_VERIFY_PROPS:
            cells = mismatch_by_prop[prop]
            rows.append({
                'rel_path': rel_path,
                'sheet': MESSAGE_BLOCK_TRIAL_SHEET,
                'range': MESSAGE_BLOCK_TRIAL_RANGE,
                'property': prop_label,
                'checked_cells': str(MESSAGE_BLOCK_TRIAL_CELL_COUNT),
                'checked_attributes': str(MESSAGE_BLOCK_TRIAL_CELL_COUNT),
                'xlrd_mismatch_count': str(len(cells)),
                'com_recheck_count': '0',
                'com_confirmed_mismatch_count': '',
                'mismatch_sample_cells': ', '.join(cells[:20]),
                'verify_result': 'INCONCLUSIVE_FAST_ABORT',
                'verify_seconds': f'{verify_sec:.2f}',
                'note': (
                    f'xlrd差異候補合計={total_xlrd_mismatch} がCOM再確認上限='
                    f'{MESSAGE_BLOCK_COM_RECHECK_LIMIT} を超えたため、'
                    '長時間化防止のため全件COM再確認を行わない。検証方式の再設計が必要'
                ),
            })
        print(
            f'[EXCEL-MESSAGE-BLOCK-FORMAT-VERIFY-ABORT] {rel_path} sheet={MESSAGE_BLOCK_TRIAL_SHEET}: '
            f'checked_attributes={MESSAGE_BLOCK_TRIAL_STYLE_ATTR_TOTAL} '
            f'xlrd_mismatch={total_xlrd_mismatch} limit={MESSAGE_BLOCK_COM_RECHECK_LIMIT} '
            f'=> COM全件再確認を打切り time={verify_sec:.2f} sec',
            flush=True,
        )
        return rows, False

    all_ok = True
    total_com_mismatch = 0
    for prop, prop_label in MESSAGE_BLOCK_TRIAL_VERIFY_PROPS:
        candidates = mismatch_by_prop[prop]
        confirmed: list[str] = []
        for coord in candidates:
            if not _com_excel_property_matches(
                ws_b.Range(coord), ws_d.Range(coord), prop
            ):
                confirmed.append(coord)
        if confirmed:
            all_ok = False
            total_com_mismatch += len(confirmed)
        rows.append({
            'rel_path': rel_path,
            'sheet': MESSAGE_BLOCK_TRIAL_SHEET,
            'range': MESSAGE_BLOCK_TRIAL_RANGE,
            'property': prop_label,
            'checked_cells': str(MESSAGE_BLOCK_TRIAL_CELL_COUNT),
            'checked_attributes': str(MESSAGE_BLOCK_TRIAL_CELL_COUNT),
            'xlrd_mismatch_count': str(len(candidates)),
            'com_recheck_count': str(len(candidates)),
            'com_confirmed_mismatch_count': str(len(confirmed)),
            'mismatch_sample_cells': ', '.join(confirmed[:20]),
            'verify_result': 'OK' if not confirmed else 'NG',
            'verify_seconds': '',
            'note': (
                '保存後B/D一致。xlrd全件比較を実施し、差異候補のみCOM再確認'
                if not confirmed else
                '保存後B/DにCOM確認済み書式不一致あり。追加ブロック書式一括反映試験は不採用'
            ),
        })

    verify_sec = time.perf_counter() - verify_t0
    for row in rows:
        row['verify_seconds'] = f'{verify_sec:.2f}'

    print(
        f'[EXCEL-MESSAGE-BLOCK-FORMAT-FULL-VERIFY] {rel_path} sheet={MESSAGE_BLOCK_TRIAL_SHEET}: '
        f'checked_attributes={MESSAGE_BLOCK_TRIAL_STYLE_ATTR_TOTAL} '
        f'xlrd_mismatch={total_xlrd_mismatch} com_confirmed_mismatch={total_com_mismatch} '
        f'all_ok={1 if all_ok else 0} time={verify_sec:.2f} sec',
        flush=True,
    )
    return rows, all_ok


def apply_excel_basic_three_way_merge_xls_com(
    *,
    rel_path: str,
    a_path: Optional[Path],
    b_path: Optional[Path],
    c_path: Optional[Path],
    d_path: Path,
    merge_mode: str,
    large_diff_survey_threshold: int = 0,
) -> ExcelBasicMergeResult:
    """
    .xls 用 Phase 1 基本属性マージ。

    Cコピー済みDをExcel COMで開き、値・数式／塗り／罫線／表示形式／
    フォントについて、xlsx/xlsm と同じ三方向ルールでB変更を反映する。

    注意:
      - VBA本文、Obj、コメント、行列サイズ、シート構成変更は本処理の対象外。
      - Excel COMで元の .xls 形式を保持して保存するため、openpyxl経由の
        保存変換は行わない。
    """
    result = ExcelBasicMergeResult(supported=False)

    if not (a_path and b_path and c_path and a_path.exists() and b_path.exists() and c_path.exists() and d_path.exists()):
        result.notes.append('A/B/C/D のいずれかが存在しないため、.xls COM三方向マージ対象外')
        return result

    if d_path.suffix.lower() != '.xls':
        result.notes.append(f'{d_path.suffix.lower()} は .xls COM三方向マージ対象外')
        return result

    if os.name != 'nt':
        result.pending_count += 1
        result.notes.append('.xls COM三方向マージはWindows環境のみ対応')
        return result

    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except Exception as e:
        result.pending_count += 1
        result.notes.append(f'.xls COM三方向マージをスキップ: pywin32 import failed ({e})')
        return result

    app_a = app_b = app_c = app_d = None
    wb_a = wb_b = wb_c = wb_d = None
    pythoncom.CoInitialize()
    try:
        # A/B/C/D は同名ブックのため、同一Excelインスタンスで複数Openすると
        # 2冊目以降が開けず None になる。各ブックを独立インスタンスで開く。
        app_a, wb_a = _open_xls_book_in_isolated_excel_instance(
            a_path, read_only=True, win32com_client=win32com.client
        )
        app_b, wb_b = _open_xls_book_in_isolated_excel_instance(
            b_path, read_only=True, win32com_client=win32com.client
        )
        app_c, wb_c = _open_xls_book_in_isolated_excel_instance(
            c_path, read_only=True, win32com_client=win32com.client
        )
        # Excelフル処理では、Cコピー由来のD側Excelがreadonlyのまま残ることがある。
        # COMでDを編集用に開く前に、生成D側だけreadonlyを解除する。
        make_modified_d_target_writable(d_path, reason='excel_xls_com:before_open_d')
        app_d, wb_d = _open_xls_book_in_isolated_excel_instance(
            d_path, read_only=False, win32com_client=win32com.client
        )
        result.supported = True

        sheets_a = _com_worksheet_map(wb_a)
        sheets_b = _com_worksheet_map(wb_b)
        sheets_c = _com_worksheet_map(wb_c)
        sheets_d = _com_worksheet_map(wb_d)

        # 全セルをCOMで逐次照会しない。書式候補はxlrdで先に高速抽出する。
        try:
            xls_style_a = _xls_xlrd_style_signature_maps(a_path)
            xls_style_b = _xls_xlrd_style_signature_maps(b_path)
            # Fix24: 大量差分調査でA/B/Cの書式構造を分類するためCも保持する。
            # 通常の正式マージ判定ロジックは従来どおりCOMであり、変更しない。
            xls_style_c = _xls_xlrd_style_signature_maps(c_path)
        except Exception as style_error:
            result.pending_count += 1
            result.notes.append(
                f'excel_basic_merge_xls_com_style_candidate_failed={type(style_error).__name__}: {style_error}'
            )
            xls_style_a = {}
            xls_style_b = {}
            xls_style_c = {}

        sheet_names = sorted(set(sheets_a) | set(sheets_b) | set(sheets_c))
        common_sheets = set(sheets_a) & set(sheets_b) & set(sheets_c) & set(sheets_d)
        survey_guard_triggered = False
        bulk_format_trial_applied = False
        unit_bulk_format_trial_applied = False
        message_block_format_trial_applied = False

        # AlarmRichTextRestore0629:
        # 6/29正常版では documents/アラームテーブル.xls のmixed/rich-text Fontを
        # 文字単位fallbackで積極反映せず、集約signatureと通常COM反映だけで判定していた。
        # 後期版のRichText fallback + SafeProbeは同ファイルで多数の隔離probeを発生させるため、
        # アラームテーブルだけ6/29相当の保守的判定へ戻す。
        # 他Excel（メッセージ表を含む）は現行のRichTextDeferred / Same-App / FastSignatureReuseを維持する。
        alarm_legacy_richtext_mode = (
            normalize_rel_path(rel_path).casefold()
            == normalize_rel_path('documents/アラームテーブル.xls').casefold()
        )
        if alarm_legacy_richtext_mode:
            print(
                f'[EXCEL-ALARM-RICHTEXT-RESTORE-0629] {rel_path}: '
                'mixed/rich-text Font uses legacy aggregate-signature path; SafeProbe disabled for this file',
                flush=True,
            )

        # Same-App PasteSpecial backport:
        # 通常比較は同名ブック制約のためA/B/C/Dを別Excel.Applicationで開く。
        # ただし高速PasteSpecialだけは、Bの一時別名コピーをDと同じapp_d内へ
        # ReadOnlyでlazy openし、同一Excelインスタンス内でCopy/PasteSpecialする。
        wb_b_fast = None
        b_fast_tmp_path: Optional[Path] = None
        sheets_b_fast: dict[str, Any] = {}

        def get_b_sheet_for_fast_paste(sheet_name0: str) -> Any:
            nonlocal wb_b_fast, b_fast_tmp_path, sheets_b_fast
            if wb_b_fast is None:
                b_fast_tmp_path = d_path.with_name(
                    f'__merge_bsrc_{os.getpid()}_{time.time_ns()}{d_path.suffix}'
                )
                shutil.copy2(b_path, b_fast_tmp_path)
                _make_output_path_writable(b_fast_tmp_path)
                wb_b_fast = app_d.Workbooks.Open(
                    str(b_fast_tmp_path),
                    UpdateLinks=0,
                    ReadOnly=True,
                    AddToMru=False,
                    IgnoreReadOnlyRecommended=True,
                )
                if wb_b_fast is None:
                    raise RuntimeError(
                        f'PasteSpecial用B一時ブックを開けませんでした: {b_fast_tmp_path}'
                    )
                sheets_b_fast = _com_worksheet_map(wb_b_fast)
                print(
                    f'[EXCEL-PASTESPECIAL-SAME-APP-SOURCE] {rel_path}: '
                    f'temp_b={b_fast_tmp_path}',
                    flush=True,
                )
            if sheet_name0 not in sheets_b_fast:
                raise KeyError(
                    f'PasteSpecial用B一時ブックにシートがありません: {sheet_name0}'
                )
            return sheets_b_fast[sheet_name0]

        def close_b_fast_source(*, reason: str) -> None:
            """Same-App高速PasteSpecial用B一時ブックを即時解放する。

            高速反映とその場の代表検証が終われば、残りの通常COM三方向処理では
            B一時ブックは不要。app_d内に保持し続けるとExcel COM処理遅延や
            Quit時の残留要因になり得るため、ここで必ずClose→一時ファイル削除する。
            """
            nonlocal wb_b_fast, b_fast_tmp_path, sheets_b_fast
            tmp_path = b_fast_tmp_path

            # Worksheet COM proxyを先に手放してからWorkbookを閉じる。
            sheets_b_fast.clear()
            sheets_b_fast = {}

            if wb_b_fast is not None:
                try:
                    wb_b_fast.Close(SaveChanges=False)
                    print(
                        f'[EXCEL-PASTESPECIAL-SAME-APP-SOURCE-CLOSE] {rel_path}: '
                        f'reason={reason} temp_b={tmp_path}',
                        flush=True,
                    )
                except Exception as close_error:
                    print(
                        f'[EXCEL-PASTESPECIAL-SAME-APP-SOURCE-CLOSE-WARN] {rel_path}: '
                        f'reason={reason} error={type(close_error).__name__}: {close_error}',
                        flush=True,
                    )
                finally:
                    wb_b_fast = None

            if tmp_path is not None:
                try:
                    if tmp_path.exists():
                        _make_output_path_writable(tmp_path)
                        tmp_path.unlink()
                        print(
                            f'[EXCEL-PASTESPECIAL-SAME-APP-TEMP-DELETE] {rel_path}: '
                            f'reason={reason} temp_b={tmp_path}',
                            flush=True,
                        )
                except Exception as delete_error:
                    print(
                        f'[EXCEL-PASTESPECIAL-SAME-APP-TEMP-DELETE-WARN] {rel_path}: '
                        f'reason={reason} temp_b={tmp_path} '
                        f'error={type(delete_error).__name__}: {delete_error}',
                        flush=True,
                    )
                finally:
                    b_fast_tmp_path = None

        for sheet_name in sheet_names:
            if sheet_name not in common_sheets:
                result.pending_count += 1
                result.rows.append(_excel_merge_row(
                    rel_path=rel_path,
                    sheet_name=sheet_name,
                    cell_coord='',
                    prop_label='シート構成',
                    a_text='存在' if sheet_name in sheets_a else 'なし',
                    b_text='存在' if sheet_name in sheets_b else 'なし',
                    c_text='存在' if sheet_name in sheets_c else 'なし',
                    d_text='Cベース維持',
                    result='未対応・確認必要',
                    needs_review=True,
                    reason='.xls COM Phase 1ではシート追加/削除のD反映は未対応',
                ))
                continue

            ws_a = sheets_a[sheet_name]
            ws_b = sheets_b[sheet_name]
            ws_c = sheets_c[sheet_name]
            ws_d = sheets_d[sheet_name]
            min_row, min_col, max_row, max_col, cell_count = _com_union_used_bounds(ws_a, ws_b, ws_c)

            if cell_count > EXCEL_COM_BASIC_MAX_CELLS:
                result.pending_count += 1
                result.rows.append(_excel_merge_row(
                    rel_path=rel_path, sheet_name=sheet_name, cell_coord='', prop_label='使用範囲',
                    a_text='', b_text='', c_text='', d_text='Cベース維持',
                    result='未対応・確認必要', needs_review=True,
                    reason=f'.xls COM Phase 1: 使用範囲が大きすぎるため安全停止 cells={cell_count}',
                ))
                continue

            sheet_t0 = time.perf_counter()
            candidate_t0 = time.perf_counter()
            print(
                f'[EXCEL-XLS-CANDIDATE] {rel_path} sheet={sheet_name} '
                f'used_cells={cell_count} 候補抽出開始',
                flush=True,
            )

            prop_candidates: dict[str, set[str]] = {prop: set() for prop, _ in EXCEL_BASIC_MERGE_PROPS}

            # 値・数式はCOMの範囲一括取得で候補座標を取得する。
            try:
                prop_candidates['content'] = _xls_content_candidates_from_bulk_formula(
                    ws_a, ws_b, ws_c,
                    min_row=min_row, min_col=min_col, max_row=max_row, max_col=max_col,
                )
            except Exception as content_error:
                result.pending_count += 1
                result.rows.append(_excel_merge_row(
                    rel_path=rel_path, sheet_name=sheet_name, cell_coord='', prop_label='値・数式',
                    a_text='', b_text='', c_text='', d_text='Cベース維持',
                    result='未対応・確認必要', needs_review=True,
                    reason=f'.xls 値・数式候補抽出失敗: {type(content_error).__name__}: {content_error}',
                ))

            # 書式はxlrdでA→B差分座標だけを取得する。
            if xls_style_a and xls_style_b:
                for prop in ('fill', 'border', 'number_format', 'font'):
                    prop_candidates[prop] = _xls_style_candidates_from_xlrd(
                        xls_style_a, xls_style_b, sheet_name, prop
                    )

            total_candidates = sum(len(coords) for coords in prop_candidates.values())
            candidate_sec = time.perf_counter() - candidate_t0
            merge_t0 = time.perf_counter()
            print(
                f'[EXCEL-XLS-CANDIDATE] {rel_path} sheet={sheet_name} '
                f'content={len(prop_candidates["content"])} '
                f'fill={len(prop_candidates["fill"])} '
                f'border={len(prop_candidates["border"])} '
                f'number_format={len(prop_candidates["number_format"])} '
                f'font={len(prop_candidates["font"])} '
                f'total={total_candidates}',
                flush=True,
            )

            # ------------------------------------------------------------
            # Fix25限定試験: gc03tb.xls / PageHotrunner
            # Fix24調査で確認した候補件数が完全一致する場合に限り、
            # A146:CX221 の書式を範囲単位で B -> D へ反映する。
            # 値・数式は以下の通常COM三方向処理でセル単位反映する。
            # ------------------------------------------------------------
            if _is_gc03_bulk_format_trial_target(
                rel_path=rel_path,
                sheet_name=sheet_name,
                prop_candidates=prop_candidates,
                merge_mode=merge_mode,
            ):
                trial_t0 = time.perf_counter()
                gc03_fast_failed = False
                try:
                    ws_b_fast = get_b_sheet_for_fast_paste(sheet_name)
                    trial_rows, sample_ok = _apply_gc03_bulk_format_trial(
                        rel_path=rel_path,
                        sheet_name=sheet_name,
                        ws_b=ws_b_fast,
                        ws_d=ws_d,
                        app_d=app_d,
                    )
                except Exception as fast_error:
                    gc03_fast_failed = True
                    sample_ok = False
                    trial_rows = []
                    result.notes.append(
                        f'gc03_bulk_format_fast_path_failed_fallback_normal='
                        f'{type(fast_error).__name__}: {fast_error}'
                    )
                    print(
                        f'[EXCEL-GC03-BULK-FORMAT-FASTPATH-FALLBACK] {rel_path} sheet={sheet_name}: '
                        f'{type(fast_error).__name__}: {fast_error} '
                        '=> 候補集合を残して通常三方向処理へフォールバック',
                        flush=True,
                    )
                finally:
                    # 高速PasteSpecialと代表検証が終わった時点でB一時ブックは不要。
                    # 通常COM三方向処理へ持ち越さない。
                    try:
                        ws_b_fast = None
                    except Exception:
                        pass
                    close_b_fast_source(reason=f'gc03_fast_path_done:{sheet_name}')
                result.bulk_format_trial_rows.extend(trial_rows)
                if gc03_fast_failed:
                    # 高速経路が例外終了した場合は候補を除外しない。
                    # 後続の通常三方向処理へそのまま流す。
                    pass
                elif not sample_ok:
                    result.pending_count += 1
                    result.rows.append(_excel_merge_row(
                        rel_path=rel_path,
                        sheet_name=sheet_name,
                        cell_coord='',
                        prop_label='一括書式反映試験',
                        a_text='',
                        b_text=f'{GC03_BULK_FORMAT_TRIAL_RANGE} のB書式',
                        c_text='Cベース',
                        d_text='代表セル不一致',
                        result='未対応・確認必要',
                        needs_review=True,
                        reason='gc03 PageHotrunner 一括書式反映後の代表セルB/D検証が不一致',
                    ))
                    print(
                        f'[EXCEL-GC03-BULK-FORMAT-TRIAL-NG] {rel_path} sheet={sheet_name}: '
                        '代表セル検証NGのため大量差分調査ガードへ戻す',
                        flush=True,
                    )
                else:
                    bulk_format_trial_applied = True
                    result.notes.append(
                        f'gc03_bulk_format_trial=1 sheet={sheet_name} '
                        f'range={GC03_BULK_FORMAT_TRIAL_RANGE} '
                        f'style_attribute_equivalent={GC03_BULK_FORMAT_TRIAL_STYLE_ATTR_TOTAL}'
                    )
                    print(
                        f'[EXCEL-GC03-BULK-FORMAT-TRIAL] {rel_path} sheet={sheet_name}: '
                        f'range={GC03_BULK_FORMAT_TRIAL_RANGE} '
                        f'style_attribute_equivalent={GC03_BULK_FORMAT_TRIAL_STYLE_ATTR_TOTAL} '
                        f'sample_checks={len(trial_rows)} all_ok=1 '
                        f'time={time.perf_counter() - trial_t0:.2f} sec '
                        '=> 書式一括反映後、値・数式のみ通常処理',
                        flush=True,
                    )
                    # 書式はすでに範囲反映したため、以後の1属性ずつのCOM処理を行わない。
                    for style_prop in ('fill', 'border', 'number_format', 'font'):
                        prop_candidates[style_prop] = set()
                    total_candidates = len(prop_candidates['content'])
                    print(
                        f'[EXCEL-GC03-BULK-FORMAT-CONTENT] {rel_path} sheet={sheet_name}: '
                        f'content_candidates={total_candidates} を通常三方向処理',
                        flush=True,
                    )

            # ------------------------------------------------------------
            # Fix27限定試験: documents/単位系テーブル.xls / 単位系ﾃｰﾌﾞﾙ
            # Fix26調査結果と候補件数・コア範囲候補が一致する場合のみ、
            # U1:AD3304 の書式を範囲単位で B -> D へ反映する。
            # コア範囲外の書式候補および値・数式候補は通常処理へ残す。
            # ------------------------------------------------------------
            if _is_unit_bulk_format_trial_target(
                rel_path=rel_path,
                sheet_name=sheet_name,
                prop_candidates=prop_candidates,
                merge_mode=merge_mode,
            ):
                unit_trial_t0 = time.perf_counter()
                unit_trial_rows, unit_sample_ok = _apply_unit_bulk_format_trial(
                    rel_path=rel_path,
                    sheet_name=sheet_name,
                    ws_b=ws_b,
                    ws_d=ws_d,
                    app_d=app_d,
                )
                result.bulk_format_trial_rows.extend(unit_trial_rows)

                if not unit_sample_ok:
                    result.pending_count += 1
                    result.rows.append(_excel_merge_row(
                        rel_path=rel_path,
                        sheet_name=sheet_name,
                        cell_coord='',
                        prop_label='一括書式反映試験',
                        a_text='',
                        b_text=f'{UNIT_BULK_FORMAT_TRIAL_RANGE} のB書式',
                        c_text='Cベース',
                        d_text='代表セル不一致',
                        result='未対応・確認必要',
                        needs_review=True,
                        reason='単位系テーブルの一括書式反映後、代表セルB/D検証が不一致',
                    ))
                    print(
                        f'[EXCEL-UNIT-BULK-FORMAT-TRIAL-NG] {rel_path} sheet={sheet_name}: '
                        '代表セル検証NGのため大量差分調査ガードへ戻す',
                        flush=True,
                    )
                else:
                    unit_bulk_format_trial_applied = True
                    core_coords = _unit_bulk_core_coords()
                    result.notes.append(
                        f'unit_bulk_format_trial=1 sheet={sheet_name} '
                        f'range={UNIT_BULK_FORMAT_TRIAL_RANGE} '
                        f'style_attribute_equivalent={UNIT_BULK_FORMAT_TRIAL_STYLE_ATTR_TOTAL}'
                    )
                    print(
                        f'[EXCEL-UNIT-CLEAR-FORMATS-FONTNAME-FILLPATCH-TRIAL] {rel_path} sheet={sheet_name}: '
                        f'range={UNIT_BULK_FORMAT_TRIAL_RANGE} '
                        f'style_attribute_equivalent={UNIT_BULK_FORMAT_TRIAL_STYLE_ATTR_TOTAL} '
                        f'sample_checks={len(unit_trial_rows)} all_ok=1 '
                        f'time={time.perf_counter() - unit_trial_t0:.2f} sec '
                        '=> コア範囲ClearFormats+Font.Name+既知塗り20セル補正後、コア外候補を通常三方向処理',
                        flush=True,
                    )
                    # コア範囲は一括反映済み。範囲外のBのみ変更・競合候補は残す。
                    for style_prop, _ in UNIT_BULK_FORMAT_TRIAL_VERIFY_PROPS:
                        prop_candidates[style_prop].difference_update(core_coords)
                    total_candidates = sum(len(coords) for coords in prop_candidates.values())
                    print(
                        f'[EXCEL-UNIT-BULK-FORMAT-REMAINDER] {rel_path} sheet={sheet_name}: '
                        f'content={len(prop_candidates["content"])} '
                        f'fill={len(prop_candidates["fill"])} '
                        f'border={len(prop_candidates["border"])} '
                        f'number_format={len(prop_candidates["number_format"])} '
                        f'font={len(prop_candidates["font"])} '
                        f'total={total_candidates} を通常三方向処理',
                        flush=True,
                    )

            # ------------------------------------------------------------
            # Fix32高速パス: documents/メッセージ表.xls / Message_Table
            # 競合領域の直後にある追加ブロック A12193:AI12918 について、
            # 検証済みの追加ブロック書式だけを高速反映し、
            # 値・数式、既存領域塗り差分、競合領域は従前処理でDへ反映する。
            # ------------------------------------------------------------
            if _is_message_block_format_trial_target(
                rel_path=rel_path,
                sheet_name=sheet_name,
                prop_candidates=prop_candidates,
                merge_mode=merge_mode,
            ):
                msg_trial_t0 = time.perf_counter()
                message_fast_failed = False
                try:
                    ws_b_fast = get_b_sheet_for_fast_paste(sheet_name)
                    msg_trial_rows, msg_sample_ok, msg_deferred_by_prop = _apply_message_block_format_trial(
                        rel_path=rel_path,
                        sheet_name=sheet_name,
                        ws_b=ws_b_fast,
                        ws_d=ws_d,
                        app_d=app_d,
                    )
                except Exception as fast_error:
                    message_fast_failed = True
                    msg_sample_ok = False
                    msg_trial_rows = []
                    msg_deferred_by_prop = {
                        prop: set() for prop, _ in MESSAGE_BLOCK_TRIAL_VERIFY_PROPS
                    }
                    result.notes.append(
                        f'message_block_format_fast_path_failed_fallback_normal='
                        f'{type(fast_error).__name__}: {fast_error}'
                    )
                    print(
                        f'[EXCEL-MESSAGE-BLOCK-FORMAT-FASTPATH-FALLBACK] {rel_path} sheet={sheet_name}: '
                        f'{type(fast_error).__name__}: {fast_error} '
                        '=> 候補集合を残して通常三方向処理へフォールバック',
                        flush=True,
                    )
                finally:
                    # 高速PasteSpecialと代表検証が終わった時点でB一時ブックは不要。
                    # 残り約5万件の通常COM三方向処理中にapp_dへ保持しない。
                    try:
                        ws_b_fast = None
                    except Exception:
                        pass
                    close_b_fast_source(reason=f'message_fast_path_done:{sheet_name}')
                result.bulk_format_trial_rows.extend(msg_trial_rows)

                if message_fast_failed:
                    # 高速経路が例外終了した場合は候補を除外しない。
                    # 後続の通常三方向処理へそのまま流す。
                    pass
                elif not msg_sample_ok:
                    print(
                        f'[EXCEL-MESSAGE-BLOCK-FORMAT-TRIAL-NG] {rel_path} sheet={sheet_name}: '
                        '反映直後の代表セル検証NGのため大量差分調査ガードへ戻す',
                        flush=True,
                    )
                else:
                    message_block_format_trial_applied = True
                    result.notes.append(
                        f'message_block_format_fast_path=1 sheet={sheet_name} '
                        f'range={MESSAGE_BLOCK_TRIAL_RANGE} '
                        f'style_attribute_equivalent={MESSAGE_BLOCK_TRIAL_STYLE_ATTR_TOTAL} '
                        'remaining_diffs_processed_by_normal_three_way=1'
                    )
                    print(
                        f'[EXCEL-MESSAGE-BLOCK-FORMAT-FASTPATH] {rel_path} sheet={sheet_name}: '
                        f'range={MESSAGE_BLOCK_TRIAL_RANGE} '
                        f'style_attribute_equivalent={MESSAGE_BLOCK_TRIAL_STYLE_ATTR_TOTAL} '
                        f'sample_checks={len(msg_trial_rows)} all_ok=1 '
                        f'time={time.perf_counter() - msg_trial_t0:.2f} sec '
                        '=> 追加ブロック書式を高速反映。残差分は従前の三方向処理へフォールバック',
                        flush=True,
                    )
                    # 高速反映済みの「書式」だけを通常処理候補から除外する。
                    # 値・数式、ブロック外書式、競合候補は従前処理へ残す。
                    block_coords = _message_block_trial_coords()
                    for style_prop, _ in MESSAGE_BLOCK_TRIAL_VERIFY_PROPS:
                        prop_candidates[style_prop].difference_update(block_coords)
                        # mixed/rich-text Font等、代表検証で延期したセルだけ通常処理へ戻す。
                        prop_candidates[style_prop].update(msg_deferred_by_prop.get(style_prop, set()))
                    deferred_total = sum(len(v) for v in msg_deferred_by_prop.values())
                    if deferred_total:
                        result.notes.append(
                            f'message_block_richtext_deferred_candidates={deferred_total} '
                            f'sheet={sheet_name}'
                        )
                        print(
                            f'[EXCEL-MESSAGE-BLOCK-DEFERRED-NORMAL] {rel_path} sheet={sheet_name}: '
                            f'deferred_candidates={deferred_total}',
                            flush=True,
                        )
                    total_candidates = sum(len(coords) for coords in prop_candidates.values())
                    print(
                        f'[EXCEL-MESSAGE-BLOCK-NORMAL-REMAINDER] {rel_path} sheet={sheet_name}: '
                        f'content={len(prop_candidates["content"])} '
                        f'fill={len(prop_candidates["fill"])} '
                        f'border={len(prop_candidates["border"])} '
                        f'number_format={len(prop_candidates["number_format"])} '
                        f'font={len(prop_candidates["font"])} '
                        f'total={total_candidates} を従前の三方向処理',
                        flush=True,
                    )

            # ------------------------------------------------------------
            # 大量差分調査ガード:
            # 候補が閾値以上のシートは、1属性ずつのCOM反映を行うと数時間単位
            # になるため、調査対象として記録してD反映を行わない。
            # この調査版で生成したDは、対象ファイル単位で後段にてC原本へ戻す。
            # ------------------------------------------------------------
            if (
                large_diff_survey_threshold > 0
                and total_candidates >= large_diff_survey_threshold
                and not FORMAL_HYBRID_D_CANDIDATE_MODE
            ):
                if not survey_guard_triggered:
                    # それ以前の小規模シートで仮判定していた結果は正式反映しない。
                    # 本ファイルは大量差分方式の検討対象として1ファイル丸ごと保留する。
                    result.applied_count = 0
                    result.conflict_applied_count = 0
                    result.skipped_by_mode_count = 0
                    result.pending_count = 0
                    result.rows = []
                survey_guard_triggered = True

                content_count = len(prop_candidates['content'])
                fill_count = len(prop_candidates['fill'])
                border_count = len(prop_candidates['border'])
                number_format_count = len(prop_candidates['number_format'])
                font_count = len(prop_candidates['font'])
                reason = (
                    f'大量差分調査ガード: total={total_candidates} >= threshold={large_diff_survey_threshold}; '
                    f'content={content_count}, fill={fill_count}, border={border_count}, '
                    f'number_format={number_format_count}, font={font_count}; '
                    '逐次D反映は実行せず、一括反映方式の検討対象としてC維持'
                )

                # 一括反映方式を設計するため、反映は行わず、
                # A/B/Cの変更関係・連続範囲・繰返し書式パターンを集計する。
                pattern_t0 = time.perf_counter()
                pattern_rows, transition_rows = _build_large_xls_pattern_survey(
                    rel_path=rel_path,
                    sheet_name=sheet_name,
                    prop_candidates=prop_candidates,
                    ws_a=ws_a,
                    ws_b=ws_b,
                    ws_c=ws_c,
                    xls_style_a=xls_style_a,
                    xls_style_b=xls_style_b,
                    xls_style_c=xls_style_c,
                )
                result.large_diff_pattern_rows.extend(pattern_rows)
                result.large_diff_transition_rows.extend(transition_rows)
                print(
                    f'[EXCEL-LARGE-DIFF-PATTERN] {rel_path} sheet={sheet_name}: '
                    f'class_rows={len(pattern_rows)} transition_rows={len(transition_rows)} '
                    f'time={time.perf_counter() - pattern_t0:.2f} sec '
                    'style_method=xlrd_structure_only content_method=COM_formula',
                    flush=True,
                )

                result.large_diff_sheet_rows.append({
                    'rel_path': rel_path,
                    'sheet': sheet_name,
                    'used_cells': str(cell_count),
                    'content': str(content_count),
                    'fill': str(fill_count),
                    'border': str(border_count),
                    'number_format': str(number_format_count),
                    'font': str(font_count),
                    'total': str(total_candidates),
                    'threshold': str(large_diff_survey_threshold),
                    'action': 'large_diff_survey_guard_keep_c',
                    'reason': reason,
                })
                result.pending_count += 1
                result.rows.append(_excel_merge_row(
                    rel_path=rel_path,
                    sheet_name=sheet_name,
                    cell_coord='',
                    prop_label='大量差分シート',
                    a_text=f'候補合計 {total_candidates}件',
                    b_text=f'値・数式 {content_count}件 / 書式 {fill_count + border_count + number_format_count + font_count}件',
                    c_text='C原本を維持',
                    d_text='C原本を維持（調査版では自動反映しない）',
                    result='大量差分・一括反映方式検討必要',
                    needs_review=True,
                    reason=reason,
                ))
                result.notes.append(
                    f'large_diff_survey_guard=1 sheet={sheet_name} total={total_candidates} '
                    f'threshold={large_diff_survey_threshold}'
                )
                print(
                    f'[EXCEL-LARGE-DIFF-GUARD] {rel_path} sheet={sheet_name}: '
                    f'total={total_candidates} threshold={large_diff_survey_threshold} '
                    f'content={content_count} fill={fill_count} border={border_count} '
                    f'number_format={number_format_count} font={font_count} '
                    '=> 逐次D反映をスキップし調査対象として記録',
                    flush=True,
                )
                continue

            if (
                FORMAL_HYBRID_D_CANDIDATE_MODE
                and large_diff_survey_threshold > 0
                and total_candidates >= large_diff_survey_threshold
            ):
                print(
                    f'[EXCEL-HYBRID-NORMAL-FALLBACK] {rel_path} sheet={sheet_name}: '
                    f'remaining_candidates={total_candidates} threshold={large_diff_survey_threshold} '
                    '=> 正式D候補作成のため、未高速化部分を従前のCOM三方向処理で反映',
                    flush=True,
                )
                result.notes.append(
                    f'hybrid_normal_fallback=1 sheet={sheet_name} '
                    f'remaining_candidates={total_candidates}'
                )

            if survey_guard_triggered:
                # 同じファイル内ですでに大量差分シートが見つかった場合、
                # Dはファイル単位でCへ戻すため、以後の小規模シートも書戻ししない。
                print(
                    f'[EXCEL-LARGE-DIFF-GUARD-SKIP] {rel_path} sheet={sheet_name}: '
                    '同一ファイルで大量差分シート検出済みのためD反映をスキップ',
                    flush=True,
                )
                continue

            processed = 0
            for prop, prop_label in EXCEL_BASIC_MERGE_PROPS:
                for coord in sorted(prop_candidates[prop], key=coord_sort_key):
                    ca = ws_a.Range(coord)
                    cb = ws_b.Range(coord)
                    cc = ws_c.Range(coord)
                    cd = ws_d.Range(coord)

                    a_sig = _com_excel_property_signature(ca, prop)
                    b_sig = _com_excel_property_signature(cb, prop)
                    c_sig = _com_excel_property_signature(cc, prop)

                    # AlarmRichTextRestore0629:
                    # アラームテーブルのFontだけは6/29正常版と同じ集約signature判定へ戻す。
                    # それ以外は現行FastSignatureReuseを維持する。
                    if alarm_legacy_richtext_mode and prop == 'font':
                        b_changed = a_sig != b_sig
                        c_changed = a_sig != c_sig
                    else:
                        b_changed = not _com_excel_property_matches_precomputed(
                            ca, cb, prop, a_sig, b_sig
                        )
                        c_changed = not _com_excel_property_matches_precomputed(
                            ca, cc, prop, a_sig, c_sig
                        )

                    # xlrdの表現差等で候補になったが、COM上は同一なら処理しない。
                    if not b_changed:
                        continue

                    a_text = _human_com_excel_property_value(ca, prop)
                    b_text = _human_com_excel_property_value(cb, prop)
                    c_text = _human_com_excel_property_value(cc, prop)

                    if (
                        (b_sig == c_sig)
                        if (alarm_legacy_richtext_mode and prop == 'font')
                        else _com_excel_property_matches_precomputed(
                            cb, cc, prop, b_sig, c_sig
                        )
                    ):
                        result.rows.append(_excel_merge_row(
                            rel_path=rel_path, sheet_name=sheet_name, cell_coord=coord, prop_label=prop_label,
                            a_text=a_text, b_text=b_text, c_text=c_text, d_text=c_text,
                            result='Cに既に反映済み', needs_review=False,
                            reason='A→B変更とC側結果が一致',
                        ))
                    elif merge_mode == 'c_changed_only' and not c_changed:
                        result.skipped_by_mode_count += 1
                        result.rows.append(_excel_merge_row(
                            rel_path=rel_path, sheet_name=sheet_name, cell_coord=coord, prop_label=prop_label,
                            a_text=a_text, b_text=b_text, c_text=c_text, d_text=c_text,
                            result='反映なし', needs_review=False,
                            reason='c_changed_only: C側に変更がない属性のA→B変更は反映しない',
                        ))
                    else:
                        try:
                            rich_text_note = ''
                            rich_ok = False
                            if alarm_legacy_richtext_mode and prop == 'font':
                                # 6/29正常版相当: mixed Fontでも文字単位fallback / SafeProbeへ進まず、
                                # 通常COM反映を試す。Null混在属性等で失敗した候補はexcept側でpendingになる。
                                _apply_com_excel_property(cd, cb, prop)
                            elif prop == 'font' and _com_font_has_mixed_attr(cb)[0]:
                                rich_ok, rich_text_note = _apply_com_rich_text_font_fallback(
                                    dst_cell=cd,
                                    source_cell=cb,
                                    context=f'{rel_path}|{sheet_name}|{coord}|font',
                                    live_wb=wb_d,
                                    live_d_path=d_path,
                                    sheet_name=sheet_name,
                                    cell_coord=coord,
                                    win32com_client=win32com.client,
                                )
                                result.notes.append(
                                    f'rich_text_font_fallback_{"ok" if rich_ok else "pending"}=1 '
                                    f'sheet={sheet_name} cell={coord} note={rich_text_note}'
                                )
                            else:
                                _apply_com_excel_property(cd, cb, prop)

                            d_sig = _com_excel_property_signature(cd, prop)
                            d_text = _human_com_excel_property_value(cd, prop)

                            # 書戻し直後のDがBと一致しない場合は、自動反映済みにしない。
                            # アラームテーブルFontは6/29正常版と同じ集約signature比較。
                            # その他は現行のFastSignatureReuse / rich-text文字単位確認を維持する。
                            if (
                                (d_sig != b_sig)
                                if (alarm_legacy_richtext_mode and prop == 'font')
                                else not _com_excel_property_matches_precomputed(
                                    cb, cd, prop, b_sig, d_sig
                                )
                            ):
                                result.pending_count += 1
                                result.rows.append(_excel_merge_row(
                                    rel_path=rel_path, sheet_name=sheet_name, cell_coord=coord, prop_label=prop_label,
                                    a_text=a_text, b_text=b_text, c_text=c_text, d_text=d_text,
                                    result='反映不一致・確認必要', needs_review=True,
                                    reason='D書戻し後の属性がB側変更と一致しない',
                                ))
                            elif c_changed:
                                result.conflict_applied_count += 1
                                result.rows.append(_excel_merge_row(
                                    rel_path=rel_path, sheet_name=sheet_name, cell_coord=coord, prop_label=prop_label,
                                    a_text=a_text, b_text=b_text, c_text=c_text, d_text=d_text,
                                    result='DへBを一旦反映・確認必要', needs_review=True,
                                    reason=(
                                        'BとCが同一セル属性を別内容に変更'
                                        + (f'; mixed/rich-text Font fallback適用: {rich_text_note}' if rich_text_note else '')
                                    ),
                                ))
                            else:
                                result.applied_count += 1
                                result.rows.append(_excel_merge_row(
                                    rel_path=rel_path, sheet_name=sheet_name, cell_coord=coord, prop_label=prop_label,
                                    a_text=a_text, b_text=b_text, c_text=c_text, d_text=d_text,
                                    result='Dへ反映', needs_review=False,
                                    reason=(
                                        'A→B変更をCベースDへ適用'
                                        + (f'; mixed/rich-text Font fallback適用: {rich_text_note}' if rich_text_note else '')
                                    ),
                                ))
                        except Exception as prop_error:
                            result.pending_count += 1
                            result.rows.append(_excel_merge_row(
                                rel_path=rel_path, sheet_name=sheet_name, cell_coord=coord, prop_label=prop_label,
                                a_text=a_text, b_text=b_text, c_text=c_text, d_text=c_text,
                                result='未対応・確認必要', needs_review=True,
                                reason=f'.xls COM書戻し失敗: {type(prop_error).__name__}: {prop_error}',
                            ))

                    processed += 1
                    if processed % 1000 == 0:
                        print(
                            f'[EXCEL-XLS-MERGE-PROGRESS] {rel_path} sheet={sheet_name} '
                            f'processed={processed}/{total_candidates}',
                            flush=True,
                        )

            # Same-App Backport追加:
            # mixed/rich-text Fontを通常処理へ延期した場合、通常処理後に代表40属性を最終確認する。
            if (
                message_block_format_trial_applied
                and sheet_name == MESSAGE_BLOCK_TRIAL_SHEET
                and 'msg_deferred_by_prop' in locals()
                and any(msg_deferred_by_prop.values())
            ):
                post_mismatches: list[str] = []
                for coord in MESSAGE_BLOCK_TRIAL_SAMPLE_CELLS:
                    for prop, _prop_label in MESSAGE_BLOCK_TRIAL_VERIFY_PROPS:
                        if not _com_excel_property_matches(
                            ws_b.Range(coord), ws_d.Range(coord), prop
                        ):
                            post_mismatches.append(f'{coord}:{prop}')
                if post_mismatches:
                    result.pending_count += 1
                    result.notes.append(
                        'message_block_post_normal_verify_ng=1 '
                        f'sheet={sheet_name} mismatch_sample={",".join(post_mismatches[:20])}'
                    )
                    result.rows.append(_excel_merge_row(
                        rel_path=rel_path,
                        sheet_name=sheet_name,
                        cell_coord=post_mismatches[0].split(':', 1)[0],
                        prop_label='高速反映後最終検証',
                        a_text='',
                        b_text='B側代表セル',
                        c_text='Cベース',
                        d_text='通常処理後もB/D不一致',
                        result='反映不一致・確認必要',
                        needs_review=True,
                        reason=(
                            'メッセージ表高速反映後、延期した通常処理を完了しても'
                            f'代表セル不一致あり: {",".join(post_mismatches[:20])}'
                        ),
                    ))
                    print(
                        f'[EXCEL-MESSAGE-BLOCK-POST-NORMAL-VERIFY-NG] {rel_path} '
                        f'sheet={sheet_name} mismatch_sample={",".join(post_mismatches[:20])}',
                        flush=True,
                    )
                else:
                    result.notes.append(
                        f'message_block_post_normal_verify_ok=1 sheet={sheet_name}'
                    )
                    print(
                        f'[EXCEL-MESSAGE-BLOCK-POST-NORMAL-VERIFY-OK] {rel_path} '
                        f'sheet={sheet_name} '
                        f'sample_checks={len(MESSAGE_BLOCK_TRIAL_SAMPLE_CELLS) * len(MESSAGE_BLOCK_TRIAL_VERIFY_PROPS)}',
                        flush=True,
                    )

            merge_sec = time.perf_counter() - merge_t0
            sheet_sec = time.perf_counter() - sheet_t0
            print(
                f'[EXCEL-XLS-MERGE-DONE] {rel_path} sheet={sheet_name} '
                f'processed={processed}/{total_candidates} '
                f'candidate_sec={candidate_sec:.2f} merge_sec={merge_sec:.2f} total_sec={sheet_sec:.2f}',
                flush=True,
            )

        save_note = ''
        special_savecopy_replaced = False
        if not survey_guard_triggered and (
            result.applied_count
            or result.conflict_applied_count
            or bulk_format_trial_applied
            or unit_bulk_format_trial_applied
            or message_block_format_trial_applied
        ):
            phase1_save_t0 = time.perf_counter()
            _make_output_path_writable(d_path)
            wb_d.Save()
            save_note = 'xls_com_save_ok'

            # Fix7:
            # GC03/単位系/メッセージ表などの一括書式検証対象で、
            # wb_d.Save() 後にCOM検証へ入ると OLE error 0x800a01a8 が出て、
            # SaveCopyAs置換まで到達しないケースがあった。
            # そのため特殊対象は、まずメモリ上のDブックをSaveCopyAsで一時保存し、
            # D本体へ置換してからブックを閉じる。
            # この場合、既存のCOMベース保存後検証はスキップし、後続のrule checkで保存済みDを確認する。
            if (bulk_format_trial_applied or unit_bulk_format_trial_applied or message_block_format_trial_applied):
                tmp_xls_path = d_path.with_name(
                    f'{d_path.stem}.__tmp_xls_savecopy_beforeverify_{os.getpid()}__{d_path.suffix}'
                )
                try:
                    if tmp_xls_path.exists():
                        _make_output_path_writable(tmp_xls_path)
                        tmp_xls_path.unlink()
                    try:
                        app_d.CutCopyMode = False
                    except Exception:
                        pass
                    wb_d.SaveCopyAs(str(tmp_xls_path))
                    # app_d.Quitより前にSame-App高速用B一時ブックを必ず閉じる。
                    close_b_fast_source(reason='before_app_d_quit:savecopy_beforeverify')
                    try:
                        wb_d.Close(SaveChanges=False)
                    finally:
                        wb_d = None
                    try:
                        app_d.Quit()
                    finally:
                        app_d = None
                    _make_output_path_writable(d_path)
                    os.replace(str(tmp_xls_path), str(d_path))
                    _make_output_path_writable(d_path)
                    save_note = 'xls_com_savecopy_beforeverify_replace_ok'
                    special_savecopy_replaced = True
                    print(
                        f'[EXCEL-XLS-SAVECOPY-BEFOREVERIFY-REPLACE] {rel_path}: temp copy replaced D path={d_path}',
                        flush=True,
                    )
                finally:
                    try:
                        if tmp_xls_path.exists():
                            _make_output_path_writable(tmp_xls_path)
                            tmp_xls_path.unlink()
                    except Exception:
                        pass

            # Fix5:
            # 一部の .xls で、Excel COM上は Save 成功・反映レポートも Dへ反映 になるが、
            # 実ファイルを再読込するとCのまま残る事象があった。
            # 典型例:
            #   sysbld/src/init/soltb.xls
            #   sysbld/src/mcct/amtbs.xls
            #
            # GC03等の一括書式検証対象は、直後に wb_d/ws_d を使う既存検証があるため従来保存を維持。
            # 通常の .xls は SaveCopyAs で現在のメモリ上ブックを一時ファイルへ明示保存し、
            # D本体を置換してから後続の rule check に渡す。
            if not (bulk_format_trial_applied or unit_bulk_format_trial_applied or message_block_format_trial_applied):
                tmp_xls_path = d_path.with_name(
                    f'{d_path.stem}.__tmp_xls_savecopy_{os.getpid()}__{d_path.suffix}'
                )
                try:
                    if tmp_xls_path.exists():
                        _make_output_path_writable(tmp_xls_path)
                        tmp_xls_path.unlink()
                    wb_d.SaveCopyAs(str(tmp_xls_path))
                    # app_d.Quitより前にSame-App高速用B一時ブックを必ず閉じる。
                    close_b_fast_source(reason='before_app_d_quit:savecopy_normal')
                    try:
                        wb_d.Close(SaveChanges=False)
                    finally:
                        wb_d = None
                    try:
                        app_d.Quit()
                    finally:
                        app_d = None
                    _make_output_path_writable(d_path)
                    os.replace(str(tmp_xls_path), str(d_path))
                    _make_output_path_writable(d_path)
                    save_note = 'xls_com_savecopy_replace_ok'
                    print(
                        f'[EXCEL-XLS-SAVECOPY-REPLACE] {rel_path}: temp copy replaced D path={d_path}',
                        flush=True,
                    )
                finally:
                    try:
                        if tmp_xls_path.exists():
                            _make_output_path_writable(tmp_xls_path)
                            tmp_xls_path.unlink()
                    except Exception:
                        pass

            print(
                f'[TIME-EXCEL-PHASE1-SAVE] {rel_path}: {time.perf_counter() - phase1_save_t0:.2f} sec',
                flush=True,
            )

            if bulk_format_trial_applied and not special_savecopy_replaced:
                full_verify_rows, full_verify_ok = _verify_gc03_bulk_format_after_save(
                    rel_path=rel_path,
                    b_path=b_path,
                    d_path=d_path,
                    ws_b=ws_b,
                    ws_d=ws_d,
                )
                result.bulk_format_full_verify_rows.extend(full_verify_rows)
                if full_verify_ok:
                    result.notes.append(
                        f'gc03_bulk_format_full_verify=OK '
                        f'checked_attributes={GC03_BULK_FORMAT_TRIAL_STYLE_ATTR_TOTAL}'
                    )
                else:
                    result.pending_count += 1
                    result.notes.append('gc03_bulk_format_full_verify=NG')
                    # 試験失敗をレポート・ルールチェックで見落とさないよう、
                    # COM不一致が確認された最初の書式属性を確認行として残す。
                    first_ng = next(
                        (r for r in full_verify_rows if r.get('verify_result') == 'NG'),
                        None,
                    )
                    if first_ng:
                        first_coord = (first_ng.get('mismatch_sample_cells', '').split(',')[0] or '').strip()
                        prop_label = str(first_ng.get('property', '書式'))
                        result.rows.append(_excel_merge_row(
                            rel_path=rel_path,
                            sheet_name=GC03_BULK_FORMAT_TRIAL_SHEET,
                            cell_coord=first_coord,
                            prop_label=prop_label,
                            a_text='',
                            b_text='B側一括書式',
                            c_text='Cベース',
                            d_text='一括反映後B/D不一致',
                            result='反映不一致・確認必要',
                            needs_review=True,
                            reason='一括書式反映後の保存済みDがB書式と一致しない',
                        ))

            if unit_bulk_format_trial_applied and not special_savecopy_replaced:
                unit_full_verify_rows, unit_full_verify_ok = _verify_unit_bulk_format_after_save(
                    rel_path=rel_path,
                    b_path=b_path,
                    d_path=d_path,
                    ws_b=ws_b,
                    ws_d=ws_d,
                )
                result.bulk_format_full_verify_rows.extend(unit_full_verify_rows)
                if unit_full_verify_ok:
                    result.notes.append(
                        f'unit_bulk_format_targeted_verify=OK '
                        f'checked_cells={len(UNIT_BULK_FORMAT_TARGETED_CHECK_CELLS)} '
                        'formal_full_verify=not_done'
                    )
                else:
                    result.pending_count += 1
                    result.notes.append('unit_bulk_format_targeted_verify=NG')
                    first_ng = next(
                        (r for r in unit_full_verify_rows if r.get('verify_result') == 'NG'),
                        None,
                    )
                    if first_ng:
                        first_coord = (first_ng.get('mismatch_sample_cells', '').split(',')[0] or '').strip()
                        prop_label = str(first_ng.get('property', '書式'))
                        result.rows.append(_excel_merge_row(
                            rel_path=rel_path,
                            sheet_name=UNIT_BULK_FORMAT_TRIAL_SHEET,
                            cell_coord=first_coord,
                            prop_label=prop_label,
                            a_text='',
                            b_text='B側一括書式',
                            c_text='Cベース',
                            d_text='一括反映後B/D不一致',
                            result='反映不一致・確認必要',
                            needs_review=True,
                            reason='単位系テーブル一括書式反映後の保存済みDがB書式と一致しない',
                        ))

            if message_block_format_trial_applied and not special_savecopy_replaced:
                msg_full_verify_rows, msg_full_verify_ok = _verify_message_block_format_after_save(
                    rel_path=rel_path,
                    b_path=b_path,
                    d_path=d_path,
                    ws_b=ws_b,
                    ws_d=ws_d,
                )
                result.bulk_format_full_verify_rows.extend(msg_full_verify_rows)
                if msg_full_verify_ok:
                    result.notes.append(
                        f'message_block_format_fast_path_full_verify=OK '
                        f'checked_attributes={MESSAGE_BLOCK_TRIAL_STYLE_ATTR_TOTAL} '
                        'remaining_diffs_processed_by_normal_three_way=1'
                    )
                else:
                    result.pending_count += 1
                    result.notes.append(
                        'message_block_format_fast_path_full_verify=NG '
                        'formal_d_candidate_not_acceptable_without_review=1'
                    )
                    first_ng = next(
                        (r for r in msg_full_verify_rows if r.get('verify_result') not in ('OK', 'TARGETED_OK')),
                        None,
                    )
                    if first_ng:
                        first_coord = (first_ng.get('mismatch_sample_cells', '').split(',')[0] or '').strip()
                        prop_label = str(first_ng.get('property', '書式'))
                        result.rows.append(_excel_merge_row(
                            rel_path=rel_path,
                            sheet_name=MESSAGE_BLOCK_TRIAL_SHEET,
                            cell_coord=first_coord,
                            prop_label=prop_label,
                            a_text='',
                            b_text='B側高速反映書式',
                            c_text='Cベース',
                            d_text='高速反映後検証未合格',
                            result='反映不一致・確認必要',
                            needs_review=True,
                            reason='メッセージ表追加ブロック高速書式反映の保存後検証が合格しない',
                        ))


            # Fix6:
            # Fix5ではGC03/単位系/メッセージ表などの一括書式検証対象は、
            # 検証で wb_d/ws_d を使うため SaveCopyAs 置換を一旦除外していた。
            # しかし全データ実行で、これらの特殊対象でも wb_d.Save() 成功扱いにも関わらず
            # 保存済みDに一部セル値が残らないケースが確認された。
            # そこで、既存の検証を終えた後に、開いているメモリ上のブックを SaveCopyAs し、
            # D本体を置換する。これにより特殊一括反映対象にも保存強化を適用する。
            if (bulk_format_trial_applied or unit_bulk_format_trial_applied or message_block_format_trial_applied) and not special_savecopy_replaced:
                tmp_xls_path = d_path.with_name(
                    f'{d_path.stem}.__tmp_xls_savecopy_postverify_{os.getpid()}__{d_path.suffix}'
                )
                try:
                    if tmp_xls_path.exists():
                        _make_output_path_writable(tmp_xls_path)
                        tmp_xls_path.unlink()
                    wb_d.SaveCopyAs(str(tmp_xls_path))
                    # app_d.Quitより前にSame-App高速用B一時ブックを必ず閉じる。
                    close_b_fast_source(reason='before_app_d_quit:savecopy_postverify')
                    try:
                        wb_d.Close(SaveChanges=False)
                    finally:
                        wb_d = None
                    try:
                        app_d.Quit()
                    finally:
                        app_d = None
                    _make_output_path_writable(d_path)
                    os.replace(str(tmp_xls_path), str(d_path))
                    _make_output_path_writable(d_path)
                    save_note = (save_note + '+savecopy_postverify_replace_ok') if save_note else 'xls_com_savecopy_postverify_replace_ok'
                    print(
                        f'[EXCEL-XLS-SAVECOPY-POSTVERIFY-REPLACE] {rel_path}: temp copy replaced D path={d_path}',
                        flush=True,
                    )
                finally:
                    try:
                        if tmp_xls_path.exists():
                            _make_output_path_writable(tmp_xls_path)
                            tmp_xls_path.unlink()
                    except Exception:
                        pass

        result.notes.append(
            f'excel_basic_merge_xls_com: applied={result.applied_count}, '
            f'conflict_applied={result.conflict_applied_count}, '
            f'skipped_by_mode={result.skipped_by_mode_count}, pending={result.pending_count}'
            + (f'; save={save_note}' if save_note else '')
        )
        return result
    except Exception as e:
        result.pending_count += 1
        result.notes.append(f'excel_basic_merge_xls_com_failed={type(e).__name__}: {e}')
        return result
    finally:
        # Same-App高速用B一時ブックは、app_d.Quitより必ず先に閉じる。
        try:
            if 'close_b_fast_source' in locals():
                close_b_fast_source(reason='function_finally')
        except Exception:
            pass

        # Workbookをすべて閉じてからExcel.ApplicationをQuitする。
        for wb in (wb_a, wb_b, wb_c, wb_d):
            try:
                if wb is not None:
                    wb.Close(SaveChanges=False)
            except Exception:
                pass
        for app in (app_a, app_b, app_c, app_d):
            try:
                if app is not None:
                    app.Quit()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def _validate_xls_com_phase1_rows(d_path: Path, check_rows: list[dict[str, str]]) -> tuple[list[str], bool]:
    """保存済み .xls のDをCOMで再読込し、Phase 1反映レポートのd_valueと照合する。"""
    mismatches: list[str] = []
    if os.name != 'nt':
        return ['.xls COM再検証はWindows環境のみ対応'], False
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except Exception as e:
        return [f'.xls COM再検証をスキップ: pywin32 import failed ({e})'], False

    label_to_prop = {
        '値・数式': 'content',
        '塗り': 'fill',
        '罫線': 'border',
        '表示形式': 'number_format',
        'フォント': 'font',
    }
    app = None
    wb = None
    pythoncom.CoInitialize()
    try:
        app = win32com.client.DispatchEx('Excel.Application')
        app.Visible = False
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.AskToUpdateLinks = False
        try:
            app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        except Exception:
            pass
        wb = app.Workbooks.Open(str(d_path), UpdateLinks=0, ReadOnly=True, AddToMru=False, IgnoreReadOnlyRecommended=True)
        sheets = _com_worksheet_map(wb)
        for row in check_rows:
            result_text = str(row.get('result', '') or '')
            if result_text.startswith('未対応'):
                continue
            prop_label = str(row.get('property', '') or '')
            prop = label_to_prop.get(prop_label)
            sheet = str(row.get('sheet', '') or '')
            coord = str(row.get('cell', '') or '')
            expected = str(row.get('d_value', '') or '')
            if not prop or not sheet or not coord or sheet not in sheets:
                mismatches.append(f'{sheet}!{coord} {prop_label}: 確認不能')
                continue
            actual = _human_com_excel_property_value(sheets[sheet].Range(coord), prop)
            if actual != expected:
                mismatches.append(f'{sheet}!{coord} {prop_label}: 期待={expected} / D={actual}')
        return mismatches, True
    except Exception as e:
        return [f'D再読込エラー: {type(e).__name__}: {e}'], False
    finally:
        try:
            if wb is not None:
                wb.Close(False)
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def apply_excel_basic_three_way_merge(
    *,
    rel_path: str,
    a_path: Optional[Path],
    b_path: Optional[Path],
    c_path: Optional[Path],
    d_path: Path,
    merge_mode: str,
    large_diff_survey_threshold: int = 0,
) -> ExcelBasicMergeResult:
    """
    Phase 1 のExcelマージ:
      - 対象: .xlsx / .xlsm
      - 属性: 値・数式、塗り、罫線、表示形式、フォント
      - DはCコピーをベースにし、A→Bの変更を属性単位で反映する
      - BとCが同一属性を別内容に変更した場合も、BをDへ一旦反映し、
        needs_review=1 として記録する
      - c_changed_only では、Cに変更がない属性へのB変更は反映しない

    Phase 1 対象外:
      シート追加/削除、コメント、結合セル、行列サイズ、Obj、VBA。
      これらは pending として扱い、後続実装で対応する。
    """
    result = ExcelBasicMergeResult(supported=False)

    # 旧形式 .xls は openpyxl で保存できないため、Excel COMで同じルールを適用する。
    if d_path.suffix.lower() == '.xls':
        return apply_excel_basic_three_way_merge_xls_com(
            rel_path=rel_path,
            a_path=a_path,
            b_path=b_path,
            c_path=c_path,
            d_path=d_path,
            merge_mode=merge_mode,
            large_diff_survey_threshold=large_diff_survey_threshold,
        )

    if openpyxl is None:
        result.notes.append('openpyxl unavailable: Excel basic merge skipped')
        result.pending_count += 1
        return result

    if not (a_path and b_path and c_path and a_path.exists() and b_path.exists() and c_path.exists() and d_path.exists()):
        result.notes.append('A/B/C/D のいずれかが存在しないため、セル基本属性三方向マージ対象外')
        return result

    if d_path.suffix.lower() not in {'.xlsx', '.xlsm'}:
        result.notes.append(f'{d_path.suffix.lower()} は Phase 1 セル基本属性書戻し対象外')
        return result

    keep_vba = d_path.suffix.lower() == '.xlsm'
    wb_a = wb_b = wb_c = wb_d = None
    try:
        wb_a = openpyxl.load_workbook(a_path, data_only=False, keep_vba=keep_vba, read_only=False)
        wb_b = openpyxl.load_workbook(b_path, data_only=False, keep_vba=keep_vba, read_only=False)
        wb_c = openpyxl.load_workbook(c_path, data_only=False, keep_vba=keep_vba, read_only=False)
        # openpyxl保存対象のDも、Cコピー由来readonlyを先に解除しておく。
        make_modified_d_target_writable(d_path, reason='excel_openpyxl:before_open_d')
        wb_d = openpyxl.load_workbook(d_path, data_only=False, keep_vba=keep_vba, read_only=False)
        result.supported = True

        sheet_names = sorted(set(wb_a.sheetnames) | set(wb_b.sheetnames) | set(wb_c.sheetnames))
        common_sheets = set(wb_a.sheetnames) & set(wb_b.sheetnames) & set(wb_c.sheetnames)

        for sheet_name in sheet_names:
            if sheet_name not in common_sheets:
                result.pending_count += 1
                result.rows.append(_excel_merge_row(
                    rel_path=rel_path,
                    sheet_name=sheet_name,
                    cell_coord='',
                    prop_label='シート構成',
                    a_text='存在' if sheet_name in wb_a.sheetnames else 'なし',
                    b_text='存在' if sheet_name in wb_b.sheetnames else 'なし',
                    c_text='存在' if sheet_name in wb_c.sheetnames else 'なし',
                    d_text='Cベース維持',
                    result='未対応・確認必要',
                    needs_review=True,
                    reason='Phase 1ではシート追加/削除のD反映は未対応',
                ))
                continue

            ws_a = wb_a[sheet_name]
            ws_b = wb_b[sheet_name]
            ws_c = wb_c[sheet_name]
            ws_d = wb_d[sheet_name]
            coords = sorted(
                _meaningful_excel_coords(ws_a) |
                _meaningful_excel_coords(ws_b) |
                _meaningful_excel_coords(ws_c)
            )

            for coord in coords:
                ca, cb, cc, cd = ws_a[coord], ws_b[coord], ws_c[coord], ws_d[coord]
                for prop, prop_label in EXCEL_BASIC_MERGE_PROPS:
                    a_sig = _excel_property_signature(ca, prop)
                    b_sig = _excel_property_signature(cb, prop)
                    c_sig = _excel_property_signature(cc, prop)

                    b_changed = a_sig != b_sig
                    c_changed = a_sig != c_sig

                    # A→Bに変更がない属性は、CベースDを維持する。
                    if not b_changed:
                        continue

                    a_text = _human_excel_property_value(ca, prop)
                    b_text = _human_excel_property_value(cb, prop)
                    c_text = _human_excel_property_value(cc, prop)

                    # B/Cが結果的に同じ属性値なら、CベースDに既に含まれている。
                    if b_sig == c_sig:
                        result.rows.append(_excel_merge_row(
                            rel_path=rel_path, sheet_name=sheet_name, cell_coord=coord, prop_label=prop_label,
                            a_text=a_text, b_text=b_text, c_text=c_text, d_text=c_text,
                            result='Cに既に反映済み', needs_review=False,
                            reason='A→B変更とC側結果が一致',
                        ))
                        continue

                    # C変更箇所限定モード: Cに変更のない属性へのB変更は適用しない。
                    if merge_mode == 'c_changed_only' and not c_changed:
                        result.skipped_by_mode_count += 1
                        result.rows.append(_excel_merge_row(
                            rel_path=rel_path, sheet_name=sheet_name, cell_coord=coord, prop_label=prop_label,
                            a_text=a_text, b_text=b_text, c_text=c_text, d_text=c_text,
                            result='反映なし', needs_review=False,
                            reason='c_changed_only: C側に変更がない属性のA→B変更は反映しない',
                        ))
                        continue

                    # smart: Bだけが変えた属性、またはB/Cが同属性で競合した属性へBを反映する。
                    _apply_excel_property(cd, cb, prop)
                    d_text = _human_excel_property_value(cd, prop)

                    if c_changed:
                        result.conflict_applied_count += 1
                        result.rows.append(_excel_merge_row(
                            rel_path=rel_path, sheet_name=sheet_name, cell_coord=coord, prop_label=prop_label,
                            a_text=a_text, b_text=b_text, c_text=c_text, d_text=d_text,
                            result='DへBを一旦反映・確認必要', needs_review=True,
                            reason='BとCが同一セル属性を別内容に変更',
                        ))
                    else:
                        result.applied_count += 1
                        result.rows.append(_excel_merge_row(
                            rel_path=rel_path, sheet_name=sheet_name, cell_coord=coord, prop_label=prop_label,
                            a_text=a_text, b_text=b_text, c_text=c_text, d_text=d_text,
                            result='Dへ反映', needs_review=False,
                            reason='A→B変更をCベースDへ適用',
                        ))

        save_note = ''
        if result.applied_count or result.conflict_applied_count:
            save_note = safe_save_openpyxl_workbook_to_d(wb_d, d_path, rel_path=rel_path)

        result.notes.append(
            f'excel_basic_merge: applied={result.applied_count}, '
            f'conflict_applied={result.conflict_applied_count}, '
            f'skipped_by_mode={result.skipped_by_mode_count}, pending={result.pending_count}'
            + (f'; save={save_note}' if save_note else '')
        )
        return result
    except Exception as e:
        result.pending_count += 1
        result.notes.append(f'excel_basic_merge_failed={type(e).__name__}: {e}')
        return result
    finally:
        for wb in (wb_a, wb_b, wb_c, wb_d):
            try:
                if wb is not None:
                    wb.close()
            except Exception:
                pass


# ============================================================
# Text conflict merge helpers
# ============================================================

FUNC_EXTS_FOR_LOG = {'.c', '.cpp', '.h', '.hpp', '.cc', '.cxx', '.hh', '.hxx'}

@dataclass
class TextChangeBlock:
    tag: str
    a_start: int
    a_end: int
    other_start: int
    other_end: int


def _line_range_1based(start0: int, end0: int) -> str:
    """0-based [start, end) を人が読む 1-based 範囲へ変換する。"""
    if start0 == end0:
        return f'{start0 + 1}'
    return f'{start0 + 1}-{end0}'


def _change_blocks(base_lines: list[str], other_lines: list[str]) -> list[TextChangeBlock]:
    """base -> other の変更ブロックを A座標で返す。equal は除外する。"""
    sm = difflib.SequenceMatcher(None, base_lines, other_lines, autojunk=False)
    blocks: list[TextChangeBlock] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == 'equal':
            continue
        blocks.append(TextChangeBlock(tag, i1, i2, j1, j2))
    return blocks


def _blocks_overlap_on_a(b: TextChangeBlock, c: TextChangeBlock) -> bool:
    """A座標上で変更範囲が重なる、または同一点挿入が衝突するかを見る。"""
    if b.a_start == b.a_end and c.a_start == c.a_end:
        return b.a_start == c.a_start
    if b.a_start == b.a_end:
        return c.a_start <= b.a_start <= c.a_end
    if c.a_start == c.a_end:
        return b.a_start <= c.a_start <= b.a_end
    return max(b.a_start, c.a_start) < min(b.a_end, c.a_end)


def _c_span_for_a_range(a_start: int, a_end: int, a_lines: list[str], c_lines: list[str]) -> tuple[int, int, bool]:
    """
    A座標の範囲 [a_start, a_end) に対応する C座標範囲を返す。
    overlap_with_c_change=True の場合、C側も同じA範囲付近を変更している。
    """
    sm = difflib.SequenceMatcher(None, a_lines, c_lines, autojunk=False)
    ops = sm.get_opcodes()

    c_touches: list[tuple[int, int]] = []
    for tag, i1, i2, j1, j2 in ops:
        if tag == 'equal':
            continue
        cb = TextChangeBlock(tag, i1, i2, j1, j2)
        probe = TextChangeBlock('probe', a_start, a_end, 0, 0)
        if _blocks_overlap_on_a(probe, cb):
            c_touches.append((j1, j2))

    if c_touches:
        return min(x[0] for x in c_touches), max(x[1] for x in c_touches), True

    for tag, i1, i2, j1, j2 in ops:
        if tag != 'equal':
            continue
        if a_start >= i1 and a_end <= i2:
            return j1 + (a_start - i1), j1 + (a_end - i1), False
        if a_start == a_end and i1 <= a_start <= i2:
            return j1 + (a_start - i1), j1 + (a_start - i1), False

    if a_start >= len(a_lines):
        return len(c_lines), len(c_lines), False

    best_c = 0
    for tag, i1, i2, j1, j2 in ops:
        if i2 <= a_start:
            best_c = j2
        elif i1 <= a_start <= i2:
            if tag == 'equal':
                best_c = j1 + (a_start - i1)
            else:
                best_c = j2
            break
    return best_c, best_c, False


def _guess_function_name_from_lines(rel_path: str, lines: list[str], line_index0: int) -> str:
    """
    C/C++系ファイルについて、変更行付近の関数名をざっくり推定する。
    厳密な構文解析ではなく、ログで確認箇所を絞るための補助情報。
    """
    suffix = Path(rel_path).suffix.lower()
    if suffix not in FUNC_EXTS_FOR_LOG:
        return ''
    if not lines:
        return ''

    start = max(0, min(line_index0, len(lines) - 1))
    search_from = max(0, start - 80)
    candidates = lines[search_from:start + 1]

    func_re = re.compile(r'^\s*(?:[\w:<>~*&]+\s+)+([A-Za-z_~][\w:~]*)\s*\([^;{}]*\)\s*(?:const\s*)?(?:\{|$)')
    control_keywords = {'if', 'for', 'while', 'switch', 'catch'}

    for line in reversed(candidates):
        s = line.strip()
        if not s or s.startswith('//') or s.startswith('*'):
            continue
        m = func_re.match(s)
        if not m:
            continue
        name = m.group(1)
        simple = name.split('::')[-1]
        if simple in control_keywords:
            continue
        return name
    return ''


def _safe_conflict_backup_name(rel_path: str) -> str:
    s = normalize_rel_path(rel_path)
    for ch in '<>:"|?*':
        s = s.replace(ch, '_')
    return s.replace('/', '__')



def _read_bytes_lines_keepends(path: Path) -> list[bytes]:
    """
    conflictの自動反映用。
    文字コード変換で壊さないため、差分計算とD出力はbytes行で行う。
    """
    return path.read_bytes().splitlines(keepends=True)


def _decode_bytes_lines_for_log(lines: list[bytes], ref_path: Optional[Path] = None) -> list[str]:
    """
    function_name推定などログ用途だけ、bytes行を文字列化する。
    D生成内容には使わない。
    """
    if not lines:
        return []

    candidates = []
    if ref_path is not None:
        candidates = _encoding_candidates_for_text(ref_path)
    else:
        if os.name == 'nt':
            candidates.append('mbcs')
        candidates.extend(['cp932', 'shift_jis', 'utf-8-sig', 'utf-8', 'euc_jp', 'iso2022_jp'])

    raw = b''.join(lines)
    best: tuple[int, str] | None = None
    best_text = ''
    for enc in candidates:
        try:
            t = raw.decode(enc)
        except Exception:
            continue
        score = _mojibake_score_for_merge(t)
        if best is None or score < best[0]:
            best = (score, enc)
            best_text = t

    if best is None:
        best_text = raw.decode('cp932' if os.name == 'nt' else 'utf-8', errors='replace')

    return best_text.splitlines(keepends=True)



def _codec_for_merge_encoding(enc: str) -> str:
    """
    read_text_preserve_encoding が返したencoding名をPython codecへ寄せる。
    """
    enc = (enc or '').strip()
    if not enc:
        return 'cp932' if os.name == 'nt' else 'utf-8'
    return enc


def _transcode_bytes_lines(
    lines: list[bytes],
    *,
    from_enc: str,
    to_enc: str,
) -> tuple[list[bytes], str]:
    """
    B差分ブロックをC側encodingへ変換する。
    DはCベースなので、Bブロックだけ別encodingのまま混ぜると
    Dファイルが混在encodingになり文字化けする。
    """
    from_codec = _codec_for_merge_encoding(from_enc)
    to_codec = _codec_for_merge_encoding(to_enc)

    raw = b''.join(lines)
    try:
        text0 = raw.decode(from_codec)
        out = text0.encode(to_codec)
        # 元の行構造に戻す
        return out.splitlines(keepends=True), f'transcoded:{from_codec}->{to_codec}'
    except Exception as e:
        # 失敗時は安全側で元bytesを返す。ただしログには残す。
        return lines, f'transcode_failed:{from_codec}->{to_codec}:{type(e).__name__}'


def _should_transcode_b_block_to_c(
    *,
    b_enc: str,
    c_enc: str,
    b_score: int,
    c_score: int,
) -> bool:
    """
    BとCのencodingが違い、かつ推定がそれなりに信頼できる場合だけ変換する。
    """
    if not b_enc or not c_enc:
        return False
    if b_enc == c_enc:
        return False
    # スコアが高すぎる場合はencoding推定が怪しいため、無理に変換しない
    if b_score >= 50 or c_score >= 50:
        return False
    return True


def apply_text_conflict_patch_to_d(
    *,
    rel_path: str,
    a_path: Optional[Path],
    b_path: Optional[Path],
    c_path: Optional[Path],
    out_d: Path,
    report_dir: Path,
    output_rel_path: Optional[str] = None,
) -> tuple[list[dict[str, str]], str]:
    """
    text conflict 用のD反映処理。

    仕様:
        - conflict でも新規D生成は止めない。
        - DはCベースで作成済みとし、A→Bで発生した特注差分を可能な限りDへ適用する。
        - B/C変更範囲が重ならない場合は自動反映。
        - 同一関数内の複数変更や近接・重複変更もDへ反映するが、確認推奨ログに残す。
        - 必要に応じてC側内容を backup に保存する。
    """
    rows: list[dict[str, str]] = []
    dst = out_d / normalize_rel_path(output_rel_path or rel_path)
    backup_root = report_dir / '_conflict_backup'
    backup_root.mkdir(parents=True, exist_ok=True)

    c_backup_rel = ''
    if c_path and c_path.exists():
        c_backup = backup_root / (_safe_conflict_backup_name(rel_path) + '__C_original')
        ensure_parent(c_backup)
        shutil.copy2(c_path, c_backup)
        c_backup_rel = str(c_backup.relative_to(report_dir)).replace('\\', '/')

    if not b_path or not b_path.exists():
        rows.append({
            'rel_path': rel_path,
            'merge_type': 'conflict_no_b_to_apply',
            'risk_level': 'high',
            'applied_policy': 'BなしのためB差分は適用不可。既存D状態を維持',
            'function_name': '',
            'b_change_block_count': '0',
            'c_change_block_count': '0',
            'overlap_exists': '',
            'b_range': '',
            'c_range': '',
            'applied_to_d': 'false',
            'c_backup_path': c_backup_rel,
            'note': 'Bが存在しないため、A→B特注差分としてDへ入れ込む内容がありません。手動確認推奨。',
        })
        return rows, 'conflict_D反映: BなしのためB差分適用不可。既存D状態を維持し、確認ログを出力'

    if not a_path or not a_path.exists() or not c_path or not c_path.exists():
        ensure_parent(dst)
        # conflict反映でもD側を実際に更新するため、Cコピー由来のreadonlyを解除してから置換する。
        make_modified_d_target_writable(dst, reason='conflict_apply_b_whole_file:before_replace')
        shutil.copy2(b_path, dst)
        # copy2はB側属性も引き継ぐ可能性があるため、置換後にもD側だけwritable化する。
        make_modified_d_target_writable(dst, reason='conflict_apply_b_whole_file:after_replace')
        rows.append({
            'rel_path': rel_path,
            'merge_type': 'conflict_apply_b_whole_file',
            'risk_level': 'high',
            'applied_policy': 'AまたはCが無いため、Bファイル全体をDへ反映',
            'function_name': '',
            'b_change_block_count': '',
            'c_change_block_count': '',
            'overlap_exists': '',
            'b_range': 'whole_file',
            'c_range': 'whole_file' if c_path and c_path.exists() else '',
            'applied_to_d': 'true',
            'c_backup_path': c_backup_rel,
            'note': '3者行ベースマージ不可のため、特注B側を優先してDへ反映。確認推奨。',
        })
        return rows, 'conflict_D反映: AまたはCが無いため、Bファイル全体をDへ反映。確認ログあり'

    # encoding fix v3:
    # ここが一番重要。conflict時の自動反映は、文字コード変換を通さずbytes行で行う。
    # これにより、ANSI/cp932等の日本語コメントをUTF-8誤読で壊さない。
    a_lines = _read_bytes_lines_keepends(a_path)
    b_lines = _read_bytes_lines_keepends(b_path)
    c_lines = _read_bytes_lines_keepends(c_path)

    # ログ表示用のencoding推定。D生成内容には使わない。
    _a_text, a_enc, a_score = read_text_preserve_encoding(a_path)
    _b_text, b_enc, b_score = read_text_preserve_encoding(b_path)
    _c_text, c_enc, c_score = read_text_preserve_encoding(c_path)

    if max(a_score, b_score, c_score) >= 50:
        print(
            f'[ENCODING-WARN] text conflict input may contain mojibake for log decode only: '
            f'rel={rel_path} '
            f'A={a_enc}/score={a_score} '
            f'B={b_enc}/score={b_score} '
            f'C={c_enc}/score={c_score}'
        )

    b_blocks = _change_blocks(a_lines, b_lines)
    c_blocks = _change_blocks(a_lines, c_lines)

    if not b_blocks:
        rows.append({
            'rel_path': rel_path,
            'merge_type': 'conflict_no_b_change_block',
            'risk_level': 'medium',
            'applied_policy': 'A→B変更ブロックなし。Cベース維持',
            'function_name': '',
            'b_change_block_count': '0',
            'c_change_block_count': str(len(c_blocks)),
            'overlap_exists': '',
            'b_range': '',
            'c_range': '',
            'applied_to_d': 'false',
            'c_backup_path': c_backup_rel,
            'note': 'A→B変更ブロックが検出されないため、DはCベースを維持。',
        })
        return rows, 'conflict_D反映: A→B変更ブロックなしのためCベース維持'

    d_lines = list(c_lines)
    application_plan = []
    for bb in b_blocks:
        overlapping_c = [cb for cb in c_blocks if _blocks_overlap_on_a(bb, cb)]
        c_start, c_end, c_overlap_by_mapping = _c_span_for_a_range(bb.a_start, bb.a_end, a_lines, c_lines)
        overlap_exists = bool(overlapping_c) or c_overlap_by_mapping
        risk = 'high' if overlap_exists else ('medium' if len(b_blocks) > 1 or len(c_blocks) > 1 else 'low')
        merge_type = 'conflict_patch_applied_overlap' if overlap_exists else 'conflict_patch_applied_non_overlap'
        # function_name推定だけはログ用に文字列化する。D生成内容はbytesのまま保持。
        b_lines_for_log = _decode_bytes_lines_for_log(b_lines, b_path)
        c_lines_for_log = _decode_bytes_lines_for_log(c_lines, c_path)
        function_name = (
            _guess_function_name_from_lines(rel_path, b_lines_for_log, max(0, bb.other_start))
            or _guess_function_name_from_lines(rel_path, c_lines_for_log, max(0, c_start))
        )
        application_plan.append((c_start, c_end, bb, overlap_exists, risk, merge_type, function_name, overlapping_c))

    transcode_notes: list[str] = []

    for c_start, c_end, bb, overlap_exists, risk, merge_type, function_name, overlapping_c in sorted(application_plan, key=lambda x: x[0], reverse=True):
        b_block_lines = b_lines[bb.other_start:bb.other_end]
        block_encoding_note = 'raw-bytes'

        if _should_transcode_b_block_to_c(b_enc=b_enc, c_enc=c_enc, b_score=b_score, c_score=c_score):
            b_block_lines, block_encoding_note = _transcode_bytes_lines(
                b_block_lines,
                from_enc=b_enc,
                to_enc=c_enc,
            )
            print(
                f'[ENCODING] transcode B block to C encoding: rel={rel_path} '
                f'{block_encoding_note} B={b_enc}/score={b_score} C={c_enc}/score={c_score}'
            )
        else:
            if b_enc != c_enc:
                block_encoding_note = f'raw-bytes:enc_mismatch_not_transcoded:B={b_enc}/score={b_score},C={c_enc}/score={c_score}'

        d_lines[c_start:c_end] = b_block_lines
        transcode_notes.append(block_encoding_note)

        c_range = ''
        if overlapping_c:
            c_range = ';'.join(_line_range_1based(cb.other_start, cb.other_end) for cb in overlapping_c)
        elif c_start != c_end:
            c_range = _line_range_1based(c_start, c_end)

        note = 'CベースにA→B特注差分を適用。'
        if overlap_exists:
            note += 'B/C変更範囲が近接または重複しているため確認推奨。'
        elif len(b_blocks) > 1 or len(c_blocks) > 1:
            note += '複数変更ブロックがあるため確認推奨。'
        else:
            note += '非重複の単純差分として自動反映。'

        if transcode_notes:
            note += f' encoding_policy={transcode_notes[-1]}'

        rows.append({
            'rel_path': rel_path,
            'merge_type': merge_type,
            'risk_level': risk,
            'applied_policy': 'CベースにA→B差分を適用。重複時もB特注差分をDへ反映しログ化',
            'function_name': function_name,
            'b_change_block_count': str(len(b_blocks)),
            'c_change_block_count': str(len(c_blocks)),
            'overlap_exists': str(bool(overlap_exists)).lower(),
            'b_range': _line_range_1based(bb.other_start, bb.other_end),
            'c_range': c_range,
            'applied_to_d': 'true',
            'c_backup_path': c_backup_rel,
            'note': note,
        })

    ensure_parent(dst)
    # conflict patch反映はDを実際に更新するため、Cコピー由来のreadonlyを解除してから保存する。
    make_modified_d_target_writable(dst, reason='conflict_patch_apply:before_write')
    dst.write_bytes(b''.join(d_lines))
    make_modified_d_target_writable(dst, reason='conflict_patch_apply:after_write')
    out_enc = c_enc if c_enc else 'bytes'
    out_enc_source = 'C-base+B-blocks-transcoded-if-needed'
    print(
        f'[ENCODING] save D text block-transcode: {dst} '
        f'source={out_enc_source} A={a_enc}/score={a_score} B={b_enc}/score={b_score} C={c_enc}/score={c_score}'
    )

    for r in rows:
        r['encoding_A'] = a_enc
        r['encoding_B'] = b_enc
        r['encoding_C'] = c_enc
        r['encoding_D'] = out_enc
        r['encoding_D_source'] = out_enc_source

    high = sum(1 for r in rows if r.get('risk_level') == 'high')
    medium = sum(1 for r in rows if r.get('risk_level') == 'medium')
    low = sum(1 for r in rows if r.get('risk_level') == 'low')
    return rows, f'conflict_D反映: CベースにA→B特注差分を適用。blocks={len(rows)}, high={high}, medium={medium}, low={low}, Cバックアップ={c_backup_rel or "なし"}'


# ============================================================
# post mismatch check helpers
# ============================================================

def _post_norm_rel(rel_path: str) -> str:
    return str(rel_path or '').replace('\\', '/').strip('/')


def _post_safe_report_name(rel_path: str) -> str:
    s = _post_norm_rel(rel_path)
    for ch in '<>:"|?*':
        s = s.replace(ch, '_')
    s = s.replace('/', '__')
    return (s or 'unknown') + '.html'


def _post_read_csv_dicts(path: Path) -> list[dict[str, str]]:
    if not path.exists():
        return []
    with path.open('r', encoding='utf-8-sig', newline='') as f:
        return [dict(row) for row in csv.DictReader(f)]


def _post_write_csv_dicts(path: Path, rows: list[dict[str, Any]], fieldnames: list[str]) -> None:
    ensure_parent(path)
    with path.open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for row in rows:
            writer.writerow({k: row.get(k, '') for k in fieldnames})


def _post_run_winmerge_report(winmerge_exe: str, left: Path, right: Path, report_path: Path) -> tuple[bool, str]:
    if not winmerge_exe:
        return False, 'WinMerge未指定のためHTML出力をスキップ'
    exe = Path(winmerge_exe)
    if not exe.exists():
        return False, f'WinMergeが存在しません: {exe}'
    ensure_parent(report_path)
    cmd = [str(exe), '/noninteractive', '/minimize', '/u', '/t', 'Text', str(left), str(right), '/or', str(report_path)]
    try:
        result = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding='utf-8', errors='replace')
    except Exception as e:
        return False, f'WinMerge実行失敗: {e}'
    if report_path.exists():
        return True, f'returncode={result.returncode}'
    stderr = (result.stderr or '').replace('\n', ' ')[:500]
    stdout = (result.stdout or '').replace('\n', ' ')[:500]
    return False, f'HTML未生成 returncode={result.returncode} stderr={stderr} stdout={stdout}'


def _post_strip_html_cell(cell_html: str) -> str:
    """
    WinMerge HTMLのセルから表示テキストだけを取り出す。

    WinMergeのHTMLは <span class="..."> や <wbr>、&nbsp; を多用するため、
    単純なタグ除去だけだと比較しづらい。ここで人が見る文字列に寄せる。
    """
    t = re.sub(r'<br\s*/?>', '\n', cell_html, flags=re.IGNORECASE)
    t = re.sub(r'<wbr\s*/?>', '', t, flags=re.IGNORECASE)
    t = re.sub(r'<.*?>', '', t, flags=re.DOTALL)
    t = html.unescape(t or '')
    t = t.replace('\xa0', ' ')
    return t.strip()


def _post_is_winmerge_changed_row(tr_html: str) -> bool:
    """
    WinMerge File Compare Report の差分行かどうかを判定する。

    今回確認したWinMerge HTMLでは、差分行は次のように表現される。
      - 行番号セルに <a id="d1" href="#d1">.</a> が入る
      - 差分セルに background-color: #efcb05 などのインラインstyleが入る
      - 文字単位差分は sf17b16 / sf17b18 などの class で表現される

    以前のロジックは diff/add/change などのclassだけを探していたため、
    この形式のWinMerge HTMLでは差分行を拾えなかった。
    """
    low = tr_html.lower()

    if re.search(r'<a\s+[^>]*id=["\']d\d+["\']', low):
        return True

    # WinMergeの差分背景。環境によって空白や表記揺れがあるため広めに見る。
    changed_color_patterns = [
        '#efcb05',  # 今回のWinMerge差分行の黄色
        '#ffa0a0',  # 削除/変更系で使われることがある
        '#f1e2ad',
        '#ffaa82',
        '#c8816c',
    ]
    if any(c in low for c in changed_color_patterns):
        return True

    # WinMergeの行内差分は、sf17b16 / sf17b18 / sf17b19 のような
    # class名で表現されることがある。
    # 前PCでは濃い黄色(#efcb05)中心だったが、別PCでは薄黄色・行内差分classのみ
    # になるケースがあり、これを拾えないと no_diff_or_parse_failed が多発する。
    if re.search(r'class=["\'][^"\']*\bsf\d+b(?:16|18|19)i?\b', low):
        return True

    # 念のため、古い分類ロジックで想定していたclass名も残す。
    if any(k in low for k in ['diff', 'add', 'sub', 'chg', 'change', 'delete', 'insert']):
        return True

    return False


def _post_extract_diff_texts_from_html(html_path: Path) -> list[tuple[str, str]]:
    """
    WinMerge HTMLから左右差分らしきテキストを抽出する。

    対応する主なHTML構造:
      1. WinMerge File Compare Report形式
         <td class="ln">...</td><td>LEFT</td><td class="ln">...</td><td>RIGHT</td>
      2. difflib等の一般的なdiff table形式

    戻り値は [(left_text, right_text), ...]。
    """
    raw = html_path.read_text(encoding='utf-8', errors='replace')
    tr_blocks = re.findall(r'<tr\b.*?</tr>', raw, flags=re.IGNORECASE | re.DOTALL)
    pairs: list[tuple[str, str]] = []

    for tr in tr_blocks:
        if not _post_is_winmerge_changed_row(tr):
            continue

        cells = re.findall(r'<t[dh]\b.*?>(.*?)</t[dh]>', tr, flags=re.IGNORECASE | re.DOTALL)
        if len(cells) < 2:
            continue

        # WinMerge File Compare Report は基本的に4セル構造:
        #   [左行番号, 左本文, 右行番号, 右本文]
        if len(cells) >= 4:
            left = _post_strip_html_cell(cells[1])
            right = _post_strip_html_cell(cells[3])
        else:
            texts = [_post_strip_html_cell(c) for c in cells]
            texts = [x for x in texts if x]
            if len(texts) < 2:
                continue
            left = texts[-2]
            right = texts[-1]

        if left != right:
            pairs.append((left, right))

    return pairs

def _post_classify_diff_pairs(pairs: list[tuple[str, str]]) -> tuple[str, str, int, str]:
    if not pairs:
        return 'no_diff_or_parse_failed', 'unknown', 0, '差分行をHTMLから抽出できませんでした'

    changed_count = len(pairs)

    def norm_ws(s: str) -> str:
        return re.sub(r'\s+', '', s or '')

    def joined_text() -> str:
        return '\n'.join((l or '') + '\n' + (r or '') for l, r in pairs)

    # ------------------------------------------------------------
    # WinMergeでよく出る履歴ヘッダ差分を低リスクとして分類する。
    # 例: $Id / $Revision / $Date / $Modtime / $Author / $Workfile
    # これらはタイムライン差・リビジョン差であることが多く、
    # 実コード差分とは分けて確認しやすくする。
    # ------------------------------------------------------------
    revision_tokens = ['$id', '$revision', '$date', '$modtime', '$author', '$workfile']
    combined_lower = joined_text().lower()
    revision_hit_count = sum(1 for token in revision_tokens if token in combined_lower)
    if revision_hit_count >= 1:
        # 全差分がコメント/ヘッダ行中心、または日付・番号中心なら revision_header_diff とする。
        comment_or_header_re = re.compile(r'^\s*(//|/\*|\*|#|<!--|;|\$)', re.IGNORECASE)
        date_time_re_for_revision = re.compile(
            r'(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}|\d{1,2}:\d{2}(:\d{2})?|\b\d+\.\d+\.\d+\b)'
        )
        header_like = 0
        for l, r in pairs:
            ll = (l or '').strip()
            rr = (r or '').strip()
            if (
                comment_or_header_re.match(ll)
                or comment_or_header_re.match(rr)
                or date_time_re_for_revision.search(ll)
                or date_time_re_for_revision.search(rr)
            ):
                header_like += 1
        if header_like >= max(1, changed_count // 2):
            return 'revision_header_diff', 'low', changed_count, 'Revision/Date/Author等の履歴ヘッダ差分の可能性が高い'

    if all(norm_ws(l) == norm_ws(r) for l, r in pairs):
        return 'whitespace_only', 'low', changed_count, '空白・タブ・インデント差のみの可能性が高い'

    comment_re = re.compile(r'^\s*(//|/\*|\*|#|<!--|;)')
    if all(comment_re.match((l or '').strip()) or comment_re.match((r or '').strip()) for l, r in pairs):
        return 'comment_only', 'low', changed_count, 'コメント行のみの差分の可能性が高い'

    date_time_re = re.compile(r'(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}|\d{1,2}:\d{2}(:\d{2})?|\b\d+\.\d+\.\d+\b)')
    date_like_count = sum(1 for l, r in pairs if date_time_re.search(l or '') or date_time_re.search(r or ''))
    if date_like_count > 0 and date_like_count >= max(1, changed_count // 2):
        return 'numeric_or_date_like', 'medium', changed_count, '日付・時刻・バージョン・数値系の差分が中心の可能性あり'

    if changed_count >= 30:
        return 'large_content_diff', 'high', changed_count, '差分ブロックが多く、内容確認推奨'

    return 'content_diff', 'high', changed_count, '実コード・実テキスト内容の差分の可能性が高い'


def _post_read_text_for_direct_diff(path: Path) -> str:
    """
    WinMerge HTML解析が失敗した場合のフォールバック用。
    生成D / sampleD の実ファイルを直接読み、差分分類に使う。

    WinMerge HTMLはPCや設定により色・class表現が変わるため、
    HTMLから差分行を拾えないことがある。
    その場合でも validate_report.csv が mismatch なら実ファイルには差分があるため、
    直接ファイル比較で一次分類する。
    """
    for enc in ('utf-8-sig', 'utf-8', 'cp932'):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
        except Exception:
            break

    try:
        return path.read_text(encoding='cp932', errors='replace')
    except Exception:
        return path.read_text(encoding='utf-8', errors='replace')


def _post_extract_diff_texts_from_files(left_path: Path, right_path: Path, max_pairs: int = 500) -> list[tuple[str, str]]:
    """
    WinMerge HTMLから差分行を抽出できなかった場合に、
    生成DとsampleDを直接比較して差分ペアを作る。

    戻り値は _post_classify_diff_pairs() に渡せる [(left, right), ...]。
    """
    left_lines = _post_read_text_for_direct_diff(left_path).splitlines()
    right_lines = _post_read_text_for_direct_diff(right_path).splitlines()

    pairs: list[tuple[str, str]] = []
    sm = difflib.SequenceMatcher(None, left_lines, right_lines, autojunk=False)

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == 'equal':
            continue

        left_block = left_lines[i1:i2]
        right_block = right_lines[j1:j2]
        max_len = max(len(left_block), len(right_block))

        for k in range(max_len):
            left = left_block[k] if k < len(left_block) else ''
            right = right_block[k] if k < len(right_block) else ''
            if left != right:
                pairs.append((left, right))

            if len(pairs) >= max_pairs:
                return pairs

    return pairs


def _post_write_winmerge_index(rows: list[dict[str, Any]], class_rows: list[dict[str, Any]], index_path: Path) -> None:
    class_map = {str(r.get('report_html', '')): r for r in class_rows}
    ok_count = sum(1 for r in rows if r.get('status') == 'OK')
    skip_count = sum(1 for r in rows if r.get('status') == 'SKIP')
    error_count = sum(1 for r in rows if r.get('status') == 'ERROR')
    tr_list = []
    for row in rows:
        status = str(row.get('status', ''))
        rel_path = str(row.get('rel_path', ''))
        report = str(row.get('report', ''))
        note = str(row.get('note', ''))
        cls = class_map.get(report, {})
        risk = str(cls.get('risk_level', ''))
        diff_type = str(cls.get('diff_type', ''))
        changed = str(cls.get('changed_line_count', ''))
        reason = str(cls.get('reason', ''))
        status_class = 'ok' if status == 'OK' else ('skip' if status == 'SKIP' else 'error')
        risk_class = 'risk_low' if risk == 'low' else ('risk_medium' if risk == 'medium' else ('risk_high' if risk == 'high' else ''))
        report_cell = f'<a href="{html.escape(report)}" target="_blank">open</a>' if report else '-'
        tr_list.append(
            '<tr>'
            f'<td class="{status_class}">{html.escape(status)}</td>'
            f'<td class="mono">{html.escape(rel_path)}</td>'
            f'<td>{report_cell}</td>'
            f'<td class="{risk_class}">{html.escape(risk)}</td>'
            f'<td>{html.escape(diff_type)}</td>'
            f'<td>{html.escape(changed)}</td>'
            f'<td class="mono">{html.escape(reason)}</td>'
            f'<td class="mono">{html.escape(note)}</td>'
            '</tr>'
        )
    page = f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<title>Post mismatch check - WinMerge reports</title>
<style>
body {{ font-family: "Yu Gothic UI", Meiryo, Segoe UI, sans-serif; margin: 20px; background: #f7f7f7; color: #222; }}
.summary {{ background: #fff; border: 1px solid #ddd; padding: 12px 14px; margin-bottom: 16px; }}
table {{ border-collapse: collapse; width: 100%; background: #fff; }}
th, td {{ border: 1px solid #ccc; padding: 6px 8px; vertical-align: top; }}
th {{ background: #eee; position: sticky; top: 0; }}
.mono {{ font-family: Consolas, "Courier New", monospace; word-break: break-all; }}
.ok {{ color: #166534; font-weight: bold; }}
.skip {{ color: #b45309; font-weight: bold; }}
.error {{ color: #b91c1c; font-weight: bold; }}
.risk_low {{ color: #166534; font-weight: bold; }}
.risk_medium {{ color: #b45309; font-weight: bold; }}
.risk_high {{ color: #b91c1c; font-weight: bold; }}
</style>
</head>
<body>
<h1>Post mismatch check - WinMerge reports</h1>
<div class="summary">
<div>対象件数: {len(rows)}</div>
<div>OK: {ok_count}</div>
<div>SKIP: {skip_count}</div>
<div>ERROR: {error_count}</div>
<div>分類CSV: winmerge_diff_classification.csv</div>
</div>
<table>
<thead><tr><th>Status</th><th>rel_path</th><th>Report</th><th>Risk</th><th>Diff type</th><th>Changed count</th><th>Class reason</th><th>Note</th></tr></thead>
<tbody>
{''.join(tr_list)}
</tbody>
</table>
</body>
</html>
"""
    ensure_parent(index_path)
    index_path.write_text(page, encoding='utf-8')


def run_post_mismatch_check(
    *,
    report_dir: Path,
    out_d: Path,
    sample_d: Optional[Path],
    filtered_sample_d: Optional[Path],
    winmerge_exe: str,
    target_action: str = 'apply_b_change_to_c',
    max_reports: int = 0,
    classify_html: bool = True,
) -> None:
    print('')
    print('=== post mismatch check ===')
    merge_csv = report_dir / 'merge_report.csv'
    validate_csv = report_dir / 'validate_report.csv'
    if not merge_csv.exists():
        print(f'[POST-SKIP] merge_report.csv が無いため後処理をスキップ: {merge_csv}')
        return
    if not validate_csv.exists():
        print(f'[POST-SKIP] validate_report.csv が無いため後処理をスキップ: {validate_csv}')
        return
    validate_rows_all = _post_read_csv_dicts(validate_csv)

    # validate_report.csv 全体の match / mismatch / total を集計する。
    #
    # extra_in_generated は、
    #   生成Dには存在するが、期待値D / filtered_sample_d には存在しない
    # という状態。
    #
    # 今回のStep1評価では、PQ/sysbld など対象スコープ外ファイルが
    # generated_D に残っているだけで other として大量に出るため、
    # post mismatch check の集計対象からは除外する。
    #
    # ただし validate_report.csv 自体には元情報として残しておく。
    validate_rows = []
    skipped_extra_in_generated = 0

    for r in validate_rows_all:
        status = str(r.get('validate', '')).strip().lower()

        if status == 'extra_in_generated':
            skipped_extra_in_generated += 1
            continue

        validate_rows.append(r)

    validate_total = len(validate_rows)
    validate_match_total = sum(
        1 for r in validate_rows
        if str(r.get('validate', '')).strip().lower() == 'match'
    )
    validate_mismatch_total = sum(
        1 for r in validate_rows
        if str(r.get('validate', '')).strip().lower() == 'mismatch'
    )
    validate_other_total = validate_total - validate_match_total - validate_mismatch_total

    merge_rows = _post_read_csv_dicts(merge_csv)
    merge_map: dict[str, dict[str, str]] = {}
    for row in merge_rows:
        rel = _post_norm_rel(row.get('rel_path', ''))
        if rel:
            merge_map[rel] = row
    mismatch_rows: list[dict[str, Any]] = []
    summary_counts: dict[tuple[str, str], int] = {}
    for vrow in validate_rows:
        if str(vrow.get('validate', '')) != 'mismatch':
            continue
        rel = _post_norm_rel(vrow.get('rel_path', ''))
        mrow = merge_map.get(rel, {})
        action = str(mrow.get('action', ''))
        kind = str(mrow.get('kind', ''))
        out_row = dict(vrow)
        out_row.update({'kind': kind, 'action': action, 'reason': mrow.get('reason', ''), 'note': mrow.get('note', '')})
        mismatch_rows.append(out_row)
        summary_counts[(action, kind)] = summary_counts.get((action, kind), 0) + 1
    mismatch_check_csv = report_dir / 'mismatch_action_check.csv'
    mismatch_summary_csv = report_dir / 'mismatch_action_summary.csv'
    mismatch_fields = ['rel_path', 'validate', 'kind', 'action', 'reason', 'note']
    _post_write_csv_dicts(mismatch_check_csv, mismatch_rows, mismatch_fields)
    summary_rows = []
    for (action, kind), count in sorted(summary_counts.items(), key=lambda x: x[1], reverse=True):
        pct_of_mismatch = (count / validate_mismatch_total * 100.0) if validate_mismatch_total else 0.0
        pct_of_total = (count / validate_total * 100.0) if validate_total else 0.0
        summary_rows.append({
            'summary_type': 'action',
            'action': action,
            'kind': kind,
            'count': count,
            'match_total': validate_match_total,
            'mismatch_total': validate_mismatch_total,
            'validate_total': validate_total,
            'percent_of_mismatch': f'{pct_of_mismatch:.2f}',
            'percent_of_total': f'{pct_of_total:.2f}',
        })

    # CSV末尾に全体集計行も入れる。
    # Excelで開いたときに、match/mismatch/total が同じ表の中で確認できる。
    summary_rows.extend([
        {
            'summary_type': 'TOTAL_MATCH',
            'action': 'match',
            'kind': 'all',
            'count': validate_match_total,
            'match_total': validate_match_total,
            'mismatch_total': validate_mismatch_total,
            'validate_total': validate_total,
            'percent_of_mismatch': '',
            'percent_of_total': f'{(validate_match_total / validate_total * 100.0) if validate_total else 0.0:.2f}',
        },
        {
            'summary_type': 'TOTAL_MISMATCH',
            'action': 'mismatch',
            'kind': 'all',
            'count': validate_mismatch_total,
            'match_total': validate_match_total,
            'mismatch_total': validate_mismatch_total,
            'validate_total': validate_total,
            'percent_of_mismatch': '100.00' if validate_mismatch_total else '0.00',
            'percent_of_total': f'{(validate_mismatch_total / validate_total * 100.0) if validate_total else 0.0:.2f}',
        },
    ])

    if validate_other_total:
        summary_rows.append({
            'summary_type': 'TOTAL_OTHER',
            'action': 'other',
            'kind': 'all',
            'count': validate_other_total,
            'match_total': validate_match_total,
            'mismatch_total': validate_mismatch_total,
            'validate_total': validate_total,
            'percent_of_mismatch': '',
            'percent_of_total': f'{(validate_other_total / validate_total * 100.0) if validate_total else 0.0:.2f}',
        })

    summary_fields = [
        'summary_type',
        'action',
        'kind',
        'count',
        'match_total',
        'mismatch_total',
        'validate_total',
        'percent_of_mismatch',
        'percent_of_total',
    ]
    _post_write_csv_dicts(mismatch_summary_csv, summary_rows, summary_fields)
    print(f'[POST] mismatch詳細: {mismatch_check_csv}')
    print(f'[POST] action別集計: {mismatch_summary_csv}')

    print('[POST] validate total summary:')
    print(f'  match:    {validate_match_total}/{validate_total}')
    print(f'  mismatch: {validate_mismatch_total}/{validate_total}')
    if validate_other_total:
        print(f'  other:    {validate_other_total}/{validate_total}')
    if skipped_extra_in_generated:
        print(f'  skipped extra_in_generated: {skipped_extra_in_generated}')

    action_summary_rows = [r for r in summary_rows if r.get('summary_type') == 'action']
    if action_summary_rows:
        print('[POST] mismatch action summary:')
        for row in action_summary_rows:
            print(
                f"  {row['action']} / {row['kind']}: "
                f"{row['count']}/{validate_mismatch_total} mismatch "
                f"({row['count']}/{validate_total} total)"
            )
    else:
        print('[POST] mismatch はありません。')
    target_rows = [r for r in mismatch_rows if str(r.get('action', '')) == target_action]
    if max_reports and max_reports > 0:
        target_rows = target_rows[:max_reports]
    safe_action = re.sub(r'[^0-9A-Za-z_\-]+', '_', target_action) or 'target_action'
    target_csv = report_dir / f'{safe_action}_mismatch.csv'
    _post_write_csv_dicts(target_csv, target_rows, mismatch_fields)
    print(f'[POST] {target_action} mismatch: {target_csv} 件数={len(target_rows)}')
    if not target_rows:
        print('[POST] WinMerge HTML出力対象が無いため終了します。')
        return
    sample_root = filtered_sample_d if filtered_sample_d and filtered_sample_d.exists() else sample_d
    if sample_root is None or not sample_root.exists():
        print('[POST-SKIP] sample_d が無いため WinMerge HTML出力をスキップします。')
        return
    out_dir = report_dir / f'winmerge_reports_{safe_action}_mismatch'
    out_dir.mkdir(parents=True, exist_ok=True)
    export_rows: list[dict[str, Any]] = []
    class_rows: list[dict[str, Any]] = []
    print(f'[POST] WinMerge HTML出力先: {out_dir}')
    for idx, row in enumerate(target_rows, start=1):
        rel = _post_norm_rel(row.get('rel_path', ''))
        p_gen = out_d / rel
        p_sample = sample_root / rel
        report_name = _post_safe_report_name(rel)
        report_path = out_dir / report_name
        print(f'[POST {idx}/{len(target_rows)}] {rel}')
        if not p_gen.exists() or not p_sample.exists():
            note = f'generated_exists={p_gen.exists()}, sample_exists={p_sample.exists()} | generated={p_gen} | sample={p_sample}'
            export_rows.append({'status': 'SKIP', 'rel_path': rel, 'report': '', 'note': note})
            print(f'  [SKIP] {note}')
            continue
        ok, note = _post_run_winmerge_report(winmerge_exe, p_gen, p_sample, report_path)
        if ok:
            export_rows.append({'status': 'OK', 'rel_path': rel, 'report': report_name, 'note': note})
            print(f'  [OK] {report_name}')
            if classify_html:
                pairs = _post_extract_diff_texts_from_html(report_path)
                diff_type, risk, changed_count, reason = _post_classify_diff_pairs(pairs)

                # WinMerge HTMLはPC/設定により差分表現が異なり、
                # HTMLから差分行を抽出できない場合がある。
                # その場合は、生成DとsampleDの実ファイルを直接比較して分類する。
                if diff_type == 'no_diff_or_parse_failed':
                    direct_pairs = _post_extract_diff_texts_from_files(p_gen, p_sample)
                    direct_type, direct_risk, direct_count, direct_reason = _post_classify_diff_pairs(direct_pairs)

                    if direct_type != 'no_diff_or_parse_failed':
                        diff_type = direct_type
                        risk = direct_risk
                        changed_count = direct_count
                        reason = 'HTML解析フォールバック: 実ファイル直接比較 | ' + direct_reason

                class_rows.append({'rel_path': rel, 'report_html': report_name, 'diff_type': diff_type, 'risk_level': risk, 'changed_line_count': changed_count, 'reason': reason})
        else:
            export_rows.append({'status': 'ERROR', 'rel_path': rel, 'report': '', 'note': note})
            print(f'  [ERROR] {note}')
    export_result_csv = out_dir / 'winmerge_report_export_result.csv'
    _post_write_csv_dicts(export_result_csv, export_rows, ['status', 'rel_path', 'report', 'note'])
    classification_csv = out_dir / 'winmerge_diff_classification.csv'
    if classify_html:
        _post_write_csv_dicts(classification_csv, class_rows, ['rel_path', 'report_html', 'diff_type', 'risk_level', 'changed_line_count', 'reason'])
    index_html = out_dir / 'index.html'
    _post_write_winmerge_index(export_rows, class_rows, index_html)
    print(f'[POST] WinMerge index.html: {index_html}')
    print(f'[POST] WinMerge export CSV: {export_result_csv}')
    if classify_html:
        print(f'[POST] WinMerge分類CSV: {classification_csv}')



# ============================================================
# V14: expected_source / A-B-C状態分析 自動生成
# ============================================================
def _analysis_file_hash(path: Optional[Path]) -> Optional[str]:
    if path is None or not path.exists() or not path.is_file():
        return None
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b''):
            h.update(chunk)
    return h.hexdigest()


def _analysis_read_text_safe(path: Optional[Path]) -> Optional[str]:
    if path is None or not path.exists() or not path.is_file():
        return None
    for enc in ('utf-8-sig', 'utf-8', 'cp932', 'shift_jis'):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
        except Exception:
            return None
    try:
        return path.read_text(encoding='cp932', errors='replace')
    except Exception:
        return None


def _analysis_normalize_text_loose(text: Optional[str]) -> Optional[str]:
    if text is None:
        return None
    lines = text.replace('\r\n', '\n').replace('\r', '\n').split('\n')
    lines = [line.rstrip() for line in lines]
    return '\n'.join(lines).strip()


def _analysis_normalize_text_ignore_ws(text: Optional[str]) -> Optional[str]:
    if text is None:
        return None
    return re.sub(r'\s+', '', text)


def decide_abc_state_for_analysis(h: dict[str, Optional[str]]) -> str:
    """
    A/B/C の存在有無とハッシュ一致関係から、説明用のabc_stateを決める。
    analyze_expected_d_source_all_text.py の考え方をV14内に取り込んだもの。
    """
    a = h.get('A')
    b = h.get('B')
    c = h.get('C')

    a_exists = a is not None
    b_exists = b is not None
    c_exists = c is not None

    if a_exists and b_exists and c_exists:
        if a == b == c:
            return 'A=B=C'
        if a == b and c != a:
            return 'A=B,C_diff'
        if a == c and b != a:
            return 'A=C,B_diff'
        if b == c and a != b:
            return 'B=C,A_diff'
        return 'A/B/C_all_diff'

    if a_exists and not b_exists and c_exists:
        if a == c:
            return 'A_exists_B_deleted_C_exists_A_eq_C'
        return 'A_exists_B_deleted_C_exists_A_diff_C'

    if not a_exists and b_exists and not c_exists:
        return 'B_only'

    if a_exists and b_exists and not c_exists:
        if a == b:
            return 'A=B,C_missing'
        return 'A/B_exist_diff_C_missing'

    if not a_exists and not b_exists and c_exists:
        return 'C_only'

    if not a_exists and b_exists and c_exists:
        if b == c:
            return 'B=C,A_missing'
        return 'B/C_exist_diff_A_missing'

    if a_exists and not b_exists and not c_exists:
        return 'A_only'

    return 'all_missing'


def decide_c_changed_for_analysis(h: dict[str, Optional[str]]) -> str:
    """
    c_changed_only 用のC変更判定。
    C変更あり/なしの判定自体は A と C の比較で決める。
    """
    a = h.get('A')
    c = h.get('C')
    a_exists = a is not None
    c_exists = c is not None

    if a_exists and c_exists:
        return 'no' if a == c else 'yes'
    if a_exists and not c_exists:
        return 'yes'  # C側削除
    if not a_exists and c_exists:
        return 'yes'  # C側追加
    return 'no'


def decide_expected_source_for_analysis(
    h: dict[str, Optional[str]],
    paths: dict[str, Optional[Path]],
) -> tuple[str, str, str]:
    expected = h.get('expected_D')

    if expected is None:
        return 'expected_missing', 'expected_missing', 'expected_missing'

    matches = []
    for key in ('A', 'B', 'C', 'generated_D'):
        if h.get(key) is not None and h[key] == expected:
            matches.append(key)

    if matches:
        expected_source = 'expected_matches_' + '_and_'.join(matches)
    else:
        expected_source = 'expected_unique'

    expected_text = _analysis_normalize_text_loose(_analysis_read_text_safe(paths.get('expected_D')))
    loose_matches = []
    for key in ('A', 'B', 'C', 'generated_D'):
        t = _analysis_normalize_text_loose(_analysis_read_text_safe(paths.get(key)))
        if t is not None and expected_text is not None and t == expected_text:
            loose_matches.append(key)

    if expected_text is None:
        expected_source_loose = 'expected_missing'
    elif loose_matches:
        expected_source_loose = 'expected_loose_matches_' + '_and_'.join(loose_matches)
    else:
        expected_source_loose = 'expected_unique'

    expected_ws = _analysis_normalize_text_ignore_ws(_analysis_read_text_safe(paths.get('expected_D')))
    ws_matches = []
    for key in ('A', 'B', 'C', 'generated_D'):
        t = _analysis_normalize_text_ignore_ws(_analysis_read_text_safe(paths.get(key)))
        if t is not None and expected_ws is not None and t == expected_ws:
            ws_matches.append(key)

    if expected_ws is None:
        expected_source_ignore_ws = 'expected_missing'
    elif ws_matches:
        expected_source_ignore_ws = 'expected_ignore_ws_matches_' + '_and_'.join(ws_matches)
    else:
        expected_source_ignore_ws = 'expected_unique'

    return expected_source, expected_source_loose, expected_source_ignore_ws


def merge_optional_analysis_reports(report_dir: Path, base_df: 'Any') -> 'Any':
    """validate_report と WinMerge分類CSVがあれば分析CSVへ結合する。"""
    try:
        import pandas as pd  # type: ignore
    except Exception:
        return base_df

    out = base_df.copy()
    validate_csv = report_dir / 'validate_report.csv'
    classification_csv = (
        report_dir
        / 'winmerge_reports_apply_b_change_to_c_mismatch'
        / 'winmerge_diff_classification.csv'
    )

    if validate_csv.exists():
        try:
            val = pd.read_csv(validate_csv, encoding='utf-8-sig')
            if 'rel_path' in val.columns:
                val['rel_path_norm'] = val['rel_path'].astype(str).map(normalize_rel_path)
                cols = ['rel_path_norm'] + [
                    c for c in ['validate', 'reason', 'left_exists', 'right_exists']
                    if c in val.columns
                ]
                out = out.merge(val[cols], on='rel_path_norm', how='left', suffixes=('', '_validate'))
        except Exception as e:
            print(f'[ANALYSIS-WARN] validate_report.csv の結合をスキップしました: {e}')

    if classification_csv.exists():
        try:
            cls = pd.read_csv(classification_csv, encoding='utf-8-sig')
            if 'rel_path' in cls.columns:
                cls['rel_path_norm'] = cls['rel_path'].astype(str).map(normalize_rel_path)
                cols = ['rel_path_norm'] + [
                    c for c in ['diff_type', 'risk_level', 'changed_line_count', 'reason']
                    if c in cls.columns
                ]
                cls = cls[cols].rename(columns={'reason': 'diff_reason'})
                out = out.merge(cls, on='rel_path_norm', how='left')
        except Exception as e:
            print(f'[ANALYSIS-WARN] winmerge_diff_classification.csv の結合をスキップしました: {e}')

    return out


def run_expected_source_analysis(
    *,
    report_dir: Path,
    dir_a: Path,
    dir_b: Path,
    dir_c: Path,
    out_d: Path,
    expected_d: Optional[Path],
    logical_index_a: dict[str, str],
    logical_index_b: dict[str, str],
    logical_index_c: dict[str, str],
    sysbld_root_c: str,
    content_scope: str,
) -> None:
    """
    V14標準分析CSVを生成する。

    元になった考え方:
      analyze_expected_d_source_all_text.py
    ただしV14では、sys500/sys600/sysbld aliasに対応するため、
    logical rel_path -> actual rel_path のindexを使ってA/B/C実ファイルを参照する。
    """
    try:
        import pandas as pd  # type: ignore
    except Exception as e:
        print(f'[ANALYSIS-SKIP] pandas が利用できないため分析CSV生成をスキップしました: {e}')
        return

    merge_csv = report_dir / 'merge_report.csv'
    if not merge_csv.exists():
        print(f'[ANALYSIS-SKIP] merge_report.csv が存在しません: {merge_csv}')
        return

    try:
        merge_df = pd.read_csv(merge_csv, encoding='utf-8-sig')
    except Exception as e:
        print(f'[ANALYSIS-SKIP] merge_report.csv を読めません: {e}')
        return

    if 'rel_path' not in merge_df.columns:
        print('[ANALYSIS-SKIP] merge_report.csv に rel_path 列がありません')
        return

    if 'action' not in merge_df.columns:
        merge_df['action'] = ''
    if 'kind' not in merge_df.columns:
        merge_df['kind'] = ''

    merge_df['rel_path_norm'] = merge_df['rel_path'].astype(str).map(normalize_rel_path)

    target_df = merge_df.copy()
    if content_scope == 'text-only':
        target_df = target_df[target_df['rel_path_norm'].map(is_text_rel_path)].copy()

    rows: list[dict[str, Any]] = []
    expected_available = expected_d is not None and expected_d.exists()

    print(f'[ANALYSIS] expected_source / abc_state 分析対象件数: {len(target_df)}')
    if expected_available:
        print(f'[ANALYSIS] expected_D={expected_d}')
    else:
        print('[ANALYSIS] expected_D 未指定または存在なし。expected_source は expected_missing として出力します。')

    for _, r in target_df.iterrows():
        rel = normalize_rel_path(str(r['rel_path_norm']))

        a_path = indexed_path(dir_a, logical_index_a, rel)
        b_path = indexed_path(dir_b, logical_index_b, rel)
        c_path = indexed_path(dir_c, logical_index_c, rel)
        d_rel = output_rel_for_d(rel, logical_index_c, sysbld_root_c)
        generated_d_path = out_d / d_rel
        expected_path = (expected_d / d_rel) if expected_available else None

        paths: dict[str, Optional[Path]] = {
            'A': a_path,
            'B': b_path,
            'C': c_path,
            'generated_D': generated_d_path,
            'expected_D': expected_path,
        }

        hashes = {key: _analysis_file_hash(path) for key, path in paths.items()}
        abc_state = decide_abc_state_for_analysis(hashes)
        c_changed = decide_c_changed_for_analysis(hashes)
        expected_source, expected_source_loose, expected_source_ignore_ws = decide_expected_source_for_analysis(hashes, paths)

        rows.append({
            'rel_path': rel,
            'physical_rel_A': logical_index_a.get(rel, ''),
            'physical_rel_B': logical_index_b.get(rel, ''),
            'physical_rel_C': logical_index_c.get(rel, ''),
            'physical_rel_generated_D': d_rel,
            'action': str(r.get('action', '')),
            'kind': str(r.get('kind', '')),
            'abc_state': abc_state,
            'c_changed': c_changed,

            'A_exists': paths['A'] is not None and paths['A'].exists(),
            'B_exists': paths['B'] is not None and paths['B'].exists(),
            'C_exists': paths['C'] is not None and paths['C'].exists(),
            'generated_D_exists': paths['generated_D'] is not None and paths['generated_D'].exists(),
            'expected_D_exists': paths['expected_D'] is not None and paths['expected_D'].exists(),

            'A_eq_B': hashes['A'] is not None and hashes['A'] == hashes['B'],
            'A_eq_C': hashes['A'] is not None and hashes['A'] == hashes['C'],
            'B_eq_C': hashes['B'] is not None and hashes['B'] == hashes['C'],

            'expected_eq_A': hashes['expected_D'] is not None and hashes['expected_D'] == hashes['A'],
            'expected_eq_B': hashes['expected_D'] is not None and hashes['expected_D'] == hashes['B'],
            'expected_eq_C': hashes['expected_D'] is not None and hashes['expected_D'] == hashes['C'],
            'expected_eq_generated_D': hashes['expected_D'] is not None and hashes['expected_D'] == hashes['generated_D'],

            'expected_source': expected_source,
            'expected_source_loose': expected_source_loose,
            'expected_source_ignore_ws': expected_source_ignore_ws,
        })

    detail = pd.DataFrame(rows)
    if detail.empty:
        print('[ANALYSIS] 分析対象が0件です。空CSVを出力します。')

    detail['rel_path_norm'] = detail['rel_path'].map(normalize_rel_path) if not detail.empty else []
    detail = merge_optional_analysis_reports(report_dir, detail)
    detail = detail.drop(columns=['rel_path_norm'], errors='ignore')

    out_detail = report_dir / 'expected_source_analysis_all_text.csv'
    out_summary_action = report_dir / 'expected_source_summary_by_action.csv'
    out_summary_abc = report_dir / 'expected_source_summary_by_abc_state.csv'
    out_summary_action_diff = report_dir / 'expected_source_summary_by_action_and_diff_type.csv'
    out_abc_count = report_dir / 'abc_state_count.csv'
    out_abc_action = report_dir / 'abc_state_action_summary.csv'

    detail.to_csv(out_detail, index=False, encoding='utf-8-sig')

    if not detail.empty:
        summary_action = (
            detail
            .groupby(['action', 'expected_source'], dropna=False)
            .size()
            .reset_index(name='count')
            .sort_values(['action', 'count'], ascending=[True, False])
        )
        summary_abc = (
            detail
            .groupby(['abc_state', 'c_changed', 'expected_source'], dropna=False)
            .size()
            .reset_index(name='count')
            .sort_values(['abc_state', 'count'], ascending=[True, False])
        )
        abc_count = (
            detail
            .groupby(['abc_state', 'c_changed'], dropna=False)
            .size()
            .reset_index(name='count')
            .sort_values(['abc_state'])
        )
        abc_action = (
            detail
            .groupby(['abc_state', 'c_changed', 'action'], dropna=False)
            .size()
            .reset_index(name='count')
            .sort_values(['abc_state', 'action'])
        )
        if 'diff_type' in detail.columns:
            summary_action_diff = (
                detail
                .groupby(['action', 'diff_type', 'expected_source'], dropna=False)
                .size()
                .reset_index(name='count')
                .sort_values(['action', 'diff_type', 'count'], ascending=[True, True, False])
            )
        else:
            summary_action_diff = pd.DataFrame(columns=['action', 'diff_type', 'expected_source', 'count'])
    else:
        summary_action = pd.DataFrame(columns=['action', 'expected_source', 'count'])
        summary_abc = pd.DataFrame(columns=['abc_state', 'c_changed', 'expected_source', 'count'])
        abc_count = pd.DataFrame(columns=['abc_state', 'c_changed', 'count'])
        abc_action = pd.DataFrame(columns=['abc_state', 'c_changed', 'action', 'count'])
        summary_action_diff = pd.DataFrame(columns=['action', 'diff_type', 'expected_source', 'count'])

    summary_action.to_csv(out_summary_action, index=False, encoding='utf-8-sig')
    summary_abc.to_csv(out_summary_abc, index=False, encoding='utf-8-sig')
    summary_action_diff.to_csv(out_summary_action_diff, index=False, encoding='utf-8-sig')
    abc_count.to_csv(out_abc_count, index=False, encoding='utf-8-sig')
    abc_action.to_csv(out_abc_action, index=False, encoding='utf-8-sig')

    print('[ANALYSIS] 出力完了')
    print(f'[ANALYSIS] 詳細: {out_detail}')
    print(f'[ANALYSIS] A/B/C状態別: {out_summary_abc}')
    print(f'[ANALYSIS] A/B/C状態件数: {out_abc_count}')
    print(f'[ANALYSIS] A/B/C状態×action: {out_abc_action}')



def write_abc_state_explanation_table_xlsx(*, report_dir: Path, merge_mode: str) -> None:
    """
    expected_source_analysis_all_text.csv から、お客様説明用のA/B/C状態別表をExcel出力する。

    smart と c_changed_only は別々の report_dir で実行される前提。
    そのため、この関数は「現在実行したモード単体」の表を作成する。
    """
    detail_csv = report_dir / 'expected_source_analysis_all_text.csv'
    if not detail_csv.exists():
        print(f'[TABLE-SKIP] expected_source_analysis_all_text.csv が存在しないため表作成をスキップ: {detail_csv}')
        return

    if openpyxl is None:
        print('[TABLE-SKIP] openpyxl が利用できないため説明用Excel表を作成できません。')
        return

    try:
        from openpyxl import Workbook  # type: ignore
        from openpyxl.styles import Font, PatternFill, Border, Side, Alignment  # type: ignore
        from openpyxl.utils import get_column_letter  # type: ignore
    except Exception as e:
        print(f'[TABLE-SKIP] openpyxl import 失敗: {e}')
        return

    state_order = [
        'A=B=C',
        'A=B,C_diff',
        'A=C,B_diff',
        'B=C,A_diff',
        'A/B/C_all_diff',
        'A_exists_B_deleted_C_exists_A_eq_C',
        'A_exists_B_deleted_C_exists_A_diff_C',
        'B_only',
        'A=B,C_missing',
        'C_only',
    ]

    state_label = {
        'A=B=C': 'A = B = C',
        'A=B,C_diff': 'A = B、Cが異なる',
        'A=C,B_diff': 'A = C、Bが異なる',
        'B=C,A_diff': 'B = C、Aが異なる',
        'A/B/C_all_diff': 'A/B/Cすべて異なる',
        'A_exists_B_deleted_C_exists_A_eq_C': 'AにありBで削除、Cに存在（A=C）',
        'A_exists_B_deleted_C_exists_A_diff_C': 'AにありBで削除、Cに存在（A≠C）',
        'B_only': 'A/Cに無くBのみ存在',
        'A=B,C_missing': 'AとBが同一でCに無い',
        'C_only': 'A/Bに無くCのみ存在',
        'A/B_exist_diff_C_missing': 'A/Bに存在し内容差あり、Cに無い',
        'B=C,A_missing': 'Aに無くB=C',
        'B/C_exist_diff_A_missing': 'Aに無くB/Cに存在し内容差あり',
        'A_only': 'Aのみに存在',
        'all_missing': 'A/B/Cすべて無し',
    }

    state_note = {
        'A=B=C': 'C変更なし。Cベースのため結果はC維持。',
        'A=B,C_diff': 'A→B差分なし。C側変更あり。',
        'A=C,B_diff': 'C変更なし。smartではB特注差分反映、c_changed_onlyでは反映しない。',
        'B=C,A_diff': 'C側変更あり。結果としてC維持。',
        'A/B/C_all_diff': 'C側変更あり。競合確認対象。',
        'A_exists_B_deleted_C_exists_A_eq_C': 'C変更なし。smartではB側削除反映、c_changed_onlyでは削除しない。',
        'A_exists_B_deleted_C_exists_A_diff_C': 'C側変更あり。B側削除とC側変更が衝突するため確認対象。',
        'B_only': 'C変更なし。smartではBのみ追加、c_changed_onlyでは追加しない。',
        'A=B,C_missing': 'C側削除。C変更あり。',
        'C_only': 'C側追加。C変更あり。',
    }


    default_c_changed_by_state = {
        'A=B=C': 'no',
        'A=B,C_diff': 'yes',
        'A=C,B_diff': 'no',
        'B=C,A_diff': 'yes',
        'A/B/C_all_diff': 'yes',
        'A_exists_B_deleted_C_exists_A_eq_C': 'no',
        'A_exists_B_deleted_C_exists_A_diff_C': 'yes',
        'B_only': 'no',
        'A=B,C_missing': 'yes',
        'C_only': 'yes',
    }

    def c_changed_jp(value: str) -> str:
        return 'あり' if str(value).strip().lower() == 'yes' else 'なし'

    def target_count_for_mode(count: int, c_changed: str) -> int:
        if merge_mode == 'c_changed_only':
            return count if str(c_changed).strip().lower() == 'yes' else 0
        # smart/conservative は通常ルールの処理件数として今回件数を出す
        return count

    rows_by_state: dict[str, dict[str, Any]] = {}
    action_counts: dict[tuple[str, str], int] = {}

    with detail_csv.open('r', encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        for row in reader:
            st = str(row.get('abc_state', '') or '').strip() or 'unknown'
            cchg = str(row.get('c_changed', '') or '').strip().lower() or 'no'
            act = str(row.get('action', '') or '').strip() or '(blank)'
            if st not in rows_by_state:
                rows_by_state[st] = {'count': 0, 'c_changed_values': set(), 'actions': {}}
            rows_by_state[st]['count'] += 1
            rows_by_state[st]['c_changed_values'].add(cchg)
            rows_by_state[st]['actions'][act] = rows_by_state[st]['actions'].get(act, 0) + 1
            action_counts[(st, act)] = action_counts.get((st, act), 0) + 1

    # お客様説明用の表では、今回0件だったパターンも含めて、
    # A/B/Cの状態パターンを毎回すべて表示する。
    # これにより、実行データに該当がない場合でも「0件」として説明できる。
    ordered_states = list(state_order)
    ordered_states += sorted(s for s in rows_by_state.keys() if s not in set(state_order))

    wb = Workbook()
    ws = wb.active
    ws.title = '説明用表'

    title = f'A/B/C状態別 {merge_mode} モード説明表'
    ws['A1'] = title
    ws['A2'] = f'作成日時: {time.strftime("%Y-%m-%d %H:%M:%S")}'
    ws['A3'] = f'元CSV: {detail_csv.name}'
    ws['A4'] = '注: smart側は「通常ルールで処理した件数」、c_changed_only側は「C変更ありとして反映/確認対象にした件数」を示します。'

    headers = [
        'A/B/Cの状態',
        'C変更判定',
        '今回件数',
        'action',
        f'{merge_mode} 対象件数',
        'モード上の扱い',
        '備考',
    ]
    start_row = 6
    for col, h in enumerate(headers, 1):
        ws.cell(start_row, col).value = h

    for r_idx, st in enumerate(ordered_states, start_row + 1):
        data = rows_by_state.get(st, {'count': 0, 'c_changed_values': set(), 'actions': {}})
        count = int(data['count'])
        c_vals = sorted(data['c_changed_values'])
        if c_vals:
            cchg = c_vals[0] if len(c_vals) == 1 else '/'.join(c_vals)
        else:
            # 0件行でもC変更判定が分かるよう、状態定義から既定値を入れる。
            cchg = default_c_changed_by_state.get(st, 'no')
        action_text = ', '.join(f'{a}:{n}' for a, n in sorted(data['actions'].items())) if data['actions'] else '-'
        target_count = target_count_for_mode(count, cchg)

        if merge_mode == 'c_changed_only':
            handling = 'C変更ありのため対象' if cchg == 'yes' else 'C変更なしのため対象外'
        else:
            handling = '通常ルールで処理'

        values = [
            state_label.get(st, st),
            c_changed_jp(cchg),
            count,
            action_text,
            target_count,
            handling,
            state_note.get(st, ''),
        ]
        for col, v in enumerate(values, 1):
            ws.cell(r_idx, col).value = v

    # 合計行
    total_row = start_row + 1 + len(ordered_states)
    ws.cell(total_row, 1).value = '合計'
    ws.cell(total_row, 3).value = f'=SUM(C{start_row+1}:C{total_row-1})'
    ws.cell(total_row, 5).value = f'=SUM(E{start_row+1}:E{total_row-1})'

    # action内訳シート
    ws2 = wb.create_sheet('action内訳')
    ws2_headers = ['abc_state', 'A/B/Cの状態', 'C変更判定', 'action', 'count']
    for col, h in enumerate(ws2_headers, 1):
        ws2.cell(1, col).value = h

    row2 = 2
    for st in ordered_states:
        data = rows_by_state.get(st, {'count': 0, 'c_changed_values': set(), 'actions': {}})
        c_vals = sorted(data['c_changed_values'])
        if c_vals:
            cchg = c_vals[0] if len(c_vals) == 1 else '/'.join(c_vals)
        else:
            cchg = default_c_changed_by_state.get(st, 'no')
        if data['actions']:
            for act, cnt in sorted(data['actions'].items()):
                ws2.cell(row2, 1).value = st
                ws2.cell(row2, 2).value = state_label.get(st, st)
                ws2.cell(row2, 3).value = c_changed_jp(cchg)
                ws2.cell(row2, 4).value = act
                ws2.cell(row2, 5).value = cnt
                row2 += 1
        else:
            ws2.cell(row2, 1).value = st
            ws2.cell(row2, 2).value = state_label.get(st, st)
            ws2.cell(row2, 3).value = c_changed_jp(cchg)
            ws2.cell(row2, 4).value = '-'
            ws2.cell(row2, 5).value = 0
            row2 += 1

    # 体裁
    dark = '1F4E78'
    header_fill = PatternFill('solid', fgColor=dark)
    title_fill = PatternFill('solid', fgColor='D9EAF7')
    total_fill = PatternFill('solid', fgColor='FFF2CC')
    yes_fill = PatternFill('solid', fgColor='E2F0D9')
    no_fill = PatternFill('solid', fgColor='FCE4D6')
    thin = Side(style='thin', color='B7B7B7')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for sheet in (ws, ws2):
        sheet.freeze_panes = 'A7' if sheet.title == '説明用表' else 'A2'
        max_row = sheet.max_row
        max_col = sheet.max_column
        for row in sheet.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
            for cell in row:
                cell.alignment = Alignment(vertical='top', wrap_text=True)
                cell.border = border
                cell.font = Font(name='Yu Gothic')
        header_row = start_row if sheet.title == '説明用表' else 1
        for cell in sheet[header_row]:
            cell.fill = header_fill
            cell.font = Font(name='Yu Gothic', color='FFFFFF', bold=True)
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        if sheet.title == '説明用表':
            sheet.merge_cells('A1:G1')
            sheet['A1'].font = Font(name='Yu Gothic', size=15, bold=True)
            sheet['A1'].fill = title_fill
            sheet['A1'].alignment = Alignment(horizontal='center')
            for rr in range(2, 5):
                sheet.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=7)
                sheet.cell(rr, 1).fill = title_fill
            for rr in range(start_row + 1, total_row):
                if sheet.cell(rr, 2).value == 'あり':
                    sheet.cell(rr, 2).fill = yes_fill
                else:
                    sheet.cell(rr, 2).fill = no_fill
                if int(sheet.cell(rr, 5).value or 0) == 0:
                    sheet.cell(rr, 5).fill = no_fill
                else:
                    sheet.cell(rr, 5).fill = yes_fill
            for cell in sheet[total_row]:
                cell.fill = total_fill
                cell.font = Font(name='Yu Gothic', bold=True)

    widths = {
        'A': 34, 'B': 12, 'C': 10, 'D': 26, 'E': 18, 'F': 24, 'G': 48,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    ws2_widths = {'A': 34, 'B': 34, 'C': 12, 'D': 24, 'E': 10}
    for col, width in ws2_widths.items():
        ws2.column_dimensions[col].width = width

    for rr in range(1, ws.max_row + 1):
        ws.row_dimensions[rr].height = 22 if rr >= start_row else 20
    ws.row_dimensions[1].height = 28

    out_xlsx = report_dir / f'abc_state_explanation_table_{merge_mode}.xlsx'
    try:
        wb.save(out_xlsx)
        print(f'[TABLE] お客様説明用A/B/C状態別表: {out_xlsx}')
    except Exception as e:
        print(f'[TABLE-WARN] 説明用Excel表の保存に失敗しました: {e}')


def write_smart_vs_c_changed_only_one_page_summary_xlsx(*, report_dir: Path, merge_mode: str) -> None:
    """
    smart と c_changed_only の説明用表を横並びにした1枚サマリーを作成する。

    前提:
      - smart / c_changed_only は別report_dirで実行される
      - 両方のreport_dirに expected_source_analysis_all_text.csv が存在する

    出力:
      - report_dir/smart_vs_c_changed_only_one_page_summary.xlsx
      - 可能なら親フォルダにも同名でコピー保存
    """
    if openpyxl is None:
        print('[SUMMARY-SKIP] openpyxl が利用できないため1枚サマリーを作成できません。')
        return

    try:
        from openpyxl import Workbook  # type: ignore
        from openpyxl.styles import Font, PatternFill, Border, Side, Alignment  # type: ignore
    except Exception as e:
        print(f'[SUMMARY-SKIP] openpyxl import 失敗: {e}')
        return

    def infer_report_dirs(current: Path, mode: str) -> tuple[Path, Path]:
        parent = current.parent
        name = current.name

        smart_dir = parent / 'report_smart'
        c_dir = parent / 'report_c_changed_only'

        if mode == 'smart':
            smart_dir = current
            if 'smart' in name:
                c_dir = parent / name.replace('smart', 'c_changed_only')
        elif mode == 'c_changed_only':
            c_dir = current
            if 'c_changed_only' in name:
                smart_dir = parent / name.replace('c_changed_only', 'smart')

        # 念のため、よくある別名も探す
        if not smart_dir.exists():
            for cand in parent.glob('*smart*'):
                if (cand / 'expected_source_analysis_all_text.csv').exists():
                    smart_dir = cand
                    break
        if not c_dir.exists():
            for cand in parent.glob('*c_changed_only*'):
                if (cand / 'expected_source_analysis_all_text.csv').exists():
                    c_dir = cand
                    break
            # 過去のtypoフォルダ名への保険
            if not c_dir.exists():
                for cand in parent.glob('*c_chanded_only*'):
                    if (cand / 'expected_source_analysis_all_text.csv').exists():
                        c_dir = cand
                        break

        return smart_dir, c_dir

    smart_dir, c_dir = infer_report_dirs(report_dir, merge_mode)
    smart_csv = smart_dir / 'expected_source_analysis_all_text.csv'
    c_csv = c_dir / 'expected_source_analysis_all_text.csv'

    if not smart_csv.exists() or not c_csv.exists():
        print('[SUMMARY-SKIP] smart/c_changed_only の両方の分析CSVが揃っていないため1枚サマリーをスキップします。')
        print(f'[SUMMARY-SKIP] smart_csv          : {smart_csv} exists={smart_csv.exists()}')
        print(f'[SUMMARY-SKIP] c_changed_only_csv : {c_csv} exists={c_csv.exists()}')
        return

    state_order = [
        'A=B=C',
        'A=B,C_diff',
        'A=C,B_diff',
        'B=C,A_diff',
        'A/B/C_all_diff',
        'A_exists_B_deleted_C_exists_A_eq_C',
        'A_exists_B_deleted_C_exists_A_diff_C',
        'B_only',
        'A=B,C_missing',
        'C_only',
    ]

    state_label = {
        'A=B=C': 'A = B = C',
        'A=B,C_diff': 'A = B、Cが異なる',
        'A=C,B_diff': 'A = C、Bが異なる',
        'B=C,A_diff': 'B = C、Aが異なる',
        'A/B/C_all_diff': 'A/B/Cすべて異なる',
        'A_exists_B_deleted_C_exists_A_eq_C': 'AにありBで削除、Cに存在（A=C）',
        'A_exists_B_deleted_C_exists_A_diff_C': 'AにありBで削除、Cに存在（A≠C）',
        'B_only': 'A/Cに無くBのみ存在',
        'A=B,C_missing': 'AとBが同一でCに無い',
        'C_only': 'A/Bに無くCのみ存在',
        'A/B_exist_diff_C_missing': 'A/Bに存在し内容差あり、Cに無い',
        'B=C,A_missing': 'Aに無くB=C',
        'B/C_exist_diff_A_missing': 'Aに無くB/Cに存在し内容差あり',
        'A_only': 'Aのみに存在',
        'all_missing': 'A/B/Cすべて無し',
    }

    default_c_changed_by_state = {
        'A=B=C': 'no',
        'A=B,C_diff': 'yes',
        'A=C,B_diff': 'no',
        'B=C,A_diff': 'yes',
        'A/B/C_all_diff': 'yes',
        'A_exists_B_deleted_C_exists_A_eq_C': 'no',
        'A_exists_B_deleted_C_exists_A_diff_C': 'yes',
        'B_only': 'no',
        'A=B,C_missing': 'yes',
        'C_only': 'yes',
    }

    state_note = {
        'A=B=C': '差分なし。c_changed_onlyではC変更なしのため反映対象外。',
        'A=B,C_diff': 'C側変更あり。c_changed_onlyでも対象。',
        'A=C,B_diff': 'C変更なし。smartではB特注差分反映、c_changed_onlyでは反映しない。',
        'B=C,A_diff': 'C側変更あり。結果としてC維持。',
        'A/B/C_all_diff': 'C側変更あり。競合確認対象。',
        'A_exists_B_deleted_C_exists_A_eq_C': 'C変更なし。smartではB側削除反映、c_changed_onlyでは削除しない。',
        'A_exists_B_deleted_C_exists_A_diff_C': 'C側変更あり。B側削除とC側変更が衝突するため確認対象。',
        'B_only': 'C変更なし。smartではBのみ追加、c_changed_onlyでは追加しない。',
        'A=B,C_missing': 'C側削除。c_changed_onlyでも対象。',
        'C_only': 'C側追加。c_changed_onlyでも対象。',
    }

    def read_summary(path: Path) -> dict[str, dict[str, Any]]:
        out: dict[str, dict[str, Any]] = {}
        with path.open('r', encoding='utf-8-sig', newline='') as f:
            reader = csv.DictReader(f)
            for row in reader:
                st = str(row.get('abc_state', '') or '').strip() or 'unknown'
                cchg = str(row.get('c_changed', '') or '').strip().lower()
                if not cchg:
                    cchg = default_c_changed_by_state.get(st, 'no')
                act = str(row.get('action', '') or '').strip() or '(blank)'
                if st not in out:
                    out[st] = {'count': 0, 'c_changed_values': set(), 'actions': {}}
                out[st]['count'] += 1
                out[st]['c_changed_values'].add(cchg)
                out[st]['actions'][act] = out[st]['actions'].get(act, 0) + 1
        return out

    smart_data = read_summary(smart_csv)
    c_data = read_summary(c_csv)

    all_states = list(state_order)
    all_states += sorted((set(smart_data.keys()) | set(c_data.keys())) - set(state_order))

    def c_changed_value(st: str, d1: dict[str, Any], d2: dict[str, Any]) -> str:
        vals = set()
        vals.update(d1.get(st, {}).get('c_changed_values', set()))
        vals.update(d2.get(st, {}).get('c_changed_values', set()))
        vals.discard('')
        if vals:
            return sorted(vals)[0] if len(vals) == 1 else '/'.join(sorted(vals))
        return default_c_changed_by_state.get(st, 'no')

    def c_changed_jp(value: str) -> str:
        return 'あり' if str(value).strip().lower() == 'yes' else 'なし'

    def action_text(data: dict[str, Any], st: str) -> str:
        actions = data.get(st, {}).get('actions', {})
        return ', '.join(f'{a}:{n}' for a, n in sorted(actions.items())) if actions else '-'

    def count_of(data: dict[str, Any], st: str) -> int:
        return int(data.get(st, {}).get('count', 0))

    def c_target_count(count: int, cchg: str) -> int:
        return count if str(cchg).strip().lower() == 'yes' else 0

    wb = Workbook()
    ws = wb.active
    ws.title = '1枚サマリー'

    ws['A1'] = 'smart / C変更箇所限定モード 比較サマリー'
    ws['A2'] = f'作成日時: {time.strftime("%Y-%m-%d %H:%M:%S")}'
    ws['A3'] = f'smart report: {smart_dir}'
    ws['A4'] = f'c_changed_only report: {c_dir}'
    ws['A5'] = '注: smart処理件数は通常ルールで処理した件数、c_changed_only対象件数はC変更ありとして反映/確認対象にした件数です。'

    headers = [
        'A/B/Cの状態',
        'C変更判定',
        'smart 今回件数',
        'smart action',
        'smart 処理件数',
        'c_changed_only 今回件数',
        'c_changed_only action',
        'c_changed_only 対象件数',
        '対象差分',
        '説明',
    ]
    start_row = 7
    for col, h in enumerate(headers, 1):
        ws.cell(start_row, col).value = h

    for r_idx, st in enumerate(all_states, start_row + 1):
        cchg = c_changed_value(st, smart_data, c_data)
        s_count = count_of(smart_data, st)
        c_count = count_of(c_data, st)
        # smart側は「通常ルールでの処理件数」として今回件数を出す。
        s_target = s_count
        c_target = c_target_count(c_count, cchg)
        diff_count = s_target - c_target
        values = [
            state_label.get(st, st),
            c_changed_jp(cchg),
            s_count,
            action_text(smart_data, st),
            s_target,
            c_count,
            action_text(c_data, st),
            c_target,
            diff_count,
            state_note.get(st, ''),
        ]
        for col, v in enumerate(values, 1):
            ws.cell(r_idx, col).value = v

    total_row = start_row + 1 + len(all_states)
    ws.cell(total_row, 1).value = '合計'
    ws.cell(total_row, 3).value = f'=SUM(C{start_row+1}:C{total_row-1})'
    ws.cell(total_row, 5).value = f'=SUM(E{start_row+1}:E{total_row-1})'
    ws.cell(total_row, 6).value = f'=SUM(F{start_row+1}:F{total_row-1})'
    ws.cell(total_row, 8).value = f'=SUM(H{start_row+1}:H{total_row-1})'
    ws.cell(total_row, 9).value = f'=SUM(I{start_row+1}:I{total_row-1})'

    # 体裁
    header_fill = PatternFill('solid', fgColor='1F4E78')
    title_fill = PatternFill('solid', fgColor='D9EAF7')
    total_fill = PatternFill('solid', fgColor='FFF2CC')
    yes_fill = PatternFill('solid', fgColor='E2F0D9')
    no_fill = PatternFill('solid', fgColor='FCE4D6')
    diff_fill = PatternFill('solid', fgColor='F8CBAD')
    thin = Side(style='thin', color='B7B7B7')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.freeze_panes = 'A8'
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.alignment = Alignment(vertical='top', wrap_text=True)
            cell.border = border
            cell.font = Font(name='Yu Gothic')

    for cell in ws[start_row]:
        cell.fill = header_fill
        cell.font = Font(name='Yu Gothic', color='FFFFFF', bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws.merge_cells('A1:J1')
    ws['A1'].font = Font(name='Yu Gothic', size=15, bold=True)
    ws['A1'].fill = title_fill
    ws['A1'].alignment = Alignment(horizontal='center')
    for rr in range(2, 6):
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=10)
        ws.cell(rr, 1).fill = title_fill

    for rr in range(start_row + 1, total_row):
        if ws.cell(rr, 2).value == 'あり':
            ws.cell(rr, 2).fill = yes_fill
        else:
            ws.cell(rr, 2).fill = no_fill
        if int(ws.cell(rr, 8).value or 0) == 0:
            ws.cell(rr, 8).fill = no_fill
        else:
            ws.cell(rr, 8).fill = yes_fill
        if int(ws.cell(rr, 9).value or 0) != 0:
            ws.cell(rr, 9).fill = diff_fill

    for cell in ws[total_row]:
        cell.fill = total_fill
        cell.font = Font(name='Yu Gothic', bold=True)

    widths = {
        'A': 34, 'B': 12, 'C': 12, 'D': 28, 'E': 14,
        'F': 18, 'G': 30, 'H': 20, 'I': 12, 'J': 52,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    for rr in range(1, ws.max_row + 1):
        ws.row_dimensions[rr].height = 22 if rr >= start_row else 20
    ws.row_dimensions[1].height = 28

    out_xlsx = report_dir / 'smart_vs_c_changed_only_one_page_summary.xlsx'
    try:
        wb.save(out_xlsx)
        print(f'[SUMMARY] smart/c_changed_only 1枚サマリー: {out_xlsx}')
        # 親フォルダにも置いておくと両reportから見つけやすい
        parent_out = report_dir.parent / 'smart_vs_c_changed_only_one_page_summary.xlsx'
        if parent_out.resolve() != out_xlsx.resolve():
            try:
                import shutil as _shutil
                _shutil.copy2(out_xlsx, parent_out)
                print(f'[SUMMARY] 1枚サマリーを親フォルダにもコピー: {parent_out}')
            except Exception as e:
                print(f'[SUMMARY-WARN] 親フォルダへのコピーに失敗しました: {e}')
    except Exception as e:
        print(f'[SUMMARY-WARN] 1枚サマリーExcelの保存に失敗しました: {e}')




def remove_empty_dirs_under(root: Path, *, label: str = "out_d") -> int:
    """
    生成D配下の空フォルダを削除する。

    方針:
      - ファイルは絶対に削除しない
      - 下位フォルダから順に見る
      - 空になった親フォルダも削除対象
      - root 自体は削除しない
      - 削除できない場合は警告だけ出して処理継続

    用途:
      Cをcopytreeした後、最終的な生成Dに空フォルダだけが残るケースを防ぐ。
    """
    root = Path(root)
    if not root.exists() or not root.is_dir():
        print(f"[EMPTY-DIR] skip: {label} not found or not dir: {root}")
        return 0

    removed = 0

    # 深い階層から削除するため、パス長の長い順に処理
    dirs = [p for p in root.rglob("*") if p.is_dir()]
    dirs.sort(key=lambda p: len(str(p)), reverse=True)

    for d in dirs:
        try:
            # 空なら rmdir 成功。ファイル/サブフォルダがあれば OSError。
            d.rmdir()
            removed += 1
            print(f"[EMPTY-DIR] removed: {d}")
        except OSError:
            # 空でない、または掴まれている場合。空でない場合は正常なので黙って良いが、
            # 空なのに削除不可の場合のみ軽く警告。
            try:
                is_empty = not any(d.iterdir())
            except Exception:
                is_empty = False
            if is_empty:
                print(f"[EMPTY-DIR-WARN] failed to remove empty dir: {d}")
        except Exception as e:
            print(f"[EMPTY-DIR-WARN] failed to remove dir: {d} ({type(e).__name__}: {e})")

    print(f"[EMPTY-DIR] total removed under {label}: {removed}")
    return removed



def load_generated_d_rule_check_status(report_dir: Path) -> dict[str, dict[str, str]]:
    """generated_d_rule_check.csvから相対パス別の最終判定を読む。"""
    path = report_dir / 'generated_d_rule_check.csv'
    if not path.exists():
        return {}
    out: dict[str, dict[str, str]] = {}
    try:
        with path.open('r', encoding='utf-8-sig', newline='') as f:
            for row in csv.DictReader(f):
                rel = normalize_rel_path(str(row.get('rel_path', '') or ''))
                if not rel:
                    continue
                out[rel] = {
                    'check_result': str(row.get('check_result', '') or ''),
                    'detail_note': str(row.get('detail_note', '') or ''),
                }
    except Exception as e:
        print(f'[EXCEL-MANUAL-REVIEW-WARN] generated_d_rule_check.csv読込失敗: {type(e).__name__}: {e}', flush=True)
        return {}
    return out


def build_excel_manual_review_rows(
    excel_compare_rows: list[dict[str, str]],
    rule_status_by_rel: Optional[dict[str, dict[str, str]]] = None,
) -> list[dict[str, str]]:
    """最終的に人が開いて確認した方がよい生成D Excelだけを客観基準で列挙する。

    Objectの環境依存レイアウト差だけでbinary-only扱いになったファイルは
    needs_review=0となり、Rule CheckもOK側になるため、ここには含めない。
    Rule CheckにNG/CHECKが残るExcelは、index側needs_reviewが0でも安全側で列挙する。
    """
    rule_status_by_rel = rule_status_by_rel or {}
    out: list[dict[str, str]] = []
    for row in excel_compare_rows:
        rel_path = normalize_rel_path(str(row.get('rel_path', '') or ''))
        rule_info = rule_status_by_rel.get(rel_path, {})
        rule_result = str(rule_info.get('check_result', '') or '').strip()
        rule_detail = str(rule_info.get('detail_note', '') or '').strip()
        index_needs_review = str(row.get('needs_review', '')).strip() == '1'
        rule_needs_review = rule_result.startswith(('NG', 'CHECK'))
        if not index_needs_review and not rule_needs_review:
            continue

        decision = str(row.get('decision', '')).strip()
        pending = int(str(row.get('basic_merge_pending', '0') or '0'))
        conflict_applied = int(str(row.get('basic_merge_conflict_applied', '0') or '0'))
        large_guard = str(row.get('large_diff_survey_guard', '')).strip() == '1'

        if rule_result.startswith('NG'):
            priority = 'A'
            reason = f'生成D Rule Checkが{rule_result}のため'
            check_point = rule_detail or '生成Dの内容・存在・マージルール適合性を確認する'
        elif large_guard:
            priority = 'A'
            reason = '大量差分シートを検出し、DをC原本へ戻しているため'
            check_point = '対象シートのマージ方針を確認し、正式Dとして使用可能か判断する'
        elif pending > 0 or rule_result in {'CHECK_EXCEL_PENDING', 'CHECK_EXCEL_PROCESSING_FAILED_D_EXISTS'}:
            priority = 'A'
            reason = (
                f'未対応または確認必要なExcel項目が{pending}件あるため'
                if pending > 0
                else f'生成D Rule Checkが{rule_result}のため'
            )
            check_point = rule_detail or '対象シート・セル・VBA・Object・ブック設定を確認し、修復なしで開けることを確認する'
        elif conflict_applied > 0 or rule_result == 'CHECK_EXCEL_CONFLICT_APPLIED':
            priority = 'B'
            count_text = f'{conflict_applied}件' if conflict_applied > 0 else ''
            reason = f'同一属性競合{count_text}へB側を一旦反映しているため'
            check_point = rule_detail or '競合適用箇所の値・数式・書式が業務上正しいことを確認する'
        elif decision == 'conflict' or rule_result.startswith('CHECK'):
            priority = 'A'
            reason = (
                f'生成D Rule Checkが{rule_result}のため'
                if rule_result.startswith('CHECK')
                else 'Excelファイルが競合判定のまま残っているため'
            )
            check_point = rule_detail or '差分HTMLとVBA/Object結果を確認し、生成Dが想定どおりか確認する'
        else:
            priority = 'B'
            reason = 'Excel比較結果が確認対象として残っているため'
            check_point = '差分レポートの確認対象箇所と通常オープン可否を確認する'

        out.append({
            'priority': priority,
            'rel_path': rel_path,
            'd_path': str(row.get('d_path', '')),
            'decision': decision,
            'review_class': str(row.get('review_class', '')),
            'rule_check_result': rule_result,
            'rule_check_detail': rule_detail,
            'reason': reason,
            'check_point': check_point,
            'review_values_html': str(row.get('review_values_html', '')),
            'review_formats_html': str(row.get('review_formats_html', '')),
            'note': str(row.get('note', '')),
        })

    return sorted(out, key=lambda r: (r['priority'], r['rel_path'].lower()))


def write_excel_manual_review_reports(report_dir: Path, excel_compare_rows: list[dict[str, str]]) -> list[dict[str, str]]:
    """Rule Check完了後、手動確認対象をCSV・TXT・標準出力へ出す。"""
    rule_status_by_rel = load_generated_d_rule_check_status(report_dir)
    rows = build_excel_manual_review_rows(excel_compare_rows, rule_status_by_rel)
    csv_path = report_dir / 'excel_manual_review_list.csv'
    txt_path = report_dir / 'excel_manual_review_summary.txt'
    fields = [
        'priority', 'rel_path', 'd_path', 'decision', 'review_class',
        'rule_check_result', 'rule_check_detail', 'reason', 'check_point',
        'review_values_html', 'review_formats_html', 'note',
    ]
    with csv_path.open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=fields, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(rows)

    lines = [
        '=' * 72,
        '[生成D Excel 最終手動確認対象]',
        f'対象件数: {len(rows)}',
        f'優先度A（必須）: {sum(1 for r in rows if r["priority"] == "A")}',
        f'優先度B（推奨）: {sum(1 for r in rows if r["priority"] == "B")}',
    ]
    if not rows:
        lines += [
            '',
            '手動で開いて確認すべきExcelはありません。',
            'Object位置・寸法だけの環境依存差は合否対象から除外されています。',
        ]
    else:
        for i, row in enumerate(rows, 1):
            lines += [
                '',
                f'[{row["priority"]}] {i}. {row["rel_path"]}',
                f'  Rule Check: {row["rule_check_result"] or "（結果なし）"}',
                f'  理由      : {row["reason"]}',
                f'  確認事項  : {row["check_point"]}',
                f'  生成D     : {row["d_path"]}',
            ]
    lines += [
        '',
        f'CSV: {csv_path}',
        f'TXT: {txt_path}',
        '=' * 72,
    ]
    txt_path.write_text('\n'.join(lines) + '\n', encoding='utf-8-sig')

    print('', flush=True)
    for line in lines:
        print(line, flush=True)
    return rows



def _main_impl() -> int:
    ap = argparse.ArgumentParser(description='Merge Tool V8 (C-base / text + binary + excel + optional COM objects)')
    ap.add_argument('--dir-a', required=True)
    ap.add_argument('--dir-b', required=True)
    ap.add_argument('--dir-c', required=True)
    ap.add_argument('--out-d', required=True)
    ap.add_argument('--report-dir', required=True)
    ap.add_argument('--sample-d', default='')
    ap.add_argument('--merge-base', default='c')
    ap.add_argument('--diff-source', default='a_to_b')
    ap.add_argument('--content-scope', default='text-binary-excel', choices=['text', 'text-only', 'text-binary-excel'], help='text/text-only=テキスト版互換 / text-binary-excel=テキスト+Excel対象')
    ap.add_argument('--merge-mode', default='', help='推奨: smart=通常モード / c_changed_only=C変更箇所限定モード。Excel等を含む将来拡張もこのモード名で扱う')
    ap.add_argument('--text-merge-mode', default='smart', choices=['smart', 'conservative', 'c_changed_only'], help='旧互換: --merge-mode 未指定時のみ使用')
    ap.add_argument('--winmerge-exe', default='')
    ap.add_argument('--winmerge-ini', default='')
    ap.add_argument('--open-winmerge', action='store_true')
    ap.add_argument('--wm-ignore-space-mode', default='inherit', choices=['inherit', 'on', 'off'])
    ap.add_argument('--wm-ignore-case-mode', default='inherit', choices=['inherit', 'on', 'off'])
    ap.add_argument('--wm-ignore-blank-lines-mode', default='inherit', choices=['inherit', 'on', 'off'])
    ap.add_argument('--wm-ignore-eol-mode', default='inherit', choices=['inherit', 'on', 'off'])
    ap.add_argument('--exclude-exts', default='', help='カンマ区切り。例: png,jpg,gif')
    ap.add_argument('--exclude-dirs', default='', help='カンマ区切り。例: data,temp,backup')
    ap.add_argument('--keep-temp', action='store_true', help='デバッグ用に中間ファイルを保持する')
    ap.add_argument('--excel-extract-objects', action='store_true', help='COM で Buttons / Shapes / OLEObjects / ChartObjects を抽出する')
    ap.add_argument('--excel-object-mode', default='slow', choices=['fast', 'slow'], help='fast=既定OFF。slow=keep_temp 時は自動で object 抽出を有効化')
    ap.add_argument('--excel-object-diff-mode', default='full', choices=['off', 'add_delete_only', 'full'], help='Excel Object差分確認モード: off=確認しない / add_delete_only=追加削除のみ / full=全属性を表示（位置・寸法だけの差は環境差として合否対象外）')
    ap.add_argument('--excel-max-rows-per-sheet', type=int, default=300, help='Excel差分HTMLの1シート最大表示件数')
    ap.add_argument('--excel-vba-diff-mode', default='export_text', choices=['export_text', 'off'], help='Excel VBAコード差分の取得方法')
    ap.add_argument(
        '--excel-large-sheet-survey-threshold',
        type=int,
        default=EXCEL_LARGE_DIFF_SURVEY_THRESHOLD_DEFAULT,
        help='調査版: .xlsで属性候補がこの件数以上のシートはD逐次反映を行わず調査記録する。0で無効（Fix16相当）'
    )
    ap.add_argument('--generate-pair-html', action='store_true', help='A/B/C の比較HTMLをレポート出力する')
    ap.add_argument('--text-pair-report-engine', default='auto', choices=['auto', 'internal_html', 'winmerge'], help='text pair diff: auto=WinMergeパス正常時のみ1MiB未満Python/1MiB以上WinMerge、パス空白・不正時は全てPython。internal_html=全てPython、winmerge=全てWinMerge')
    ap.add_argument(
        '--text-pair-winmerge-threshold-mib',
        type=float,
        default=TEXT_PAIR_WINMERGE_THRESHOLD_MIB_DEFAULT,
        help='autoモードでWinMergeへ切り替えるA/B/C最大サイズ(MiB)。既定値: 1.0。0より大きい値を指定',
    )
    ap.add_argument('--scope-profile', default='confirmed_sysbld_documents_hmi', choices=['confirmed_sysbld_documents_hmi', 'all'], help='対象範囲プロファイル')
    ap.add_argument('--emit-scope-reports', action='store_true', help='対象外一覧を report_dir/_scope_debug に出力する')
    ap.add_argument('--debug-single-target', action='store_true', help='デバッグ用: 対象相対パスだけを比較する')
    ap.add_argument('--debug-target-rel', default='', help='デバッグ用: 比較対象の相対パス（例: QIQ/src/xxx/file.xls）')
    ap.add_argument('--debug-target-prefix', default='', help='デバッグ用: 指定した相対フォルダ配下だけを比較する（例: QIQ/ または QIQ/src/tdisp/mm_gamen/）')
    ap.add_argument('--post-mismatch-check', dest='post_mismatch_check', action='store_true', default=True, help='main完了後に mismatch 集計・WinMerge HTML出力・分類を実行する（既定ON）')
    ap.add_argument('--no-post-mismatch-check', dest='post_mismatch_check', action='store_false', help='main完了後の mismatch 後処理をスキップする')
    ap.add_argument('--post-mismatch-action', default='apply_b_change_to_c', help='WinMerge HTML出力対象にする merge action')
    ap.add_argument('--post-mismatch-max', type=int, default=0, help='WinMerge HTML出力の最大件数。0なら制限なし')
    ap.add_argument('--post-mismatch-classify', dest='post_mismatch_classify', action='store_true', default=True, help='WinMerge HTML出力後に差分内容を一次分類する（既定ON）')
    ap.add_argument('--no-post-mismatch-classify', dest='post_mismatch_classify', action='store_false', help='WinMerge HTML差分内容の一次分類をスキップする')
    ap.add_argument('--progress-every', type=int, default=10, help='進捗ログを何件ごとに出すか。0以下で無効')
    ap.add_argument('--skip-expected-analysis', action='store_true', help='main完了後の expected_source / abc_state 分析CSV生成をスキップする')

    # A/B/C 個別除外
    ap.add_argument('--exclude-exts-a', default='', help='A個別 除外拡張子(csv)')
    ap.add_argument('--exclude-exts-b', default='', help='B個別 除外拡張子(csv)')
    ap.add_argument('--exclude-exts-c', default='', help='C個別 除外拡張子(csv)')
    ap.add_argument('--exclude-dirs-a', default='', help='A個別 除外フォルダ名(csv)')
    ap.add_argument('--exclude-dirs-b', default='', help='B個別 除外フォルダ名(csv)')
    ap.add_argument('--exclude-dirs-c', default='', help='C個別 除外フォルダ名(csv)')

    args = ap.parse_args()

    # ------------------------------------------------------------
    # テキストpair HTML 自動切替しきい値
    # ------------------------------------------------------------
    global TEXT_PAIR_WINMERGE_THRESHOLD_BYTES
    threshold_mib = float(args.text_pair_winmerge_threshold_mib)
    if threshold_mib != threshold_mib or threshold_mib in (float('inf'), float('-inf')) or threshold_mib <= 0:
        ap.error('--text-pair-winmerge-threshold-mib は0より大きい有限値を指定してください。')
    TEXT_PAIR_WINMERGE_THRESHOLD_BYTES = max(1, int(round(threshold_mib * 1024 * 1024)))
    args.text_pair_winmerge_threshold_mib = threshold_mib
    print(
        f'[TEXT-PAIR-THRESHOLD] threshold_mib={threshold_mib:g} '
        f'threshold_bytes={TEXT_PAIR_WINMERGE_THRESHOLD_BYTES}',
        flush=True,
    )

    # ------------------------------------------------------------
    # マージモード解決
    # ------------------------------------------------------------
    # 将来的に Excel / binary も同じ考え方で切り替えるため、
    # 新しい推奨引数は --merge-mode とする。
    # 既存GUI/既存設定との互換のため --text-merge-mode も受け付ける。
    valid_merge_modes = {'smart', 'conservative', 'c_changed_only'}
    args.merge_mode = (args.merge_mode or args.text_merge_mode or 'smart').strip()
    if args.merge_mode not in valid_merge_modes:
        ap.error(f"--merge-mode must be one of {sorted(valid_merge_modes)}: {args.merge_mode}")

    # 旧コード内の参照互換用。内部的には args.merge_mode を正とする。
    args.text_merge_mode = args.merge_mode
    print(f'[INFO] merge_mode={args.merge_mode}')

    # ------------------------------------------------------------
    # Text-compatible mode normalization
    # ------------------------------------------------------------
    # Excel版GUIの「テキストのみ（テキスト版互換）」では --content-scope text を渡す。
    # main側では既存処理と整合させるため text-only に正規化し、
    # Excel/画像をD初期コピー前から除外する。
    if args.content_scope == 'text':
        print('[INFO] content_scope=text を text-only として扱います。')
        args.content_scope = 'text-only'

    if args.content_scope == 'text-only':
        # GUI入力ミス・直接実行時の漏れ防止。
        # D初期コピー前に除外ルールへ入れることで、Excel/画像がDへ残らないようにする。
        auto_text_only_exts = ['xls', 'xlsx', 'xlsm', 'png']
        current_ext_tokens = {
            x.strip().lstrip('.').lower()
            for x in re.split(r'[,;\n]+', args.exclude_exts or '')
            if x.strip()
        }
        add_exts = [x for x in auto_text_only_exts if x not in current_ext_tokens]
        if add_exts:
            args.exclude_exts = ','.join([x for x in [args.exclude_exts.strip(), ','.join(add_exts)] if x])
            print(f'[TEXT-COMPAT] auto exclude extensions added: {",".join(add_exts)}')

        # Excel専用処理は完全OFF。
        args.excel_extract_objects = False
        args.excel_vba_diff_mode = 'off'
        args.excel_object_mode = 'fast'
        args.excel_object_diff_mode = 'off'
        print('[TEXT-COMPAT] Excel object/VBA processing disabled.')

    # ------------------------------------------------------------
    # Step1強制ガード
    # ------------------------------------------------------------
    # GUI / wrapper / 旧設定ファイルが --content-scope text-binary-excel を
    # 渡してきても、Step1中は必ず text-only に戻す。
    # ここを入れておくと、Excel(.xls/.xlsx/.xlsm)やバイナリの差分HTMLは生成されない。
    if FORCE_STEP1_TEXT_ONLY:
        if args.content_scope != 'text-only':
            print(f'[INFO] FORCE_STEP1_TEXT_ONLY=True のため content_scope={args.content_scope} を text-only に上書きします。')
        args.content_scope = 'text-only'
        args.excel_extract_objects = False
        args.excel_vba_diff_mode = 'off'
        args.excel_object_mode = 'fast'
        args.excel_object_diff_mode = 'off'

    dir_a = Path(args.dir_a).resolve()
    dir_b = Path(args.dir_b).resolve()
    dir_c = Path(args.dir_c).resolve()
    out_d = Path(args.out_d).resolve()
    report_dir = Path(args.report_dir).resolve()

    effective_generate_pair_html = args.generate_pair_html or args.keep_temp
    _print_text_pair_winmerge_preflight(
        text_report_engine=args.text_pair_report_engine,
        winmerge_exe=args.winmerge_exe,
        pair_html_enabled=effective_generate_pair_html,
    )
    if args.content_scope == 'text-only':
        effective_excel_object_diff_mode = 'off'
        effective_excel_extract_objects = False
    else:
        effective_excel_object_diff_mode = normalize_excel_object_diff_mode(args.excel_object_diff_mode)
        effective_excel_extract_objects = (
            effective_excel_object_diff_mode != 'off'
            and (args.excel_extract_objects or (args.keep_temp and args.excel_object_mode == 'slow'))
        )
    effective_excel_max_rows_per_sheet = 200
    effective_excel_vba_diff_enabled = (args.content_scope != 'text-only' and args.excel_vba_diff_mode != 'off')
    if effective_excel_vba_diff_enabled:
        print('[INFO] Excel VBA diff: ON（VBA全文抽出を実行します）', flush=True)
    else:
        print('[INFO] Excel VBA diff: OFF（VBA差分は検出対象外です。VBAまで確認する場合はONで実行してください）', flush=True)

    if effective_excel_object_diff_mode == 'off':
        print('[INFO] Excel Object diff: OFF（Object差分は検出対象外です）', flush=True)
    elif effective_excel_object_diff_mode == 'add_delete_only':
        print('[INFO] Excel Object diff: 追加/削除のみ（位置・サイズ等の変更差分は確認対象外です）', flush=True)
    else:
        print('[INFO] Excel Object diff: FULL（機能差は合否対象、Left/Top/Width/Heightのみの差は環境依存情報として合否対象外）', flush=True)

    exclude_exts = normalize_exclude_exts(args.exclude_exts)
    exclude_dirs = normalize_exclude_dirs(args.exclude_dirs)
    exclude_rules = build_root_exclude_rules(args)

    # V28: Dを先に全体コピーせず、安全に旧生成物を削除してreportを準備する。
    # Dの生成は、対象スコープindexを作成した後、対象Cファイルだけで行う。
    assert_safe_out_dir(out_d, dir_a, dir_b, dir_c, report_dir)
    safe_remove_generated_dir(out_d, label='out_d', allow_empty_without_marker=True)
    safe_prepare_report_dir(report_dir, dir_a, dir_b, dir_c, out_d)

    # report_dir の準備が終わってから runtime_temp を作る
    runtime_temp_dir = report_dir / '_runtime_temp'
    runtime_temp_dir.mkdir(parents=True, exist_ok=True)

    effective_ini: Optional[Path] = None
    if args.winmerge_exe:
        effective_ini = build_effective_winmerge_ini(
            base_ini=Path(args.winmerge_ini).resolve() if args.winmerge_ini else None,
            ignore_space_mode=args.wm_ignore_space_mode,
            ignore_case_mode=args.wm_ignore_case_mode,
            ignore_blank_lines_mode=args.wm_ignore_blank_lines_mode,
            ignore_eol_mode=args.wm_ignore_eol_mode,
            temp_dir=runtime_temp_dir,
        )

    # debug existence log
    if args.debug_single_target and args.debug_target_rel.strip():
        rel = normalize_rel(args.debug_target_rel)
        for label, base in [('A', dir_a), ('B', dir_b), ('C', dir_c)]:
            p = base / rel
            if p.exists():
                print(f'[DEBUG] found in {label}: {p}')
            else:
                print(f'[DEBUG] not found in {label}: {p}')

    elif args.debug_target_prefix.strip():
        prefix = normalize_rel(args.debug_target_prefix).rstrip('/')
        if prefix.casefold() == 'hmi':
            print('[DEBUG] logical scope selected: HMI (K06xxxx直下の複数フォルダ／ファイル)')
        else:
            for label, base in [('A', dir_a), ('B', dir_b), ('C', dir_c)]:
                p = base / prefix
                if p.exists():
                    print(f'[DEBUG] found in {label}: {p}')
                else:
                    print(f'[DEBUG] not found in {label}: {p}')

    # V28: out_d / report_dir の初期化は上段で実施済み。再作成は行わない。

    merge_rows = []
    conflict_rows = []
    conflict_apply_rows = []

    # ------------------------------------------------------------
    # Excel差分ビューア用インデックス
    # ------------------------------------------------------------
    # Excelファイルごとの A/B/C/D 実パスと、生成された詳細HTMLの格納先を
    # excel_compare_index.csv に保存する。
    # ビューアはこのCSVを読み、対象Excelを選択して
    #   - Excel本体をWinMerge(MS-Excel)で比較
    #   - 値/数式・書式・Obj・VBA詳細を確認
    # できるようにする。
    excel_compare_rows: list[dict[str, str]] = []
    # 抽出可能な比較項目は全て差分なしで、Excel内部バイナリ差だけが残った対象。
    # お客様確認一覧からは除外するが、監査用CSVへ記録する。
    excel_binary_only_rows: list[dict[str, str]] = []
    # Excel Phase 1: セル基本属性のD反映結果（仕様確認用）
    excel_basic_merge_rows: list[dict[str, str]] = []
    # 調査版: 逐次反映を避けた大量差分 .xls シート一覧。
    excel_large_diff_sheet_rows: list[dict[str, str]] = []
    # Fix24: 大量差分シートの範囲・A/B/C変更区分・繰返し書式パターン調査。
    excel_large_diff_pattern_rows: list[dict[str, str]] = []
    excel_large_diff_transition_rows: list[dict[str, str]] = []
    # Fix25/Fix27: 大量書式一括反映の代表セル検証
    excel_bulk_format_trial_rows: list[dict[str, str]] = []
    # Fix26/Fix27: 保存後B/Dの全範囲書式検証
    excel_bulk_format_full_verify_rows: list[dict[str, str]] = []
    # Excel高速化調査用: ファイル単位の処理時間を保存する。
    # Fix16では動作を変えず、重い工程の計測だけを行う。
    excel_timing_rows: list[dict[str, str]] = []

    # ------------------------------------------------------------
    # 1) まず raw rel 一覧を作る
    #    sys500 / sys600 / sysbld は比較用に logical sysbld/... へ正規化する。
    # ------------------------------------------------------------
    sysbld_root_a = detect_sysbld_physical_root(dir_a)
    sysbld_root_b = detect_sysbld_physical_root(dir_b)
    sysbld_root_c = detect_sysbld_physical_root(dir_c)

    logical_index_a = build_scope_first_logical_file_index(dir_a, 'A', exclude_rules, args)
    logical_index_b = build_scope_first_logical_file_index(dir_b, 'B', exclude_rules, args)
    logical_index_c = build_scope_first_logical_file_index(dir_c, 'C', exclude_rules, args)

    # Fix16:
    # debug_target_prefix/debug_target_rel で実在ファイルを直接指定した場合は、
    # scope-first の論理スコープ抽出に引っかからなくても、A/B/C indexへ明示登録する。
    # HMIは論理スコープ名(HMI)と物理パス(hmi800/...)が分かれるため、
    # ファイル単体デバッグの効率を優先してここで救済する。
    if getattr(args, 'debug_single_target', False):
        _debug_req = normalize_rel_path(
            getattr(args, 'debug_target_prefix', '') or getattr(args, 'debug_target_rel', '')
        ).strip('/')
        if _debug_req and _debug_req.casefold() != 'hmi':
            for _label, _base, _index in [
                ('A', dir_a, logical_index_a),
                ('B', dir_b, logical_index_b),
                ('C', dir_c, logical_index_c),
            ]:
                _p = _base / _debug_req
                if _p.is_file():
                    _logical_rel = to_logical_rel_path(_debug_req)
                    _index[_logical_rel] = _debug_req
                    print(f'[DEBUG] direct debug target injected into {_label} index: logical={_logical_rel} physical={_debug_req}')

    print('[SCOPE-FIRST] A/B/C探索は定義済み対象スコープのみを走査します。')

    print(f'[SYSBLD-MAP] A: {sysbld_root_a} -> sysbld')
    print(f'[SYSBLD-MAP] B: {sysbld_root_b} -> sysbld')
    print(f'[SYSBLD-MAP] C: {sysbld_root_c} -> sysbld')
    if args.content_scope == 'text-only':
        print('[TEXT-COMPAT] 同名Excelが存在する sysbld/src/*.c はテキスト版互換対象から除外します。')

    raw_rels = sorted(set(logical_index_a.keys()) | set(logical_index_b.keys()) | set(logical_index_c.keys()))

    # ------------------------------------------------------------
    # 2) debug 条件を反映
    #    - 単一ファイル
    #    - フォルダ prefix
    # ------------------------------------------------------------
    rels_debug = apply_debug_filter_to_rels(raw_rels, args)

    if args.debug_single_target:
        if args.debug_target_prefix.strip():
            target_scope = args.debug_target_prefix.strip()
            print(f'[DEBUG] target scope mode enabled: {target_scope} count={len(rels_debug)}')
            if len(rels_debug) == 0:
                print(f'[ERROR] 指定された対象スコープに処理対象が見つかりません: {target_scope}')
                _target_base = Path(normalize_rel_path(target_scope)).name.casefold()
                _same_name = [r for r in raw_rels if Path(normalize_rel_path(r)).name.casefold() == _target_base]
                if _same_name:
                    print(f'[DEBUG] same basename candidates count={len(_same_name)}')
                    for _r in _same_name[:20]:
                        print(f'[DEBUG] same basename candidate: {_r}')
                if target_scope.casefold() == 'hmi':
                    print('[HINT] HMIは物理フォルダ名ではなく論理スコープです。')
                    print('[HINT] 入力ルート直下に hmi800 / mkhmi / Pdiskoffline / replace_dialog 等が必要です。')
                    print(r'[HINT] 提供時に HMI\\ 配下へ整理したデータを使用する場合は、実構成再現版を作成してください。')
                return 2
        elif args.debug_target_rel.strip():
            print(f'[DEBUG] single target mode enabled: {args.debug_target_rel}')
            if len(rels_debug) == 0:
                # Fix17:
                # GUIが debug-target-prefix ではなく debug-target-rel 側に値を渡す場合がある。
                # scope-firstのraw_relsに入らないHMI物理パスでも、A/B/C実ファイルとして存在すれば
                # 検証用に直接1件として処理する。
                _direct_rel = normalize_rel_path(args.debug_target_rel.strip()).strip('/')
                _direct_exists = False
                for _base in [dir_a, dir_b, dir_c]:
                    try:
                        if (_base / _direct_rel).is_file():
                            _direct_exists = True
                            break
                    except Exception:
                        pass

                if _direct_exists:
                    print(f'[DEBUG] direct debug target accepted as raw_rel: {_direct_rel}')
                    rels_debug = [_direct_rel]
                else:
                    print(f'[ERROR] 指定された対象ファイル／パスが見つかりません: {args.debug_target_rel.strip()}')
                    _target_base = Path(_direct_rel).name.casefold()
                    _same_name = [r for r in raw_rels if Path(normalize_rel_path(r)).name.casefold() == _target_base]
                    if _same_name:
                        print(f'[DEBUG] same basename candidates count={len(_same_name)}')
                        for _r in _same_name[:20]:
                            print(f'[DEBUG] same basename candidate: {_r}')
                    return 2

    # ------------------------------------------------------------
    # 3) A/B/C 個別除外を反映した「有効 rel」だけ残す
    #    coverage / merge_report の整合を取るための本命
    # ------------------------------------------------------------
    rels = []
    effective_rel_set = set()

    for rel in rels_debug:
        rel_n = normalize_rel(rel)

        a_eff = read_indexed_file_bytes(dir_a, logical_index_a, rel_n)
        b_eff = read_indexed_file_bytes(dir_b, logical_index_b, rel_n)
        c_eff = read_indexed_file_bytes(dir_c, logical_index_c, rel_n)

        # 3 root 全てで有効存在しないなら、今回の run 対象から外す
        if a_eff is None and b_eff is None and c_eff is None:
            continue

        rels.append(rel_n)
        effective_rel_set.add(normalize_key(rel_n))

    all_rel_keys = {normalize_key(x) for x in rels}

    # V28: Cの対象スコープファイルだけをDの土台として初期コピーする。
    c_scope_rels_to_copy: list[str] = []
    for copy_rel in rels:
        if copy_rel not in logical_index_c:
            continue
        if is_text_compat_excluded_rel(
            copy_rel,
            args=args,
            dir_a=dir_a,
            dir_b=dir_b,
            dir_c=dir_c,
            sysbld_root_a=sysbld_root_a,
            sysbld_root_b=sysbld_root_b,
            sysbld_root_c=sysbld_root_c,
        ):
            continue
        scope_name_copy, scope_status_copy, _ = evaluate_scope(copy_rel, all_rel_keys, args.scope_profile)
        excluded_copy, _ = is_excluded_rel(copy_rel, exclude_exts, exclude_dirs)
        if scope_status_copy == 'in_scope' and not excluded_copy:
            c_scope_rels_to_copy.append(copy_rel)

    copy_scope_first_c_base_to_generated_d(
        dir_c=dir_c,
        out_d=out_d,
        c_logical_index=logical_index_c,
        logical_rels_to_copy=c_scope_rels_to_copy,
        report_dir=report_dir,
        emit_scope_reports=args.emit_scope_reports,
    )
    print(f'[SCOPE-FIRST] initial D copied files={len(c_scope_rels_to_copy)}')

    scope_excluded_rows: list[dict[str, str]] = []
    pending_scope_rows = build_scope_pending_rows(args.scope_profile)
    in_scope_count = 0

    script_dir = Path(__file__).resolve().parent

    # ------------------------------------------------------------
    # 4) expected を作る
    #    さらに今回の有効対象 rel に絞る
    # ------------------------------------------------------------
    expected_files_by_scope = load_expected_files_by_scope(
        script_dir=script_dir,
        rels=rels,
        all_rel_keys=all_rel_keys,
        scope_profile=args.scope_profile,
    )

    expected_files_by_scope = {
        scope: {normalize_rel(r) for r in relset if normalize_key(r) in effective_rel_set}
        for scope, relset in expected_files_by_scope.items()
    }

    # Step1(text-only) では coverage の expected もテキストだけにする。
    # ここで絞らないと、Excel / binary が missing_in_run に混ざってしまう。
    expected_files_by_scope = filter_scope_files_by_content_scope(
        expected_files_by_scope,
        args.content_scope,
    )

    # coverage 用 seen set
    seen_in_scope_by_scope: dict[str, set[str]] = {
        scope: set() for scope in expected_files_by_scope.keys()
    }

    actual_rows_by_rel: dict[str, dict[str, Any]] = {}

    def build_merge_note_for_step1(exists_a: bool, exists_b: bool, exists_c: bool) -> str:
        """
        Step1（text only）用の D反映 note を返す。
        ここでは「何を D にどう扱うか」を人が読める形で残す。
        """
        # Bのみ存在
        if (not exists_a) and exists_b and (not exists_c):
            return 'D反映: Bのみ存在のため追加'

        # Cのみ存在
        if (not exists_a) and (not exists_b) and exists_c:
            return 'D反映: Cのみ存在のため維持'

        # Aのみ存在
        if exists_a and (not exists_b) and (not exists_c):
            return 'D反映なし: Aのみ存在のため追加対象外'

        # Aなし、B/Cあり
        if (not exists_a) and exists_b and exists_c:
            return 'D反映: Aなし、B/C比較結果に基づき反映'

        # Bなし、A/Cあり
        if exists_a and (not exists_b) and exists_c:
            return 'D反映: Bなし、A/C比較結果に基づき反映'

        # Cなし、A/Bあり
        if exists_a and exists_b and (not exists_c):
            return 'D反映: Cなし、A/B比較結果に基づき反映'

        # A/B/C 全てあり
        if exists_a and exists_b and exists_c:
            return 'D反映: A/B/C比較結果に基づき反映'

        # 全て無し（通常ここには来ない）
        return ''


    def build_decision_condition_note(
        *,
        action: str,
        kind: str,
        exists_a: bool,
        exists_b: bool,
        exists_c: bool,
    ) -> str:
        """
        merge_report.csv / conflict_report.csv の note に追記する説明文を作る。

        目的:
            お客様側で「なぜその判定になったのか」「Dには何が入ったのか」を
            CSVだけで追えるようにする。

        特に conflict は、従来の note だけだと
            manual_text_merge_required | D反映: A/B/C比較結果に基づき反映
        のように抽象的で、A/B/Cのどの条件で conflict になったかが分かりにくい。

        ここでは conflict の発生条件と、D反映方針を明記する。
        この版では、text conflict 時に Cベースへ A→B特注差分を可能な限り適用し、
        複雑な差分は conflict_merge_apply_report.csv に確認ログとして残す。
        """
        action = str(action or '')
        kind = str(kind or '')

        if action != 'conflict':
            return ''

        exists_text = (
            f'存在条件: A={int(exists_a)}, B={int(exists_b)}, C={int(exists_c)}'
        )

        if exists_a and exists_b and exists_c:
            condition = '判定条件: A/B/Cすべて存在し、A≠B・A≠C・B≠C のため conflict'
            current_d = 'D反映方針: CベースにA→B特注差分を可能な限り適用。重複・複数変更はログ化'
            check = '確認観点: B側特注変更とC側標準変更が競合している可能性あり。ログ確認推奨'
        elif exists_a and exists_b and not exists_c:
            condition = '判定条件: A/Bは存在、Cは存在せず、A≠B のため conflict（Bで変更あり、Cでは削除）'
            current_d = 'D反映方針: Cに存在しないためB側ファイル全体をDへ反映しログ化'
            check = '確認観点: C側削除を上書きしてB側特注を復活させているため確認推奨'
        elif (not exists_a) and exists_b and exists_c:
            condition = '判定条件: Aは存在せず、B/Cは存在し、B≠C のため conflict（B/Cで別々に追加・変更）'
            current_d = 'D反映方針: AなしのためB側ファイル全体をDへ反映しログ化'
            check = '確認観点: B側特注追加とC側標準追加が競合している可能性あり。ログ確認推奨'
        else:
            condition = '判定条件: A/B/Cの存在・内容関係が自動判定困難なため conflict'
            current_d = 'D反映方針: 可能な範囲でB側差分をDへ反映しログ化'
            check = '確認観点: A/B/C差分とconflict_merge_apply_report.csvを確認'

        return f'{exists_text} | {condition} | {current_d} | {check}'


    # ------------------------------------------------------------
    # 進捗表示用: 実際の処理対象ファイルだけを先に集める
    # ------------------------------------------------------------
    # 以前は len(rels) を進捗総数にしていたため、A/B/Cから拾った候補数
    # すべてが denominator になっていた。
    # ここでは scope外、excluded_scope、共通除外、Step1(text-only)の非textを除き、
    # 「実際にマージ判定へ進む対象ファイル数」を progress_total にする。
    progress_rels: list[str] = []

    for rel_for_progress in rels:
        if is_text_compat_excluded_rel(
            rel_for_progress,
            args=args,
            dir_a=dir_a,
            dir_b=dir_b,
            dir_c=dir_c,
            sysbld_root_a=sysbld_root_a,
            sysbld_root_b=sysbld_root_b,
            sysbld_root_c=sysbld_root_c,
        ):
            continue

        scope_name_p, scope_status_p, _scope_reason_p = evaluate_scope(
            rel_for_progress,
            all_rel_keys,
            args.scope_profile,
        )

        if scope_status_p in ('out_of_scope', 'pending_scope', 'excluded_scope'):
            continue

        excluded_p, _exclude_reason_p = is_excluded_rel(rel_for_progress, exclude_exts, exclude_dirs)
        if excluded_p:
            continue

        a_p = indexed_path(dir_a, logical_index_a, rel_for_progress)
        b_p = indexed_path(dir_b, logical_index_b, rel_for_progress)
        c_p = indexed_path(dir_c, logical_index_c, rel_for_progress)

        # root個別除外を反映した有効存在で、今回のrunで見えるファイルだけを見る
        exists_a_p = a_p is not None
        exists_b_p = b_p is not None
        exists_c_p = c_p is not None

        basis_p = next(
            (
                p for p in (a_p, b_p, c_p)
                if p is not None and p.exists()
            ),
            None,
        )
        if basis_p is None:
            continue

        kind_p = classify_path(basis_p)

        # Step1(text-only) の場合は、テキストだけを進捗対象に含める
        if args.content_scope == 'text-only' and kind_p != 'text':
            continue

        progress_rels.append(rel_for_progress)

    progress_rel_set = {normalize_key(r) for r in progress_rels}
    progress_total = len(progress_rels)
    progress_every = max(0, int(getattr(args, 'progress_every', 10) or 0))
    progress_started_at = time.time()
    progress_index = 0

    print(
        f'[PROGRESS] target files={progress_total} raw_candidates={len(rels)}',
        flush=True,
    )

    def emit_progress(index: int, rel_path: str, *, force: bool = False) -> None:
        if progress_total <= 0:
            return
        if not force and progress_every <= 0:
            return
        if not force and index != 1 and index != progress_total and (index % progress_every) != 0:
            return
        pct = index / progress_total * 100.0
        elapsed = time.time() - progress_started_at
        print(
            f'[PROGRESS] 対象 {index}/{progress_total} ({pct:.2f}%) {rel_path} elapsed={elapsed:.1f}s',
            flush=True,
        )

    for rel in rels:
        if is_text_compat_excluded_rel(
            rel,
            args=args,
            dir_a=dir_a,
            dir_b=dir_b,
            dir_c=dir_c,
            sysbld_root_a=sysbld_root_a,
            sysbld_root_b=sysbld_root_b,
            sysbld_root_c=sysbld_root_c,
        ):
            remove_logical_rel_from_out(out_d, rel, logical_index_c, sysbld_root_c)
            continue

        if normalize_key(rel) in progress_rel_set:
            progress_index += 1
            emit_progress(progress_index, rel)

        scope_name, scope_status, scope_reason = evaluate_scope(rel, all_rel_keys, args.scope_profile)

        if scope_status in ('out_of_scope', 'pending_scope'):
            remove_logical_rel_from_out(out_d, rel, logical_index_c, sysbld_root_c)
            continue

        if scope_status == 'excluded_scope':
            if scope_reason == 'excel_generated_c':
                scope_detail = 'sysbld/src 配下で、同じフォルダに同名 Excel がある .c のため除外'
            elif scope_reason == 'documents_source_generate_out_of_scope':
                scope_detail = 'documents/source_generate 配下は今回の対象外'
            elif scope_reason == 'sysbld_subtree_out_of_scope':
                scope_detail = 'sysbld/src/imm_model, sysbld/src/krnl, sysbld/src/libtoyo 配下は今回の対象外'
            else:
                scope_detail = scope_reason

            scope_excluded_rows.append({
                'scope': scope_name,
                'rel_path': rel,
                'exclude_reason': scope_reason,
                'detail': scope_detail
            })
            remove_logical_rel_from_out(out_d, rel, logical_index_c, sysbld_root_c)
            continue

        # 共通除外（全 root 共通の完全除外）
        excluded, exclude_reason = is_excluded_rel(rel, exclude_exts, exclude_dirs)
        if excluded:
            remove_logical_rel_from_out(out_d, rel, logical_index_c, sysbld_root_c)
            continue

        in_scope_count += 1

        a = indexed_path(dir_a, logical_index_a, rel)
        b = indexed_path(dir_b, logical_index_b, rel)
        c = indexed_path(dir_c, logical_index_c, rel)
        output_rel = output_rel_for_d(rel, logical_index_c, sysbld_root_c)

        # root個別除外を反映した有効存在
        exists_a = a is not None
        exists_b = b is not None
        exists_c = c is not None

        basis = next((p for p in (a, b, c) if p is not None and p.exists()), None)
        if basis is None:
            continue

        kind = classify_path(basis)

        actual_rows_by_rel[rel] = {
            'exists_in_a': exists_a,
            'exists_in_b': exists_b,
            'exists_in_c': exists_c,
            'scope_name': scope_name,
            'scope_status': scope_status,
            'scope_reason': scope_reason,
            'compare_as': kind,
            'decision': '',
            'html_generated': '',
            'out_d_exists': '',
            'validate_status': '',
            'note': '',
        }

        # ------------------------------------------------------------
        # Step1(text-only): テキスト以外は完全に処理対象外にする。
        # ここで continue するため、Excel差分HTML生成 / binary判定 / seen登録には進まない。
        # Step2(text-binary-excel) に切り替えると、この skip は無効になる。
        # ------------------------------------------------------------
        if args.content_scope == 'text-only' and kind != 'text':
            actual_rows_by_rel[rel]['decision'] = 'skipped'
            actual_rows_by_rel[rel]['note'] = 'Step1(text-only) のため今回は対象外'
            actual_rows_by_rel[rel]['html_generated'] = False
            actual_rows_by_rel[rel]['out_d_exists'] = (out_d / output_rel).exists()

            merge_rows.append({
                'rel_path': rel,
                'kind': kind,
                'exists_a': str(int(exists_a)),
                'exists_b': str(int(exists_b)),
                'exists_c': str(int(exists_c)),
                'action': 'skipped',
                'reason': 'text_only_phase',
                'note': 'Step1(text-only) のため今回は対象外'
            })
            continue







        try:
            a_path = a if exists_a and a is not None and a.exists() else None
            b_path = b if exists_b and b is not None and b.exists() else None
            c_path = c if exists_c and c is not None and c.exists() else None

            # -------------------------------
            # TEXT
            # -------------------------------
            if kind == 'text':
                decision = decide_text(a_path, b_path, c_path, merge_mode=args.merge_mode)

                actual_rows_by_rel[rel]['decision'] = decision.action
                actual_rows_by_rel[rel]['note'] = decision.note

                # ------------------------------------------------------------
                # 3者比較差分未生成理由を note に追加
                # （マージ不可の理由ではなく、pair diff 未生成理由）
                # ------------------------------------------------------------
                missing_labels = []
                if not exists_a:
                    missing_labels.append('A')
                if not exists_b:
                    missing_labels.append('B')
                if not exists_c:
                    missing_labels.append('C')

                pair_diff_note = ''
                if missing_labels:
                    pair_diff_note = f"3者比較差分未生成: {'、'.join(missing_labels)}に対象ファイルが存在しない"

                    present_labels = []
                    if exists_a:
                        present_labels.append('A')
                    if exists_b:
                        present_labels.append('B')
                    if exists_c:
                        present_labels.append('C')

                    if len(present_labels) == 1:
                        pair_diff_note += f"（{present_labels[0]}のみ存在）"

                    if actual_rows_by_rel[rel]['note']:
                        actual_rows_by_rel[rel]['note'] += f" | {pair_diff_note}"
                    else:
                        actual_rows_by_rel[rel]['note'] = pair_diff_note

                    decision.note = (f"{decision.note} | {pair_diff_note}").strip(' |')
                

                # ------------------------------------------------------------
                # D反映内容を note に追加
                # ------------------------------------------------------------
                merge_note = build_merge_note_for_step1(exists_a, exists_b, exists_c)
                if merge_note:
                    if actual_rows_by_rel[rel]['note']:
                        actual_rows_by_rel[rel]['note'] += f" | {merge_note}"
                    else:
                        actual_rows_by_rel[rel]['note'] = merge_note

                    decision.note = (f"{decision.note} | {merge_note}").strip(' |')




                try:
                    html_result = emit_all_pair_reports(
                        rel=rel,
                        report_dir=report_dir,
                        a=a_path,
                        b=b_path,
                        c=c_path,
                        compare_as='text',
                        extract_objects=False,
                        max_rows_per_sheet=1,
                        text_report_engine=args.text_pair_report_engine,
                        winmerge_exe=args.winmerge_exe,
                        winmerge_ini=effective_ini,
                        excel_vba_diff_mode=args.excel_vba_diff_mode,
                    )
                    actual_rows_by_rel[rel]['html_generated'] = any(html_result.values())
                    actual_rows_by_rel[rel]['note'] = (
                        actual_rows_by_rel[rel]['note']
                        + f"; pair_html={html_result}"
                    ).strip('; ')
                except Exception as e:
                    decision.note = f'{decision.note}; text_html_failed={e}'.strip('; ')
                    actual_rows_by_rel[rel]['note'] = decision.note
                    actual_rows_by_rel[rel]['html_generated'] = False

                # ------------------------------------------------------------
                # text conflict のD反映
                # ------------------------------------------------------------
                # お客様要望:
                #   - conflict があっても新規D生成は停止しない
                #   - DはCベースで作成し、A→B特注差分を可能な限りDへ適用する
                #   - 複雑な差分は、どのようにDへ入れ込んだかをログに残す
                if decision.action == 'conflict':
                    conflict_logs, conflict_apply_note = apply_text_conflict_patch_to_d(
                        rel_path=rel,
                        a_path=a_path,
                        b_path=b_path,
                        c_path=c_path,
                        out_d=out_d,
                        report_dir=report_dir,
                        output_rel_path=output_rel,
                    )
                    conflict_apply_rows.extend(conflict_logs)
                    decision.note = (f"{decision.note} | {conflict_apply_note}").strip(' |')
                    actual_rows_by_rel[rel]['note'] = (
                        f"{actual_rows_by_rel[rel]['note']} | {conflict_apply_note}"
                    ).strip(' |')
                else:
                    apply_decision(decision, rel, b_path, out_d, output_rel_path=output_rel)

                actual_rows_by_rel[rel]['out_d_exists'] = (out_d / output_rel).exists()

            # -------------------------------
            # EXCEL
            # -------------------------------
            elif kind == 'excel':
                excel_file_t0 = time.perf_counter()
                excel_timing: dict[str, str] = {'rel_path': rel}
                # ------------------------------------------------------------
                # Excel入力保護:
                # VBA/Obj/HTML/COMマージの全処理はA/B/C原本ではなく、
                # 実行開始時点のスナップショットを使用する。
                # ------------------------------------------------------------
                _t0 = time.perf_counter()
                excel_a_path, excel_b_path, excel_c_path = create_excel_input_snapshot(
                    rel_path=rel,
                    report_dir=report_dir,
                    a_path=a_path,
                    b_path=b_path,
                    c_path=c_path,
                )
                excel_timing['snapshot_sec'] = f'{time.perf_counter() - _t0:.2f}'
                print(
                    f'[EXCEL-INPUT-SNAPSHOT] {rel}: A/B/C原本を保護して処理 '
                    f'time={excel_timing["snapshot_sec"]} sec',
                    flush=True,
                )

                # ビューア用indexへ記録するため、pair HTML生成結果を保持する。
                excel_html_result: dict[str, bool] = {
                    'a_vs_b': False,
                    'a_vs_c': False,
                    'b_vs_c': False,
                }
                excel_binary_only_diff = False
                excel_binary_only_note = ''
                excel_review_values_html = ''
                excel_review_formats_html = ''
                excel_review_values_count = 0
                excel_review_formats_count = 0

                _t0 = time.perf_counter()
                decision = decide_excel(
                    excel_a_path,
                    excel_b_path,
                    excel_c_path,
                    report_dir=report_dir,
                    rel_path=rel,
                    extract_objects=effective_excel_extract_objects,
                    max_rows_per_sheet=max(1, effective_excel_max_rows_per_sheet),
                    # 詳細HTMLは後段 emit_all_pair_reports() で一度だけ生成する。
                    # ここで生成すると、Obj/VBAを含むCOM処理が重複して実行される。
                    generate_html=False,
                    excel_vba_diff_mode='off',
                    excel_object_diff_mode=effective_excel_object_diff_mode,
                    winmerge_exe=args.winmerge_exe,
                    winmerge_ini=effective_ini,
                    merge_mode=args.merge_mode,
                )
                excel_timing['decision_sec'] = f'{time.perf_counter() - _t0:.2f}'

                actual_rows_by_rel[rel]['decision'] = decision.action
                actual_rows_by_rel[rel]['note'] = decision.note

                # ------------------------------------------------------------
                # Excel版追加: VBA全文保存
                # ------------------------------------------------------------
                # VBA差分は、HTML復元ではなく全文抽出ファイルを優先して
                # Excel差分ビューアからWinMerge表示する。
                #
                # Dは apply_excel_decision() 後に確定するため、この時点で
                # 既にCベースのDファイルが存在すればDも抽出対象に含める。
                # まだ無い場合はA/B/Cだけ抽出し、次回または必要時にDを抽出する。
                # DはCコピーとして既に存在していても、この後にマージ反映で変化する。
                # 反映前のDを抽出すると同じDを二度処理するため、ここではA/B/Cのみ抽出する。
                d_path_for_vba = None

                _t0 = time.perf_counter()
                if effective_excel_vba_diff_enabled:
                    vba_extract_note = extract_vba_full_for_excel_rel(
                        rel=rel,
                        report_dir=report_dir,
                        dir_a=dir_a,
                        dir_b=dir_b,
                        dir_c=dir_c,
                        out_d=out_d,
                        a_path=excel_a_path,
                        b_path=excel_b_path,
                        c_path=excel_c_path,
                        d_path=d_path_for_vba,
                    )
                else:
                    vba_extract_note = 'vba_full_extract_skipped=abc:user_option_off'
                excel_timing['vba_abc_sec'] = f'{time.perf_counter() - _t0:.2f}'

                if vba_extract_note:
                    decision.note = f'{decision.note}; {vba_extract_note}'.strip('; ')
                    actual_rows_by_rel[rel]['note'] = decision.note
                    print(f'[VBA-FULL-EXTRACT] {rel}: {vba_extract_note}', flush=True)

                _t0 = time.perf_counter()
                if effective_generate_pair_html:
                    try:
                        html_result = emit_all_pair_reports(
                            rel=rel,
                            report_dir=report_dir,
                            a=excel_a_path,
                            b=excel_b_path,
                            c=excel_c_path,
                            compare_as='excel',
                            extract_objects=effective_excel_extract_objects,
                            max_rows_per_sheet=max(1, effective_excel_max_rows_per_sheet),
                            text_report_engine=args.text_pair_report_engine,
                            winmerge_exe=args.winmerge_exe,
                            winmerge_ini=effective_ini,
                            # VBAは excel_vba_extract の全文ファイルをビューアからWinMerge表示する。
                            # HTML復元用の旧VBA抽出は重複COM処理となるため生成しない。
                            excel_vba_diff_mode='off',
                            excel_object_diff_mode=effective_excel_object_diff_mode,
                        )
                        excel_html_result = dict(html_result)
                        actual_rows_by_rel[rel]['html_generated'] = any(html_result.values())
                        actual_rows_by_rel[rel]['note'] = (
                            actual_rows_by_rel[rel]['note']
                            + f"; pair_html={html_result}"
                        ).strip('; ')
                    except Exception as e:
                        decision.note = f'{decision.note}; excel_html_failed={e}'.strip('; ')
                        actual_rows_by_rel[rel]['note'] = decision.note
                        actual_rows_by_rel[rel]['html_generated'] = False
                else:
                    actual_rows_by_rel[rel]['html_generated'] = False
                excel_timing['pair_html_obj_sec'] = f'{time.perf_counter() - _t0:.2f}'

                _t0 = time.perf_counter()
                apply_excel_decision(decision, rel, excel_b_path, out_d, output_rel_path=output_rel)
                excel_timing['base_d_copy_sec'] = f'{time.perf_counter() - _t0:.2f}'

                # ------------------------------------------------------------
                # Excel Phase 1: セル基本属性の三方向D反映
                # ------------------------------------------------------------
                # DはCコピーをベースとし、xlsx/xlsm/.xls の値・数式/塗り/罫線/
                # 表示形式/フォントについて A→B変更を属性単位で適用する。
                # conflict 属性もB側をDへ一旦反映し、レポートに確認必要として残す。
                d_after_path = out_d / output_rel
                _t0 = time.perf_counter()
                if decision.action == 'keep_c':
                    # B側から適用すべき変更が無いケースでは、生成DはCコピーのままが正解。
                    # .xls をExcel COMで無用に開くと、バイナリ比較上の揺らぎ原因にもなるため、
                    # セル書戻し処理を呼ばずC維持とする。
                    excel_basic_result = ExcelBasicMergeResult(supported=True)
                    excel_basic_result.notes.append('excel_basic_merge: keep_c のため Cコピーを維持（書戻しなし）')
                else:
                    excel_basic_result = apply_excel_basic_three_way_merge(
                        rel_path=rel,
                        a_path=excel_a_path,
                        b_path=excel_b_path,
                        c_path=excel_c_path,
                        d_path=d_after_path,
                        merge_mode=args.merge_mode,
                        large_diff_survey_threshold=args.excel_large_sheet_survey_threshold,
                    )
                excel_timing['phase1_merge_sec'] = f'{time.perf_counter() - _t0:.2f}'
                # .xls/.xlsm は VBA / Obj / コメント / ブック設定を持ち得る。
                # Phase1基本属性のA→B候補が一件も無い場合、詳細比較結果を確認する。
                # 値・数式 / 書式 / Obj / VBA全文が全ペアで差分なしなら、
                # 「内部バイナリ差のみ」としてお客様確認対象から除外し、監査ログだけに残す。
                _t0 = time.perf_counter()
                if (
                    decision.action == 'conflict'
                    and d_after_path.suffix.lower() in {'.xls', '.xlsm'}
                    and excel_basic_result.supported
                    and excel_basic_result.applied_count == 0
                    and excel_basic_result.conflict_applied_count == 0
                    and excel_basic_result.skipped_by_mode_count == 0
                    and excel_basic_result.pending_count == 0
                    and not excel_basic_result.rows
                ):
                    excel_pair_dir_for_check = report_dir / '_runtime_temp' / 'pair_diffs' / safe_html_stem(rel)
                    excel_binary_only_diff, excel_binary_only_note = classify_excel_binary_only_diff(
                        rel_path=rel,
                        report_dir=report_dir,
                        pair_dir=excel_pair_dir_for_check,
                        a_path=excel_a_path,
                        b_path=excel_b_path,
                        c_path=excel_c_path,
                        html_generated=any(excel_html_result.values()),
                        objects_enabled=effective_excel_extract_objects,
                        vba_enabled=effective_excel_vba_diff_enabled,
                    )

                    if excel_binary_only_diff:
                        decision.action = 'excel_binary_only_diff'
                        decision.reason = (
                            'Excel: 値・数式・書式・Object機能・VBA全文はいずれも実質差分なし。'
                            'Object位置・寸法のみの環境差は除外し、内部バイナリ差として確認対象から除外'
                        )
                        decision.note = (
                            f'{decision.note}; excel_binary_only_diff=1; {excel_binary_only_note}'
                        ).strip('; ')
                        excel_binary_only_rows.append({
                            'rel_path': rel,
                            'kind': 'excel',
                            'action': decision.action,
                            'reason': decision.reason,
                            'note': excel_binary_only_note,
                        })
                        print(f'[EXCEL-BINARY-ONLY-DIFF] {rel}: 確認対象から除外 / {excel_binary_only_note}', flush=True)
                    else:
                        excel_basic_result.pending_count += 1
                        excel_basic_result.rows.append(_excel_merge_row(
                            rel_path=rel,
                            sheet_name='',
                            cell_coord='',
                            prop_label='VBA/Obj等',
                            a_text='',
                            b_text='',
                            c_text='',
                            d_text='Cベース維持／基本属性反映分は適用済み',
                            result='未対応・確認必要',
                            needs_review=True,
                            reason=(
                                'マクロ対応形式のファイル差分がありますが、'
                                'セル基本属性の競合では説明できません。'
                                'VBA / Obj / コメント / ブック設定等を確認してください。 '
                                + excel_binary_only_note
                            ),
                        ))
                        excel_basic_result.notes.append('nonbasic_excel_difference_review=1')
                excel_timing['binary_only_check_sec'] = f'{time.perf_counter() - _t0:.2f}'

                excel_basic_merge_rows.extend(excel_basic_result.rows)
                excel_large_diff_sheet_rows.extend(excel_basic_result.large_diff_sheet_rows)
                excel_large_diff_pattern_rows.extend(excel_basic_result.large_diff_pattern_rows)
                excel_large_diff_transition_rows.extend(excel_basic_result.large_diff_transition_rows)
                excel_bulk_format_trial_rows.extend(excel_basic_result.bulk_format_trial_rows)
                excel_bulk_format_full_verify_rows.extend(excel_basic_result.bulk_format_full_verify_rows)

                if excel_basic_result.large_diff_sheet_rows:
                    # 調査版では、大量差分対象ファイルは部分反映のDを残さない。
                    # apply_b_change_to_c 等でBコピーになっている場合も含め、
                    # 最終Dは未変更のC原本へ戻す。
                    if c_path is not None and c_path.exists() and d_after_path.exists():
                        # 既存Dがreadonlyの場合、copy2で上書きする前にD側だけ解除する。
                        make_modified_d_target_writable(d_after_path, reason='excel_large_diff_restore_c:before_copy')
                        shutil.copy2(c_path, d_after_path)
                        # copy2でC側readonly属性が戻るため、conflict確認対象としてD側はwritableへ戻す。
                        make_modified_d_target_writable(d_after_path, reason='excel_large_diff_restore_c:after_copy')
                    decision.action = 'conflict'
                    decision.reason = (
                        'Excel: 大量差分シートを検出。調査版では逐次D反映を行わず、'
                        'C原本を維持して一括反映方式の検討対象とする'
                    )
                    decision.note = (
                        f'{decision.note}; excel_large_diff_survey_guard=1; '
                        f'large_sheet_count={len(excel_basic_result.large_diff_sheet_rows)}; '
                        'd_restored_to_original_c=1'
                    ).strip('; ')
                    actual_rows_by_rel[rel]['note'] = decision.note
                    print(
                        f'[EXCEL-LARGE-DIFF-SURVEY-RESTORE] {rel}: '
                        f'large_sheet_count={len(excel_basic_result.large_diff_sheet_rows)} '
                        'DをC原本へ再固定（調査結果のため正式Dとしては使用不可）',
                        flush=True,
                    )

                if excel_basic_result.notes:
                    basic_note = '; '.join(excel_basic_result.notes)
                    decision.note = f'{decision.note}; {basic_note}'.strip('; ')
                    actual_rows_by_rel[rel]['note'] = decision.note
                    print(f'[EXCEL-BASIC-MERGE] {rel}: {basic_note}', flush=True)

                # ------------------------------------------------------------
                # Excel Phase 1 の最終判定:
                # ファイル全体のA/B/C不一致ではなく、対応済み属性単位の競合で判定する。
                # ------------------------------------------------------------
                if excel_basic_result.supported:
                    if excel_basic_result.pending_count > 0:
                        # 未対応属性/シート構成が含まれる場合は確認対象のまま残す。
                        if decision.action == 'conflict':
                            decision.reason = (
                                'Excel: Phase 1対象外または未対応項目を含むため確認必要。'
                                '対応済みセル属性はDへ反映済み'
                            )
                    elif excel_basic_result.conflict_applied_count > 0:
                        # 同一属性競合: B側をDへ入れた状態で確認対象。
                        decision.action = 'conflict'
                        decision.reason = (
                            f'Excel: セル基本属性競合 {excel_basic_result.conflict_applied_count}件。'
                            'B側をDへ一旦反映済みのため確認必要'
                        )
                        decision.note = (
                            f'{decision.note}; excel_phase1_conflict_applied='
                            f'{excel_basic_result.conflict_applied_count}'
                        ).strip('; ')
                    elif decision.action == 'conflict':
                        # ファイル単位ではA/B/Cが異なっていても、属性単位で衝突が無い場合は自動反映済み。
                        if args.merge_mode == 'c_changed_only':
                            decision.action = 'keep_c'
                            decision.reason = (
                                'Excel: 属性単位の競合なし。C変更箇所限定モードのため'
                                'C変更を維持し、C変更のないA→B変更は反映しない'
                            )
                        else:
                            decision.action = 'excel_basic_merged'
                            decision.reason = (
                                'Excel: セル基本属性は属性単位で競合なし。'
                                'A→B変更をCベースDへ自動反映済み'
                            )
                        decision.note = f'{decision.note}; excel_phase1_no_attribute_conflict'.strip('; ')

                    actual_rows_by_rel[rel]['decision'] = decision.action
                    actual_rows_by_rel[rel]['note'] = decision.note

                # ------------------------------------------------------------
                # お客様確認用HTML:
                # 全差分表示とは別に、Phase1で確認必要となったセル属性のみを表示する。
                # ------------------------------------------------------------
                _t0 = time.perf_counter()
                excel_review_dir = report_dir / '_runtime_temp' / 'pair_diffs' / safe_html_stem(rel)
                (
                    review_values_path,
                    review_formats_path,
                    excel_review_values_count,
                    excel_review_formats_count,
                ) = write_excel_review_required_htmls(
                    rel_path=rel,
                    output_dir=excel_review_dir,
                    d_path=d_after_path,
                    merge_rows=excel_basic_result.rows,
                )
                excel_review_values_html = str(review_values_path)
                excel_review_formats_html = str(review_formats_path)
                excel_timing['review_html_sec'] = f'{time.perf_counter() - _t0:.2f}'
                print(
                    f'[EXCEL-REVIEW-HTML] {rel}: '
                    f'values={excel_review_values_count}, formats={excel_review_formats_count}',
                    flush=True,
                )

                # D反映後にD側Excelが存在する場合は、D側VBA全文も保存する。
                # ただし keep_c は D=C が仕様であり、C側VBAは既に抽出済み。
                # ここで旧形式 .xls のDをExcel COMで開くと、内容を編集していなくても
                # バイナリが変化する環境があるため、keep_c のDは開かない。
                d_after_path = out_d / output_rel
                _t0 = time.perf_counter()
                if (
                    (decision.action in {'keep_c', 'excel_binary_only_diff'} or bool(excel_basic_result.large_diff_sheet_rows))
                    and c_path is not None
                    and c_path.exists()
                    and d_after_path.exists()
                    and d_after_path.suffix.lower() in EXCEL_EXTS
                ):
                    # keep_c の最終成果物は必ずC原本と完全同一に戻す。
                    # excel_c_path は入力保護用の作業コピーだが、VBA/Obj/HTML確認で
                    # Excel COMから開かれた後は .xls の内部バイナリが変化し得る。
                    # A/B/C原本はFix11でCOM処理から保護されているため、
                    # 最終Dの固定元には未変更の c_path（C原本）を使用する。
                    # keep_cでも、初期Cコピー由来のDがreadonlyだと copy2 上書きで
                    # Permission denied になるため、上書き前だけD側を解除する。
                    make_modified_d_target_writable(d_after_path, reason='excel_keep_c_or_large_diff_restore:before_copy')
                    shutil.copy2(c_path, d_after_path)
                    if excel_basic_result.large_diff_sheet_rows or decision.action == 'conflict':
                        # keep_cはC属性維持でよいが、large_diff/conflict確認対象はD編集対象なのでwritableへ戻す。
                        make_modified_d_target_writable(d_after_path, reason='excel_keep_c_or_large_diff_restore:after_copy')
                    vba_extract_d_note = (
                        'vba_full_extract_skipped=d:large_diff_survey_keep_c'
                        if excel_basic_result.large_diff_sheet_rows
                        else 'vba_full_extract_skipped=d:keep_c_equals_c'
                    )
                    decision.note = f'{decision.note}; after_apply_{vba_extract_d_note}'.strip('; ')
                    actual_rows_by_rel[rel]['note'] = decision.note
                    print(f'[VBA-FULL-EXTRACT-D] {rel}: {vba_extract_d_note}', flush=True)
                    print(f'[EXCEL-KEEP-C-RESTORE] {rel}: DをCの完全コピーとして再固定', flush=True)
                elif d_after_path.exists() and d_after_path.suffix.lower() in EXCEL_EXTS:
                    if effective_excel_vba_diff_enabled:
                        vba_extract_d_note = extract_vba_full_for_excel_rel(
                            rel=rel,
                            report_dir=report_dir,
                            dir_a=dir_a,
                            dir_b=dir_b,
                            dir_c=dir_c,
                            out_d=out_d,
                            a_path=None,
                            b_path=None,
                            c_path=None,
                            d_path=d_after_path,
                        )
                    else:
                        vba_extract_d_note = 'vba_full_extract_skipped=d:user_option_off'
                    if vba_extract_d_note:
                        decision.note = f'{decision.note}; after_apply_{vba_extract_d_note}'.strip('; ')
                        actual_rows_by_rel[rel]['note'] = decision.note
                        print(f'[VBA-FULL-EXTRACT-D] {rel}: {vba_extract_d_note}', flush=True)

                excel_timing['vba_d_sec'] = f'{time.perf_counter() - _t0:.2f}'
                excel_timing['total_sec'] = f'{time.perf_counter() - excel_file_t0:.2f}'
                excel_timing['decision'] = str(decision.action)
                excel_timing['applied'] = str(excel_basic_result.applied_count)
                excel_timing['conflict_applied'] = str(excel_basic_result.conflict_applied_count)
                excel_timing['pending'] = str(excel_basic_result.pending_count)
                excel_timing_rows.append(excel_timing)
                print(
                    f'[TIME-EXCEL] {rel}: '
                    f'snapshot={excel_timing.get("snapshot_sec", "0.00")} '
                    f'decision={excel_timing.get("decision_sec", "0.00")} '
                    f'vba_abc={excel_timing.get("vba_abc_sec", "0.00")} '
                    f'pair_html_obj={excel_timing.get("pair_html_obj_sec", "0.00")} '
                    f'base_d_copy={excel_timing.get("base_d_copy_sec", "0.00")} '
                    f'phase1_merge={excel_timing.get("phase1_merge_sec", "0.00")} '
                    f'binary_only_check={excel_timing.get("binary_only_check_sec", "0.00")} '
                    f'review_html={excel_timing.get("review_html_sec", "0.00")} '
                    f'vba_d={excel_timing.get("vba_d_sec", "0.00")} '
                    f'total={excel_timing.get("total_sec", "0.00")} sec',
                    flush=True,
                )

                actual_rows_by_rel[rel]['out_d_exists'] = (out_d / output_rel).exists()

                # ------------------------------------------------------------
                # Excel差分ビューア用 index 行を記録
                # ------------------------------------------------------------
                # HTML詳細は _runtime_temp/pair_diffs/<対象Excel名>/ 配下に生成される。
                # ただし keep_temp=False 等でHTMLが存在しない場合でも、
                # Excel本体のWinMerge比較用にA/B/C/Dパスは記録する。
                excel_pair_dir = report_dir / '_runtime_temp' / 'pair_diffs' / safe_html_stem(rel)
                excel_vba_root = report_dir / 'excel_vba_extract'
                excel_compare_rows.append({
                    'rel_path': rel,
                    'a_path': str(a_path) if a_path else '',
                    'b_path': str(b_path) if b_path else '',
                    'c_path': str(c_path) if c_path else '',
                    'd_path': str(d_after_path) if d_after_path.exists() else '',
                    'pair_diff_dir': str(excel_pair_dir),
                    'vba_extract_root': str(excel_vba_root),
                    'has_a_vs_b': str(int(bool(excel_html_result.get('a_vs_b', False)))),
                    'has_a_vs_c': str(int(bool(excel_html_result.get('a_vs_c', False)))),
                    'has_b_vs_c': str(int(bool(excel_html_result.get('b_vs_c', False)))),
                    'decision': str(decision.action),
                    'basic_merge_applied': str(excel_basic_result.applied_count),
                    'basic_merge_conflict_applied': str(excel_basic_result.conflict_applied_count),
                    'basic_merge_skipped_by_mode': str(excel_basic_result.skipped_by_mode_count),
                    'basic_merge_pending': str(excel_basic_result.pending_count),
                    'large_diff_survey_guard': '1' if excel_basic_result.large_diff_sheet_rows else '0',
                    'large_diff_sheet_count': str(len(excel_basic_result.large_diff_sheet_rows)),
                    'review_values_html': excel_review_values_html,
                    'review_formats_html': excel_review_formats_html,
                    'review_values_count': str(excel_review_values_count),
                    'review_formats_count': str(excel_review_formats_count),
                    'binary_only_diff': '1' if excel_binary_only_diff else '0',
                    'review_class': 'binary_only_internal_diff' if excel_binary_only_diff else ('needs_review' if excel_basic_result.needs_review or decision.action == 'conflict' else 'resolved'),
                    'needs_review': '1' if excel_basic_result.needs_review or decision.action == 'conflict' else '0',
                    'd_applied': '1' if (excel_basic_result.applied_count or excel_basic_result.conflict_applied_count or decision.action == 'apply_b_change_to_c') else '0',
                    'note': str(actual_rows_by_rel[rel]['note']),
                })

            # -------------------------------
            # BINARY
            # -------------------------------
            else:
                decision = decide_binary(a_path, b_path, c_path)

                actual_rows_by_rel[rel]['decision'] = decision.action
                actual_rows_by_rel[rel]['note'] = decision.note
                actual_rows_by_rel[rel]['html_generated'] = False

                if a_path and b_path and not same_file(a_path, b_path):
                    binary_note = 'binary_diff_detected_report_not_generated_use_winmerge_gui_for_hex_review'
                    decision.note = f'{decision.note}; {binary_note}'.strip('; ')
                    actual_rows_by_rel[rel]['note'] = decision.note

                apply_decision(decision, rel, b_path, out_d, output_rel_path=output_rel)
                actual_rows_by_rel[rel]['out_d_exists'] = (out_d / output_rel).exists()

            # root個別除外理由を note に追記
            extra_notes = []
            for root_key in ('A', 'B', 'C'):
                reason = exclusion_reason_for_root(rel, root_key, exclude_rules)
                if reason:
                    extra_notes.append(f'root個別除外: {reason}')

            note_out = decision.note
            if extra_notes:
                if note_out:
                    note_out += ' | '
                note_out += ' | '.join(extra_notes)

            # ------------------------------------------------------------
            # 判定条件を note に追記
            # ------------------------------------------------------------
            # 特に conflict_report.csv をお客様が見たときに、
            # 「どの条件で conflict と判定されたのか」
            # 「現状Dへ何が反映されているのか」
            # が分かるようにする。
            decision_condition_note = build_decision_condition_note(
                action=decision.action,
                kind=kind,
                exists_a=exists_a,
                exists_b=exists_b,
                exists_c=exists_c,
            )
            if decision_condition_note and decision_condition_note not in note_out:
                if note_out:
                    note_out += ' | '
                note_out += decision_condition_note

            actual_rows_by_rel[rel]['note'] = note_out

            merge_rows.append({
                'rel_path': rel,
                'kind': kind,
                'exists_a': str(int(exists_a)),
                'exists_b': str(int(exists_b)),
                'exists_c': str(int(exists_c)),
                'action': decision.action,
                'reason': decision.reason,
                'note': note_out,
            })

            if decision.action == 'conflict':
                conflict_rows.append({
                    'rel_path': rel,
                    'kind': kind,
                    'reason': decision.reason,
                    'note': note_out
                })

            # coverage seen は「実際に in_scope として処理した rel」のみ
            if scope_name in seen_in_scope_by_scope:
                seen_in_scope_by_scope[scope_name].add(rel)

        except Exception as e:
            note = f'processing_error={e}'

            actual_rows_by_rel.setdefault(rel, {})
            actual_rows_by_rel[rel].update({
                'decision': 'conflict',
                'html_generated': False,
                'out_d_exists': (out_d / output_rel_for_d(rel, logical_index_c, sysbld_root_c)).exists(),
                'note': note,
            })

            merge_rows.append({
                'rel_path': rel,
                'kind': kind,
                'exists_a': str(int(exists_a)),
                'exists_b': str(int(exists_b)),
                'exists_c': str(int(exists_c)),
                'action': 'conflict',
                'reason': 'processing_failed',
                'note': note
            })

            conflict_rows.append({
                'rel_path': rel,
                'kind': kind,
                'reason': 'processing_failed',
                'note': note
            })

    # ------------------------------------------------------------
    # Excel Phase 1: セル基本属性のD反映レポート
    # ------------------------------------------------------------
    excel_basic_merge_fields = [
        'rel_path', 'sheet', 'cell', 'property',
        'a_value', 'b_value', 'c_value', 'd_value',
        'result', 'needs_review', 'reason',
    ]
    with (report_dir / 'excel_basic_merge_apply_report.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=excel_basic_merge_fields, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(excel_basic_merge_rows)
    print(
        f'[EXCEL-BASIC-MERGE-REPORT] rows={len(excel_basic_merge_rows)} '
        f'file={report_dir / "excel_basic_merge_apply_report.csv"}',
        flush=True,
    )

    # ------------------------------------------------------------
    # 大量差分調査用: 逐次D反映をガードした .xls シート一覧
    # ------------------------------------------------------------
    excel_large_diff_fields = [
        'rel_path', 'sheet', 'used_cells',
        'content', 'fill', 'border', 'number_format', 'font', 'total',
        'threshold', 'action', 'reason',
    ]
    with (report_dir / 'excel_large_diff_sheet_survey.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=excel_large_diff_fields, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(excel_large_diff_sheet_rows)
    print(
        f'[EXCEL-LARGE-DIFF-SURVEY-REPORT] rows={len(excel_large_diff_sheet_rows)} '
        f'file={report_dir / "excel_large_diff_sheet_survey.csv"}',
        flush=True,
    )

    # ------------------------------------------------------------
    # Fix24: 大量差分の構造調査レポート
    # ------------------------------------------------------------
    excel_large_pattern_fields = [
        'rel_path', 'sheet', 'property', 'method', 'change_class', 'count',
        'min_cell', 'max_cell', 'row_min', 'row_max', 'col_min', 'col_max',
        'row_count', 'horizontal_run_count', 'largest_horizontal_run',
        'sample_cells', 'note',
    ]
    with (report_dir / 'excel_large_diff_pattern_summary.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=excel_large_pattern_fields, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(excel_large_diff_pattern_rows)
    print(
        f'[EXCEL-LARGE-DIFF-PATTERN-REPORT] rows={len(excel_large_diff_pattern_rows)} '
        f'file={report_dir / "excel_large_diff_pattern_summary.csv"}',
        flush=True,
    )

    excel_large_transition_fields = [
        'rel_path', 'sheet', 'property', 'method', 'change_class', 'count',
        'a_signature', 'b_signature', 'c_signature',
        'min_cell', 'max_cell', 'horizontal_run_count',
        'largest_horizontal_run', 'sample_cells', 'note',
    ]
    with (report_dir / 'excel_large_diff_transition_summary.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=excel_large_transition_fields, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(excel_large_diff_transition_rows)
    print(
        f'[EXCEL-LARGE-DIFF-TRANSITION-REPORT] rows={len(excel_large_diff_transition_rows)} '
        f'file={report_dir / "excel_large_diff_transition_summary.csv"}',
        flush=True,
    )

    # ------------------------------------------------------------
    # Fix25/Fix27: 大量書式一括反映の代表セル検証
    # ------------------------------------------------------------
    excel_bulk_format_trial_fields = [
        'rel_path', 'sheet', 'range', 'sample_cell', 'property',
        'b_value', 'd_value', 'sample_check', 'apply_seconds', 'note',
    ]
    with (report_dir / 'excel_bulk_format_trial_check.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=excel_bulk_format_trial_fields, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(excel_bulk_format_trial_rows)
    print(
        f'[EXCEL-BULK-FORMAT-TRIAL-REPORT] rows={len(excel_bulk_format_trial_rows)} '
        f'file={report_dir / "excel_bulk_format_trial_check.csv"}',
        flush=True,
    )

    # ------------------------------------------------------------
    # Fix26/Fix27: 大量書式一括反映の保存後全範囲検証
    # ------------------------------------------------------------
    excel_bulk_full_verify_fields = [
        'rel_path', 'sheet', 'range', 'property',
        'checked_cells', 'checked_attributes',
        'xlrd_mismatch_count', 'com_recheck_count',
        'com_confirmed_mismatch_count', 'mismatch_sample_cells',
        'verify_result', 'verify_seconds', 'note',
    ]
    with (report_dir / 'excel_bulk_format_full_verify.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=excel_bulk_full_verify_fields, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(excel_bulk_format_full_verify_rows)
    print(
        f'[EXCEL-BULK-FORMAT-FULL-VERIFY-REPORT] rows={len(excel_bulk_format_full_verify_rows)} '
        f'file={report_dir / "excel_bulk_format_full_verify.csv"}',
        flush=True,
    )

    # ------------------------------------------------------------
    # Excel高速化調査用: 工程別処理時間レポート
    # ------------------------------------------------------------
    excel_timing_fields = [
        'rel_path', 'snapshot_sec', 'decision_sec', 'vba_abc_sec',
        'pair_html_obj_sec', 'base_d_copy_sec', 'phase1_merge_sec',
        'binary_only_check_sec', 'review_html_sec', 'vba_d_sec',
        'total_sec', 'decision', 'applied', 'conflict_applied', 'pending',
    ]
    with (report_dir / 'excel_timing_profile.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=excel_timing_fields, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(excel_timing_rows)
    print(
        f'[TIME-EXCEL-REPORT] rows={len(excel_timing_rows)} '
        f'file={report_dir / "excel_timing_profile.csv"}',
        flush=True,
    )

    # ------------------------------------------------------------
    # Excel差分ビューア用: Excel対象ファイル一覧と実パスを出力
    # ------------------------------------------------------------
    excel_compare_index_fields = [
        'rel_path',
        'a_path',
        'b_path',
        'c_path',
        'd_path',
        'pair_diff_dir',
        'vba_extract_root',
        'has_a_vs_b',
        'has_a_vs_c',
        'has_b_vs_c',
        'decision',
        'basic_merge_applied',
        'basic_merge_conflict_applied',
        'basic_merge_skipped_by_mode',
        'basic_merge_pending',
        'large_diff_survey_guard',
        'large_diff_sheet_count',
        'review_values_html',
        'review_formats_html',
        'review_values_count',
        'review_formats_count',
        'binary_only_diff',
        'review_class',
        'needs_review',
        'd_applied',
        'note',
    ]
    with (report_dir / 'excel_compare_index.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=excel_compare_index_fields, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(excel_compare_rows)
    print(f'[EXCEL-INDEX] rows={len(excel_compare_rows)} file={report_dir / "excel_compare_index.csv"}', flush=True)

    excel_binary_only_fields = ['rel_path', 'kind', 'action', 'reason', 'note']
    with (report_dir / 'excel_binary_only_diff_report.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=excel_binary_only_fields, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(excel_binary_only_rows)
    print(
        f'[EXCEL-BINARY-ONLY-REPORT] rows={len(excel_binary_only_rows)} '
        f'file={report_dir / "excel_binary_only_diff_report.csv"}',
        flush=True,
    )

    with (report_dir / 'merge_report.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(
            f,
            fieldnames=['rel_path', 'kind', 'exists_a', 'exists_b', 'exists_c', 'action', 'reason', 'note']
        )
        writer.writeheader()
        writer.writerows(merge_rows)

    with (report_dir / 'conflict_report.csv').open('w', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=['rel_path', 'kind', 'reason', 'note'])
        writer.writeheader()
        writer.writerows(conflict_rows)

    # text conflict で、CベースへA→B特注差分をどう適用したかを記録する詳細ログ。
    #
    # 注意:
    #   b_range / c_range は本来 "4-4" のような「行範囲」を表す。
    #   ただしCSVをExcelで直接開くと、"4-4" が「4月4日」に自動変換されることがある。
    #   そのため、CSV出力時だけ "B行:4-4" / "C行:4-4" のように接頭辞を付け、
    #   Excelの日付自動変換を避ける。
    def _excel_safe_line_range(value: Any, *, prefix: str) -> str:
        s = str(value or '').strip()
        if not s:
            return ''

        # whole_file は行範囲ではないため、そのまま残す
        if s == 'whole_file':
            return s

        # 既に接頭辞付きなら二重付与しない
        if s.startswith(prefix):
            return s

        # 複数範囲 "4-4;10-12" も読みやすくする
        parts = [p.strip() for p in s.split(';') if p.strip()]
        if not parts:
            return s

        return '; '.join(
            p if p.startswith(prefix) else f'{prefix}{p}'
            for p in parts
        )

    def _format_conflict_apply_rows_for_csv(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
        out = []
        for row in rows:
            r = dict(row)
            r['b_range'] = _excel_safe_line_range(r.get('b_range', ''), prefix='B行:')
            r['c_range'] = _excel_safe_line_range(r.get('c_range', ''), prefix='C行:')
            for key in ('encoding_A', 'encoding_B', 'encoding_C', 'encoding_D', 'encoding_D_source'):
                r.setdefault(key, '')
            out.append(r)
        return out

    conflict_apply_fields = [
        'rel_path', 'merge_type', 'risk_level', 'applied_policy', 'function_name',
        'b_change_block_count', 'c_change_block_count', 'overlap_exists',
        'b_range', 'c_range', 'applied_to_d', 'c_backup_path',
        # encoding fix:
        # 文字化け確認用に、A/B/C読込encodingとD保存encodingをCSVへ出す。
        'encoding_A', 'encoding_B', 'encoding_C', 'encoding_D', 'encoding_D_source',
        'note'
    ]
    with (report_dir / 'conflict_merge_apply_report.csv').open('w', encoding='utf-8-sig', newline='') as f:
        # extrasaction='ignore' を付けて、今後ログ列が増えてもCSV出力で落ちないようにする。
        writer = csv.DictWriter(f, fieldnames=conflict_apply_fields, extrasaction='ignore')
        writer.writeheader()
        writer.writerows(_format_conflict_apply_rows_for_csv(conflict_apply_rows))

    if args.emit_scope_reports:
        write_scope_reports(
            report_dir / '_scope_debug',
            dir_a,
            dir_b,
            dir_c,
            rels,
            in_scope_count,
            scope_excluded_rows,
            pending_scope_rows,
            args.scope_profile
        )

    sample_d = Path(args.sample_d).resolve() if args.sample_d else None
    filtered_sample_d: Optional[Path] = None

    if sample_d and sample_d.exists():
        if args.scope_profile == 'all':
            filtered_sample_d = sample_d
        else:
            filtered_sample_d = report_dir / '_runtime_temp' / 'sample_D_scope_filtered'
            if filtered_sample_d.exists():
                shutil.rmtree(filtered_sample_d, ignore_errors=True)
            filtered_sample_d.mkdir(parents=True, exist_ok=True)

            copied_sample_count = 0
            skipped_text_compat_sample_count = 0
            for rel in rels:
                if is_text_compat_excluded_rel(
                    rel,
                    args=args,
                    dir_a=dir_a,
                    dir_b=dir_b,
                    dir_c=dir_c,
                    sysbld_root_a=sysbld_root_a,
                    sysbld_root_b=sysbld_root_b,
                    sysbld_root_c=sysbld_root_c,
                ):
                    skipped_text_compat_sample_count += 1
                    continue

                scope_name, scope_status, scope_reason = evaluate_scope(rel, all_rel_keys, args.scope_profile)
                if scope_status != 'in_scope':
                    continue
                sample_rel = output_rel_for_d(rel, logical_index_c, sysbld_root_c)
                src = sample_d / sample_rel
                if src.exists():
                    dst = filtered_sample_d / sample_rel
                    if safe_copy2_for_runtime(src, dst, context='sample_D_scope_filtered'):
                        copied_sample_count += 1

            if args.content_scope == 'text-only':
                print(
                    f'[TEXT-COMPAT] filtered sample_D files={copied_sample_count} '
                    f'skipped_excel_generated_c={skipped_text_compat_sample_count}'
                )

        validate_against_sample_d(
            out_d,
            filtered_sample_d,
            report_dir,
            content_scope=args.content_scope,
            active_rel_set=effective_rel_set if args.content_scope == 'text-only' else None,
        )
        validate_status_map = read_validate_status_map(report_dir)
        for rel, status in validate_status_map.items():
            actual_rows_by_rel.setdefault(rel, {})
            actual_rows_by_rel[rel]['validate_status'] = status

    write_generated_d_output_integrity_check(
        out_d=out_d,
        report_dir=report_dir,
        effective_rel_set=effective_rel_set,
        logical_index_c=logical_index_c,
        c_sysbld_physical_root=sysbld_root_c,
        args=args,
        dir_a=dir_a,
        dir_b=dir_b,
        dir_c=dir_c,
        sysbld_root_a=sysbld_root_a,
        sysbld_root_b=sysbld_root_b,
        sysbld_root_c=sysbld_root_c,
    )

    try:
        with (report_dir / 'execution_conditions.txt').open('w', encoding='utf-8') as f:
            f.write(f'app_version={APP_VERSION}\n')
            f.write(f'merge_base={args.merge_base}\n')
            f.write(f'diff_source={args.diff_source}\n')
            f.write(f'content_scope={args.content_scope}\n')
            f.write(f'merge_mode={args.merge_mode}\n')
            f.write(f'text_merge_mode_compat={args.text_merge_mode}\n')
            f.write(f'winmerge_exe={args.winmerge_exe}\n')
            f.write(f'winmerge_ini_base={args.winmerge_ini}\n')
            f.write(f'winmerge_ini_effective={effective_ini or ""}\n')
            f.write(f'wm_ignore_space_mode={args.wm_ignore_space_mode}\n')
            f.write(f'wm_ignore_case_mode={args.wm_ignore_case_mode}\n')
            f.write(f'wm_ignore_blank_lines_mode={args.wm_ignore_blank_lines_mode}\n')
            f.write(f'wm_ignore_eol_mode={args.wm_ignore_eol_mode}\n')
            f.write(f'exclude_exts={args.exclude_exts}\n')
            f.write(f'exclude_dirs={args.exclude_dirs}\n')
            f.write(f'exclude_exts_a={args.exclude_exts_a}\n')
            f.write(f'exclude_exts_b={args.exclude_exts_b}\n')
            f.write(f'exclude_exts_c={args.exclude_exts_c}\n')
            f.write(f'exclude_dirs_a={args.exclude_dirs_a}\n')
            f.write(f'exclude_dirs_b={args.exclude_dirs_b}\n')
            f.write(f'exclude_dirs_c={args.exclude_dirs_c}\n')
            f.write(f'keep_temp={args.keep_temp}\n')
            f.write(f'excel_extract_objects={args.excel_extract_objects}\n')
            f.write(f'excel_object_mode={args.excel_object_mode}\n')
            f.write(f'excel_max_rows_per_sheet={args.excel_max_rows_per_sheet}\n')
            f.write(f'excel_vba_diff_mode={args.excel_vba_diff_mode}\n')
            f.write(f'generate_pair_html={args.generate_pair_html}\n')
            f.write(f'effective_generate_pair_html={effective_generate_pair_html}\n')
            f.write(f'effective_excel_extract_objects={effective_excel_extract_objects}\n')
            f.write(f'effective_excel_max_rows_per_sheet={effective_excel_max_rows_per_sheet}\n')
            f.write(f'text_pair_report_engine={args.text_pair_report_engine}\n')
            f.write(f'text_pair_winmerge_threshold_mib={args.text_pair_winmerge_threshold_mib:g}\n')
            f.write(f'text_pair_winmerge_threshold_bytes={TEXT_PAIR_WINMERGE_THRESHOLD_BYTES}\n')
            f.write(f'scope_profile={args.scope_profile}\n')
            f.write(f'emit_scope_reports={args.emit_scope_reports}\n')
            f.write(f'debug_single_target={args.debug_single_target}\n')
            f.write(f'debug_target_rel={args.debug_target_rel}\n')
            f.write(f'debug_target_prefix={args.debug_target_prefix}\n')
            f.write(f'post_mismatch_check={args.post_mismatch_check}\n')
            f.write(f'post_mismatch_action={args.post_mismatch_action}\n')
            f.write(f'post_mismatch_max={args.post_mismatch_max}\n')
            f.write(f'post_mismatch_classify={args.post_mismatch_classify}\n')
            f.write(f'progress_every={args.progress_every}\n')
            f.write(f'skip_expected_analysis={args.skip_expected_analysis}\n')
            f.write(f'sysbld_alias_A={sysbld_root_a}->sysbld\n')
            f.write(f'sysbld_alias_B={sysbld_root_b}->sysbld\n')
            f.write(f'sysbld_alias_C={sysbld_root_c}->sysbld\n')
            f.write('binary_pair_report_policy=not_generated_use_hash_decision_and_manual_winmerge_gui_for_hex_review\n')
            f.write('text_pair_report_policy=always_generate_a_vs_b\n')

        if args.post_mismatch_check:
            run_post_mismatch_check(
                report_dir=report_dir,
                out_d=out_d,
                sample_d=sample_d,
                filtered_sample_d=filtered_sample_d,
                winmerge_exe=args.winmerge_exe,
                target_action=args.post_mismatch_action,
                max_reports=args.post_mismatch_max,
                classify_html=args.post_mismatch_classify,
            )

        if not args.skip_expected_analysis:
            expected_root_for_analysis = (
                filtered_sample_d if filtered_sample_d and filtered_sample_d.exists()
                else (sample_d if sample_d and sample_d.exists() else None)
            )
            run_expected_source_analysis(
                report_dir=report_dir,
                dir_a=dir_a,
                dir_b=dir_b,
                dir_c=dir_c,
                out_d=out_d,
                expected_d=expected_root_for_analysis,
                logical_index_a=logical_index_a,
                logical_index_b=logical_index_b,
                logical_index_c=logical_index_c,
                sysbld_root_c=sysbld_root_c,
                content_scope=args.content_scope,
            )
            write_abc_state_explanation_table_xlsx(
                report_dir=report_dir,
                merge_mode=args.merge_mode,
            )
            write_smart_vs_c_changed_only_one_page_summary_xlsx(
                report_dir=report_dir,
                merge_mode=args.merge_mode,
            )
        else:
            print('[ANALYSIS-SKIP] --skip-expected-analysis 指定のため分析CSV生成をスキップしました。')

        if not args.skip_expected_analysis:
            try:
                run_generated_d_rule_check(
                    dir_a=dir_a,
                    dir_b=dir_b,
                    dir_c=dir_c,
                    out_d=out_d,
                    report_dir=report_dir,
                    active_rel_set=(
                        {normalize_rel_path(r) for r in rels}
                        if args.debug_single_target else None
                    ),
                )
            except Exception as e:
                print(f'[RULE-CHECK-ERROR] generated D rule check failed: {e}')

        # Rule Check結果まで反映して、最終的に人が開くべきExcelだけを列挙する。
        write_excel_manual_review_reports(report_dir, excel_compare_rows)

        if args.open_winmerge and args.winmerge_exe:
            left = str(out_d)
            right = str(
                filtered_sample_d if filtered_sample_d and filtered_sample_d.exists()
                else (sample_d if sample_d and sample_d.exists() else dir_c)
            )
            launch_winmerge(
                args.winmerge_exe,
                left,
                right,
                str(effective_ini) if effective_ini else (args.winmerge_ini or None)
            )

        print(f'DONE: {APP_VERSION} generated_D を作成しました。')
        print(f'out_d      : {out_d}')
        print(f'report_dir : {report_dir}')
        print(f'conflicts  : {len(conflict_rows)}')
        print(f'conflict applied log rows: {len(conflict_apply_rows)}')

        write_target_coverage_report(
            expected_files_by_scope=expected_files_by_scope,
            seen_in_scope_by_scope=seen_in_scope_by_scope,
            report_dir=report_dir,
        )

        return 0
    finally:
        cleanup_runtime_temp(report_dir, keep_temp=args.keep_temp)



def _format_elapsed_hms(elapsed_seconds: float) -> str:
    """経過秒を、24時間を超えても崩れない HH:MM:SS 形式へ変換する。"""
    total_seconds = max(0, int(elapsed_seconds))
    hours, remainder = divmod(total_seconds, 3600)
    minutes, seconds = divmod(remainder, 60)
    return f'{hours:02d}:{minutes:02d}:{seconds:02d}'


def _print_execution_time_summary(
    *,
    started_at: datetime,
    started_perf: float,
    status: str,
) -> None:
    """mainの終了状態と総実行時間を、リダイレクト先ログの末尾へ必ず出力する。"""
    ended_at = datetime.now()
    elapsed_seconds = max(0.0, time.perf_counter() - started_perf)

    print('', flush=True)
    print('=' * 60, flush=True)
    print('[EXECUTION TIME]', flush=True)
    print(f'開始日時 : {started_at:%Y-%m-%d %H:%M:%S}', flush=True)
    print(f'終了日時 : {ended_at:%Y-%m-%d %H:%M:%S}', flush=True)
    print(f'実行時間 : {_format_elapsed_hms(elapsed_seconds)}', flush=True)
    print(f'実行秒数 : {elapsed_seconds:.1f} sec', flush=True)
    print(f'終了状態 : {status}', flush=True)
    print('=' * 60, flush=True)


def main() -> int:
    """総実行時間を必ずログ末尾へ残すためのmainラッパー。"""
    started_at = datetime.now()
    started_perf = time.perf_counter()
    status = 'ERROR'

    try:
        return_code = _main_impl()
        status = 'SUCCESS' if return_code == 0 else f'FAILED (return_code={return_code})'
        return return_code
    except KeyboardInterrupt:
        status = 'INTERRUPTED (KeyboardInterrupt)'
        raise
    except SystemExit as exc:
        code = exc.code
        status = 'SUCCESS' if code in (None, 0) else f'FAILED (SystemExit={code})'
        raise
    except BaseException as exc:
        status = f'ERROR ({type(exc).__name__})'
        raise
    finally:
        _print_execution_time_summary(
            started_at=started_at,
            started_perf=started_perf,
            status=status,
        )




def _fix8b_normalize_generated_d_rule_check_df(check_df, report_dir: Path):
    """
    V28 Fix8B:
      generated_d_rule_check.csv を書き出す直前の DataFrame を補正する。

    背景:
      c_changed_only のExcel .xlsで、excel_basic_merge_apply_report.csv 上は全行「反映なし」
      かつDファイルも実在するのに、excel_compare_index.csv が0行等の影響で
      Phase1検証側が Dなし / NG_MISSING と判定するケースがあった。

    補正:
      1) D_exists=True かつ全行反映なしなら OK_EXCEL_PHASE1_NOOP
      2) D_exists=True の NG_MISSING は NGではなく CHECK_EXCEL_PROCESSING_FAILED_D_EXISTS
      3) 競合反映済みで罫線差分のみなら CHECK_EXCEL_CONFLICT_APPLIED
    """
    if check_df is None or check_df.empty:
        return check_df

    try:
        import pandas as pd  # type: ignore
    except Exception as e:
        print(f'[FIX8B-WARN] pandas import failed: {type(e).__name__}: {e}')
        return check_df

    apply_csv = report_dir / 'excel_basic_merge_apply_report.csv'
    if not apply_csv.exists():
        return check_df

    try:
        apply_df = pd.read_csv(apply_csv, encoding='utf-8-sig')
    except Exception:
        try:
            apply_df = pd.read_csv(apply_csv, encoding='cp932')
        except Exception as e:
            print(f'[FIX8B-WARN] excel_basic_merge_apply_report.csv を読めませんでした: {type(e).__name__}: {e}')
            return check_df

    if apply_df.empty or 'rel_path' not in apply_df.columns or 'result' not in apply_df.columns:
        return check_df

    apply_summary = {}
    try:
        rel_series = apply_df['rel_path'].astype(str).map(normalize_rel_path)
    except Exception:
        rel_series = apply_df['rel_path'].astype(str)

    for rel, g in apply_df.groupby(rel_series, dropna=False):
        rel = normalize_rel_path(str(rel or ''))
        if not rel:
            continue
        results = set(str(x).strip() for x in g.get('result', pd.Series(dtype=str)).fillna('').tolist())
        total = int(len(g))
        noop_results = {'反映なし', 'Cに既に反映済み', ''}
        all_noop = total > 0 and all(r in noop_results for r in results)
        has_conflict_applied = any(r == 'DへBを一旦反映・確認必要' for r in results)
        has_apply = has_conflict_applied or any(r in {'DへBを反映', 'DへBを反映済み', '反映済み'} for r in results)
        has_pending = any(r in {'確認必要', 'PENDING', 'pending'} for r in results)

        apply_summary[rel] = {
            'total': total,
            'all_noop': all_noop,
            'has_conflict_applied': has_conflict_applied,
            'has_apply': has_apply,
            'has_pending': has_pending,
        }

    def _is_border_only_note(note: str) -> bool:
        s = str(note or '')
        if '罫線:' not in s:
            return False
        return not any(m in s for m in ('値・数式:', '塗り:', '表示形式:', 'フォント:'))

    changed = 0
    changed_noop = 0
    changed_d_exists = 0
    changed_border = 0

    for idx, row in check_df.iterrows():
        rel = normalize_rel_path(str(row.get('rel_path', '') or ''))
        stat = apply_summary.get(rel, {})
        check_result = str(row.get('check_result', '') or '')
        detail_note = str(row.get('detail_note', '') or '')
        d_exists_val = row.get('D_exists', False)
        if isinstance(d_exists_val, str):
            d_exists = d_exists_val.strip().lower() in {'true', '1', 'yes'}
        else:
            d_exists = bool(d_exists_val)

        d_path_s = str(row.get('D_path', '') or '')
        if not d_exists and d_path_s:
            try:
                d_exists = Path(d_path_s).exists()
                if d_exists:
                    check_df.at[idx, 'D_exists'] = True
            except Exception:
                pass

        if check_result == 'NG_MISSING' and d_exists and stat.get('all_noop'):
            check_df.at[idx, 'actual_d_state'] = 'Dあり_Cコピー維持_noop'
            check_df.at[idx, 'check_result'] = 'OK_EXCEL_PHASE1_NOOP'
            check_df.at[idx, 'detail_note'] = (
                'Fix8B: c_changed_onlyでExcel Phase1全行が反映なし。'
                'Dファイルは実在するため、Cコピー維持を正常扱い。'
            )
            changed += 1
            changed_noop += 1
            continue

        if check_result == 'NG_MISSING' and d_exists:
            check_df.at[idx, 'actual_d_state'] = 'Dあり_Excel処理結果確認'
            check_df.at[idx, 'check_result'] = 'CHECK_EXCEL_PROCESSING_FAILED_D_EXISTS'
            check_df.at[idx, 'detail_note'] = (
                'Fix8B: Phase1検証側はDなし扱いだが、実Dファイルは存在。'
                'Excel処理ログとD内容を確認。元detail=' + detail_note
            )
            changed += 1
            changed_d_exists += 1
            continue

        if (
            check_result == 'NG_EXCEL_PROPERTY_CONTENT'
            and stat.get('has_conflict_applied')
            and _is_border_only_note(detail_note)
        ):
            check_df.at[idx, 'actual_d_state'] = 'Excel競合属性へBを一旦反映済み_罫線差分のみ確認'
            check_df.at[idx, 'check_result'] = 'CHECK_EXCEL_CONFLICT_APPLIED'
            check_df.at[idx, 'detail_note'] = (
                'Fix8B: Excel Phase1仕様どおりDへBを一旦反映済み。'
                '保存後検証の不一致は罫線のみのため、NGではなく確認対象。'
                '元detail=' + detail_note
            )
            changed += 1
            changed_border += 1
            continue

    if changed:
        print(
            f'[FIX8B] generated_d_rule_check補正: total={changed} '
            f'noop_ok={changed_noop} d_exists_check={changed_d_exists} border_check={changed_border}'
        )

    return check_df

# ============================================================
# V18: 生成Dルールチェック
# ============================================================

def _v18_file_hash_for_rulecheck(path: Path) -> str | None:
    if path is None or not path.exists() or not path.is_file():
        return None
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b''):
            h.update(chunk)
    return h.hexdigest()


def _v18_same_file_for_rulecheck(p1: Path | None, p2: Path | None) -> bool:
    if p1 is None or p2 is None:
        return False
    if not p1.exists() or not p2.exists() or not p1.is_file() or not p2.is_file():
        return False
    try:
        if p1.stat().st_size != p2.stat().st_size:
            return False
    except Exception:
        return False
    return _v18_file_hash_for_rulecheck(p1) == _v18_file_hash_for_rulecheck(p2)


def _v18_expected_rule_from_action(action: str) -> tuple[str, str]:
    """
    action から、生成Dに期待する状態を返す。

    expected_source:
      C / B / NOT_EXISTS / CHECK_CONFLICT / SKIPPED / UNKNOWN
    """
    action = (action or '').strip()
    if action == 'keep_c':
        return 'DはCと一致すべき', 'C'
    if action == 'apply_b_change_to_c':
        return 'DはB特注差分反映結果としてBと一致すべき', 'B'
    if action == 'add_from_b':
        return 'DにB側追加ファイルとして存在し、Bと一致すべき', 'B'
    if action == 'delete_in_d':
        return 'Dから削除され、存在しないべき', 'NOT_EXISTS'
    if action == 'keep_deleted_in_c':
        return 'C側削除または対象外追加としてDに存在しないべき', 'NOT_EXISTS'
    if action == 'excel_basic_merged':
        return 'Excelセル基本属性を属性単位でCベースDへ自動反映', 'EXCEL_PHASE1'
    if action == 'excel_binary_only_diff':
        return 'Excel抽出項目差分なし（内部バイナリ差のみ）のためDはCを維持', 'C'
    if action == 'conflict':
        return 'conflictのため自動OK/NGではなく確認対象', 'CHECK_CONFLICT'
    if action == 'skipped':
        return 'scope/content条件により処理対象外', 'SKIPPED'
    return '未定義actionのため確認対象', 'UNKNOWN'


def _v18_resolve_physical_path_for_rulecheck(root_dir: Path, logical_rel: str, physical_rel: str | None) -> Path:
    rel = (physical_rel or '').strip()
    if rel and rel.lower() not in {'nan', 'none'}:
        return root_dir / normalize_rel_path(rel)
    return root_dir / normalize_rel_path(logical_rel)


def _v18_classify_actual_d_state(*, d_path: Path, a_path: Path, b_path: Path, c_path: Path) -> str:
    if not d_path.exists() or not d_path.is_file():
        return 'Dなし'
    matches = []
    if _v18_same_file_for_rulecheck(d_path, a_path):
        matches.append('A')
    if _v18_same_file_for_rulecheck(d_path, b_path):
        matches.append('B')
    if _v18_same_file_for_rulecheck(d_path, c_path):
        matches.append('C')
    if matches:
        return 'D=' + '='.join(matches)
    return 'Dあり_ABCいずれとも不一致'


def _validate_excel_phase1_d_from_report(report_dir: Path) -> dict[str, dict[str, str]]:
    """
    excel_basic_merge_apply_report.csv の D期待内容を、保存済みDブックから再読込して確認する。

    ここでの期待内容は「お客様期待値D」ではなく、
    Excel Phase 1 のマージ仕様から導いた、今回反映すべきセル属性の内容。
    """
    report_csv = report_dir / 'excel_basic_merge_apply_report.csv'
    index_csv = report_dir / 'excel_compare_index.csv'
    if not report_csv.exists() or not index_csv.exists() or openpyxl is None:
        return {}

    path_by_rel: dict[str, Path] = {}
    c_path_by_rel: dict[str, Path] = {}
    try:
        with index_csv.open('r', encoding='utf-8-sig', newline='') as f:
            for row in csv.DictReader(f):
                rel = normalize_rel_path(row.get('rel_path', ''))
                d_path = str(row.get('d_path', '') or '').strip()
                c_path = str(row.get('c_path', '') or '').strip()
                if rel and d_path:
                    path_by_rel[rel] = Path(d_path)
                if rel and c_path:
                    c_path_by_rel[rel] = Path(c_path)
    except Exception:
        return {}

    grouped: dict[str, list[dict[str, str]]] = {}
    try:
        with report_csv.open('r', encoding='utf-8-sig', newline='') as f:
            for row in csv.DictReader(f):
                rel = normalize_rel_path(row.get('rel_path', ''))
                if rel:
                    grouped.setdefault(rel, []).append(row)
    except Exception:
        return {}

    label_to_prop = {
        '値・数式': 'content',
        '塗り': 'fill',
        '罫線': 'border',
        '表示形式': 'number_format',
        'フォント': 'font',
    }
    out: dict[str, dict[str, str]] = {}

    for rel, check_rows in grouped.items():
        d_path = path_by_rel.get(rel)
        if d_path is None or not d_path.exists():
            out[rel] = {
                'check_result': 'NG_MISSING',
                'actual_d_state': 'Dなし',
                'detail_note': 'Excel Phase 1反映対象だが生成Dファイルが存在しない',
            }
            continue

        wb = None
        mismatches: list[str] = []
        reviewed = any(str(r.get('needs_review', '')).strip() == '1' for r in check_rows)
        pending = any(str(r.get('result', '')).startswith('未対応') for r in check_rows)
        large_diff_survey = any(
            str(r.get('result', '')).strip() == '大量差分・一括反映方式検討必要'
            or str(r.get('property', '')).strip() == '大量差分シート'
            for r in check_rows
        )

        # 調査版の大量差分ファイルは、意図的にセル反映を行わずDをC原本へ戻している。
        # このケースを通常のPhase1セル反映チェックへ渡すと「セル位置なし」でNGになるため、
        # D=Cが維持されていることを検査し、調査対象のCHECKとして記録する。
        if large_diff_survey:
            c_path = c_path_by_rel.get(rel)
            if c_path is None or not c_path.exists():
                out[rel] = {
                    'check_result': 'NG_EXPECTED_SOURCE_MISSING',
                    'actual_d_state': '大量差分調査対象・C比較元なし',
                    'detail_note': '大量差分調査ではDをC維持とするが、比較元Cが存在しない',
                }
            elif sha256_file(d_path) != sha256_file(c_path):
                out[rel] = {
                    'check_result': 'NG_CONTENT',
                    'actual_d_state': '大量差分調査対象・DがCと不一致',
                    'detail_note': '大量差分調査ではDをC原本へ再固定すべきだが一致しない',
                }
            else:
                large_rows = [
                    r for r in check_rows
                    if str(r.get('result', '')).strip() == '大量差分・一括反映方式検討必要'
                    or str(r.get('property', '')).strip() == '大量差分シート'
                ]
                sheet_notes = ' / '.join(
                    f'{str(r.get("sheet", ""))}: {str(r.get("reason", ""))}'
                    for r in large_rows[:3]
                )
                out[rel] = {
                    'check_result': 'CHECK_EXCEL_LARGE_DIFF_SURVEY',
                    'actual_d_state': '大量差分検出・調査版ではDをC維持',
                    'detail_note': (
                        '大量差分のため逐次D反映を未実施。DはC原本と一致。'
                        '一括反映方式の検討対象。 ' + sheet_notes
                    ).strip(),
                }
            continue

        if d_path.suffix.lower() == '.xls':
            mismatches, validation_available = _validate_xls_com_phase1_rows(d_path, check_rows)
            if not validation_available and not mismatches:
                mismatches.append('.xls COM再検証を実施できませんでした')
        else:
            try:
                wb = openpyxl.load_workbook(
                    d_path,
                    data_only=False,
                    keep_vba=d_path.suffix.lower() == '.xlsm',
                    read_only=False,
                )
                for row in check_rows:
                    result_text = str(row.get('result', '') or '')
                    if result_text.startswith('未対応'):
                        continue
                    prop_label = str(row.get('property', '') or '')
                    prop = label_to_prop.get(prop_label)
                    sheet = str(row.get('sheet', '') or '')
                    coord = str(row.get('cell', '') or '')
                    expected = str(row.get('d_value', '') or '')
                    if not prop or not sheet or not coord or sheet not in wb.sheetnames:
                        mismatches.append(f'{sheet}!{coord} {prop_label}: 確認不能')
                        continue
                    actual = _human_excel_property_value(wb[sheet][coord], prop)
                    if actual != expected:
                        mismatches.append(f'{sheet}!{coord} {prop_label}: 期待={expected} / D={actual}')
            except Exception as e:
                mismatches.append(f'D再読込エラー: {type(e).__name__}: {e}')
            finally:
                try:
                    if wb is not None:
                        wb.close()
                except Exception:
                    pass

        if mismatches:
            out[rel] = {
                'check_result': 'NG_EXCEL_PROPERTY_CONTENT',
                'actual_d_state': 'Excel属性反映不一致',
                'detail_note': ' / '.join(mismatches[:5]),
            }
        elif pending:
            out[rel] = {
                'check_result': 'CHECK_EXCEL_PENDING',
                'actual_d_state': 'Excel基本属性反映済み・未対応項目あり',
                'detail_note': 'Excel Phase 1対象外項目を含むため確認必要',
            }
        elif reviewed:
            out[rel] = {
                'check_result': 'CHECK_EXCEL_CONFLICT_APPLIED',
                'actual_d_state': 'Excel競合属性へBを一旦反映済み',
                'detail_note': 'Excel Phase 1仕様どおりDへBを一旦反映済み。競合内容を確認',
            }
        else:
            out[rel] = {
                'check_result': 'OK_EXCEL_PHASE1',
                'actual_d_state': 'Excel基本属性反映一致',
                'detail_note': 'Excel Phase 1仕様どおり、反映対象属性が生成Dに一致',
            }

    return out


def run_generated_d_rule_check(*, dir_a: Path, dir_b: Path, dir_c: Path, out_d: Path, report_dir: Path, active_rel_set: Optional[set[str]] = None) -> None:
    """
    生成Dが、merge_report / abc_state 分析に基づくルールどおりに作成されているかを検査する。

    出力:
      generated_d_rule_check.csv
      generated_d_rule_check_summary.csv
      generated_d_rule_check_summary.xlsx
    """
    analysis_csv = report_dir / 'expected_source_analysis_all_text.csv'
    merge_csv = report_dir / 'merge_report.csv'

    if not analysis_csv.exists():
        print(f'[RULE-CHECK-SKIP] expected_source_analysis_all_text.csv が無いため生成Dルールチェックをスキップ: {analysis_csv}')
        return

    try:
        import pandas as pd  # type: ignore
    except Exception as e:
        print(f'[RULE-CHECK-SKIP] pandas が利用できないため生成Dルールチェックをスキップ: {e}')
        return

    try:
        detail = pd.read_csv(analysis_csv, encoding='utf-8-sig')
    except Exception as e:
        print(f'[RULE-CHECK-ERROR] 分析CSVを読めません: {analysis_csv} err={e}')
        return

    if 'rel_path' not in detail.columns:
        print(f'[RULE-CHECK-ERROR] expected_source_analysis_all_text.csv に rel_path 列がありません: {analysis_csv}')
        return

    if 'action' not in detail.columns:
        detail['action'] = ''

    if (detail['action'].astype(str).str.strip() == '').all() and merge_csv.exists():
        try:
            m = pd.read_csv(merge_csv, encoding='utf-8-sig')
            if 'rel_path' in m.columns and 'action' in m.columns:
                m['rel_path_norm'] = m['rel_path'].astype(str).map(normalize_rel_path)
                detail['rel_path_norm'] = detail['rel_path'].astype(str).map(normalize_rel_path)
                detail = detail.merge(m[['rel_path_norm', 'action']], on='rel_path_norm', how='left', suffixes=('', '_merge'))
                detail['action'] = detail['action'].where(detail['action'].astype(str).str.strip() != '', detail['action_merge'])
                detail = detail.drop(columns=['rel_path_norm', 'action_merge'], errors='ignore')
        except Exception as e:
            print(f'[RULE-CHECK-WARN] merge_report.csv から action 補完できませんでした: {e}')

    # Excelはファイル全体ハッシュではなく、Phase 1 属性単位のD再読込結果を優先する。
    excel_phase1_validation = _validate_excel_phase1_d_from_report(report_dir)

    rows = []
    for _, r in detail.iterrows():
        rel = normalize_rel_path(str(r.get('rel_path', '')))
        if not rel:
            continue

        action = str(r.get('action', '') or '')
        abc_state = str(r.get('abc_state', '') or '')
        c_changed = str(r.get('c_changed', '') or '')
        expected_rule, expected_source = _v18_expected_rule_from_action(action)

        physical_a = str(r.get('physical_rel_A', '') or '') if 'physical_rel_A' in detail.columns else ''
        physical_b = str(r.get('physical_rel_B', '') or '') if 'physical_rel_B' in detail.columns else ''
        physical_c = str(r.get('physical_rel_C', '') or '') if 'physical_rel_C' in detail.columns else ''
        physical_d = str(r.get('physical_rel_generated_D', '') or '') if 'physical_rel_generated_D' in detail.columns else ''

        a_path = _v18_resolve_physical_path_for_rulecheck(dir_a, rel, physical_a)
        b_path = _v18_resolve_physical_path_for_rulecheck(dir_b, rel, physical_b)
        c_path = _v18_resolve_physical_path_for_rulecheck(dir_c, rel, physical_c)
        d_path = _v18_resolve_physical_path_for_rulecheck(out_d, rel, physical_d)

        a_exists = a_path.exists() and a_path.is_file()
        b_exists = b_path.exists() and b_path.is_file()
        c_exists = c_path.exists() and c_path.is_file()
        d_exists = d_path.exists() and d_path.is_file()

        actual_d_state = _v18_classify_actual_d_state(d_path=d_path, a_path=a_path, b_path=b_path, c_path=c_path)

        excel_phase1 = excel_phase1_validation.get(rel)
        if excel_phase1 is not None:
            expected_rule = 'Excel Phase 1: セル基本属性を仕様に基づきDへ反映'
            expected_source = 'EXCEL_PHASE1_PROPERTY_RESULT'
            actual_d_state = excel_phase1['actual_d_state']
            check_result = excel_phase1['check_result']
            detail_note = excel_phase1['detail_note']
        elif expected_source == 'C':
            if not d_exists:
                check_result = 'NG_MISSING'
                detail_note = 'Dに存在すべきだが存在しない'
            elif not c_exists:
                check_result = 'NG_EXPECTED_SOURCE_MISSING'
                detail_note = '比較元Cが存在しない'
            elif _v18_same_file_for_rulecheck(d_path, c_path):
                check_result = 'OK'
                detail_note = 'DはCと一致'
            else:
                check_result = 'NG_CONTENT'
                detail_note = 'DがCと一致しない'
        elif expected_source == 'B':
            if not d_exists:
                check_result = 'NG_MISSING'
                detail_note = 'Dに存在すべきだが存在しない'
            elif not b_exists:
                check_result = 'NG_EXPECTED_SOURCE_MISSING'
                detail_note = '比較元Bが存在しない'
            elif _v18_same_file_for_rulecheck(d_path, b_path):
                check_result = 'OK'
                detail_note = 'DはBと一致'
            else:
                check_result = 'NG_CONTENT'
                detail_note = 'DがBと一致しない'
        elif expected_source == 'NOT_EXISTS':
            if d_exists:
                check_result = 'NG_EXTRA'
                detail_note = 'Dに存在しないべきだが存在する'
            else:
                check_result = 'OK'
                detail_note = 'Dに存在しないためOK'
        elif expected_source == 'CHECK_CONFLICT':
            check_result = 'CHECK_CONFLICT'
            detail_note = 'conflict対象。conflict_merge_apply_report.csv等で確認'
        elif expected_source == 'SKIPPED':
            check_result = 'SKIPPED'
            detail_note = '処理対象外'
        else:
            check_result = 'CHECK_UNKNOWN'
            detail_note = '未定義actionのため確認対象'

        rows.append({
            'rel_path': rel,
            'abc_state': abc_state,
            'c_changed': c_changed,
            'action': action,
            'expected_rule': expected_rule,
            'expected_source': expected_source,
            'actual_d_state': actual_d_state,
            'check_result': check_result,
            'detail_note': detail_note,
            'A_exists': a_exists,
            'B_exists': b_exists,
            'C_exists': c_exists,
            'D_exists': d_exists,
            'physical_rel_A': physical_a,
            'physical_rel_B': physical_b,
            'physical_rel_C': physical_c,
            'physical_rel_D': physical_d,
            'A_path': str(a_path),
            'B_path': str(b_path),
            'C_path': str(c_path),
            'D_path': str(d_path),
        })


    # V19: 生成Dフォルダ全体を走査し、分析CSV/merge_reportに存在しない未知ファイルを検出する。
    # ここでは Step1(text-only) に合わせ、テキスト対象のみを確認する。
    # Excel/バイナリ対応時は、この判定を content_scope に応じて拡張する。
    known_rel_set = set()
    allowed_rel_set = set()
    for row in rows:
        krel = normalize_rel_path(str(row.get('rel_path', '')))
        if not krel:
            continue
        known_rel_set.add(krel)
        if str(row.get('expected_source', '')) not in {'NOT_EXISTS'}:
            allowed_rel_set.add(krel)

    if out_d.exists():
        for actual_path in out_d.rglob('*'):
            if not actual_path.is_file():
                continue
            actual_physical_rel = normalize_rel_path(str(actual_path.relative_to(out_d)))
            if not is_text_rel(actual_physical_rel):
                continue
            actual_logical_rel = to_logical_rel_path(actual_physical_rel)
            # 単一ファイル／指定フォルダ限定デバッグでは、DはC全体コピーを含む。
            # 今回の評価対象外ファイルを NG_UNEXPECTED_FILE として数えない。
            if active_rel_set is not None and normalize_rel_path(actual_logical_rel) not in active_rel_set:
                continue
            if actual_logical_rel in known_rel_set:
                # 既知ファイルは通常の行ごとのチェックで NG_EXTRA / OK 等を判定済み
                continue
            rows.append({
                'rel_path': actual_logical_rel,
                'abc_state': 'unexpected_in_generated_D',
                'c_changed': '',
                'action': 'unexpected_file',
                'expected_rule': '生成Dに存在するが、merge_report/分析CSVに存在しない未知ファイル',
                'expected_source': 'UNEXPECTED_FILE',
                'actual_d_state': 'Dあり_未知ファイル',
                'check_result': 'NG_UNEXPECTED_FILE',
                'detail_note': '生成D内に、マージ判定対象外の未知ファイルが存在します',
                'A_exists': False,
                'B_exists': False,
                'C_exists': False,
                'D_exists': True,
                'physical_rel_A': '',
                'physical_rel_B': '',
                'physical_rel_C': '',
                'physical_rel_D': actual_physical_rel,
                'A_path': '',
                'B_path': '',
                'C_path': '',
                'D_path': str(actual_path),
            })

    out_detail = report_dir / 'generated_d_rule_check.csv'
    out_summary_csv = report_dir / 'generated_d_rule_check_summary.csv'
    out_summary_xlsx = report_dir / 'generated_d_rule_check_summary.xlsx'

    check_df = pd.DataFrame(rows)
    check_df = _fix8b_normalize_generated_d_rule_check_df(check_df, report_dir)
    check_df.to_csv(out_detail, index=False, encoding='utf-8-sig')

    if check_df.empty:
        summary = pd.DataFrame(columns=['check_result', 'count'])
        summary_action = pd.DataFrame(columns=['action', 'check_result', 'count'])
        summary_abc = pd.DataFrame(columns=['abc_state', 'check_result', 'count'])
    else:
        summary = check_df.groupby('check_result', dropna=False).size().reset_index(name='count').sort_values('count', ascending=False)
        summary_action = check_df.groupby(['action', 'check_result'], dropna=False).size().reset_index(name='count').sort_values(['action', 'check_result'])
        summary_abc = check_df.groupby(['abc_state', 'check_result'], dropna=False).size().reset_index(name='count').sort_values(['abc_state', 'check_result'])

    summary.to_csv(out_summary_csv, index=False, encoding='utf-8-sig')

    try:
        with pd.ExcelWriter(out_summary_xlsx, engine='openpyxl') as writer:
            summary.to_excel(writer, sheet_name='summary', index=False)
            summary_action.to_excel(writer, sheet_name='by_action', index=False)
            summary_abc.to_excel(writer, sheet_name='by_abc_state', index=False)
            if not check_df.empty:
                check_df[check_df['check_result'].astype(str).str.startswith(('NG', 'CHECK'))].to_excel(writer, sheet_name='NG_CHECK_detail', index=False)
                if len(check_df) <= 5000:
                    check_df.to_excel(writer, sheet_name='detail_all', index=False)
            wb = writer.book
            for ws in wb.worksheets:
                ws.freeze_panes = 'A2'
                for col in ws.columns:
                    col_letter = col[0].column_letter
                    max_len = 0
                    for cell in col[:200]:
                        value = '' if cell.value is None else str(cell.value)
                        max_len = max(max_len, min(len(value), 70))
                    ws.column_dimensions[col_letter].width = max(10, min(max_len + 2, 70))
    except Exception as e:
        print(f'[RULE-CHECK-WARN] Excel summary 作成に失敗しました。CSVは出力済みです: {e}')

    counts = {str(r['check_result']): int(r['count']) for _, r in summary.iterrows()} if not summary.empty else {}
    ng_count = sum(v for k, v in counts.items() if k.startswith('NG'))
    check_count = sum(v for k, v in counts.items() if k.startswith('CHECK'))

    print()
    print('=== generated D rule check ===')
    for k in sorted(counts.keys()):
        print(f'{k}: {counts[k]}')
    print(f'[RULE-CHECK] detail : {out_detail}')
    print(f'[RULE-CHECK] summary: {out_summary_xlsx}')

    if ng_count == 0:
        if check_count == 0:
            print('[RESULT] generated_D rule check: OK')
        else:
            print(f'[RESULT] generated_D rule check: OK_WITH_CHECK_ITEMS check={check_count}')
    else:
        print(f'[RESULT] generated_D rule check: NG ng={ng_count} check={check_count}')

    # 生成Dの最終整理:
    # Cをcopytreeした影響で残った空フォルダを、最後に削除する。
    # ファイルは削除せず、空フォルダのみ下位から削除する。
    try:
        remove_empty_dirs_under(out_d, label="generated_D")
    except Exception as e:
        print(f"[EMPTY-DIR-WARN] cleanup skipped due to error: {type(e).__name__}: {e}")


if __name__ == '__main__':
    raise SystemExit(main())
