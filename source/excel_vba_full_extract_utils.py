# -*- coding: utf-8 -*-
"""
excel_vba_full_extract_utils.py

Excel差分対応版用:
  Excelブック内のVBAモジュール全文を抽出して保存するユーティリティ。

方針:
  - VBA差分はHTML復元ではなく、全文抽出ファイルをWinMergeで比較する
  - 抽出先:
      report_dir/
        excel_vba_extract/
          a/<rel_path_without_ext>/Module1.bas
          b/<rel_path_without_ext>/Module1.bas
          c/<rel_path_without_ext>/Module1.bas
          d/<rel_path_without_ext>/Module1.bas

注意:
  - Windows + Excel + pywin32 が必要
  - Excelの設定で
      「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」
    がOFFの場合、VBAProjectにアクセスできず抽出できません。
  - .xlsx のようにVBAが無いファイルは、ログのみ出してスキップします。
"""

from __future__ import annotations

import argparse
import csv
import os
import re
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable


EXCEL_EXTS = {".xls", ".xlsx", ".xlsm", ".xlsb", ".xltm", ".xlam"}

# VBIDE component type values
VBEXT_CT_STD_MODULE = 1
VBEXT_CT_CLASS_MODULE = 2
VBEXT_CT_MS_FORM = 3
VBEXT_CT_DOCUMENT = 100


@dataclass
class VbaExtractResult:
    side: str
    workbook: str
    out_dir: str
    status: str
    module_count: int
    message: str = ""


def _safe_name(name: str, max_len: int = 120) -> str:
    """
    Windowsファイル名として扱いやすい名前にする。
    rel_pathのフォルダ区切りは __ に変換する。
    """
    s = str(name).replace("\\", "__").replace("/", "__")
    s = re.sub(r'[<>:"|?*\x00-\x1f]', "_", s)
    s = s.strip(" .")
    if not s:
        s = "_"
    return s[:max_len]


def _workbook_key(excel_path: Path, root: Path | None = None) -> str:
    """
    同名モジュール衝突を避けるため、ブックごとのサブフォルダ名を作る。
    rootが指定されていればrootからの相対パスを優先。
    """
    excel_path = Path(excel_path)
    if root:
        try:
            rel = excel_path.resolve().relative_to(Path(root).resolve())
            base = str(rel.with_suffix(""))
        except Exception:
            base = excel_path.stem
    else:
        base = excel_path.stem
    return _safe_name(base)


def _component_extension(component_type: int) -> str:
    if component_type == VBEXT_CT_STD_MODULE:
        return ".bas"
    if component_type == VBEXT_CT_CLASS_MODULE:
        return ".cls"
    if component_type == VBEXT_CT_MS_FORM:
        return ".frm"
    if component_type == VBEXT_CT_DOCUMENT:
        return ".cls"
    return ".txt"


def _write_text_fallback(component, dst: Path) -> bool:
    """
    VBComponent.Exportが使えない場合のフォールバック。
    CodeModuleから全文を読み出して保存する。
    """
    try:
        code_module = component.CodeModule
        count = int(code_module.CountOfLines)
        if count <= 0:
            text = ""
        else:
            text = code_module.Lines(1, count)
        dst.write_text(text, encoding="utf-8", errors="replace")
        return True
    except Exception:
        return False


def extract_vba_modules_from_workbook(
    excel_path: str | Path,
    out_dir: str | Path,
    *,
    side: str = "",
    excel_visible: bool = False,
    keep_empty: bool = True,
) -> VbaExtractResult:
    """
    1つのExcelブックからVBAモジュール全文を抽出する。

    Parameters
    ----------
    excel_path:
        対象Excelファイル
    out_dir:
        モジュール保存先フォルダ
    side:
        a/b/c/d等。ログ用
    excel_visible:
        Excelを表示するか。通常False
    keep_empty:
        空のモジュールも保存するか

    Returns
    -------
    VbaExtractResult
    """
    excel_path = Path(excel_path)
    out_dir = Path(out_dir)

    if not excel_path.exists():
        return VbaExtractResult(side, str(excel_path), str(out_dir), "missing", 0, "Excelファイルが存在しません")

    if excel_path.suffix.lower() not in EXCEL_EXTS:
        return VbaExtractResult(side, str(excel_path), str(out_dir), "skip", 0, "Excel拡張子ではありません")

    out_dir.mkdir(parents=True, exist_ok=True)

    try:
        import pythoncom
        import win32com.client
    except Exception as e:
        return VbaExtractResult(
            side,
            str(excel_path),
            str(out_dir),
            "error",
            0,
            f"pywin32を読み込めません: {type(e).__name__}: {e}",
        )

    pythoncom.CoInitialize()
    excel = None
    wb = None

    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = bool(excel_visible)
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        # マクロ自動実行をできるだけ抑制
        try:
            # msoAutomationSecurityForceDisable = 3
            excel.AutomationSecurity = 3
        except Exception:
            pass

        wb = excel.Workbooks.Open(
            str(excel_path),
            ReadOnly=True,
            UpdateLinks=0,
            AddToMru=False,
        )

        try:
            vb_project = wb.VBProject
        except Exception as e:
            return VbaExtractResult(
                side,
                str(excel_path),
                str(out_dir),
                "no_access",
                0,
                "VBAProjectにアクセスできません。Excelの「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を確認してください。"
                f" 詳細: {type(e).__name__}: {e}",
            )

        module_count = 0

        for component in vb_project.VBComponents:
            name = str(component.Name)
            ctype = int(component.Type)
            ext = _component_extension(ctype)
            filename = _safe_name(name) + ext
            dst = out_dir / filename

            exported = False
            tmp_export = out_dir / ("__tmp_export__" + ext)

            try:
                if tmp_export.exists():
                    tmp_export.unlink()
                component.Export(str(tmp_export))
                if tmp_export.exists():
                    # ExportはExcel/VBE由来の文字コードになりやすい。
                    # まずバイナリとしてコピーして、WinMergeが読めるようにそのまま保持する。
                    shutil.move(str(tmp_export), str(dst))
                    exported = True
            except Exception:
                exported = False
            finally:
                try:
                    if tmp_export.exists():
                        tmp_export.unlink()
                except Exception:
                    pass

            if not exported:
                # Export不可の環境・コンポーネントではCodeModuleからUTF-8保存
                ok = _write_text_fallback(component, dst)
                if not ok:
                    continue

            if dst.exists() and (keep_empty or dst.stat().st_size > 0):
                module_count += 1

        status = "ok" if module_count > 0 else "no_vba"
        msg = "" if module_count > 0 else "VBAモジュールが見つかりません"
        return VbaExtractResult(side, str(excel_path), str(out_dir), status, module_count, msg)

    except Exception as e:
        return VbaExtractResult(
            side,
            str(excel_path),
            str(out_dir),
            "error",
            0,
            f"{type(e).__name__}: {e}",
        )
    finally:
        try:
            if wb is not None:
                wb.Close(False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def extract_vba_for_side(
    *,
    side: str,
    excel_path: str | Path,
    report_dir: str | Path,
    root_dir: str | Path | None = None,
    rel_path: str | None = None,
    excel_visible: bool = False,
) -> VbaExtractResult:
    """
    report_dir/excel_vba_extract/<side>/<workbook_key>/ にVBA全文を保存する。
    """
    report_dir = Path(report_dir)
    excel_path = Path(excel_path)

    if rel_path:
        key = _safe_name(str(Path(rel_path).with_suffix("")))
    else:
        key = _workbook_key(excel_path, Path(root_dir) if root_dir else None)

    out_dir = report_dir / "excel_vba_extract" / side.lower() / key
    return extract_vba_modules_from_workbook(
        excel_path,
        out_dir,
        side=side.lower(),
        excel_visible=excel_visible,
    )


def extract_vba_for_abcd(
    *,
    report_dir: str | Path,
    a_path: str | Path | None = None,
    b_path: str | Path | None = None,
    c_path: str | Path | None = None,
    d_path: str | Path | None = None,
    a_root: str | Path | None = None,
    b_root: str | Path | None = None,
    c_root: str | Path | None = None,
    d_root: str | Path | None = None,
    rel_path: str | None = None,
    excel_visible: bool = False,
) -> list[VbaExtractResult]:
    """
    A/B/C/DのExcelファイルからVBA全文を抽出する。

    merge_main_excel_release.py 側では、Excel対象ファイルを処理するタイミングで
    この関数を呼ぶ想定。

    Example
    -------
    extract_vba_for_abcd(
        report_dir=args.report_dir,
        a_path=pa,
        b_path=pb,
        c_path=pc,
        d_path=pd,
        rel_path=rel,
    )
    """
    items = [
        ("a", a_path, a_root),
        ("b", b_path, b_root),
        ("c", c_path, c_root),
        ("d", d_path, d_root),
    ]

    results: list[VbaExtractResult] = []
    for side, path, root in items:
        if not path:
            continue
        p = Path(path)
        if not p.exists() or p.suffix.lower() not in EXCEL_EXTS:
            continue
        results.append(
            extract_vba_for_side(
                side=side,
                excel_path=p,
                report_dir=report_dir,
                root_dir=root,
                rel_path=rel_path,
                excel_visible=excel_visible,
            )
        )

    return results


def write_vba_extract_log(report_dir: str | Path, results: Iterable[VbaExtractResult]) -> Path:
    """
    抽出結果ログCSVを保存する。
    """
    report_dir = Path(report_dir)
    report_dir.mkdir(parents=True, exist_ok=True)
    out = report_dir / "excel_vba_extract_log.csv"

    rows = list(results)
    with out.open("a", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        if f.tell() == 0:
            w.writerow(["side", "workbook", "out_dir", "status", "module_count", "message"])
        for r in rows:
            w.writerow([r.side, r.workbook, r.out_dir, r.status, r.module_count, r.message])

    return out


def main() -> int:
    parser = argparse.ArgumentParser(description="Excel VBA全文抽出")
    parser.add_argument("--excel", required=True, help="対象Excelファイル")
    parser.add_argument("--report-dir", required=True, help="report_dir")
    parser.add_argument("--side", default="a", choices=["a", "b", "c", "d"], help="a/b/c/d")
    parser.add_argument("--root-dir", default="", help="相対パス算出用ルート")
    parser.add_argument("--rel-path", default="", help="保存キー用rel_path")
    parser.add_argument("--visible", action="store_true", help="Excelを表示する")
    args = parser.parse_args()

    result = extract_vba_for_side(
        side=args.side,
        excel_path=args.excel,
        report_dir=args.report_dir,
        root_dir=args.root_dir or None,
        rel_path=args.rel_path or None,
        excel_visible=args.visible,
    )
    write_vba_extract_log(args.report_dir, [result])

    print(result)
    return 0 if result.status in {"ok", "no_vba", "skip"} else 1


if __name__ == "__main__":
    raise SystemExit(main())
