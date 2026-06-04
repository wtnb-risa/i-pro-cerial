# ===========================================
# coding: utf-8
# ファイル名：copy_excel.py
# 概要:
#   コピー元Excel(テーブル)から値を読み取り、出力Excelへ追記する。
#   ※ Trackingserial_1 は「ヘッダーとして不要」＝該当列は転記しない。
# ===========================================

import os
import sys
from typing import List, Any, Optional, Tuple, Set

from openpyxl import load_workbook, Workbook
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.utils.cell import range_boundaries

# ==========================================================
# 定数宣言：固定設定（必要に応じて変更してください）
# ==========================================================

SOURCE_DIR = r"C:\Users\7075688\Box\7075688\test\①i-PRO_GSOL向け出荷シリアル"
DEFAULT_OUTDIR = r"C:\Users\7075688\Box\7075688\test\ipro"

SOURCE_FILENAME = "i-PRO_GSOL向け出荷シリアル_20260410.xlsx"
OUTPUT_FILENAME = "i-pro出荷シリアル.xlsx"

SOURCE_SHEET_NAME = "Trackingserial"
DEST_SHEET_NAME = "Sheet1"

# --- 「テーブルとして読む」前提の設定 ---
# テーブル名が Trackingserial_1 の場合はそのテーブルを優先して読みます。
PREFERRED_SOURCE_TABLE_NAME = "Trackingserial_1"

# ヘッダーとして不要（転記しない）列名
EXCLUDE_HEADERS: Set[str] = {"Trackingserial_1"}


def eprint(*args, **kwargs):
    print(*args, file=sys.stderr, **kwargs)


# ==========================================================
# 空判定（None / 空文字だけでなく空白も空扱い）
# ==========================================================
def is_empty(v: Any) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


# ==========================================================
# シート内で値が入っている最終行を探す（フォールバック用）
# ==========================================================
def find_last_data_row(ws: Worksheet) -> int:
    """
    下から上へ走査して、値がある最終行を返す
    ※ テーブルが無い場合のフォールバックでのみ使用
    """
    # max_row は「スタイルだけ」でも伸びる可能性があるため、実データを見て決定する
    for r in range(ws.max_row, 0, -1):
        # read_only でも ws[r] は取れますが遅くなりがち。最小限で使う
        row = ws[r]
        for cell in row:
            if not is_empty(cell.value):
                return r
    return 0


# ==========================================================
# テーブルを取得（優先名 > 最初のテーブル）
# ==========================================================
def pick_source_table(ws: Worksheet, preferred_name: Optional[str]) -> Optional[Tuple[str, Any]]:
    """
    ws.tables から Table を選ぶ。
    戻り値: (table_name, table_object) or None
    """
    if not hasattr(ws, "tables") or not ws.tables:
        return None

    # ws.tables は dict-like (TableList) で name->Table
    if preferred_name and preferred_name in ws.tables:
        return preferred_name, ws.tables[preferred_name]

    # 優先名が無い/見つからない場合は最初のテーブル
    for name in ws.tables:
        return name, ws.tables[name]

    return None


# ==========================================================
# テーブル範囲からデータを読む（ヘッダー除外 + 特定列除外）
# ==========================================================
def read_values_from_table(ws: Worksheet, table_obj: Any) -> List[List[Any]]:
    """
    Excelテーブルを Table.ref の範囲で読み出す。
    - headerRowCount 分だけ先頭行をスキップ
    - totalsRowCount があれば末尾行を除外
    - EXCLUDE_HEADERS に一致する列名は除外（転記しない）
    """
    if not getattr(table_obj, "ref", None):
        return []

    min_col, min_row, max_col, max_row = range_boundaries(table_obj.ref)

    header_rows = int(getattr(table_obj, "headerRowCount", 1) or 1)
    totals_rows = int(getattr(table_obj, "totalsRowCount", 0) or 0)

    header_row_index = min_row  # 通常テーブルのヘッダーは ref の先頭行
    data_start_row = min_row + header_rows
    data_end_row = max_row - totals_rows

    if data_end_row < data_start_row:
        return []

    # ヘッダー行を読んで、除外する列を決める
    header_values = list(
        next(
            ws.iter_rows(
                min_row=header_row_index,
                max_row=header_row_index,
                min_col=min_col,
                max_col=max_col,
                values_only=True,
            )
        )
    )

    # keep_indices: テーブル範囲内(0-based)で保持する列 index
    keep_indices: List[int] = []
    for i, h in enumerate(header_values):
        h_str = "" if h is None else str(h).strip()
        if h_str == "":
            # 空ヘッダー列は基本的に不要（必要ならここを変える）
            continue
        if h_str in EXCLUDE_HEADERS:
            continue
        keep_indices.append(i)

    if not keep_indices:
        return []

    rows: List[List[Any]] = []
    for row in ws.iter_rows(
        min_row=data_start_row,
        max_row=data_end_row,
        min_col=min_col,
        max_col=max_col,
        values_only=True,
    ):
        picked = [row[i] for i in keep_indices]
        # 行が全部空ならスキップ
        if all(is_empty(v) for v in picked):
            continue
        rows.append(picked)

    return rows


# ==========================================================
# フォールバック：テーブルが無い場合の読み込み（従来方式の改良版）
# ==========================================================
def read_source_values_fallback(ws: Worksheet) -> List[List[Any]]:
    """
    テーブルが無い場合の読み込み。
    1行目をヘッダーとみなし、EXCLUDE_HEADERS の列を除外して読み込む。
    """
    last_row = find_last_data_row(ws)
    if last_row < 2:
        return []

    # 1行目のヘッダーから列数を決める（右端の空白を無視）
    header = list(
        next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    )
    last_col = 0
    for i, v in enumerate(header, start=1):
        if not is_empty(v):
            last_col = i
    if last_col == 0:
        last_col = ws.max_column

    # 除外列 index を決定（0-based）
    keep_indices: List[int] = []
    header_trimmed = header[:last_col]
    for i, h in enumerate(header_trimmed):
        h_str = "" if h is None else str(h).strip()
        if h_str == "":
            continue
        if h_str in EXCLUDE_HEADERS:
            continue
        keep_indices.append(i)

    if not keep_indices:
        return []

    rows: List[List[Any]] = []
    for row in ws.iter_rows(min_row=2, max_row=last_row, min_col=1, max_col=last_col, values_only=True):
        picked = [row[i] for i in keep_indices]
        if all(is_empty(v) for v in picked):
            continue
        rows.append(picked)

    return rows


# ==========================================================
# コピー元Excelからデータを読み込む（テーブル優先）
# ==========================================================
def read_source_values(src_path: str, sheet_name: str) -> List[List[Any]]:
    """
    コピー元ファイルを読み、ヘッダー行を除いた値を返す。
    - シートにテーブルがあればテーブルから読む（推奨）
    - テーブルが無ければフォールバックで読む
    """
    wb = load_workbook(src_path, data_only=True, read_only=True)

    try:
        if sheet_name not in wb.sheetnames:
            raise KeyError(f"コピー元シートが見つかりません: {sheet_name}")
        ws = wb[sheet_name]

        picked = pick_source_table(ws, PREFERRED_SOURCE_TABLE_NAME)
        if picked:
            _, table_obj = picked
            data = read_values_from_table(ws, table_obj)
            if data:
                return data

        # テーブルが無い or テーブル読取りでデータが取れなかった場合
        return read_source_values_fallback(ws)

    finally:
        # read_only=True の場合は明示 close 推奨
        wb.close()


# ==========================================================
# コピー先シートを取得（無ければ作成する）
# ==========================================================
def get_dest_worksheet(wb: Workbook, sheet_name: str, create_if_missing: bool) -> Worksheet:
    if sheet_name in wb.sheetnames:
        return wb[sheet_name]
    if not create_if_missing:
        raise KeyError(f"コピー先シートが見つかりません: {sheet_name}")
    return wb.create_sheet(title=sheet_name)


def ensure_single_sheet(wb: Workbook, keep_sheet: str):
    for name in list(wb.sheetnames):
        if name != keep_sheet:
            wb.remove(wb[name])


def find_last_data_row_in_dest(ws: Worksheet) -> int:
    # ws.max_row は空でも 1 になりがちなので、実データで判定
    last = 0
    for r in range(ws.max_row, 0, -1):
        for v in ws.iter_rows(min_row=r, max_row=r, values_only=True):
            if any(not is_empty(x) for x in v):
                return r
    return last


# ==========================================================
# コピー先Excelへ追記（既存のみ／新規作成どちらも可能）
# ==========================================================
def append_values_to_dest(dest_path: str, sheet_name: str, rows: List[List[Any]]) -> None:
    if not rows:
        print("コピー元データが0件のため、処理を終了します")
        return

    if os.path.exists(dest_path):
        wb = load_workbook(dest_path)
        ws = get_dest_worksheet(wb, sheet_name, False)
        start_row = find_last_data_row_in_dest(ws) + 1
    else:
        wb = Workbook()
        ws = get_dest_worksheet(wb, sheet_name, True)
        ensure_single_sheet(wb, sheet_name)
        start_row = 1

    # 速度と可読性のため append を使用（列数は rows 側で揃える）
    # start_row が 1 以外の場合は append だと末尾になるので、行番号指定で書く
    r = start_row
    for row_vals in rows:
        for c, v in enumerate(row_vals, start=1):
            ws.cell(row=r, column=c).value = v
        r += 1

    wb.save(dest_path)
    wb.close()
    print(f"出力完了: {dest_path}")


# ==========================================================
# メイン処理
# ==========================================================
def main() -> int:
    source_path = os.path.join(SOURCE_DIR, SOURCE_FILENAME)
    print(source_path)

    if not os.path.isfile(source_path):
        eprint(f"コピー元ファイルが存在しません: {source_path}")
        return 1

    dest_path = os.path.join(DEFAULT_OUTDIR, OUTPUT_FILENAME)

    # ★現行仕様：転記先は「既存ファイルのみ」ならここで止める
    # 新規作成も許容するなら、このチェックは削除してください（レビューにコメントあり）
    if not os.path.isfile(dest_path):
        eprint(f"転記先ファイルが存在しないため処理を終了します: {dest_path}")
        return 2

    rows = read_source_values(source_path, SOURCE_SHEET_NAME)
    append_values_to_dest(dest_path, DEST_SHEET_NAME, rows)

    print("正常に終了しました")
    return 0


if __name__ == "__main__":
    sys.exit(main())