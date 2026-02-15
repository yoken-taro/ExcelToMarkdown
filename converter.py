"""Excel → Markdown 変換ロジック"""

import re
from datetime import datetime, date, time
from typing import Callable, Optional

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.worksheet.worksheet import Worksheet


def convert_excel_to_md(input_path: str, callback: Callable[[str], None]) -> str:
    """メイン変換関数。全シートを処理してMD文字列を返す。"""
    import os

    filename = os.path.basename(input_path)
    md_lines = [f"# {filename}", ""]

    wb = load_workbook(input_path, data_only=True)

    for sheet_name in wb.sheetnames:
        callback(f"シート処理開始: {sheet_name}")
        try:
            ws = wb[sheet_name]
            merged_ranges = _expand_merged_cells(ws)
            rows = _read_sheet_data(ws)

            # トリミング前にオフセットを計算
            top_offset = 0
            while top_offset < len(rows) and all(cell == "" for cell in rows[top_offset]):
                top_offset += 1
            left_offset = 0
            if rows:
                col_count = len(rows[0])
                while left_offset < col_count and all(row[left_offset] == "" for row in rows):
                    left_offset += 1

            rows = _trim_outer(rows)

            if not rows:
                callback(f"スキップ（空シート）: {sheet_name}")
                continue

            tables_with_ranges = _split_tables_tracked(rows, top_offset)

            md_lines.append(f"## {sheet_name}")
            md_lines.append("")

            table_count = 0

            # 各フラグメントのセパレータ位置を計算
            fragment_data = []
            for table, orig_min_row, orig_max_row in tables_with_ranges:
                relevant_merges = [
                    mr for mr in merged_ranges
                    if mr.min_row <= orig_max_row and mr.max_row >= orig_min_row
                ]
                seps = _find_column_separators(table, relevant_merges, left_offset)
                fragment_data.append((table, relevant_merges, seps))

            # 同じセパレータパターンの連続フラグメントをグループ化
            consecutive_groups = []
            if fragment_data:
                current_group = [fragment_data[0]]
                for i in range(1, len(fragment_data)):
                    if fragment_data[i][2] == current_group[0][2]:
                        current_group.append(fragment_data[i])
                    else:
                        consecutive_groups.append(current_group)
                        current_group = [fragment_data[i]]
                consecutive_groups.append(current_group)

            for frag_group in consecutive_groups:
                shared_seps = frag_group[0][2]
                if not shared_seps:
                    # セパレータなし: 各フラグメントをそのまま出力
                    for table, merges, seps in frag_group:
                        group = _remove_empty_columns(table)
                        if not group:
                            continue
                        normalized = [[_normalize_cell(cell) for cell in row] for row in group]
                        md_lines.append(_rows_to_gfm_table(normalized))
                        md_lines.append("")
                        table_count += 1
                else:
                    # セパレータあり: 列グループ単位で出力（インターリーブ防止）
                    all_col_groups = []
                    for table, merges, seps in frag_group:
                        col_groups = _split_by_separators(table, shared_seps)
                        all_col_groups.append(col_groups)

                    max_num_groups = max(len(cg) for cg in all_col_groups)
                    for col_idx in range(max_num_groups):
                        for frag_col_groups in all_col_groups:
                            if col_idx < len(frag_col_groups):
                                group = _remove_empty_columns(frag_col_groups[col_idx])
                                if not group:
                                    continue
                                normalized = [[_normalize_cell(cell) for cell in row] for row in group]
                                md_lines.append(_rows_to_gfm_table(normalized))
                                md_lines.append("")
                                table_count += 1

            callback(f"シート処理完了: {sheet_name}（テーブル{table_count}個）")

        except Exception as e:
            callback(f"エラー: {sheet_name} - {e}")

    wb.close()
    return "\n".join(md_lines)


def _expand_merged_cells(ws: Worksheet) -> list:
    """結合セルを展開する。展開前の結合セル範囲リストを返す。"""
    merged_ranges = list(ws.merged_cells.ranges)
    for merged_range in merged_ranges:
        min_row = merged_range.min_row
        min_col = merged_range.min_col
        top_left_value = ws.cell(row=min_row, column=min_col).value
        ws.unmerge_cells(str(merged_range))
        for row in range(merged_range.min_row, merged_range.max_row + 1):
            for col in range(merged_range.min_col, merged_range.max_col + 1):
                if row == min_row and col == min_col:
                    ws.cell(row=row, column=col).value = top_left_value
                else:
                    ws.cell(row=row, column=col).value = None
    return merged_ranges


def _read_sheet_data(ws: Worksheet) -> list:
    """シートの全セルを文字列の2次元リストとして読み取る。"""
    rows = []
    for row in ws.iter_rows():
        rows.append([_format_cell_value(cell) for cell in row])
    return rows


# Excelの組み込み日付書式（ロケール依存）→ 日本語ロケール置換マッピング
_LOCALE_DATE_FORMATS = {
    "mm-dd-yy": "yyyy/m/d",
    "d-mmm-yy": "yyyy/m/d",
    "d-mmm": "m/d",
    "mmm-yy": "yyyy/m",
    "m/d/yy h:mm": "yyyy/m/d h:mm",
    '[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy': "yyyy/m/d",
}


def _locale_date_format(fmt: str) -> str:
    """ロケール依存の組み込み日付書式を日本語ロケール用に置換する。"""
    return _LOCALE_DATE_FORMATS.get(fmt, fmt)


def _format_datetime(dt, excel_fmt: str) -> str:
    """Excelの日付書式に従ってdatetimeを文字列化する（OS非依存、strftime不使用）。"""
    result = excel_fmt

    # AM/PM の置換（先に処理）
    if hasattr(dt, 'hour'):
        ampm = "AM" if dt.hour < 12 else "PM"
        result = result.replace("AM/PM", ampm)
        result = result.replace("am/pm", ampm.lower())

    # mm/m は文脈で月か分か判断が必要
    # hh/h の後の mm は分、それ以外は月
    if hasattr(dt, 'minute'):
        result = re.sub(
            r'(h[h]?)([:.])(mm)',
            lambda m: m.group(1) + m.group(2) + f'{dt.minute:02d}',
            result, flags=re.IGNORECASE,
        )
        result = re.sub(
            r'(h[h]?)([:.])(m)(?!m)',
            lambda m: m.group(1) + m.group(2) + str(dt.minute),
            result, flags=re.IGNORECASE,
        )

    # 長いパターンから順に置換（短いパターンとの誤マッチを防ぐ）
    if hasattr(dt, 'year'):
        result = result.replace("yyyy", str(dt.year))
        result = result.replace("yy", f"{dt.year % 100:02d}")
    if hasattr(dt, 'day'):
        result = result.replace("dd", f"{dt.day:02d}")
        result = result.replace("d", str(dt.day))
    if hasattr(dt, 'hour'):
        result = result.replace("hh", f"{dt.hour:02d}")
        result = result.replace("h", str(dt.hour))
    if hasattr(dt, 'second'):
        result = result.replace("ss", f"{dt.second:02d}")
        result = result.replace("s", str(dt.second))

    # 残った mm/m は月として変換
    if hasattr(dt, 'month'):
        result = result.replace("mm", f"{dt.month:02d}")
        result = result.replace("m", str(dt.month))

    return result


def _format_cell_value(cell: Cell) -> str:
    """セル値を表示形式に従って文字列化する。"""
    if cell.value is None:
        return ""

    # 日付型の処理
    if isinstance(cell.value, (datetime, date, time)):
        fmt = cell.number_format
        if fmt and fmt != "General":
            fmt = _locale_date_format(fmt)
            try:
                return _format_datetime(cell.value, fmt)
            except (ValueError, AttributeError):
                pass
        return str(cell.value)

    # 数値型の表示形式処理
    if isinstance(cell.value, (int, float)):
        fmt = cell.number_format
        if fmt and fmt != "General":
            return _format_number(cell.value, fmt)
        # General: 小数点以下が0のfloatは整数として表示
        if isinstance(cell.value, float) and cell.value == int(cell.value):
            return str(int(cell.value))

    return str(cell.value)


def _format_number(value, fmt: str) -> str:
    """Excelの数値表示形式に従って数値を文字列化する。"""
    # パーセント書式
    if "%" in fmt:
        pct_value = value * 100
        # 小数桁数を判定（"0.00%" → 2桁）
        match = re.search(r"\.([0#]+)%", fmt)
        decimals = len(match.group(1)) if match else 0
        return f"{pct_value:.{decimals}f}%"

    # 書式からリテラル部分（"¥", "$" 等）と数値パターンを分離
    # Excelの書式例: ¥#,##0 / #,##0.00 / "$"#,##0
    prefix = ""
    suffix = ""
    num_part = fmt

    # 先頭のリテラル（引用符付き or 通貨記号）を抽出
    m = re.match(r'^("([^"]*)"|([$¥€£]))(.*)', num_part)
    if m:
        prefix = m.group(2) if m.group(2) is not None else m.group(3)
        num_part = m.group(4)

    # 末尾のリテラル
    m = re.search(r'(.*?)("([^"]*)"|([$¥€£]))$', num_part)
    if m:
        num_part = m.group(1)
        suffix = m.group(3) if m.group(3) is not None else m.group(4)

    # 桁区切りの有無
    use_comma = "," in num_part

    # 小数桁数
    decimal_match = re.search(r"\.([0#]+)", num_part)
    decimals = len(decimal_match.group(1)) if decimal_match else 0

    # 数値をフォーマット
    if use_comma:
        formatted = f"{value:,.{decimals}f}"
    else:
        formatted = f"{value:.{decimals}f}"

    return f"{prefix}{formatted}{suffix}"


def _remove_empty_columns(rows: list) -> list:
    """テーブル内の全行が空の列を除去する。"""
    if not rows:
        return []

    col_count = max(len(row) for row in rows)
    # 各行を最大列数に揃える
    padded = [row + [""] * (col_count - len(row)) for row in rows]

    # 全行が空でない列のインデックスを収集
    keep = [c for c in range(col_count)
            if not all(padded[r][c] == "" for r in range(len(padded)))]

    if not keep:
        return []

    return [[padded[r][c] for c in keep] for r in range(len(padded))]


def _trim_outer(rows: list) -> list:
    """外周の空行・空列を除去する。"""
    if not rows:
        return []

    # 空行を上下から除去
    while rows and all(cell == "" for cell in rows[0]):
        rows.pop(0)
    while rows and all(cell == "" for cell in rows[-1]):
        rows.pop()

    if not rows:
        return []

    # 空列を左右から除去
    col_count = len(rows[0])

    # 左から空列を探す
    left = 0
    while left < col_count and all(row[left] == "" for row in rows):
        left += 1

    # 右から空列を探す
    right = col_count - 1
    while right >= left and all(row[right] == "" for row in rows):
        right -= 1

    if left > right:
        return []

    return [row[left:right + 1] for row in rows]


def _split_tables_tracked(rows: list, top_offset: int) -> list:
    """2行以上連続する空行で複数テーブルに分割する。各テーブルの元シート行範囲も返す。

    Returns:
        list of (table_rows, orig_min_row, orig_max_row)
        orig_min_row, orig_max_row は1-basedのワークシート行番号
    """
    tables = []
    current_table = []
    first_row_idx = None
    last_row_idx = None
    empty_count = 0

    for i, row in enumerate(rows):
        if all(cell == "" for cell in row):
            empty_count += 1
        else:
            if empty_count >= 2 and current_table:
                tables.append((
                    current_table,
                    first_row_idx + top_offset + 1,
                    last_row_idx + top_offset + 1,
                ))
                current_table = []
                first_row_idx = None
            empty_count = 0
            if first_row_idx is None:
                first_row_idx = i
            last_row_idx = i
            current_table.append(row)

    if current_table:
        tables.append((
            current_table,
            first_row_idx + top_offset + 1,
            last_row_idx + top_offset + 1,
        ))

    return tables


def _split_tables(rows: list) -> list:
    """2行以上連続する空行で複数テーブルに分割する。単一空行は除去のみ。"""
    tables = []
    current_table = []
    empty_count = 0

    for row in rows:
        if all(cell == "" for cell in row):
            empty_count += 1
        else:
            if empty_count >= 2 and current_table:
                tables.append(current_table)
                current_table = []
            # empty_count == 1 の場合は区切りとせず、行自体を除去（追加しない）
            empty_count = 0
            current_table.append(row)

    if current_table:
        tables.append(current_table)

    return tables


def _find_column_separators(rows: list, merged_ranges: list, left_offset: int) -> list:
    """空列かつ結合セルが跨がない列のインデックスリストを返す。"""
    if not rows:
        return []

    col_count = len(rows[0])
    separators = []

    for c in range(col_count):
        if not all(row[c] == "" for row in rows):
            continue
        ws_col = c + left_offset + 1
        spanned = any(
            mr.min_col <= ws_col <= mr.max_col
            for mr in merged_ranges
        )
        if not spanned:
            separators.append(c)

    return separators


def _split_by_separators(rows: list, separators: list) -> list:
    """指定されたセパレータ列位置で行データを列グループに分割する。"""
    if not rows or not separators:
        return [rows]

    col_count = len(rows[0])
    groups = []
    start = 0
    for sep in separators:
        if sep > start:
            groups.append([row[start:sep] for row in rows])
        start = sep + 1

    if start < col_count:
        groups.append([row[start:col_count] for row in rows])

    return groups if groups else [rows]


def _split_column_groups(rows: list, merged_ranges: list, left_offset: int) -> list:
    """空列かつ結合セルが跨がない境界で列グループに分割する。"""
    separators = _find_column_separators(rows, merged_ranges, left_offset)
    return _split_by_separators(rows, separators)


def _normalize_cell(value: str) -> str:
    """セル内改行→<br>、パイプエスケープ、空値処理。"""
    value = value.strip()
    value = value.replace("|", "\\|")
    value = value.replace("\n", "<br>")
    return value


def _rows_to_gfm_table(rows: list) -> str:
    """2次元リスト→GFMテーブル文字列を生成する。"""
    if not rows:
        return ""

    # 全行の列数を最大列数に揃える
    max_cols = max(len(row) for row in rows)
    padded = [row + [""] * (max_cols - len(row)) for row in rows]

    lines = []

    # ヘッダ行
    header = "| " + " | ".join(padded[0]) + " |"
    lines.append(header)

    # セパレータ行
    separator = "| " + " | ".join(["---"] * max_cols) + " |"
    lines.append(separator)

    # データ行
    for row in padded[1:]:
        line = "| " + " | ".join(row) + " |"
        lines.append(line)

    return "\n".join(lines)
