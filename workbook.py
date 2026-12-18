"""将 Excel 工作簿读取为 JSON 可编码的通用数据结构。"""

from __future__ import annotations

from datetime import date, datetime, time, timedelta

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from openpyxl.utils.datetime import to_ISO8601

__all__ = ["read_book"]


def _hidden_rows(sheet):
    return {
        index
        for index, dimension in sheet.row_dimensions.items()
        if dimension.hidden
    }


def _hidden_column_ranges(sheet):
    ranges = []
    for dimension in sheet.column_dimensions.values():
        if dimension.hidden:
            index = (
                column_index_from_string(dimension.index)
                if dimension.min is None and dimension.index
                else (dimension.min or 1)
            )
            start = dimension.min or index
            end = dimension.max or start
            ranges.append((start, end))
    return ranges


def _json_value(value):
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    if isinstance(value, datetime) and value.time() == time(0, 0):
        return value.date().isoformat()
    if isinstance(value, (datetime, date, time)):
        return to_ISO8601(value)
    if isinstance(value, timedelta):
        return value.total_seconds()
    return str(value)


def _has_content(value):
    return value is not None and not (isinstance(value, str) and not value.strip())


def _make_columns(headers, indexes):
    """按首次出现顺序生成非空标题；空标题或重复标题使用占位名。"""
    columns = []
    seen = set()
    for index, header in zip(indexes, headers):
        title = str(header).strip() if header is not None else ""
        if not title:
            title = f"列{index}"
        if title in seen:
            suffix = 2
            while f"{title}_{suffix}" in seen:
                suffix += 1
            title = f"{title}_{suffix}"
        seen.add(title)
        columns.append(title)
    return columns


def _sheet_data(sheet, cached_sheet, include_hidden, skip_cols):
    """返回可见内容的位置映射、首个非空行、列范围及被省略的列。"""
    values = {}
    cached_cells = {}
    skip_cols = {int(column) for column in skip_cols}
    if cached_sheet is not None:
        for (row, column), cell in cached_sheet._cells.items():
            if cell.value is not None:
                cached_cells[(row, column)] = cell.value

    hidden_rows = set()
    hidden_ranges = []
    if not include_hidden:
        hidden_rows = _hidden_rows(sheet)
        hidden_ranges = _hidden_column_ranges(sheet)

    min_row = None
    max_column = 0
    for position, cell in sheet._cells.items():
        row_index, column_index = position
        if (
            column_index in skip_cols
            or row_index in hidden_rows
            or (row_index not in sheet.row_dimensions
                and sheet.sheet_format.zeroHeight and not include_hidden)
            or any(start <= column_index <= end for start, end in hidden_ranges)
        ):
            continue
        value = cell.value
        if cell.data_type == "f":
            value = cached_cells.get(position)
        if not _has_content(value):
            continue
        values[position] = value
        if min_row is None or row_index < min_row:
            min_row = row_index
        if column_index > max_column:
            max_column = column_index

    omitted = set(skip_cols)
    if not include_hidden:
        for start, end in hidden_ranges:
            omitted.update(range(start, end + 1))
    return values, min_row, 1, max_column, omitted


def read_book(path, *, include_hidden=False, skip_cols=(), aliases=None):
    """读取工作簿，返回 ``[{"name", "columns", "rows"}, ...]``。

    ``path`` 为 ``.xlsx``/``.xlsm`` 文件路径；``include_hidden`` 控制是否包含
    隐藏工作表及隐藏行列；``skip_cols`` 为要跳过的列号集合（从 1 开始）；
    ``aliases`` 为工作表原名到显示名称的映射。默认使用公式缓存值，缺失缓存
    的公式单元格输出 ``null``；日期与时间输出 ISO 字符串，空值输出 ``null``。
    """
    workbook = load_workbook(path, data_only=False, read_only=False)
    cached_workbook = None
    if any(
        cell.data_type == "f"
        for sheet in workbook.worksheets
        for cell in sheet._cells.values()
    ):
        cached_workbook = load_workbook(path, data_only=True, read_only=False)

    skipped = set(skip_cols or ())
    alias_map = dict(aliases or {})
    result = []

    for sheet in workbook.worksheets:
        if not include_hidden and sheet.sheet_state != "visible":
            continue
        cached_sheet = cached_workbook[sheet.title] if cached_workbook else None
        values, min_row, min_column, max_column, omitted_columns = _sheet_data(
            sheet, cached_sheet, include_hidden, skipped
        )
        if min_row is None:
            continue

        content_columns = list(range(min_column, max_column + 1))
        columns = [
            column for column in content_columns if column not in omitted_columns
        ]
        raw_headers = [values.get((min_row, column)) for column in columns]
        headers = _make_columns(raw_headers, columns)
        occupied = sorted({row for row, _ in values if row > min_row})
        rows = []
        if len(occupied) * len(columns) > 5000000:
            raise ValueError('结果超过五百万个单元格，请先拆表')
        for row in occupied:
            if not any((row, column) in values for column in columns):
                continue
            rows.append(
                [_json_value(values.get((row, column))) for column in columns]
            )

        result.append(
            {
                "name": str(alias_map.get(sheet.title, sheet.title)),
                "columns": headers,
                "rows": rows,
            }
        )

    return result
