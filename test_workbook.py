"""workbook.read_book 的单元测试。"""

from __future__ import annotations

import json
import tempfile
import unittest
from datetime import date, datetime, time
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

from workbook import read_book


class ReadBookTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.path = Path(self.temp_dir.name) / "book.xlsx"

    def save(self, workbook):
        workbook.save(self.path)
        return str(self.path)

    def test_types_iso_dates_and_nulls(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "数据"
        sheet.append(["文本", "整数", "小数", "布尔", "日期", "时间", "空值"])
        sheet.append(["甲", 7, 1.5, True, date(2026, 12, 18), time(9, 30), None])
        sheet.append(["乙", 8, 2.5, False, datetime(2026, 12, 19, 10, 15), None, None])

        book = read_book(self.save(workbook))
        self.assertEqual(len(book), 1)
        self.assertEqual(book[0]["name"], "数据")
        self.assertEqual(
            book[0]["columns"],
            ["文本", "整数", "小数", "布尔", "日期", "时间", "空值"],
        )
        self.assertEqual(
            book[0]["rows"],
            [
                ["甲", 7, 1.5, True, "2026-12-18", "09:30:00", None],
                ["乙", 8, 2.5, False, "2026-12-19T10:15:00", None, None],
            ],
        )
        json.dumps(book, ensure_ascii=False)

    def test_first_nonempty_header_and_blank_duplicate_titles(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append([None, None, None, None])
        sheet.append(["甲", "甲", None, "乙"])
        sheet.append([1, 2, 3, 4])

        book = read_book(self.save(workbook))
        self.assertEqual(book[0]["columns"], ["甲", "甲_2", "列3", "乙"])
        self.assertEqual(book[0]["rows"], [[1, 2, 3, 4]])

    def test_hidden_rows_columns_and_sheets(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "可见"
        sheet.append(["甲", "乙", "丙"])
        sheet.append([1, 2, 3])
        sheet.append([4, 5, 6])
        sheet.row_dimensions[3].hidden = True
        sheet.column_dimensions["B"].hidden = True
        hidden = workbook.create_sheet("隐藏")
        hidden.append(["甲"])
        hidden.append([9])
        hidden.sheet_state = "hidden"

        path = self.save(workbook)
        book = read_book(path)
        self.assertEqual([item["name"] for item in book], ["可见"])
        self.assertEqual(book[0]["columns"], ["甲", "丙"])
        self.assertEqual(book[0]["rows"], [[1, 3]])

        included = read_book(path, include_hidden=True)
        self.assertEqual([item["name"] for item in included], ["可见", "隐藏"])
        self.assertEqual(included[0]["columns"], ["甲", "乙", "丙"])
        self.assertEqual(included[0]["rows"], [[1, 2, 3], [4, 5, 6]])
        self.assertEqual(included[1]["rows"], [[9]])

    def test_skip_cols_and_aliases(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "原名"
        sheet.append(["甲", "跳过", "乙"])
        sheet.append([1, 2, 3])

        book = read_book(
            self.save(workbook), skip_cols=[2], aliases={"原名": "展示名"}
        )
        self.assertEqual(book[0]["name"], "展示名")
        self.assertEqual(book[0]["columns"], ["甲", "乙"])
        self.assertEqual(book[0]["rows"], [[1, 3]])

    def test_formula_cache_and_missing_cache(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["甲", "乙"])
        sheet.append([2, "=A2*3"])
        path = self.save(workbook)

        cached = load_workbook(path, data_only=True)
        cached["Sheet"]["B2"] = 6
        cached.save(path)

        book = read_book(path)
        self.assertEqual(book[0]["rows"], [[2, 6]])

        uncached = Workbook()
        uncached.active.append(["甲", "乙"])
        uncached.active.append([2, "=A2*3"])
        uncached.save(path)
        self.assertEqual(read_book(path)[0]["rows"], [[2, None]])

    def test_heterogeneous_sheets_and_huge_styled_range(self):
        workbook = Workbook()
        first = workbook.active
        first.title = "一"
        first.append(["甲", "乙"])
        first.append([1, True])
        second = workbook.create_sheet("二")
        second.append(["名称", "数量", "备注"])
        second.append(["丙", 2, "说明"])
        fill = PatternFill(fill_type="solid", fgColor="FFFF00")
        for row in second.iter_rows(min_row=1, max_row=1000, min_col=1, max_col=30):
            for cell in row:
                cell.fill = fill

        book = read_book(self.save(workbook))
        self.assertEqual(len(book), 2)
        self.assertEqual(book[0]["columns"], ["甲", "乙"])
        self.assertEqual(book[0]["rows"], [[1, True]])
        self.assertEqual(book[1]["columns"], ["名称", "数量", "备注"])
        self.assertEqual(book[1]["rows"], [["丙", 2, "说明"]])

    def test_sparse_huge_range(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet["A1"] = "甲"
        sheet["J100000"] = "远处"

        book = read_book(self.save(workbook))
        self.assertEqual(len(book[0]["columns"]), 10)
        self.assertEqual(book[0]["rows"], [[None] * 9 + ["远处"]])

    def test_empty_leading_columns_are_preserved(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet["B1"] = "甲"
        sheet["B2"] = 1

        book = read_book(self.save(workbook))
        self.assertEqual(book[0]["columns"], ["列1", "甲"])
        self.assertEqual(book[0]["rows"], [[None, 1]])


if __name__ == "__main__":
    unittest.main()
