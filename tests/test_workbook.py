# Portions Copyright (C) 2010, Manfred Moitzi under a BSD licence

from unittest import TestCase

import xlrd
from xlrd import open_workbook
from xlrd.book import Book
from xlrd.sheet import Sheet

from .helpers import from_sample

SHEETINDEX = 0
NROWS = 15
NCOLS = 13


class TestWorkbook(TestCase):
    sheetnames = ['PROFILEDEF', 'AXISDEF', 'TRAVERSALCHAINAGE',
                  'AXISDATUMLEVELS', 'PROFILELEVELS']

    def setUp(self):
        self.book = open_workbook(from_sample('profiles.xls'))

    def test_open_workbook(self):
        self.assertTrue(isinstance(self.book, Book))

    def test_nsheets(self):
        self.assertEqual(self.book.nsheets, 5)

    def test_sheet_by_name(self):
        for name in self.sheetnames:
            sheet = self.book.sheet_by_name(name)
            self.assertTrue(isinstance(sheet, Sheet))
            self.assertEqual(name, sheet.name)

    def test_sheet_by_index(self):
        for index in range(5):
            sheet = self.book.sheet_by_index(index)
            self.assertTrue(isinstance(sheet, Sheet))
            self.assertEqual(sheet.name, self.sheetnames[index])

    def test_negative_index_loads_sheet_with_canonical_number(self):
        with open_workbook(from_sample('profiles.xls'), on_demand=True) as book:
            for index, name in enumerate(self.sheetnames):
                negative = index - book.nsheets
                self.assertFalse(book.sheet_loaded(index))
                with self.subTest(index=negative):
                    loaded = book[negative]
                    self.assertEqual(loaded.name, name)
                    self.assertEqual(loaded.number, index)
                    self.assertIs(book[index], loaded)
                    self.assertIs(book.sheet_by_name(name), loaded)

    def test_negative_index_after_unloading(self):
        with open_workbook(from_sample('profiles.xls'), on_demand=True) as book:
            sheet = book.sheet_by_index(4)
            book.unload_sheet(4)
            reloaded = book.sheet_by_index(-1)
            self.assertIsNot(sheet, reloaded)
            self.assertEqual(reloaded.number, sheet.number)

    def test_out_of_range_negative_index_is_rejected(self):
        with open_workbook(from_sample('profiles.xls'), on_demand=True) as book:
            with self.assertRaises(IndexError):
                book.sheet_by_index(-book.nsheets - 1)
            self.assertFalse(book.sheet_loaded(-1))

    def test_sheets(self):
        sheets = self.book.sheets()
        for index, sheet in enumerate(sheets):
            self.assertTrue(isinstance(sheet, Sheet))
            self.assertEqual(sheet.name, self.sheetnames[index])

    def test_sheet_names(self):
        self.assertEqual(self.sheetnames, self.book.sheet_names())

    def test_getitem_ix(self):
        sheet = self.book[SHEETINDEX]
        self.assertNotEqual(xlrd.empty_cell, sheet.cell(0, 0))
        self.assertNotEqual(xlrd.empty_cell, sheet.cell(NROWS - 1, NCOLS - 1))

    def test_getitem_name(self):
        sheet = self.book[self.sheetnames[SHEETINDEX]]
        self.assertNotEqual(xlrd.empty_cell, sheet.cell(0, 0))
        self.assertNotEqual(xlrd.empty_cell, sheet.cell(NROWS - 1, NCOLS - 1))

    def test_iter(self):
        sheets = [sh.name for sh in self.book]
        self.assertEqual(sheets, self.sheetnames)
