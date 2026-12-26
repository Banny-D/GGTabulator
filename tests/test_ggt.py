import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from GGT import convert


class TabulatorTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.source = Path(folder.name) / 'input.xlsx'
        self.output = Path(folder.name) / 'output.xlsx'
        self.book = Workbook()
        self.sheet = self.book.active
        self.sheet.append(['A', '调价', '数量', 10])
        self.log = io.StringIO()
        stdout = patch('sys.stdout', self.log)
        stdout.start()
        self.addCleanup(stdout.stop)

    def generate(self):
        self.book.save(self.source)
        convert(self.source, self.output)
        return load_workbook(self.output, data_only=True).active

    def paid(self, *rows):
        sheet = self.book.create_sheet('paid')
        sheet.append(['cn', '已交'])
        for row in rows:
            sheet.append(row)

    def test_template(self):
        convert(Path(__file__).resolve().parents[1] / 'input.xlsx', self.output)
        data = load_workbook(self.output, data_only=True).active
        self.assertEqual(sum(r[0] is not None for r in list(data.values)[1:22]), 19)
        self.assertEqual(list(data.values)[21][7:11], (83, 917.98, 30, 887.98))
        self.assertIsNone(data['E22'].value)
        self.assertEqual(data['B2'].value, '北1;真1;毛1;')

    def test_cents_and_formulas(self):
        self.sheet['D1'] = 1.001
        self.sheet.append(['甲', 0, 3, '小明', ' 小明 ', '小明'])
        self.sheet.append(['B', None, None, 0.1])
        self.sheet.append(['乙', 0.2, 1, '小明'])
        self.paid(['小明', 1], [' 小明', 0.1], ['只付款', 10])
        data = self.generate()
        self.assertEqual(list(data.values)[1][7:11], (4, 3.33, 1.1, 2.23))
        self.assertEqual(list(data.values)[2][7:11], (0, 0, 10, -10))
        self.assertEqual(data['K5'].value, -7.77)
        formulas = load_workbook(self.output).active
        for cell, refs in [('H2', ['C2', 'F2']), ('I2', ['D2', 'G2']),
                           ('K2', ['I2', 'J2']), ('K5', ['K2:K3'])]:
            for ref in refs:
                self.assertIn(ref, formulas[cell].value)

    def test_blank_average(self):
        self.sheet.append(['甲', 0, 1, 'a'])
        self.sheet.append(['B'])
        self.sheet.append(['乙', 2, 1, 'a'])
        self.assertEqual(self.generate()['I2'].value, 22)
        self.assertIn('D3', self.log.getvalue())
        self.sheet['D1'] = None
        self.assertEqual(self.generate()['I2'].value, 2)
        self.assertIn('D1', self.log.getvalue())

    def test_paid_error_continues(self):
        self.sheet.append(['甲', 0, 1, 'NA'])
        self.paid(['NA', 3], ['NA', '五元'], ['NA', 6])
        self.assertEqual(self.generate()['F2'].value, 7)
        self.assertIn('B3', self.log.getvalue())

    def test_paid_cents_after_merging(self):
        self.sheet.append(['甲', 0, 1, 'a'])
        self.paid(['a', 1.001], ['a', 0.002])
        self.assertEqual(self.generate()['F2'].value, 8.99)

    def test_input_error_preserves_previous_output(self):
        self.sheet.append(['甲', 0, 1, 'a'])
        self.generate()
        previous = self.output.read_bytes()
        self.sheet['D1'] = '均价'
        with self.assertRaisesRegex(ValueError, 'D1'):
            self.generate()
        self.assertEqual(previous, self.output.read_bytes())

    def test_invalid_first_payment(self):
        self.sheet.append(['甲', 0, 1, '小明'])
        self.paid(['小李', None])
        data = self.generate()
        self.assertEqual(data.max_column, 5)
        self.assertIsNone(data['A3'].value)
        self.assertIn('paid!B2', self.log.getvalue())

    def test_old_template_notes(self):
        self.sheet.append(['甲', 0, 1, '小明'])
        self.paid(['小明', 3], ['注：cn可重复', 1], ['注：paid表可以清空或删除，不影响程序运行', 100])
        data = self.generate()
        self.assertEqual(data['E4'].value, 3)
        self.assertEqual(data['F4'].value, 7)

    def test_unit_price_after_adjustment(self):
        self.sheet['D1'] = 1.007
        self.sheet.append(['甲', -0.007, 1, 'a'])
        self.sheet.append(['乙', -0.006, 2, 'b', 'b'])
        self.assertEqual(self.generate()['D5'].value, 3.02)

    def test_third_group_uses_first_average(self):
        self.sheet.append(['甲', 0, 1, 'a'])
        self.sheet.append(['B', None, None, 20])
        self.sheet.append(['乙', 0, 1, 'a'])
        self.sheet.append(['C'])
        self.sheet.append(['丙', 0, 1, 'a'])
        data = self.generate()
        self.assertEqual(data['J2'].value, 10)
        self.assertEqual(data['L2'].value, 40)

    def test_numeric_and_literal_names(self):
        self.sheet.append(['角色1', 0, 1, 123])
        self.sheet.append(['乙', 0, 1, '001'])
        self.sheet.append(['丙', 0, 1, '=1+1'])
        self.sheet['D4'].data_type = 's'
        self.paid(['123', 10])
        data = self.generate()
        self.assertEqual(data['B2'].value, '/角色1:1;')
        self.assertEqual(data['F2'].value, 0)
        self.assertEqual(data['A3'].value, '001')
        self.assertEqual(data['A4'].value, '=1+1')

    def test_group_names_and_wide_output(self):
        for i, name in enumerate(['A', 'A', 'A_2', '已交', 'A总价'] + ['B'] * 6):
            if i:
                self.sheet.append([name, None, None, 10])
            self.sheet.append(['甲', 0, 1, 'a'])
        self.paid(['a', 15])
        data = self.generate()
        headers = list(data.values)[0]
        self.assertEqual(len(set(headers)), len(headers) - 1)
        self.assertEqual(list(data.values)[1][-5:-1], (11, 110, 15, 95))

    def test_invalid_rows(self):
        for row, location in [
            ([None, 0, 1, 'a'], 'A3'), (['甲', None, 1, 'a'], 'B3'),
            (['甲', '一', 1, 'a'], 'B3'), (['甲', 0, '二', 'a'], 'C3'),
            (['甲', 0, -1], 'C3'), (['甲', 0, 1.5, 'a'], 'C3'),
            (['甲', 0, 2, 'a'], 'E3'), (['甲', 0, 1, 'a', 'b'], 'E3'),
            (['甲', 0, 2, ' ', 'a'], 'D3'), (['甲', 0, None, 'a'], 'C3'),
        ]:
            with self.subTest(row=row):
                self.sheet.delete_rows(2, 2)
                self.sheet.append([])
                self.sheet.append(row)
                with self.assertRaisesRegex(ValueError, location):
                    self.generate()
                self.assertFalse(self.output.exists())

    def test_empty_group(self):
        self.sheet.append(['甲', 0, 1, 'a'])
        self.sheet.append(['B'])
        with self.assertRaisesRegex(ValueError, 'A3'):
            self.generate()

    def test_alias_collision(self):
        self.sheet.append(['甲', 0, 1, 'a'])
        self.sheet.append(['乙', 1, 1, 'a'])
        aliases = self.book.create_sheet('symbol')
        aliases.append(['甲', '同'])
        aliases.append(['乙', '同'])
        with self.assertRaisesRegex(ValueError, '简称'):
            self.generate()
