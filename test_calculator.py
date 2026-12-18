import json
import tempfile
import unittest
from decimal import Decimal
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from openpyxl import Workbook

from calculator import calculate, inspect_rows, read_data, read_rows, report, segments
from word_report import document_bytes

ROOT = Path(__file__).parent


class CalculatorTest(unittest.TestCase):
    def setUp(self):
        self.cfg = json.loads((ROOT/'examples/config.json').read_text(encoding='utf-8'))
        self.rows = read_rows(ROOT/'examples/contacts.csv', self.cfg)

    def test_example(self):
        r = calculate(self.rows, self.cfg)
        self.assertEqual((r['records'], r['unique'], r['sms'], r['total']), (3, 2, 2, Decimal('6.30')))
        with tempfile.TemporaryDirectory() as d:
            path = Path(d)/'test.docx'
            report(r, path)
            doc = Document(path)
            self.assertEqual([x.text for x in doc.tables[0].rows[-1].cells], ['Итого за SMS', '2', '—', '6,30'])
            self.assertNotIn('79000000001', doc._element.xml)

    def test_report_palette(self):
        result = calculate(self.rows, self.cfg)
        doc = Document(BytesIO(document_bytes(result)))
        table = doc.tables[0]
        for row, color in [(table.rows[0], 'DB3340'), (table.rows[-1], 'FDEDEF')]:
            for cell in row.cells:
                shade = cell._tc.tcPr.find(qn('w:shd'))
                self.assertEqual(shade.get(qn('w:fill')), color)
        total = next(p for p in doc.paragraphs if p.text.startswith('Общая стоимость'))
        self.assertEqual(str(total.runs[0].font.color.rgb), 'C42A36')
        self.assertIn('6,30 ₽', total.text)

    def test_manual_parts(self):
        self.assertEqual(segments({}), (None, 1))
        self.cfg['parts'] = 3
        r = calculate(self.rows, self.cfg)
        self.assertEqual((r['sms'], r['total']), (6, Decimal('18.90')))
        doc = Document(BytesIO(document_bytes(r)))
        content = ' '.join(p.text for p in doc.paragraphs)
        self.assertIn('На один номер приходится 3 SMS. Всего к оплате — 6 SMS.', content)
        self.assertNotIn('UTF-16', content)
        for value in (0, -1, 1.5, None, True, '2'):
            with self.assertRaises(ValueError):
                segments({'parts': value})
        for conflict in ({'text': 'а'}, {'length': 71}):
            with self.assertRaises(ValueError):
                segments({'parts': 1, **conflict})

    def test_segments(self):
        for n, expected in [(1, 1), (70, 1), (71, 2), (134, 2), (135, 3)]:
            self.assertEqual(segments(dict(length=n)), (n, expected))
        self.assertEqual(segments(dict(text='я'*69+'🙂')), (71, 2))
        self.assertEqual(segments(dict(length=135, multipart_limit=70)), (135, 2))

    def test_missing_and_conflicting_prices(self):
        self.cfg['rates'].pop('Tele2')
        self.cfg['rates']['Другие'] = 1
        with self.assertRaisesRegex(ValueError, 'Т2'):
            calculate(self.rows, self.cfg)
        self.cfg['rates'].update({'Tele2': 5, 'Т2': 6})
        with self.assertRaisesRegex(ValueError, 'конфликт'):
            calculate(self.rows, self.cfg)

    def test_bad_rows(self):
        self.rows.extend([['', 'Т2'], ['x', 'Т2'], []])
        info = inspect_rows(self.rows, self.cfg)
        self.assertEqual((info['empty'], info['broken'], info['duplicates']), (2, 1, 1))
        self.cfg['exclude_invalid_and_duplicates'] = False
        with self.assertRaisesRegex(ValueError, 'Подтвердите'):
            calculate(self.rows, self.cfg)

    def test_conflicting_duplicates(self):
        self.rows.append(['+7 (900) 000-00-01', 'Т2'])
        with self.assertRaisesRegex(ValueError, 'другой оператор'):
            calculate(self.rows, self.cfg)

    def test_csv_cp1251(self):
        raw = 'сеть|регион|контакт\nTele2|1|79000000001\n'.encode('cp1251')
        rows = read_data(raw, '.csv', {})
        self.cfg.update(phone_column='контакт', operator_column='сеть')
        self.assertEqual(calculate(rows, self.cfg)['base'], Decimal('2.80'))

    def test_excel_and_fees(self):
        wb = Workbook()
        wb.create_sheet('Контакты')
        ws = wb['Контакты']
        ws.append(['оператор', 'телефон'])
        ws.append(['Йота', 79000000001])
        ws.append(['Iota', 79000000002])
        data = BytesIO()
        wb.save(data)
        with self.assertRaisesRegex(ValueError, 'лист'):
            read_data(data.getvalue(), '.xlsx', {})
        rows = read_data(data.getvalue(), '.xlsx', {'sheet': 'Контакты'})
        self.cfg.update(rates={'Yota': '5,0'}, length=70, sender_fee=10, commission=1,
                        discount_percent=10, vat_percent=20)
        result = calculate(rows, self.cfg)
        self.assertEqual(result['counts'], {'yota': 2})
        self.assertEqual(result['total'], Decimal('24'))
        doc = Document(BytesIO(document_bytes(result)))
        self.assertIn('Общая стоимость — 24,00 ₽', [p.text for p in doc.paragraphs])

    def test_empty_operator_and_extra_rates(self):
        self.cfg['rates']['Iota'] = 1
        self.assertEqual(calculate(self.rows, self.cfg)['unused'], ['yota'])
        self.rows.append(['79000000005', ''])
        with self.assertRaisesRegex(ValueError, 'Другие'):
            calculate(self.rows, self.cfg)
        self.cfg['rates']['Другие'] = '3,25'
        self.assertEqual(calculate(self.rows, self.cfg)['total'], Decimal('9.55'))

    def test_blank_csv_operators_and_word(self):
        data = ('телефон;оператор\n79000000001;\n79000000002;   \n'
                '89000000001; \n79000000003\n79000000004;Т2\n')
        rows = read_data(data.encode(), '.csv', {})
        self.cfg['rates']['Другие'] = '3,25'
        self.cfg['parts'] = 2
        r = calculate(rows, self.cfg)
        self.assertEqual((r['unique'], r['duplicates'], r['sms']), (4, 1, 8))
        self.assertEqual(r['total'], Decimal('25.10'))
        table = Document(BytesIO(document_bytes(r))).tables[0]
        self.assertIn(['Другие', '3', '3,25', '19,50'], [[c.text for c in row.cells] for row in table.rows])

    def test_blank_excel_operator(self):
        book = Workbook()
        book.active.append(['оператор', 'телефон'])
        book.active.append([None, 79000000001])
        content = BytesIO()
        book.save(content)
        rows = read_data(content.getvalue(), '.xlsx', {})
        self.cfg.update(rates={'Другие': 0}, exclude_invalid_and_duplicates=False)
        r = calculate(rows, self.cfg)
        self.assertEqual((r['unique'], r['invalid'], r['total']), (1, 0, 0))

    def test_free_and_fractional_price(self):
        self.cfg['length'] = 71
        self.cfg['rates'] = {'Т2': 0, 'МегаФон': '0.0025'}
        r = calculate(self.rows, self.cfg)
        doc = Document(BytesIO(document_bytes(r)))
        self.assertEqual(doc.tables[0].rows[-1].cells[-1].text, '0,01')
        self.assertIn('0,0025', [row.cells[2].text for row in doc.tables[0].rows])
        self.cfg['rates']['МегаФон'] = 0
        self.assertTrue(document_bytes(calculate(self.rows, self.cfg)))


if __name__ == '__main__':
    unittest.main()
