import unittest
from pathlib import Path
from unittest.mock import patch

from streamlit.testing.v1 import AppTest

from calculator import calculate


class WebTest(unittest.TestCase):
    def setUp(self):
        self.app = AppTest.from_file(str(Path(__file__).with_name('app.py')), default_timeout=10).run()
        self.app.button[0].click().run()
        self.assertFalse(self.app.exception)

    def calculate_cost(self):
        button = self.app.button(key='calculate')
        self.assertEqual(button.label, 'Рассчитать стоимость')
        self.assertFalse(button.disabled)
        button.click().run()
        self.assertFalse(self.app.exception)

    def check_total(self, total):
        self.assertTrue(any(total in x.proto.body for x in self.app.get('html')))
        self.assertEqual(self.app.get('download_button')[0].label, 'Скачать Word')

    def test_demo_and_reset(self):
        self.assertFalse(self.app.get('download_button'))
        self.calculate_cost()
        self.check_total('6,30 ₽')
        self.assertEqual(self.app.number_input[0].value, 1)
        self.app.number_input[0].set_value(2).run()
        self.assertFalse(self.app.get('download_button'))
        self.assertFalse(any('6,30 ₽' in x.proto.body for x in self.app.get('html')))
        self.calculate_cost()
        self.check_total('12,60 ₽')
        self.app.button[-1].click().run()
        self.assertEqual(self.app.button[0].label, 'Открыть деморасчёт')

    def test_switch_message_mode(self):
        self.assertEqual(self.app.radio[0].value, 'Количество SMS')
        self.app.number_input[0].set_value(3).run()
        self.calculate_cost()
        self.check_total('18,90 ₽')
        self.app.radio[0].set_value('Текст').run()
        self.assertFalse(self.app.get('download_button'))
        self.app.text_area[0].set_value('Я' * 71).run()
        self.calculate_cost()
        self.check_total('12,60 ₽')
        self.app.radio[0].set_value('Длина').run()
        self.app.number_input[0].set_value(70).run()
        self.calculate_cost()
        self.check_total('6,30 ₽')

    def test_compute_only_on_click(self):
        with patch('calculator.calculate', wraps=calculate) as compute:
            self.app.text_input[0].set_value('4').run()
            compute.assert_not_called()
            self.calculate_cost()
            self.app.run()
            self.check_total('6,80 ₽')
            self.app.text_input[0].set_value('5').run()
            self.assertFalse(self.app.get('download_button'))
            compute.assert_called_once()
            self.calculate_cost()
            self.check_total('7,80 ₽')
            self.assertEqual(compute.call_count, 2)

    def test_incomplete(self):
        self.app.checkbox[0].uncheck().run()
        self.assertTrue(self.app.button(key='calculate').disabled)
        self.app.checkbox[0].check().run()
        self.app.text_input[0].set_value('').run()
        self.assertTrue(self.app.button(key='calculate').disabled)
        self.assertFalse(self.app.get('download_button'))
        self.assertIn('Заполните все тарифы', self.app.warning[0].value)
        self.app.text_input[0].set_value('3,50').run()
        self.assertFalse(self.app.get('download_button'))
        self.calculate_cost()
        self.check_total('6,30 ₽')
        self.app.radio[1].set_value('Указать условия').run()
        self.assertTrue(self.app.button(key='calculate').disabled)
        self.assertFalse(self.app.get('download_button'))
        self.assertFalse(self.app.exception)

    def test_blank_operator_gets_editable_rate(self):
        self.app.button[-1].click().run()
        rows = [['телефон', 'оператор'], ['79000000011', ''], ['79000000012', None]]
        with patch('calculator.read_data', return_value=rows):
            self.app.button[0].click().run()
        self.assertFalse(self.app.error)
        self.assertEqual(self.app.text_input[0].label, 'Тариф для Другие')
        self.assertEqual(self.app.text_input[0].value, '')
        self.assertTrue(self.app.button(key='calculate').disabled)
        self.app.text_input[0].set_value('3,25').run()
        self.calculate_cost()
        self.check_total('6,50 ₽')
        self.app.text_input[0].set_value('').run()
        self.assertFalse(self.app.get('download_button'))
        self.assertTrue(self.app.button(key='calculate').disabled)

    def test_failed_report_clears_previous_download(self):
        self.calculate_cost()
        with patch('word_report.document_bytes', side_effect=ValueError('Ошибка проверки')):
            self.calculate_cost()
        self.assertIn('Ошибка проверки', self.app.error[0].value)
        self.assertFalse(self.app.get('download_button'))
        self.calculate_cost()
        self.check_total('6,30 ₽')


if __name__ == '__main__':
    unittest.main()
