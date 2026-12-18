import unittest
from pathlib import Path

from streamlit.testing.v1 import AppTest


class WebTest(unittest.TestCase):
    def setUp(self):
        self.app = AppTest.from_file(str(Path(__file__).with_name('app.py')), default_timeout=10).run()
        self.app.button[0].click().run()
        self.assertFalse(self.app.exception)

    def test_demo_and_reset(self):
        self.assertEqual(self.app.get('download_button')[0].label, 'Скачать Word')
        self.app.number_input[0].set_value(70).run()
        self.assertTrue(any('6,30 ₽' in x.proto.body for x in self.app.get('html')))
        self.app.button[-1].click().run()
        self.assertEqual(self.app.button[0].label, 'Открыть деморасчёт')

    def test_incomplete(self):
        self.app.checkbox[0].uncheck().run()
        self.assertFalse(self.app.get('download_button'))
        self.app.checkbox[0].check().run()
        self.app.text_input[0].set_value('').run()
        self.assertFalse(self.app.get('download_button'))
        self.assertIn('Другие', self.app.warning[0].value)
        self.app.text_input[0].set_value('3,50').run()
        self.assertTrue(self.app.get('download_button'))
        self.app.radio[1].set_value('Указать условия').run()
        self.assertFalse(self.app.get('download_button'))
        self.assertFalse(self.app.exception)


if __name__ == '__main__':
    unittest.main()
