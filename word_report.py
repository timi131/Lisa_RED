"""Client-facing document. No contact data or message body is exported."""
from datetime import date
from io import BytesIO

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from calculator import money, price


def document_bytes(r):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(1.9)
    section.top_margin = section.bottom_margin = Cm(1.7)
    normal = doc.styles['Normal']
    normal.font.name, normal.font.size = 'Arial', Pt(10.5)
    normal.font.color.rgb = RGBColor.from_string('172F46')
    normal.paragraph_format.space_after = Pt(5)
    doc.core_properties.author = ''
    doc.core_properties.title = 'Расчёт стоимости SMS-рассылки'

    def heading(text, size=13, color='066C59'):
        p = doc.add_paragraph()
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_before = Pt(9)
        run = p.add_run(text)
        run.bold, run.font.size = True, Pt(size)
        run.font.color.rgb = RGBColor.from_string(color)

    doc.add_paragraph(date.today().strftime('%d.%m.%Y'))
    heading(doc.core_properties.title, 21, '172F46')
    heading('Исходные данные')
    summary = (f"Записей в базе — {r['records']}. Уникальных номеров для отправки — {r['unique']}. "
               f"Исключено повторов — {r['duplicates']}, пустых телефонов — {r['empty']}, "
               f"некорректных — {r['broken']}.")
    volume = f"На один номер приходится {r['parts']} SMS. Всего к оплате — {r['sms']} SMS."
    if r['length'] is not None:
        volume = f"Длина сообщения — {r['length']} ед. UTF-16. " + volume
    doc.add_paragraph(summary)
    doc.add_paragraph(volume)
    heading('Распределение номеров и стоимость по операторам')
    expected = [['Оператор', 'Номеров в базе', 'Цена за SMS, ₽', 'Стоимость, ₽']]
    expected += [[r['labels'][k], str(n), price(rate), money(cost)] for k, n, rate, cost in r['lines']]
    expected.append(['Итого за SMS', str(r['unique']), '—', money(r['base'])])
    table = doc.add_table(rows=0, cols=4)
    table.autofit = False
    for col, w in zip(table.columns, [5.1, 4, 3.9, 4.2]):
        col.width = Cm(w)
    for i, values in enumerate(expected):
        row = table.add_row()
        props = row._tr.get_or_add_trPr()
        props.append(OxmlElement('w:cantSplit'))
        if i == 0:
            props.append(OxmlElement('w:tblHeader'))
        last = i == len(expected)-1
        for j, (cell, text) in enumerate(zip(row.cells, values)):
            bg = OxmlElement('w:shd')
            bg.set(qn('w:fill'), '17364B' if not i else 'D5F2E9' if last else 'EFF4F7' if i%2 else 'FAFBFD')
            cell._tc.get_or_add_tcPr().append(bg)
            p = cell.paragraphs[0]
            p.alignment = 2 if j else 0
            p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(5)
            run = p.add_run(text)
            run.bold = not i or last
            run.font.size = Pt(9.5)
            if not i:
                run.font.color.rgb = RGBColor.from_string('FFFFFF')
    heading('Итог')
    f = r['fees']
    doc.add_paragraph(f"Скидка на SMS ({price(f['discount_percent'])} %) — {money(r['discount'])} ₽. "
                      f"Имя отправителя — {money(f['sender_fee'])} ₽. Комиссия — {money(f['commission'])} ₽. "
                      f"НДС сверх суммы ({price(f['vat_percent'])} %) — {money(r['vat'])} ₽.")
    final = f"Общая стоимость — {money(r['total'])} ₽"
    heading(final, 16, '172F46')
    doc.add_paragraph(f"Средняя цена SMS до скидки и дополнительных начислений — {money(r['base']/r['sms'])} ₽.")
    highest = max(x[2] for x in r['lines'])
    if r['base']:
        for k, _, rate, cost in r['lines']:
            if rate == highest:
                share = money(cost*100/r['base'])
                doc.add_paragraph(f"Максимальный тариф у оператора «{r['labels'][k]}» — {price(rate)} ₽. "
                                  f"Доля расходов на SMS — {share} %.")
    else:
        doc.add_paragraph('При нулевой стоимости SMS доля расходов не определяется.')
    heading('Примечания')
    note = "При удлинении сообщения число оплачиваемых частей может увеличиться."
    if r['length'] is not None:
        threshold = 70 if r['parts'] == 1 else r['limit'] * r['parts']
        note = f"При длине от {threshold+1} ед. UTF-16 число оплачиваемых частей увеличится."
    doc.add_paragraph(note + " Каждая дополнительная часть оплачивается по тарифу оператора.")
    doc.add_paragraph('Для всех получателей указаны тарифы. Комиссия и плата за имя учтены один раз. '
                      'НДС дополнительно начисляется только при ставке выше нуля.')
    output = BytesIO()
    doc.save(output)
    data = output.getvalue()
    reopened = Document(BytesIO(data))
    actual = [[cell.text for cell in row.cells] for row in reopened.tables[0].rows]
    paragraphs = [p.text for p in reopened.paragraphs]
    if (actual != expected or any(value not in paragraphs for value in (summary, volume, final))
            or sum(int(row[1]) for row in actual[1:-1]) != r['unique']
            or r['unique'] + r['duplicates'] + r['invalid'] != r['records']):
        raise RuntimeError('Документ не прошёл контрольную проверку.')
    return data
