"""Client-facing document. No contact data or message body is exported."""
from datetime import date
from io import BytesIO

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from calculator import money, price

# REDSMS palette, stored locally so exporting a report never needs the network.
RED = 'DB3340'
DARK_RED = 'C42A36'
INK = '1A1A1A'
BODY = '3E3E3E'
MUTED = '5B5B5B'
LIGHT = 'F6F6F6'
BLUSH = 'FDEDEF'
WHITE = 'FFFFFF'


def rule_below(paragraph):
    borders = OxmlElement('w:pBdr')
    border = OxmlElement('w:bottom')
    for key, value in {'val': 'single', 'sz': '16', 'space': '8', 'color': RED}.items():
        border.set(qn('w:' + key), value)
    borders.append(border)
    paragraph._p.get_or_add_pPr().append(borders)


def styled_run(paragraph, text, size, color, bold=True):
    run = paragraph.add_run(text)
    run.bold, run.font.size = bold, Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)


def document_bytes(r):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(1.9)
    section.top_margin = section.bottom_margin = Cm(1.7)
    normal = doc.styles['Normal']
    normal.font.name, normal.font.size = 'Arial', Pt(10.5)
    normal.font.color.rgb = RGBColor.from_string(BODY)
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.keep_together = True
    doc.core_properties.author = ''
    title = 'Расчёт стоимости '
    subject = 'SMS-рассылки'
    doc.core_properties.title = title + subject

    def heading(text, size=13, color=INK):
        p = doc.add_paragraph()
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_before = Pt(11)
        p.paragraph_format.space_after = Pt(7)
        styled_run(p, text, size, color)

    banner = doc.add_paragraph()
    banner.paragraph_format.keep_with_next = True
    banner.paragraph_format.space_after = Pt(20)
    banner.paragraph_format.tab_stops.add_tab_stop(Cm(17.2), WD_TAB_ALIGNMENT.RIGHT)
    styled_run(banner, title, 21, INK)
    styled_run(banner, subject, 21, RED)
    styled_run(banner, '\t' + date.today().strftime('%d.%m.%Y'), 10, MUTED, bold=False)
    rule_below(banner)
    heading('Исходные данные')
    summary = (f"Записей в базе — {r['records']}. Уникальных номеров для отправки — {r['unique']}. "
               f"Исключено повторов — {r['duplicates']}, пустых телефонов — {r['empty']}, "
               f"некорректных — {r['broken']}.")
    per_number = f"На один номер приходится {r['parts']} SMS. "
    sms_total = f"Всего к оплате — {r['sms']} SMS."
    if r['length'] is not None:
        per_number = f"Длина сообщения — {r['length']} ед. UTF-16.\n" + per_number
    volume = per_number + sms_total
    doc.add_paragraph(summary)
    volume_p = doc.add_paragraph(per_number)
    styled_run(volume_p, sms_total, 10.5, INK)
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
        shade = RED if i == 0 else BLUSH if last else LIGHT if i % 2 else WHITE
        for j, (cell, text) in enumerate(zip(row.cells, values)):
            bg = OxmlElement('w:shd')
            bg.set(qn('w:fill'), shade)
            cell._tc.get_or_add_tcPr().append(bg)
            p = cell.paragraphs[0]
            p.alignment = 2 if j else 0
            p.paragraph_format.keep_with_next = i in (0, len(expected)-2)
            p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(6)
            color = WHITE if not i else DARK_RED if last and j == 3 else INK
            styled_run(p, text, 9.5 if not i else 10, color, bold=not i or last)
    heading('Итог')
    f = r['fees']
    doc.add_paragraph(f"Скидка на SMS ({price(f['discount_percent'])} %) — {money(r['discount'])} ₽. "
                      f"Имя отправителя — {money(f['sender_fee'])} ₽. Комиссия — {money(f['commission'])} ₽. "
                      f"НДС сверх суммы ({price(f['vat_percent'])} %) — {money(r['vat'])} ₽.")
    final = f"Общая стоимость — {money(r['total'])} ₽"
    heading(final, 18, DARK_RED)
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
    heading('Примечания', 11, MUTED)
    note = "При удлинении сообщения число оплачиваемых частей может увеличиться."
    if r['length'] is not None:
        threshold = 70 if r['parts'] == 1 else r['limit'] * r['parts']
        note = f"При длине от {threshold+1} ед. UTF-16 число оплачиваемых частей увеличится."
    notes = [note + " Каждая дополнительная часть оплачивается по тарифу оператора.",
             'Для всех получателей указаны тарифы. Комиссия и плата за имя учтены один раз. '
             'НДС дополнительно начисляется только при ставке выше нуля.']
    for text in notes:
        styled_run(doc.add_paragraph(), text, 9.5, MUTED, bold=False)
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
