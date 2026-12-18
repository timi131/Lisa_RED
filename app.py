"""Local Streamlit interface. No shared cache and no saved client uploads."""
from hashlib import sha256
from html import escape
from io import BytesIO
from pathlib import Path
import json

import streamlit as st
from openpyxl import load_workbook

from calculator import (PHONE_COLUMNS, OP_COLUMNS, OTHER_OPERATOR, amount, calculate, column, inspect_rows,
                        money, price, read_data, segments)
from word_report import document_bytes

ROOT = Path(__file__).resolve().parent
S = st.session_state
st.set_page_config(page_title='SMS Калькулятор', page_icon='✉', layout='wide')
st.html(ROOT / 'styles.css')


def fmt(n):
    return f'{n:,}'.replace(',', ' ')


def percent(value):
    return f'{value:.1f}'.replace('.', ',') + ' %'


def step(i, title):
    st.html(f'<div class="step"><b>{i}</b>{title}</div>')


def switch(demo=False):
    S.clear()
    S.demo = demo


def intro():
    st.html("""
    <div class="brand">
    <div class="mark"><i></i></div>
    <strong>SMS Калькулятор</strong><small>● &nbsp; Локальный режим</small></div>
    <div class="intro">Стоимость SMS-рассылки</div>
    <div class="lead">Проверьте базу, укажите тарифы и скачайте расчёт для клиента в Word.</div>
    """)


def upload():
    step(1, 'База контактов')
    if S.get('demo'):
        st.info('Демонстрация на условных данных. Цены и номера взяты из примера.')
        st.button('Перейти к своей базе', on_click=switch, width='stretch')
        return (ROOT/'examples/contacts.csv').read_bytes(), '.csv'
    file = st.file_uploader('Контакты в CSV или XLSX', type=['csv', 'xlsx'],
                            label_visibility='collapsed', key='contacts')
    if file is None:
        S.pop('source', None)
        S.pop('selection', None)
        st.html('<div class="hint">В первой строке нужны заголовки. Для расчёта достаточно двух колонок — телефон и оператор.</div>')
        st.download_button('Скачать пример CSV', (ROOT/'examples/contacts.csv').read_bytes(),
                           'contacts.csv', 'text/csv', icon=':material/download:', width='stretch')
        return None
    return file.getvalue(), Path(file.name).suffix.lower()


def import_rows(raw, suffix, token):
    cfg = {}
    if suffix == '.xlsx':
        book = load_workbook(BytesIO(raw), read_only=True, data_only=True)
        sheets = book.sheetnames
        book.close()
        if len(sheets) > 1:
            cfg['sheet'] = st.selectbox('Лист Excel', sheets, index=None, placeholder='Выберите лист', key='sheet'+token)
            if not cfg['sheet']:
                return None
    elif not S.get('demo'):
        with st.expander('Настройки CSV'):
            a, b = st.columns(2)
            enc = a.selectbox('Кодировка', ['Авто', 'utf-8-sig', 'cp1251', 'utf-16'], key='enc'+token)
            seps = {'Авто': None, 'Точка с запятой': ';', 'Запятая': ',', 'Табуляция': '\t', 'Черта |': '|'}
            sep = b.selectbox('Разделитель', list(seps), key='sep'+token)
            if enc != 'Авто':
                cfg['encoding'] = enc
            cfg['delimiter'] = seps[sep]
    source_id = (token, str(cfg))
    if S.get('source', (None,))[0] != source_id:
        rows = read_data(raw, suffix, cfg)
        S.source = (source_id, rows)
    return S.source[1]


def choose_columns(rows, key):
    if not rows or len(rows) < 2:
        raise ValueError('Нужны заголовки и хотя бы одна запись.')
    headers = [str(x or '').strip() for x in rows[0]]
    choices = [x for x in headers if x and sum(y.casefold() == x.casefold() for y in headers) == 1]
    if len(choices) < 2:
        raise ValueError('Нужны два разных уникальных заголовка. Проверьте разделитель и первую строку.')
    cfg = {}
    for box, label, name, aliases in zip(st.columns(2), ['Телефон', 'Оператор'],
                                        ['phone_column', 'operator_column'], [PHONE_COLUMNS, OP_COLUMNS]):
        idx = column(headers, None, aliases)
        default = choices.index(headers[idx]) if idx is not None else None
        cfg[name] = box.selectbox(label, choices, index=default, placeholder='Выберите колонку', key=key+name)
    if not all(cfg.values()):
        st.info('Выберите обе колонки для проверки базы.')
        st.stop()
    return cfg


def base_info(rows, cfg, key, demo):
    if S.get('selection', (None,))[0] != key:
        S.selection = (key, inspect_rows(rows, cfg))
    stats = S.selection[1]
    st.html(f"""<div class="hint">Записей в базе <b>{fmt(stats['records'])}</b> · Уникальных номеров <b>{fmt(stats['unique'])}</b><br>
    Повторов <b>{fmt(stats['duplicates'])}</b> · Пустых <b>{fmt(stats['empty'])}</b> · Некорректных <b>{fmt(stats['broken'])}</b></div>""")
    if not stats['unique']:
        st.error('Нет корректных номеров. Проверьте выбранную колонку и формат +7 или 8 с десятью цифрами.')
        st.stop()
    if stats['duplicates'] or stats['invalid']:
        cfg['exclude_invalid_and_duplicates'] = st.checkbox(
            'Исключить повторы, пустые и некорректные номера', value=demo, key='clean'+key)
    return stats


def message(cfg):
    step(2, 'Сообщение')
    mode = st.radio('Способ ввода', ['Количество SMS', 'Текст', 'Длина'],
                    horizontal=True, label_visibility='collapsed')
    if mode == 'Количество SMS':
        cfg['parts'] = st.number_input('SMS на один номер', min_value=1, value=1, step=1)
        st.caption('Укажите число оплачиваемых частей сообщения для каждого получателя.')
        return cfg['parts']
    if mode == 'Текст':
        cfg['text'] = st.text_area('Текст SMS', placeholder='Введите сообщение с пробелами и переносами строк…', height=106)
    else:
        cfg['length'] = st.number_input('Длина в единицах UTF-16', min_value=1, value=None, step=1,
                                        placeholder='Введите длину')
    with st.expander('Как считаются части SMS'):
        st.caption('Одиночное SMS вмещает до 70 единиц UTF-16. После этого лимит действует для каждой части. '
                   'Кириллическая буква обычно занимает одну единицу, некоторые эмодзи — две.')
        cfg['multipart_limit'] = st.number_input('Лимит одной части составного SMS', min_value=1, max_value=70, value=67)
    if not (cfg.get('length') or cfg.get('text')):
        return 0
    n, parts = segments(cfg)
    threshold = 70 if parts == 1 else parts*cfg['multipart_limit']
    st.caption(f'Длина {fmt(n)} · SMS на номер {parts} · Следующее увеличение с {fmt(threshold+1)} ед.')
    return parts


def tariffs(cfg, stats, key, demo):
    step(3, 'Тарифы операторов')
    st.caption('Цена за одну часть SMS в рублях. Для бесплатной отправки укажите 0.')
    cfg['rates'] = {}
    missing = 0
    defaults = {}
    if demo:
        from calculator import operator
        sample = json.loads((ROOT/'examples/config.json').read_text(encoding='utf-8'))
        defaults = {operator(k): v for k, v in sample['rates'].items()}
    for op, count in stats['counts'].most_common():
        name = stats['labels'][op]
        a, b = st.columns([1.3, 1], vertical_alignment='center')
        a.html(f'<b>{escape(name)}</b><div class="note">{fmt(count)} ном. · {percent(count*100/stats["unique"])}</div>')
        if name == OTHER_OPERATOR:
            a.caption('Сюда входят номера без указанного оператора.')
        value = b.text_input(f'Тариф для {name}', value=defaults.get(op, ''), key='rate'+key+op,
                             label_visibility='collapsed', placeholder='₽ за SMS')
        if value.strip():
            try:
                cfg['rates'][name] = amount(value, name)
                continue
            except ValueError as exc:
                st.error(str(exc))
        missing += count
    if missing:
        st.warning(f'Осталось указать цену для {fmt(missing)} ном. Заполните все тарифы.')
    return not missing


def conditions(cfg, demo):
    step(4, 'Дополнительные условия')
    choice = st.radio('Условия расчёта', ['Без доплат и скидок', 'Указать условия'], index=0 if demo else None,
                      label_visibility='collapsed', horizontal=True)
    if choice is None:
        return False
    if choice == 'Без доплат и скидок':
        st.caption('Имя отправителя и комиссия бесплатны. НДС сверху не начисляется.')
        cfg.update(sender_fee=0, commission=0, discount_percent=0, vat_percent=0)
        return True
    complete = True
    st.caption('Укажите все четыре значения. Если начисления нет или налог уже включён, введите 0.')
    columns = st.columns(2)
    for i, (field, label) in enumerate([('sender_fee', 'Имя отправителя, ₽'), ('commission', 'Комиссия, ₽'),
                                       ('discount_percent', 'Скидка на SMS, %'), ('vat_percent', 'НДС сверху, %')]):
        value = columns[i%2].text_input(label, key=field)
        if not value.strip():
            complete = False
        else:
            try:
                cfg[field] = amount(value, label)
            except ValueError as exc:
                st.error(str(exc))
                complete = False
    st.caption('Скидка применяется к SMS. Имя и комиссия добавляются один раз, затем начисляется НДС.')
    return complete


def panel(total='—', count='—', parts='—', sms='—'):
    st.html(f"""<div class="panel"><small>Итого к оплате</small><strong>{total}</strong>
    <div class="stats"><div><small>Номеров</small><b>{count}</b></div><div><small>На номер</small><b>{parts}</b></div>
    <div><small>Всего SMS</small><b>{sms}</b></div></div></div>""")


def results(r, doc, demo):
    with st.container(border=True, key='card_cost'):
        st.html('<div class="step">Расходы по операторам</div>')
        details = ''
        for k, count, rate, cost in sorted(r['lines'], key=lambda x: -x[-1]):
            share = float(cost/r['base']*100) if r['base'] else 0
            details += f"""<div class="breakdown"><span>{escape(r['labels'][k])}</span><strong>{money(cost)} ₽</strong></div>
            <div class="breakdown"><span>{fmt(count*r['parts'])} × {price(rate)} ₽</span><span>{percent(share)}</span></div>
            <div class="track"><div style="width:{share}%"></div></div>"""
        details += '<div class="line"></div>'
        for title, value in [('Стоимость SMS', r['base']), ('Скидка', -r['discount']),
                             ('Имя отправителя', r['fees']['sender_fee']), ('Комиссия', r['fees']['commission']),
                             ('НДС', r['vat'])]:
            if value or title == 'Стоимость SMS':
                details += f'<div class="breakdown"><span>{title}</span><strong>{money(value)} ₽</strong></div>'
        st.html(details)
        st.caption(f"Средняя цена SMS до скидки и доплат — {money(r['base']/r['sms'])} ₽.")
        st.download_button('Скачать Word', doc, 'demo.docx' if demo else 'sms-report.docx',
                           'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                           type='primary', icon=':material/download:', width='stretch', on_click='ignore')
        st.caption('Расчёт проверен дважды. В документе нет телефонов и текста сообщения.')


def main():
    # Discard previous output on early exits (removed upload, invalid sheet or columns).
    previous = S.pop('calculation', None)
    intro()
    demo = S.get('demo', False)
    left, right = st.columns([1.35, 1], gap='large')
    with left:
        with st.container(border=True, key='card_upload'):
            data = upload()
            if data:
                raw, suffix = data
                token = sha256(raw + suffix.encode()).hexdigest()
                try:
                    rows = import_rows(raw, suffix, token)
                    if rows is None:
                        st.stop()
                    key = sha256(str(S.source[0]).encode()).hexdigest()
                    cfg = choose_columns(rows, key)
                    key = sha256((key+str(cfg)).encode()).hexdigest()
                    stats = base_info(rows, cfg, key, demo)
                except Exception as exc:
                    st.error(f'Не удалось обработать базу. {exc}')
                    st.stop()
        if not data:
            with right:
                with st.container(border=True, key='card_sample'):
                    st.html('<div class="step">Попробуйте на примере</div><div class="note">В примере три записи, два оператора и один повтор. Измените длину сообщения или тариф и нажмите «Рассчитать стоимость».</div>')
                    st.button('Открыть деморасчёт', on_click=switch, args=(True,), type='primary',
                              icon=':material/play_arrow:', width='stretch')
            st.caption('Обработка на этом компьютере. База не записывается в файлы проекта.')
            st.stop()
        with st.container(border=True, key='card_message'):
            parts = message(cfg)
        with st.container(border=True, key='card_prices'):
            priced = tariffs(cfg, stats, key, demo)
        with st.container(border=True, key='card_terms'):
            confirmed = conditions(cfg, demo)
    with right:
        todo = []
        if not cfg.get('exclude_invalid_and_duplicates', True):
            todo.append('Подтвердите исключение повторов и некорректных номеров.')
        if not parts:
            todo.append('Введите текст или длину сообщения.')
        if not priced:
            todo.append('Заполните недостающие тарифы.')
        if not confirmed:
            todo.append('Укажите дополнительные условия или подтвердите их отсутствие.')
        summary = st.container()
        clicked = st.button('Рассчитать стоимость', key='calculate', type='primary',
                            icon=':material/calculate:', width='stretch', disabled=bool(todo))
        if todo:
            with st.container(border=True, key='card_check'):
                st.html('<div class="step">Для завершения расчёта</div>')
                st.markdown('\n'.join('- '+item for item in todo))
        elif clicked:
            try:
                with st.spinner('Рассчитываем стоимость и проверяем отчёт…'):
                    result = calculate(rows, cfg)
                    S.calculation = (key, cfg, result, document_bytes(result))
            except Exception as exc:
                st.error(f'Расчёт остановлен. {exc}')
        elif previous and previous[:2] == (key, cfg):
            S.calculation = previous
        elif previous:
            st.info('Данные изменились. Нажмите «Рассчитать стоимость» ещё раз.')
        total = '—'
        if 'calculation' in S:
            _, _, result, doc = S.calculation
            total = money(result['total']) + ' ₽'
            results(result, doc, demo)
        with summary:
            panel(total, fmt(stats['unique']), parts or '—', fmt(parts*stats['unique']) if parts else '—')
        st.button('Новый расчёт', on_click=switch, icon=':material/refresh:', width='stretch')


if __name__ == '__main__':
    main()
