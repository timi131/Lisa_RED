"""Shared input, validation, pricing and command-line interface."""
import argparse
import csv
import io
import json
import re
import sys
from collections import Counter
from decimal import Decimal as D, ROUND_HALF_UP, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook

PHONE_COLUMNS = ('телефон', 'номер', 'phone', 'msisdn', 'номер телефона')
OP_COLUMNS = ('оператор', 'operator', 'carrier', 'мобильный оператор')
OTHER_OPERATOR = 'Другие'
FEE_KEYS = ('sender_fee', 'commission', 'discount_percent', 'vat_percent')


def operator(v):
    s = ('' if v is None else str(v)).strip().casefold()
    return {'tele2': 't2', 'т2': 't2', 'йота': 'yota', 'iota': 'yota'}.get(s, s)


def contact_operator(row, index):
    value = row[index] if index < len(row) else None
    name = '' if value is None else str(value).strip()
    return name or OTHER_OPERATOR


def phone(v):
    s = re.sub(r'[\s()-]', '', str(v or ''))
    if re.fullmatch(r'(?:\+?7|8)[0-9]{10}', s):
        return '7' + s[-10:]
    return None


def read_data(raw, suffix, cfg):
    if suffix.lower() == '.xlsx':
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        try:
            if len(wb.sheetnames) > 1 and not cfg.get('sheet'):
                raise ValueError('В книге несколько листов. Выберите лист для расчёта.')
            sheet = wb[cfg.get('sheet', wb.sheetnames[0])]
            # Retain blank trailing cells in sparse worksheets.
            return list(sheet.values)
        finally:
            wb.close()
    if suffix.lower() != '.csv':
        raise ValueError('Поддерживаются CSV и XLSX.')
    encodings = ['utf-8-sig', 'cp1251']
    if raw.startswith((b'\xff\xfe', b'\xfe\xff')):
        encodings = ['utf-16']
    for enc in [cfg['encoding']] if cfg.get('encoding') else encodings:
        try:
            s = raw.decode(enc)
            break
        except UnicodeError:
            continue
    else:
        raise ValueError('Не удалось прочитать CSV. Проверьте кодировку.')
    if not s.strip():
        raise ValueError('Пустой CSV.')
    delimiter = cfg.get('delimiter')
    if not delimiter:
        try:
            delimiter = csv.Sniffer().sniff(s[:65536], delimiters=',;\t|').delimiter
        except csv.Error:
            possible = [sep for sep in ',;\t|' if sep in s.splitlines()[0]]
            if len(possible) != 1:
                raise ValueError('Укажите разделитель CSV вручную.') from None
            delimiter = possible[0]
    return list(csv.reader(io.StringIO(s, newline=''), delimiter=delimiter, strict=True))


def read_rows(path, cfg):
    return read_data(path.read_bytes(), path.suffix, cfg)


def column(headers, name, aliases):
    names = [name.strip().casefold()] if name else aliases
    matches = [i for i, x in enumerate(headers) if str(x or '').strip().casefold() in names]
    return matches[0] if len(matches) == 1 else None


def inspect_rows(rows, c):
    if not rows or len(rows) == 1:
        raise ValueError('В базе нет записей после строки заголовков.')
    p = column(rows[0], c.get('phone_column'), PHONE_COLUMNS)
    o = column(rows[0], c.get('operator_column'), OP_COLUMNS)
    if p is None or o is None or p == o:
        raise ValueError('Укажите две разные колонки с уникальными заголовками для телефона и оператора.')
    seen, labels = {}, {}
    empty = broken = duplicates = 0
    for i, row in enumerate(rows[1:], 2):
        if not row or all(v is None or not str(v).strip() for v in row):
            empty += 1
            continue
        omitted_last_operator = len(row) == o == len(rows[0]) - 1
        if len(row) <= max(p, o) and not omitted_last_operator:
            raise ValueError(f'В записи {i} не хватает колонок. Проверьте разделитель и структуру файла.')
        value = row[p]
        if value is None or not str(value).strip():
            empty += 1
            continue
        num = phone(value)
        if not num:
            broken += 1
            continue
        name = contact_operator(row, o)
        op = operator(name)
        if num in seen:
            duplicates += 1
            if seen[num] != op:
                raise ValueError(f'В записи {i} у повторного номера другой оператор. Исправьте базу.')
        else:
            seen[num] = op
            labels.setdefault(op, OTHER_OPERATOR if op == OTHER_OPERATOR.casefold() else name)
    return dict(records=len(rows)-1, unique=len(seen), invalid=empty+broken, empty=empty,
                broken=broken, duplicates=duplicates, counts=Counter(seen.values()),
                labels=labels, phone_index=p, operator_index=o)


def segments(c):
    if sum(field in c for field in ('text', 'length', 'parts')) > 1:
        raise ValueError('Выберите один способ расчёта — количество SMS, текст или длину сообщения.')
    if 'text' not in c and 'length' not in c:
        parts = c.get('parts', 1)
        if type(parts) is not int or parts < 1:
            raise ValueError('Количество SMS на номер должно быть положительным целым числом.')
        return None, parts
    n = len(c['text'].encode('utf-16-le')) // 2 if 'text' in c else c['length']
    if type(n) is not int or n <= 0:
        raise ValueError('Длина должна быть положительным целым числом.')
    limit = c.get('multipart_limit', 67)
    if type(limit) is not int or not 1 <= limit <= 70:
        raise ValueError('Размер части должен быть от 1 до 70.')
    return n, 1 if n <= 70 else (n+limit-1)//limit


def amount(value, label):
    try:
        v = D(str(value).strip().replace(',', '.'))
    except InvalidOperation:
        raise ValueError(f'Поле «{label}» должно содержать число.') from None
    if not v.is_finite() or v < 0 or v > D('999999999') or v.as_tuple().exponent < -6:
        raise ValueError(f'Проверьте поле «{label}». Допустимо от 0 до 999999999 и до 6 знаков после запятой.')
    return v


def calculate(rows, c):
    stats = inspect_rows(rows, c)
    counts = stats['counts']
    if not stats['unique']:
        raise ValueError('Нет корректных номеров.')
    rates = {}
    for name, value in c['rates'].items():
        k = operator(name)
        v = amount(value, name)
        if not k or (k in rates and rates[k] != v):
            raise ValueError('Пустое название или конфликт тарифов для оператора ' + name)
        rates[k] = v
        if k in counts and k != OTHER_OPERATOR.casefold():
            stats['labels'][k] = name.strip()
    missing = {stats['labels'][k]: v for k, v in counts.items() if k not in rates}
    if missing:
        details = ', '.join(f'«{name}» ({count} ном.)' for name, count in missing.items())
        raise ValueError(f'Укажите тарифы для {details}.')
    if (stats['invalid'] or stats['duplicates']) and c.get('exclude_invalid_and_duplicates') is not True:
        raise ValueError(f"Некорректных или пустых номеров {stats['invalid']}, дублей {stats['duplicates']}. "
                         "Подтвердите исключение через exclude_invalid_and_duplicates.")
    n, parts = segments(c)
    lines = [(k, v, rates[k], v*parts*rates[k]) for k, v in sorted(counts.items())]
    base = sum((x[3] for x in lines), D(0))
    fees = {k: amount(c[k], k) for k in FEE_KEYS}
    if fees['discount_percent'] > 100:
        raise ValueError('Скидка не может превышать 100 %.')
    discounted = base * (1 - fees['discount_percent']/100)
    subtotal = discounted + fees['sender_fee'] + fees['commission']
    total = subtotal * (1 + fees['vat_percent']/100)
    result = dict(**stats, length=n, parts=parts, sms=stats['unique']*parts, lines=lines,
                  base=base, total=total, fees=fees, unused=sorted(set(rates)-set(counts)),
                  discount=base-discounted, vat=total-subtotal, limit=c.get('multipart_limit', 67))
    verify(rows, result, rates, c.get('parts', 1))
    return result


def verify(rows, r, rates, manual_parts):
    # Independent per-recipient pass, sharing only normalisation and validated inputs.
    p, o = r['phone_index'], r['operator_index']
    seen, counts = set(), Counter()
    base = D(0)
    parts = manual_parts
    if r['length'] is not None:
        parts = 1 if r['length'] <= 70 else 1 + (r['length']-1)//r['limit']
    for row in rows[1:]:
        num = phone(row[p]) if len(row) > p else None
        if num and num not in seen:
            seen.add(num)
            op = operator(contact_operator(row, o))
            counts[op] += 1
            base += rates[op] * parts
    f = r['fees']
    before_tax = base - base*f['discount_percent']/100 + f['sender_fee'] + f['commission']
    total = before_tax + before_tax*f['vat_percent']/100
    if (base != r['base'] or total != r['total'] or counts != r['counts']
            or len(seen)*parts != r['sms']
            or len(rows)-1 != len(seen)+r['invalid']+r['duplicates']):
        raise RuntimeError('Контрольный расчёт не совпал.')


def money(v):
    return f'{v.quantize(D("0.01"), rounding=ROUND_HALF_UP):,.2f}'.replace(',', ' ').replace('.', ',')


def price(v):
    a, _, b = format(v, 'f').partition('.')
    return a + ',' + b.rstrip('0').ljust(2, '0')


def report(r, path):
    from word_report import document_bytes
    data = document_bytes(r)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)


def main():
    parser = argparse.ArgumentParser()
    for arg in ('contacts', 'config', 'output'):
        parser.add_argument('--'+arg, type=Path, required=True)
    args = parser.parse_args()
    try:
        if args.output.suffix.lower() != '.docx':
            raise ValueError('Укажите выходной файл с расширением .docx')
        cfg = json.loads(args.config.read_text(encoding='utf-8-sig'), parse_float=D)
        r = calculate(read_rows(args.contacts, cfg), cfg)
        report(r, args.output)
        print(f"Записей {r['records']}, номеров {r['unique']}, SMS {r['sms']}, итог {money(r['total'])} ₽. Файл {args.output}")
    except Exception as e:
        print(f'Расчёт остановлен. {e}', file=sys.stderr)
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
