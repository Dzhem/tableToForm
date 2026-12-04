import datetime
from pathlib import *
from python_calamine import CalamineWorkbook


class TableHeaderError(Exception):
    """
    Ошибка в заголовках таблицы: пустые или повторяющиеся названия колонок.
    """


def column_letter(index):
    """
    Переводит номер колонки в букву как в Excel: 0 -> A, 25 -> Z, 26 -> AA.
    :param index: номер колонки с нуля
    :return: буква колонки
    """
    letter = ''
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        letter = chr(ord('A') + rem) + letter
    return letter


def header_key(value):
    """
    Нормализует заголовок для сравнения: пробелы по краям убираются.
    :param value: значение ячейки заголовка
    :return: строка для сравнения
    """
    return '' if value is None else str(value).strip()


def validate_headers(keys):
    """
    Проверяет заголовки колонок и возвращает список проблем.
    :param keys: список заголовков из первой строки таблицы
    :return: список сообщений об ошибках, пустой список - заголовки корректны
    """
    problems = []
    seen = {}

    for index, key in enumerate(keys):
        title = header_key(key)
        letter = column_letter(index)

        if not title:
            problems.append(f'Колонка {letter}: пустой заголовок.')
            continue

        if title in seen:
            problems.append(
                f'Колонки {seen[title]} и {letter}: одинаковый заголовок «{title}».'
            )
        else:
            seen[title] = letter

    return problems


def readInfoFromBook(path, messages=None):
    """
    :param path: Путь до файла с данными (xls, xlsx, ods)
    :param messages: список, куда дописываются сообщения о пустых строках
    :return: список словарей, где ключ - название колонки, значение - значение ячейки по строкам
    """
    book = CalamineWorkbook.from_path(str(path))
    sheet = book.get_sheet_by_index(0)
    rows = sheet.to_python()
    if not rows:
        return []

    keys = rows[0]

    problems = validate_headers(keys)
    if problems:
        raise TableHeaderError(
            'Исправьте заголовки таблицы:\n' + '\n'.join(problems)
        )

    info, row_messages = validate_rows(rows[1:], keys)
    if messages is not None:
        messages.extend(row_messages)

    return info


def normalize_value(value):
    """
    Приводит значение ячейки к виду, пригодному для подстановки в шаблон.
    :param value: значение ячейки из таблицы
    :return: строка (пустая, если значения нет)
    """
    if value is None:
        return ""
    if isinstance(value, datetime.datetime):
        if value.time() == datetime.time(0, 0):
            return value.strftime('%d.%m.%Y')
        return value.strftime('%d.%m.%Y %H:%M')
    if isinstance(value, datetime.date):
        return value.strftime('%d.%m.%Y')
    if isinstance(value, datetime.time):
        return value.strftime('%H:%M')
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, float):
        return str(round(value, 2))
    return str(value)


def is_empty_row(row):
    """
    Проверяет, что все ячейки строки пустые или состоят из пробелов.
    :param row: словарь по строке таблицы
    :return: True, если строка пустая
    """
    return all(not normalize_value(value).strip() for value in row.values())


def validate_rows(rows, keys):
    """
    Отбрасывает полностью пустые строки и сообщает о найденных.
    :param rows: список сырых строк таблицы, без заголовка
    :param keys: заголовки колонок
    :return: (список строк с данными, список сообщений)
    """
    data = []
    messages = []

    for row_num, row in enumerate(rows, start=2):
        row_d = {}
        for ind, key in enumerate(keys):
            row_d[header_key(key)] = row[ind] if ind < len(row) else None

        if is_empty_row(row_d):
            messages.append(f'Строка {row_num}: все ячейки пустые, строка пропущена.')
            continue

        extra = len(row) - len(keys)
        if extra > 0:
            messages.append(
                f'Строка {row_num}: {extra} знач. за пределами заголовков, проигнорированы.'
            )

        data.append(row_d)

    return data, messages
