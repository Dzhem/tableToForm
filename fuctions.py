from pathlib import *
from python_calamine import CalamineWorkbook


def readInfoFromBook(path):
    """
    :param path: Путь до файла с данными (xls, xlsx, ods)
    :return: список словарей, где ключ - название колонки, значение - значение ячейки по строкам
    """
    book = CalamineWorkbook.from_path(str(path))
    sheet = book.get_sheet_by_index(0)
    rows = sheet.to_python()
    if not rows:
        return []

    keys = rows[0]

    info = []
    for row in rows[1:]:
        row_d = {}
        for ind, key in enumerate(keys):
            row_d[str(key)] = row[ind] if ind < len(row) else None
        info.append(row_d)

    return info


def normalize_value(value):
    """
    Приводит значение ячейки к виду, пригодному для подстановки в шаблон.
    :param value: значение ячейки из таблицы
    :return: строка (пустая, если значения нет)
    """
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, float):
        return str(round(value, 2))
    return str(value)
