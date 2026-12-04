import re
import shutil
import subprocess
import tempfile
from pathlib import *

from docxtpl import DocxTemplate

from fuctions import readInfoFromBook, normalize_value, TableHeaderError

NAME_COLUMN = 'ФИО'
BAD_CHARS = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


def safe_name(value):
    """
    Делает из значения ячейки безопасное имя файла.
    :param value: значение ячейки
    :return: имя без расширения
    """
    name = BAD_CHARS.sub('', str(value))
    name = re.sub(r'\s+', ' ', name).strip().rstrip('.')
    return name[:80]


def build_names(contexts):
    """
    Формирует уникальные имена файлов: ФИО, а если его нет - номер строки.
    :param contexts: список словарей по строкам таблицы
    :return: (список имён без расширения, список сообщений об ошибочных именах)
    """
    names = []
    messages = []
    used = {}
    for row_num, context in enumerate(contexts, start=1):
        base = safe_name(context.get(NAME_COLUMN, ''))
        if not base:
            base = f'грамота_{row_num}'
            messages.append(
                f'Строка {row_num + 1}: пустое {NAME_COLUMN}, файл назван {base}'
            )
        used[base] = used.get(base, 0) + 1
        if used[base] > 1:
            base = f'{base}_{used[base]}'
        names.append(base)
    return names, messages


def validate_template(template_path, contexts):
    """
    Сверяет поля шаблона с колонками таблицы.
    :param template_path: путь до шаблона docx
    :param contexts: список словарей по строкам таблицы
    :return: список сообщений об ошибках, пустой список - шаблон совпадает
    """
    template = DocxTemplate(str(template_path))
    fields = {str(name).strip() for name in template.get_undeclared_template_variables()}

    columns = set()
    for context in contexts:
        columns.update(context.keys())

    problems = [f'В шаблоне поле «{f}», а в таблице такой колонки нет.'
                for f in sorted(fields - columns)]

    return problems



def render_documents(template_path, contexts, names, out_dir):
    """
    Рендерит по одному docx на строку таблицы.
    :param template_path: путь до шаблона docx
    :param contexts: список словарей по строкам таблицы
    :param names: имена файлов без расширения
    :param out_dir: папка для результатов
    :return: список путей до созданных docx
    """
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    paths = []
    for name, context in zip(names, contexts):
        doc = DocxTemplate(str(template_path))
        doc.render({key: normalize_value(value) for key, value in context.items()})
        path = out_dir / f'{name}.docx'
        doc.save(str(path))
        paths.append(path)
    return paths


def convert_to_pdf(docx_paths, out_dir):
    """
    Конвертирует весь пакет docx в pdf одним вызовом LibreOffice, затем удаляет docx.
    :param docx_paths: список путей до docx
    :param out_dir: папка, куда складываются pdf
    :return: список путей до созданных pdf
    """
    if not docx_paths:
        return []

    with tempfile.TemporaryDirectory() as tmp_dir:
        result = subprocess.run(
            ['libreoffice', '--headless', '--convert-to', 'pdf', '--outdir', str(tmp_dir)]
            + [str(p) for p in docx_paths],
            capture_output=True,
            text=True,
        )

        pdfs = []
        for path in docx_paths:
            pdf_path = Path(tmp_dir) / f'{path.stem}.pdf'
            if not pdf_path.exists():
                raise RuntimeError(
                    f'Не удалось сконвертировать {path.name} в PDF.\n{result.stderr.strip()}'
                )
            target = Path(out_dir) / pdf_path.name
            shutil.move(str(pdf_path), str(target))
            pdfs.append(target)

    for path in docx_paths:
        path.unlink()
    return pdfs


def ensure_output_dir(out_dir):
    """
    Создаёт папку результатов, если её нет, и спрашивает согласие на перезапись.
    :param out_dir: папка для результатов
    :return: True, если можно писать в папку; False, если пользователь отказался
    """
    out_dir = Path(out_dir)

    if not out_dir.exists():
        out_dir.mkdir(parents=True)
        return True

    files = sorted(path for path in out_dir.iterdir() if path.is_file())
    if not files:
        return True

    print(f'В папке {out_dir.resolve()} уже есть файлы: {len(files)}.')
    for path in files[:10]:
        print(f'  {path.name}')
    if len(files) > 10:
        print(f'  ... и ещё {len(files) - 10}')

    print('При совпадении имён файлы будут перезаписаны, данные потеряются.')
    try:
        answer = input('Продолжить? [д/н]: ').strip().lower()
    except EOFError:
        answer = ''

    if answer in ('д', 'да', 'y', 'yes'):
        return True

    print('Выполнение прервано: запись в существующую папку отменена.')
    print(f'Освободите папку {out_dir.resolve()} или перенесите её файлы '
          f'и запустите скрипт снова.')
    return False


def choose_path(prompt, default_path, suffixes):
    """
    Спрашивает путь до файла: пустой ввод берёт значение по умолчанию.
    :param prompt: текст приглашения
    :param default_path: путь, который подставляется при пустом вводе
    :param suffixes: допустимые расширения файла (строка или кортеж)
    :return: путь до существующего файла
    """
    if isinstance(suffixes, str):
        suffixes = (suffixes,)

    entered = input(f'{prompt} [{default_path}]: ').strip().strip('"\'')

    path = Path(entered) if entered else Path(default_path)

    if not path.is_file():
        raise FileNotFoundError(f'Файл не найден: {path}')
    if path.suffix.lower() not in suffixes:
        raise ValueError(
            f'Файл должен иметь расширение {", ".join(suffixes)}: {path}'
        )

    return path


def choose_table(default_path='test_data/sample.xlsx'):
    """
    Выбирает таблицу с данными.
    :param default_path: таблица, которая подставляется при пустом вводе
    :return: путь до существующей таблицы
    """
    return choose_path(
        'Введите путь до таблицы с данными', default_path, ('.xlsx', '.xls', '.ods')
    )


def choose_template(default_path='test_data/template.docx'):
    """
    Выбирает шаблон docx.
    :param default_path: шаблон, который подставляется при пустом вводе
    :return: путь до существующего docx
    """
    return choose_path('Введите путь до шаблона', default_path, '.docx')


def main():
    """

    """
    try:
        path_xl = choose_table()
        template_path = choose_template()
    except (FileNotFoundError, ValueError) as error:
        print(f'Ошибка: {error}')
        return

    out_dir = Path('output')

    row_messages = []
    try:
        contexts = readInfoFromBook(path_xl, row_messages)
    except TableHeaderError as error:
        print(error)
        return

    for message in row_messages:
        print(message)

    if not contexts:
        print('В таблице нет данных.')
        return

    problems = validate_template(template_path, contexts)
    if problems:
        print('Шаблон не совпадает с таблицей:')
        print('\n'.join(problems))
        return

    names, name_messages = build_names(contexts)
    for message in name_messages:
        print(message)

    if not ensure_output_dir(out_dir):
        return

    docx_paths = render_documents(template_path, contexts, names, out_dir)
    pdfs = convert_to_pdf(docx_paths, out_dir)

    print(f'Готово: {len(pdfs)} PDF в папке {out_dir.resolve()}')


if __name__ == '__main__':
    main()
