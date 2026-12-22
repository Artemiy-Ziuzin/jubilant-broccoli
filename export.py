"""Create a private Excel research log from a TSV journal and an optional domain list.

Run `python3 export.py journal.tsv log.xlsx --known domains.txt` with openpyxl
installed. Use tab-separated fields in the order given by HEADERS, without a
header. Each record has up to three HTTPS sources, the product first. The first
field selects the worksheet. Reserve «Обновления» for known sites.
"""

import argparse
import csv
from pathlib import Path
from urllib.parse import urlsplit

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


HEADERS = ('Раздел', 'Сервис', 'Предложение', 'Модель', 'Вход и условия',
           'Вывод / что проверить', 'Как нашли', 'Дата', 'Сайт', 'Условия', 'Детали')
WIDTHS = (22, 31, 32, 34, 47, 25, 15, 17, 17, 17)


def domain(url):
    parsed = urlsplit(url)
    if parsed.scheme != 'https' or not parsed.hostname:
        raise ValueError(f'Expected an HTTPS source: {url}')
    return parsed.hostname.removeprefix('www.')


def overlaps(host, hosts):
    return any(host == other or host.endswith('.' + other) or other.endswith('.' + host)
               for other in hosts)


def export(rows, known, output):
    book = Workbook()
    book.remove(book.active)
    seen = set()
    brands = set()
    for number, row in enumerate(rows, 1):
        if not row:
            continue
        if not 9 <= len(row) <= len(HEADERS) or not all(field.strip() for field in row[:9]):
            raise ValueError(f'Incomplete or malformed row {number}')
        section, brand = row[:2]
        host = domain(row[8])
        if overlaps(host, seen) or brand.casefold() in brands:
            raise ValueError(f'Duplicate on row {number}: {brand}')
        if overlaps(host, known) and section != 'Обновления':
            raise ValueError(f'Already in archive: {brand}')
        seen.add(host)
        brands.add(brand.casefold())
        if section not in book.sheetnames:
            sheet = book.create_sheet(section)
            sheet.append(HEADERS[1:])
            sheet.freeze_panes = 'B2'
            sheet.sheet_view.showGridLines = False
            sheet.row_dimensions[1].height = 30
            for cell, width in zip(sheet[1], WIDTHS):
                sheet.column_dimensions[cell.column_letter].width = width
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='18394F')
                cell.alignment = Alignment(vertical='center', indent=1)
        sheet = book[section]
        sheet.append(row[1:])
        sheet.row_dimensions[sheet.max_row].height = 91
        for cell in sheet[sheet.max_row]:
            cell.data_type = 's'
            cell.alignment = Alignment(wrap_text=True, vertical='center', indent=1)
            if cell.row % 2 == 0:
                cell.fill = PatternFill('solid', fgColor='EFF6F8')
            if cell.column == 1:
                cell.font = Font(bold=True, color='174861')
            if cell.column >= 8 and cell.value:
                domain(cell.value)
                cell.hyperlink = cell.value
                cell.value = HEADERS[cell.column] + ' ↗'
                cell.font = Font(color='006E7A', underline='single')
    if not book.sheetnames:
        raise ValueError('Empty journal')
    for sheet in book:
        sheet.auto_filter.ref = sheet.dimensions
    book.save(output)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('journal', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--known', type=Path)
    args = parser.parse_args()
    archive = set()
    if args.known:
        archive = {line.strip().lower().removeprefix('www.')
                   for line in args.known.read_text(encoding='utf-8').splitlines() if line.strip()}
    with args.journal.open(encoding='utf-8', newline='') as journal:
        export(csv.reader(journal, delimiter='\t'), archive, args.output)
