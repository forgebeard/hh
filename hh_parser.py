import argparse
import os
import re
import html
import time
from pathlib import Path

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation

URL = 'https://api.hh.ru/vacancies'
OUTPUT = Path('vacancies.xlsx')
QUERIES = ['DevOps', 'SRE', 'Platform Engineer', 'Infrastructure Engineer',
           'Linux Engineer', 'инженер инфраструктуры', 'инженер автоматизации инфраструктуры']
HEADERS = ['ID', 'ID компании', 'Компания', 'Вакансия', 'Город', 'Формат',
           'Зарплата от', 'Зарплата до', 'Валюта', 'Налоги', 'Опыт',
           'Опубликована', 'Требования', 'Обязанности', 'Ссылка', 'Запросы',
           'Последнее обнаружение', 'Ранг', 'Статус', 'Комментарий']


def clean(value):
    return html.unescape(re.sub(r'<[^>]+>', '', value or ''))


def safe(value):
    # Prevent spreadsheet formula injection from external text.
    return "'" + value if isinstance(value, str) and value.startswith(('=', '+', '-', '@')) else value


def api_error(response):
    message = f'HH отклонил запрос (HTTP {response.status_code})'
    try:
        data = response.json()
    except ValueError:
        return message + ': ответ не в формате JSON.'
    if not isinstance(data, dict):
        return message
    details = []
    errors = data.get('errors')
    if isinstance(errors, list):
        for error in errors:
            if isinstance(error, dict):
                parts = [str(error[key])[:200] for key in ('type', 'value')
                         if isinstance(error.get(key), (str, int))]
                if parts:
                    details.append(': '.join(parts))
    if details:
        message += '; ' + '; '.join(details)
    request_id = data.get('request_id')
    if isinstance(request_id, str):
        message += '; request_id=' + request_id[:200]
    return message


def fetch(session, query, page, per_page=100):
    params = {'text': query, 'search_field': 'name', 'area': 113,
              'per_page': per_page, 'page': page, 'order_by': 'publication_time',
              'host': 'hh.ru'}
    for attempt in range(4):
        try:
            response = session.get(URL, params=params, timeout=30)
        except (requests.ConnectionError, requests.Timeout):
            if attempt == 3:
                raise
            time.sleep(2 ** attempt)
            continue
        if response.status_code in (401, 403):
            raise RuntimeError(api_error(response) + '. Проверьте токен и доступ к API. Запросы остановлены.')
        if response.status_code == 429 or response.status_code >= 500:
            if attempt == 3:
                raise RuntimeError(api_error(response))
            delay = response.headers.get('Retry-After', '')
            time.sleep(max(2 ** attempt, int(delay) if delay.isdigit() else 0))
            continue
        if response.status_code >= 400:
            raise RuntimeError(api_error(response))
        response.raise_for_status()
        return response.json()


def collect(session, found):
    for query in QUERIES:
        page = 0
        while page < 20:
            data = fetch(session, query, page)
            if page == 0:
                print(f'{query}: найдено {data["found"]}')
                if data['found'] > 2000:
                    print('  Внимание: выдача ограничена 2000 результатами.')
            for item in data['items']:
                key = str(item['id'])
                if key not in found:
                    found[key] = (item, set())
                found[key][1].add(query)
            page += 1
            if page >= data['pages'] or not data['items']:
                break
            time.sleep(0.5)
        time.sleep(0.5)


def make_row(item, queries, previous):
    salary = item.get('salary') or {}
    employer = item.get('employer') or {}
    snippet = item.get('snippet') or {}
    formats = item.get('work_format') or []
    if isinstance(formats, dict):
        formats = [formats]
    work_format = ', '.join(f.get('name', '') for f in formats)
    work_format = work_format or (item.get('schedule') or {}).get('name', '')
    gross = salary.get('gross')
    return [str(item['id']), employer.get('id'), employer.get('name'), item.get('name'),
            (item.get('area') or {}).get('name'), work_format, salary.get('from'),
            salary.get('to'), salary.get('currency'),
            'До налога' if gross is True else 'На руки' if gross is False else '',
            (item.get('experience') or {}).get('name'), item.get('published_at'),
            clean(snippet.get('requirement')), clean(snippet.get('responsibility')),
            item.get('alternate_url'), ', '.join(sorted(queries)),
            time.strftime('%Y-%m-%d %H:%M:%S'), previous.get('Ранг') or 'U',
            previous.get('Статус') or 'Не просмотрена', previous.get('Комментарий') or '']


def save(found):
    old = {}
    if OUTPUT.exists():
        book = load_workbook(OUTPUT)
        sheet = book['Вакансии']
        rows = sheet.values
        headers = next(rows)
        old = {str(row[0]): dict(zip(headers, row)) for row in rows if row[0]}
        book.close()
    merged = {key: [row.get(h) for h in HEADERS] for key, row in old.items()}
    for key, (item, queries) in found.items():
        merged[key] = make_row(item, queries, old.get(key, {}))
    book = Workbook()
    sheet = book.active
    sheet.title = 'Вакансии'
    sheet.append(HEADERS)
    for row in sorted(merged.values(), key=lambda r: r[11] or '', reverse=True):
        sheet.append([safe(v) for v in row])
        cell = sheet.cell(sheet.max_row, 15)
        if isinstance(cell.value, str) and cell.value.startswith('https://hh.ru/vacancy/'):
            cell.hyperlink = cell.value
            cell.style = 'Hyperlink'
    sheet.freeze_panes = 'E2'
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='25445C')
        cell.alignment = Alignment(wrap_text=True)
    widths = [15, 15, 30, 40, 20, 23, 16, 16, 12, 15, 22, 28, 65, 65, 48, 32, 25, 12, 23, 45]
    for i, width in enumerate(widths, 1):
        sheet.column_dimensions[sheet.cell(1, i).column_letter].width = width
    for column, options in [('R', 'S,A,B,C,D,U'), ('S', 'Не просмотрена,Отклик,Собеседование,Отказ,Оффер,Не подходит')]:
        dv = DataValidation(type='list', formula1='"' + options + '"', allow_blank=True)
        dv.showErrorMessage = True
        sheet.add_data_validation(dv)
        dv.add(f'{column}2:{column}1048576')
    tmp = OUTPUT.with_suffix('.tmp.xlsx')
    book.save(tmp)
    tmp.replace(OUTPUT)
    print(f'Получено уникальных: {len(found)}. Всего в таблице: {len(merged)}. Файл: {OUTPUT}')


def check_api(session):
    data = fetch(session, 'DevOps', 0, per_page=5)
    print(f'API ответил успешно. Найдено: {data["found"]}. Получено: {len(data["items"])}')
    for item in data['items']:
        print(f'  {item["id"]}: {item["name"]}')


def main():
    parser = argparse.ArgumentParser(description='Сбор вакансий HH.ru')
    parser.add_argument('--check', action='store_true', help='Проверить API без записи Excel')
    args = parser.parse_args()
    contact = os.getenv('HH_CONTACT')
    if not contact:
        raise SystemExit('Укажите контактную почту в переменной HH_CONTACT.')
    token = os.getenv('HH_TOKEN')
    if not token and not args.check:
        raise SystemExit('Для массового сбора укажите HH_TOKEN. Для пробного запроса используйте --check.')
    if not token:
        print('Тест без токена: успешный запрос не подтверждает доступ к массовому сбору.')
    found = {}
    error = None
    with requests.Session() as session:
        session.headers.update({'HH-User-Agent': f'PersonalVacancyCollector/1.0 ({contact})', 'User-Agent': f'PersonalVacancyCollector/1.0 ({contact})'})
        if token:
            session.headers['Authorization'] = f'Bearer {token}'
        try:
            if args.check:
                check_api(session)
                return
            collect(session, found)
        except (requests.RequestException, RuntimeError) as exc:
            error = str(exc)
    if found:
        save(found)
    if error:
        raise SystemExit(f'Сбор не завершён: {error}')
    if not found:
        print('Вакансии не найдены. Существующий файл не изменён.')


if __name__ == '__main__':
    main()
