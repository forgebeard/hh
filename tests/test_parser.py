import contextlib
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

import requests
from openpyxl import load_workbook

import hh_parser as hh


def item(id='1', name='DevOps'):
    return {'id': id, 'name': name, 'published_at': '2026-01-01T00:00:00+0300',
            'alternate_url': f'https://hh.ru/vacancy/{id}', 'salary': None}


def response(status=200, data=None, headers=None):
    r = Mock()
    r.status_code = status
    r.headers = headers or {}
    r.json.return_value = data
    if status >= 400:
        r.raise_for_status.side_effect = requests.HTTPError(str(status))
    return r


class ParserTests(unittest.TestCase):
    def test_check_one_page(self):
        session = Mock()
        session.get.return_value = response(data={'found': 10, 'items': [item()]})
        with contextlib.redirect_stdout(io.StringIO()) as out:
            hh.check_api(session)
        self.assertIn('Найдено: 10', out.getvalue())
        session.get.assert_called_once_with(hh.URL, params={
            'text': 'DevOps', 'search_field': 'name', 'area': 113, 'per_page': 5,
            'page': 0, 'order_by': 'publication_time', 'host': 'hh.ru'}, timeout=30)

    @patch('hh_parser.time.sleep')
    def test_retry_network_and_http(self, sleep):
        session = Mock()
        session.get.side_effect = [requests.Timeout(), response(429, headers={'Retry-After': '3'}),
                                   response(503), response(data={'items': []})]
        self.assertEqual(hh.fetch(session, 'DevOps', 0), {'items': []})
        self.assertEqual(session.get.call_count, 4)
        self.assertEqual([c.args[0] for c in sleep.call_args_list], [1, 3, 4])

    @patch('hh_parser.time.sleep')
    def test_network_retry_exhausted(self, sleep):
        session = Mock()
        session.get.side_effect = requests.ConnectionError('offline')
        with self.assertRaises(requests.ConnectionError):
            hh.fetch(session, 'DevOps', 0)
        self.assertEqual(session.get.call_count, 4)
        self.assertEqual(sleep.call_count, 3)

    def test_bad_request_diagnostic(self):
        session = Mock()
        session.get.return_value = response(400, data={
            'errors': [{'type': 'bad_argument', 'value': 'area'}],
            'request_id': 'test-id', 'captcha_url': 'not-for-logs'})
        with self.assertRaisesRegex(RuntimeError, 'HTTP 400.*bad_argument: area.*request_id=test-id') as ctx:
            hh.fetch(session, 'DevOps', 0)
        self.assertNotIn('not-for-logs', str(ctx.exception))
        self.assertEqual(session.get.call_count, 1)

    def test_non_json_error(self):
        session = Mock()
        r = response(400)
        r.json.side_effect = ValueError('not JSON')
        session.get.return_value = r
        with self.assertRaisesRegex(RuntimeError, 'HTTP 400.*не в формате JSON'):
            hh.fetch(session, 'DevOps', 0)
        self.assertEqual(session.get.call_count, 1)

    def test_auth_failure_stops(self):
        for status in (401, 403):
            with self.subTest(status=status):
                session = Mock()
                session.get.return_value = response(status)
                with self.assertRaisesRegex(RuntimeError, str(status)):
                    hh.fetch(session, 'DevOps', 0)
                self.assertEqual(session.get.call_count, 1)

    @patch('hh_parser.time.sleep')
    @patch('hh_parser.QUERIES', ['DevOps', 'SRE'])
    @patch('hh_parser.fetch')
    def test_pagination_and_dedup(self, fetch, sleep):
        fetch.side_effect = [
            {'found': 2, 'pages': 2, 'items': [item()]},
            {'found': 2, 'pages': 2, 'items': [item('2')]},
            {'found': 1, 'pages': 1, 'items': [item()]},
        ]
        found = {}
        with contextlib.redirect_stdout(io.StringIO()):
            hh.collect(Mock(), found)
        self.assertEqual(set(found), {'1', '2'})
        self.assertEqual(found['1'][1], {'DevOps', 'SRE'})
        self.assertEqual([c.args[1:] for c in fetch.call_args_list],
                         [('DevOps', 0), ('DevOps', 1), ('SRE', 0)])

    def test_excel_roundtrip(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'vacancies.xlsx'
            with patch('hh_parser.OUTPUT', path), contextlib.redirect_stdout(io.StringIO()):
                hh.save({'1': (item(), {'DevOps'}), '2': (item('2'), {'SRE'})})
                book = load_workbook(path)
                sheet = book['Вакансии']
                sheet['R2'], sheet['S2'], sheet['T2'] = 'A', 'Отклик', 'Сохранить'
                book.save(path)
                book.close()
                hh.save({'1': (item(name='=1+1'), {'DevOps', 'SRE'})})
                book = load_workbook(path)
                sheet = book['Вакансии']
                self.assertEqual(sheet.max_row, 3)
                self.assertEqual(sheet['A2'].value, '1')
                self.assertEqual(sheet['D2'].value, "'=1+1")
                self.assertEqual(sheet['D2'].data_type, 's')
                self.assertIsNone(sheet['G2'].value)
                self.assertEqual([sheet[f'{c}2'].value for c in 'RST'], ['A', 'Отклик', 'Сохранить'])
                self.assertEqual(sheet['A3'].value, '2')
                self.assertEqual(sheet['O2'].hyperlink.target, 'https://hh.ru/vacancy/1')
                book.close()
                self.assertFalse(path.with_suffix('.tmp.xlsx').exists())


if __name__ == '__main__':
    unittest.main()
