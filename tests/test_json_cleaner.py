"""Tests for JSON Cleaner. Run from the repo root: python -m pytest"""
import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from json_cleaner import FIELDS, convert

EXAMPLE = Path(__file__).parent.parent / 'examples' / 'sample_alerts.ndjson'

NESTED = {'_source': {'message': 'first', 'host': {'name': 'host-a'}}}
FLAT = {'fields': {'message': ['second'], 'host.name': ['host-b']}}


# Write text to a file, convert it, and return the rows as {field: value} dicts.
def rows_from(text, tmp_path):
    source, output = tmp_path / 'in.json', tmp_path / 'out.xlsx'
    source.write_text(text, encoding='utf-8')
    count = convert(source, output)
    header, *rows = load_workbook(output).active.iter_rows(values_only=True)
    assert list(header) == FIELDS
    assert len(rows) == count
    return [dict(zip(header, row)) for row in rows]


# Every supported file layout should produce the same two rows.
@pytest.mark.parametrize('text', [
    json.dumps({'hits': {'hits': [NESTED, FLAT]}}),
    json.dumps({'results': [NESTED, FLAT]}),
    json.dumps([NESTED, FLAT]),
    json.dumps(NESTED) + '\n' + json.dumps(FLAT) + '\n',
], ids=['search-response', 'results', 'array', 'ndjson'])
def test_supported_layouts(text, tmp_path):
    rows = rows_from(text, tmp_path)
    assert [(r['message'], r['host.name']) for r in rows] == [
        ('first', 'host-a'), ('second', 'host-b'),
    ]


def test_multiple_values_are_joined(tmp_path):
    rows = rows_from(json.dumps({'source.ip': ['192.0.2.1', '192.0.2.2']}), tmp_path)
    assert rows[0]['source.ip'] == '192.0.2.1, 192.0.2.2'


def test_formulas_are_neutralised(tmp_path):
    rows = rows_from(json.dumps({'message': '=1+1'}), tmp_path)
    assert rows[0]['message'] == "'=1+1"


def test_control_characters_are_removed(tmp_path):
    rows = rows_from(json.dumps({'message': 'a\x00b\x1b[31m'}), tmp_path)
    assert rows[0]['message'] == 'ab[31m'


# U+2028 counts as a line break to str.splitlines() but is valid inside JSON.
def test_unicode_line_separator_does_not_split_records(tmp_path):
    line = json.dumps({'message': 'a\u2028b'}, ensure_ascii=False)
    rows = rows_from(line + '\n' + line, tmp_path)
    assert [r['message'] for r in rows] == ['a\u2028b', 'a\u2028b']


def test_invalid_json_reports_the_line(tmp_path):
    with pytest.raises(ValueError, match='line 2'):
        rows_from('{"message": "ok"}\nnot json', tmp_path)


def test_bundled_example(tmp_path):
    rows = rows_from(EXAMPLE.read_text(encoding='utf-8'), tmp_path)
    assert len(rows) == 3
