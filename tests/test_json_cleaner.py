"""Tests for JSON Cleaner. Run from the repo root: python -m pytest"""
import json
import subprocess
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

from json_cleaner import FIELDS, convert, dropped_path

ROOT = Path(__file__).parent.parent
SCRIPT = ROOT / 'json_cleaner.py'
EXAMPLE = ROOT / 'examples' / 'sample_alerts.ndjson'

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


@pytest.mark.parametrize('text', ['=1+1', '+1', '-1', '@SUM(1)', ' =1+1', "=cmd|' /C calc'!A0"])
def test_formulas_are_neutralised(text, tmp_path):
    rows = rows_from(json.dumps({'message': text}), tmp_path)
    assert rows[0]['message'] == "'" + text


def test_control_characters_are_removed(tmp_path):
    rows = rows_from(json.dumps({'message': 'a\x00b\x1b[31m'}), tmp_path)
    assert rows[0]['message'] == 'ab[31m'


# These used to produce a workbook that could not be opened.
@pytest.mark.parametrize('bad', ['\ud800', '\ufffe', '\uffff'])
def test_broken_unicode_is_removed(bad, tmp_path):
    rows = rows_from(json.dumps({'message': f'a{bad}b'}), tmp_path)
    assert rows[0]['message'] == 'ab'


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


# Run the script the way a user does and return the finished process.
def run_cli(*args):
    return subprocess.run([sys.executable, str(SCRIPT), *map(str, args)],
                          capture_output=True, text=True)


def test_utf16_input(tmp_path):
    source = tmp_path / 'in.json'
    source.write_text(json.dumps({'message': 'hi'}), encoding='utf-16')
    assert convert(source, tmp_path / 'out.xlsx') == 1


# Bad input must fail with a short message, no traceback and no output file.
@pytest.mark.parametrize('data', [
    b'', b'42', b'not json', b'{"message": "\xff"}', b'{"unknown": 1}',
    b'{"message": ' + b'9' * 5000 + b'}',
    b'[' * 200000 + b']' * 200000,
], ids=['empty', 'scalar', 'not-json', 'bad-utf8', 'no-known-fields', 'huge-number', 'deep-nesting'])
def test_bad_input_fails_cleanly(data, tmp_path):
    source, output = tmp_path / 'in.json', tmp_path / 'out.xlsx'
    source.write_bytes(data)
    result = run_cli(source, '-o', output)
    assert result.returncode == 1
    assert result.stderr.startswith('Error: ')
    assert 'Traceback' not in result.stderr
    assert not output.exists()


def test_existing_output_needs_force(tmp_path):
    output = tmp_path / 'out.xlsx'
    output.write_text('keep me')
    assert run_cli(EXAMPLE, '-o', output).returncode != 0
    assert output.read_text() == 'keep me'
    assert run_cli(EXAMPLE, '-o', output, '--force').returncode == 0
    assert output.read_bytes().startswith(b'PK')


def test_output_must_be_xlsx(tmp_path):
    output = tmp_path / 'out.txt'
    assert run_cli(EXAMPLE, '-o', output).returncode != 0
    assert not output.exists()


# Python's audit hook reports every socket or program launch, including those
# made by libraries, so this fails if anything ever tries to leave the machine.
def test_no_network_or_other_programs(tmp_path):
    code = """
import runpy, sys
def block(event, args):
    if event.startswith(('socket.', 'subprocess.', 'os.system', 'os.exec', 'os.spawn', 'os.startfile')):
        raise SystemExit('blocked: ' + event)
sys.addaudithook(block)
sys.argv = sys.argv[1:]
runpy.run_path(sys.argv[0], run_name='__main__')
"""
    result = subprocess.run([sys.executable, '-c', code, str(SCRIPT), str(EXAMPLE),
                             '-o', str(tmp_path / 'out.xlsx')], capture_output=True, text=True)
    assert result.returncode == 0, result.stderr


# Each terminal formats a dropped file's path differently.
@pytest.mark.parametrize('text, windows, expected', [
    (r'C:\logs\a.json', True, r'C:\logs\a.json'),
    (r'"C:\My Logs\a.json" ', True, r'C:\My Logs\a.json'),
    (r"& 'C:\My Logs\a.json'", True, r'C:\My Logs\a.json'),
    (r'/tmp/My\ Logs/a.json ', False, '/tmp/My Logs/a.json'),
    ("'/tmp/My Logs/a.json'", False, '/tmp/My Logs/a.json'),
])
def test_dropped_path(text, windows, expected):
    assert dropped_path(text, windows) == Path(expected)


# One session: a missing file, a bad file, then the same good file twice.
def test_drag_and_drop_session(tmp_path):
    folder = tmp_path / 'My Logs'
    folder.mkdir()
    good, bad = folder / 'alerts.json', folder / 'bad.json'
    good.write_text(json.dumps([NESTED, FLAT]), encoding='utf-8')
    bad.write_text('not json', encoding='utf-8')
    drops = [folder / 'missing.json', bad, good, good]
    typed = ''.join(f'"{path}"\n' for path in drops) + '\n'
    result = subprocess.run([sys.executable, str(SCRIPT)], input=typed,
                            capture_output=True, text=True)
    assert result.returncode == 0, result.stderr
    assert 'File not found' in result.stdout
    assert 'Error: Invalid JSON' in result.stdout
    assert result.stdout.count('Saved 2 records') == 2
    assert sorted(p.name for p in folder.glob('*.xlsx')) == ['alerts (1).xlsx', 'alerts.xlsx']


# Scores must be numbers, or Excel would sort 100 before 47.
@pytest.mark.parametrize('score, expected', [
    (47, 47), ([47], 47), (0, 0), (10**20, str(10**20)), (float('nan'), 'nan'),
])
def test_numbers_stay_numbers(score, expected, tmp_path):
    rows = rows_from(json.dumps({'kibana.alert.risk_score': score}), tmp_path)
    assert rows[0]['kibana.alert.risk_score'] == expected


def test_every_column_has_a_width(tmp_path):
    convert(EXAMPLE, tmp_path / 'out.xlsx')
    sheet = load_workbook(tmp_path / 'out.xlsx').active
    assert len(sheet.column_dimensions) == len(FIELDS)


def test_triage_columns(tmp_path):
    first = rows_from(EXAMPLE.read_text(encoding='utf-8'), tmp_path)[0]
    assert first['kibana.alert.severity'] == 'high'
    assert first['kibana.alert.risk_score'] == 73
    assert first['process.command_line'].startswith('powershell.exe')
    assert first['process.parent.name'] == 'WINWORD.EXE'
