#!/usr/bin/env python
"""JSON Cleaner: convert Kibana/Elastic JSON or NDJSON into a filterable Excel workbook.

Drag and drop: run this file with no arguments, then drop a log onto its window.
Command line:  python json_cleaner.py alerts.json [-o alerts.xlsx]
Install first: python -m pip install -r requirements.txt
"""
import argparse
import codecs
import json
import re
import shlex
import sys
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    print('JSON Cleaner needs openpyxl. Open a terminal and run:')
    print(f'    python -m pip install -r "{Path(__file__).with_name("requirements.txt")}"')
    print(f'(This window is using {sys.executable})')
    # Keep a double-clicked window open long enough to read the message.
    if len(sys.argv) == 1:
        try:
            input('Press Enter to close.')
        except EOFError:
            pass
    sys.exit(1)

__version__ = '1.1'

# Characters an Excel file cannot store: control characters, plus broken Unicode
# (lone surrogates, U+FFFE, U+FFFF) that would leave the workbook unreadable.
UNSTORABLE = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]')

# Columns written to the spreadsheet, in order. If you add or remove one,
# update the matching entry in `widths` inside convert().
FIELDS = [
    '@timestamp', 'kibana.alert.workflow_status', 'kibana.alert.severity',
    'kibana.alert.risk_score', 'message', 'event.category', 'event.action',
    'host.name', 'source.ip', 'destination.ip', 'user.name',
    'process.name', 'process.executable', 'process.command_line',
    'process.parent.name', 'data_stream.namespace', 'kibana.alert.rule.name',
]

# Walk the parsed JSON and yield one record per log entry, unwrapping the
# containers Elastic uses (search responses, result lists, plain arrays).
def records_from(data):
    if isinstance(data, list):
        for item in data:
            yield from records_from(item)
    elif isinstance(data, dict):
        if isinstance(data.get('hits'), dict) and isinstance(data['hits'].get('hits'), list):
            yield from records_from(data['hits']['hits'])
        elif isinstance(data.get('results'), list):
            yield from records_from(data['results'])
        else:
            yield data

# Read the input file and yield its records. Tries the whole file as one JSON
# document first, then falls back to NDJSON (one JSON object per line).
def load_records(path):
    raw = path.read_bytes()
    # Windows PowerShell's `>` saves UTF-16, which starts with a byte-order mark.
    is_utf16 = raw.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE))
    text = raw.decode('utf-16' if is_utf16 else 'utf-8-sig')
    try:
        yield from records_from(json.loads(text))
    except json.JSONDecodeError:
        # Not splitlines(): it also breaks on characters like U+2028, which are
        # legal inside a JSON string and would cut a record in half.
        for line_num, line in enumerate(text.split('\n'), 1):
            if line.strip():
                try:
                    yield from records_from(json.loads(line))
                except json.JSONDecodeError as exc:
                    raise ValueError(f'Invalid JSON on line {line_num}: {exc}') from exc

# Find a dotted field such as 'host.name', whether it is stored as a flat key
# ({'host.name': ...}) or as nested objects ({'host': {'name': ...}}).
def lookup(record, field):
    # Elasticsearch hits commonly store values in _source or fields.
    sources = [record.get('_source', {}), record.get('fields', {}), record]
    for source in sources:
        if not isinstance(source, dict):
            continue
        if field in source:
            return source[field]
        node = source
        for part in field.split('.'):
            if not isinstance(node, dict) or part not in node:
                break
            node = node[part]
        else:
            return node
    return None

# Turn any JSON value into something safe to put in an Excel cell.
def cell_value(value):
    # Kibana often wraps a single value in a list, such as [47].
    if isinstance(value, list) and len(value) == 1 and not isinstance(value[0], (dict, list)):
        value = value[0]
    # Keep numbers as numbers so risk scores sort correctly. Excel is only exact
    # to 15 digits, so anything longer is stored as text below.
    if isinstance(value, (int, float)) and not isinstance(value, bool) and abs(value) < 10**15:
        return value
    if value is None:
        return ''
    if isinstance(value, list):
        value = ', '.join(str(v) if not isinstance(v, (dict, list)) else json.dumps(v, ensure_ascii=False) for v in value)
    elif isinstance(value, dict):
        value = json.dumps(value, ensure_ascii=False)
    else:
        value = str(value)
    value = UNSTORABLE.sub('', value)
    # Prevent Excel formula injection from untrusted log content.
    # Leading whitespace is ignored because it can hide a formula.
    if value.startswith(('\t', '\r', '\n')) or value.lstrip().startswith(('=', '+', '-', '@')):
        value = "'" + value
    # 32,767 characters is Excel's limit for a single cell.
    return value[:32767]

# Build the workbook: one row per record, a styled header, filters and a frozen
# top row. Returns the number of records written.
def convert(input_path, output_path):
    wb = Workbook(write_only=False)
    ws = wb.active
    ws.title = 'Security Alerts'
    ws.append(FIELDS)
    count = 0
    found_data = False
    for record in load_records(input_path):
        row = [cell_value(lookup(record, field)) for field in FIELDS]
        found_data = found_data or any(value != '' for value in row)
        ws.append(row)
        count += 1
        # Excel's sheet limit is 1,048,576 rows, including the header.
        if count >= 1048575:
            raise ValueError('Excel row limit reached; split input into smaller files.')
    # Stop here rather than save a blank sheet that looks like "no alerts".
    if not found_data:
        raise ValueError('No records with the expected fields were found.')
    for cell in ws[1]:
        cell.fill = PatternFill('solid', fgColor='17365D')
        cell.font = Font(bold=True, color='FFFFFF')
        cell.alignment = Alignment(wrap_text=True, vertical='center')
    ws.row_dimensions[1].height = 34
    widths = [24, 30, 24, 26, 65, 24, 28, 28, 20, 20, 26, 26, 52, 65, 26, 28, 48]
    for index, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(index)].width = width
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(len(FIELDS))}{count + 1}'
    ws.sheet_view.showGridLines = False
    wb.save(output_path)
    return count

# Turn an exception from convert() into a short message for the user.
def error_message(exc):
    if isinstance(exc, RecursionError):
        return 'Error: the JSON is nested too deeply to read.'
    return f'Error: {exc}'

# Terminals "type" the path of a dropped file, quoting it in different ways.
# Return the plain path.
def dropped_path(text, windows=sys.platform == 'win32'):
    text = text.strip()
    if windows:
        # PowerShell-style drops look like: & 'C:\My Logs\alerts.json'
        return Path(text.removeprefix('& ').strip('"\''))
    # macOS and Linux escape spaces with backslashes, which shlex understands.
    try:
        parts = shlex.split(text)
    except ValueError:
        parts = []
    return Path(parts[0] if len(parts) == 1 else text)

# Pick a name next to the log that is not taken: alerts.xlsx, alerts (1).xlsx, ...
def free_output_path(source):
    output = source.with_suffix('.xlsx')
    number = 1
    while output.exists():
        output = source.with_name(f'{source.stem} ({number}).xlsx')
        number += 1
    return output

# Drag-and-drop mode: convert one dropped file after another until the user
# presses Enter on an empty line. Errors are shown without closing the window.
def drag_and_drop():
    print('JSON Cleaner')
    print('Drag a .json or .ndjson log onto this window, then press Enter.')
    print('To quit, press Enter on its own.')
    while True:
        try:
            text = input('\nLog file: ')
        except (EOFError, KeyboardInterrupt):
            return
        if not text.strip():
            return
        try:
            source = dropped_path(text)
            if not source.is_file():
                print(f'File not found: {source}')
                continue
            output = free_output_path(source)
            count = convert(source, output)
            print(f'Saved {count} records to {output}')
        except (ValueError, OSError, RecursionError) as exc:
            print(error_message(exc))

# Command-line entry point. With no arguments, start drag-and-drop mode.
def main():
    if len(sys.argv) == 1:
        drag_and_drop()
        return
    parser = argparse.ArgumentParser(description='Clean JSON/NDJSON security alerts into Excel columns.')
    parser.add_argument('input', type=Path, help='Input .json or .ndjson file')
    parser.add_argument('-o', '--output', type=Path, help='Output .xlsx file')
    parser.add_argument('--version', action='version', version=f'JSON Cleaner {__version__}')
    parser.add_argument('-f', '--force', action='store_true', help='Overwrite the output file if it exists')
    args = parser.parse_args()
    if not args.input.is_file():
        parser.error(f'File not found: {args.input}')
    output = args.output or args.input.with_suffix('.xlsx')
    if output.resolve() == args.input.resolve():
        parser.error('Output must differ from input')
    if output.suffix.lower() != '.xlsx':
        parser.error('Output file name must end in .xlsx')
    if output.exists() and not args.force:
        parser.error(f'{output} already exists. Use --force to overwrite it.')
    # Bad input should give a short message, not a Python traceback.
    try:
        count = convert(args.input, output)
    except (ValueError, OSError, RecursionError) as exc:
        parser.exit(1, error_message(exc) + '\n')
    print(f'Saved {count} records to {output}')

if __name__ == '__main__':
    main()
