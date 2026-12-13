# JSON Cleaner v1.1

Turn a wall of Elastic/Kibana JSON into an Excel spreadsheet you can actually read.

## [⬇️ Download JSON-Cleaner.zip](https://github.com/TangoPapa90/json-cleaner/releases/latest/download/JSON-Cleaner.zip)

One ZIP with everything you need. Extract it, then follow the [install](#install) steps once.

Sometimes all you have is a raw JSON export of your logs or alerts. JSON Cleaner is a small Python script that pulls out the useful fields and writes them to an `.xlsx` file, with one row per record.

**Before**

```json
{"_source":{"@timestamp":"2026-01-15T14:05:47.000Z","message":"Outbound connection to a rare external address","host":{"name":"ws-example-01"},"source":{"ip":"192.0.2.10"},"destination":{"ip":"203.0.113.50"}, ...
```

**After** (some columns left out)

| @timestamp | message | host.name | source.ip | destination.ip |
| --- | --- | --- | --- | --- |
| 2026-01-15T14:05:47.000Z | Outbound connection to a rare external address | ws-example-01 | 192.0.2.10 | 203.0.113.50 |

The header row is styled and frozen, and every column has a filter.

It runs entirely on your computer. Your logs are never uploaded, and your input file is never changed. See [SECURITY.md](SECURITY.md) for details.

## Install

You need Python 3.9 or newer. [Download the ZIP](https://github.com/TangoPapa90/json-cleaner/releases/latest/download/JSON-Cleaner.zip), right-click it and choose **Extract All**. Then open a terminal in the extracted folder and run this once:

```
python -m pip install -r requirements.txt
```

## Use: drag and drop

1. On Windows, double-click `JSON Cleaner.bat`. Keep it in the same folder as `json_cleaner.py`. On macOS or Linux, run `python3 json_cleaner.py` in a terminal.
2. Drag your JSON log onto the window that opens, then press Enter.
3. The Excel file appears in the same folder as your log.

You can keep dropping files, one at a time. Press Enter on its own to quit. Existing spreadsheets are never replaced: if `alerts.xlsx` is taken, you get `alerts (1).xlsx`.

## Use: command line

```
python json_cleaner.py alerts.json
```

This creates `alerts.xlsx` next to your input file. If that file already exists, the script stops; add `--force` to overwrite it. To choose the output name:

```
python json_cleaner.py alerts.ndjson -o report.xlsx
```

To try it with the made-up logs in this repo:

```
python json_cleaner.py examples/sample_alerts.ndjson
```

## Supported input

- An Elasticsearch search response (`{"hits": {"hits": [...]}}`)
- An object with a `results` list
- A JSON array of records
- NDJSON, with one JSON object per line

Files can be UTF-8 or UTF-16 (what Windows PowerShell's `>` creates).

Fields are found inside `_source`, inside `fields`, or at the top level of a record. Both `"host.name": "x"` and `"host": {"name": "x"}` work.

## Columns

`@timestamp`, `kibana.alert.workflow_status`, `kibana.alert.severity`, `kibana.alert.risk_score`, `message`, `event.category`, `event.action`, `host.name`, `source.ip`, `destination.ip`, `user.name`, `process.name`, `process.executable`, `process.command_line`, `process.parent.name`, `data_stream.namespace`, `kibana.alert.rule.name`

Fields not in this list are left out of the spreadsheet, and listed fields missing from a record are blank. To change the columns, edit `FIELDS` at the top of `json_cleaner.py`, and the matching `widths` list in `convert()`.

## Good to know

- **Formulas:** log text starting with `=`, `+`, `-` or `@` gets a leading `'` so Excel won't run it as a formula.
- **Control characters and broken Unicode** are removed, because Excel files can't store them.
- **Long values** are cut at 32,767 characters, Excel's limit per cell.
- **Numbers** such as risk scores are stored as numbers, so they sort correctly. Everything else is stored as text, including timestamps.
- **Large files:** the whole input is loaded into memory, and one sheet holds about a million records.
- **"No records with the expected fields were found"** usually means the records are nested in a wrapper the script doesn't know, such as `rawResponse` from Kibana's Inspect panel. Copy out the inner object containing `hits` and convert that.

Logs often contain usernames, IP addresses and hostnames. The `.gitignore` keeps `.json`, `.ndjson` and `.xlsx` files out of git so you don't commit them by accident.

## Run the tests

```
python -m pip install pytest
python -m pytest
```

## License

[MIT](LICENSE)
