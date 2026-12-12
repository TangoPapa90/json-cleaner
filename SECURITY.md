# Security

## What the script does

- **Runs locally.** It makes no network connections and starts no other programs. A test checks this. The only step that uses the internet is installing the dependencies with `pip`.
- **Writes one spreadsheet per log.** Your input file is never changed, and an existing spreadsheet is only replaced if you pass `--force` on the command line. While saving, the Excel library briefly uses a temporary file on your computer.
- **Treats log content as untrusted.** Attackers can control text that ends up in logs. Values that look like formulas are stored as plain text, and nothing in a log is ever run as code.
- **Pins its dependencies.** `requirements.txt` lists exact versions and hashes, so `pip` refuses a package that has been swapped or altered.

## What it does not do

- It does not remove or mask sensitive data. The spreadsheet is as sensitive as the logs it came from, so store and share it the same way.
- It does not limit file size. A very large file can use up your computer's memory.

## Getting a genuine copy

Download only from this repository. The MIT license lets anyone publish their own modified copy, and those copies are not checked by this project.

## Reporting a problem

Open an issue on this repository. Do not include real log data.
