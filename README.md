# CSV Dedupe Lite (free) by JH Labs

A tiny, free tool to remove duplicate rows from a CSV and get a quick health report. Python 3.9+, no installs, works offline.

```
python3 csv_dedupe_lite.py dedupe contacts.csv
python3 csv_dedupe_lite.py dedupe contacts.csv --key email -i -o contacts_clean.csv
python3 csv_dedupe_lite.py profile contacts.csv
```

- `dedupe`: whole-row or `--key col1,col2`; `--keep first|last`; `-i` ignore case; `-s` ignore spaces. Your original file is never changed.
- `profile`: rows, columns, blanks, unique counts, sample values, duplicate counts.
- Auto-detects delimiter (comma, semicolon, tab, pipe) and encoding (UTF-8, BOM, cp1252, latin-1).
- Need Python? Download from https://www.python.org/downloads/ (Windows: tick "Add python.exe to PATH", and type `py` instead of `python3`).

Tutorials: https://cmsjhlabs.github.io/ (remove duplicates, fix dates, merge CSVs)

## Want more?

The full **CSV & Excel Cleanup Toolkit** adds merge, join (VLOOKUP-style), date fixing (mixed formats, day-first), clean-up (spaces, curly quotes, phone/email), split, convert CSV/Excel, Excel support and a step-by-step guide:

**https://jhlabs.gumroad.com/l/smfbey**

MIT licensed (see LICENSE). (c) 2026 JH Labs.
