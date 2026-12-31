# Lenty self-serve diagnostic kit

Runs Lenty's portfolio diagnostic on your own loan files, where they already are. No network calls; your files never leave your environment.

```bash
python3 -I lenty_selfserve.py LOANS.xlsx [REPAYMENTS.csv ...] --country ID|PH|MY [--lang en|zh|id|both] --out lenty-report
```

Give every file you have: the loan list, plus the repayment schedule or history, monthly loan status, an aging report, or a collections ledger. Add `--lender-type p2p|multifinance|bank|coop|other` to compare with the right industry figure; for P2P and multifinance it also picks that sector's OJK collectibility (Kol) day bands when your status column has only Kol grades. No loan-level data? Summary tables also work: balances by disbursement month and months on book, a vintage triangle of rates, or month-end balances by days-late band (an aging summary); the report is then shorter. CSV or Excel; column names in English, Indonesian, Malay or Tagalog. Personal-data columns are dropped on read. The report (`lenty-report/diagnostic-report-<lang>.md/.pdf`) shows aggregated figures only; `lenty-report/data*/report.md` lists what was recognised and anything to confirm. Each recommendation comes with a short how-to (first step, what to watch, when to act, how often), and appendix B gives the matching queries on the standard tables (`lenty-report/data*/create_tables.sql` loads them into PostgreSQL; most queries also run on SQLite).

## Running it from Claude

Add the free Lenty connector to Claude and ask it to "use Lenty's self-serve diagnostic on these files": it fetches this kit, checks the checksums and runs it where your files are. Setup takes about a minute: [open.lentyai.com/docs](https://open.lentyai.com/docs?utm_source=github-kit) (中文 [/docs/zh](https://open.lentyai.com/docs/zh?utm_source=github-kit), Bahasa Indonesia [/docs/id](https://open.lentyai.com/docs/id?utm_source=github-kit)).

- See what the report looks like first: [interactive sample report](https://lentyai.com/sample-report?utm_source=github-kit), built from public sample data.
- Check how your column headers will be read, in the browser with nothing uploaded: [header check](https://open.lentyai.com/docs/header-check?utm_source=github-kit).
- Column headers can be in English, Indonesian, Malay, Tagalog or Chinese (from v0.1.6). For headers in another language, translate only the header row into English column names first and leave the data as it is.
- Section 8 of the report offers a free review of the results with a Lenty analyst.

## Version and checksums

Current version: **v0.1.8** (git tag `v0.1.8`; the tag's commit is shown on its GitHub release page). What changed in each version: [CHANGELOG.md](CHANGELOG.md).

Get a fixed version rather than `main`:

```bash
git clone --depth 1 --branch v0.1.8 https://github.com/realtanner/lenty-diagnostic-kit lenty-kit
git -C lenty-kit describe --tags --exact-match   # should print v0.1.8
```

The SHA-256 checksum of every file is published by the Lenty connector: ask it for the diagnostic kit (`get_diagnostic_kit`), save the checksum lines it gives as `lenty-kit/SHA256SUMS`, and run `sha256sum -c lenty-kit/SHA256SUMS` (on macOS: `shasum -a 256 -c lenty-kit/SHA256SUMS`). Every file should print `OK`; if one doesn't, don't run the kit and write to eric@lentyai.com.

On Windows, use `python` (or `py`) instead of `python3`, and check the files with PowerShell: `Get-FileHash -Algorithm SHA256 lenty-kit\lenty_selfserve.py` for each file, compared with the checksum lines.

Needs Python 3.10+ with pandas, numpy, matplotlib, openpyxl and reportlab (for the PDF). On the first run the kit installs whichever are missing with pip. If that isn't possible (no pip, a system-managed Python, no internet), it stops and prints the three commands to set up a separate environment once:

```bash
python3 -m venv lenty-venv
lenty-venv/bin/pip install pandas numpy matplotlib openpyxl reportlab     # Windows: lenty-venv\Scripts\pip
lenty-venv/bin/python -I lenty-kit/lenty_selfserve.py LOANS.xlsx ...       # Windows: lenty-venv\Scripts\python
```

Questions: eric@lentyai.com
