# Lenty self-serve diagnostic kit

Runs Lenty's portfolio diagnostic on your own loan files, where they already are. No network calls; your files never leave your environment.

```bash
python3 -I lenty_selfserve.py LOANS.xlsx [REPAYMENTS.csv ...] --country ID|PH|MY [--lang en|zh|id|both] --out lenty-report
```

Give every file you have: the loan list, plus the repayment schedule or history, monthly loan status, an aging report, or a collections ledger. Add `--lender-type p2p|multifinance|bank|coop|other` to compare with the right industry figure; for P2P and multifinance it also picks that sector's OJK collectibility (Kol) day bands when your status column has only Kol grades. CSV or Excel; column names in English, Indonesian, Malay or Tagalog. Personal-data columns are dropped on read. The report (`lenty-report/diagnostic-report-<lang>.md/.pdf`) shows aggregated figures only; `lenty-report/data*/report.md` lists what was recognised and anything to confirm. Each recommendation comes with a short how-to (first step, what to watch, when to act, how often), and appendix B gives the matching queries on the standard tables (`lenty-report/data*/create_tables.sql` loads them into PostgreSQL; most queries also run on SQLite).

Needs Python 3.10+ with pandas, numpy, matplotlib, openpyxl (installed automatically if missing) and reportlab for the PDF. Questions: eric@lentyai.com
