#!/usr/bin/env python3
"""Lenty self-serve diagnostic: run the Lenty loan-book diagnostic on your own files, on your own machine.

Everything runs locally (in your Claude sandbox, laptop or server). Nothing in this kit sends data anywhere:
it reads your files, writes the report to --out and stops.

  python3 -I lenty_selfserve.py LOANS.xlsx [REPAYMENTS.csv ...] --country ID|PH|MY [--lang en|zh|id|both] [--out lenty-report]

Give every file you have (loan list, repayment schedule or history, monthly status, collections ledger);
the kit works out what each file is. Column names in English, Indonesian, Malay or Tagalog are recognised.

Output in --out:
  diagnostic-report-<lang>.md / .pdf   the report (about 8 pages: vintages, FPD, roll rates, segments,
                                       industry comparison, recommendations)
  charts/, tables/                     the figures behind every number in the report
  data/                                your data mapped to Lenty's standard tables (loan level; stays with you)
  data/report.md                       data checks: what was recognised, what is missing, what to confirm
Exit code 0 = report written; 2 = the data needs something first (data/report.md says what, in plain words).
"""
import argparse, importlib.util, os, subprocess, sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.dont_write_bytecode = True
NEEDED = {"pandas": "pandas", "numpy": "numpy", "matplotlib": "matplotlib", "openpyxl": "openpyxl"}


def ensure(mods, optional=False):
    missing = [pip for mod, pip in mods.items() if importlib.util.find_spec(mod) is None]
    if missing:
        print(f"Installing {', '.join(missing)} ...", flush=True)
        r = subprocess.run([sys.executable, "-m", "pip", "install", "-q", *missing])
        if r.returncode != 0 and not optional:
            sys.exit(f"Could not install {', '.join(missing)}. Install them and run again.")
    return all(importlib.util.find_spec(m) is not None for m in mods)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("files", nargs="+", help="your loan files (CSV or Excel), any number")
    ap.add_argument("--country", choices=["ID", "PH", "MY"], help="for the industry comparison")
    ap.add_argument("--lang", default="en", choices=["en", "zh", "id", "both"])
    ap.add_argument("--out", default="lenty-report")
    ap.add_argument("--currency", default="")
    ap.add_argument("--lender-type", default="unknown", choices=["p2p", "multifinance", "bank", "coop", "other", "unknown"],
                    help="kind of lender, for the industry comparison (in Indonesia: P2P platforms vs multifinance companies)")
    ap.add_argument("--client", default="", help="name shown on the cover (default: Self-serve diagnostic)")
    ap.add_argument("--no-pdf", action="store_true")
    ap.add_argument("--onboard-args", nargs=argparse.REMAINDER, default=[],
                    help="extra options for the data step, put last (e.g. --date-order dmy --amount-scale 1000)")
    a = ap.parse_args(argv)

    for f in a.files:
        if not Path(f).exists():
            sys.exit(f"File not found: {f}")
    ensure(NEEDED)
    if any(str(f).lower().endswith(".xls") for f in a.files):     # old Excel 97-2003 files need xlrd
        ensure({"xlrd": "xlrd"}, optional=True)
    pdf = not a.no_pdf and ensure({"reportlab": "reportlab"}, optional=True)
    sys.path.insert(0, str(HERE / "report"))
    lang = a.lang
    if pdf and lang in ("zh", "both"):
        import lenty_md2pdf
        if not lenty_md2pdf.cjk_font_available():
            print("No Chinese font found, so the Chinese PDF is skipped (the .md report is complete). "
                  "Set LENTY_CJK_FONT to a .ttf/.ttc font file to get it.", flush=True)
            pdf = False if lang == "zh" else pdf

    client = a.client or ("自助诊断" if lang == "zh" else "Diagnostik mandiri" if lang == "id" else "Self-serve diagnostic")
    cmd = [sys.executable, "-I", str(HERE / "report" / "diagnostic_report.py"), "--data", *a.files,
           "--lang", lang, "--out", a.out, "--client", client, "--no-price", "--selfserve"]
    if a.country:
        cmd += ["--country", a.country]
    cur = a.currency or {"ID": "IDR", "PH": "PHP", "MY": "MYR"}.get(a.country or "", "")
    if cur:
        cmd += ["--currency", cur]
    cmd += ["--lender-type", a.lender_type]
    if not pdf:
        cmd += ["--no-pdf"]
    if a.onboard_args:
        cmd += ["--onboard-args", *a.onboard_args]
    rc = subprocess.run(cmd).returncode

    out = Path(a.out)
    # The analyst checklist is for Lenty's own analysts; a self-serve user doesn't need it.
    for p in out.glob("analyst-notes-*.md"):
        p.unlink()
    reports = sorted(out.glob("diagnostic-report-*.md"))
    if rc == 0 and reports:
        print("\nReport written:")
        for p in sorted(out.glob("diagnostic-report-*.*")):
            print(f"  {p}")
        checks = sorted(out.glob("data*/report.md"))
        if checks:
            print(f"Data checks (what was recognised, anything to confirm): {checks[0]}")
        print("To share with Lenty or anyone else: the diagnostic-report files, data*/report.md and tables/ hold aggregates only."
              " The data*/*.csv files are loan-level: keep them where they are.")
        return 0
    checks = sorted(out.glob("data*/report.md"))
    if checks:
        print("\nThe data needs something before the report can be written. From the data check:\n")
        print(checks[0].read_text(encoding="utf-8"))
    return 2 if rc in (0, 2) else rc


if __name__ == "__main__":
    sys.exit(main())
