#!/usr/bin/env python3
"""Lenty diagnostic onboarding: check a lender's loan files, map them to Lenty's
canonical tables, rebuild the monthly performance table and draw first charts.

Usage (internal, v0.2, 2026-12-22):
  python3 -I lenty_onboard.py --loans loans.csv --repayments repayments.csv \
      [--snapshot monthly.csv ...] [--data any.xlsx ...] [--country ID|PH|MY] [--date-order auto|dmy|mdy] \
      [--as-of 2026-12-20] [--rate-unit auto] \
      [--term-unit auto] [--amount-scale 1] [--writeoff-dpd 180] \
      [--mapping mapping.json] [--out out_dir] [--lang zh|en] [--no-charts]

Inputs are CSV (any delimiter, any common encoding) or Excel (every sheet is read; title rows above the
header, total rows and empty columns are skipped). Each table's kind is detected from its columns, so a
workbook can hold loans and repayments, one sheet per month, or one flat sheet with loan fields repeated on
every installment row. Column names can be English, Indonesian, Malay or Tagalog: exact aliases come from
template/field_spec.csv, then fuzzy matching on synonyms and typos (checked against the column's values).
Numbers may use 1.234.567,89 or 1,234,567.89, Rp/₱/RM, jt/rb/k; dates may mix formats and month names.

Three data paths (chosen automatically):
  full         loans + installment history: everything below
  snapshots    loans + monthly loan status (DPD, status words or Kol, balance): vintage curves, buckets, roll rates
  status_only  loans + current status only: current delinquency by vintage and DPD buckets
  python3 -I lenty_onboard.py --data book.xlsx --out out_dir          (kinds detected)
  python3 -I lenty_onboard.py --loans loans.xlsx --snapshot status_*.csv --out out_dir

Outputs (in --out):
  report.md                plain-language report: mapping, gaps, checks, first look
  mapping_used.json        the column mapping used (edit and pass back with --mapping)
  checks.json              machine-readable check results
  loan_origination.csv, loan_application.csv, installment_repayment.csv,
  performance_monthly.csv  Lenty canonical tables (dates as YYYY-MM-DD text)
  create_tables.sql        Postgres DDL + \\copy lines to load them
  charts/*.png             vintage DPD30+/DPD90+, FPD3+, C-M1
Exit code 0 = ready to analyse, 2 = something must be fixed or confirmed first.
Aggregates only: the report never prints a single loan's data.
"""
import argparse, csv, difflib, io, json, math, re, sys, unicodedata
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
PLACEHOLDERS = {"", "\\n", "null", "none", "nan", "nat", "-", "--", "0000-00-00", "00/00/0000",
                "0000-00-00 00:00:00", "n/a", "na", "#n/a", "0"}
DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%Y/%m/%d", "%Y%m%d", "%d.%m.%Y",
                "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y %H:%M:%S",
                "%d-%b-%Y", "%d %b %Y"]
RATE_MULT = {"annual_pct": 1, "annual_dec": 100, "monthly_pct": 12, "monthly_dec": 1200,
             "daily_pct": 365, "daily_dec": 36500}
TERM_DAYS = {"months": 30.4375, "days": 1, "weeks": 7}
PII_TOKENS = {"nama", "name", "phone", "mobile", "email", "alamat", "address", "ktp", "nik", "npwp",
              "rekening", "lahir", "birth", "dob", "passport", "imei", "telepon", "hp", "mykad",
              "ibu", "kandung", "ic"}
BUCKET_COLS = ["balance_current", "balance_dpd_1_30", "balance_dpd_31_60", "balance_dpd_61_90",
               "balance_dpd_91_120", "balance_dpd_121_150", "balance_dpd_151_180", "balance_dpd_180_plus"]

# ---------------------------------------------------------------- messages
M = {
 "title": ("数据接入报告", "Data onboarding report"),
 "ready": ("可以开始分析。下面列的是要和你方确认的口径，不影响开工。",
           "Ready to analyse. The points below are conventions to confirm; they don't block the start."),
 "not_ready": ("还不能开始分析，先解决下面标为【必须】的问题。",
               "Not ready yet: fix the items marked MUST first."),
 "must": ("【必须】", "MUST"), "confirm": ("【请确认】", "CONFIRM"), "fyi": ("【供参考】", "FYI"),
 "missing_req": ("{file} 缺少必需字段「{field}」（{zh}）。请补上这一列，或告诉我们哪一列是它。",
                 "{file} is missing the required field '{field}'. Add the column, or tell us which column it is."),
 "pii_dropped": ("{file} 里的列「{cols}」看起来是个人信息，已丢弃，没有进入任何输出。如果判断错了请告诉我们。",
                 "Columns '{cols}' in {file} look like personal data and were dropped from every output. Tell us if that is wrong."),
 "unmapped": ("{file} 里这些列没有用上：{cols}。如果其中有我们需要的字段，请告诉我们对应关系。",
              "These columns in {file} were not used: {cols}. If one of them is a field we need, tell us which."),
 "dup_key": ("{file} 有 {n} 个重复的{what}。每个{what}只能出现一次。", "{file} has {n} duplicated {what} values; each must appear once."),
 "bad_dates": ("{file} 的「{field}」有 {n} 个值不是日期（例如格式不一），占 {pct}。", "{n} values ({pct}) in {file}.{field} are not dates."),
 "bad_nums": ("{file} 的「{field}」有 {n} 个值不是数字，占 {pct}。", "{n} values ({pct}) in {file}.{field} are not numbers."),
 "date_fmt": ("{file} 的「{field}」按 {fmt} 读取。", "{file}.{field} read as {fmt}."),
 "date_ambig": ("{file} 的「{field}」日和月分不清（例如 03/04 是 3 月 4 日还是 4 月 3 日），按「日/月/年」读取。请确认。",
                "Day and month in {file}.{field} are ambiguous; read as day/month/year. Please confirm."),
 "num_fmt_id": ("{file} 的「{field}」用印尼写法（点分千位、逗号小数），已按此读取。", "{file}.{field} uses dot thousands / comma decimals; read that way."),
 "nonpos_amt": ("有 {n} 笔贷款放款金额为 0 或负数，已排除。", "{n} loans have zero or negative amounts and were excluded."),
 "noamt_loans": ("有 {n} 笔贷款没有放款金额（空白或读不出），已排除。", "{n} loans have no amount (blank or unreadable) and were excluded."),
 "rate_unit": ("利率单位按「{unit}」处理（{how}），统一换算成年化百分比（单利：月利率×12，日利率×365）。", "Interest rate treated as {unit} ({how}); converted to annual % (simple: monthly × 12, daily × 365)."),
 "rate_unit_unclear": ("利率单位判断不出来：用第一期利息反推的年化利率中位数是 {impl:.1f}%，和利率字段对不上。暂按年化百分比处理，请告诉我们单位。",
                       "Cannot tell the interest rate unit: the first installment implies {impl:.1f}% a year, which matches no unit of the rate field. Treated as annual %; please confirm."),
 "rate_vs_impl": ("用第一期利息反推的年化利率中位数 {impl:.1f}%，合同利率中位数 {rate:.1f}%。",
                  "First installment implies a median {impl:.1f}% a year; contract rate median {rate:.1f}%."),
 "term_unit": ("期限单位按「{unit}」处理（{how}）。", "Loan term treated as {unit} ({how})."),
 "freq": ("还款频率：{freq}（相邻两期应还日间隔中位数 {gap:.0f} 天）。", "Installment frequency: {freq} (median gap {gap:.0f} days)."),
 "freq_note": ("不是按月还款。账龄（MOB）仍按自然月计算，首期逾期按首个应还日计算；读数时要说明这一点。",
               "Not monthly. MOB is still counted in calendar months and FPD on the first due date; say so when reading results."),
 "amount_scale": ("放款金额中位数 {med:,.0f}。如果币种是印尼盾，这可能是「千」为单位，请确认（用 --amount-scale 1000 修正）。",
                  "Median loan amount is {med:,.0f}. If the currency is IDR this may be in thousands; please confirm (fix with --amount-scale 1000)."),
 "asof": ("数据截止日按 {d} 处理（{how}）。月末表现表算到 {e}。", "Data date taken as {d} ({how}). Monthly table runs to {e}."),
 "asof_guess": ("数据截止日是从最大还款日期推的，请告诉我们确切的数据截止日。", "The data date was guessed from the latest payment date; please give the exact extract date."),
 "orphan_rep": ("还款表有 {n} 笔贷款在放款表里找不到，已忽略。", "{n} loans in the repayment file are not in the loans file; ignored."),
 "orphans_many": ("{file} 里有 {n} 笔贷款在放款表里找不到，而放款表只有 {k} 笔。如果放款表只导出了还没还清的贷款，已结清的贷款就被漏掉了，算出来的逾期率会偏高很多。请导出全部贷款（包括已结清和已核销的）再跑一次；如果这些编号确实不是你们的贷款，可以不管。",
                  "{n} loans in the {file} data are missing from the loan list, which has {k} loans. If the loan list holds only loans not yet repaid, the paid-off loans are left out and every delinquency rate comes out far too high. Please export all loans (paid off and written off too) and run again; if these numbers really are not your loans, this can be ignored."),
 "ids_nomatch": ("{file} 里 {m} 个贷款编号中有 {n} 个在放款表里找不到（例如 {ex}，放款表里是 {exl} 这样的写法），大多数贷款因此对不上任何还款。这样出的报告会把几乎所有贷款算成没还款，所以先停下。请告诉我们两个文件的贷款编号怎么对应，或者导出带同一套贷款编号的还款表。",
                 "{n} of the {m} loan numbers in the {file} data are not in the loan list (e.g. {ex}, where the loan list writes {exl}), so most loans match no repayment. A report would show nearly every loan as never paid, so the run stops here. Please tell us how the loan numbers in the two files correspond, or export the repayments with the same loan numbers."),
 "no_orig_date": ("贷款清单有 {n} 笔没有放款日期（「{col}」为空）{vals}，看起来是没有放款的申请（待审批、被拒、撤回），已排除。如果它们其实放了款，请补上放款日期。",
                  "{n} rows in the loan list have no disbursement date ('{col}' is blank){vals}; they look like applications that were never disbursed (pending, rejected or withdrawn) and were left out. If they were disbursed, please add the date."),
 "no_orig_vals": ("，状态多为{vals}", ", mostly with status {vals}"),
 "restructured": ("{n} 笔贷款是展期、重组或借新还旧后用新编号记的（「{col}」写着原贷款编号，涉及 {m} 笔原贷款）。它们和原贷款算成一笔：用原贷款的放款月份和金额，新的还款计划接在后面，不算新放款；原贷款到新贷款开始那天还没还的期数，逾期算到那天为止，之后由新计划代替。",
                   "{n} loans are restructured, rescheduled or refinanced loans booked under a new number ('{col}' gives the old loan's number; {m} old loans). Each is counted with its old loan: the old loan's disbursement month and amount, with the new schedule following on, not as a new disbursement; the old loan's installments still unpaid when the new loan starts count as overdue until that day and are then replaced by the new schedule."),
 "cancelled_rows": ("还款表里有 {n} 期标为作废或已取消、也没还过钱，已经不用还，没有算逾期。", "{n} installments are marked cancelled and were never paid; they are no longer owed and were left out of the overdue counts."),
 "ids_by_file": ("{n} 份放款表各自从头编号，有 {shared} 个贷款编号在不同表里重复出现，说的是不同的贷款。已按文件名配对放款表和还款表，贷款编号前面加上文件名里的分行名来区分（例如 {ex}）。如果配对不对，请告诉我们。",
                 "The {n} loan lists number their loans separately: {shared} loan numbers appear in more than one list and are different loans. Each loan list was paired with the other files by the rest of its file name, and the loan numbers were prefixed with that name (for example {ex}). Tell us if a pairing is wrong."),
 "reversed_pay": ("{file} 里有 {n} 期有冲正（负数金额，多半是退票或撤销的还款）：正负相抵后再看有没有还够，按最后一次还够的那天算还清。",
                  "{file} has {n} installments with a reversal (a negative amount, usually a bounced or cancelled payment): the amounts were netted, and the installment counts as paid on the day it was last fully covered."),
 "asof_how_rp": ("取还款表里最晚的还款日期", "the repayment file's latest payment date"),
 "cutoff_mismatch": ("两份表的截止日不一样：还款表最晚的还款在 {rp}，放款表最晚的放款在 {lo}，看起来还款表导出得更早。为了不把还没记进还款表的还款当成逾期，数据截止日取 {rp}，月度表做到 {e}；{rp} 之后放款的 {n} 笔贷款没有算进去。如果还款表其实就是最新的，请告诉我们准确的截止日（--as-of）。",
                     "The two files end on different dates: the latest payment in the repayment file is on {rp}, the latest disbursement in the loan list on {lo}, so the repayment file looks older. So that payments not yet in it are not read as missed, the data date is taken as {rp} and the monthly table runs to {e}; the {n} loans disbursed after {rp} were left out. If the repayment file is in fact up to date, please give the exact data date (--as-of)."),
 "wo_register": ("{file} 是核销清单：{n} 笔贷款的核销日期和金额已接回放款表{out}。",
                 "{file} is a write-off register: the write-off dates and amounts of {n} loans were put onto the loan list{out}."),
 "wo_register_out": ("；另有 {m} 笔不在放款表里（没有放款日期和金额），没有算进去", "; {m} more are not in the loan list (no disbursement date or amount) and were left out"),
 "wo_only": ("{n} 笔已核销贷款在还款表里没有记录（多半是核销后从系统里移走了）。这些贷款按核销日期往回推 {d} 天开始逾期、在核销日核销；之前还了多少本金按核销本金倒推，没有核销本金就当一分没还。它们的首期逾期（FPD）和利息算不了。",
             "{n} written-off loans have no repayment rows (most likely moved out of the system when written off). They are counted as overdue from {d} days before their write-off date and written off on that date; principal repaid before that is the amount lent less the principal written off, or nothing if no amount is given. Their first-payment default (FPD) and interest cannot be measured."),
 "no_rep": ("放款表有 {n} 笔贷款（{pct}）在还款表里没有任何记录，这些贷款没法算逾期，已排除。请补还款计划。",
            "{n} loans ({pct}) have no repayment rows and were excluded; please add their schedules."),
 "no_first": ("有 {n} 笔贷款没有第 1 期，首期逾期（FPD）算不了这些贷款。", "{n} loans have no installment 1; FPD excludes them."),
 "gaps": ("有 {n} 笔贷款的期数不连续（例如有第 1、3 期，没有第 2 期）。", "{n} loans have gaps in installment numbers."),
 "sched_mismatch": ("有 {n} 笔贷款（{pct}）各期应还本金加起来和放款金额差 1% 以上（中位数比值 {ratio:.3f}）。可能放款金额是扣费后的净额，或还款计划含费用。请确认放款金额的口径。",
                    "{n} loans ({pct}) have scheduled principal that differs from the loan amount by over 1% (median ratio {ratio:.3f}). The amount may be net of fees, or the schedule may include fees. Please confirm."),
 "due_before_orig": ("有 {n} 期应还日早于放款日。", "{n} installments are due before the loan was disbursed."),
 "paid_before_orig": ("有 {n} 期还款日期早于放款日，已当作放款当月还款。", "{n} payments are dated before disbursement; counted in the disbursement month."),
 "paid_after_asof": ("有 {n} 期还款日期晚于数据截止日，已当作未还。", "{n} payments are dated after the data date; treated as unpaid."),
 "paid_no_date": ("有 {n} 期实还本金不为 0 但没有还款日期，没法放进时间线，已当作未还。请补日期。",
                  "{n} installments show principal paid but no payment date; treated as unpaid. Please add dates."),
 "partial": ("有 {n} 期只还了部分本金。按 Lenty 口径，这一期仍算未还清，会继续计逾期。",
             "{n} installments are partly paid. By Lenty's rule they stay unpaid and keep ageing."),
 "overpaid": ("有 {n} 期实还本金大于应还本金（可能是提前还款记在某一期上），按实还金额扣余额。", "{n} installments show more principal paid than due (likely prepayment booked on one installment)."),
 "unpaid_marker": ("未还的还款日期用这些写法表示：{vals}，已统一当作空。", "Unpaid payment dates are written as: {vals}; all treated as empty."),
 "writeoff": ("核销规则：{rule}。核销后余额留在 DPD180+ 里，核销后收回的钱记为回收。", "Write-off rule: {rule}. Written-off balances stay in DPD180+; later cash counts as recovery."),
 "writeoff_dpd": ("逾期超过 {d} 天的那个月末记为核销", "written off at the first month-end with DPD over {d}"),
 "writeoff_date": ("按你方给的核销日期", "your write-off dates"),
 "late_loans": ("有 {n} 笔贷款放款在最后一个完整月之后，月末表现表还没有它们。", "{n} loans were disbursed after the last full month and have no monthly rows yet."),
 "snapshot_agree": ("月末快照和用还款表重算的结果：余额一致的行占 {bal}，逾期档位一致的行占 {bkt}。", "Snapshot vs rebuilt from repayments: balance agrees on {bal} of rows, DPD bucket on {bkt}."),
 "snapshot_agree_nobal": ("月末快照和用还款表重算的结果：逾期档位一致的行占 {bkt}（快照里没有余额，无法比较余额）。", "Snapshot vs rebuilt from repayments: DPD bucket agrees on {bkt} of rows (the snapshot has no balance to compare)."),
 "snapshot_agree_ledger": ("收款流水按「先冲最早一期」分配，所以补交了一期逾期、后面按时还的借款人会显示为只差最近一期；你方状态表如果按每一期各自记账，逾期档位会不一样。以状态表为准的话请告诉我们。",
                           "Collections are applied to the oldest installment first, so a borrower who pays a late installment and then keeps paying on time shows as behind only on the latest one; if your status table ages each installment separately, buckets will differ. Tell us if the status table should win."),
 "snapshot_kol": ("快照只有五级分类，没有逾期天数，按 {scheme} 口径换算成逾期档位。请确认。", "The snapshot has collectibility only, no DPD days; mapped with the {scheme} convention. Please confirm."),
 "markup_check": ("自检：MOB{mob} 时 12 × Markup ÷ Duration = {impl:.1f}%，加权合同利率 {rate:.1f}%。{verdict}",
                  "Self-check at MOB{mob}: 12 × Markup / Duration = {impl:.1f}% vs weighted contract rate {rate:.1f}%. {verdict}"),
 "markup_ok": ("两者接近，余额和利息口径没问题。", "Close; balance and interest look consistent."),
 "markup_flat": ("合同利率是 flat（每期利息相同），折成实际年化约 {eff:.1f}%。反推值落在两者之间（违约会把它拉低），口径没问题。",
                 "The contract rate is flat (the same interest every installment); as an effective rate that is about {eff:.1f}%. The implied figure sits between the two (defaults lower it), so balance and interest look consistent."),
 "markup_bad": ("两者差得多，要查余额或实收利息的口径。", "Far apart; check the balance or paid-interest fields."),
 "small_cells": ("格子里少于 30 笔的数不画、不报。", "Cells with fewer than 30 loans are not shown."),
}
M.update({
 "date_ambig": ("{file} 的「{field}」日和月分不清（例如 03/04 是 3 月 4 日还是 4 月 3 日），按「{use}」读取。请确认。",
                "Day and month in {file}.{field} are ambiguous; read as {use}. Please confirm."),
 "missing_req": ("{file} 缺少必需字段「{field}」（{zh}）。{near}请补上这一列，或告诉我们哪一列是它。",
                 "{file} is missing the required field '{field}' ({en}). {near}Add the column, or tell us which column it is."),
 "near": ("最像的列是 {cols}，但我们不敢确定。", "The closest columns are {cols}, but we are not sure. "),
 "unreadable": ("文件 {file} 读不出来（{err}）。请另存为 xlsx 或 csv 再发一次。", "Could not read {file} ({err}). Please save it as xlsx or csv and send it again."),
 "hdr_scale_n": ("这些列的列名写了金额单位（千、万或百万），已经换算：{cols}。如果不对，用 --amount-scale 1 重跑。",
                 "These column names give the amount unit (thousands, ten-thousands or millions), so the amounts were converted: {cols}. If that is wrong, rerun with --amount-scale 1."),
 "hdr_scale": ("「{col}」的列名说金额以千、万或百万为单位，已全部乘以 {n}。如果不对，用 --amount-scale 1 重跑。",
               "The column name '{col}' says amounts are in thousands, ten-thousands or millions, so they were multiplied by {n}. If that is wrong, rerun with --amount-scale 1."),
 "sci_ids": ("{file} 里 {pct} 的贷款编号是 1.23E+11 这样的科学计数法：Excel 把长编号当成数字改掉了，和其他文件就对不上。请把编号列设成文本再导出（或直接用系统导出的 CSV，不要先用 Excel 打开再保存）。",
             "{pct} of the loan IDs in {file} look like 1.23E+11: Excel turned long IDs into numbers, so they no longer match the other files. Please export the ID column as text (or use the system's CSV directly, without opening and saving it in Excel)."),
 "ids_aligned": ("{file} 里的贷款编号写法和放款表不同（{how}，例如 {ex}），按去掉这些差别后的编号对上了 {n} 笔。请确认是同一套编号。",
                 "Loan IDs in the {file} data are written differently from the loan list ({how}, e.g. {ex}); {n} were matched after ignoring that difference. Please confirm they are the same IDs."),
 "table_blocks": ("{file} 分成 {n} 段，每段前面重复一次表头（共 {r} 行），段标题 {ti} 行；这些行不是数据，已去掉，各段合在一起读。",
                  "{file} is kept in {n} blocks with the header row repeated before each ({r} rows) and {ti} block title rows; those rows are not data and were left out, and the blocks were read as one table."),
 "split_pay": ("{file} 里有 {n} 期分几次还、写成多行（共 {rows} 行）：同一期的几次还款已经加在一起，这一期按加起来够应还金额的那天算还清。",
               "{file} has {n} installments paid in several parts, one row per part ({rows} rows): the parts were added up, and each installment counts as paid on the day the parts reach the amount due."),
 "wide_tracker": ("{file} 每期占一组列（{cols}，最多 {n} 期），已转成每期一行再读。", "{file} has one block of columns per installment ({cols}, up to {n} installments); it was turned into one row per installment before reading."),
 "day_grid": ("{file} 是按天记的收款格子（一行一笔贷款，每天一列），已转成逐笔收款再读：{k} 笔，日期取列上的日期（或 sheet、文件名里的年月加列上的日），范围 {m}；合计行和合计列没有算。请确认格子里是当天收到的钱。",
              "{file} is a day grid of collections (one row per loan, one column per day); it was turned into one payment per filled cell before reading ({k} payments), dated by the column (its date, or the month in the sheet or file name and the column's day), {m}; total rows and columns were left out. Please confirm that each cell is the amount collected that day."),
 "xl_errors": ("{file} 里有 {n} 个格子是 Excel 公式错误（{ex}）：导出前公式已经坏了，这些格子按空白读。如果它们是重要的列（金额、日期、贷款号），请先修好公式再导出一次。",
               "{n} cells in {file} hold Excel formula errors ({ex}): the formulas were broken before the export, so these cells were read as empty. If they are in an important column (amounts, dates, loan numbers), please fix the formulas and export again."),
 "day_grid_no_month": ("{file} 像是按天记的收款格子（每天一列），但 sheet 名和文件名里都看不出是哪年哪月，所以没有用。请把 sheet 名改成月份（例如「2026-11」或「Nobyembre 2026」）再跑。",
                       "{file} looks like a day grid of collections (one column per day), but neither the sheet nor the file name says which month it is, so it was not used. Please name each sheet after its month (for example '2026-11' or 'Nobyembre 2026') and run again."),
 "due_split": ("还款计划只有每期应还总额（{col}），没有分本金利息：每期本金按放款金额 ÷ 期数，其余算利息。", "The schedule gives only the total due per installment ({col}): principal per installment was taken as the amount lent ÷ number of installments, the rest as interest."),
 "country_guess": ("没有指定国家，按金额符号和列名判断是 {c}（影响日期写法的默认判断和行业对比）。不对的话用 --country 重跑。",
                   "No country was given; the amounts and column names point to {c} (used for ambiguous dates and the industry comparison). If that is wrong, rerun with --country."),
 "term_mixed": ("各笔贷款的期限单位不同，按每笔自己写的单位算：{mix}。", "Loan terms come in different units; each loan uses its own: {mix}."),
 "cancelled": ("{n} 笔贷款的状态是取消/拒绝（{vals}），当作没有放款，已排除。", "{n} loans have a cancelled or rejected status ({vals}); they were treated as never lent and left out."),
 "open_only": ("这份状态表看起来只有未结清的贷款（一笔已还清的都没有），但有些批次已经超过期限：已还清的贷款不在里面，老批次的逾期比例会显得偏高、笔数偏少。请发完整的放款清单（含已结清），或每月的历史状态表。",
               "This status list seems to hold open loans only (none paid off), although some vintages are older than the loan term: repaid loans are missing, so older vintages look worse than they are and their loan counts are low. Please send the full loan list including paid-off loans, or the monthly status history."),
 "tenure_flag": ("新老客取自是/否标记列「{col}」，按列名理解为：是 = {yes}。不对的话请告诉我们。",
                 "New or repeat customers come from the yes/no column '{col}', read from its name as: yes = {yes}. Tell us if that is the wrong way round."),
 "tenure_new": ("新客", "new customer"), "tenure_repeat": ("老客", "repeat customer"),
 "seg_cols": ("放款表里这些列也拿来比较客群：{cols}。", "These loan-list columns are also used to compare loans: {cols}."),
 "old_xls": ("{file} 是旧版 Excel（.xls），读它需要 xlrd 这个 Python 包（pip install xlrd），或者在 Excel 里另存为 .xlsx 再运行。",
             "{file} is an old Excel file (.xls). Reading it needs the Python package xlrd (pip install xlrd), or save it as .xlsx in Excel and run again."),
 "no_tables": ("没有读到任何数据表。", "No data tables were found."),
 "no_loans_left": ("核对之后没有剩下可用的贷款（{why}）。请检查贷款编号在各个文件里是否一致。", "No usable loans are left after the checks ({why}). Please check that loan IDs match across the files."),
 "paydate_by_values": ("{file} 没有明显的收款日期列，按取值判断「{col}」是收款日期。", "{file} has no obvious payment date column; '{col}' was taken as the payment date from its values."),
 "sheets_same": ("{file}（{n} 个 sheet，同样的列）", "{file} ({n} sheets with the same columns)"),
 "paid_split": ("还款表只有每期实还总额（{col}），没有分本金和利息：按先还利息、再还本金拆开；超过本期应还的部分（罚息、费用）没有计入。",
                "The repayment file has one paid total per installment ({col}), not principal and interest separately: it was split interest first, then principal; anything above the installment due (penalties, fees) was left out."),
 "paid_status": ("还款表没有实还金额，按状态列判断：{vals} 算已还清（实还日取 {pd}）。", "The repayment file has no paid amounts; installments with status {vals} were treated as paid in full (payment date from {pd})."),
 "arrears_months": ("状态表里没有逾期天数，用「拖欠期数/月数」（{col}）换算：拖欠 k 期按 30×k−15 天计，落在 k 对应的 30 天逾期档位里。逾期档位准确，天数是近似值。",
                    "There are no days past due in the status tables, so months in arrears ({col}) were converted: k months in arrears counts as 30×k−15 days, which lands in the right 30-day bucket. Buckets are exact; the day counts are approximate."),
 "bal_interest": ("{n} 笔贷款（{pct}）在第一次出现时的余额（{col}）高于放款本金，中位数是本金的 {ratio:.2f} 倍，和本金 + 合同利息（{exp:.2f} 倍）吻合：这一列是含未到期利息的应收总额，不是剩余本金。已按 flat 口径换算成本金（余额 ÷ (1 + 年利率 × 期限)）。请确认。",
                  "{n} loans ({pct}) first appear with a balance ({col}) above the amount lent, median {ratio:.2f}x the amount, which matches principal plus contract interest ({exp:.2f}x): this column is the total receivable including unearned interest, not remaining principal. It was converted to principal on a flat basis (balance ÷ (1 + annual rate × term)). Please confirm."),
 "bal_over": ("{n} 笔贷款（{pct}）在第一次出现时的余额（{col}）高于放款本金（中位数 {ratio:.2f} 倍）。余额可能含利息、费用或罚息；逾期比例会偏高，请确认这一列的口径。",
              "{n} loans ({pct}) first appear with a balance ({col}) above the amount lent (median {ratio:.2f}x). The balance may include interest, fees or penalties, which inflates the delinquency ratios; please confirm what the column holds."),
 "freq_col": ("还款频率取自「{col}」：{freq}。", "Payment frequency taken from '{col}': {freq}."),
 "aging_used": ("{file} 是账龄（aging）宽表：每笔贷款的余额放在对应的逾期档位列（{cols}）里，已按列名读成当前状态，状态日期取 {d}。",
                "{file} is an aging report in wide format: each loan's balance sits in the column of its past-due band ({cols}); it was read as current status dated {d}."),
 "aging_unused": ("{file} 是账龄（aging）宽表；已有更完整的收款记录，所以只用它核对：账龄表 DPD30+ 余额占比 {a}，按收款记录重建的同月末 {b}。",
                  "{file} is an aging report; the collections history was used instead and the aging report only as a cross-check: DPD30+ share of balance {a} in the aging report vs {b} rebuilt from collections for the same month-end."),
 "table_skipped": ("{file} 看起来不是放款表、还款表或状态表（列：{cols}），没有使用。", "{file} does not look like a loan, repayment or status table (columns: {cols}); not used."),
 "header_row": ("{file} 的表头上面有 {n} 行标题，已跳过。", "{file}: {n} title rows above the header skipped."),
 "header_rows_many": ("{n} 张表的表头上面有标题行，已跳过。", "{n} tables had title rows above the header; skipped."),
 "encoding": ("{file} 不是 UTF-8 编码，按 {enc} 读取。", "{file} is not UTF-8; read as {enc}."),
 "total_rows": ("跳过了 {n} 行合计/小计行和没有贷款编号的空行。", "Skipped {n} total/subtotal rows and rows without a loan ID."),
 "channels_summed": ("{file} 没有单独的收款金额列，而是按付款方式分成几列（{cols}），已把这几列加起来当作每笔收到的钱。请确认。",
                     "{file} has no amount column of its own but splits each payment by how it was paid ({cols}); those columns were added up as the amount received. Please confirm."),
 "dates_no_year": ("{file} 里「{col}」的日期没有写年份（例如 Jun 01），年份取自 sheet 名或文件名里的年月。请确认。",
                   "The dates in '{col}' in {file} have no year (e.g. Jun 01); the year was taken from the month in the sheet or file name. Please confirm."),
 "overlap_rows": ("{a} 和 {b} 的日期有重叠（{d0} 到 {d1}），这段时间里 {b} 的 {n} 行收款和 {a} 完全一样，看起来是两次导出重叠了，重复的只算一次。请确认。",
                  "{a} and {b} overlap in time ({d0} to {d1}), and {n} payments of {b} in those dates are the same rows as in {a}: it looks like two exports overlapping, so each was counted once. Please confirm."),
 "filled_down_date": ("{file} 里有 {n} 行「{col}」是空的，看起来是按天记的收款单（日期只写在每天第一行），已用上一行的日期补上。请确认。",
                      "{n} rows in {file} have no '{col}': it looks like a collection sheet kept by day (the date only on each day's first row), so the date above was carried down to them. Please confirm."),
 "filled_down": ("{file} 里有 {n} 行「{col}」是空的，看起来是按贷款分组导出（编号只写在每组第一行），已用上一行的编号补上。请确认。",
                 "{n} rows in {file} have no '{col}': it looks like an export grouped by loan (the number only on each block's first row), so the number above was carried down to them. Please confirm."),
 "id_by_values": ("{file} 没有明显的贷款编号列，按取值判断「{col}」是贷款编号（{pct} 的值能在放款表里找到）。",
                  "{file} has no obvious loan ID column; '{col}' was taken as the loan ID because {pct} of its values match the loans file."),
 "id_by_key": ("{file} 的「{col}」不是贷款编号，而是放款表「{kcol}」列里的内部编码（{pct} 能对上），已按它对应到贷款编号「{lid}」。请确认。",
               "'{col}' in {file} is not the loan number but the internal key in the loans file's '{kcol}' column ({pct} match); rows were linked to the loan number '{lid}' through it. Please confirm."),
 "tx_types": ("{file} 里是全部交易（「{col}」列：{types}）。只把收款算作还款（{kept}）；其余 {n} 行（放款、计息、费用等）没有算进去，{m} 行冲正/调整按负数和当天的收款相抵。请确认这些类型的含义。",
              "{file} holds every kind of transaction (column '{col}': {types}). Only repayments were counted ({kept}); the other {n} rows (disbursements, interest or fee postings and the like) were left out, and {m} adjustments or reversals were netted against that day's repayments. Please confirm what these types mean."),
 "dates_from_ledger": ("还款计划里有 {n} 期有实还金额但没有还款日期（部分还款），按收款流水补了日期：收款先还最早的一期，累计收款够数的那天算这期的还款日。",
                       "{n} installments in the schedule show an amount paid but no payment date (part payments); their dates were taken from the payments file, applying collections to the oldest installment first: an installment counts as paid on the day the loan's running collections cover it."),
 "reversed_rows": ("「{col}」标为已冲正的 {n} 行没有算进去（原交易和冲正记录都不计）。",
                   "{n} rows marked as reversed in '{col}' were left out (neither the original nor the reversal counts)."),
 "rekening_id": ("{file} 里的「{col}」按贷款账号（koperasi 常见叫法）读成贷款编号，没有当成个人信息丢弃。如果它其实是借款人的银行账号，请告诉我们。",
                 "In {file}, '{col}' was read as the loan account number (the usual koperasi name) and used as the loan ID, not dropped as personal data. If it is the borrower's bank account instead, tell us."),
 "context_map": ("{file} 是收款记录（有付款日期、没有应还日期），所以这些列按「实收」读：{pairs}。", "{file} is a payment record (payment dates, no due dates), so these columns were read as amounts paid: {pairs}."),
 "journal_read": ("{file} 是会计软件的记账凭证（每笔一行一个科目，借方、贷方）：借记现金或银行（{cash}）、贷记贷款科目（{acc}）的 {n} 笔按收款读，金额取收到的现金，本金和利息分在几行的合成一笔。全部 {tx} 笔凭证里，放款 {rel} 笔、核销 {wo} 笔、作废或金额为 0 的 {zero} 笔、其他（费用等）{other} 笔没有用。请确认这些就是收款的科目。",
                   "{file} is an accounting journal (one line per account, debit and credit): the {n} entries that debit cash or a bank ({cash}) and credit a loan account ({acc}) were read as payments, using the cash received; principal and interest on separate lines count as one payment. Of the {tx} entries, {rel} loan releases, {wo} write-offs, {zero} voided or zero entries and {other} others (expenses and the like) were not used. Please confirm these are the accounts your collections go to."),
 "custlist_read": ("{file} 是会计软件按客户列的交易清单：「{col}」写着收款的 {n} 行按还款读（取金额），其余 {other} 行（{kinds}）不用。请确认这些就是收到的还款。",
                   "{file} is an accounting package's transaction list by customer: the {n} rows whose '{col}' says payment were read as repayments (their amount), and the other {other} rows ({kinds}) were not used. Please confirm these are the repayments received."),
 "journal_cash_only": ("{file} 只有现金和银行科目（{acc}）的明细，没有贷款科目：{n} 笔借方（收到的钱）里，摘要认得出贷款编号的才按还款读，其余（例如储蓄、其他收入）不算；贷方（付出去的钱）不用。请确认摘要里写了贷款编号的就是还款。",
                       "{file} holds only cash and bank accounts ({acc}), no loan account: of its {n} debits (money received), only those whose description holds a loan number were read as payments; the rest (savings deposits, other income) and the credits (money paid out) were not used. Please confirm that an amount with a loan number in its description is a repayment."),
 "journal_loan_only": ("{file} 只有贷款科目（{acc}）一个科目的明细：它的 {n} 笔贷方按还款本金读（这个科目里没有利息），借方按放款。核销如果也记在这个科目的贷方，会被当成还款；请确认没有，或者把现金和银行科目一起导出。",
                       "{file} holds only the loan account ({acc}): its {n} credits were read as principal repaid (interest is not in this account) and its debits as loan releases. A write-off credited to this account would read as a repayment: please confirm there are none, or export the cash and bank accounts too."),
 "journal_fee": ("{file}：同一笔收款里贷记到 {acc} 的金额按滞纳金读，记在「Late Fee」一列。", "{file}: in a payment, the amount credited to {acc} was read as the late charge (column 'Late Fee')."),
 "journal_no_loan": ("{file} 看起来是会计软件的记账凭证（{cols}），但 {tx} 笔里没有一笔是借记现金或银行、贷记贷款科目的，所以认不出收款。请告诉我们贷款记在哪个科目（例如「Loans Receivable」「Piutang Pinjaman」），或者另外导出收款明细。",
                     "{file} looks like an accounting journal ({cols}), but none of its {tx} entries debits cash or a bank and credits a loan account, so no payments could be found. Please tell us which account holds the loans (for example 'Loans Receivable' or 'Piutang Pinjaman'), or export the collections separately."),
 "id_from_text": ("{file} 没有单独的贷款编号列，贷款编号是从「{col}」的文字里找出来的（{pct} 的行找到了放款表里的编号）。没找到编号的行没有用。",
                  "{file} has no loan number column; the loan number was found inside the text of '{col}' ({pct} of rows hold a number from the loans file). Rows with no loan number found were not used."),
 "ar_aging_ids": ("{file} 是会计软件按客户的应收账龄表；客户名里带着贷款编号（「{col}」，{pct} 有余额的行对上了放款表），已按每笔贷款的当前状态读取。请确认每个客户只对应一笔贷款。",
                  "{file} is an accounting package's receivables aging by customer; the customer names carry the loan number ('{col}': {pct} of rows with a balance match the loan list), so it was read as each loan's current status. Please confirm each customer is one loan."),
 "ar_aging_by_customer": ("{file} 是会计软件按客户的应收账龄表（{n} 个有余额的客户）。客户名里没有贷款编号，一个客户可能有几笔贷款，所以没法拆到每笔贷款上，没有用来算逾期；只作核对：表里 DPD30+ 余额占比 {a}。要用它，请在会计软件里每笔贷款建一个客户（名称带贷款编号），或者导出每笔贷款的收款记录。",
                          "{file} is an accounting package's receivables aging by customer ({n} customers with a balance). The customer names carry no loan number and a customer can have several loans, so the rows can't be put on single loans and were not used for delinquency; only as a cross-check: DPD30+ share of balance {a} in the report. To use it, keep one customer per loan in the accounting package (with the loan number in the name), or export each loan's collections."),
 "loan_cards": ("{file} 是一笔贷款一张表（共 {n} 张表）：每张表读成那笔贷款的收款记录，贷款编号取自{how}。表头上方的几行和合计行没有用。请确认每张表只记一笔贷款。",
                "{file} keeps one sheet per loan ({n} sheets): each sheet was read as that loan's repayments, with the loan number taken from {how}. The lines above the header and the total lines were not used. Please confirm each sheet holds one loan."),
 "loan_cards_list": ("{file} 没有单独的放款表：{n} 张贷款卡上方写着的贷款资料（{cols}）拼成了放款表。请确认这些行写的是放款时的资料。",
                     "{file} comes with no separate loan list: the loan details written above the receipts on {n} cards ({cols}) were put together as the loan list. Please confirm those lines give each loan as it was disbursed."),
 "loan_cards_block": ("表头上方的几行", "the lines above each sheet's header"),
 "loan_cards_sheet": ("工作表名称", "the sheet name"),
 "context_sched_p": ("{file} 是逐期还款计划（有应还日期和期号），所以这一列按「本期应还本金」读，不是放款金额：{pairs}。", "{file} is an installment schedule (due dates and installment numbers), so this column was read as the principal due in each installment, not the loan amount: {pairs}."),
 "context_sched": ("{file} 是逐期还款计划（有应还日期和期号），所以这一列按「本期应还利息」读，不是合同利率：{pairs}。", "{file} is an installment schedule (due dates and installment numbers), so this column was read as the interest due in each installment, not the contract rate: {pairs}."),
 "term_count": ("「{col}」是期数，每笔贷款的期限按它的还款频率换算（周 / 月等）。", "'{col}' counts installments; each loan's term follows its repayment frequency (weekly, monthly ...)."),
 "rate_over_term": ("有 {n} 笔贷款的利率写的是整期利率（如「20% flat (24 linggo)」），已按期限摊成月利率。", "{n} loans state the rate for the whole term (e.g. '20% flat (24 linggo)'); spread over the term as a monthly rate."),
 "lender_guess_coop": ("列名里有「anggota / koperasi / simpanan」这类词，按合作社（koperasi）处理，行业对比也按合作社口径。不对的话用 --lender-type 重跑。",
                       "Column names use cooperative words (anggota / koperasi / simpanan), so the lender is treated as a cooperative (koperasi), including for the industry comparison. If that is wrong, rerun with --lender-type."),
 "fuzzy_map": ("{file} 里这些列是按近似名称认出来的，请扫一眼对不对：{pairs}。", "These columns in {file} were matched by similar names; please check: {pairs}."),
 "loans_missing": ("找不到放款表（每笔贷款一行：贷款编号、放款日期、放款金额）。{detail}", "No loan table found (one row per loan: loan ID, disbursement date, amount). {detail}"),
 "no_history": ("只有放款信息，没有还款记录，也没有贷款当前状态，算不了逾期。下面两样给一样就能开始：\n"
                "  1）还款明细：每期一行，含期数、应还日、应还本金/利息、实还日、实还本金/利息（最好）；\n"
                "  2）贷款当前状态：每笔贷款的逾期天数或状态（正常/逾期几天/已结清/已核销），最好再加剩余本金；有每月一张的历史状态表更好。",
                "We have loans but neither repayment history nor current loan status, so delinquency cannot be measured. Either of these is enough to start:\n"
                "  1) repayment detail: one row per installment with number, due date, principal/interest due, payment date, principal/interest paid (best);\n"
                "  2) current loan status: days past due or a status (current / days late / paid off / written off) per loan, ideally with the remaining principal; monthly status history is even better."),
 "rep_missing_field": ("还款表缺「{field}」（{zh}）。{near}", "The repayment file is missing '{field}' ({en}). {near}"),
 "path_full": ("数据路径：完整还款记录。可以出全部诊断结果（批次曲线、首期逾期、迁徙率、收益）。",
               "Data path: full repayment history. All diagnostics are available (vintage curves, FPD, roll rates, yield)."),
 "path_snap": ("数据路径：每月状态表（{n} 个月：{first} – {last}），没有逐期还款记录。能出批次曲线、逾期档位和迁徙率；首期逾期（FPD）算不了，{intx}。",
               "Data path: monthly status tables ({n} months: {first} – {last}), no installment history. Vintage curves, DPD buckets and roll rates are available; FPD is not, {intx}."),
 "path_ledger": ("数据路径：贷款清单 + 收款流水，没有还款计划；还款计划是反推的（见上面【请确认】里的假设）。逾期、批次曲线、首期逾期和迁徙率都按反推的计划算。",
                 "Data path: loan list + collections ledger, no repayment schedule; the schedule was reconstructed (see the assumption under CONFIRM). Delinquency, vintage curves, FPD and roll rates all use it."),
 "ledger_assume": ("没有还款计划，我们按{kind}反推：每期本金 = 放款金额 ÷ 期数，{how}；{due}。收款先冲最早一期的利息、再冲本金；一笔付清剩余本金的算提前结清。逾期天数都按这个反推的计划算，和你方真实计划不同的地方会有偏差，请确认还款方式。",
                   "There is no repayment schedule, so we rebuilt one assuming {kind}: principal per installment = amount / number of installments, {how}; {due}. Collections pay the oldest installment's interest first, then principal; one payment covering all remaining principal is treated as an early payoff. Days past due all come from this implied schedule and will be off where your real schedule differs; please confirm how your loans are repaid."),
 "ledger_how_declining": ("每期利息 = 剩余本金 × 每期利率（「{col}」写的是递减/按余额计息）", "interest per installment = remaining principal × the rate per period ('{col}' says interest runs on the declining balance)"),
 "ledger_by_inst": ("收款流水写了每笔收款对应第几期，所以先冲那一期，剩下的再冲最早未还的一期。", "The collections ledger says which installment each collection is for, so it pays that installment first and anything left goes to the oldest unpaid one."),
 "ledger_split": ("收款流水分开写了本金和利息，所以本金按实收本金冲到最早一期，利息单独冲；一期的本金收齐就算这一期已还。", "The collections ledger splits principal and interest, so principal paid goes to the oldest installment's principal and interest separately; an installment counts as paid once its principal is in."),
 "fee_in_amount": ("「{col}」里的收款金额包含了「{fee}」（滞纳金/罚息），计算还款时已先扣掉；判断依据：扣掉后 {pct} 的带罚息收款正好等于这笔贷款平时的每期金额。",
                   "The amounts in '{col}' include '{fee}' (late charges); it was taken out before applying payments, because after taking it out {pct} of those payments equal the loan's usual installment."),
 "ledger_how_rate": ("每期利息 = 放款金额 × 年利率 × 期限（年）÷ 期数", "interest per installment = amount × annual rate × term in years / number of installments"),
 "ledger_how_norate": ("没有利率，按前置费用（如有）摊到各期，否则只算本金", "with no rate, the upfront fee (if any) is spread over the installments, otherwise principal only"),
 "ledger_how_payments": ("每期应还额取这笔贷款最常见的收款金额（没有可用的利率），多出本金的部分算利息", "the installment is each loan's typical collection (no usable rate); what exceeds principal counts as interest"),
 "ledger_check": ("自检：{n} 笔有 3 次以上收款的贷款里，{pct} 的常见收款额和反推的每期应还额相差不到 10%。低于 70% 说明利率口径或还款方式可能不是 flat，可以用 --ledger-install payments 改按实际收款反推。",
                  "Self-check: for {pct} of {n} loans with 3+ collections, the typical collection is within 10% of the implied installment. Below 70% suggests the rate or repayment method isn't flat; try --ledger-install payments."),
 "ledger_neg": ("收款流水里有 {n} 行金额为 0 或负数（冲正/退款），已和同一天同一笔贷款的收款相抵。请确认冲正怎么记账。", "{n} ledger rows are zero or negative (reversals/refunds); they were netted against the same loan's collections that day. Please confirm how reversals are booked."),
 "ledger_nopay": ("有 {n} 笔贷款（{pct}）在收款流水里一笔收款都没有，按从未还款算逾期。如果流水不全，请补齐。", "{n} loans ({pct}) have no collections at all and are treated as never paid. If the ledger is incomplete, please send the rest."),
 "ledger_payoff": ("有 {n} 笔收款按提前结清处理。", "{n} collections were treated as early payoffs."),
 "ledger_excess": ("有 {n} 笔贷款收到的钱多于反推的全部应还额，多出的部分没有计入（可能是罚息、费用、利率口径不同，或提前结清时你方算的剩余本金比 flat 反推的多）。", "{n} loans collected more than the implied schedule; the excess was ignored (penalties, fees, a different rate, or an early payoff on a larger remaining principal than the flat schedule implies)."),
 "ledger_due_default": ("应还日 = 放款日之后每月同一天（按周的产品每 7 天，按天的短期产品到期一次还清；有还款频率列写明半月、双周、按周或按天的，按那个间隔）",
                        "due on the disbursement day of each following month (weekly products every 7 days; short daily products as one bullet; where a payment-frequency column says semi-monthly, bi-weekly, weekly or daily, at that spacing)"),
 "ledger_due_first": ("应还日取贷款清单的「{col}」：第一期就是这个日期，之后每月同一天（写明按周、半月等还款频率的，按那个间隔）",
                      "due dates come from '{col}' in your loan list: the first installment falls due on that date and each later one a month after the one before (or at the payment frequency's spacing, such as weekly or semi-monthly)"),
 "ledger_due_last": ("应还日取贷款清单的「{col}」：最后一期就是这个日期，往前每月一期（写明按周、半月等还款频率的，按那个间隔）",
                     "due dates come from '{col}' in your loan list: the last installment falls due on that date and each earlier one a month before the next (or at the payment frequency's spacing, such as weekly or semi-monthly)"),
 "ledger_how_list": ("每期应还额取贷款清单的「{col}」，超出本金的部分算利息", "the installment is '{col}' from your loan list; what exceeds principal counts as interest"),
 "ll_partial": ("贷款清单的「{col}」有 {n} 笔贷款（{pct}）为空或和放款日、期限对不上，这些贷款按默认方式排还款计划。",
                "'{col}' in the loan list is blank or does not fit the disbursement date and term for {n} loans ({pct}); their schedule uses the default."),
 "ll_unused": ("贷款清单里的{cols}这次没有用到：你方文件里已有{what}。", "{cols} in the loan list were not needed: your files already have {what}."),
 "ll_what_full": ("逐期还款计划", "the repayment schedule"), "ll_what_snap": ("每月贷款状态", "monthly loan status"),
 "cycle_from_1": ("「{col}」最小值是 1、没有 0，所以按「这是该借款人的第几笔贷款」理解：1 = 第一笔（新客），2 及以上 = 老客；这样算新客占 {new}。",
                  "'{col}' starts at 1 with no 0, so it is read as the loan's number for that borrower: 1 = first loan (new customer), 2 or more = repeat customer; that makes {new} of loans new customers."),
 "term_from_due": ("放款表没有期限列，期限按「{col}」（到期日）和放款日之间相差的月数推出（主要期限：{mix}）。如果「{col}」不是最后一期的到期日，请告诉我们。",
                   "The loan file has no term column, so each loan's term was worked out as the months between its disbursement date and '{col}' (the maturity date); main terms: {mix}. If '{col}' is not the last installment's due date, please tell us."),
 "term_due_partial": ("有 {n} 笔贷款（{pct}）的「{col}」为空或不晚于放款日，推不出期限，按期限分组时归入「其他」。",
                      "{n} loans ({pct}) have '{col}' blank or not after the disbursement date, so their term could not be worked out; they count as 'other' when results are split by term."),
 "term_due_first": ("「{col}」看起来是第一期应还日，推不出期限。", "'{col}' looks like the first installment's due date, so it does not give the term."),
 "term_due_bad": ("「{col}」大多为空或不晚于放款日，推不出期限。", "'{col}' is mostly blank or not after the disbursement date, so it does not give the term."),
 "term_due_short": ("「{col}」大多在放款后一个月左右，分不清是第一期应还日还是一个月到期的贷款，所以没有用来推期限；有期限列的话请一起发。",
                    "'{col}' is mostly about a month after disbursement, which could be the first due date or a one-month loan, so it was not used for the term; please send the term column if you have one."),
 "term_due_mismatch": ("贷款清单的期限（「{tcol}」）和到期日（「{dcol}」）有 {n} 笔贷款对不上（占能核对的 {m} 笔的 {pct}；放款日到到期日的月数和期限相差超过一个半月）：{split}。例如{ex}。常见原因是展期、改期或录入错误。诊断一律按期限列计算（期限分组{sched}），这些贷款没有改动。请告诉我们它们是展期、改期还是录入错误；如果有标记展期或重组的列，我们可以把这些贷款单独拿出来看。",
                       "In the loan list, the term ('{tcol}') and the maturity date ('{dcol}') disagree for {n} loans ({pct} of the {m} that could be checked; the months from disbursement to maturity differ from the term by more than one and a half months): {split}. For example: {ex}. The usual causes are extensions, rescheduling or entry errors. The diagnostic uses the term column throughout (term bands{sched}) and leaves these loans as they are. Please tell us whether they were extended, rescheduled or mistyped; if a column marks extended or restructured loans, we can look at them separately."),
 "term_due_split": ("{nl} 笔到期日比期限晚、{ns} 笔比期限早", "for {nl} the maturity is later than the term implies, for {ns} earlier"),
 "term_due_split_late": ("都是到期日比期限晚", "in all of them the maturity is later than the term implies"),
 "term_due_split_early": ("都是到期日比期限早", "in all of them the maturity is earlier than the term implies"),
 "term_due_ex": ("「{id}」期限 {t}、到期日在放款后 {m} 个月", "'{id}' has a term of {t} but matures {m} months after disbursement"),
 "term_due_sched_ledger": ("和还款计划的期数；这些贷款的还款计划不按到期日对齐", " and the number of installments; these loans' schedules are not lined up to the maturity date"),
 "term_due_notmat_ledger": ("，对不上的贷款的还款计划也不按这一列对齐", "; the loans that disagree do not have their schedules lined up to this date"),
 "term_due_notmat": ("贷款清单的「{dcol}」有 {n} 笔贷款和期限（「{tcol}」）对不上（占能核对的 {m} 笔的 {pct}），而且{why}，所以这一列可能不是最后一期的到期日（比如是下一期应还日、状态日，或最近一次改期后的日期）。诊断按期限列计算{sched}。请告诉我们这一列是什么日期。",
                     "In the loan list, '{dcol}' disagrees with the term ('{tcol}') for {n} loans ({pct} of the {m} that could be checked), and {why}, so this column is probably not the last installment's due date (it may be the next due date, a status date, or the date after the latest rescheduling). The diagnostic uses the term column{sched}. Please tell us what this date is."),
 "term_due_why_most": ("对不上的占多数", "most loans disagree"),
 "term_due_why_month": ("对不上的日期集中在 {mon}", "the dates that disagree are bunched in {mon}"),
 "ledger_how_total": ("每期应还额 = 贷款清单的「{col}」（全部应还总额）÷ 期数，超出本金的部分算利息", "the installment is '{col}' (the total to repay) from your loan list divided by the number of installments; what exceeds principal counts as interest"),
 "ledger_noterm": ("有 {n} 笔贷款没有期限，按 1 个月一次还清反推。", "{n} loans have no term; treated as a one-month bullet."),
 "path_status": ("数据路径：只有贷款当前状态（截至 {d}）。能出各批次当前的逾期比例和当前逾期档位分布；批次曲线、首期逾期和迁徙率需要历史数据，现在算不了。补上还款明细或每月状态表就能出完整结果。",
                 "Data path: current loan status only (as of {d}). We can show each vintage's current delinquency and today's DPD buckets; vintage curves, FPD and roll rates need history. Send repayment detail or monthly status tables for the full picture."),
 "int_yes": ("收益指标用每月实收利息算", "yield uses the monthly interest collected"),
 "int_no": ("没有实收利息，收益和净利差也算不了", "and without interest collected there is no yield or net margin"),
 "snap_closed": ("有 {n} 笔贷款在某个月之后不再出现在月度状态表里：其中 {po} 笔最后一次出现时逾期不到 90 天，按已结清处理；{wo} 笔最后一次出现时已逾期 90 天以上，按核销处理。请确认月度表是不是只列在贷的贷款。",
                 "{n} loans drop out of the monthly status tables: {po} were less than 90 days late when last seen and are treated as paid off; {wo} were 90+ days late and are treated as written off. Please confirm the monthly tables list only open loans."),
 "snap_never": ("有 {n} 笔贷款在状态表里从没出现过（放款在第一张状态表之后），按已结清处理。", "{n} loans never appear in the status tables although disbursed after the first one; treated as paid off."),
 "snap_before": ("有 {n} 笔贷款放款早于第一张状态表，之前的月份没有数据，批次曲线从有数据的月份开始。", "{n} loans were disbursed before the first status table; their curves start when data starts."),
 "snap_gaps": ("状态表缺这些月份：{months}。这几个月不出数。", "Status tables are missing these months: {months}; no figures for them."),
 "snap_absent": ("有 {n} 笔贷款不在当前状态表里，按已结清处理。请确认状态表是不是只列在贷的贷款。", "{n} loans are not in the status table; treated as paid off. Please confirm it lists only open loans."),
 "snap_dates": ("状态日期按 {how} 确定。", "Status dates taken from {how}."),
 "snap_dates_sheet": ("sheet/文件名里的月份", "the month in each sheet or file name"),
 "snap_dates_col": ("状态日期列", "the status date column"),
 "snap_dates_asof": ("数据截止日（所有行同一天）", "the data date (one date for all rows)"),
 "status_unrec": ("{file} 的状态列有 {n} 行（{pct}）的写法认不出来（这些贷款先不算），例如：{vals}。请告诉我们这些状态各代表逾期多少天；如果是 Kol 分级，可能要换 --kol-scheme 或在对照表里补上。",
                  "{n} rows ({pct}) in the status column of {file} use words we don't recognise, e.g. {vals}. Please tell us how many days late each means."),
 "status_unrec_hist": ("{file} 的状态列有 {n} 行（{pct}）的写法认不出来，例如：{vals}。逾期是按还款记录算的，所以这些行只是不参加和状态列的核对，贷款照常进报告。请告诉我们这些状态的意思。",
                       "{n} rows ({pct}) in the status column of {file} use words we don't recognise, e.g. {vals}. Lateness comes from the repayment records, so these rows are only left out of the status cross-check and the loans stay in the report. Please tell us what these statuses mean."),
 "status_unrec_est": ("{file} 的状态列有 {n} 行（{pct}）没写逾期几天（或写法认不出来），例如：{vals}。这些贷款的逾期天数按已还总额估算（见下一条）。请告诉我们这些状态的意思。",
                      "{n} rows ({pct}) in the status column of {file} don't say how many days late (or use words we don't recognise), e.g. {vals}. Their days late are estimated from the total paid (next item). Please tell us what these statuses mean."),
 "est_dpd": ("没有还款明细，所以 {n} 笔贷款在数据日（{d}）的逾期天数是估算的：按放款日、期限和还款频率重建还款计划（{how}），把「{paid}」（已还总额）从最早一期往后冲，第一期到期没还够的应还日到数据日的天数，就是逾期天数（估出逾期 30 天以上的 {late} 笔）。这是估算：部分还款、罚息和费用都会让它有偏差，各批次的当前逾期率请当作大致水平看；要准确的数字请发还款明细或每月状态表。",
             "There is no repayment detail, so the days late of {n} loans on the data date ({d}) are estimated: each loan's schedule is rebuilt from its disbursement date, term and payment frequency ({how}), '{paid}' (the total paid) is applied to it oldest installment first, and the days from the first installment due and not covered to the data date are its days late ({late} loans come out 30+ days late). It is an estimate: partial payments, penalties and fees all shift it, so read each vintage's current delinquency as a rough level; send repayment detail or monthly status tables for exact figures."),
 "est_dpd_last": ("有 {n} 笔贷款的「{col}」（最近还款日）和估算对不上：60 天以上没还款却估成逾期不到 30 天，或者最近 30 天内还过款却估成逾期 90 天以上。可能是提前多还了、或者「已还」里含罚息和费用；分析师可以抽几笔核对。",
                  "For {n} loans '{col}' (latest payment) disagrees with the estimate: no payment for 60+ days but under 30 days late, or a payment in the last 30 days but 90+ days late. Prepayments, or penalties and fees inside the total paid, can do this; the analyst can check a few."),
 "est_bal_total": ("「{col}」看起来是剩下的应还总额（本金 + 利息，{n} 笔和重建计划的剩余应还总额对得上），所以这些贷款的余额改用重建计划里还没还的本金。请确认这一列的含义。",
                   "'{col}' looks like what is left of the total to repay (principal + interest; {n} loans match the rebuilt schedule's remaining total), so these loans' balance is the principal not yet repaid on the rebuilt schedule. Please confirm what the column holds."),
 "est_how_rate": ("每期应还 = 本金 ÷ 期数 + 按合同利率算的利息", "each installment = principal / number of installments + interest at the contract rate"),
 "status_unknown_days": ("有 {n} 行只写了「逾期」，没写逾期几天，先按逾期 1–30 天算，DPD30+ 可能偏低。", "{n} rows say only 'overdue' with no days; counted as 1–30 days late, so DPD30+ may be understated."),
 "status_scheme": ("状态是五级分类（Kol），按 {scheme} 口径的默认对照表换算成逾期档位，请和你方确认：{table}。（分析师：对照表在 template/kol_mapping.csv，客户确认的版本用 --kol-map 传入。）",
                   "Statuses are collectibility grades (Kol), mapped with the default {scheme} table; please confirm: {table}. (Analyst: table in template/kol_mapping.csv; pass the client's confirmed version with --kol-map.)"),
 "bal_est": ("没有剩余本金，按等额本息还款计划估算（逾期的贷款按欠的期数往回推）。逾期比例按估算余额算，请尽量补剩余本金。",
             "No remaining principal; estimated from an equal-installment schedule (late loans rolled back by the months owed). Please send the remaining principal if you can."),
 "term_plaus": ("期限没写单位，按数值判断为「{unit}」（中位数 {med:g}）。请确认。", "Loan term has no unit; judged to be {unit} from its values (median {med:g}). Please confirm."),
 "term_vals": ("取自期限里写的单位，如「{ex}」", "units written in the term values, e.g. '{ex}'"),
 "bad_orig_dates": ("有 {n} 笔贷款的放款日期不可能是对的（例如 {ex}：晚于今天或早于 1990 年，多半是打错了），没有用。请改正后再跑。",
                    "{n} loans have a disbursement date that can't be right (e.g. {ex}: after today or before 1990, most likely typos); they were left out. Please correct them and run again."),
 "paid_from_balance": ("{file} 只记了每次收款后的余额「{col}」，没有收款金额；每笔收款按余额比上一行少了多少算（{n} 笔贷款），每笔贷款的第一笔按贷款清单写的每期应还额算（清单没写就按它平常每次少的数）。请确认。",
                      "{file} keeps only the balance left after each payment ('{col}'), not the amount paid; each payment was taken as the drop in balance from the row before ({n} loans), and each loan's first payment as the installment in the loan list (or, where it gives none, as the loan's usual drop). Please confirm."),
 "loan_grid": ("{file} 每一列是一笔贷款（表头是贷款编号），每一行是一天；每个填了数的格子按一笔收款读（{k} 笔，{n} 笔贷款）。请确认。",
              "{file} has one column per loan (the loan number as the header) and one row per day; each filled cell was read as one payment ({k} payments, {n} loans). Please confirm."),
 "neg_flipped": ("收款金额「{col}」几乎全是负数（{n} 行），看起来是按「从贷款账户出去」记的符号，已按正数读成收款。请确认。",
                 "The amounts in '{col}' are nearly all negative ({n} rows), as a ledger that signs money leaving the loan account writes them; they were read as payments. Please confirm."),
 "rate_is_amount": ("「{col}」里写的是钱数，不是利率：它随放款金额变大，约占放款额的 {r}%。已按整笔贷款的利息金额读，再按期限换算成年利率。请确认。",
                    "'{col}' holds amounts of money, not rates: it grows with the amount lent, at about {r}% of it. It was read as the interest for the whole loan and turned into a yearly rate over the term. Please confirm."),
 "rate_plaus": ("利率没写单位，没有还款计划可反推，按数值大小判断为「{unit}」（中位数 {med:g}）。请确认。",
                "Interest rate has no unit and no schedule to check against; judged to be {unit} from its size (median {med:g}). Please confirm."),
 "rate_vals": ("利率单位取自利率里写的单位（如「2%/bulan」）", "unit written in the rate values"),
 "rate_hdr": ("列名提示", "column name"),
 "loan_opt_missing": ("放款表缺「{field}」（{zh}），这条路径不影响开工，但{why}。", "The loan file is missing '{field}'; this path can still run, but {why}."),
 "why_rate": ("没法按利率分析定价", "pricing can't be analysed"),
 "why_term": ("没法按期限拆分", "results can't be split by term"),
 "int_missing": ("还款表没有利息列（{f}），先按 0 处理：逾期可以算，收益和净利差算不了。", "The repayment file has no interest columns ({f}); treated as 0, so delinquency works but yield and margin do not."),
 "inst_derived": ("还款表没有期数列，按同一笔贷款的应还日先后编号。", "No installment number column; numbered by due date within each loan."),
 "dup_same": ("同一笔贷款在 {n} 行重复出现（多个 sheet 或每期一行），内容一致，只保留一行。", "{n} repeated rows for the same loan (several sheets or one row per installment) agree with each other; kept one."),
 "date_mixed": ("{file} 的「{field}」混了几种日期写法：{fmt}，都已读出。", "{file}.{field} mixes date formats: {fmt}; all were read."),
 "date_order_mixed": ("{file} 的「{field}」有的像日/月/年、有的像月/日/年，按多数（{use}）读取，少数会读错。请确认。",
                      "{file}.{field} has values that only fit day/month/year and others that only fit month/day/year; read as the majority ({use}). Please confirm."),
 "num_mult": ("{file} 的「{field}」有 {n} 个值带「jt/rb/k」等单位，已换算。", "{n} values in {file}.{field} carry units such as jt/rb/k; converted."),
 "num_bad_ex": ("例如：{vals}", "e.g. {vals}"),
})

# Indonesian (Bahasa Indonesia) texts for --lang id. Keys missing here fall back to English.
# Terms follow Lenty's Indonesian materials (sample report, data template, data security note).
M_ID = {
 "title": "Laporan penerimaan data",
 "ready": "Analisis bisa dimulai. Poin di bawah adalah definisi yang perlu dikonfirmasi; tidak menghalangi analisis dimulai.",
 "not_ready": "Analisis belum bisa dimulai: selesaikan dulu poin bertanda WAJIB.",
 "must": "WAJIB", "confirm": "MOHON KONFIRMASI", "fyi": "INFO",
 "missing_req": "{file} tidak memiliki kolom wajib '{field}' ({en}). {near}Tambahkan kolom ini, atau beri tahu kami kolom mana yang dimaksud.",
 "pii_dropped": "Kolom '{cols}' di {file} tampak berisi data pribadi dan dibuang dari semua output. Beri tahu kami jika ini keliru.",
 "unmapped": "Kolom berikut di {file} tidak dipakai: {cols}. Jika salah satunya adalah kolom yang kami perlukan, beri tahu kami.",
 "dup_key": "{file} memiliki {n} nilai {what} ganda; setiap nilai hanya boleh muncul sekali.",
 "bad_dates": "{n} nilai ({pct}) di {file}.{field} bukan tanggal.",
 "bad_nums": "{n} nilai ({pct}) di {file}.{field} bukan angka.",
 "date_fmt": "{file}.{field} dibaca sebagai {fmt}.",
 "date_ambig": "Hari dan bulan di {file}.{field} tidak bisa dibedakan; dibaca sebagai {use}. Mohon konfirmasi.",
 "num_fmt_id": "{file}.{field} memakai titik untuk ribuan dan koma untuk desimal; dibaca dengan cara itu.",
 "nonpos_amt": "{n} pinjaman bernominal nol atau negatif dan dikeluarkan.",
 "noamt_loans": "{n} pinjaman tidak punya nominal (kosong atau tidak terbaca) dan dikeluarkan.",
 "rate_unit": "Satuan bunga dianggap {unit} ({how}); dikonversi ke % per tahun (sederhana: per bulan × 12, per hari × 365).",
 "rate_unit_unclear": "Satuan bunga tidak bisa ditentukan: cicilan pertama menyiratkan {impl:.1f}% per tahun, yang tidak cocok dengan satuan mana pun di kolom bunga. Sementara dianggap % per tahun; mohon konfirmasi.",
 "rate_vs_impl": "Cicilan pertama menyiratkan median {impl:.1f}% per tahun; median bunga kontrak {rate:.1f}%.",
 "term_unit": "Tenor dianggap dalam satuan {unit} ({how}).",
 "freq": "Frekuensi cicilan: {freq} (median jarak {gap:.0f} hari).",
 "freq_note": "Bukan bulanan. MOB tetap dihitung per bulan kalender dan FPD dari tanggal jatuh tempo pertama; jelaskan hal ini saat membahas hasil.",
 "amount_scale": "Median nominal pinjaman {med:,.0f}. Jika mata uangnya rupiah, angka ini mungkin dalam ribuan; mohon konfirmasi (perbaiki dengan --amount-scale 1000).",
 "asof": "Tanggal data dianggap {d} ({how}). Tabel bulanan dihitung sampai {e}.",
 "asof_guess": "Tanggal data ditebak dari tanggal bayar terakhir; mohon beri tahu tanggal penarikan data yang tepat.",
 "orphan_rep": "{n} pinjaman di file angsuran tidak ada di file pinjaman; diabaikan.",
 "orphans_many": "{n} pinjaman di data {file} tidak ada di daftar pinjaman, yang hanya berisi {k} pinjaman. Jika daftar pinjaman hanya memuat pinjaman yang belum lunas, pinjaman yang sudah lunas tertinggal dan semua rasio keterlambatan jadi terlalu tinggi. Mohon ekspor semua pinjaman (termasuk yang lunas dan dihapusbukukan) lalu jalankan lagi; jika nomor-nomor itu memang bukan pinjaman Anda, abaikan saja.",
 "ids_nomatch": "{n} dari {m} nomor pinjaman di data {file} tidak ada di daftar pinjaman (misalnya {ex}, sedangkan daftar pinjaman menulis {exl}), sehingga sebagian besar pinjaman tidak cocok dengan angsuran mana pun. Laporan akan menganggap hampir semua pinjaman tidak pernah dibayar, jadi proses berhenti di sini. Mohon beri tahu bagaimana nomor pinjaman di kedua file saling berhubungan, atau ekspor angsuran dengan nomor pinjaman yang sama.",
 "no_orig_date": "{n} baris di daftar pinjaman tidak punya tanggal pencairan ('{col}' kosong){vals}; tampaknya ini pengajuan yang tidak pernah dicairkan (menunggu persetujuan, ditolak atau dibatalkan) dan tidak dihitung. Jika sebenarnya sudah dicairkan, mohon lengkapi tanggalnya.",
 "no_orig_vals": ", sebagian besar berstatus {vals}",
 "restructured": "{n} pinjaman adalah pinjaman yang direstrukturisasi, dijadwal ulang, atau dibiayai ulang dengan nomor baru ('{col}' berisi nomor pinjaman asal; {m} pinjaman asal). Masing-masing dihitung bersama pinjaman asalnya: bulan dan nilai pencairan pinjaman asal, dengan jadwal baru menyambung di belakangnya, bukan sebagai pencairan baru; angsuran pinjaman asal yang belum dibayar saat pinjaman baru dimulai dihitung menunggak sampai hari itu, lalu digantikan jadwal baru.",
 "cancelled_rows": "{n} angsuran ditandai batal dan tidak pernah dibayar; angsuran ini tidak lagi terutang dan tidak dihitung sebagai tunggakan.",
 "ids_by_file": "{n} daftar pinjaman diberi nomor masing-masing: {shared} nomor pinjaman muncul di lebih dari satu daftar dan merupakan pinjaman yang berbeda. Setiap daftar pinjaman dipasangkan dengan file lain berdasarkan sisa nama filenya, dan nomor pinjaman diberi awalan nama itu (misalnya {ex}). Beri tahu kami jika ada pasangan yang salah.",
 "reversed_pay": "{file} berisi {n} angsuran dengan pembatalan (nilai negatif, biasanya pembayaran yang ditolak atau dibatalkan): nilainya dijumlahkan bersih, dan angsuran dihitung lunas pada hari terakhir jumlahnya menutupi tagihan.",
 "asof_how_rp": "tanggal pembayaran terakhir di file angsuran",
 "cutoff_mismatch": "Kedua file berakhir pada tanggal yang berbeda: pembayaran terakhir di file angsuran pada {rp}, pencairan terakhir di daftar pinjaman pada {lo}, jadi file angsuran tampaknya diekspor lebih awal. Agar pembayaran yang belum tercatat tidak terbaca sebagai tunggakan, tanggal data diambil {rp} dan tabel bulanan sampai {e}; {n} pinjaman yang dicairkan setelah {rp} tidak dihitung. Jika file angsuran sebenarnya sudah terbaru, mohon berikan tanggal data yang tepat (--as-of).",
 "wo_register": "{file} adalah daftar hapus buku: tanggal dan nilai hapus buku {n} pinjaman dipasangkan ke daftar pinjaman{out}.",
 "wo_register_out": "; {m} lainnya tidak ada di daftar pinjaman (tanpa tanggal dan nilai pencairan) dan tidak dihitung",
 "wo_only": "{n} pinjaman yang sudah dihapus buku tidak punya baris angsuran (kemungkinan dipindahkan dari sistem saat dihapus buku). Pinjaman ini dihitung menunggak sejak {d} hari sebelum tanggal hapus bukunya dan dihapus buku pada tanggal itu; pokok yang sudah dibayar sebelumnya = nilai pinjaman dikurangi pokok yang dihapus buku, atau nol jika nilainya tidak ada. FPD dan bunga pinjaman ini tidak bisa diukur.",
 "no_rep": "{n} pinjaman ({pct}) tidak punya baris angsuran dan dikeluarkan; mohon tambahkan jadwal angsurannya.",
 "no_first": "{n} pinjaman tidak punya cicilan ke-1; FPD tidak menghitung pinjaman ini.",
 "gaps": "{n} pinjaman memiliki nomor cicilan yang tidak berurutan.",
 "sched_mismatch": "{n} pinjaman ({pct}) memiliki total pokok terjadwal yang berbeda lebih dari 1% dari nominal pinjaman (median rasio {ratio:.3f}). Nominal mungkin sudah dipotong biaya, atau jadwal memuat biaya. Mohon konfirmasi.",
 "due_before_orig": "{n} cicilan jatuh tempo sebelum pinjaman dicairkan.",
 "paid_before_orig": "{n} pembayaran bertanggal sebelum pencairan; dihitung pada bulan pencairan.",
 "paid_after_asof": "{n} pembayaran bertanggal setelah tanggal data; dianggap belum dibayar.",
 "paid_no_date": "{n} cicilan menunjukkan pokok dibayar tanpa tanggal bayar; dianggap belum dibayar. Mohon lengkapi tanggalnya.",
 "partial": "{n} cicilan dibayar sebagian. Menurut aturan Lenty, cicilan ini tetap dianggap belum lunas dan keterlambatannya terus dihitung.",
 "overpaid": "{n} cicilan menunjukkan pokok dibayar lebih besar dari tagihan (kemungkinan pelunasan dipercepat dicatat pada satu cicilan).",
 "unpaid_marker": "Tanggal bayar untuk cicilan yang belum dibayar ditulis sebagai: {vals}; semuanya dianggap kosong.",
 "writeoff": "Aturan hapus buku: {rule}. Saldo yang dihapus buku tetap di DPD180+; uang yang masuk sesudahnya dihitung sebagai pemulihan.",
 "writeoff_dpd": "dihapus buku pada akhir bulan pertama dengan DPD di atas {d}",
 "writeoff_date": "tanggal hapus buku dari data Anda",
 "late_loans": "{n} pinjaman dicairkan setelah bulan penuh terakhir dan belum punya baris bulanan.",
 "snapshot_agree": "Posisi akhir bulan vs hasil hitung ulang dari angsuran: saldo sama pada {bal} baris, kelompok DPD sama pada {bkt}.",
 "snapshot_agree_nobal": "Posisi akhir bulan vs hasil hitung ulang dari angsuran: kelompok DPD sama pada {bkt} baris (posisi akhir bulan tidak memuat saldo untuk dibandingkan).",
 "snapshot_agree_ledger": "Pembayaran masuk dialokasikan ke cicilan tertua lebih dulu, sehingga peminjam yang membayar satu cicilan terlambat lalu terus membayar tepat waktu tampak tertunggak hanya pada cicilan terakhir; jika tabel status Anda menghitung keterlambatan tiap cicilan secara terpisah, kelompok DPD akan berbeda. Beri tahu kami jika tabel status yang harus dipakai.",
 "snapshot_kol": "Posisi akhir bulan hanya berisi kolektibilitas, tanpa hari keterlambatan; dikonversi dengan ketentuan {scheme}. Mohon konfirmasi.",
 "markup_check": "Cek mandiri pada MOB{mob}: 12 × Markup / Durasi = {impl:.1f}% vs bunga kontrak tertimbang {rate:.1f}%. {verdict}",
 "markup_ok": "Selisihnya kecil; saldo dan bunga tampak konsisten.",
 "markup_flat": "Bunga kontrak bersifat flat (bunga sama setiap cicilan); sebagai bunga efektif sekitar {eff:.1f}%. Angka hasil hitung berada di antara keduanya (gagal bayar menurunkannya), jadi saldo dan bunga tampak konsisten.",
 "markup_bad": "Selisihnya jauh; periksa kolom saldo atau bunga dibayar.",
 "small_cells": "Sel dengan kurang dari 30 pinjaman tidak ditampilkan.",
 "near": "Kolom yang paling mirip adalah {cols}, tetapi kami belum yakin. ",
 "unreadable": "{file} tidak bisa dibaca ({err}). Mohon simpan sebagai xlsx atau csv lalu kirim lagi.",
 "hdr_scale_n": "Nama kolom berikut menyebut satuan nominal (ribuan, puluh ribuan atau jutaan), jadi nominalnya dikonversi: {cols}. Jika keliru, jalankan ulang dengan --amount-scale 1.",
 "hdr_scale": "Nama kolom '{col}' menyebut nominal dalam ribuan, puluh ribuan atau jutaan, jadi semua nilainya dikalikan {n}. Jika keliru, jalankan ulang dengan --amount-scale 1.",
 "sci_ids": "{pct} ID pinjaman di {file} berbentuk seperti 1.23E+11: Excel mengubah ID panjang menjadi angka, sehingga tidak lagi cocok dengan file lain. Mohon ekspor kolom ID sebagai teks (atau pakai CSV langsung dari sistem, tanpa dibuka dan disimpan ulang di Excel).",
 "ids_aligned": "ID pinjaman di data {file} ditulis berbeda dari daftar pinjaman ({how}, misalnya {ex}); {n} pinjaman dicocokkan setelah perbedaan itu diabaikan. Mohon konfirmasi bahwa ID-nya sama.",
 "table_blocks": "{file} terbagi dalam {n} blok dengan baris judul kolom diulang sebelum setiap blok ({r} baris) dan {ti} baris judul blok; baris-baris itu bukan data sehingga tidak dipakai, dan semua blok dibaca sebagai satu tabel.",
 "split_pay": "{file} memiliki {n} cicilan yang dibayar beberapa kali, satu baris per pembayaran ({rows} baris): pembayarannya dijumlahkan, dan cicilan dianggap lunas pada hari jumlahnya mencapai tagihan.",
 "wide_tracker": "{file} memiliki satu blok kolom per cicilan ({cols}, sampai {n} cicilan); diubah menjadi satu baris per cicilan sebelum dibaca.",
 "day_grid": "{file} adalah tabel setoran harian (satu baris per pinjaman, satu kolom per tanggal); diubah menjadi satu pembayaran per sel terisi sebelum dibaca ({k} pembayaran), bertanggal sesuai kolomnya (tanggal di kolom, atau bulan di nama sheet atau file ditambah hari di kolom), {m}; baris dan kolom total tidak dipakai. Mohon konfirmasi bahwa setiap sel adalah uang yang diterima hari itu.",
 "xl_errors": "{n} sel di {file} berisi galat rumus Excel ({ex}): rumusnya sudah rusak sebelum diekspor, jadi sel-sel ini dibaca kosong. Jika ada di kolom penting (nominal, tanggal, nomor pinjaman), mohon perbaiki rumusnya lalu ekspor lagi.",
 "day_grid_no_month": "{file} tampaknya tabel setoran harian (satu kolom per tanggal), tetapi nama sheet maupun nama file tidak menyebut bulannya, jadi tidak dipakai. Mohon beri nama setiap sheet sesuai bulannya (misalnya '2026-11' atau 'November 2026') lalu jalankan lagi.",
 "due_split": "Jadwal hanya berisi total tagihan per cicilan ({col}): pokok per cicilan diambil dari nominal pinjaman ÷ jumlah cicilan, sisanya sebagai bunga.",
 "country_guess": "Negara tidak disebutkan; nominal dan nama kolom menunjukkan {c} (dipakai untuk tanggal yang ambigu dan perbandingan industri). Jika keliru, jalankan ulang dengan --country.",
 "term_mixed": "Tenor memakai satuan yang berbeda-beda; setiap pinjaman memakai satuannya sendiri: {mix}.",
 "cancelled": "{n} pinjaman berstatus batal atau ditolak ({vals}); dianggap tidak pernah dicairkan dan dikeluarkan.",
 "open_only": "Daftar status ini tampaknya hanya memuat pinjaman yang masih berjalan (tidak ada yang lunas), padahal sebagian vintage sudah melewati tenornya: pinjaman yang sudah lunas tidak ada, sehingga vintage lama tampak lebih buruk dan jumlah pinjamannya lebih sedikit. Mohon kirim daftar pinjaman lengkap termasuk yang sudah lunas, atau riwayat status bulanan.",
 "tenure_flag": "Nasabah baru atau berulang diambil dari kolom ya/tidak '{col}', ditafsirkan dari namanya sebagai: ya = {yes}. Beri tahu kami jika terbalik.",
 "tenure_new": "nasabah baru", "tenure_repeat": "nasabah berulang",
 "seg_cols": "Kolom daftar pinjaman ini juga dipakai untuk membandingkan pinjaman: {cols}.",
 "old_xls": "{file} adalah file Excel lama (.xls). Untuk membacanya perlu paket Python xlrd (pip install xlrd), atau simpan sebagai .xlsx di Excel lalu jalankan lagi.",
 "no_tables": "Tidak ditemukan tabel data.",
 "no_loans_left": "Tidak ada pinjaman yang bisa dipakai setelah pemeriksaan ({why}). Mohon periksa apakah ID pinjaman sama di semua file.",
 "paydate_by_values": "{file} tidak punya kolom tanggal bayar yang jelas; '{col}' diambil sebagai tanggal bayar berdasarkan isinya.",
 "sheets_same": "{file} ({n} sheet dengan kolom yang sama)",
 "paid_split": "File angsuran hanya berisi satu total dibayar per cicilan ({col}), tidak terpisah antara pokok dan bunga: dipisah dengan bunga lebih dulu, lalu pokok; kelebihan di atas tagihan cicilan (denda, biaya) tidak dihitung.",
 "paid_status": "File angsuran tidak berisi nominal dibayar; cicilan berstatus {vals} dianggap lunas (tanggal bayar dari {pd}).",
 "arrears_months": "Tabel status tidak berisi hari keterlambatan, jadi jumlah bulan tunggakan ({col}) dikonversi: tunggakan k bulan dihitung 30×k−15 hari, yang jatuh di kelompok 30 hari yang benar. Kelompoknya tepat; jumlah harinya perkiraan.",
 "bal_interest": "{n} pinjaman ({pct}) pertama kali muncul dengan saldo ({col}) di atas nominal pinjaman, median {ratio:.2f}x nominal, yang cocok dengan pokok ditambah bunga kontrak ({exp:.2f}x): kolom ini adalah total piutang termasuk bunga yang belum jatuh tempo, bukan sisa pokok. Sudah dikonversi ke pokok dengan dasar flat (saldo ÷ (1 + bunga per tahun × tenor)). Mohon konfirmasi.",
 "bal_over": "{n} pinjaman ({pct}) pertama kali muncul dengan saldo ({col}) di atas nominal pinjaman (median {ratio:.2f}x). Saldo mungkin memuat bunga, biaya atau denda, sehingga rasio keterlambatan terlihat lebih tinggi; mohon konfirmasi isi kolom ini.",
 "freq_col": "Frekuensi pembayaran diambil dari '{col}': {freq}.",
 "aging_used": "{file} adalah laporan umur piutang (aging) format lebar: saldo setiap pinjaman ada di kolom kelompok keterlambatannya ({cols}); dibaca sebagai status terkini per {d}.",
 "aging_unused": "{file} adalah laporan umur piutang (aging); yang dipakai adalah riwayat pembayaran masuk, dan laporan aging hanya untuk cek silang: porsi saldo DPD30+ {a} di laporan aging vs {b} hasil hitung ulang dari pembayaran masuk pada akhir bulan yang sama.",
 "table_skipped": "{file} tidak tampak seperti tabel pinjaman, angsuran, atau status (kolom: {cols}); tidak dipakai.",
 "header_row": "{file}: {n} baris judul di atas header dilewati.",
 "header_rows_many": "{n} tabel memiliki baris judul di atas header; dilewati.",
 "encoding": "{file} bukan UTF-8; dibaca sebagai {enc}.",
 "total_rows": "{n} baris total/subtotal dan baris tanpa ID pinjaman dilewati.",
 "channels_summed": "{file} tidak punya kolom nominal sendiri, tetapi memecah setiap pembayaran menurut cara bayarnya ({cols}); kolom-kolom itu dijumlahkan sebagai uang yang diterima. Mohon konfirmasi.",
 "dates_no_year": "Tanggal di '{col}' pada {file} tidak menyebut tahun (misalnya Jun 01); tahunnya diambil dari bulan di nama sheet atau file. Mohon konfirmasi.",
 "overlap_rows": "{a} dan {b} tanggalnya tumpang tindih ({d0} sampai {d1}), dan {n} pembayaran di {b} pada tanggal-tanggal itu sama persis dengan baris di {a}: tampaknya dua ekspor yang tumpang tindih, jadi masing-masing dihitung sekali. Mohon konfirmasi.",
 "filled_down_date": "{n} baris di {file} tidak punya '{col}': tampaknya lembar setoran per hari (tanggal hanya di baris pertama tiap hari), jadi tanggal di atasnya dipakai untuk baris-baris itu. Mohon konfirmasi.",
 "filled_down": "{n} baris di {file} tidak punya '{col}': tampaknya ekspor dikelompokkan per pinjaman (nomornya hanya di baris pertama tiap kelompok), jadi nomor di atasnya dipakai untuk baris-baris itu. Mohon konfirmasi.",
 "id_by_values": "{file} tidak punya kolom ID pinjaman yang jelas; '{col}' diambil sebagai ID pinjaman karena {pct} nilainya cocok dengan file pinjaman.",
 "id_by_key": "'{col}' di {file} bukan nomor pinjaman, melainkan kode internal di kolom '{kcol}' pada file pinjaman ({pct} cocok); baris-barisnya dihubungkan ke nomor pinjaman '{lid}' melalui kode itu. Mohon konfirmasi.",
 "tx_types": "{file} berisi semua jenis transaksi (kolom '{col}': {types}). Hanya pembayaran yang dihitung sebagai angsuran ({kept}); {n} baris lainnya (pencairan, pembebanan bunga atau biaya, dan sejenisnya) tidak dihitung, dan {m} penyesuaian atau pembatalan dikurangkan dari pembayaran pada hari yang sama. Mohon konfirmasi arti jenis-jenis ini.",
 "dates_from_ledger": "{n} cicilan di jadwal angsuran menunjukkan jumlah dibayar tanpa tanggal bayar (pembayaran sebagian); tanggalnya diambil dari file pembayaran, dengan pembayaran dialokasikan ke cicilan tertua lebih dulu: cicilan dianggap dibayar pada hari akumulasi pembayaran pinjaman itu menutupinya.",
 "reversed_rows": "{n} baris yang ditandai dibatalkan di kolom '{col}' tidak dihitung (transaksi asli maupun pembatalannya tidak dihitung).",
 "fuzzy_map": "Kolom berikut di {file} dicocokkan berdasarkan nama yang mirip; mohon periksa: {pairs}.",
 "loans_missing": "Tabel pinjaman tidak ditemukan (satu baris per pinjaman: ID pinjaman, tanggal pencairan, nominal). {detail}",
 "no_history": ("Kami punya data pinjaman tetapi tidak ada riwayat angsuran maupun status pinjaman terkini, jadi keterlambatan tidak bisa diukur. Salah satu dari dua ini sudah cukup untuk mulai:\n"
                "  1) rincian angsuran: satu baris per cicilan berisi cicilan ke-, tanggal jatuh tempo, pokok/bunga tagihan, tanggal bayar, pokok/bunga dibayar (paling baik);\n"
                "  2) status pinjaman terkini: hari keterlambatan atau status (lancar / terlambat sekian hari / lunas / dihapus buku) per pinjaman, sebaiknya dengan sisa pokok; riwayat status bulanan lebih baik lagi."),
 "rep_missing_field": "File angsuran tidak memiliki '{field}' ({en}). {near}",
 "path_full": "Jalur data: riwayat angsuran lengkap. Semua diagnostik tersedia (kurva vintage, FPD, roll rate, imbal hasil).",
 "path_snap": "Jalur data: tabel status bulanan ({n} bulan: {first} – {last}), tanpa riwayat per cicilan. Kurva vintage, kelompok DPD, dan roll rate tersedia; FPD tidak, {intx}.",
 "path_ledger": "Jalur data: daftar pinjaman + catatan pembayaran masuk, tanpa jadwal angsuran; jadwalnya direkonstruksi (lihat asumsi di bawah MOHON KONFIRMASI). Keterlambatan, kurva vintage, FPD, dan roll rate semuanya memakai jadwal ini.",
 "ledger_assume": "Tidak ada jadwal angsuran, jadi kami menyusunnya dengan asumsi {kind}: pokok per cicilan = nominal / jumlah cicilan, {how}; {due}. Pembayaran masuk melunasi bunga cicilan tertua lebih dulu, lalu pokoknya; satu pembayaran yang menutup seluruh sisa pokok dianggap pelunasan dipercepat. Semua hari keterlambatan berasal dari jadwal rekonstruksi ini dan akan meleset jika jadwal Anda yang sebenarnya berbeda; mohon konfirmasi cara pinjaman Anda dibayar.",
 "ledger_how_rate": "bunga per cicilan = nominal × bunga per tahun × tenor dalam tahun / jumlah cicilan",
 "ledger_how_norate": "tanpa bunga, biaya di muka (jika ada) dibagi ke semua cicilan, jika tidak hanya pokok",
 "ledger_how_payments": "cicilan diambil dari pembayaran yang paling sering untuk tiap pinjaman (tidak ada bunga yang bisa dipakai); kelebihan di atas pokok dihitung sebagai bunga",
 "ledger_check": "Cek mandiri: untuk {pct} dari {n} pinjaman dengan 3+ pembayaran masuk, pembayaran yang paling sering berselisih kurang dari 10% dari cicilan hasil rekonstruksi. Di bawah 70% berarti bunga atau cara pembayaran mungkin bukan flat; coba --ledger-install payments.",
 "ledger_neg": "{n} baris catatan pembayaran bernilai nol atau negatif (koreksi/pengembalian); dikompensasikan dengan pembayaran pinjaman yang sama pada hari itu. Mohon konfirmasi cara mencatat koreksi.",
 "ledger_nopay": "{n} pinjaman ({pct}) sama sekali tidak punya pembayaran masuk dan dianggap tidak pernah membayar. Jika catatannya belum lengkap, mohon kirim sisanya.",
 "ledger_payoff": "{n} pembayaran dianggap pelunasan dipercepat.",
 "ledger_excess": "{n} pinjaman menerima pembayaran lebih besar dari jadwal rekonstruksi; kelebihannya diabaikan (denda, biaya, bunga yang berbeda, atau pelunasan dipercepat atas sisa pokok yang lebih besar daripada yang tersirat dari jadwal flat).",
 "ledger_due_default": "jatuh tempo pada tanggal pencairan setiap bulan berikutnya (produk mingguan setiap 7 hari; produk harian jangka pendek dibayar sekaligus; jika ada kolom frekuensi pembayaran yang menyebut setengah bulanan, dua mingguan, mingguan, atau harian, mengikuti jarak itu)",
 "ledger_due_first": "jatuh tempo diambil dari kolom '{col}' di daftar pinjaman: cicilan pertama jatuh tempo pada tanggal itu, lalu setiap cicilan berikutnya satu bulan sesudahnya (atau mengikuti jarak frekuensi pembayaran, misalnya mingguan atau setengah bulanan)",
 "ledger_due_last": "jatuh tempo diambil dari kolom '{col}' di daftar pinjaman: cicilan terakhir jatuh tempo pada tanggal itu, dan setiap cicilan sebelumnya satu bulan lebih awal (atau mengikuti jarak frekuensi pembayaran, misalnya mingguan atau setengah bulanan)",
 "ledger_how_list": "nominal cicilan diambil dari kolom '{col}' di daftar pinjaman; kelebihan di atas pokok dihitung sebagai bunga",
 "ll_partial": "Kolom '{col}' di daftar pinjaman kosong atau tidak cocok dengan tanggal pencairan dan tenor untuk {n} pinjaman ({pct}); jadwal pinjaman tersebut memakai cara bawaan.",
 "ll_unused": "{cols} di daftar pinjaman tidak dipakai: file Anda sudah memuat {what}.",
 "ll_what_full": "jadwal angsuran", "ll_what_snap": "status pinjaman bulanan",
 "cycle_from_1": "Kolom '{col}' dimulai dari 1 tanpa 0, jadi dibaca sebagai pinjaman ke berapa bagi peminjam itu: 1 = pinjaman pertama (nasabah baru), 2 ke atas = nasabah berulang; dengan begitu {new} pinjaman berasal dari nasabah baru.",
 "term_from_due": "File pinjaman tidak memiliki kolom tenor, jadi tenor tiap pinjaman dihitung dari selisih bulan antara tanggal pencairan dan '{col}' (tanggal jatuh tempo akhir); tenor utama: {mix}. Jika '{col}' bukan tanggal jatuh tempo cicilan terakhir, mohon beri tahu kami.",
 "term_due_partial": "{n} pinjaman ({pct}) memiliki '{col}' kosong atau tidak setelah tanggal pencairan, jadi tenornya tidak bisa dihitung; pinjaman ini masuk 'Lainnya' saat hasil dipecah per tenor.",
 "term_due_first": "'{col}' tampaknya tanggal jatuh tempo cicilan pertama, jadi tidak bisa dipakai untuk menghitung tenor.",
 "term_due_bad": "'{col}' sebagian besar kosong atau tidak setelah tanggal pencairan, jadi tidak bisa dipakai untuk menghitung tenor.",
 "term_due_short": "'{col}' sebagian besar sekitar satu bulan setelah pencairan, bisa berarti jatuh tempo cicilan pertama atau pinjaman satu bulan, jadi tidak dipakai untuk menghitung tenor; mohon kirim kolom tenor jika ada.",
 "term_due_mismatch": "Di daftar pinjaman, tenor ('{tcol}') dan tanggal jatuh tempo ('{dcol}') tidak cocok untuk {n} pinjaman ({pct} dari {m} pinjaman yang bisa dicek; jumlah bulan dari pencairan sampai jatuh tempo berbeda lebih dari satu setengah bulan dari tenornya): {split}. Contohnya: {ex}. Penyebab yang umum adalah perpanjangan, penjadwalan ulang, atau salah input. Diagnostik memakai kolom tenor di semua perhitungan (kelompok tenor{sched}) dan pinjaman ini tidak diubah. Mohon beri tahu kami apakah pinjaman ini diperpanjang, dijadwalkan ulang, atau salah input; jika ada kolom yang menandai perpanjangan atau restrukturisasi, pinjaman ini bisa kami lihat terpisah.",
 "term_due_split": "{nl} jatuh temponya lebih lambat dari tenornya, {ns} lebih cepat",
 "term_due_split_late": "semuanya jatuh tempo lebih lambat dari tenornya",
 "term_due_split_early": "semuanya jatuh tempo lebih cepat dari tenornya",
 "term_due_ex": "'{id}' bertenor {t} tetapi jatuh tempo {m} bulan setelah pencairan",
 "term_due_sched_ledger": " dan jumlah cicilan; jadwal pinjaman ini tidak diselaraskan dengan tanggal jatuh tempo",
 "term_due_notmat_ledger": ", dan jadwal pinjaman yang tidak cocok tidak diselaraskan dengan tanggal ini",
 "term_due_notmat": "Di daftar pinjaman, '{dcol}' tidak cocok dengan tenor ('{tcol}') untuk {n} pinjaman ({pct} dari {m} pinjaman yang bisa dicek), dan {why}, jadi kolom ini kemungkinan bukan tanggal jatuh tempo cicilan terakhir (bisa jadi tanggal jatuh tempo berikutnya, tanggal status, atau tanggal setelah penjadwalan ulang terakhir). Diagnostik memakai kolom tenor{sched}. Mohon beri tahu kami tanggal apa ini.",
 "term_due_why_most": "sebagian besar pinjaman tidak cocok",
 "term_due_why_month": "tanggal-tanggal yang tidak cocok itu menumpuk di {mon}",
 "ledger_how_total": "nominal cicilan = kolom '{col}' (total yang harus dibayar) di daftar pinjaman dibagi jumlah cicilan; kelebihan di atas pokok dihitung sebagai bunga",
 "ledger_noterm": "{n} pinjaman tidak punya tenor; dianggap dibayar sekaligus dalam satu bulan.",
 "path_status": "Jalur data: hanya status pinjaman terkini (per {d}). Kami bisa menunjukkan keterlambatan terkini tiap vintage dan kelompok DPD hari ini; kurva vintage, FPD, dan roll rate memerlukan riwayat. Kirim rincian angsuran atau tabel status bulanan untuk gambaran lengkap.",
 "int_yes": "imbal hasil memakai bunga yang diterima tiap bulan",
 "int_no": "dan tanpa bunga yang diterima, imbal hasil dan margin bersih tidak bisa dihitung",
 "snap_closed": "{n} pinjaman tidak lagi muncul di tabel status bulanan: {po} terlambat kurang dari 90 hari saat terakhir terlihat dan dianggap lunas; {wo} terlambat 90+ hari dan dianggap dihapus buku. Mohon konfirmasi bahwa tabel bulanan hanya memuat pinjaman yang masih berjalan.",
 "snap_never": "{n} pinjaman tidak pernah muncul di tabel status padahal dicairkan setelah tabel pertama; dianggap lunas.",
 "snap_before": "{n} pinjaman dicairkan sebelum tabel status pertama; kurvanya dimulai saat data dimulai.",
 "snap_gaps": "Tabel status untuk bulan berikut tidak ada: {months}; tidak ada angka untuk bulan-bulan itu.",
 "snap_absent": "{n} pinjaman tidak ada di tabel status; dianggap lunas. Mohon konfirmasi bahwa tabel itu hanya memuat pinjaman yang masih berjalan.",
 "snap_dates": "Tanggal status diambil dari {how}.",
 "snap_dates_sheet": "bulan di nama setiap sheet atau file",
 "snap_dates_col": "kolom tanggal status",
 "snap_dates_asof": "tanggal data (satu tanggal untuk semua baris)",
 "status_unrec": "{n} baris ({pct}) di kolom status {file} memakai kata yang tidak kami kenali, misalnya {vals}. Mohon beri tahu berapa hari keterlambatan untuk masing-masing.",
 "status_unrec_hist": "{n} baris ({pct}) di kolom status {file} memakai kata yang tidak kami kenali, misalnya {vals}. Keterlambatan dihitung dari catatan pembayaran, jadi baris ini hanya tidak ikut dalam pencocokan dengan kolom status dan pinjamannya tetap masuk laporan. Mohon beri tahu arti status tersebut.",
 "status_unrec_est": "{n} baris ({pct}) di kolom status {file} tidak menyebut jumlah hari keterlambatan (atau memakai kata yang tidak kami kenali), misalnya {vals}. Hari keterlambatannya diperkirakan dari total yang sudah dibayar (butir berikutnya). Mohon beri tahu arti status tersebut.",
 "est_dpd": "Tidak ada rincian pembayaran, jadi hari keterlambatan {n} pinjaman pada tanggal data ({d}) diperkirakan: jadwal angsuran setiap pinjaman disusun ulang dari tanggal pencairan, tenor, dan frekuensi pembayarannya ({how}), lalu '{paid}' (total yang sudah dibayar) dialokasikan mulai dari cicilan tertua; jumlah hari dari jatuh tempo cicilan pertama yang belum tertutup sampai tanggal data adalah hari keterlambatannya ({late} pinjaman terlambat 30 hari atau lebih). Ini perkiraan: pembayaran sebagian, denda, dan biaya membuatnya bergeser, jadi baca keterlambatan saat ini per vintage sebagai tingkat kasar; kirim rincian pembayaran atau tabel status bulanan untuk angka yang tepat.",
 "est_dpd_last": "Untuk {n} pinjaman, '{col}' (pembayaran terakhir) tidak cocok dengan perkiraan: tidak ada pembayaran selama 60 hari atau lebih tetapi terlambat kurang dari 30 hari, atau ada pembayaran dalam 30 hari terakhir tetapi terlambat 90 hari atau lebih. Pelunasan lebih awal, atau denda dan biaya di dalam total yang dibayar, bisa menyebabkannya; analis dapat memeriksa beberapa pinjaman.",
 "est_bal_total": "'{col}' tampaknya sisa total yang harus dibayar (pokok + bunga; {n} pinjaman cocok dengan sisa total pada jadwal yang disusun ulang), jadi saldo pinjaman ini memakai pokok yang belum dibayar pada jadwal yang disusun ulang. Mohon konfirmasi isi kolom ini.",
 "est_how_rate": "cicilan = pokok / jumlah cicilan + bunga sesuai suku bunga kontrak",
 "status_unknown_days": "{n} baris hanya menulis 'terlambat' tanpa jumlah hari; dihitung terlambat 1–30 hari, sehingga DPD30+ mungkin terlalu rendah.",
 "status_scheme": "Status berupa kolektibilitas (Kol), dikonversi dengan tabel bawaan {scheme}; mohon konfirmasi: {table}. (Analis: tabel di template/kol_mapping.csv; berikan versi yang sudah dikonfirmasi klien dengan --kol-map.)",
 "bal_est": "Tidak ada sisa pokok; diperkirakan dari jadwal cicilan anuitas (pinjaman yang terlambat dimundurkan sesuai bulan tunggakan). Mohon kirim sisa pokok jika memungkinkan.",
 "term_plaus": "Nilai tenor tidak mencantumkan satuan; dinilai sebagai {unit} dari nilainya (median {med:g}). Mohon konfirmasi.",
 "term_vals": "satuan yang tertulis di nilai tenor, misalnya '{ex}'",
 "bad_orig_dates": "{n} pinjaman punya tanggal pencairan yang tidak mungkin benar (misalnya {ex}: setelah hari ini atau sebelum 1990, kemungkinan salah ketik); tidak dipakai. Mohon perbaiki lalu jalankan lagi.",
 "paid_from_balance": "{file} hanya mencatat saldo setelah tiap pembayaran ('{col}'), bukan nominal yang dibayar; tiap pembayaran dihitung dari turunnya saldo dibanding baris sebelumnya ({n} pinjaman), dan pembayaran pertama tiap pinjaman dari cicilan di daftar pinjaman (atau, bila tidak ada, dari penurunan biasanya). Mohon konfirmasi.",
 "loan_grid": "{file} punya satu kolom per pinjaman (nomor pinjaman sebagai judul kolom) dan satu baris per hari; tiap sel yang terisi dibaca sebagai satu pembayaran ({k} pembayaran, {n} pinjaman). Mohon konfirmasi.",
 "neg_flipped": "Nominal di '{col}' hampir semuanya negatif ({n} baris), seperti buku besar yang memberi tanda minus pada uang yang keluar dari akun pinjaman; dibaca sebagai pembayaran. Mohon konfirmasi.",
 "rate_is_amount": "'{col}' berisi jumlah uang, bukan suku bunga: nilainya naik mengikuti nominal pinjaman, sekitar {r}% darinya. Dibaca sebagai bunga untuk seluruh pinjaman lalu diubah menjadi bunga per tahun sesuai jangka waktunya. Mohon konfirmasi.",
 "rate_plaus": "Nilai bunga tidak mencantumkan satuan dan tidak ada jadwal untuk mengeceknya; dinilai sebagai {unit} dari besarnya (median {med:g}). Mohon konfirmasi.",
 "rate_vals": "satuan yang tertulis di nilai bunga",
 "rate_hdr": "nama kolom",
 "loan_opt_missing": "File pinjaman tidak memiliki '{field}'; jalur ini tetap bisa berjalan, tetapi {why}.",
 "why_rate": "harga tidak bisa dianalisis",
 "why_term": "hasil tidak bisa dipecah per tenor",
 "int_missing": "File angsuran tidak memiliki kolom bunga ({f}); dianggap 0, jadi keterlambatan bisa dihitung tetapi imbal hasil dan margin tidak.",
 "inst_derived": "Tidak ada kolom nomor cicilan; diberi nomor menurut urutan tanggal jatuh tempo di tiap pinjaman.",
 "dup_same": "{n} baris ganda untuk pinjaman yang sama (beberapa sheet atau satu baris per cicilan) isinya identik; hanya satu yang disimpan.",
 "date_mixed": "{file}.{field} mencampur beberapa format tanggal: {fmt}; semuanya terbaca.",
 "date_order_mixed": "{file}.{field} berisi nilai yang hanya cocok dengan hari/bulan/tahun dan nilai lain yang hanya cocok dengan bulan/hari/tahun; dibaca sesuai mayoritas ({use}). Mohon konfirmasi.",
 "num_mult": "{n} nilai di {file}.{field} memakai satuan seperti jt/rb/k; sudah dikonversi.",
 "num_bad_ex": "misalnya {vals}",
}

M_ID.update({
 "rekening_id": "Di {file}, '{col}' dibaca sebagai nomor rekening pinjaman (sebutan umum di koperasi) dan dipakai sebagai ID pinjaman, tidak dibuang sebagai data pribadi. Jika sebenarnya itu rekening bank peminjam, beri tahu kami.",
 "context_map": "{file} adalah catatan pembayaran (ada tanggal bayar, tanpa tanggal jatuh tempo), jadi kolom berikut dibaca sebagai nominal yang dibayar: {pairs}.",
 "journal_read": "{file} adalah jurnal akuntansi (satu baris per akun, debit dan kredit): {n} transaksi yang mendebit kas atau bank ({cash}) dan mengkredit akun pinjaman ({acc}) dibaca sebagai pembayaran, memakai kas yang diterima; pokok dan bunga di baris terpisah dihitung satu pembayaran. Dari {tx} transaksi, {rel} pencairan pinjaman, {wo} hapus buku, {zero} yang dibatalkan atau bernilai nol dan {other} lainnya (biaya dan sejenisnya) tidak dipakai. Mohon konfirmasi bahwa ini akun tempat penerimaan angsuran dicatat.",
 "custlist_read": "{file} adalah daftar transaksi per pelanggan dari software akuntansi: {n} baris yang '{col}'-nya pembayaran dibaca sebagai angsuran (jumlahnya), dan {other} baris lain ({kinds}) tidak dipakai. Mohon konfirmasi bahwa ini angsuran yang diterima.",
 "journal_cash_only": "{file} hanya berisi akun kas dan bank ({acc}), tanpa akun pinjaman: dari {n} debit (uang masuk), hanya yang deskripsinya memuat nomor pinjaman dibaca sebagai pembayaran; sisanya (simpanan, pendapatan lain) dan kredit (uang keluar) tidak dipakai. Mohon konfirmasi bahwa jumlah yang deskripsinya memuat nomor pinjaman adalah angsuran.",
 "journal_loan_only": "{file} hanya berisi akun pinjaman ({acc}): {n} kreditnya dibaca sebagai pokok yang dibayar (bunga tidak ada di akun ini) dan debitnya sebagai pencairan. Hapus buku yang dikredit ke akun ini akan terbaca sebagai pembayaran: mohon pastikan tidak ada, atau ekspor juga akun kas dan bank.",
 "journal_fee": "{file}: dalam satu pembayaran, jumlah yang dikredit ke {acc} dibaca sebagai denda keterlambatan (kolom 'Late Fee').",
 "journal_no_loan": "{file} tampaknya jurnal akuntansi ({cols}), tetapi dari {tx} transaksinya tidak ada yang mendebit kas atau bank dan mengkredit akun pinjaman, jadi pembayaran tidak ditemukan. Mohon beri tahu akun mana yang mencatat pinjaman (misalnya 'Piutang Pinjaman' atau 'Loans Receivable'), atau ekspor penerimaan angsuran secara terpisah.",
 "id_from_text": "{file} tidak punya kolom nomor pinjaman; nomor pinjaman diambil dari teks '{col}' ({pct} baris memuat nomor dari file pinjaman). Baris tanpa nomor pinjaman tidak dipakai.",
 "ar_aging_ids": "{file} adalah laporan umur piutang per pelanggan dari software akuntansi; nama pelanggan memuat nomor pinjaman ('{col}': {pct} baris bersaldo cocok dengan file pinjaman), jadi dibaca sebagai status terkini tiap pinjaman. Mohon konfirmasi satu pelanggan = satu pinjaman.",
 "ar_aging_by_customer": "{file} adalah laporan umur piutang per pelanggan dari software akuntansi ({n} pelanggan bersaldo). Nama pelanggan tidak memuat nomor pinjaman dan satu pelanggan bisa punya beberapa pinjaman, jadi barisnya tidak bisa dipasangkan ke pinjaman dan tidak dipakai untuk keterlambatan; hanya untuk cek silang: porsi saldo DPD30+ {a} di laporan. Agar bisa dipakai, buat satu pelanggan per pinjaman di software akuntansi (nomor pinjaman di nama), atau ekspor pembayaran masuk tiap pinjaman.",
 "loan_cards": "{file} berisi satu lembar per pinjaman ({n} lembar): setiap lembar dibaca sebagai pembayaran pinjaman itu, dengan nomor pinjaman dari {how}. Baris di atas header dan baris total tidak dipakai. Mohon konfirmasi setiap lembar hanya berisi satu pinjaman.",
 "loan_cards_list": "{file} tidak disertai daftar pinjaman terpisah: data pinjaman yang tertulis di atas pembayaran pada {n} kartu ({cols}) digabung menjadi daftar pinjaman. Mohon konfirmasi baris itu berisi data pinjaman saat pencairan.",
 "loan_cards_block": "baris di atas header tiap lembar",
 "loan_cards_sheet": "nama lembar",
 "context_sched_p": "{file} adalah jadwal angsuran (ada tanggal jatuh tempo dan angsuran ke-), jadi kolom ini dibaca sebagai pokok angsuran per periode, bukan nilai pinjaman: {pairs}.",
 "context_sched": "{file} adalah jadwal angsuran (ada tanggal jatuh tempo dan angsuran ke-), jadi kolom ini dibaca sebagai bunga angsuran per periode, bukan suku bunga kontrak: {pairs}.",
 "term_count": "'{col}' adalah jumlah cicilan; tenor setiap pinjaman mengikuti frekuensi pembayarannya (mingguan, bulanan ...).",
 "rate_over_term": "{n} pinjaman mencantumkan bunga untuk seluruh tenor (misalnya '20% flat (24 minggu)'); dibagi rata sepanjang tenor menjadi bunga per bulan.",
 "lender_guess_coop": "Nama kolom memakai istilah koperasi (anggota / koperasi / simpanan), jadi pemberi pinjaman diperlakukan sebagai koperasi, termasuk untuk perbandingan industri. Jika keliru, jalankan ulang dengan --lender-type.",
 "ledger_how_declining": "bunga per cicilan = sisa pokok × bunga per periode ('{col}' menyebut bunga dihitung dari saldo menurun)",
 "ledger_by_inst": "Catatan pembayaran menyebut cicilan ke berapa untuk tiap pembayaran, jadi pembayaran melunasi cicilan itu lebih dulu dan sisanya ke cicilan tertua yang belum dibayar.",
 "ledger_split": "Catatan pembayaran memisahkan pokok dan bunga, jadi pokok dibayar masuk ke pokok cicilan tertua dan bunga dihitung terpisah; satu cicilan dianggap lunas setelah pokoknya masuk.",
 "fee_in_amount": "Nominal di '{col}' sudah termasuk '{fee}' (denda keterlambatan); denda dikeluarkan dulu sebelum pembayaran dialokasikan, karena setelah dikeluarkan {pct} pembayaran itu sama persis dengan cicilan biasa pinjaman tersebut.",
})

# values passed into the texts: unit codes and the Chinese/English phrases the script builds inline
VAL_ID = {
    "months": "bulan", "weeks": "minggu", "days": "hari",
    "annual_pct": "% per tahun", "annual_dec": "desimal per tahun", "monthly_pct": "% per bulan",
    "monthly_dec": "desimal per bulan", "daily_pct": "% per hari", "daily_dec": "desimal per hari",
    "D/M/Y": "hari/bulan/tahun", "M/D/Y": "bulan/hari/tahun", "Y-M-D": "tahun-bulan-hari",
    "month-name": "nama bulan", "YYYYMMDD": "YYYYMMDD",
    "monthly": "bulanan", "按月": "bulanan", "weekly": "mingguan", "按周": "mingguan", "bi-weekly": "dua mingguan",
    "双周": "dua mingguan", "bullet": "sekaligus di akhir tenor", "一次性还本付息": "sekaligus di akhir tenor",
    "--as-of": "--as-of", "命令行指定": "ditentukan saat menjalankan skrip",
    "as_of_date column": "kolom tanggal data", "取自数据截止日字段": "kolom tanggal data",
    "latest status date": "tanggal status terakhir", "取最新的状态日期": "tanggal status terakhir",
    "latest date in the data": "tanggal terakhir di data", "取数据里最晚的日期": "tanggal terakhir di data",
    "term_unit column": "kolom satuan tenor", "取自期限单位字段": "kolom satuan tenor",
    "inferred from schedule length": "disimpulkan dari panjang jadwal angsuran", "按还款计划长度推断": "disimpulkan dari panjang jadwal angsuran",
    "rate_unit column": "kolom satuan bunga", "取自利率单位字段": "kolom satuan bunga",
    "matches first-installment interest": "cocok dengan bunga cicilan pertama", "和第一期利息反推的利率吻合": "cocok dengan bunga cicilan pertama",
    "column name": "nama kolom", "列名提示": "nama kolom", "default": "bawaan", "默认": "bawaan",
    "data date": "tanggal data", "数据日期": "tanggal data",
    "status not recognised": "status tidak dikenali", "状态认不出来": "status tidak dikenali",
    "no loan has repayment rows": "tidak ada pinjaman yang punya baris angsuran", "没有一笔贷款有还款记录": "tidak ada pinjaman yang punya baris angsuran",
}
import string as _string
_ID_SWAP = str.maketrans({",": ".", ".": ","})
_NUMSTR = re.compile(r"[-+]?\d{1,3}(,\d{3})*(\.\d+)?%?|[-+]?\d+\.\d+%?")

class _IDFormatter(_string.Formatter):
    """Indonesian number style in the texts: 1.234,5 (dot thousands, comma decimals); file and column names untouched."""
    def format_field(self, value, spec):
        out = super().format_field(value, spec)
        if isinstance(value, (int, float, np.integer, np.floating)) and not isinstance(value, bool):
            return out.translate(_ID_SWAP)
        if isinstance(value, str) and _NUMSTR.fullmatch(value):
            return value.translate(_ID_SWAP)          # pre-formatted figures such as pct() -> "3.4%"
        return out

def T(key, lang, **kw):
    if lang == "id":
        s = M_ID.get(key) or M[key][1]
        kw = {k: VAL_ID.get(v, v) if isinstance(v, str) else v for k, v in kw.items()}
        if isinstance(kw.get("fmt"), str):    # a mix of date formats: "D/M/Y + month-name (6,655), Y-M-D (120)"
            f_ = kw["fmt"]
            for code in ("D/M/Y", "M/D/Y", "Y-M-D", "month-name", "excel-serial"):
                f_ = f_.replace(code, VAL_ID.get(code, {"excel-serial": "nomor seri Excel"}.get(code, code)))
            kw["fmt"] = re.sub(r"\((\d[\d,]*)\)", lambda m_: "(" + m_.group(1).replace(",", ".") + ")", f_)
        return _IDFormatter().format(s, **kw) if kw else s
    s = M[key][0 if lang == "zh" else 1]
    return s.format(**kw) if kw else s

def pct(n, d):
    return f"{100.0 * n / d:.1f}%" if d else "0%"

# ---------------------------------------------------------------- vocabulary for messy files
# Words seen in column headers of lender exports (English, Indonesian, Malay, Tagalog/Filipino, a little Spanish),
# each mapped to one canonical token. Fuzzy matching compares canonical tokens, so "Tgl. Cair Dana" ~ "tanggal_pencairan".
SYN = {}
def _syn(canon, words):
    for w in words.split():
        SYN[w] = canon
_syn("date", "date dt tgl tanggal tangal tarikh petsa fecha")
_syn("disburse", "disbursement disbursed disburse disbursal pencairan cair dicairkan pengeluaran release released paglabas "
                 "inilabas funding funded booking booked drawdown realisasi granted")
_syn("loan", "loan loans pinjaman utang pautang pembiayaan kredit credit facility fasilitas financing")
_syn("amount", "amount amt jumlah nilai nominal amaun halaga plafon plafond sum")
_syn("principal", "principal pokok prinsipal punong capital")
_syn("interest", "interest bunga faedah interes tubo margin ujrah keuntungan jasa")
_syn("rate", "rate kadar suku tingkat percent pct persen porsyento")
_syn("term", "term tenor tenure tempoh jangka duration termino terms")
_syn("id", "id no nr number nomor nombor num numero kode code ref reference akaun account acct rekening blg")
_syn("contract", "contract kontrak akad agreement perjanjian kasunduan")
_syn("installment", "installment instalment inst angs angsuran cicilan ansuran hulog hulugan amortization amortisation amort emi")
_syn("seq", "ke ika sequence seq urutan")
_syn("due", "due jatuh tempo matang takdang maturity schedule scheduled jadwal jadual sched tagihan")
_syn("paid", "paid pmt pymt bayar dibayar bayaran pembayaran bayad binayad repaid repayment payment terbayar collected collection "
             "received diterima pelunasan lunas settled settlement setoran setor")
_syn("penalty", "denda penalty penalties caj multa")
_syn("balance", "balance outstanding sisa saldo baki os natitira natitirang remaining balanse")
_syn("dpd", "dpd overdue tunggakan tertunggak keterlambatan terlambat telat late arrears aging ageing delinquency "
            "delinquent pastdue lewat")
_syn("day", "day days hari harian araw daily hr")
_syn("month", "month months bulan bulanan buwan monthly mo mos bln bl")
_syn("year", "year years tahun tahunan setahun annual annum yearly taon pa thn")
_syn("week", "week weeks minggu mingguan linggo weekly mgg")
_syn("status", "status kolektibilitas kol quality kualitas kualiti classification klasifikasi collectibility kalagayan katayuan estado")
_syn("grade", "grade gred rating peringkat score skor band risk risiko kelas tier")
_syn("product", "product produk produkto")
_syn("channel", "channel kanal sumber source saluran mitra partner agent ahente merchant")
_syn("fee", "fee fees biaya yuran admin provisi provision bayarin")
_syn("customer", "customer nasabah peminjam borrower client pelanggan kliyente cif member anggota ahli")
_syn("writeoff", "writeoff hapus chargeoff write")
_syn("application", "application apply pengajuan permohonan aplikasi aplikasyon")
_syn("type", "type jenis uri")
_syn("purpose", "tujuan purpose keperluan kegunaan peruntukan layunin gamit")   # loan purpose: a segment, not the product
_syn("unit", "unit satuan")
_syn("", "of the per ng sa nang dan yang di dalam in to for off rp idr php myr rm usd peso pesos rupiah ringgit total "
          "flat efektif effective add on")
_syn("frequency", "frequency frekuensi kekerapan mode dalas")
UNIT_TOKENS = {"day", "month", "year", "week"}
TOKEN_KEYS = [k for k in SYN if len(k) >= 5]

MONTHS = {}
for i, names in enumerate([
        "jan january januari enero ene", "feb february februari pebruari febrero pebrero peb",
        "mar march maret mac marzo marso", "apr april abril", "may mei mayo",
        "jun june juni junio hunyo", "jul july juli julai julio hulyo",
        "aug august agustus agu agt ags ogos agosto ago", "sep sept september setyembre septiembre setiembre set",
        "oct october oktober okt octubre oktubre", "nov november nop nopember noviembre nobyembre",
        "dec december desember des disember dis diciembre disyembre dic"], 1):
    for n in names.split():
        MONTHS[n] = i

STATUS_WORDS = [  # (pattern, bucket) checked in order; bucket 99 = paid off, -7 = written off, -1 = overdue (days unknown)
    (r"hapus ?buku|hapus ?kira|hapus ?tagih|write ?-?offs?|written ?-?off|charged? ?-?off|^w/?o$|\bloss\b|lugi", -7),
    (r"核销|坏账|呆账", -7),
    (r"结清|还清|已还完", 99),
    (r"关注", "kol2"), (r"次级", "kol3"), (r"可疑", "kol4"), (r"损失", "kol5"),
    (r"未逾期|正常|还款中|在贷|未到期|展期", 0),
    (r"逾期|违约|催收|诉讼", -1),
    (r"\blunas|paid ?-?off|fully ?paid|^paid$|closed|^close$|settled|selesai|tutup|complete|bayad ?na|tapos|matured", 99),
    (r"restruktur|restructur|reschedul|penjadwalan ulang|direstrukturisasi|\br/?s\b", 0),
    (r"dalam perhatian khusus|\bdpk\b|special mention", "kol2"),
    (r"kurang lancar|substandard", "kol3"),
    (r"diragukan|doubtful", "kol4"),
    (r"macet|\bbad\b", "kol5"),
    (r"(?<!not )(?<!no )(?<!non )\bin arrears\b|\bactive\W+(late|overdue|past due|delinquent)", -1),   # "Active (in arrears)" before "active"
    (r"lancar|current|performing|normal|aktif|active|on ?-?time|tepat waktu|berjalan|ongoing|semasa|not ?due|"
     r"belum jatuh tempo|regular|good|maayos|kasalukuyan|not ?default(ed)?|non ?-?default|not in arrears|no arrears", 0),
    (r"terlambat|telat|menunggak|tertunggak|overdue|past ?due|delinquent|\blate\b|arrears|nunggak|lewat|atrasado|delayed|"
     r"\bdefault(ed)?\b|in ?default|gagal bayar|wanprestasi|missed repayment|past maturity|"
     r"tindakan|undang|mahkamah|legal|litigation|court|saman|demand letter|\blod\b|kasong|collection agency", -1),
]
# an installment row that is no longer owed: cancelled, or replaced by a restructure / reschedule
REPLACED_RE = re.compile(r"\bbatal|dibatalkan|cancel|\bvoid|annul|replaced|diganti|restruktur|restructur|reschedul|"
                       r"penjadwalan ulang|作废|取消|撤销|已重组|已展期", re.I)
RESTRUCT_RE = re.compile(r"restruktur|restructur|reschedul|penjadwalan ulang|展期|重组|重整", re.I)   # a label on a loan, not how late it is
PII_TOKENS |= {"pangalan", "tirahan", "telepono", "selpon", "cellphone", "cp", "contact", "kaarawan", "sss", "umid", "philhealth",
               "pagibig", "gsis", "tin", "nric", "kp", "surname", "firstname", "lastname", "middle", "apelyido", "spouse", "asawa",
               "employer", "majikan", "facebook", "fb", "selfie", "photo", "foto", "gambar", "ktp", "kk", "whatsapp", "wa"}

_CANON = {}
def canon_tokens(name):
    key = str(name)
    if key not in _CANON:
        _CANON[key] = _canon_tokens(key)
    return _CANON[key]

def _canon_tokens(name):
    out = []
    for t in norm(name).split("_"):
        if not t or t.isdigit():
            continue
        if t in SYN:
            c = SYN[t]
        elif len(t) >= 5:
            m = difflib.get_close_matches(t, TOKEN_KEYS, n=1, cutoff=0.84)
            c = SYN[m[0]] if m else t
        else:
            c = t
        if c:
            out.append(c)
    return frozenset(out)

_FSCORE = {}
def field_score(col, fld):
    """0..1 similarity between a column header and a Lenty field (best over its aliases); cached per header."""
    key = (str(col), fld["field"], len(fld["aliases"]))
    if key not in _FSCORE:
        _FSCORE[key] = _field_score(col, fld)
    return _FSCORE[key]

def _field_score(col, fld):
    n, C = norm(col), canon_tokens(col)
    if not n:
        return 0.0
    if n in fld["alias_set"]:
        return 1.0
    best = 0.0
    Cq = C - UNIT_TOKENS
    for a, A in zip(fld["aliases"], fld["sigs"]):
        if not A:
            continue
        Aq = A - UNIT_TOKENS
        s = len(C & A) / len(C | A)
        if Cq and Aq:
            s = max(s, len(Cq & Aq) / len(Cq | Aq) * (0.97 if C != A else 1))
        if len(A) >= 2 and A <= C:
            s = max(s, 0.86 - 0.04 * len(C - A))
        if len(n) >= 6 and abs(len(n) - len(a)) <= 3:
            s = max(s, difflib.SequenceMatcher(None, n, a).ratio() - 0.04)
        best = max(best, s)
    return best

def unit_hint(col):
    if re.search(r"(^|_)(p_?a|per_annum|pa)($|_)", norm(col)):
        return "annual"
    C = canon_tokens(col)
    for u, nm in (("day", "daily"), ("week", "weekly"), ("month", "monthly"), ("year", "annual")):
        if u in C:
            return nm
    return None

# ---------------------------------------------------------------- reading
# Chinese column headers (exports of Chinese-run lenders' systems): each word is read as the English words it means, so
# "放款金额（元）" reads as loan_amount and "身份证号" as id_number (personal data). (Chinese header word, the English words it means), longest match first; shared by lenty_onboard.py and src/selfserve.ts
ZH = [
 ("借据编号", "loan no"), ("借据号", "loan no"), ("借据", "loan no"), ("贷款编号", "loan no"), ("贷款号", "loan no"), ("贷款账号", "loan no"),
 ("订单编号", "loan no"), ("订单号", "loan no"), ("合同编号", "contract no"), ("合同号", "contract no"),
 ("放款日期", "disbursement date"), ("放款时间", "disbursement date"), ("放款日", "disbursement date"), ("发放日期", "disbursement date"),
 ("借款日期", "loan date"), ("起息日", "value date"),
 ("放款金额", "loan amount"), ("发放金额", "loan amount"), ("借款金额", "loan amount"), ("贷款金额", "loan amount"), ("合同金额", "loan amount"),
 ("借款本金", "loan amount"),
 ("总期数", "number of repayments"), ("分期期数", "number of repayments"), ("借款期数", "number of repayments"), ("期数", "number of repayments"),
 ("借款期限", "term"), ("贷款期限", "term"), ("期限", "term"),
 ("年化利率", "annual rate"), ("年利率", "annual rate"), ("年化", "annual rate"), ("月利率", "monthly rate"), ("月息", "monthly rate"),
 ("日利率", "daily rate"), ("日息", "daily rate"), ("利率", "interest rate"),
 ("服务费", "service fee"), ("手续费", "admin fee"), ("管理费", "admin fee"), ("前置费用", "upfront fee"), ("砍头息", "upfront fee"),
 ("产品名称", "product"), ("产品类型", "product"), ("产品", "product"), ("获客渠道", "channel"), ("来源渠道", "channel"), ("渠道", "channel"),
 ("风险等级", "risk grade"), ("客户等级", "risk grade"), ("评级", "risk grade"),
 ("是否复贷", "is repeat"), ("新老客", "customer type"), ("客户类型", "customer type"),
 ("历史借款次数", "previous loan count"), ("借款次数", "previous loan count"), ("复贷次数", "previous loan count"),
 ("客户编号", "customer id"), ("客户号", "customer id"), ("用户编号", "customer id"), ("用户", "customer"),
 ("币种", "currency"), ("核销日期", "writeoff date"), ("核销金额", "writeoff amount"), ("是否核销", "is written off"),
 ("申请日期", "application date"), ("申请时间", "application date"), ("还款频率", "payment frequency"),
 ("期次", "installment no"), ("期号", "installment no"), ("第几期", "installment no"), ("当前期数", "installment no"), ("期序", "installment no"),
 ("应还日期", "due date"), ("应还款日", "due date"), ("应还日", "due date"), ("计划还款日", "due date"), ("还款日", "due date"),
 ("合同到期日", "maturity date"), ("到期日期", "maturity date"), ("到期日", "maturity date"),
 ("应还本金", "principal due"), ("应还利息", "interest due"), ("应还总额", "amount due"), ("应还金额", "amount due"), ("每期应还", "amount due"),
 ("月供", "amount due"),
 ("实际还款日期", "payment date"), ("实际还款日", "payment date"), ("实还日期", "payment date"), ("实还时间", "payment date"),
 ("还款日期", "payment date"), ("还款时间", "payment date"),
 ("实还本金", "principal paid"), ("已还本金", "principal paid"), ("实还利息", "interest paid"), ("已还利息", "interest paid"),
 ("实际还款金额", "amount paid"), ("实还金额", "amount paid"), ("实还总额", "amount paid"), ("还款金额", "amount paid"),
 ("已还总额", "paid to date"), ("累计已还", "paid to date"), ("已还款总额", "paid to date"), ("已还金额", "paid to date"),
 ("最近一次还款日期", "last payment date"), ("最近还款日期", "last payment date"), ("最近还款日", "last payment date"), ("最后还款日", "last payment date"),
 ("逾期罚息", "late fee"), ("罚息", "late fee"), ("滞纳金", "late fee"), ("违约金", "late fee"),
 ("逾期天数", "days past due"), ("逾期日数", "days past due"),
 ("贷款状态", "loan status"), ("账户状态", "account status"), ("还款状态", "status"), ("状态", "status"), ("五级分类", "classification"),
 ("剩余本金", "outstanding principal"), ("未还本金", "outstanding principal"), ("本金余额", "outstanding principal"), ("在贷余额", "outstanding balance"),
 ("余额", "balance"), ("统计日期", "snapshot date"), ("数据日期", "snapshot date"), ("报表日期", "snapshot date"), ("快照日期", "snapshot date"),
 ("借款人姓名", "borrower name"), ("客户姓名", "customer name"), ("姓名", "name"), ("借款人", "borrower"),
 ("手机号码", "phone"), ("手机号", "phone"), ("联系电话", "phone"), ("电话", "phone"),
 ("身份证号码", "id number"), ("身份证号", "id number"), ("证件号码", "id number"), ("证件号", "id number"), ("身份证", "id number"),
 ("邮箱", "email"), ("家庭住址", "address"), ("住址", "address"), ("地址", "address"), ("出生日期", "date of birth"),
 ("银行卡号", "bank account"), ("银行账号", "bank account"), ("工作单位", "employer"), ("配偶", "spouse"),
 ("本金", "principal"), ("利息", "interest"), ("金额", "amount"), ("日期", "date"), ("编号", "no"),
 ("元", ""), ("月", "months"), ("天", "days"),
]
ZH_MAP = dict(ZH)
ZH_RE = re.compile("|".join(re.escape(k) for k, _ in sorted(ZH, key=lambda x: -len(x[0]))))
CJK_RE = re.compile(r"[\u4e00-\u9fff]")


# last parts of an API field path that only say which amount it is (core-banking installment exports)
API_LAST = {"expected": "expected", "paid": "paid", "due": "outstanding", "reduced": "reduced", "outstanding": "outstanding"}


def is_api_amount(c):
    """An API path that ends in which amount it is ("fee.amount.expected", "principal.amount.due"): read by exact name only;
    by similar words an installment's fee or what is left unpaid on it would pass for the loan amount or a payment."""
    p = str(c).strip().split(".")
    return len(p) >= 2 and p[-1] in API_LAST and bool(re.fullmatch(r"[A-Za-z_]\w*(\.[A-Za-z_]\w*)+", str(c).strip()))

# a unit or currency in brackets at the end of a column name ("principal (Rp juta)", "放款金额（万元）", "Amount (RM'000)",
# "Balance in thousands") says how to read the numbers, not what the column is: left out when matching names
# (the numbers are scaled by hdr_scale); shared with src/selfserve.ts
UNIT_PAREN_RE = re.compile(r"(?i)\s*[(\uff08\[]\s*(?:in\s+)?(?:rp\.?|idr|php|₱|rm|myr|usd|\$|人民币)?\s*(?:'?000s?|juta|jt|ribu|rb|thousands?|millions?|k|mn|m|libo|milyon|万|萬|千|百万|百萬|亿|億)?\s*(?:元|rupiah|ringgit|pesos?)?\s*[)\uff09\]]\s*$|\s+in\s+(?:thousands?|millions?)$")

def LOCN(f):
    return f"{f:,.0f}".replace(",", ".")

def hdr_scale(h):
    """How much the numbers of a column must be multiplied by, from a unit in its name (1 if none)."""
    h = str(h)
    if re.search(r"亿|億", h):
        return 1e8
    if re.search(r"百万|百萬", h) or HDR_MILLION.search(h):
        return 1e6
    if re.search(r"万元|萬元|[(\uff08]\s*[万萬]\s*[)\uff09]", h):
        return 1e4
    if re.search(r"千元|[(\uff08]\s*千\s*[)\uff09]", h) or HDR_THOUSAND.search(h):
        return 1e3
    return 1

def norm(s):
    s = str(s).strip()
    s0 = UNIT_PAREN_RE.sub("", s)
    s = s0 if s0.strip() else s
    if re.fullmatch(r"[A-Za-z_]\w*(\.[A-Za-z_]\w*)+", s):      # an API field path: "disbursementDetails.disbursementDate"
        p = s.split(".")                                          # is read by its last part, unless that part only says which
        if p[-1] in API_LAST and len(p) >= 2:                     # amount it is: "principal.amount.expected" -> principal_amount_expected,
            s = "_".join(p[-3:-1] + [API_LAST[p[-1]]])            # and an installment's ".due" is what is still unpaid on it
        else:
            s = p[-1]
    s = re.sub(r"(?<=[a-z])(?=[A-Z])", "_", s)                    # camelCase API names: loanAmount -> loan_amount
    s = unicodedata.normalize("NFKD", s.lower())
    if CJK_RE.search(s):
        s = ZH_RE.sub(lambda m: " " + ZH_MAP[m.group(0)] + " ", s)
    s = "".join(c for c in s if c.isascii() or "\u4e00" <= c <= "\u9fff")   # accents dropped (NFKD); other Chinese words kept
    s = s.replace("#", " no ")                     # "Loan #" = loan number, "Hulog #" = installment number
    s = re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "_", s)
    return s.strip("_")

def load_spec(path):
    spec = {}
    with open(path, encoding="utf-8") as f:
        for r in csv.DictReader(f):
            al = [norm(r["field"])] + [norm(a) for a in "|".join([r["aliases_en"], r["aliases_id_ms"], r.get("aliases_other") or ""]).split("|") if a.strip()]
            al = list(dict.fromkeys(al))
            spec.setdefault(r["file"], []).append({**r, "aliases": al, "alias_set": set(al), "sigs": [canon_tokens(a) for a in al]})
    return spec

def unified_fields(spec):
    """One list over loans, repayments and snapshot fields; loan_id is shared by all three."""
    out, seen = [], {}
    for fk in ("loans", "repayments", "monthly_snapshot"):
        for f in spec.get(fk, []):
            if f["field"] in seen:
                g = seen[f["field"]]
                g["groups"].append(fk)
                for a, s in zip(f["aliases"], f["sigs"]):
                    if a not in g["alias_set"]:
                        g["aliases"].append(a); g["sigs"].append(s); g["alias_set"].add(a)
                continue
            g = {**f, "groups": [fk], "aliases": list(f["aliases"]), "sigs": list(f["sigs"]), "alias_set": set(f["alias_set"])}
            seen[f["field"]] = g
            out.append(g)
    return out

def decode_text(path):
    data = Path(path).read_bytes()
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return data.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace"), "utf-8?"

def name_date(s):
    """Month named in a sheet or file name, e.g. 'Posisi Mac 2017', '2017-03', 'Jan17' -> Timestamp(month end) or None."""
    t = norm(s)
    m = re.search(r"(20\d\d|19\d\d)[_]?(0[1-9]|1[0-2])(?!\d)", t)
    if m:
        return pd.Period(f"{m.group(1)}-{m.group(2)}", "M").to_timestamp(how="end").normalize()
    m = re.search(r"(?<!\d)(0?[1-9]|1[0-2])_(20\d\d)", t)
    if m:
        return pd.Period(f"{m.group(2)}-{int(m.group(1)):02d}", "M").to_timestamp(how="end").normalize()
    for w in re.findall(r"[a-z]+\d*", t):
        word, yr = re.match(r"([a-z]+)(\d*)", w).groups()
        if word in MONTHS or (len(word) >= 3 and word[:3] in MONTHS):
            mo = MONTHS.get(word, MONTHS.get(word[:3]))
            rest = t[t.find(w) + len(w):]
            y = yr or (re.search(r"(?<!\d)(20\d\d|19\d\d)(?!\d)", rest) or re.search(r"(?<!\d)(\d\d)(?!\d)", rest) or [None, None])[1]
            if y:
                y = int(y); y = y + 2000 if y < 100 else y
                return pd.Period(f"{y}-{mo:02d}", "M").to_timestamp(how="end").normalize()
    return None

def header_score(row, fields):
    """How much a row of cells looks like a header: known column names, plus a little for each filled cell."""
    cells = [c for c in row if str(c).strip() and not re.fullmatch(r"[\d.,\s/:-]+", str(c).strip())]
    if len(cells) < 2:
        return 0.0
    # an accounting journal's own column names (Account, Debit, Credit) count as known too
    jr = lambda c: any(rx.search(norm(c)) or rx.search(str(c).strip().lower()) for rx in (JR_ACC, JR_DR, JR_CR))
    return sum(1 for c in cells if jr(c) or max(field_score(c, f) for f in fields) >= 0.75) + 0.01 * len(cells)

def detect_header(grid, fields, max_rows=30):
    """Index of the header row: the row whose cells look most like known column names."""
    best, best_i = 0.0, 0
    for i in range(min(max_rows, len(grid))):
        sc = header_score(grid.iloc[i].tolist(), fields)
        if sc > best:
            best, best_i = sc, i
    return best_i, best

def frame_from_grid(grid, fields):
    grid = grid.fillna("").astype(str).apply(lambda s: s.str.strip())
    grid = grid.loc[(grid != "").any(axis=1), (grid != "").any(axis=0)]
    if grid.empty:
        return None, 0
    grid = grid.reset_index(drop=True)
    grid.columns = range(grid.shape[1])
    h, sc = detect_header(grid, fields)
    hdr = grid.iloc[h].tolist()
    # a header whose names run over two rows ("Petsa ng" above "Release", "Hulog" above "kada Araw"): the two rows read
    # together name the columns better than either alone
    joined = None
    for i in (h - 1, h):
        if i < 0 or i + 1 >= len(grid):
            continue
        r1, r2 = grid.iloc[i].tolist(), grid.iloc[i + 1].tolist()
        if sum(1 for x in r1 if x) < 2 or sum(1 for x in r2 if x) < 2 or any(len(re.findall(r"\d", x)) >= 3 for x in r1 + r2):
            continue       # a title above, a heading (an account title over a block) or data below: not names
        both = [f"{x} {y}".strip() for x, y in zip(r1, r2)]
        sj = header_score(both, fields)
        if sj >= max(header_score(r1, fields), header_score(r2, fields)) + 1 and (joined is None or sj > joined[1]):
            joined = (i, sj, both)
    if joined is not None:
        h, hdr = joined[0] + 1, joined[2]
    elif h > 0:   # two-row header (group titles merged over sub-columns): blanks in the header row take the cell above
        above = grid.iloc[h - 1].tolist()
        if sum(1 for x in above if x) >= 2:
            hdr = [c if c else above[j] for j, c in enumerate(hdr)]
    cols, seen = [], {}
    for j, c in enumerate(hdr):
        c = re.sub(r"\s+", " ", str(c)).strip() or f"col{j + 1}"
        if c in seen:
            seen[c] += 1; c = f"{c}.{seen[c]}"
        else:
            seen[c] = 0
        cols.append(c)
    df = grid.iloc[h + 1:].copy()
    df.columns = cols
    df = df.loc[(df != "").any(axis=1)].reset_index(drop=True)
    # one table kept in blocks (a block per month or branch): the header row comes again before each block, often after a
    # title row ("Pencairan Januari 2026"); those rows are not data. (Subtotal rows go later, with the "Total" rows.)
    if len(df) and len(hdr) >= 4:
        hv = [re.sub(r"\s+", " ", str(x)).strip().lower() for x in hdr]
        low = df.apply(lambda c: c.str.lower().str.replace(r"\s+", " ", regex=True))
        filled = (df != "").sum(axis=1)
        same = sum((low.iloc[:, j] == hv[j]) & (hv[j] != "") for j in range(len(hv)))
        rep = (same >= 3) & (same >= 0.6 * filled)
        if rep.any():
            nxt = rep.shift(-1, fill_value=False)
            title = (filled == 1) & nxt
            df = df.loc[~(rep | title)].reset_index(drop=True)
            df.attrs["blocks"] = (int(rep.sum()), int(title.sum()))
    # the lines above the header ("No. Perjanjian: KM/2026/0000" on a loan card): kept to find a loan number in them
    df.attrs["pre"] = [x for x in grid.iloc[:h].values.ravel().tolist() if x]
    return df, h

def read_tables(path, sheet, hint, fields):
    """All tables in one input file: a CSV is one table, an Excel file one table per non-empty sheet."""
    p = Path(path)
    if not p.exists():
        raise SystemExit(f"File not found / 找不到文件: {path}")
    out = []
    if p.suffix.lower() in (".xlsx", ".xlsm", ".xls"):
        books = pd.read_excel(p, sheet_name=sheet if sheet else None, header=None, dtype=str, keep_default_na=False)
        if not isinstance(books, dict):
            books = {sheet: books}
        for sn, g in books.items():
            df, h = frame_from_grid(g, fields)
            if df is not None and len(df):
                out.append(dict(name=f"{p.name}:{sn}", df=df, hint=hint, sdate=name_date(sn) or name_date(p.stem), header_row=h, enc=None,
                                pre=df.attrs.get("pre", []), sheet=str(sn), book=p.name))
    else:
        text, enc = decode_text(p)
        head = text[:20000]
        try:
            delim = csv.Sniffer().sniff(head, delimiters=",;\t|").delimiter
        except csv.Error:
            delim = max(",;\t|", key=head.count)
        rows = list(csv.reader(io.StringIO(text), delimiter=delim))
        width = max((len(r) for r in rows), default=0)
        grid = pd.DataFrame([r + [""] * (width - len(r)) for r in rows])
        df, h = frame_from_grid(grid, fields)
        if df is not None and len(df):
            out.append(dict(name=p.name, df=df, hint=hint, sdate=name_date(p.stem), header_row=h, enc=enc))
    return out

# ---------------------------------------------------------------- parsing
PLACEHOLDER_RE = re.compile(r"^(|\\n|null|none|nan|nat|-+|0000-00-00.*|00/00/0000|n/?a|#n/?a|0|belum|belum bayar|unpaid|wala|tidak ada|x+)$")

def is_placeholder(s):
    return bool(PLACEHOLDER_RE.match(s.strip().lower()))

def _date_parts(v):
    """('ymd', y, m, d) | ('amb', a, b, y) | ('xl', serial) | None for one cleaned lower-case value."""
    v = re.sub(r"[t ]+\d{1,2}[:.]\d{2}([:.]\d{2})?(\.\d+)?\s*(am|pm)?\s*(z|[+-]\d{2}:?\d{2})?\s*$", "", v.strip())   # ISO time, "Z" / "+08:00"
    v = re.sub(r"(\d)(st|nd|rd|th)\b", r"\1", v).replace(",", " ").replace("'", " ")
    if re.fullmatch(r"\d{5}(\.\d+)?", v) and 20000 <= float(v) <= 60000:
        return ("xl", float(v))
    if re.fullmatch(r"(19|20)\d{6}", v):
        return ("ymd", int(v[:4]), int(v[4:6]), int(v[6:]))
    if re.fullmatch(r"(19|20)\d{2}(0[1-9]|1[0-2])", v):
        return ("ym", int(v[:4]), int(v[4:]))        # "202611" = reporting period (OJK SLIK / Pusdafil), read as month-end
    toks = re.findall(r"[a-z]+|\d+", v)
    words = [t for t in toks if t.isalpha()]
    nums = [t for t in toks if t.isdigit()]
    if words:
        mo = None
        for w in words:
            mo = MONTHS.get(w) or (MONTHS.get(w[:3]) if len(w) >= 3 else None)
            if mo:
                break
        if mo and len(nums) == 1 and (len(nums[0]) == 4 or (len(nums[0]) == 2 and int(nums[0]) > 31)):
            return ("ym", int(nums[0]), mo)          # "Jan-2025", "Mac 2026": a month, read as its month-end
        if not mo or len(nums) != 2:
            return None
        a, b = nums
        if len(a) == 4:
            return ("ymd", int(a), mo, int(b))
        y, d = (int(b), int(a)) if len(b) in (2, 4) and int(a) <= 31 and (len(b) == 4 or int(b) > 31 or toks.index(a) < toks.index(b)) else (int(a), int(b))
        return ("ymd", y, mo, d)
    if len(nums) == 2 and re.fullmatch(r"\d{4}[-/.]\d{1,2}|\d{1,2}[-/.]\d{4}", v):
        y, m = (int(nums[0]), int(nums[1])) if len(nums[0]) == 4 else (int(nums[1]), int(nums[0]))
        return ("ym", y, m) if 1 <= m <= 12 and 1900 <= y <= 2100 else None   # "2025-01", "01/2025"
    if len(nums) != 3:
        return None
    a, b, c = nums
    if len(a) == 4:
        return ("ymd", int(a), int(b), int(c))
    if len(c) in (2, 4):
        return ("amb", int(a), int(b), int(c))
    return None

def _mk(y, m, d):
    if y < 100:
        y += 2000 if y < 70 else 1900
    try:
        return pd.Timestamp(year=y, month=m, day=d)
    except (ValueError, OverflowError):
        return pd.NaT

def parse_dates(series, order="auto"):
    """Return (Timestamp series, format label, n_placeholder, n_bad, ambiguous, placeholder values, extra).
    Handles mixed formats in one column, month names in EN/ID/MS/TL, 2-digit years, Excel serial numbers and
    decides day/month order from the whole column (order='dmy'/'mdy' forces it)."""
    raw = series.fillna("").astype(str).str.strip()
    ph_mask = raw.map(is_placeholder)
    vals = raw[~ph_mask]
    ph_vals = sorted(set(raw[ph_mask].tolist()))[:6]
    out = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    if len(vals) == 0:
        return out, "-", int(ph_mask.sum()), 0, False, ph_vals, {}
    uniq = vals.str.lower().unique()
    parts = {u: _date_parts(u) for u in uniq}
    cnt = vals.str.lower().value_counts()
    dmy_only = mdy_only = 0
    for u, p in parts.items():
        if p and p[0] == "amb":
            a, b = p[1], p[2]
            okd, okm = (1 <= b <= 12 and 1 <= a <= 31), (1 <= a <= 12 and 1 <= b <= 31)
            dmy_only += cnt[u] * (okd and not okm)
            mdy_only += cnt[u] * (okm and not okd)
    n_amb = sum(cnt[u] for u, p in parts.items() if p and p[0] == "amb")
    ambiguous = mixed_order = False
    if order in ("dmy", "mdy"):
        use = order
    elif dmy_only and not mdy_only:
        use = "dmy"
    elif mdy_only and not dmy_only:
        use = "mdy"
    elif dmy_only and mdy_only:
        use = "dmy" if dmy_only >= mdy_only else "mdy"
        mixed_order = True
    else:
        use, ambiguous = "dmy", n_amb > 0
    conv, kinds = {}, {}
    for u, p in parts.items():
        if p is None:
            conv[u] = pd.NaT; continue
        if p[0] == "ym":
            st = _mk(p[1], p[2], 1)
            conv[u] = st + pd.offsets.MonthEnd(0) if pd.notna(st) else pd.NaT; k = "month only"
        elif p[0] == "xl":
            conv[u] = (pd.Timestamp("1899-12-30") + pd.Timedelta(days=p[1])).normalize(); k = "excel-serial"
        elif p[0] == "ymd":
            conv[u] = _mk(p[1], p[2], p[3]); k = "Y-M-D" if re.match(r"\d{4}", u) else "month-name" if re.search(r"[a-z]", u) else "YYYYMMDD"
        else:
            a, b, y = p[1], p[2], p[3]
            conv[u] = _mk(y, b, a) if use == "dmy" else _mk(y, a, b)
            k = "D/M/Y" if use == "dmy" else "M/D/Y"
        kinds[k] = kinds.get(k, 0) + cnt[u]
    parsed = vals.str.lower().map(conv)
    out.loc[vals.index] = pd.to_datetime(parsed.values)
    bad = int(out.loc[vals.index].isna().sum())
    main = max(kinds, key=kinds.get) if kinds else "-"
    others = {k: int(v) for k, v in kinds.items() if k != main}
    label = main + (" + " + ", ".join(f"{k} ({v:,})" for k, v in others.items()) if others else "")
    extra = {"mixed_formats": others, "mixed_order": mixed_order, "order": use}
    return out.dt.normalize(), label, int(ph_mask.sum()), bad, ambiguous, ph_vals, extra

MULT_RE = re.compile(r"(?i)\s*(jt|juta|million|mil|mio|m|rb|ribu|k|thousand|libo|b|bn|milyar|miliar|billion)\.?$")
MULTS = {"jt": 1e6, "juta": 1e6, "million": 1e6, "mil": 1e6, "mio": 1e6, "m": 1e6, "rb": 1e3, "ribu": 1e3, "k": 1e3,
         "thousand": 1e3, "libo": 1e3, "b": 1e9, "bn": 1e9, "milyar": 1e9, "miliar": 1e9, "billion": 1e9}
CUR_RE = re.compile(r"(?i)(rp\.?|idr|rm|myr|php|p(?=\d)|₱|thb|฿|vnd|usd|us\$|\$|peso[s]?|rupiah|ringgit)")

def _num_clean(v):
    v = v.strip().replace("\u00a0", " ").replace("\u2212", "-")
    neg = False
    if re.fullmatch(r"\(.*\)", v):
        neg, v = True, v[1:-1]
    v = CUR_RE.sub("", v).replace("%", "").strip()
    mult = 1.0
    m = MULT_RE.search(v)
    if m and re.search(r"\d", v[:m.start()]):
        mult, v = MULTS[m.group(1).lower()], v[:m.start()]
    v = re.sub(r"[\s'_]", "", v)
    v = re.sub(r"[.,]-+$", "", v)
    if v.endswith("-") and v[:-1].replace(".", "").replace(",", "").isdigit():
        neg, v = True, v[:-1]
    if v.startswith("-"):
        neg, v = (not neg), v[1:]
    v = v.lstrip("+")
    return v, neg, mult

def _num_one(v, style):
    """style: 'id' (dot thousands, comma decimal), 'us' (comma thousands, dot decimal)."""
    if re.fullmatch(r"\d+", v):
        return float(v)
    if re.fullmatch(r"\d+(\.\d+)?e[+-]?\d+", v, re.I):
        return float(v)
    if not re.fullmatch(r"[\d.,]+", v) or not re.search(r"\d", v):
        return np.nan
    nd, nc = v.count("."), v.count(",")
    if nd and nc:
        dec = "," if v.rfind(",") > v.rfind(".") else "."
        th = "." if dec == "," else ","
        ip, _, fp = v.rpartition(dec)
        if not re.fullmatch(r"\d{1,3}(\%s\d{3})*" % th, ip):
            return np.nan
        return float(ip.replace(th, "") + "." + fp)
    sep = "." if nd else ","
    if v.count(sep) > 1:
        return float(v.replace(sep, "")) if re.fullmatch(r"\d{1,3}(\%s\d{3})+" % sep, v) else np.nan
    ip, _, fp = v.partition(sep)
    if len(fp) == 3 and ip and ip != "0":    # 1.500 / 1,500: thousands or decimal -> the column style decides
        thousands = (sep == "." and style == "id") or (sep == "," and style == "us")
        return float(ip + fp) if thousands else float(ip + "." + fp)
    return float((ip or "0") + "." + fp)

DECLINING_RE = r"menurun|declin|diminish|reducing|efektif|effective|anuitas|annuity|sliding|baki berkurang|bumababa"
FLAT_RE = r"flat|tetap|add[- ]?on|rata"      # the other method in a mixed column ("Flat" / "Menurun" per loan)
TERM_RATE_RE = re.compile(r"(\d+(?:[.,]\d+)?)\s*%[^0-9(]*\(?\s*(?:for|sa|selama|untuk|in)?\s*(\d+)\s*"
                          r"(linggo|weeks?|wks?|minggu|bulan|months?|mos?|buwan|hari|days?|araw)\b")

def parse_numbers(series, kind="amount", country=None):
    """Return (float series, n_bad, id_style, info). kind: amount | rate | count.
    Handles Rp/₱/RM prefixes, 'jt'/'rb'/'k' multipliers, (negatives), and per-column thousands/decimal style."""
    raw = series.fillna("").astype(str).str.strip()
    blank = raw.str.lower().isin({"", "nan", "null", "none", "\\n", "-", "--", "n/a", "na", "#n/a"})
    vals = raw[~blank]
    out = pd.Series(np.nan, index=series.index, dtype="float64")
    info = {"multiplier": 0, "units": {}}
    if len(vals) == 0:
        return out, 0, False, info
    uniq = vals.unique()
    if kind == "count":
        conv = {}
        for u in uniq:
            m = re.search(r"\d+(?:[.,]\d+)?", u)
            conv[u] = float(m.group(0).replace(",", ".")) if m else np.nan
            ul = u.lower()
            for unit, pat in (("days", r"hari|day|araw"), ("weeks", r"minggu|week|linggo"), ("months", r"bulan|month|buwan|\bmos?\b|\bbln\b|\bbl\b")):
                if re.search(pat, ul):
                    info["units"][unit] = info["units"].get(unit, 0) + 1
                    break
        num = vals.map(conv)
        out.loc[vals.index] = num.values
        return out, int(num.isna().sum()), False, info
    over_term = {}
    if kind == "rate":
        # a rate for the whole term ("20% flat (24 linggo)", "15% for 3 months"): spread to a monthly rate
        for u in uniq:
            m = TERM_RATE_RE.search(u.lower())
            if m:
                x = float(m.group(1).replace(",", "."))
                days = float(m.group(2)) * {"d": 1, "h": 1, "a": 1, "w": 7, "m": TERM_DAYS["months"], "l": 7, "b": TERM_DAYS["months"]}[m.group(3)[0]]
                if days > 0:
                    over_term[u] = round(x / (days / TERM_DAYS["months"]), 6)
    cleaned = {u: _num_clean(u) for u in uniq if u not in over_term}
    for u, x in over_term.items():
        cleaned[u] = (f"{x}", False, 1)
        info["units"]["monthly"] = info["units"].get("monthly", 0) + 1
        info["over_term"] = info.get("over_term", 0) + int((vals == u).sum())
    if kind == "rate":
        for u in uniq:
            ul = u.lower()
            if u in over_term:
                continue
            for unit, pat in (("daily", r"hari|harian|day|daily|araw|/\s*d\b"), ("monthly", r"bulan|month|buwan|/\s*mo|\bp\.?m\b|flat"),
                              ("annual", r"tahun|year|annum|\bp\.?a\b|taon|setahun|/\s*yr")):
                if re.search(pat, ul):
                    info["units"][unit] = info["units"].get(unit, 0) + 1
                    break
            # unit words after the number, any case ("5% / Month", "36% P.A."): keep the number only
            cleaned[u] = (re.sub(r"[a-z/.]+$", "", cleaned[u][0], flags=re.I).rstrip("."), cleaned[u][1], cleaned[u][2]) if re.search(r"[a-z]", cleaned[u][0], flags=re.I) else cleaned[u]
    cv = pd.Series({u: c[0] for u, c in cleaned.items()})
    w = vals.value_counts()
    def ev(pat):
        m = cv.str.fullmatch(pat)
        return int(w[m[m].index].sum()) if m.any() else 0
    id_ev = ev(r"\d{1,3}(\.\d{3}){2,}(,\d+)?") + ev(r"\d{1,3}(\.\d{3})+,\d+") + ev(r"\d+,(\d{1,2}|\d{4,})") + ev(r"0,\d+")
    us_ev = ev(r"\d{1,3}(,\d{3}){2,}(\.\d+)?") + ev(r"\d{1,3}(,\d{3})+\.\d+") + ev(r"\d+\.(\d{1,2}|\d{4,})") + ev(r"0\.\d+")
    if id_ev > us_ev:
        style = "id"
    elif us_ev > id_ev:
        style = "us"
    elif country == "ID":
        style = "id"
    elif kind == "rate":
        style = "us" if cv.str.contains(r"\.").any() else "id"     # 1.500 / 1,500 in a rate column: decimal
    else:
        style = "id" if cv.str.contains(r"\.").any() else "us"     # ... in an amount column: thousands
    conv = {}
    for u, (v, neg, mult) in cleaned.items():
        x = _num_one(v, style)
        conv[u] = (-x if neg else x) * mult
        if mult != 1:
            info["multiplier"] += int(w[u])
    num = vals.map(conv).astype(float).round(8)
    out.loc[vals.index] = num.values
    id_style = style == "id" and (id_ev > 0 or cv.str.contains(r"\.\d{3}(?!\d)").any())
    return out, int(num.isna().sum()), bool(id_style), info

KOL = {}          # scheme -> {"num": {kol: bucket}, "name": {name: bucket}, "rows": [...]}, from template/kol_mapping.csv
KOL_NAMES = {"kol2": "dalam perhatian khusus", "kol3": "kurang lancar", "kol4": "diragukan", "kol5": "macet"}

def load_kol(path):
    KOL.clear()
    with open(path, encoding="utf-8") as f:
        for r in csv.DictReader(f):
            k = KOL.setdefault(r["scheme"], {"num": {}, "name": {}, "rows": []})
            b = int(bucket_of(np.array([float(r["rep_dpd"])]))[0])
            k["num"][int(r["kol"])] = b
            k["name"][r["name_id"].strip().lower()] = b
            k["rows"].append(r)

def kol_text(scheme, lang):
    names = ["正常", "1–30", "31–60", "61–90", "91–120", "121–150", "151–180", "180+"] if lang == "zh" else \
            ["lancar", "1-30", "31-60", "61-90", "91-120", "121-150", "151-180", "180+"] if lang == "id" else \
            ["current", "1-30", "31-60", "61-90", "91-120", "121-150", "151-180", "180+"]
    out = []
    for r in KOL[scheme]["rows"]:
        band = (r["dpd_from"] if r["dpd_to"] == r["dpd_from"] else f"{r['dpd_from']}–{r['dpd_to']}") if r["dpd_to"] else f"{r['dpd_from']}+"
        b = names[int(bucket_of(np.array([float(r["rep_dpd"])]))[0])]
        out.append((f"Kol{r['kol']} {r['name_id']}（{band} 天）→ 按 {r['rep_dpd']} 天算，进「{b}」档") if lang == "zh" else
                   (f"Kol{r['kol']} {r['name_id']} ({band} hari) -> dihitung {r['rep_dpd']} hari, kelompok {b}") if lang == "id" else
                   f"Kol{r['kol']} {r['name_id']} ({band} days) -> counted as {r['rep_dpd']} days, bucket {b}")
    return ("；" if lang == "zh" else "; ").join(out)

def parse_status(series, kol_scheme="bank", kol_numbers=False):
    """Status words / DPD bands / Kol grades -> (bucket 0-7, 99 = paid off, NaN = not understood), written-off flag,
    'overdue, days unknown' flag. Kol grades use the table in template/kol_mapping.csv (per scheme)."""
    if not KOL:
        load_kol(HERE / "template" / "kol_mapping.csv")
    kol_map = KOL[kol_scheme]["num"]
    kol_name = KOL[kol_scheme]["name"]
    raw = series.fillna("").astype(str).str.strip()
    res = {}
    for u in raw.unique():
        v = re.sub(r"[_]+", " ", u.lower()).strip()     # "ACTIVE_IN_ARREARS", "CLOSED_WRITTEN_OFF" (API codes)
        b, wo, unk = np.nan, False, False
        if not v:
            res[u] = (b, wo, unk); continue
        m = re.fullmatch(r"(kol(ektibilitas)?|col)\s*\.?\s*([1-5])(\.0)?", v) or \
            (re.fullmatch(r"()()([1-5])(\.0)?", v) if kol_numbers else None)
        if m:
            b = kol_map.get(int(m.group(3)), np.nan)
        else:
            for pat, code in STATUS_WORDS:
                if re.search(pat, v):
                    if code == -7:
                        b, wo = 7, True
                    elif code == -1:
                        b, unk = 1, True
                    elif isinstance(code, str):
                        b = kol_name.get(KOL_NAMES[code], np.nan)
                    else:
                        b = code
                    break
            rng = re.search(r"(\d+)\s*(?:-|–|to|s/?d|hingga|sampai|hanggang)\s*(\d+)", v)
            plus = re.search(r"(?:>|over|lebih dari|above)\s*(\d+)|(\d+)\s*\+", v)
            mb = re.fullmatch(r"(?:m|b|bucket\s*)([0-7])\+?", v)
            if not wo and b != 99 and rng:
                b, unk = int(bucket_of(np.array([(int(rng.group(1)) + int(rng.group(2))) / 2]))[0]), False
            elif not wo and b != 99 and plus:
                b, unk = int(bucket_of(np.array([int(plus.group(1) or plus.group(2)) + 1]))[0]), False
            elif not wo and b != 99 and (andover := re.search(r"(\d+)\s*(?:and|&|dan|pataas)\s*(?:over|above|up|ke atas|lebih)", v)):
                b, unk = int(bucket_of(np.array([int(andover.group(1))]))[0]), False   # "91 and over" starts at 91
            elif np.isnan(b) and mb:
                b = int(mb.group(1))
            elif np.isnan(b) and re.fullmatch(r"\d+", v):
                b = int(bucket_of(np.array([int(v)]))[0])
            elif not wo and b != 99 and (dd := re.search(r"(\d+)\s*(?:days?|hari|araw|dpd)\b|\bdpd\s*(\d+)", v)):
                b, unk = int(bucket_of(np.array([int(dd.group(1) or dd.group(2))]))[0]), False
            elif not wo and b != 99 and (mm := re.search(r"(\d+)\s*(?:months?|bulan|buwan|mos?)\b", v)):
                b, unk = (int(bucket_of(np.array([int(mm.group(1)) * 30 - 15]))[0]) if int(mm.group(1)) > 0 else 0), False
        res[u] = (b, wo, unk)
    b = raw.map(lambda u: res[u][0]).astype(float)
    wo = raw.map(lambda u: res[u][1]).astype(bool)
    unk = raw.map(lambda u: res[u][2]).astype(bool)
    blank = raw.eq("")
    return b, wo, unk, blank

FLAG_TRUE = {"1", "y", "yes", "ya", "true", "t", "oo", "benar", "wo", "x"}

# ---------------------------------------------------------------- mapping
NUM_KIND = {"interest_rate": "rate", "loan_term": "count", "installment_number": "count", "previous_loan_count": "count",
            "dpd": "count", "arrears_months": "count"}
TOTAL_RE = re.compile(r"(?i)^\s*(grand\s*)?(sub\s*-?\s*)?(total|jumlah|kabuuan|jumlah keseluruhan|sum|summary)\b")
# mobile numbers: Indonesia 08.. / 628.., Philippines 09.. / 639.., Malaysia 01.. / 601.. (zero-padded IDs like 0000100000 are not phones)
PHONE_RE = re.compile(r"^(\+?62|0)8\d{7,11}$|^(\+?63|0)9\d{9}$|^(\+?60|0)1\d{7,9}$")
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[a-z]{2,}$", re.I)
NATID_RE = re.compile(r"^\d{16}$|^\d{6}-?\d{2}-?\d{4}$")   # NIK (16 digits), MyKad (YYMMDD-PB-###G)

def nonblank(s):
    return s[s.astype(str).str.strip() != ""]

ROWNUM_HDR = re.compile(r"^(no|nr|num|bil|bilangan|sn|s_no|sl_no|row|row_no|urut|no_urut|nomor_urut|seq|blg|bilang)$")
def is_method_col(series):
    v = nonblank(series).astype(str).str.strip().str.lower()
    dec = v.str.contains(DECLINING_RE)
    return len(v) > 0 and dec.any() and (dec | v.str.fullmatch(FLAT_RE)).mean() >= 0.8

def is_row_number(series, header=""):
    """A running row number ("No.", "Bil", "#"): whole numbers counting up by one from 0 or 1. Never a loan ID."""
    if header and not ROWNUM_HDR.match(norm(header)):
        return False
    v = nonblank(series).astype(str).str.strip().head(2000)
    if len(v) < 5 or not v.str.fullmatch(r"\d+(\.0+)?").all():
        return False
    x = v.astype(float).astype(int).reset_index(drop=True)
    return x.iloc[0] in (0, 1) and (x.diff().dropna() == 1).mean() >= 0.95

# flag values that mean yes (a reversed / voided transaction)
TRUE_FLAGS = {"1", "1.0", "true", "t", "y", "yes", "ya", "oo"}
# Apache Fineract / Mifos X LoanTransactionType codes (m_loan_transaction.transaction_type_enum)
FINERACT_TX = {"1": "disbursement", "2": "repayment", "3": "contra", "4": "waive interest", "5": "repayment at disbursement",
               "6": "write off", "7": "marked for rescheduling", "8": "recovery repayment", "9": "waive charges", "10": "accrual",
               "12": "initiate transfer", "13": "approve transfer", "14": "withdraw transfer", "15": "reject transfer",
               "16": "refund", "17": "charge payment", "18": "refund for active loan", "19": "income posting",
               "20": "credit balance refund", "21": "merchant issued refund", "22": "payout refund", "23": "goodwill credit",
               "24": "charge refund", "25": "chargeback", "26": "charge adjustment", "27": "charge off", "28": "down payment",
               "29": "reage", "30": "reamortize", "31": "interest payment waiver", "32": "accrual activity",
               "33": "interest refund", "34": "accrual adjustment"}

# koperasi and bank exports call the loan account "No. Rekening"; with bank words it is the borrower's bank account
REKENING_HDR = re.compile(r"^(no_|nomor_|nmr_)?(rek|rekening|norek)(_pinjaman|_kredit|_pembiayaan)?$")

def dates_from_payments(rp, led, nd):
    """Payment dates for schedule rows that show an amount paid but no date (nd), from a payments table of the same loans:
    collections are applied oldest installment first, and an installment counts as paid on the day the loan's running
    collections first cover its running amount paid. Returns dates indexed like rp[nd] (NaT where the payments fall short)."""
    loans_ = set(rp.loc[nd, "loan_id"])
    r = rp[rp["loan_id"].isin(loans_)].sort_values(["loan_id", "installment_number"])
    paid = r["paid_principal"].fillna(0) + (r["paid_interest"].fillna(0) if "paid_interest" in r else 0)
    r = r.assign(cum_=paid.groupby(r["loan_id"]).cumsum(), paid_=paid)
    p = led[led["loan_id"].isin(loans_) & (led["amount"] > 0)].sort_values(["loan_id", "payment_date"])
    p = p.assign(cum_=p.groupby("loan_id")["amount"].cumsum())
    out = pd.Series(pd.NaT, index=rp.index[nd], dtype="datetime64[ns]")
    by = dict(tuple(p.groupby("loan_id")))
    for i in out.index:
        q_ = by.get(r.at[i, "loan_id"])
        if q_ is None:
            continue
        hit = q_[q_["cum_"] >= r.at[i, "cum_"] - (0.005 * r.at[i, "paid_"] + 1)]
        if len(hit):
            out[i] = hit["payment_date"].iloc[0]
    return out

def type_ok(series, fld):
    v = nonblank(series).head(400)
    if len(v) == 0:
        return False
    if fld["type"] == "date":
        real = v[~v.map(is_placeholder)]
        if len(real) == 0:
            return fld["field"] == "payment_date"
        s = parse_dates(real)[0]
        return s.notna().mean() >= 0.6
    if fld["type"] == "number" and fld["field"] not in ("is_written_off", "is_reversed"):
        s = parse_numbers(v, NUM_KIND.get(fld["field"], "amount"))[0]
        if s.notna().mean() < 0.8:
            return False
        x = s.dropna()
        if fld["field"] in COUNT_LIMIT:
            # counts are small whole numbers: an installment AMOUNT ("Angsuran / Minggu", "Amortization") or an arrears
            # AMOUNT ("Jumlah Tunggakan (RM)") is not an installment number, months in arrears or days past due
            if len(x) and ((x - x.round()).abs() > 1e-9).mean() > 0.05:
                return False
            if len(x) and x.quantile(0.9) > COUNT_LIMIT[fld["field"]]:
                return False
        return True
    if fld["field"] == "currency":
        return v.astype(str).str.strip().str.fullmatch(r"(?i)[a-z]{3}|rp|rm|₱|\$|php|idr|myr").mean() >= 0.8
    if fld["field"] == "is_reversed":
        return v.astype(str).str.strip().str.lower().isin(TRUE_FLAGS | {"0", "0.0", "false", "f", "n", "no", "tidak", "hindi"}).mean() >= 0.95
    if fld["field"] == "transaction_type" and norm(str(series.name)).endswith("enum"):   # Fineract type codes
        return v.astype(str).str.strip().str.fullmatch(r"\d{1,2}").mean() >= 0.95
    if fld["field"] == "transaction_type":   # words like REPAYMENT / Disbursement, not a transaction number
        return v.astype(str).str.strip().str.fullmatch(r"[^\W\d]+([ _\-/.()&]+[^\W\d]+)*[ .()]*").mean() >= 0.8
    if fld["field"] in ("customer_id", "loan_id"):
        return not looks_names(v)
    if fld["field"] == "payment_frequency":
        return v.astype(str).map(parse_frequency).notna().mean() >= 0.8
    if fld["field"] == "collectibility":   # Kol 1-5 or words; numeric status codes (Fineract 300 / 600) are not grades
        x_ = pd.to_numeric(v.astype(str).str.strip(), errors="coerce")
        if x_.notna().mean() >= 0.8 and (x_.dropna() > 5).mean() > 0.2:
            return False
    if fld["field"] == "term_unit":      # "Merk/Type" (HONDA BEAT) is not a term unit
        vv = v.astype(str).str.strip().str.lower()
        return (vv.map(term_unit_of).notna() | vv.isin({"d", "w", "m", "h", "b"})).mean() >= 0.8
    return True

def fuzzy_ok(series, field, col):
    """Extra checks for a guessed (fuzzy) match: what the name alone can't tell."""
    if field == "product" and "purpose" in canon_tokens(col):       # "Tujuan Pinjaman" is the loan purpose
        return False
    if field in ("customer_id", "loan_id") and STAFF_HDR.search(norm(col)):   # "appuser_id" is who keyed the row
        return False
    if field in ("status", "collectibility") and STAFF_HDR.search(norm(col)):   # "Kolektor" (the collector) is not "Kol"
        return False
    if field in OVERDUE_NOT and "dpd" in canon_tokens(col) and canon_tokens(col) & {"interest", "fee", "penalty", "principal"}:
        return False      # "Interest Overdue" / "Fees Overdue" (Mifos X loan reports): an amount past due, not due or paid
    if field in OVERDUE_NOT and re.search(r"(^|_)income(_|$)", norm(col)):
        return False      # "Interest Income" (Mifos X TxnRunningBalances): accounting income, not an amount due or paid
    v = nonblank(series).head(400).astype(str).str.strip()
    if field == "rate_unit":      # "Jenis Suku Bunga/Imbalan" = 1 (a SLIK code for fixed / floating) is not a rate unit
        vv = v.str.lower()
        return len(vv) > 0 and (vv.isin(list(RATE_MULT)) | vv.map(unit_hint).notna()).mean() >= 0.8
    if field == "as_of_date":     # one date for the whole file; "Tanggal Kondisi" (a date per loan, mostly blank) is not
        real = v[~v.map(is_placeholder)]
        return len(real) >= 0.5 * max(len(v), 1) and len(real) > 0 and real.value_counts(normalize=True).iloc[0] >= 0.9
    return True

OVERDUE_NOT = {"due_principal", "due_interest", "due_amount", "paid_principal", "paid_interest", "paid_amount"}
COUNT_LIMIT = {"installment_number": 600, "dpd": 5000, "arrears_months": 120, "loan_term": 2000, "previous_loan_count": 500}
NAME_RE = re.compile(r"^[A-Za-z][A-Za-z.'\-]*(\s+[A-Za-z][A-Za-z.'\-]*){1,5}$")

AGING_BAND_RE = re.compile(r"(?i)^\s*(\d+\s*(months?|bulan|mths?|mos?)(\s*(&|and|dan)\s*(above|over|ke atas))?|\d+\s*(-|–|to|s/?d|hingga)\s*\d+|(over|above|>|lebih dari|more than)\s*\d+|\d+\s*\+|\d+\s*(and|&)\s*(above|over)|"
                           r"current|lancar|semasa|not\s*(yet\s*)?due|belum jatuh tempo|kasalukuyan)(\s*(days?|hari|dpd|araw))?\s*$")

def aging_wide(df, mp):
    """An aging report in wide format: one column per past-due band, each loan's balance in its band's column.
    Returns (band columns, status series, balance series) or None."""
    bands = [c for c in df.columns if AGING_BAND_RE.match(str(c))]
    if len(bands) < 3 or "loan_id" not in mp:
        return None
    vals = pd.DataFrame({c: parse_numbers(df[c], "amount")[0] for c in bands})
    pos = vals.fillna(0).abs() > 0.005
    rows = pos.any(axis=1)
    if rows.mean() < 0.5 or (pos[rows].sum(axis=1) == 1).mean() < 0.8:
        return None
    first = pos.idxmax(axis=1).where(rows, "")
    bal = pd.Series([vals.at[i, c] if c else np.nan for i, c in first.items()], index=df.index)
    return bands, first.astype(str), bal

HDR_THOUSAND = re.compile(r"(?i)(\(|\s|^)(rp|idr|php|p|rm|myr|usd)?\s*'?000s?\b|\bribu(an)?\b|\bthousands?\b|\(\s*rb\s*\)|\bin\s*k\b|\(\s*k\s*\)|\blibo\b")
HDR_MILLION = re.compile(r"(?i)\bjuta(an)?\b|\(\s*jt\s*\)|\bmillions?\b|\(\s*mn\s*\)|\bin\s*m\b|\(\s*m\s*\)|\bmilyon\b")

# columns naming people (field officers, collectors, sales staff) are not used as segments: their values are names
STAFF_HDR = re.compile(r"(^|_)(appuser|petugas|officer|collector|kolektor|penagih|agent|ao|cmo|staff|pegawai|karyawan|marketing|sales|surveyor|"
                       r"account_officer|loan_officer|ro|pic|handler|approver|analyst|analis|user|operator|teller|kasir|cashier)(_|$)")

ID_NORMS = [
    ("case and punctuation", lambda x: re.sub(r"[^0-9a-z]", "", x.lower())),
    ("leading zeros", lambda x: re.sub(r"(?<![0-9])0+(?=[0-9])", "", re.sub(r"[^0-9a-z]", "", x.lower()))),
    ("prefix letters and leading zeros", lambda x: (re.sub(r"\D", "", x).lstrip("0") or "0") if len(re.sub(r"\D", "", x)) >= 4 else x.lower()),
    # the running number at the end only ("DL-2506-01022" written as 1022 on a collector's sheet): used only when no two loans in
    # the loan list end in the same number
    ("the number at the end only", lambda x: (re.findall(r"\d+", x)[-1].lstrip("0") or "0") if re.findall(r"\d+", x) else x.lower()),
]

ID_HOW = {"zh": {"case and punctuation": "大小写和标点", "leading zeros": "前面补的 0", "prefix letters and leading zeros": "前缀字母和前面补的 0",
                 "the number at the end only": "只写了末尾的流水号", "other text next to the loan number": "贷款编号旁边还写了姓名等别的字"},
          "id": {"case and punctuation": "huruf besar-kecil dan tanda baca", "leading zeros": "angka 0 di depan",
                 "prefix letters and leading zeros": "huruf awalan dan angka 0 di depan", "the number at the end only": "hanya nomor urut di bagian akhir",
                 "other text next to the loan number": "ada teks lain di samping nomor pinjaman (misalnya nama)"}}

def mask_words(x):
    """A loan number shown as an example: words written beside the number (a borrower's name) become "…"."""
    toks = str(x).split()
    if len(toks) < 2 or not any(re.search(r"\d", t) for t in toks):
        return str(x)
    out = [("…" if re.fullmatch(r"[^\W\d_][^\W\d]*[.,]?", t) and len(t) >= 3 else t) for t in toks]
    return re.sub(r"(…\s*)+…", "…", " ".join(out))

def align_ids(loan_ids, other):
    """Loan IDs written differently in two files (LN000123 vs 123, 00123 vs 123, l-123 vs L123): returns
    (mapping other id -> loan id, how) when a normalisation links far more IDs than an exact match, else (None, None)."""
    loan_ids = pd.Series(sorted(set(loan_ids)))
    oth = pd.Series(sorted(set(other)))
    if len(oth) == 0 or oth.isin(set(loan_ids)).mean() >= 0.5:
        return None, None
    for how, f in ID_NORMS:
        kl = loan_ids.map(f)
        if kl.duplicated().any():
            continue
        lut = dict(zip(kl, loan_ids))
        ko = oth.map(f)
        hit = ko.map(lut)
        if hit.notna().mean() >= 0.9 and not hit.dropna().duplicated().any():
            return dict(zip(oth[hit.notna()], hit.dropna())), how
    return None, None

WIDE_RE = re.compile(r"^(?P<a>.*?\D)?\s*[#_\-]?\s*(?P<k>\d{1,3})\s*(?P<b>\D.*)?$")

def unwide(df):
    """A tracker with one block of columns per installment ("Due Date 1", "Amount Paid 1", "Due Date 2", ...):
    returns it as one row per loan and installment (column 'Installment No.' added), or None."""
    groups = {}
    for c in df.columns:
        m = WIDE_RE.match(str(c).strip())
        if not m or not (m.group("a") or m.group("b")):
            continue
        k = int(m.group("k"))
        if not 1 <= k <= 400:
            continue
        base = re.sub(r"\s+", " ", f"{(m.group('a') or '').strip(' #_-.')} {(m.group('b') or '').strip(' #_-.')}").strip()
        if len(base) < 2:
            continue
        groups.setdefault(base, {})[k] = c
    blocks = {b: g for b, g in groups.items() if len(g) >= 3}
    if len(blocks) < 2:
        return None
    ks = sorted(set.intersection(*[set(g) for g in blocks.values()]))
    if len(ks) < 3:
        return None
    used = {c for g in blocks.values() for c in g.values()}
    keep = [c for c in df.columns if c not in used]
    parts = []
    for k in ks:
        d = df[keep].copy()
        for b, g in blocks.items():
            d[b] = df[g[k]].values if k in g else ""
        d["Installment No."] = str(k)
        filled = (d[list(blocks)].astype(str).apply(lambda s: s.str.strip()) != "").any(axis=1)
        parts.append(d[filled])
    out = pd.concat(parts, ignore_index=True)
    return out, list(blocks), len(ks)

XL_ERR_RE = r"#(REF!|VALUE!|N/?A|DIV/0!|NAME\?|NUM!|NULL!|SPILL!|CALC!|GETTING_DATA)"

PAY_CHANNEL_RE = re.compile(r"(cash|gcash|g_cash|maya|paymaya|bank|bank_transfer|transfer|check|cheque|cheke|tseke|online|palawan|cebuana|"
                            r"mlhuillier|m_lhuillier|tunai|transfer_bank|ovo|dana|gopay|shopeepay|qris|duitnow|tng|touch_n_go|fpx|"
                            r"cash_payment|gcash_payment|bank_deposit|deposit)(_amount|_amt|_php|_rm|_rp)?")
AMOUNT_HDR_RE = re.compile(r"(^|_)(amount|amt|jumlah|nominal|halaga|hulog|bayad|bayaran|paid|payment|setoran|angsuran|collected|total|received)(_|$)")

DAY_TOTAL_RE = re.compile(r"(?i)^\s*(grand\s*)?(sub\s*-?\s*)?(total|jumlah|kabuuan|sum|合计|小计|总计)\b")

def day_grid(df, sdate):
    """Collections kept as a day grid: one row per loan, one column per day of the month ("1" ... "31", or the dates themselves),
    the amount collected that day in the cell. Returns (long frame with payment_date / paid_amount, n payments) or
    "no_month" (day numbers but no month in the sheet or file name) or None."""
    cols = [str(c).strip() for c in df.columns]
    days = {c: int(float(c)) for c in cols if re.fullmatch(r"\d{1,2}(\.0)?", c) and 1 <= int(float(c)) <= 31}
    when = {}
    if len(days) >= 28 and set(range(1, 29)) <= set(days.values()):
        if sdate is None:
            return "no_month"
        m0 = sdate.to_period("M")
        when = {c: pd.Timestamp(m0.year, m0.month, d) for c, d in days.items() if d <= m0.days_in_month}
    else:
        dc = [c for c in cols if re.search(r"\d", c) and not re.fullmatch(r"\d{1,4}(\.0)?", c)]
        if len(dc) >= 20:
            pd_ = parse_dates(pd.Series(dc))[0]
            ok = pd_.notna()
            if ok.sum() >= 20 and (pd_[ok].max() - pd_[ok].min()).days <= 62 and pd_[ok].is_unique:
                when = {c: t for c, t, o in zip(dc, pd_, ok) if o}
    if len(when) < 20:
        return None
    # the day cells must hold amounts (mostly blank or numbers), not statuses or dates
    cells = df[[c for c in df.columns if str(c).strip() in when]].astype(str).apply(lambda x: x.str.strip())
    filled = cells.stack()
    filled = filled[filled != ""]
    if len(filled) == 0 or parse_numbers(filled.head(2000))[0].notna().mean() < 0.9:
        return None
    keep = [c for c in df.columns if str(c).strip() not in when and not DAY_TOTAL_RE.match(str(c).strip()) and str(c).strip() not in days]
    if not keep:
        return None
    first = df[keep[0]].astype(str).str.strip()
    rows = ~(first.str.match(DAY_TOTAL_RE) | first.eq(""))
    parts = []
    for c in df.columns:
        k = str(c).strip()
        if k not in when:
            continue
        v = df.loc[rows, c].astype(str).str.strip()
        sel = v != ""
        if not sel.any():
            continue
        d = df.loc[rows, keep][sel.values].copy()
        d["payment_date"] = when[k].strftime("%Y-%m-%d")
        d["paid_amount"] = v[sel].values
        parts.append(d)
    if not parts:
        return None
    out = pd.concat(parts, ignore_index=True)
    amt = parse_numbers(out["paid_amount"])[0]
    out = out[amt.fillna(0) != 0].reset_index(drop=True)
    return out, len(out)

def loan_grid(df):
    """Collections kept with one column per loan (the loan number as the header) and one row per day, the amount collected
    in the cell. Returns (long frame with loan_id / payment_date / paid_amount, n payments, n loans) or None."""
    cols = [str(c).strip() for c in df.columns]
    body = [c for c in cols if not DAY_TOTAL_RE.match(c)]
    def idish(h):
        m = re.match(r"[A-Za-z]+", h)
        return bool(m) and " " not in h and len(re.findall(r"\d", h)) >= 3 and pd.isna(parse_dates(pd.Series([h]))[0].iat[0])
    pre = pd.Series([re.match(r"[A-Za-z]+", h).group(0).upper() for h in body if idish(h)])
    if len(pre) < 5:
        return None
    top = pre.value_counts().index[0]
    idc = [h for h in body if idish(h) and re.match(r"[A-Za-z]+", h).group(0).upper() == top]
    rest = [h for h in body if h not in idc]
    if len(idc) < 5 or len(idc) < 0.8 * (len(body) - 1) or not rest:
        return None
    cell = df.astype(str).apply(lambda x: x.str.strip())
    cell.columns = cols
    dcs = [h for h in rest if (cell[h] != "").any() and parse_dates(cell.loc[cell[h] != "", h])[0].notna().mean() >= 0.9]
    if len(dcs) != 1:
        return None
    filled = cell[idc].values[(cell[idc] != "").values]
    if len(filled) == 0 or parse_numbers(pd.Series(filled[:2000]))[0].notna().mean() < 0.9:
        return None
    dc = dcs[0]
    rows = cell[dc].ne("") & ~cell[dc].str.match(DAY_TOTAL_RE)
    long = cell.loc[rows, [dc] + idc].melt(id_vars=[dc], var_name="loan_id", value_name="paid_amount").rename(columns={dc: "payment_date"})
    long = long[long["paid_amount"] != ""]
    long = long[parse_numbers(long["paid_amount"])[0].fillna(0) != 0].reset_index(drop=True)
    if long.empty:
        return None
    return long[["loan_id", "payment_date", "paid_amount"]], len(long), long["loan_id"].nunique()

def rate_as_amount(lo):
    """An "interest rate" column that holds money: the interest for the whole loan (it grows with the amount lent, a steady
    share of it, and is far too big for a rate). Returns the yearly rate in % per loan, or None."""
    r, a_, n = lo["rate_raw"], lo["origination_amount"], lo["loan_term"]
    ok = r.notna() & (r > 0) & a_.notna() & (a_ > 0) & n.notna() & (n > 0)
    if ok.sum() < 30 or r[ok].median() < 50:
        return None
    share = r[ok] / a_[ok]
    if not (0.01 <= share.median() <= 2) or np.corrcoef(r[ok], a_[ok])[0, 1] < 0.9:
        return None
    return (r / a_ * 100 * 12 / n).where(ok)

def drop_overlap(d):
    """Payment records from several files or sheets whose periods overlap (two exports, Jan-Jun and May-Dec): where the rows
    of a later table inside the shared dates are, nearly all of them, the same rows as the earlier table's (loan, date,
    amounts), the later copies are left out. Rows repeated inside one table are never touched (two payments on one day
    are normal). Returns (frame, [(table a, table b, rows dropped, from, to)])."""
    keys = [c for c in ("loan_id", "payment_date", "paid_amount", "paid_principal", "paid_interest") if c in d.columns]
    if "payment_date" not in keys:
        return d, []
    when = parse_dates(d["payment_date"])[0]
    names = list(dict.fromkeys(d["_tbl"]))
    drop, out = pd.Series(False, index=d.index), []
    # cheap checks first, so a workbook of one sheet per loan (hundreds of sheets, no loan in two of them) is not compared
    # sheet by sheet: a pair needs overlapping dates and, with a loan column, at least 20 rows' worth of shared loans
    idx_ = d.groupby("_tbl", sort=False).indices
    span_ = {t: (when.iloc[idx_[t]].min(), when.iloc[idx_[t]].max()) for t in names}
    loans_ = {t: set(d["loan_id"].values[idx_[t]]) for t in names} if "loan_id" in keys else None
    for i, ta in enumerate(names):
        for tb in names[i + 1:]:
            (a0, a1), (b0, b1) = span_[ta], span_[tb]
            if pd.isna(a0) or pd.isna(b0) or max(a0, b0) > min(a1, b1):
                continue
            if loans_ is not None and loans_[ta].isdisjoint(loans_[tb]):
                continue
            ma, mb = d["_tbl"].eq(ta) & ~drop, d["_tbl"].eq(tb) & ~drop
            wa, wb = when[ma].dropna(), when[mb].dropna()
            if wa.empty or wb.empty:
                continue
            lo_, hi_ = max(wa.min(), wb.min()), min(wa.max(), wb.max())
            if lo_ > hi_:
                continue
            ia = ma & when.between(lo_, hi_)
            ib = mb & when.between(lo_, hi_)
            if ib.sum() < 20:
                continue
            ka = d.loc[ia, keys].astype(str).apply(lambda r: "|".join(r), axis=1)
            kb = d.loc[ib, keys].astype(str).apply(lambda r: "|".join(r), axis=1)
            # match copies one for one: the k-th repeat of a row in b needs a k-th repeat in a
            ra = ka + "#" + ka.groupby(ka).cumcount().astype(str)
            rb = kb + "#" + kb.groupby(kb).cumcount().astype(str)
            hit = rb.isin(set(ra))
            if hit.mean() >= 0.9:
                drop.loc[hit[hit].index] = True
                out.append((ta, tb, int(hit.sum()), lo_.strftime("%Y-%m-%d"), hi_.strftime("%Y-%m-%d")))
    return d[~drop].reset_index(drop=True), out

# an accounting journal or general-ledger export (QuickBooks, Xero, Jurnal.id, Accurate, AutoCount, SQL Account, ...):
# one line per account per transaction, with Account, Debit and Credit columns
JR_ACC = re.compile(r"^(account|accounts|account_(name|description|desc|title)|akun|nama_akun|perkiraan|nama_perkiraan|akaun|nama_akaun|"
                    r"gl_account|ledger_account|coa|split|科目|会计科目|科目名称)$")
JR_DR = re.compile(r"^(debit|debet|dr|debit_amount|jumlah_debit|借方|借方金额)(_[a-z]{2,3})?$")
JR_CR = re.compile(r"^(credit|kredit|cr|credit_amount|jumlah_kredit|贷方|贷方金额)(_[a-z]{2,3})?$")
JR_DATE = re.compile(r"(^|_)(date|tanggal|tgl|tarikh|petsa)($|_)|日期")
JR_NUM = re.compile(r"^(num|no|number|doc_no|document_no|voucher|voucher_no|no_bukti|nomor|no_transaksi|nomor_transaksi|no_voucher|"
                     r"bil|no_rujukan|transaction_no|entry_no|journal_no|凭证号|凭证编号|凭证字号)$")
JR_BAL = re.compile(r"(^|_)(saldo|balance|running_balance)($|_)|余额")
JR_CODE = re.compile(r"^(account|akun|akaun|gl)_?(code|no|number|kode|kod)$|^(kode|kod|no)_(akun|akaun|perkiraan)$|科目编码|科目代码")
JR_FEE = re.compile(r"late|penalt|denda|lewat|caj|charge|fee|multa|罚息|滞纳")
JR_NAME = re.compile(r"^(name|customer|contact|kontak|pelanggan|nama|payee|pelanggan_name|客户|往来单位)$")
JR_LOAN = re.compile(r"loan|receivable|piutang|pinjaman|pembiayaan|pautang|贷款|应收")
JR_NOT_LOAN = re.compile(r"payable|hutang|\bbayar|allowance|provision|cadangan|penyisihan|income|revenue|pendapatan|收入|应付|准备")
JR_CASH = re.compile(r"cash|bank|\bkas\b|^kas|tunai|undeposited|gcash|maya|petty|savings|checking|current account|giro|tabungan|"
                     r"现金|银行|库存现金|\bbca\b|\bbri\b|\bbni\b|mandiri|maybank|cimb|\bbdo\b|\bbpi\b|metrobank|landbank|rcbc|unionbank")


def journal_receipts(df):
    """An accounting journal: returns (one row per deposit that debits a cash or bank account and credits a loan
    receivable account: date, number, name, memo, cash received; counts), or None when the table is not a journal."""
    cols = list(df.columns)
    pick = lambda rx: next((c for c in cols if rx.search(norm(c)) or rx.search(str(c).strip().lower())), None)
    acc, dr, cr = pick(JR_ACC), pick(JR_DR), pick(JR_CR)
    sectioned = False
    if not acc and dr and cr and dr != cr and pick(JR_DATE):
        # a general ledger grouped by account ("Buku Besar"): each account is a block under a heading row ("1-1301 Piutang
        # Pinjaman"), its lines carry a date; opening-balance and total rows carry none
        dcol = pick(JR_DATE)
        cell = df.fillna("").astype(str).apply(lambda x: x.str.strip())
        filled = (cell != "").sum(axis=1)
        first = cell.apply(lambda r: next((v for v in r if v), ""), axis=1)
        head = (filled == 1) & (cell[dr] == "") & (cell[cr] == "") & first.str.contains(r"[^\W\d_]", regex=True)
        head &= ~cell.apply(lambda r: bool(re.search(r"(?i)^(saldo|opening|balance|total|jumlah|合计|期初|余额)", " ".join(v for v in r if v))), axis=1)
        if head.sum() >= 1:
            name = first.where(head, None).ffill().fillna("")
            df = df.copy()
            df["Account"] = name.where(~head & (cell[dcol] != ""), "")
            df.loc[head, dcol] = ""
            cols, acc, sectioned = list(df.columns), "Account", True
    if not (acc and dr and cr) or len({acc, dr, cr}) < 3:
        return None
    dt, nm, num_ = pick(JR_DATE), pick(JR_NAME), pick(JR_NUM)
    texts = [c for c in cols if c not in (acc, dr, cr, dt, nm, num_) and not JR_CODE.search(norm(c))
             and not re.search(r"(^|_)(saldo|balance|running_balance)($|_)|余额", norm(c))
             and not re.search(r"(^|_)(type|tipe|jenis|kind)($|_)|类型", norm(c))]
    if not dt:
        return None
    s = lambda c: df[c].fillna("").astype(str).str.strip() if c else pd.Series([""] * len(df), index=df.index)
    a_, d_raw, n_raw, nm_raw = s(acc), s(dt), s(num_), s(nm)
    dv = parse_numbers(df[dr])[0].fillna(0.0) if dr else 0
    cv = parse_numbers(df[cr])[0].fillna(0.0) if cr else 0
    line = a_ != ""
    if line.sum() < 10:
        return None
    texts = [c for c in texts if (s(c)[line] != "").any()]
    gid, g, prev_line, last = [], 0, False, ("", "")
    if sectioned and num_ and (n_raw[line] != "").mean() >= 0.95:
        keys = pd.Series(list(zip(d_raw, n_raw)), index=df.index)
        codes = {k: i + 1 for i, k in enumerate(dict.fromkeys(keys[line]))}
        gid = [codes[k] if ln else -1 for k, ln in zip(keys, line)]
    for i in (range(len(df)) if not gid else []):
        if not line.iat[i]:
            prev_line = False; gid.append(-1); continue
        key = (d_raw.iat[i], n_raw.iat[i])
        if not prev_line or (d_raw.iat[i] and (key != last)):
            g += 1
        if d_raw.iat[i]:
            last = key
        gid.append(g); prev_line = True
    w = pd.DataFrame({"g": gid, "acc": a_.str.lower(), "ao": a_, "dr": dv, "cr": cv, "d": d_raw.replace("", np.nan), "n": n_raw.replace("", np.nan),
                      "nm": nm_raw.replace("", np.nan), "t": [" ".join(x for x in r if x) for r in zip(*[s(c) for c in texts])] if texts else ""})
    w = w[w["g"] >= 0]
    w[["d", "n", "nm"]] = w.groupby("g")[["d", "n", "nm"]].transform(lambda x: x.ffill().bfill())
    loan_acc = w["acc"].str.contains(JR_LOAN) & ~w["acc"].str.contains(JR_NOT_LOAN)
    cash_acc = w["acc"].str.contains(JR_CASH) & ~loan_acc
    fee_acc = w["acc"].str.contains(JR_FEE) & ~loan_acc & ~cash_acc
    w["fee"] = np.where(fee_acc, w["cr"], 0.0)
    w["lr_cr"], w["lr_dr"] = (loan_acc & (w["cr"] > 0)), (loan_acc & (w["dr"] > 0))
    w["cash_dr"], w["cash_cr"] = np.where(cash_acc, w["dr"], 0.0), (cash_acc & (w["cr"] > 0))
    g_ = w.groupby("g").agg(d=("d", "first"), n=("n", "first"), nm=("nm", "first"), lr_cr=("lr_cr", "any"), lr_dr=("lr_dr", "any"),
                            cash=("cash_dr", "sum"), cash_cr=("cash_cr", "any"), amt=("dr", "sum"), fee=("fee", "sum"),
                            t=("t", lambda x: " | ".join(dict.fromkeys(v for v in x if v))))
    w["lr_cr_amt"] = np.where(loan_acc, w["cr"], 0.0)
    g_["lr_amt"] = w.groupby("g")["lr_cr_amt"].sum()
    coll = g_[g_["lr_cr"] & (g_["cash"] > 0)]
    only_loan = bool(len(w)) and bool(loan_acc.all()) and coll.empty
    only_cash = bool(len(w)) and not bool(loan_acc.any()) and bool(cash_acc.all())
    if only_loan:   # only the loan account's ledger was exported: its credits are the repayments (principal)
        coll = g_[g_["lr_cr"]].copy()
        coll["cash"] = coll["lr_amt"]
    elif only_cash:   # only the cash and bank accounts: every amount received is a candidate; the loan number decides
        coll = g_[g_["cash"] > 0].copy()
    cnt = {"tx": len(g_), "coll": len(coll), "release": int((g_["lr_dr"] & g_["cash_cr"]).sum()),
           "writeoff": 0 if only_loan else int((g_["lr_cr"] & (g_["cash"] <= 0) & (g_["amt"] > 0)).sum()),
           "zero": int(((g_["amt"] == 0) & (g_["lr_cr"] | g_["lr_dr"] | (g_["cash"] == 0))).sum()),
           "acc": sorted(set(w.loc[loan_acc & w["lr_cr"], "ao"]))[:3], "cash_acc": sorted(set(w.loc[cash_acc & (w["dr"] > 0) & w["g"].isin(coll.index), "ao"]))[:4],
           "fee_acc": sorted(set(w.loc[fee_acc & (w["cr"] > 0) & w["g"].isin(coll.index), "ao"]))[:3],
           "cols": [acc, dr, cr], "only_loan": only_loan, "only_cash": only_cash, "sectioned": sectioned}
    if only_cash:
        cnt["acc"] = sorted(set(w["ao"]))[:4]
    if only_loan:
        g_["crs"] = w.groupby("g")["cr"].sum()
        cnt["release"] = int((g_["lr_dr"] & ~g_["lr_cr"]).sum())
        cnt["zero"] = int(((g_["amt"] == 0) & (g_["crs"] == 0)).sum())
    cnt["other"] = cnt["tx"] - cnt["coll"] - cnt["release"] - cnt["writeoff"] - cnt["zero"]
    out = pd.DataFrame({"Payment Date": coll["d"].fillna("").values,
                        (nm or "Customer"): coll["nm"].fillna("").values, " + ".join(map(str, texts)) or "Memo": coll["t"].values,
                        ("Principal Paid" if only_loan else "Amount Paid"): coll["cash"].map(lambda x: f"{x:.2f}").values})
    if (coll["fee"] > 0).any():   # a late charge credited to its own income account: kept as the late fee inside the payment
        out["Late Fee"] = coll["fee"].map(lambda x: f"{x:.2f}").values
    memo = " + ".join(map(str, texts)) or "Memo"
    cnt["src"] = {"Payment Date": dt, "Amount Paid": dr, "Principal Paid": cr, f"{memo} (loan no.)": memo,
                  "Late Fee": f'{cr} ({", ".join(cnt["fee_acc"])})'}
    return out, cnt

CT_TYPE = re.compile(r"^(transaction_type|txn_type|type|tipe|tipe_transaksi|jenis|jenis_transaksi|transaksi|jenis_dokumen|doc_type|交易类型|类型|单据类型)$")
CT_AMT = re.compile(r"^(amount|jumlah|nilai|amaun|total|金额|发生额)(_[a-z]{2,3})?$")
CT_PAY = re.compile(r"(?i)^(payment|receive payment|customer payment|receipt|sales receipt|official receipt|pembayaran|penerimaan|bayaran|terimaan|resit|收款|回款|还款)")


def customer_receipts(df):
    """An accounting package's transaction list by customer ("Transaction List by Customer", "Customer Payments"): a type
    column (Invoice, Payment, ...) and one amount, no debit and credit. Returns (the payment rows: date, text, amount;
    counts) or None."""
    cols = list(df.columns)
    pick = lambda rx: next((c for c in cols if rx.search(norm(c)) or rx.search(str(c).strip().lower())), None)
    if pick(JR_DR) or pick(JR_CR):
        return None
    ty, am, dt = pick(CT_TYPE), pick(CT_AMT), pick(JR_DATE)
    if not (ty and am and dt) or len({ty, am, dt}) < 3:
        return None
    t = df[ty].fillna("").astype(str).str.strip()
    filled = t != ""
    pay = t.str.match(CT_PAY) & filled
    if pay.sum() < 10 or (filled & ~pay).sum() < 1:   # needs other types beside payments; a plain collections log is read as it is
        return None
    texts = [c for c in cols if c not in (ty, am, dt) and not JR_CODE.search(norm(c)) and not JR_BAL.search(norm(c))
             and not re.search(r"^(posting|posted|cleared|account|akun|akaun|科目)$", norm(c)) and (df.loc[pay, c].fillna("").astype(str).str.strip() != "").any()]
    memo = " + ".join(map(str, texts)) or "Memo"
    amt = parse_numbers(df.loc[pay, am])[0]
    out = pd.DataFrame({"Payment Date": df.loc[pay, dt].fillna("").astype(str).values,
                        memo: [" | ".join(v for v in r if v) for r in zip(*[df.loc[pay, c].fillna("").astype(str).str.strip() for c in texts])] if texts else "",
                        "Amount Paid": amt.abs().map(lambda x: "" if pd.isna(x) else f"{x:.2f}").values})
    kinds = t[filled & ~pay].value_counts()
    cnt = {"n": int(pay.sum()), "other": int((filled & ~pay).sum()), "kinds": [str(k) for k in kinds.index[:4]], "type": ty,
           "src": {"Payment Date": dt, "Amount Paid": am, f"{memo} (loan no.)": memo}}
    return out, cnt

COUNTRY_SIGNS = {   # currency marks count 3, words seen in column headers count 1
    "ID": (r"\brp\.?\s*\d|\bidr\b|rupiah", {"tanggal", "tgl", "pinjaman", "angsuran", "cicilan", "bunga", "pokok", "nasabah", "kolektibilitas",
                                             "pencairan", "jatuh", "tempo", "sisa", "denda", "setoran", "realisasi", "plafon", "anggota"}),
    "PH": (r"₱|\bphp\b|\bpesos?\b", {"petsa", "utang", "hulog", "amortization", "pn", "or", "released", "borrower", "pautang", "bayad", "semi"}),
    "MY": (r"\brm\s*\d|\bmyr\b|ringgit", {"tarikh", "tempoh", "ansuran", "baki", "faedah", "akaun", "peminjam", "tertunggak", "bil", "bayaran", "kp", "amaun"}),
}

def guess_country(tables):
    """Country of the book from currency marks in amount-like values and the language of the headers; None if unclear."""
    score = {k: 0.0 for k in COUNTRY_SIGNS}
    for t in tables:
        toks = {w for c in t["df"].columns for w in norm(c).split("_")}
        sample = " ".join(t["df"].head(200).astype(str).values.ravel().tolist()).lower()
        for k, (cur, words) in COUNTRY_SIGNS.items():
            score[k] += 3 * min(len(re.findall(cur, sample)), 20) / 20 + len(toks & words)
    best = sorted(score.items(), key=lambda x: -x[1])
    if best[0][1] >= 2 and best[0][1] >= 1.5 * max(best[1][1], 0.5):
        return best[0][0]
    return None

CANCEL_RE = re.compile(r"(?i)\b(?:batal|dibatalkan|cancel+ed|cancel|void|voided|ditolak|tolak|rejected|reject|declined|withdrawn|reversed|kanselado)\b")

def tenure_of(v, header=""):
    """'new' / 'repeat' / '' from a new-or-repeat column. A yes/no flag means what the column name says:
    is_repeat = Y is a repeat customer, first_loan / nasabah_baru = Y is a new one."""
    x = str(v).strip().lower()
    if not x or x in ("nan", "none", "-"):
        return ""
    if re.search(r"repeat|ulang|lama|existing|returning|\bold\b|\bro\b|top ?up|renewal|luma|dati|老客|复贷|续贷", x):
        return "repeat"
    if re.search(r"\bnew\b|baru|first|bago|fresh|\bntb\b|新客|首贷", x):
        return "new"
    yes = x in ("1", "y", "yes", "ya", "true", "t", "oo", "是")
    no = x in ("0", "n", "no", "tidak", "false", "f", "hindi", "bukan", "否")
    if not (yes or no):
        return ""
    h = norm(header)
    flag_new = bool(re.search(r"new|baru|first|bago|pertama", h)) and not re.search(r"repeat|ulang|lama|existing", h)
    return ("new" if yes else "repeat") if flag_new else ("repeat" if yes else "new")

def term_unit_of(v):
    """Unit written in one term value ('25 minggu', '6 bulan', '30 days'), or None."""
    v = str(v).lower()
    for unit, pat in (("days", r"hari|day|araw"), ("weeks", r"minggu|week|linggo|linggu|\bwk"), ("months", r"bulan|month|buwan|\bmos?\b|\bbln\b|\bbl\b")):
        if re.search(pat, v):
            return unit
    return None

def segment_candidate(series):
    """An unused loan-table column worth comparing loans by (secured/unsecured, branch, group, employer type):
    filled in for most loans, 2-8 different values, text rather than amounts or dates."""
    v = series.astype(str).str.strip()
    nb = v[(v != "") & ~v.str.lower().isin({"nan", "none", "null", "-", "n/a"})]
    if len(series) == 0 or len(nb) < 0.8 * len(series):
        return False
    k = nb.nunique()
    if not 2 <= k <= 8:
        return False
    if nb.str.fullmatch(r"[\d.,\s%+-]+").mean() > 0.5:          # numbers
        return False
    if parse_dates(nb.head(200))[0].notna().mean() > 0.5:      # dates
        return False
    return nb.value_counts(normalize=True).iloc[0] < 0.95      # not one value for nearly everyone

def looks_names(series):
    """Personal names: mostly 2-6 alphabetic words, no digits, and many different values (product or branch names repeat)."""
    v = nonblank(series).astype(str).str.strip().head(400)
    if len(v) < 5:
        return False
    return v.str.match(NAME_RE).mean() > 0.8 and v.nunique() / len(v) > 0.5

FREQ_WORDS = [  # (pattern, label, days between installments; None = monthly calendar)
    (r"semi[\s-]*month|bi[\s-]*month(ly)?\b.*twice|twice a month|kinsenas|15th|setengah bulan|2x\s*sebulan|dua kali sebulan|separuh bulan", "semi-monthly", 365.25 / 24),
    (r"bi[\s-]*week|fortnight|2\s*minggu|dwi[\s-]*minggu|dua minggu|kada dalawang linggo|biweekly", "bi-weekly", 14),
    (r"week|minggu|linggo|linggu|mingguan", "weekly", 7),
    (r"daily|harian|hari|araw", "daily", 1),
    (r"bullet|lump|one[\s-]*time|sekaligus|sekali bayar", "bullet", None),
    (r"month|bulan|buwan|bulanan", "monthly", None),
]

FREQ_ZH = {"semi-monthly": "半月一期", "bi-weekly": "两周一期", "weekly": "按周", "daily": "按天", "bullet": "到期一次还清", "monthly": "按月"}

def parse_frequency(v):
    v = str(v).strip().lower()
    if not v:
        return None
    for pat, lab, _ in FREQ_WORDS:
        if re.search(pat, v):
            return lab
    return None

def looks_pii(series):
    v = nonblank(series).astype(str).str.strip().head(300)
    if len(v) < 5:
        return False
    vv = v.str.replace(r"[\s().-]", "", regex=True)
    return (vv.str.match(PHONE_RE).mean() > 0.5 or v.str.match(EMAIL_RE).mean() > 0.5 or v.str.match(NATID_RE).mean() > 0.5
            or looks_names(series))

def map_table(df, fields, override, pii_aliases=frozenset()):
    """Map one table's columns to Lenty fields: manual > exact/alias > fuzzy (token synonyms, typos), each fuzzy
    match checked against the column's values. Returns mapping, how, score, pii, unused."""
    cols = list(df.columns)
    mapping, how, score = {}, {}, {}
    for f, c in (override or {}).items():
        if c in cols:
            mapping[f], how[f], score[f] = c, "manual", 1.0
    used = set(mapping.values())
    by_norm = {}
    for c in cols:
        by_norm.setdefault(norm(c), c)
    byname = {f["field"]: f for f in fields}
    for fld in fields:
        if fld["field"] in mapping:
            continue
        for a in fld["aliases"]:
            c = by_norm.get(a)
            if c is not None and c not in used and nonblank(df[c]).shape[0] and \
                    not (fld["field"] in ("loan_id", "customer_id") and is_row_number(df[c], c)) and \
                    ((fld["type"] != "date" and fld["field"] not in COUNT_LIMIT) or type_ok(df[c], fld)):
                mapping[fld["field"]], how[fld["field"]], score[fld["field"]] = c, ("exact" if a == norm(fld["field"]) else "alias"), 1.0
                used.add(c)
                break
    def is_pii(c):
        n = norm(c)
        return n in pii_aliases or bool(set(n.split("_")) & PII_TOKENS) or looks_pii(df[c])
    pii_cols = {c for c in cols if c not in used and is_pii(c)}
    cands = []
    for fld in fields:
        if fld["field"] in mapping or fld["level"] == "never":
            continue
        for c in cols:
            if c in used or c in pii_cols or is_api_amount(c):
                continue
            s = field_score(c, fld)
            if fld["field"] == "loan_term" and "installment" in canon_tokens(c) and "origination_date" not in mapping:
                continue          # "No. of installments" is a term only in a loan list; in a payment record it is the installment number
            if s >= 0.7 and not (fld["field"] in ("dpd", "arrears_months", "installment_number")
                                 and canon_tokens(c) & {"amount", "balance", "principal", "interest", "fee"}):
                cands.append((s, fld["field"], c))
    for s, f, c in sorted(cands, key=lambda x: -x[0]):
        if f in ("total_payable", "paid_to_date", "last_payment_date"):   # total_payable matched last, only in a loan list
            continue          # ("Amaun Diterima" in a payment record is not it); paid to date / last payment: by name only
        if f in mapping or c in used or not type_ok(df[c], byname[f]) or not fuzzy_ok(df[c], f, c):
            continue
        if f in ("loan_id", "customer_id", "installment_number") and is_row_number(df[c], c):
            continue          # a running row number ("No") is not an installment number either
        mapping[f], how[f], score[f] = c, "fuzzy", round(s, 2)
        used.add(c)
    # "No. Rekening" with no other loan ID in the table: the loan account number, not personal data
    if "loan_id" not in mapping:
        rek = [c for c in cols if c in pii_cols and REKENING_HDR.match(norm(c)) and not looks_pii(df[c])
               and nonblank(df[c]).shape[0]]
        if len(rek) == 1:
            mapping["loan_id"], how["loan_id"], score["loan_id"] = rek[0], "rekening", 0.9
            used.add(rek[0]); pii_cols.discard(rek[0])
    # a transactions export (a type column and a value date, e.g. a core-banking API dump): the "booking date" and
    # "amount" there are the transaction's, not a disbursement's
    if {"transaction_type", "payment_date"} <= set(mapping):
        for f in ("origination_date", "application_date"):
            if f in mapping:
                used.discard(mapping.pop(f)); how.pop(f, None); score.pop(f, None)
        # (a bare "Principal" next to an "Interest" column, as in Mifos X's TxnRunningBalances report, is the principal
        # part of each transaction: the payment-record rule below reads it as principal paid)
        if "origination_amount" in mapping and "paid_amount" not in mapping and canon_tokens(mapping["origination_amount"]) != {"principal"}:
            mapping["paid_amount"], how["paid_amount"], score["paid_amount"] = mapping.pop("origination_amount"), "context", 0.85
            how.pop("origination_amount", None); score.pop("origination_amount", None)
    # a payment record (payment date, no due date or disbursement date): bare "Pokok", "Jasa/Bunga", "Jumlah", "Denda",
    # also "Angsuran Pokok" / "Angsuran Bunga", are what was paid, not the loan's principal, rate or amount
    if "payment_date" in mapping and not ({"due_date", "origination_date"} & set(mapping)):
        bare = {"principal": "paid_principal", "interest": "paid_interest", "amount": "paid_amount", "penalty": "late_fee_paid"}
        for c in cols:
            if c in pii_cols:
                continue
            C = canon_tokens(c) - {"paid", "installment"}    # koperasi payment logs say "Angsuran Pokok" for principal paid
            if len(C) != 1 or next(iter(C)) not in bare:
                continue
            tgt = bare[next(iter(C))]
            cur = next((f for f, cc in mapping.items() if cc == c), None)
            if cur == tgt or tgt in mapping and mapping[tgt] != c:
                continue
            if cur not in (None, "due_principal", "due_interest", "due_amount", "interest_rate", "origination_amount", "fee_amount"):
                continue
            x = parse_numbers(nonblank(df[c]).head(400), "amount")[0]
            if x.notna().mean() < 0.8:
                continue
            if cur:
                mapping.pop(cur); how.pop(cur, None); score.pop(cur, None)
            mapping[tgt], how[tgt], score[tgt] = c, "context", 0.85
            used.add(c)
    # an installment schedule (due date and installment number): a bare "Bunga" / "Jasa" / "Interest" amount next to the
    # due principal is the interest due in that installment, not the loan's rate (multifinance installment cards)
    if {"due_date", "installment_number"} <= set(mapping) and "due_interest" not in mapping:
        for c in cols:
            if c in pii_cols or canon_tokens(c) - {"installment", "due"} != {"interest"}:
                continue
            cur = next((f for f, cc in mapping.items() if cc == c), None)
            if cur not in (None, "interest_rate"):
                continue
            x = parse_numbers(nonblank(df[c]).head(400), "amount")[0]
            if x.notna().mean() < 0.8 or x.median() < 1000:       # a rate, not an amount
                continue
            if cur:
                mapping.pop(cur); how.pop(cur, None); score.pop(cur, None)
            mapping["due_interest"], how["due_interest"], score["due_interest"] = c, "context_sched", 0.85
            used.add(c)
            break
    # the same for principal: on installment rows with no disbursement date, a bare "principal_amount" is the principal
    # due in that installment (Apache Fineract's m_loan_repayment_schedule), not the loan amount
    if {"due_date", "installment_number"} <= set(mapping) and "due_principal" not in mapping and "origination_date" not in mapping:
        for c in cols:
            if c in pii_cols or canon_tokens(c) - {"installment", "due", "amount"} != {"principal"}:
                continue
            cur = next((f for f, cc in mapping.items() if cc == c), None)
            if cur not in (None, "origination_amount"):
                continue
            if cur:
                mapping.pop(cur); how.pop(cur, None); score.pop(cur, None)
            mapping["due_principal"], how["due_principal"], score["due_principal"] = c, "context_sched_p", 0.85
            used.add(c)
            break
    # a loan list (disbursement date, no payment date or installment number): a "total payable" or "paid" column is
    # not a payment record
    if "origination_date" in mapping and not ({"payment_date", "installment_number"} & set(mapping)):
        for f in ("paid_amount", "paid_principal", "paid_interest"):
            if how.get(f) == "fuzzy":
                used.discard(mapping.pop(f)); how.pop(f); score.pop(f)
        for s, f, c in sorted(cands, key=lambda x: -x[0]):
            if f == "total_payable" and f not in mapping and c not in used and type_ok(df[c], byname[f]) and fuzzy_ok(df[c], f, c):
                mapping[f], how[f], score[f] = c, "fuzzy", round(s, 2)
                used.add(c)
    # installment rows (a due date, no disbursement date) with a term-like column that counts 1, 2, 3 ... within each loan
    # ("期数", "No. of repayments"): it is the installment number, not the term
    if "loan_term" in mapping and "installment_number" not in mapping and "due_date" in mapping and "loan_id" in mapping \
            and "origination_date" not in mapping:
        v_ = pd.to_numeric(df[mapping["loan_term"]], errors="coerce")
        if v_.notna().mean() > 0.9:
            g_ = v_.groupby(df[mapping["loan_id"]].astype(str).str.strip())
            if g_.size().max() > 1 and (g_.min() == 1).mean() > 0.9 and (g_.nunique() == g_.size()).mean() > 0.9:
                c_ = mapping.pop("loan_term"); how.pop("loan_term", None); score.pop("loan_term", None)
                mapping["installment_number"], how["installment_number"], score["installment_number"] = c_, "values", 0.9
    # a fuzzy match only counts if its group also has another matched field
    for grp in ("loans", "repayments", "monthly_snapshot"):
        gf = [f for f in mapping if f != "loan_id" and grp in byname[f]["groups"]]
        if len(gf) < 2:
            for f in gf:
                if how[f] == "fuzzy" and byname[f]["groups"] == [grp]:
                    used.discard(mapping.pop(f)); how.pop(f); score.pop(f)
    pii, unused = [], []
    for c in cols:
        if c in used:
            continue
        if c in pii_cols:
            pii.append(c)
        elif nonblank(df[c]).shape[0]:
            unused.append(c)
    return mapping, how, score, pii, unused

def table_groups(mp):
    has = set(mp)
    g = set()
    if {"origination_date", "origination_amount"} <= has:
        g.add("loans")
    if ("due_date" in has or ("installment_number" in has and {"due_principal", "due_amount", "due_interest"} & has)) and \
            ({"payment_date", "paid_principal", "paid_interest", "due_principal"} & has):
        g.add("repayments")
    if {"dpd", "collectibility", "status"} & has:
        g.add("monthly_snapshot")
    if "repayments" not in g and "payment_date" in has and ({"paid_amount", "paid_principal", "paid_interest"} & has):
        g.add("ledger")
    if not g and "loan_id" in has and {"writeoff_date", "writeoff_amount"} & has:
        g.add("writeoffs")   # a write-off register kept apart from the loan list: loan number, write-off date and/or amount
    return g

def tables_label(names, lang="en"):
    """'book.xlsx:Jan 2025, book.xlsx:Feb 2025, ...' -> 'book.xlsx (23 sheets)'."""
    by = {}
    for n in sorted(set(names)):
        by.setdefault(n.split(":")[0], []).append(n)
    out = [v[0] if len(v) == 1 else (f"{k}（{len(v)} 个 sheet）" if lang == "zh" else f"{k} ({len(v)} sheets)") for k, v in by.items()]
    return ("、" if lang == "zh" else ", ").join(out)

def closest_columns(tables, fld, k=2):
    sc = []
    for t in tables:
        for c in t["df"].columns:
            if c in t["map"].values() or c in t["pii"]:
                continue
            s = field_score(c, fld)
            if s >= 0.3 and type_ok(t["df"][c], fld):
                sc.append((s, c))
    sc = sorted(set(sc), key=lambda x: -x[0])
    return [c for s, c in sc[:k]]

# ---------------------------------------------------------------- main build
def mord(s):
    """Month ordinal (same as pandas Period('M').ordinal); NaN for missing dates."""
    return (s.dt.year - 1970) * 12 + s.dt.month - 1

def month_end(ords):
    return pd.PeriodIndex.from_ordinals(ords, freq="M").to_timestamp(how="end").normalize()

def bucket_of(dpd):
    return np.select([dpd <= 0, dpd <= 30, dpd <= 60, dpd <= 90, dpd <= 120, dpd <= 150, dpd <= 180],
                     [0, 1, 2, 3, 4, 5, 6], default=7)

def build_performance(lo, rp, as_of, last_ord, writeoff_dpd, tol=0.01):
    """Rebuild Lenty performance_monthly from loans + installment history."""
    lo = lo[lo["orig_ord"] <= last_ord].copy()
    n_mob = (last_ord - lo["orig_ord"] + 1).astype(int).values
    grid = pd.DataFrame({
        "loan_id": np.repeat(lo["loan_id"].values, np.asarray(n_mob).astype(np.intp)),
        "months_on_book": np.concatenate([np.arange(k) for k in n_mob]) if len(n_mob) else np.array([], int),
    })
    grid["ord"] = np.repeat(lo["orig_ord"].values, np.asarray(n_mob).astype(np.intp)) + grid["months_on_book"]
    grid = grid.merge(lo[["loan_id", "origination_date", "origination_amount", "interest_rate", "loan_term",
                          "orig_ord", "writeoff_date"]], on="loan_id", how="left")
    # cash by month (payments before disbursement month go to MOB0)
    pay = rp[rp["pay_ok"]].merge(lo[["loan_id", "orig_ord"]], on="loan_id")
    pay["ord"] = np.maximum(mord(pay["payment_date"]).astype("int64"), pay["orig_ord"])
    cash = pay.groupby(["loan_id", "ord"], as_index=False)[["paid_principal", "paid_interest"]].sum()
    grid = grid.merge(cash, on=["loan_id", "ord"], how="left")
    grid[["paid_principal", "paid_interest"]] = grid[["paid_principal", "paid_interest"]].fillna(0.0)
    grid = grid.sort_values(["loan_id", "months_on_book"]).reset_index(drop=True)
    grid["cum_paid_principal"] = grid.groupby("loan_id")["paid_principal"].cumsum()
    grid["outstanding_balance"] = (grid["origination_amount"] - grid["cum_paid_principal"]).clip(lower=0).round(2)
    # open installments: due <= month-end < settle date
    ins = rp[rp["due_date"].notna()].merge(lo[["loan_id"]], on="loan_id")
    settled = ins["pay_ok"] & (ins["paid_principal"] >= ins["due_principal"] - tol)
    start = mord(ins["due_date"]).astype("int64").values
    end = np.where(settled, mord(ins["payment_date"]).fillna(last_ord + 1).values, last_ord + 1)
    if "_closed" in ins:   # replaced by a restructure: overdue until the new loan starts, then ended (restructured loans)
        cl_ = ins["_closed"].notna().values
        end = np.where(cl_, mord(ins["_closed"]).fillna(last_ord + 1).values, end)
    end = np.minimum(end.astype("int64"), last_ord + 1)
    k = np.clip(end - start, 0, None)
    if k.sum() > 0:
        rid = np.repeat(np.arange(len(ins)), np.asarray(k).astype(np.intp))   # intp: 32-bit where the kit runs in a browser
        offs = np.concatenate([np.arange(x) for x in k if x > 0])
        op = pd.DataFrame({"loan_id": ins["loan_id"].values[rid], "ord": start[rid] + offs,
                           "due_date": ins["due_date"].values[rid]})
        oldest = op.groupby(["loan_id", "ord"], as_index=False)["due_date"].min()
        grid = grid.merge(oldest, on=["loan_id", "ord"], how="left")
    else:
        grid["due_date"] = pd.NaT
    grid["observation_date"] = month_end(grid["ord"].values)
    grid["dpd"] = (grid["observation_date"] - grid["due_date"]).dt.days.fillna(0).clip(lower=0).astype(int)
    grid["bucket"] = bucket_of(grid["dpd"].values)
    # write-off
    co_flag = grid["dpd"] > writeoff_dpd
    has_wd = grid["writeoff_date"].notna()
    co_flag = co_flag | (has_wd & (grid["observation_date"] >= grid["writeoff_date"]))
    grid["is_charged_off"] = co_flag.astype(int).groupby(grid["loan_id"]).cummax()
    first_co = grid["is_charged_off"].eq(1) & grid.groupby("loan_id")["is_charged_off"].shift(1, fill_value=0).eq(0)
    # keep written-off balance on the books (recoveries tracked separately)
    co_bal = grid["outstanding_balance"].where(first_co).groupby(grid["loan_id"]).ffill()
    after = grid["is_charged_off"].eq(1) & ~first_co
    grid["recovery_amount"] = np.where(after, grid["paid_principal"] + grid["paid_interest"], 0.0)
    grid.loc[grid["is_charged_off"].eq(1), "outstanding_balance"] = co_bal[grid["is_charged_off"].eq(1)]
    grid.loc[grid["is_charged_off"].eq(1), "bucket"] = 7
    grid["charge_off_amount"] = np.where(first_co, grid["outstanding_balance"], 0.0)
    paid_off = (grid["outstanding_balance"] <= tol) & grid["is_charged_off"].eq(0)
    grid["current_dpd_bucket"] = np.where(paid_off, 99, grid["bucket"])
    for i, c in enumerate(BUCKET_COLS):
        grid[c] = np.where((grid["current_dpd_bucket"] == i), grid["outstanding_balance"], 0.0)
    grid["paid_interest"] = np.where(grid["is_charged_off"].eq(1) & ~first_co, 0.0, grid["paid_interest"]).round(2)
    grid["cumulative_paid_interest"] = grid.groupby("loan_id")["paid_interest"].cumsum().round(2)
    g = grid.groupby("loan_id")
    for c in BUCKET_COLS:
        grid["prior_" + c] = g[c].shift(1)
    grid["prior_dpd_bucket"] = g["current_dpd_bucket"].shift(1)
    return grid

def wo_rows(w, writeoff_dpd):
    """Stand-in installment rows for written-off loans with no repayment rows (only a write-off date, maybe an amount):
    one row for the principal written off, unpaid from writeoff_dpd days before the write-off date, so the loan ages
    into 30+ and 90+ and is written off on its date; one paid row on the day before for the principal that had been repaid.
    Numbered from 900 so that FPD and the installment checks leave them out. No interest is known."""
    if w.empty:
        return pd.DataFrame()
    start = (w["writeoff_date"] - pd.to_timedelta(writeoff_dpd, unit="D")).clip(lower=w["origination_date"] + pd.Timedelta(days=1))
    left = w["writeoff_amount"].where((w["writeoff_amount"] > 0) & (w["writeoff_amount"] <= w["origination_amount"]), w["origination_amount"])
    unpaid = pd.DataFrame({"loan_id": w["loan_id"].values, "installment_number": 901, "due_date": start.values,
                           "due_principal": left.values, "due_interest": 0.0, "payment_date": pd.NaT,
                           "paid_principal": 0.0, "paid_interest": 0.0, "pay_ok": False})
    rp_ = (w["origination_amount"] - left).values
    paid = unpaid[rp_ > 0.01].copy()
    if len(paid):
        d0 = (start - pd.Timedelta(days=1)).values[rp_ > 0.01]
        paid = paid.assign(installment_number=900, due_date=d0, due_principal=rp_[rp_ > 0.01], payment_date=d0,
                           paid_principal=rp_[rp_ > 0.01], pay_ok=True)
    return pd.concat([paid, unpaid], ignore_index=True)

def sched_balance(amount, rate_annual_pct, term_months, k):
    """Scheduled principal left after k monthly installments (equal installments; straight line if no rate)."""
    n = np.maximum(np.nan_to_num(term_months, nan=12.0).round(), 1)
    k = np.clip(k, 0, n)
    r = np.nan_to_num(rate_annual_pct, nan=0.0) / 1200.0
    with np.errstate(divide="ignore", invalid="ignore"):
        annu = np.where(r > 0, amount * ((1 + r) ** n - (1 + r) ** k) / ((1 + r) ** n - 1), amount * (1 - k / n))
    return np.clip(annu, 0, None)

def build_from_snapshots(lo, sn, last_ord, writeoff_dpd, single, tol=0.01):
    """Lenty performance_monthly from loan-level status tables (no installment history).
    sn: loan_id, ord, snapshot_date, bucket (0-7 / 99 / NaN), dpd, wo, bal, int_paid. Returns (grid, stats)."""
    st = {}
    lo = lo[lo["orig_ord"] <= last_ord].copy()
    months = sorted(int(m) for m in sn["ord"].dropna().unique() if m <= last_ord)
    if not months:
        months = [last_ord]
    first_m = months[0]
    st["months"] = months
    st["gaps"] = [m for m in range(first_m, months[-1] + 1) if m not in months]
    sn = sn.sort_values("snapshot_date").drop_duplicates(["loan_id", "ord"], keep="last")
    sn = sn.merge(lo[["loan_id", "orig_ord"]], on="loan_id", how="inner")
    st["before_orig"] = int((sn["ord"] < sn["orig_ord"]).sum())
    sn = sn[sn["ord"] >= sn["orig_ord"]]
    seen = set(sn["loan_id"])
    # loan x snapshot-month grid
    rows = []
    for m in months:
        ids = lo.loc[lo["orig_ord"] <= m, "loan_id"].values
        rows.append(pd.DataFrame({"loan_id": ids, "ord": m}))
    grid = pd.concat(rows, ignore_index=True)
    grid = grid.merge(lo[["loan_id", "origination_date", "origination_amount", "interest_rate", "loan_term", "orig_ord"]],
                      on="loan_id", how="left")
    grid = grid.merge(sn[["loan_id", "ord", "snapshot_date", "bucket", "dpd", "wo", "bal", "int_paid"]], on=["loan_id", "ord"], how="left")
    grid["present"] = grid["snapshot_date"].notna()
    grid = grid.sort_values(["loan_id", "ord"]).reset_index(drop=True)
    g = grid.groupby("loan_id")
    pres = grid["present"].astype(int)
    grid["seen_before"] = (pres.groupby(grid["loan_id"]).cummax().shift(1, fill_value=0).astype(bool)
                           & grid["loan_id"].eq(grid["loan_id"].shift(1)))
    rev = pres[::-1].groupby(grid["loan_id"][::-1]).cummax()[::-1]
    grid["seen_later"] = (rev.shift(-1, fill_value=0).astype(bool) & grid["loan_id"].eq(grid["loan_id"].shift(-1)))
    # the state when last seen, carried forward
    grid["last_bucket"] = grid["bucket"].where(grid["present"]).groupby(grid["loan_id"]).ffill()
    grid["last_bal"] = grid["bal"].where(grid["present"]).groupby(grid["loan_id"]).ffill()
    absent = ~grid["present"]
    dropped = absent & grid["seen_before"] & ~grid["seen_later"]
    never = absent & ~grid["loan_id"].isin(seen)
    old_never = never & (grid["orig_ord"] < first_m) & (not single)
    gap_before_first = absent & ~never & ~dropped
    # closed after last seen: written off if 90+ days late when last seen, otherwise paid off
    closed_wo = dropped & (grid["last_bucket"].fillna(0) >= 4) & (grid["last_bucket"] != 99)
    closed_po = (dropped & ~closed_wo) | (never & ~old_never)
    lastseen = grid[dropped].groupby("loan_id")["last_bucket"].first()
    st["dropped"] = int(lastseen.size)
    st["dropped_wo"] = int(((lastseen >= 4) & (lastseen != 99)).sum())
    st["never"] = int(grid.loc[never & ~old_never, "loan_id"].nunique())
    st["old_never"] = int(grid.loc[old_never, "loan_id"].nunique())
    st["started_late"] = int(lo.loc[lo["orig_ord"] < first_m, "loan_id"].isin(seen).sum()) if not single else 0
    st["middle_gaps"] = int((gap_before_first & grid["seen_before"]).sum())
    keep = grid["present"] | closed_po | closed_wo
    grid = grid[keep & ~gap_before_first].copy()
    grid.loc[closed_po[grid.index], "bucket"] = 99
    grid.loc[closed_wo[grid.index], "bucket"] = 7
    grid.loc[closed_wo[grid.index], "wo"] = True
    grid.loc[closed_wo[grid.index], "bal"] = grid.loc[closed_wo[grid.index], "last_bal"]
    grid["months_on_book"] = (grid["ord"] - grid["orig_ord"]).astype(int)
    grid["observation_date"] = pd.to_datetime(grid["snapshot_date"]).fillna(
        pd.Series(month_end(grid["ord"].values.astype("int64")), index=grid.index))
    grid["dpd"] = grid["dpd"].fillna(0)
    grid["bucket"] = grid["bucket"].fillna(0)
    st["bucket_unknown"] = 0
    # balance: given, else estimated from the schedule rolled back by the months owed
    st["bal_estimated"] = bool(grid.loc[grid["bucket"] != 99, "bal"].isna().mean() > 0.5)
    owed = np.where(grid["bucket"].between(1, 7), np.ceil(np.maximum(grid["dpd"], 30 * (grid["bucket"] - 0.5).clip(lower=0)) / 30), 0)
    est = sched_balance(grid["origination_amount"].values, grid["interest_rate"].values, grid["loan_term"].values,
                        grid["months_on_book"].values - owed)
    grid["outstanding_balance"] = np.where(grid["bal"].notna(), grid["bal"], est)
    grid.loc[grid["bucket"] == 99, "outstanding_balance"] = 0.0
    grid["outstanding_balance"] = grid["outstanding_balance"].clip(lower=0).round(2)
    # write-off: flagged, or DPD over the rule
    co = grid["wo"].fillna(False).astype(bool) | (grid["dpd"] > writeoff_dpd)
    grid["is_charged_off"] = co.astype(int).groupby(grid["loan_id"]).cummax()
    first_co = grid["is_charged_off"].eq(1) & grid.groupby("loan_id")["is_charged_off"].shift(1, fill_value=0).eq(0)
    co_bal = grid["outstanding_balance"].where(first_co).groupby(grid["loan_id"]).ffill()
    grid.loc[grid["is_charged_off"].eq(1), "outstanding_balance"] = co_bal[grid["is_charged_off"].eq(1)]
    grid.loc[grid["is_charged_off"].eq(1), "bucket"] = 7
    grid["charge_off_amount"] = np.where(first_co, grid["outstanding_balance"], 0.0)
    grid["recovery_amount"] = 0.0
    paid_off = grid["bucket"].eq(99) | ((grid["outstanding_balance"] <= tol) & grid["is_charged_off"].eq(0))
    grid["current_dpd_bucket"] = np.where(paid_off, 99, grid["bucket"]).astype(int)
    for i, c in enumerate(BUCKET_COLS):
        grid[c] = np.where(grid["current_dpd_bucket"] == i, grid["outstanding_balance"], 0.0)
    grid["paid_interest"] = grid["int_paid"].fillna(0.0).round(2)
    grid["cumulative_paid_interest"] = grid.groupby("loan_id")["paid_interest"].cumsum().round(2)
    g = grid.groupby("loan_id")
    consec = g["ord"].shift(1).eq(grid["ord"] - 1)
    for c in BUCKET_COLS:
        grid["prior_" + c] = g[c].shift(1).where(consec)
    grid["prior_dpd_bucket"] = g["current_dpd_bucket"].shift(1).where(consec)
    return grid.reset_index(drop=True), st


def ll_anchor_of(header):
    """'first' / 'last' / None from a due-date header in a loan list."""
    toks = set(norm(header or "").split("_"))
    if toks & {"first", "pertama", "awal", "unang", "1st", "start", "mula", "pertama"}:
        return "first"
    if toks & {"last", "akhir", "terakhir", "huling", "end", "tamat", "expiry", "final", "berakhir", "matang"} or \
            any(t.startswith("matur") for t in toks):
        return "last"
    return None

def term_from_maturity(orig, due, header):
    """Each loan's term from its maturity date: (DataFrame[term, unit], None) or (None, reason). Whole months, or days for
    short loans (median under 60 days). A header that names the first installment, or dates that sit about a month after
    disbursement for most loans with no header saying maturity (a first due date as easily as a one-month bullet), give
    no term."""
    anchor = ll_anchor_of(header)
    if anchor == "first":
        return None, "first"
    d = (due - orig).dt.days
    ok = d.notna() & (d > 0) & (d <= 365 * 40)
    if ok.mean() < 0.5:
        return None, "bad"
    if anchor is None and (d[ok] <= 45).mean() > 0.8:
        return None, "short"
    mon = ((due.dt.year - orig.dt.year) * 12 + (due.dt.month - orig.dt.month) + (due.dt.day - orig.dt.day) / 30.4375)
    if d[ok].median() < 60:
        term, unit = d.where(ok).astype(float), "days"
    else:
        term, unit = mon.round(0).clip(lower=1).where(ok), "months"
    return pd.DataFrame({"term": term.values, "unit": unit}), None

def term_maturity_check(orig, due, term_m, header):
    """Loan list with both a term and a maturity date: which loans disagree. Returns None (nothing to check: the header names
    the first installment, the dates look like first due dates, or too few loans have both), or dict(m=loans checked,
    off=bool Series, gap=months maturity minus term, notmat=True when most loans disagree, so the column is probably not the
    maturity). A loan disagrees when the months from disbursement to maturity differ from its term by more than 1.5 months
    (a last installment a few days or one month after the term's end is normal: month ends, grace month)."""
    anchor = ll_anchor_of(header)
    if anchor == "first":
        return None
    d = (due - orig).dt.days
    ok = d.notna() & (d > 0) & (d <= 365 * 40) & term_m.notna() & (term_m > 0)
    if ok.sum() < 10 or ok.mean() < 0.5:
        return None
    if anchor is None and (d[ok] <= 45).mean() > 0.8 and term_m[ok].median() > 1.5:
        return None       # about a month after disbursement on multi-month loans: a first due date
    mon = ((due.dt.year - orig.dt.year) * 12 + (due.dt.month - orig.dt.month) + (due.dt.day - orig.dt.day) / 30.4375)
    gap = (mon - term_m).where(ok)
    off = ok & (gap.abs() > 1.5)
    # most loans off, or the off ones' dates bunched in one or two calendar months (a next due date or a status date,
    # which equals the maturity only on closed loans): the column is probably not the maturity
    pm = due[off].dt.to_period("M").value_counts()
    two = max((pm.get(p_, 0) + pm.get(p_ + 1, 0) for p_ in pm.index), default=0)
    most = bool(off.sum() > 0.5 * ok.sum())
    p0 = max(pm.index, key=lambda p_: (pm.get(p_, 0) + pm.get(p_ + 1, 0), -p_.ordinal)) if len(pm) else None
    bunch = bool(off.sum() >= 20 and two >= 0.8 * off.sum())
    mons = None if not bunch else [p0] + ([p0 + 1] if pm.get(p0 + 1, 0) else [])
    return dict(m=int(ok.sum()), off=off, gap=gap, notmat=most or bunch, why="most" if most else "month" if bunch else None, mons=mons)

def default_dues(r):
    """The usual implied schedule for one loan: (n, dues, step) with step = ('months', 1) or ('days', d)."""
    orig = r.origination_date
    unit, t_orig, term = r.loan_term_unit, r.loan_term_original, r.loan_term
    fq = getattr(r, "freq", None)
    fdays = next((d for _, lab, d in FREQ_WORDS if lab == fq), None) if isinstance(fq, str) else None
    if fq == "bullet":
        days = int(round(term * TERM_DAYS["months"]))
        return 1, [orig + pd.Timedelta(days=days)], ("days", days)
    if fdays and fq != "weekly" or (fq == "weekly" and unit != "weeks"):
        # payment frequency column: semi-monthly salary loans, bi-weekly, daily collection, weekly on a term in months
        n = max(int(round(term * TERM_DAYS["months"] / fdays)), 1)
        return n, [(orig + pd.Timedelta(days=fdays * k)).normalize() for k in range(1, n + 1)], ("days", fdays)
    if unit == "weeks":
        n = max(int(round(t_orig)), 1)
        return n, [orig + pd.Timedelta(days=7 * k) for k in range(1, n + 1)], ("days", 7)
    if unit == "days" and t_orig <= 45:
        return 1, [orig + pd.Timedelta(days=int(round(t_orig)))], ("days", int(round(t_orig)))
    n = max(int(round(term)), 1)
    return n, [orig + pd.DateOffset(months=k) for k in range(1, n + 1)], ("months", 1)

def anchored_dues(n, dues, step, d, anchor):
    """Shift an implied schedule so that its first (or last) installment falls on the loan list's date d."""
    kind, k_ = step
    if anchor == "first":
        idx = range(n)
    else:
        idx = range(-(n - 1), 1)
    if kind == "months":
        return [(d + pd.DateOffset(months=k)).normalize() for k in idx]
    return [(d + pd.Timedelta(days=k_ * k)).normalize() for k in idx]

def reconstruct_schedule(lo, led, mode="auto", tol=0.01, rtol=0.01, ll_head=None):
    """Payment-ledger data (loan list + collections, no schedule): rebuild an implied schedule and allocate the
    collections to it. Schedule = flat installments: principal = amount / n, interest = amount x annual rate x term / 12 / n
    (or the upfront fee spread over n if there is no rate), due on the disbursement day of each following month (weekly /
    daily terms: every 7 days / one bullet). mode 'payments' (or 'auto' without a rate) sizes each loan's installment
    from its typical collection instead. Collections are applied oldest installment first, interest before principal; a
    collection that covers all principal still owed (plus interest already due) closes the loan as an early payoff.
    Where the loan list gives the installment amount (lo.ll_inst: "Ansuran Bulanan", "Amortization") it sets each
    installment's total (principal = amount / n, the rest interest), or failing that the total to repay (lo.ll_total:
    "Jumlah Perlu Dibayar", "Total Payable") divided by n; where it gives a first or last due date (lo.ll_due:
    "Tarikh Ansuran Pertama", "Maturity") the schedule is anchored on it, keeping the usual spacing. Whether that date
    is the first or the last installment is read from its header, else from which it is nearer to across the book.
    `ll_head` = {"ll_inst": header, "ll_due": header}."""
    noamt_ = led["_noamt"].astype(bool) if "_noamt" in led else pd.Series(False, index=led.index)
    st = dict(payoff=0, neg=int(((led["amount"] <= 0) & ~noamt_).sum()), no_pay=0, excess_loans=0, no_term=0, checked=0, match=0.0,
              ll_inst=0, ll_inst_bad=0, ll_due=0, ll_due_bad=0, ll_anchor=None, ll_total=0, ll_total_bad=0)
    split = "pp_" in led.columns and "pi_" in led.columns
    sums = ["amount", "pp_", "pi_"] if split else ["amount"]
    # the ledger names the installment each collection is for ("Angs. Ke", "Hulog #"): pay that one first
    by_inst = "inst_" in led.columns and led["inst_"].notna().mean() >= 0.8
    led = led.assign(inst_=led["inst_"].fillna(-1) if by_inst else -1)
    daily = led.groupby(["loan_id", "payment_date", "inst_"], as_index=False)[sums].sum()   # reversals net out on the day
    daily = daily[daily["amount"] > 0]
    st["split"], st["by_inst"] = split, by_inst
    pays = {k: g.sort_values("payment_date") for k, g in daily.groupby("loan_id")}
    has_rate = lo["interest_rate"].notna().mean() > 0.5
    use_pay = mode == "payments" or (mode == "auto" and not has_rate)
    st["how"] = "payments" if use_pay else ("rate" if has_rate else "norate")
    rows, n_match, n_check = [], 0, 0
    ll_head = ll_head or {}
    plan = []
    for r in lo.itertuples(index=False):
        if not (np.isfinite(r.loan_term) and r.loan_term > 0):
            st["no_term"] += 1
            r = r._replace(loan_term=1.0, loan_term_original=1.0, loan_term_unit="months")
        plan.append((r,) + default_dues(r))
    # the loan list's due date: first or last installment? header first, else whichever it sits nearer to
    anchor = None
    if "ll_due" in lo.columns and lo["ll_due"].notna().any():
        anchor = ll_anchor_of(ll_head.get("ll_due"))
        if anchor is None:
            near_first = sum(abs((r.ll_due - dues[0]).days) <= abs((r.ll_due - dues[-1]).days)
                             for r, n, dues, _ in plan if n > 1 and pd.notna(r.ll_due))
            n_multi = sum(1 for r, n, _, _ in plan if n > 1 and pd.notna(r.ll_due))
            anchor = "first" if n_multi == 0 or near_first >= n_multi / 2 else "last"
        st["ll_anchor"] = anchor
    for r, n, dues, step in plan:
        amt, orig, term = float(r.origination_amount), r.origination_date, r.loan_term
        ld = getattr(r, "ll_due", pd.NaT)
        if anchor == "last" and getattr(r, "ll_due_off", False):
            pass      # maturity disagrees with the term (section 2 lists these): keep the term's schedule as it is
        elif anchor and pd.notna(ld):
            span = max((dues[-1] - orig).days, 1)
            first_gap = max((dues[0] - orig).days, 1)
            ok_ = (0 < (ld - orig).days <= max(2 * first_gap, first_gap + 31)) if anchor == "first" else \
                  (ld > orig and abs((ld - dues[-1]).days) <= max(0.25 * span, 31))
            if ok_:
                dues = anchored_dues(n, dues, step, ld, anchor)
                st["ll_due"] += 1
            else:
                st["ll_due_bad"] += 1
        elif anchor:
            st["ll_due_bad"] += 1
        P = pays.get(r.loan_id)
        amounts = P["amount"].values if P is not None else np.array([])
        rate = r.interest_rate if r.interest_rate == r.interest_rate else np.nan
        tot_int = amt * rate / 100 * term / 12 if np.isfinite(rate) else (r.fee_amount if r.fee_amount == r.fee_amount else 0.0)
        li = getattr(r, "ll_inst", np.nan)
        from_list = False
        if np.isfinite(li) and li > 0 and amt > 0:
            if amt * 0.98 <= li * n <= amt * 4:          # the installment the loan list states: principal + interest
                tot_int, from_list = max(li * n - amt, 0.0), True
                st["ll_inst"] += 1
            elif n > 1 and amt * 0.999 <= li <= amt * 4:  # "Due" in some systems (Loandisk) is the total to repay
                tot_int, from_list = li - amt, True
                st["ll_total"] += 1
            else:
                st["ll_inst_bad"] += 1
        elif "ll_inst" in lo.columns and lo["ll_inst"].notna().any():
            st["ll_inst_bad"] += 1
        tp = getattr(r, "ll_total", np.nan)
        if not from_list and np.isfinite(tp) and tp > 0 and amt > 0:
            # no installment amount, only the total to repay ("Jumlah Perlu Dibayar", "Total Payable"): total / n each
            if amt * 0.999 <= tp <= amt * 4:
                tot_int, from_list = tp - amt, True
                st["ll_total"] += 1
            else:
                st["ll_total_bad"] += 1
        elif not from_list and "ll_total" in lo.columns and lo["ll_total"].notna().any():
            st["ll_total_bad"] += 1
        if use_pay and len(amounts) >= 2 and not from_list:
            inst = float(np.median(amounts[:-1])) if len(amounts) > 2 else float(np.min(amounts))
            tot_int = max(inst * n - amt, 0.0)
        dp = np.full(n, amt / n); di = np.full(n, tot_int / n)
        if getattr(r, "int_method", "flat") == "declining" and tot_int > 0 and not use_pay and not from_list:
            # interest on the declining balance: the period rate on what is still owed before each installment
            per = tot_int / (amt * n)                       # flat total / n = amount x period rate
            di = per * (amt - np.arange(n) * amt / n)
            st["declining"] = st.get("declining", 0) + 1
        if len(amounts) >= 3:        # check: does the implied installment look like what the borrower pays?
            n_check += 1
            n_match += abs(np.median(amounts[:-1]) / (dp[0] + di[0]) - 1) <= 0.1
        pp, pi = np.zeros(n), np.zeros(n)
        settle, touch = [pd.NaT] * n, [pd.NaT] * n
        excess = 0.0
        if P is None:
            st["no_pay"] += 1
        elif split:
            # the ledger says how much of each collection was principal: apply principal and interest separately
            for d, xp, xi, k in zip(P["payment_date"], P["pp_"].values, P["pi_"].values, P["inst_"].values):
                d = max(d, orig)
                unpaid_p = (dp - pp).clip(min=0)
                if unpaid_p.sum() > tol and xp >= unpaid_p.sum() * (1 - rtol) - tol and (unpaid_p > tol).sum() >= 2 \
                        and any(du > d for du, u in zip(dues, unpaid_p) if u > tol):
                    st["payoff"] += 1
                order = ([int(k) - 1] if 1 <= k <= n else []) + list(range(n))
                for j in order:
                    if xp <= tol:
                        break
                    take = min(max(dp[j] - pp[j], 0), xp)
                    if take > 0:
                        pp[j] += take; xp -= take; touch[j] = d
                    if settle[j] is pd.NaT and dp[j] - pp[j] <= max(tol, rtol * dp[j]) and touch[j] == d:
                        pp[j] = dp[j]; settle[j] = d
                for j in order:
                    if xi <= tol:
                        break
                    take = min(max(di[j] - pi[j], 0), xi)
                    if take > 0:
                        pi[j] += take; xi -= take
                excess += max(xp, 0) + max(xi, 0)
        else:
            for d, x, k in zip(P["payment_date"], amounts, P["inst_"].values):
                d = max(d, orig)
                unpaid_p = (dp - pp).clip(min=0)
                due_now = np.array([du <= d for du in dues])
                owed_i = ((di - pi).clip(min=0) * due_now).sum()
                if unpaid_p.sum() > tol and x >= (unpaid_p.sum() + owed_i) * (1 - rtol) - tol and (~due_now & (unpaid_p > tol)).any() \
                        and (unpaid_p > tol).sum() >= 2:      # paying the last installment a few days early is not an early payoff
                    st["payoff"] += 1
                    for j in range(n):
                        add_i = (di[j] - pi[j]) if due_now[j] else 0.0
                        pi[j] += max(add_i, 0); pp[j] = dp[j]
                        if settle[j] is pd.NaT:
                            settle[j] = d
                        touch[j] = d
                    excess += max(x - unpaid_p.sum() - owed_i, 0)
                    continue
                for j in ([int(k) - 1] if 1 <= k <= n else []) + list(range(n)):
                    if x <= tol:
                        break
                    for arr, due in ((pi, di), (pp, dp)):
                        take = min(max(due[j] - arr[j], 0), x)
                        if take > 0:
                            arr[j] += take; x -= take; touch[j] = d
                    short = (dp[j] - pp[j]) + (di[j] - pi[j])
                    if settle[j] is pd.NaT and short <= max(tol, rtol * (dp[j] + di[j])) and touch[j] == d:
                        pp[j], pi[j] = dp[j], di[j]          # rounding in the borrower's installment: counts as paid
                        settle[j] = d
                excess += max(x, 0)
        if excess > 1:
            st["excess_loans"] += 1
        for j in range(n):
            rows.append((r.loan_id, j + 1, dues[j], dp[j], di[j], settle[j] if settle[j] is not pd.NaT else touch[j], pp[j], pi[j]))
    rp = pd.DataFrame(rows, columns=["loan_id", "installment_number", "due_date", "due_principal", "due_interest",
                                     "payment_date", "paid_principal", "paid_interest"])
    rp["due_date"] = pd.to_datetime(rp["due_date"]).dt.normalize()
    rp["payment_date"] = pd.to_datetime(rp["payment_date"]).dt.normalize()
    for c in ("due_principal", "due_interest", "paid_principal", "paid_interest"):
        rp[c] = rp[c].round(2)
    st["checked"], st["match"] = n_check, (n_match / n_check if n_check else 0.0)
    if st["ll_inst"] and st["ll_inst"] >= 0.5 * len(lo):
        st["how"] = "list"
    elif st["ll_total"] and st["ll_inst"] + st["ll_total"] >= 0.5 * len(lo):
        st["how"] = "total"
    return rp, st

def estimate_dpd_from_paid(sn, lo, as_of, mode, origcol, L, add):
    """A loan list with no repayment detail, where the status gives no days late ("Open"): rebuild each loan's implied
    schedule (as reconstruct_schedule does for a collections ledger: installment amount or total to repay from the loan
    list, maturity / first due date, payment frequency) and apply the total paid so far ("Paid") to it as one payment,
    oldest installment first. The first installment due by the data date and not covered gives the days late. The latest
    payment date ("Last Repayment") is only a cross-check."""
    m_ = sn["_est"].values
    le = lo[lo["loan_id"].isin(set(sn.loc[m_, "loan_id"]))].copy()
    paid = le["ll_paid"].fillna(0.0)
    when = le["ll_lastpay"].where(le["ll_lastpay"].notna() & (le["ll_lastpay"] <= as_of), as_of)
    when = pd.concat([when, le["origination_date"]], axis=1).max(axis=1)
    pay = pd.DataFrame({"loan_id": le["loan_id"].values, "payment_date": when.values, "amount": paid.values})
    pay = pay[pay["amount"] > 0]
    if pay.empty:
        pay = pd.DataFrame({"loan_id": le["loan_id"].values[:1], "payment_date": [le["origination_date"].iloc[0]], "amount": [0.0]})
    rp_e, st_e = reconstruct_schedule(le, pay, mode, ll_head={"ll_inst": origcol.get("ll_due_amount"), "ll_due": origcol.get("ll_due_date")})
    owed = rp_e["due_principal"] + rp_e["due_interest"]
    got = rp_e["paid_principal"] + rp_e["paid_interest"]
    short = (rp_e["due_date"] <= as_of) & (got < owed * 0.99 - 1)
    first_short = rp_e[short].groupby("loan_id")["due_date"].min()
    dpd_e = (as_of - first_short).dt.days
    est = sn.loc[m_, "loan_id"].map(dpd_e).fillna(0).astype(float).values
    sn = sn.copy()
    sn.loc[m_, "dpd"] = est
    sn.loc[m_, "bucket"] = bucket_of(est)
    # the balance on such lists is often what is left of the total to repay (principal + interest): if it fits that better
    # than the principal left on the rebuilt schedule, use the schedule's principal (balances weigh the delinquency ratios)
    g = rp_e.assign(pl=(rp_e["due_principal"] - rp_e["paid_principal"]).clip(lower=0), tl=(owed - got).clip(lower=0)).groupby("loan_id")[["pl", "tl"]].sum()
    b_ = sn.loc[m_, "bal"].values
    pl, tl = sn.loc[m_, "loan_id"].map(g["pl"]).values, sn.loc[m_, "loan_id"].map(g["tl"]).values
    ok_ = pd.notna(b_) & (pl > 1) & (tl > pl * 1.02)
    if ok_.sum() >= 30:
        e_p = np.nanmedian(np.abs(b_[ok_] / pl[ok_] - 1)); e_t = np.nanmedian(np.abs(b_[ok_] / tl[ok_] - 1))
        if e_t < 0.05 and e_t < e_p:
            nb = sn["bal"].to_numpy(dtype=float, copy=True)
            nb[np.where(m_)[0]] = np.where(pd.notna(pl), pl, b_).astype(float)
            sn["bal"] = nb
            add("confirm", "est_bal_total", col=origcol.get("outstanding_principal", "outstanding_principal"), n=f"{int(ok_.sum()):,}")
    if sn.loc[m_, "bal"].isna().all():
        nb = sn["bal"].to_numpy(dtype=float, copy=True); nb[np.where(m_)[0]] = pl; sn["bal"] = nb
    # cross-check with the latest payment: no payment for 60+ days but the estimate says under 30 days late, or the other way
    lp = sn.loc[m_, "loan_id"].map(le.set_index("loan_id")["ll_lastpay"])
    left_ = sn.loc[m_, "loan_id"].map((owed - got).clip(lower=0).groupby(rp_e["loan_id"]).sum()).fillna(0).values > 1
    gap = (as_of - pd.to_datetime(lp)).dt.days
    off = int((left_ & (((gap > 60) & (est < 30)) | ((gap < 30) & (est >= 90)))).sum()) if lp.notna().any() else 0
    tcol = origcol.get("ll_total_payable") or origcol.get("ll_due_amount")
    how = T("ledger_how_total", L, col=tcol) if st_e.get("how") == "total" and tcol else \
        T("ledger_how_list", L, col=origcol.get("ll_due_amount")) if st_e.get("how") == "list" and origcol.get("ll_due_amount") else \
        T("est_how_rate", L)
    add("confirm", "est_dpd", n=f"{int(m_.sum()):,}", d=as_of.strftime("%Y-%m-%d"), paid=origcol.get("ll_paid_to_date", "paid_to_date"), how=how,
        late=f"{int((est >= 30).sum()):,}")
    if off:
        add("fyi", "est_dpd_last", n=f"{off:,}", col=origcol.get("ll_last_payment_date", "last_payment_date"))
    return sn


# ---------------------------------------------------------------- metrics + charts
def first_look(perf, rp, lo, as_of, min_n=30):
    # no copy of the monthly table (a big book has millions of rows): the vintage is a grouping key only
    p = perf
    vkey = perf["origination_date"].dt.to_period("M").astype(str).rename("vintage")
    d30 = BUCKET_COLS[2:]; d90 = BUCKET_COLS[4:]
    gb = p.groupby([vkey, p["months_on_book"]])
    vin = gb.agg(loans=("loan_id", "size"), orig=("origination_amount", "sum"), d30=(d30[0], "size")).reset_index()
    sums = gb[d30].sum().sum(axis=1).values
    sums90 = gb[d90].sum().sum(axis=1).values
    vin["dpd30p"] = 100 * sums / vin["orig"]
    vin["dpd90p"] = 100 * sums90 / vin["orig"]
    vin = vin.drop(columns="d30")
    vin = vin[vin["loans"] >= min_n]
    # FPD3+ (Lenty: short-paid principal is unpaid; only due months fully past due+3)
    if not len(rp):
        fpd = pd.DataFrame(columns=["due_month", "loans_due", "fpd3"])
        c = p.loc[p["prior_dpd_bucket"] == 0, ["loan_id", "observation_date", "balance_dpd_1_30", "prior_balance_current"]]
        c = c.assign(cal_month=c["observation_date"].dt.to_period("M").astype(str))
        cm = c.groupby("cal_month").agg(n=("loan_id", "size"), m1=("balance_dpd_1_30", "sum"), base=("prior_balance_current", "sum")).reset_index()
        cm["c_m1"] = 100 * cm["m1"] / cm["base"].replace(0, np.nan)
        return vin, fpd, cm[cm["n"] >= min_n]
    f = rp[rp["installment_number"] == 1].merge(lo[["loan_id"]], on="loan_id")
    f = f[f["due_date"].notna()].copy()
    late_paid = f["pay_ok"] & (f["paid_principal"] >= f["due_principal"] - 0.01) & ((f["payment_date"] - f["due_date"]).dt.days > 3)
    unpaid = ~(f["pay_ok"] & (f["paid_principal"] >= f["due_principal"] - 0.01)) & ((as_of - f["due_date"]).dt.days > 3)
    f["fpd3"] = (late_paid | unpaid).astype(int)
    f["due_month"] = f["due_date"].dt.to_period("M")
    f = f[(f["due_month"].dt.to_timestamp(how="end").dt.normalize() + pd.Timedelta(days=3)) <= as_of]
    fpd = f.groupby(f["due_month"].astype(str)).agg(loans_due=("fpd3", "size"), fpd3=("fpd3", "mean")).reset_index()
    fpd["fpd3"] *= 100
    fpd = fpd[fpd["loans_due"] >= min_n]
    # C-M1 by calendar month: loans current last month -> 1-30 this month
    c = p.loc[p["prior_dpd_bucket"] == 0, ["loan_id", "observation_date", "balance_dpd_1_30", "prior_balance_current"]]
    c = c.assign(cal_month=c["observation_date"].dt.to_period("M").astype(str))
    cm = c.groupby("cal_month").agg(n=("loan_id", "size"), m1=("balance_dpd_1_30", "sum"), base=("prior_balance_current", "sum")).reset_index()
    cm["c_m1"] = 100 * cm["m1"] / cm["base"].replace(0, np.nan)
    cm = cm[cm["n"] >= min_n]
    return vin, fpd, cm

def markup_check(perf, lo):
    """12 x Markup / Duration vs amount-weighted contract rate, at the most mature MOB with enough loans.
    Skipped for books of mostly short loans (under 2 months): month-end balances miss most of their life."""
    if lo["loan_term"].median() < 2:
        return None
    maxmob = perf.groupby("loan_id")["months_on_book"].max()
    for mob in (9, 6, 3):
        ids = maxmob[maxmob >= mob].index
        if len(ids) >= 300:
            q = perf[perf["loan_id"].isin(ids) & (perf["months_on_book"] <= mob)]
            amt = lo.set_index("loan_id").loc[ids, "origination_amount"].sum()
            markup = q["paid_interest"].sum() / amt
            dur = q["outstanding_balance"].sum() / amt
            rate = (lo.set_index("loan_id").loc[ids].eval("origination_amount*interest_rate").sum() / amt)
            return mob, 1200 * markup / dur if dur else float("nan"), rate
    return None

def draw_charts(vin, fpd, cm, outdir, level="full"):
    import matplotlib
    matplotlib.use("Agg")
    import logging
    logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)   # "findfont: ..." lines mean nothing to a user
    import matplotlib.pyplot as plt
    outdir.mkdir(parents=True, exist_ok=True)
    files = []
    if level == "status_only":
        fig, ax = plt.subplots(figsize=(9, 4.5))
        v = vin.sort_values("vintage")
        x = np.arange(len(v))
        ax.bar(x - 0.2, v["dpd30p"], 0.4, label="DPD30+", color="#4C72B0")
        ax.bar(x + 0.2, v["dpd90p"], 0.4, label="DPD90+", color="#C44E52")
        ax.set_xticks(x); ax.set_xticklabels(v["vintage"], rotation=60, fontsize=7)
        ax.set_ylabel("% of origination amount"); ax.grid(axis="y", alpha=.3); ax.legend(frameon=False)
        ax.set_title("Current delinquency by vintage (one status date; older vintages have had longer to go bad)")
        fig.tight_layout(); fig.savefig(outdir / "vintage_current.png", dpi=130); plt.close(fig)
        return ["vintage_current.png"]
    for col, name, ttl in (("dpd30p", "vintage_dpd30.png", "Vintage DPD30+ (balance / origination, point-in-time)"),
                           ("dpd90p", "vintage_dpd90.png", "Vintage DPD90+ (balance / origination, point-in-time)")):
        fig, ax = plt.subplots(figsize=(9, 5))
        vs = sorted(vin["vintage"].unique())
        cmap = plt.get_cmap("viridis", max(len(vs), 2))
        for i, v in enumerate(vs):
            d = vin[vin["vintage"] == v]
            ax.plot(d["months_on_book"], d[col], color=cmap(i), lw=1.4, label=v)
        ax.set_xlabel("Months on book (MOB)"); ax.set_ylabel("% of origination amount"); ax.set_title(ttl)
        ax.grid(alpha=.3); ax.legend(ncol=2, fontsize=7, title="Vintage", frameon=False, bbox_to_anchor=(1.01, 1), loc="upper left")
        fig.tight_layout(); fig.savefig(outdir / name, dpi=130); plt.close(fig); files.append(name)
    if len(fpd):
        fig, ax = plt.subplots(figsize=(9, 4))
        ax.bar(fpd["due_month"], fpd["fpd3"], color="#4C72B0")
        ax.set_title("FPD3+ by first due month (complete months only)"); ax.set_ylabel("% of loans due")
        ax.tick_params(axis="x", rotation=60, labelsize=8); ax.grid(axis="y", alpha=.3)
        fig.tight_layout(); fig.savefig(outdir / "fpd3.png", dpi=130); plt.close(fig); files.append("fpd3.png")
    if len(cm):
        fig, ax = plt.subplots(figsize=(9, 4))
        ax.plot(cm["cal_month"], cm["c_m1"], marker="o", color="#DD8452")
        ax.set_title("C-M1 flow rate by calendar month (current last month -> DPD1-30)"); ax.set_ylabel("% of prior current balance")
        ax.tick_params(axis="x", rotation=60, labelsize=8); ax.grid(alpha=.3)
        fig.tight_layout(); fig.savefig(outdir / "c_m1.png", dpi=130); plt.close(fig); files.append("c_m1.png")
    return files

# ---------------------------------------------------------------- outputs
DDL = """-- Lenty canonical tables (text dates, as the diagnostic query pack expects)
create table if not exists loan_origination (loan_id text primary key, origination_amount numeric, loan_term numeric,
  interest_rate numeric, origination_date text, loan_term_original numeric, loan_term_unit text, fee_amount numeric,
  product text, channel text, risk_grade text, customer_tenure text);
create table if not exists loan_application (loan_id text primary key, application_date text, application_decision text,
  risk_grade text, customer_id text);
create table if not exists installment_repayment (loan_id text, installment_number numeric, due_date text,
  due_principal numeric, due_interest numeric, payment_date text, paid_principal numeric, paid_interest numeric,
  as_of_date text, primary key (loan_id, installment_number));
create table if not exists performance_monthly (loan_id text, months_on_book text, origination_date text,
  observation_date text, origination_amount numeric, interest_rate numeric, loan_term numeric, outstanding_balance numeric,
  balance_current numeric, balance_dpd_1_30 numeric, balance_dpd_31_60 numeric, balance_dpd_61_90 numeric,
  balance_dpd_91_120 numeric, balance_dpd_121_150 numeric, balance_dpd_151_180 numeric, balance_dpd_180_plus numeric,
  prior_balance_current numeric, prior_balance_dpd_1_30 numeric, prior_balance_dpd_31_60 numeric,
  prior_balance_dpd_61_90 numeric, prior_balance_dpd_91_120 numeric, prior_balance_dpd_121_150 numeric,
  prior_balance_dpd_151_180 numeric, prior_balance_dpd_180_plus numeric, is_charged_off numeric,
  charge_off_amount numeric, recovery_amount numeric, paid_interest numeric, cumulative_paid_interest numeric,
  current_dpd_bucket numeric, prior_dpd_bucket numeric, primary key (loan_id, months_on_book));
\\copy loan_origination from 'loan_origination.csv' csv header
\\copy loan_application from 'loan_application.csv' csv header
\\copy installment_repayment from 'installment_repayment.csv' csv header
\\copy performance_monthly from 'performance_monthly.csv' csv header
"""
PERF_COLS = ["loan_id", "months_on_book", "origination_date", "observation_date", "origination_amount", "interest_rate",
             "loan_term", "outstanding_balance"] + BUCKET_COLS + ["prior_" + c for c in BUCKET_COLS] + \
            ["is_charged_off", "charge_off_amount", "recovery_amount", "paid_interest", "cumulative_paid_interest",
             "current_dpd_bucket", "prior_dpd_bucket"]

def dstr(s):
    return s.dt.strftime("%Y-%m-%d").fillna("")

# ---------------------------------------------------------------- summary tables (no loan-level rows)
# Many small lenders keep only Excel summaries: balances by disbursement month x months on book, a vintage triangle of
# rates, or month-end balances by days-late band. The kit reads them and makes a shorter report (no first-payment
# default, no loan-level roll rates, no customer groups); see AGG_* strings.
MON_NAMES = {"jan": 1, "january": 1, "januari": 1, "feb": 2, "february": 2, "februari": 2, "mar": 3, "march": 3, "maret": 3,
             "apr": 4, "april": 4, "may": 5, "mei": 5, "jun": 6, "june": 6, "juni": 6, "jul": 7, "july": 7, "juli": 7,
             "aug": 8, "august": 8, "agu": 8, "agt": 8, "agustus": 8, "agos": 8, "agosto": 8, "sep": 9, "sept": 9, "september": 9,
             "oct": 10, "october": 10, "okt": 10, "oktober": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
             "des": 12, "desember": 12, "ogos": 8, "dis": 12, "disember": 12, "mac": 3, "enero": 1, "ene": 1}

def month_of(v, dmy=True):
    """A month written any common way: 2025-06, 2025/6, 2025年6月, 06/2025, 202506, Jun-25, Juni 2025, a date, an Excel serial."""
    s = str(v).strip()
    if not s:
        return None
    m = re.fullmatch(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*月?(?:\s*[-/.]?\s*\d{1,2}\s*日?)?(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?", s)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
    elif re.fullmatch(r"(\d{1,2})\s*[-/.]\s*(\d{4})", s):
        mo, y = map(int, re.fullmatch(r"(\d{1,2})\s*[-/.]\s*(\d{4})", s).groups())
    elif re.fullmatch(r"(20\d{2})(\d{2})", s):
        y, mo = map(int, re.fullmatch(r"(20\d{2})(\d{2})", s).groups())
    elif re.fullmatch(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})(?:\s.*)?", s):
        a, b, y = map(int, re.fullmatch(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})(?:\s.*)?", s).groups())
        mo = b if (dmy and b <= 12) or a > 12 else a
    elif re.fullmatch(r"([A-Za-z]+)\.?[\s\-/']*(\d{2}|\d{4})", s):
        n_, yy = re.fullmatch(r"([A-Za-z]+)\.?[\s\-/']*(\d{2}|\d{4})", s).groups()
        mo = MON_NAMES.get(n_.lower())
        if mo is None:
            return None
        y = int(yy) + (2000 if len(yy) == 2 else 0)
    elif re.fullmatch(r"\d{5}(\.0+)?", s) and 36526 <= float(s) <= 62000:
        d_ = pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(float(s)))
        y, mo = d_.year, d_.month
    else:
        return None
    if not (1 <= mo <= 12 and 1990 <= y <= 2100):
        return None
    return f"{y:04d}-{mo:02d}"

AGG_MONTH_HINT = re.compile(r"vintage|cohort|month|bulan|periode|period|batch|angkatan|月|批次|期间|date|tanggal|\btgl|buwan|petsa|tarikh")
AGG_MOB_HINT = re.compile(r"^(mob|m\.?o\.?b\.?|months? ?on ?book|bulan ?ke|umur( pinjaman)?( \(?bulan\)?)?|loan ?age|age( \(?months?\)?)?|seasoning|"
                          r"账龄.*|期龄|放款后月数|第几个月)$")
AGG_MOBCOL_RE = re.compile(r"(?i)^(?:mob|m|bulan|bln|month|第)?\s*[-_ ]?(\d{1,3})\s*(?:月|个月|bulan)?$")
AGG_ORIG_RE = re.compile(r"disburs|pencairan|放款金额|放款额|放贷金额|发放金额|贷款金额|original|plafon|plafond|loan ?amount|principal amount|"
                         r"nilai pinjaman|nominal pinjaman|origination|funded|amount lent|jumlah pencairan|halaga ng utang")
AGG_LOANS_RE = re.compile(r"no\.? ?of ?loans|number of loans|^loans$|loan count|count|笔数|件数|户数|jumlah (pinjaman|nasabah|akun|rekening|debitur|peminjam)|"
                          r"accounts|^#|bilangan pinjaman|bil\.? pinjaman")
AGG_TOTAL_RE = re.compile(r"total|outstanding|balance|余额|在贷|sisa|baki|\bos\b|portfolio|portofolio|natitira")
AGG_RATE_RE = re.compile(r"%|rate|ratio|rasio|比例|比率|占比|率|persen")

def band_of(h):
    """A column header read as a days-late band: ('cur',), ('wo',), ('total',) or (lo, hi) in days (hi may be inf)."""
    s = re.sub(r"[_]+", " ", str(h).strip().lower())
    if re.search(r"written.?off|write.?off|charged.?off|charge.?off|hapus ?buku|核销|坏账", s):
        return ("wo",)
    if re.search(r"kurang lancar|substandard|次级", s):
        return (91, 120)
    if re.search(r"diragukan|doubtful|可疑", s):
        return (121, 180)
    if re.search(r"\bmacet\b|^loss$|损失", s):
        return (181, math.inf)
    if re.search(r"\bdpk\b|dalam perhatian|special mention|关注", s):
        return (1, 90)
    m = re.search(r"kol(?:ektibilitas)?\s*([1-5])\b", s)
    if m:
        return {1: ("cur",), 2: (1, 90), 3: (91, 120), 4: (121, 180), 5: (181, math.inf)}[int(m.group(1))]
    if re.search(r"^(current|lancar|正常|未逾期|not due|belum jatuh tempo|performing|kasalukuyan)\b|^m0$|^c$|^(dpd ?)?0 ?(dpd|days|hari|天)?$", s):
        return ("cur",)
    m = re.search(r"(\d+)\s*(?:-|–|~|至|到|\bto\b|s/?d|sampai)\s*(\d+)", s)
    if m:
        a, b = int(m.group(1)), int(m.group(2))
        if b > a:
            return (max(a, 1), b)
    m = re.search(r"(?:>|over|above|lebih dari|more than|超过)\s*(\d+)", s)
    if m:
        return (int(m.group(1)) + 1, math.inf)
    m = re.search(r"(\d+)\s*(?:\+|天以上|以上|days? (?:and|or) (?:above|more)|hari ke ?atas|ke atas)", s)
    if m:
        return (int(m.group(1)) + 1, math.inf)
    m = re.fullmatch(r"m\s*([1-9])\s*(\+?)", s)
    if m:
        k = int(m.group(1))
        return (30 * (k - 1) + 1, math.inf if m.group(2) else 30 * k)
    if AGG_TOTAL_RE.search(s) and not re.search(r"\d", s):
        return ("total",)
    return None

def over_threshold(bands, thr):
    """Columns that together give the balance more than thr days late, or None if the bands can't say (one straddles thr)."""
    direct = [c for c, b in bands.items() if len(b) == 2 and b[0] == thr + 1 and b[1] == math.inf]
    if direct:
        return [direct[0]]
    rng = {c: b for c, b in bands.items() if len(b) == 2}
    if any(b[0] <= thr < b[1] for b in rng.values()):
        return None
    above = [c for c, b in rng.items() if b[0] > thr] + [c for c, b in bands.items() if b == ("wo",)]
    covered = sorted(b for c, b in rng.items() if b[0] > thr)
    if not covered:
        return None
    lo_ = thr + 1
    for a, b in covered:                     # the bands above thr must run on with no gap up to the top band
        if a > lo_:
            return None
        lo_ = max(lo_, b + 1)
    if lo_ != math.inf and not any(b == ("wo",) for b in bands.values()) and covered[-1][1] < 180:
        return None
    return above

AGG_SCALED = []   # (column, factor) of summary-table amounts whose column name gives a unit

def agg_num(series, country=None, scale=True):
    v, _bad, _st, _i = parse_numbers(series, "amount", country)
    f = hdr_scale(series.name) if scale else 1
    if f != 1 and (series.name, f) not in AGG_SCALED:
        AGG_SCALED.append((series.name, f))
    return v * f

def agg_rate(series):
    raw = series.fillna("").astype(str).str.strip()
    pc = raw.str.contains("%")
    v = pd.to_numeric(raw.str.replace("%", "", regex=False).str.replace(",", ".", regex=False).str.strip(), errors="coerce")
    if not pc.any() and v.max() <= 1.0:
        v = v * 100
    return v

def aggregate_table(t, id_alias, country=None):
    """If t is a summary table, return dict(kind=vintage|triangle|stock, ...) with its columns read; else None."""
    df = t["df"]
    cols = list(df.columns)
    if len(df) < 2 or len(df) > 30000:
        return None
    for c in cols:   # a loan number column means loan-level rows
        if norm(c) in id_alias and nonblank(df[c]).nunique() >= max(0.9 * len(nonblank(df[c])), 3):
            return None
    month_col, months = None, None
    for c in sorted(cols, key=lambda c: not bool(AGG_MONTH_HINT.search(str(c).lower()) or AGG_MONTH_HINT.search(norm(c)))):
        v = df[c].astype(str).str.strip()
        ms = v.map(month_of)
        if (v != "").sum() >= 2 and ms[v != ""].notna().mean() >= 0.9:
            month_col, months = c, ms
            break
    if month_col is None:
        return None
    rest = [c for c in cols if c != month_col]
    mob_col = next((c for c in rest if AGG_MOB_HINT.search(str(c).strip().lower()) or AGG_MOB_HINT.search(norm(c).replace("_", " "))), None)
    if mob_col is not None:
        mob = pd.to_numeric(df[mob_col].astype(str).str.extract(r"(\d+)")[0], errors="coerce")
        if mob.notna().mean() < 0.9 or mob.max() > 240:
            mob_col = None
    mobcols = {c: int(AGG_MOBCOL_RE.match(str(c).strip()).group(1)) for c in rest
               if AGG_MOBCOL_RE.match(str(c).strip()) and int(AGG_MOBCOL_RE.match(str(c).strip()).group(1)) <= 240}
    bands = {c: band_of(c) for c in rest if c != mob_col and c not in mobcols and band_of(c) is not None}
    roles = {}
    for c in rest:
        if c == mob_col or c in mobcols or c in bands:
            continue
        lc = str(c).lower()
        if "orig" not in roles and AGG_ORIG_RE.search(lc):
            roles["orig"] = c
        elif "loans" not in roles and AGG_LOANS_RE.search(lc):
            roles["loans"] = c
    unique_months = months.dropna().is_unique
    bal_tri = False
    if mob_col is not None and (bands or roles.get("orig")):
        kind = "vintage"
    elif unique_months and len(mobcols) >= 4:
        vals = pd.concat([df[c] for c in mobcols]).astype(str).str.strip()
        vals = vals[vals != ""]
        num = pd.to_numeric(vals.str.replace("%", "", regex=False).str.replace(",", ".", regex=False), errors="coerce")
        bal_tri = False
        if len(num) and num.notna().mean() < 0.9 and roles.get("orig"):
            # amounts with thousands separators ("113,000,000") don't read as rates: a triangle of balances
            num = agg_num(vals.reset_index(drop=True).rename(None))
            bal_tri = True
        if not len(num) or num.notna().mean() < 0.9:
            return None
        if num.max() > 100:
            if not roles.get("orig"):
                return None
            bal_tri = True            # balances at each month on book, divided by the amount disbursed below
        kind = "triangle"
    elif unique_months and len([b for b in bands.values() if b != ("total",)]) >= 2:
        kind = "stock"
    else:
        return None
    return dict(kind=kind, month_col=month_col, months=months, mob_col=mob_col, mobcols=mobcols, bands=bands, roles=roles,
                bal_tri=kind == "triangle" and bal_tri)

def agg_metric_of(name):
    """DPD30+ or DPD90+ from a sheet or file name ('DPD30+', '30+ ratio', 'M2+', 'TWP90')."""
    s = str(name).lower()
    m = re.search(r"(?:dpd|par|twp|逾期|>|m)\s*(\d+)|(\d+)\s*(?:\+|天|hari|days|dpd)", s)
    if not m:
        return None
    n = int(m.group(1) or m.group(2))
    if s[m.start():m.start() + 1] == "m" and n <= 6 and not s[m.start():].startswith(("mob", "month")):   # M2+ = more than 30 days
        n = 30 * (n - 1)
    return {30: 30, 31: 30, 90: 90, 91: 90}.get(n)

M.update({
 "agg_read": ("{file} 是汇总表（{what}），不是逐笔数据：按汇总表读。报告会短一些：没有首期逾期、按笔算的迁徙率和客群对比。",
              "{file} is a summary table ({what}), not one row per loan: it was read as a summary. The report is shorter: no first-payment default, no loan-by-loan roll rates, no customer groups."),
 "agg_kind_vintage": ("按放款月和账龄的余额", "balances by disbursement month and months on book"),
 "agg_kind_triangle": ("批次逾期率三角表", "a vintage triangle of rates"),
 "agg_kind_triangle_bal": ("批次逾期余额三角表（旁边有放款额）", "a vintage triangle of late balances, next to the amount disbursed"),
 "agg_kind_stock": ("按月末的逾期档位余额", "month-end balances by days-late band"),
 "agg_tri_metric": ("{file} 是批次三角表，但看不出是 30 天以上还是 90 天以上的比例。把工作表名改成「DPD30+」或「DPD90+」再跑。",
                    "{file} is a vintage triangle, but it doesn't say whether the rates are 30+ or 90+ days late. Name the sheet 'DPD30+' or 'DPD90+' and run again."),
 "agg_no30": ("{file} 的档位跨过 30 天（例如 1–90 天），算不出 30 天以上的比例，只用 90 天以上。",
              "{file}: a band spans 30 days (for example 1–90 days), so the share more than 30 days late can't be worked out; only 90+ is used."),
 "agg_no_orig": ("{file} 有逾期余额，但没有每个放款月的放款金额，算不出批次比例（逾期余额 ÷ 放款金额）。加一列放款金额再跑。",
                 "{file} has late balances but no amount disbursed per month, so vintage ratios (late balance / amount disbursed) can't be worked out. Add an amount-disbursed column and run again."),
 "agg_sum_off": ("{file}：各档位加起来和总余额有 {n} 个月差 2% 以上（例如 {m}）。是不是少了一个档位，或者总余额里含已核销？用的是总余额。",
                 "{file}: the bands don't add up to the total balance (more than 2% off) in {n} months (for example {m}). Is a band missing, or does the total include written-off loans? The total was used."),
 "agg_mixed": ("{file} 是汇总表；有逐笔数据时只用逐笔数据，这张没用上。", "{file} is a summary table; with loan-level data given, only that is used, not this table."),
 "agg_no_loans": ("没有放款笔数这一列，报告没法把不到 {n} 笔的批次藏起来，所有批次都会显示；小批次的比例波动大，读的时候留意。",
                  "There is no loan-count column, so vintages with fewer than {n} loans can't be hidden; every vintage is shown. Small vintages jump around, so read them with care."),
 "agg_nothing": ("汇总表里没找到能算逾期的列（逾期 30 天以上或 90 天以上的余额或比例，或分天数的档位）。",
                 "No column in the summary tables gives lateness (balance or rate more than 30 or 90 days late, or balances by days-late band)."),
 "agg_rate_over": ("{file}：有 {n} 个格子的比例超过 100%，请核对是不是单位不对。", "{file}: {n} cells have a rate above 100%; please check the unit."),
 "agg_0_30": ("{file} 的「{col}」从 0 天起算，当作逾期 1–30 天读（不含正常）。", "{file}: '{col}' starts at 0 days; it was read as 1–30 days late (not current)."),
})
M_ID.update({
 "agg_read": "{file} adalah tabel ringkasan ({what}), bukan satu baris per pinjaman: dibaca sebagai ringkasan. Laporannya lebih pendek: tanpa gagal bayar cicilan pertama, tanpa roll rate per pinjaman, tanpa perbandingan kelompok nasabah.",
 "agg_kind_vintage": "saldo per bulan pencairan dan bulan sejak pencairan",
 "agg_kind_triangle": "tabel segitiga rasio per angkatan pencairan",
 "agg_kind_triangle_bal": "tabel segitiga saldo tunggakan per angkatan pencairan, di samping nominal pencairan",
 "agg_kind_stock": "saldo akhir bulan per rentang hari keterlambatan",
 "agg_tri_metric": "{file} adalah tabel segitiga angkatan, tetapi tidak jelas apakah rasionya untuk keterlambatan 30+ atau 90+ hari. Beri nama sheet 'DPD30+' atau 'DPD90+' lalu jalankan lagi.",
 "agg_no30": "{file}: ada rentang yang melewati 30 hari (misalnya 1–90 hari), sehingga porsi yang terlambat lebih dari 30 hari tidak bisa dihitung; hanya 90+ yang dipakai.",
 "agg_no_orig": "{file} berisi saldo terlambat tetapi tidak ada nominal pencairan per bulan, sehingga rasio angkatan (saldo terlambat ÷ nominal pencairan) tidak bisa dihitung. Tambahkan kolom nominal pencairan lalu jalankan lagi.",
 "agg_sum_off": "{file}: jumlah semua rentang tidak sama dengan total saldo (selisih lebih dari 2%) pada {n} bulan (misalnya {m}). Apakah ada rentang yang terlewat, atau total saldo termasuk pinjaman yang sudah dihapus buku? Yang dipakai adalah total saldo.",
 "agg_mixed": "{file} adalah tabel ringkasan; karena ada data per pinjaman, hanya data itu yang dipakai, tabel ini tidak.",
 "agg_no_loans": "Tidak ada kolom jumlah pinjaman, sehingga angkatan dengan kurang dari {n} pinjaman tidak bisa disembunyikan; semua angkatan ditampilkan. Angkatan kecil naik-turun tajam, jadi bacalah dengan hati-hati.",
 "agg_nothing": "Tidak ada kolom di tabel ringkasan yang menunjukkan keterlambatan (saldo atau rasio terlambat lebih dari 30 atau 90 hari, atau saldo per rentang hari keterlambatan).",
 "agg_rate_over": "{file}: {n} sel berisi rasio di atas 100%; mohon periksa satuannya.",
 "agg_0_30": "{file}: '{col}' dimulai dari 0 hari; dibaca sebagai terlambat 1–30 hari (bukan lancar).",
})

def band_label(b, L):
    if b == ("cur",):
        return {"zh": "正常（未逾期）", "en": "current (not late)", "id": "lancar (tidak terlambat)"}[L]
    if b == ("wo",):
        return {"zh": "已核销", "en": "written off", "id": "dihapus buku"}[L]
    if b == ("total",):
        return {"zh": "总余额", "en": "total balance", "id": "total saldo"}[L]
    lo_, hi_ = b
    if hi_ == math.inf:
        return {"zh": f"逾期 {lo_ - 1} 天以上", "en": f"more than {lo_ - 1} days late", "id": f"terlambat lebih dari {lo_ - 1} hari"}[L]
    return {"zh": f"逾期 {lo_}–{hi_} 天", "en": f"{lo_}–{hi_} days late", "id": f"terlambat {lo_}–{hi_} hari"}[L]

def run_aggregate(a, out, L, tables, aggs, issues, add, notes):
    AGG_SCALED.clear()
    zh = L == "zh"
    lab = lambda zh_, en_, id_: {"zh": zh_, "en": en_, "id": id_}[L]
    vin_parts, stock_parts, maprows = [], [], []
    for t, g in zip(tables, aggs):
        df, k, nm = t["df"], g["kind"], t["name"]
        add("fyi", "agg_read", file=nm, what=T("agg_kind_" + k + ("_bal" if g.get("bal_tri") else ""), L))
        maprows.append((nm, g["month_col"], lab("放款月" if k != "stock" else "月份", "disbursement month" if k != "stock" else "month",
                                                "bulan pencairan" if k != "stock" else "bulan")))
        for c, b in g["bands"].items():
            if len(b) == 2 and re.search(r"(?<!\d)0\s*(?:-|–|~|至|到|to)\s*30", str(c)):
                add("confirm", "agg_0_30", file=nm, col=c)
        orig = agg_num(df[g["roles"]["orig"]], a.country) if "orig" in g["roles"] else None
        loans = agg_num(df[g["roles"]["loans"]], scale=False) if "loans" in g["roles"] else None
        if "orig" in g["roles"]:
            maprows.append((nm, g["roles"]["orig"], lab("放款金额", "amount disbursed", "nominal pencairan")))
        if "loans" in g["roles"]:
            maprows.append((nm, g["roles"]["loans"], lab("放款笔数", "loans disbursed", "jumlah pinjaman")))
        if k in ("vintage", "triangle"):
            r = pd.DataFrame({"vintage": g["months"].values})
            r["orig"] = orig.values if orig is not None else np.nan
            r["loans"] = loans.values if loans is not None else np.nan
            if k == "vintage":
                maprows.append((nm, g["mob_col"], lab("账龄（月）", "months on book", "bulan sejak pencairan")))
                r["months_on_book"] = pd.to_numeric(df[g["mob_col"]].astype(str).str.extract(r"(\d+)")[0], errors="coerce").values
                rates = {c: b for c, b in g["bands"].items() if AGG_RATE_RE.search(str(c).lower()) and b != ("total",)}
                bals = {c: b for c, b in g["bands"].items() if c not in rates and b != ("total",)}
                for c, b in g["bands"].items():
                    maprows.append((nm, c, band_label(b, L) + (lab("（比例）", " (rate)", " (rasio)") if c in rates else "")))
                for thr, col in ((30, "dpd30p"), (90, "dpd90p")):
                    rc, bc = over_threshold(rates, thr) if rates else None, over_threshold(bals, thr) if bals else None
                    if rc and len(rc) == 1:
                        r[col] = agg_rate(df[rc[0]]).values
                    elif rc:
                        r[col] = sum(agg_rate(df[c]).fillna(0).values for c in rc)
                    elif bc and orig is not None:
                        r[col] = 100 * sum(agg_num(df[c], a.country).fillna(0).values for c in bc) / r.groupby("vintage")["orig"].transform("max").values
                    else:
                        r[col] = np.nan
                        if bc and orig is None:
                            add("must", "agg_no_orig", file=nm)
                        elif thr == 30 and (rates or bals) and over_threshold(rates or bals, 90):
                            add("fyi", "agg_no30", file=nm)
                vin_parts.append(r)
            else:
                thr = agg_metric_of(nm.split(":", 1)[-1]) or agg_metric_of(nm) or agg_metric_of(g["month_col"])
                if thr is None:
                    add("must", "agg_tri_metric", file=nm)
                    continue
                for c, m in g["mobcols"].items():
                    rr = r[["vintage", "orig", "loans"]].copy()
                    rr["months_on_book"] = m
                    if g.get("bal_tri"):     # a triangle of balances: rate = balance ÷ amount disbursed in that month
                        rr["dpd30p" if thr == 30 else "dpd90p"] = (100 * agg_num(df[c], a.country) / r["orig"].replace(0, np.nan)).values
                    else:
                        rr["dpd30p" if thr == 30 else "dpd90p"] = agg_rate(df[c]).values
                    vin_parts.append(rr)
                if g.get("bal_tri"):
                    maprows.append((nm, jn_cols(list(g["mobcols"])), lab(f"各账龄的{'30' if thr == 30 else '90'} 天以上余额（除以放款金额）", f"{thr}+ days late balance at each month on book (divided by the amount disbursed)",
                                                                         f"saldo terlambat {thr}+ hari per bulan sejak pencairan (dibagi nominal pencairan)")))
                else:
                    maprows.append((nm, jn_cols(list(g["mobcols"])), lab(f"各账龄的{'30' if thr == 30 else '90'} 天以上比例", f"{thr}+ days late rate at each month on book",
                                                                         f"rasio terlambat {thr}+ hari per bulan sejak pencairan")))
        else:
            bands = {c: b for c, b in g["bands"].items() if b not in (("total",), ("wo",))}
            totc = next((c for c, b in g["bands"].items() if b == ("total",)), None)
            for c, b in g["bands"].items():
                maprows.append((nm, c, band_label(b, L) + (lab("（不算在贷）", " (not counted as open)", " (tidak dihitung terbuka)") if b == ("wo",) else "")))
            vals = {c: agg_num(df[c], a.country).fillna(0) for c in bands}
            ssum = sum(vals.values())
            r = pd.DataFrame({"obs_month": g["months"].values})
            if totc is not None:
                tot = agg_num(df[totc], a.country)
                off = ((ssum - tot).abs() / tot.replace(0, np.nan) > 0.02) & tot.notna()
                if off.sum() and off.mean() > 0.1:
                    add("confirm", "agg_sum_off", file=nm, n=int(off.sum()), m=g["months"][off].iloc[0])
                r["bal"] = tot.fillna(ssum).values
            else:
                r["bal"] = ssum.values
            for thr, col in ((30, "d30"), (90, "d90")):
                bc = over_threshold(bands, thr)
                r[col] = sum(vals[c].values for c in bc) if bc else np.nan
                if bc is None and thr == 30 and over_threshold(bands, 90):
                    add("fyi", "agg_no30", file=nm)
            curc = next((c for c, b in bands.items() if b == ("cur",)), None)
            b1c = next((c for c, b in bands.items() if b == (1, 30)), None)
            r["cur"] = vals[curc].values if curc else np.nan
            r["b1"] = vals[b1c].values if b1c else np.nan
            stock_parts.append(r)
    if len(AGG_SCALED) == 1:
        add("confirm", "hdr_scale", col=AGG_SCALED[0][0], n=f"{AGG_SCALED[0][1]:,.0f}")
    elif AGG_SCALED:
        add("confirm", "hdr_scale_n", cols=("、" if L == "zh" else ", ").join(
            f"「{c}」× {f:,.0f}" if L == "zh" else f"'{c}' × {LOCN(f)}" if L == "id" else f"'{c}' × {f:,.0f}" for c, f in AGG_SCALED))
    vin = pd.DataFrame(columns=["vintage", "months_on_book", "loans", "orig", "dpd30p", "dpd90p"])
    if vin_parts:
        v = pd.concat(vin_parts, ignore_index=True)
        v = v[v["vintage"].notna() & v["months_on_book"].notna()]
        for c in ("dpd30p", "dpd90p"):
            if c not in v:
                v[c] = np.nan
        v = v.groupby(["vintage", "months_on_book"], as_index=False).agg(loans=("loans", "max"), orig=("orig", "max"), dpd30p=("dpd30p", "max"), dpd90p=("dpd90p", "max"))
        v["orig"] = v.groupby("vintage")["orig"].transform("max")
        v["loans"] = v.groupby("vintage")["loans"].transform("max")
        v["months_on_book"] = v["months_on_book"].astype(int)
        vin = v.dropna(subset=["dpd30p", "dpd90p"], how="all").sort_values(["vintage", "months_on_book"]).reset_index(drop=True)
        over = int(((vin["dpd30p"] > 100) | (vin["dpd90p"] > 100)).sum())
        if over:
            add("confirm", "agg_rate_over", file=", ".join(t["name"] for t, g in zip(tables, aggs) if g["kind"] != "stock"), n=over)
        if len(vin) and vin["loans"].isna().all():
            add("fyi", "agg_no_loans", n=30)
    stock = pd.DataFrame(columns=["obs_month", "bal", "d30", "d90", "r30", "r90", "cm1"])
    if stock_parts:
        s = pd.concat(stock_parts, ignore_index=True).groupby("obs_month", as_index=False).sum(min_count=1).sort_values("obs_month")
        s["r30"] = 100 * s["d30"] / s["bal"].replace(0, np.nan)
        s["r90"] = 100 * s["d90"] / s["bal"].replace(0, np.nan)
        prev = pd.PeriodIndex(s["obs_month"], freq="M")
        consecutive = pd.Series([False] + [(prev[i] - prev[i - 1]).n == 1 for i in range(1, len(prev))], index=s.index)
        s["cm1"] = np.where(consecutive, 100 * s["b1"] / s["cur"].shift(1).replace(0, np.nan), np.nan)
        stock = s.reset_index(drop=True)
    if not len(vin) and not len(stock) and not any(lv == "must" for lv, _ in issues):
        add("must", "agg_nothing")
    ready = not any(lv == "must" for lv, _ in issues)
    last = max([pd.Period(m, "M") + int(b) for m, b in zip(vin["vintage"], vin["months_on_book"])] +
               [pd.Period(m, "M") for m in stock["obs_month"]], default=None)
    as_of = a.as_of or (last.to_timestamp(how="end").strftime("%Y-%m-%d") if last is not None else None)
    orig_v = vin.groupby("vintage")[["orig", "loans"]].max() if len(vin) else pd.DataFrame(columns=["orig", "loans"])
    health = dict(data_level="aggregate", agg_kinds=sorted(set(g["kind"] for g in aggs)), as_of=as_of,
                  vintages=int(vin["vintage"].nunique()) if len(vin) else 0,
                  origination_from=str(vin["vintage"].min()) if len(vin) else "", origination_to=str(vin["vintage"].max()) if len(vin) else "",
                  loans_used=int(orig_v["loans"].sum()) if len(orig_v) and orig_v["loans"].notna().any() else None,
                  origination_amount=float(orig_v["orig"].sum()) if len(orig_v) and orig_v["orig"].notna().any() else None,
                  stock_months=int(len(stock)), stock_from=str(stock["obs_month"].min()) if len(stock) else "",
                  stock_to=str(stock["obs_month"].max()) if len(stock) else "", files=[t["name"] for t in tables],
                  country_guess=a.country)
    vin.to_csv(out / "agg_vintage.csv", index=False)
    stock.to_csv(out / "agg_stock.csv", index=False)
    (out / "mapping_used.json").write_text(json.dumps({"aggregate": [dict(file=f, column=c, read_as=r) for f, c, r in maprows]}, ensure_ascii=False, indent=2))
    lines = [f"# Lenty {T('title', L)}", "", T("ready" if ready else "not_ready", L), ""]
    order = {"must": 0, "confirm": 1, "fyi": 2}
    if issues:
        lines += ["## " + lab("需要处理或确认的事", "To fix or confirm", "Yang perlu diperbaiki atau dikonfirmasi"), ""]
        lines += [f"- {T(lv, L)} {txt}" for lv, txt in sorted(issues, key=lambda x: order[x[0]])] + [""]
    lines += ["## " + lab("怎么读的", "How the tables were read", "Cara tabel dibaca"), "",
              lab("| 文件 | 你方列名 | 读作 |", "| File | Your column | Read as |", "| File | Kolom Anda | Dibaca sebagai |"), "|---|---|---|"]
    lines += [f"| {f} | {c} | {r} |" for f, c, r in maprows]
    if notes:
        lines += [""] + [f"- {n}" for n in dict.fromkeys(notes)]
    if ready and len(vin):
        tab = vin[vin["months_on_book"].isin([3, 6, 12])].pivot(index="vintage", columns="months_on_book", values=["dpd30p", "dpd90p"])
        if len(tab):
            mobs = sorted(set(c[1] for c in tab.columns))
            lines += ["", "## " + lab("首批结果（只含聚合数）", "First look (aggregates only)", "Hasil awal (hanya angka agregat)"), "",
                      "| " + lab("批次", "Vintage", "Angkatan") + " | " + " | ".join(f"DPD30+ MOB{m}" for m in mobs) + " | " + " | ".join(f"DPD90+ MOB{m}" for m in mobs) + " |",
                      "|---" * (1 + 2 * len(mobs)) + "|"]
            for v_, r_ in tab.iterrows():
                lines.append(f"| {v_} | " + " | ".join("" if pd.isna(r_[(x, m)]) else f"{r_[(x, m)]:.2f}%" for x in ("dpd30p", "dpd90p") for m in mobs) + " |")
    if ready and len(stock):
        lines += ["", "| " + lab("月份", "Month", "Bulan") + " | " + lab("在贷余额", "Open balance", "Saldo terbuka") + " | 30+ | 90+ |", "|---|---|---|---|"]
        for _, r_ in stock.tail(6).iterrows():
            lines.append(f"| {r_['obs_month']} | {r_['bal']:,.0f} | " + " | ".join("" if pd.isna(r_[x]) else f"{r_[x]:.2f}%" for x in ("r30", "r90")) + " |")
    lines += ["", "## " + lab("输出文件", "Output files", "File keluaran"), "", "agg_vintage.csv, agg_stock.csv, mapping_used.json, checks.json"]
    (out / "report.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    chk = {"ready": ready, "lang": L, "issues": [{"level": l, "text": t} for l, t in issues], "notes": list(dict.fromkeys(notes)), "health": health}
    (out / "checks.json").write_text(json.dumps(chk, ensure_ascii=False, indent=2, default=str))
    print(("READY" if ready else "NOT READY") + f" — report: {out / 'report.md'}")
    for lv, txt in issues:
        if lv == "must":
            print("  - " + txt.splitlines()[0])
    return 0 if ready else 2

def jn_cols(cs):
    return f"{cs[0]} … {cs[-1]}" if len(cs) > 2 else ", ".join(map(str, cs))

def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--loans", nargs="+", default=[], help="loan file(s); Excel files may hold several sheets of any kind")
    ap.add_argument("--repayments", nargs="+", default=[], help="repayment / installment file(s)")
    ap.add_argument("--snapshot", nargs="+", default=[], help="loan status file(s): one per month, or one sheet per month")
    ap.add_argument("--data", nargs="+", default=[], help="any files; each table's kind is detected from its columns")
    ap.add_argument("--sheet", help="read only this Excel sheet")
    ap.add_argument("--as-of"); ap.add_argument("--rate-unit", default="auto", choices=["auto"] + list(RATE_MULT))
    ap.add_argument("--term-unit", default="auto", choices=["auto"] + list(TERM_DAYS))
    ap.add_argument("--date-order", default="auto", choices=["auto", "dmy", "mdy"])
    ap.add_argument("--country", choices=["ID", "PH", "MY"], help="hint for ambiguous dates (PH: month/day) and numbers (ID: 1.500 = 1500)")
    ap.add_argument("--amount-scale", type=float, default=1.0)
    ap.add_argument("--writeoff-dpd", type=int, default=180)
    ap.add_argument("--kol-scheme", default="bank", choices=["bank", "multifinance", "p2p"],
                    help="which rows of the Kol table to use (bank: POJK 40/2019; multifinance: POJK 35/2018 Pasal 92; p2p: SEOJK 19/SEOJK.06/2025)")
    ap.add_argument("--kol-map", default=str(HERE / "template" / "kol_mapping.csv"), help="Kol grade -> DPD table (client-confirmed copy)")
    ap.add_argument("--ledger-install", default="auto", choices=["auto", "rate", "payments"],
                    help="payment-ledger data: installment size from the contract rate (flat) or from each loan's typical payment")
    ap.add_argument("--mapping"); ap.add_argument("--spec", default=str(HERE / "template" / "field_spec.csv"))
    ap.add_argument("--out", default="onboarding_out"); ap.add_argument("--lang", default="zh", choices=["zh", "en", "id"])
    ap.add_argument("--no-charts", action="store_true")
    a = ap.parse_args(argv)
    if not (a.loans or a.data or a.snapshot):
        ap.error("give --loans (with --repayments or --snapshot if they are separate files), or --data")
    L = a.lang
    out = Path(a.out); out.mkdir(parents=True, exist_ok=True)
    spec = load_spec(a.spec)
    load_kol(a.kol_map)
    fields = unified_fields(spec)
    fdef = {f["field"]: f for f in fields}
    pii_alias = spec["never_send"][0]["alias_set"] if "never_send" in spec else set()
    override = json.loads(Path(a.mapping).read_text()) if a.mapping else {}
    fallback_order = "mdy" if a.country == "PH" else "dmy"
    issues = []   # (level, text)
    notes = []    # assumptions / conversions
    def add(level, key, **kw):
        issues.append((level, T(key, L, **kw)))
    def jn(xs):
        return "、".join(xs) if L == "zh" else ", ".join(xs)
    def q(xs):
        return jn([f"「{x}」" if L == "zh" else f"'{x}'" for x in xs])
    def fdesc(f):
        return fdef[f]["definition_zh"] if L == "zh" else fdef[f]["definition_en"].rstrip(".")

    # ---- read every table, map its columns
    tables = []
    for hint, paths in (("loans", a.loans), ("repayments", a.repayments), ("monthly_snapshot", a.snapshot), (None, a.data)):
        for p in paths:
            try:
                tables += read_tables(p, a.sheet, hint, fields)
            except SystemExit:
                raise
            except Exception as e:   # noqa: BLE001 — report any read failure in plain words
                if "xlrd" in str(e):
                    add("must", "old_xls", file=Path(p).name)
                else:
                    add("must", "unreadable", file=Path(p).name, err=type(e).__name__ + ": " + str(e)[:160])
    if not tables and not issues:
        add("must", "no_tables")
    for t in tables:
        if t["df"].attrs.get("blocks"):
            nr_, nt_ = t["df"].attrs["blocks"]
            add("fyi", "table_blocks", file=t["name"], n=nr_ + 1, r=nr_, ti=nt_)
    # Excel formula errors (#REF!, #VALUE!, #N/A ...) saved into the cells: read as empty, and said once per file, so that they are
    # not taken for unpaid, undisbursed or reversed rows further on
    xl_by_file = {}
    for t in tables:
        m_ = t["df"].apply(lambda col: col.astype(str).str.strip().str.upper().str.fullmatch(XL_ERR_RE))
        n_ = int(m_.values.sum())
        if n_:
            ex_ = sorted({str(v).strip().upper() for v in t["df"].values[m_.values]})[:3]
            t["df"] = t["df"].mask(m_, "")
            f_ = t["name"].split(":")[0]
            n0, e0, k0 = xl_by_file.get(f_, (0, set(), 0))
            xl_by_file[f_] = (n0 + n_, e0 | set(ex_), k0 + 1)
    for f_, (n_, ex_, k_) in xl_by_file.items():
        add("confirm", "xl_errors", file=f_, n=f"{n_:,}", ex=jn(sorted(ex_)[:3]))
    # a payment record that splits each amount by how it was paid (Cash | GCash | Bank, Tunai | Transfer): the columns are added up
    # into one amount paid, when the record has no amount column of its own
    for t in tables:
        cols_ = list(t["df"].columns)
        ch_ = [c for c in cols_ if PAY_CHANNEL_RE.fullmatch(norm(c))]
        if len(ch_) < 2 or any(AMOUNT_HDR_RE.search(norm(c)) for c in cols_ if c not in ch_):
            continue
        if not any(parse_dates(nonblank(t["df"][c]).head(200))[0].notna().mean() > 0.8 for c in cols_ if c not in ch_ and len(nonblank(t["df"][c]))):
            continue
        nums_ = [parse_numbers(t["df"][c])[0] for c in ch_]
        filled_ = [(t["df"][c].fillna("").astype(str).str.strip() != "") for c in ch_]
        if any(((f & n.isna()).sum() > 0.05 * max(f.sum(), 1)) for f, n in zip(filled_, nums_)):
            continue        # not amounts
        tot_ = sum(n.fillna(0) for n in nums_)
        t["df"]["paid_amount"] = [f"{x:.2f}" if x else "" for x in tot_]
        t["channels"] = ch_
        add("confirm", "channels_summed", file=t["name"], cols=jn(ch_))
    # dates written without a year ("Jun 01", "5 Mac") on a sheet or in a file named after its month ("Hunyo 2025"): the year
    # comes from that name
    ny_files = {}
    for t in tables:
        if t["sdate"] is None:
            continue
        for c_ in t["df"].columns:
            v_ = t["df"][c_].fillna("").astype(str).str.strip()
            nb_ = v_[v_ != ""]
            if len(nb_) < 5:
                continue
            m_ = nb_.str.lower().str.extract(r"^(?:([a-z]{3,})\.?\s*(\d{1,2})|(\d{1,2})\s*[-\s]?\s*([a-z]{3,})\.?)$")
            mon_ = m_[0].fillna(m_[3]).map(lambda w: MONTHS.get(w) or (MONTHS.get(w[:3]) if isinstance(w, str) and len(w) >= 3 else None))
            day_ = pd.to_numeric(m_[1].fillna(m_[2]), errors="coerce")
            ok_ = mon_.notna() & day_.between(1, 31)
            if ok_.mean() < 0.9:
                continue
            y_ = t["sdate"].year
            full_ = pd.Series([f"{y_}-{int(mo):02d}-{int(dd):02d}" if o else x for x, mo, dd, o in zip(nb_, mon_, day_, ok_)], index=nb_.index)
            t["df"].loc[full_.index, c_] = full_.values
            f_ = t["name"].split(":")[0]
            ny_files.setdefault((f_, c_), []).append(t["name"])
    for (f_, c_), names_ in ny_files.items():
        add("confirm", "dates_no_year", file=f_ if len(names_) > 1 else names_[0], col=c_)
    # collections kept as a day grid (one column per day of the month): one payment per filled cell, before the summary-table
    # check (a grid of days 1..31 is not a vintage triangle)
    grid_n, grid_files, grid_months, no_month = 0, [], [], []
    for t in tables:
        g_ = day_grid(t["df"], t["sdate"])
        if g_ == "no_month":
            no_month.append(t)
        elif g_ is not None:
            t["df"], k_ = g_
            t["day_grid"] = True
            grid_n += k_; grid_files.append(t["name"])
            grid_months += list(pd.to_datetime(t["df"]["payment_date"]).agg(["min", "max"])) if len(t["df"]) else []
    # collections with one column per loan (loan numbers across the top, a row per day)
    lg_ = {}
    for t in tables:
        if t.get("day_grid"):
            continue
        g_ = loan_grid(t["df"])
        if g_ is not None:
            t["df"], k_, n_ = g_
            t["day_grid"] = True
            e_ = lg_.setdefault(t["name"].split(":")[0], [[], 0, set()])
            e_[0].append(t["name"]); e_[1] += k_; e_[2] |= set(t["df"]["loan_id"])
    for wb_, (names_, k_, ids_) in lg_.items():
        f_ = tables_label(names_, L)
        add("confirm", "loan_grid", file=f_, k=f"{k_:,}", n=f"{len(ids_):,}")
    if no_month:
        for t in no_month:
            add("must", "day_grid_no_month", file=t["name"])
        tables = [t for t in tables if t not in no_month]
    if grid_files:
        wb_ = {f.split(":")[0] for f in grid_files}
        f_ = grid_files[0] if len(grid_files) == 1 else (T("sheets_same", L, file=next(iter(wb_)), n=len(grid_files)) if len(wb_) == 1 else jn(grid_files))
        ms_ = sorted(m for m in grid_months if m is not None)
        m_ = "" if not ms_ else (ms_[0].strftime("%Y-%m-%d") + " … " + ms_[-1].strftime("%Y-%m-%d"))
        add("confirm", "day_grid", file=f_, k=f"{grid_n:,}", m=m_ or "-")
    # summary tables (balances by disbursement month x MOB, a vintage triangle, month-end bands): no loan-level rows
    id_alias = set().union(*[f["alias_set"] for f in fields if f["field"] == "loan_id"])
    aggs = [aggregate_table(t, id_alias, a.country) for t in tables]
    if tables and all(g is not None for g in aggs):
        return run_aggregate(a, out, L, tables, aggs, issues, add, notes)
    if any(g is not None for g in aggs):
        for t, g in zip(tables, aggs):
            if g is not None:
                add("fyi", "agg_mixed", file=t["name"])
        tables = [t for t, g in zip(tables, aggs) if g is None]
    for t in tables:
        # core-banking enum codes for a period unit ("term_period_frequency_enum" 0 / 1 / 2 / 3 in Apache Fineract / Mifos X)
        for c_ in t["df"].columns:
            if re.search(r"period_frequency_enum$|period_frequency_type$", norm(c_)):
                v_ = t["df"][c_].fillna("").astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
                if len(v_) and v_.isin(["0", "1", "2", "3", ""]).all():
                    t["df"][c_] = v_.map({"0": "days", "1": "weeks", "2": "months", "3": "years", "": ""})
        c_ = customer_receipts(t["df"])
        if c_ is not None:
            t["df"], cc_ = c_
            t["journal"] = cc_
            add("confirm", "custlist_read", file=t["name"], n=f'{cc_["n"]:,}', col=cc_["type"], other=f'{cc_["other"]:,}', kinds=jn(cc_["kinds"]))
            continue
        j_ = journal_receipts(t["df"])
        if j_ is not None:
            t["df"], jc_ = j_
            t["journal"] = jc_
            if jc_["coll"] and jc_["only_cash"]:
                add("confirm", "journal_cash_only", file=t["name"], n=f'{jc_["coll"]:,}', acc=jn(jc_["acc"]))
            elif jc_["coll"] and jc_["only_loan"]:
                add("confirm", "journal_loan_only", file=t["name"], n=f'{jc_["coll"]:,}', acc=jn(jc_["acc"]), rel=f'{jc_["release"]:,}')
            elif jc_["coll"]:
                add("confirm", "journal_read", file=t["name"], n=f'{jc_["coll"]:,}', tx=f'{jc_["tx"]:,}', acc=jn(jc_["acc"]), cash=jn(jc_["cash_acc"]),
                    rel=f'{jc_["release"]:,}', wo=f'{jc_["writeoff"]:,}', zero=f'{jc_["zero"]:,}', other=f'{max(jc_["other"], 0):,}')
                if jc_["fee_acc"]:
                    add("fyi", "journal_fee", file=t["name"], acc=jn(jc_["fee_acc"]))
            else:
                add("must", "journal_no_loan", file=t["name"], tx=jc_["tx"], cols=jn(jc_["cols"]))
            continue
        w_ = unwide(t["df"])
        if w_ is not None:
            t["df"], blocks_, nk_ = w_
            add("fyi", "wide_tracker", file=t["name"], cols=jn(blocks_), n=nk_)
    # loan cards (one sheet per loan) with the loan's own details in labelled lines above the receipts ("Tarikh Pinjaman:
    # 12.01.2026", "Pinjaman Pokok (RM): 10,000.00"): those lines of every card make a loan list, used only when no other
    # file holds one (checked after the columns are matched)
    cards_ = {}
    for t in tables:
        pre_ = [str(x).strip() for x in t.get("pre", [])]
        kv = {pre_[k].rstrip(":：").strip(): pre_[k + 1] for k in range(len(pre_) - 1)
              if pre_[k].endswith((":", "：")) and not pre_[k + 1].endswith((":", "："))}
        if t.get("sheet") is not None and len(kv) >= 3:
            cards_.setdefault(t["book"], []).append(kv)
    for bk, rows_ in cards_.items():
        if len(rows_) >= 3:
            cdf = pd.DataFrame(rows_).fillna("").astype(str)
            tables.append(dict(name=f"{bk} (card headers)", df=cdf, hint=None, sdate=None, header_row=0, enc=None, card_loans=True, book=None))
    mapping_rows, mapping_json = [], {}
    hdr_notes = []
    for t in tables:
        ov = {**override.get(t["hint"] or "", {}), **override.get(t["name"], {})}
        t["map"], t["how"], t["score"], t["pii"], t["unused"] = map_table(t["df"], fields, ov, pii_alias)
        if t.get("channels") and t["map"].get("paid_amount") == "paid_amount":
            t["unused"] = [c for c in t["unused"] if c not in t["channels"]]
        if t["header_row"]:
            hdr_notes.append(T("header_row", L, file=t["name"], n=t["header_row"]))
        if t["enc"] and t["enc"] != "utf-8-sig":
            notes.append(T("encoding", L, file=t["name"], enc=t["enc"]))
    other_ll = any(not t.get("card_loans") and {"loan_id", "origination_date", "origination_amount"} <= set(t["map"]) for t in tables)
    for t in [t for t in tables if t.get("card_loans")]:
        if other_ll or not {"loan_id", "origination_date", "origination_amount"} <= set(t["map"]):
            tables.remove(t)
        else:
            add("confirm", "loan_cards_list", file=t["name"].replace(" (card headers)", ""), n=f"{len(t['df']):,}",
                cols=jn([t["map"][f] for f in ("loan_id", "origination_date", "origination_amount", "loan_term", "due_amount") if f in t["map"]]))
    if len(hdr_notes) > 3:
        hdr_notes = [T("header_rows_many", L, n=len(hdr_notes))]
    notes += hdr_notes
    # an accounting package's receivables aging by customer ("A/R Aging Summary", "Umur Piutang"): one row per customer, a
    # balance in each past-due band, no loan number column. Where the lender keeps one customer per loan and writes the loan
    # number into the customer name ("JUAN CRUZ - PN-2025-00670"), take it out and read the report as each loan's status;
    # otherwise the rows can't be put on loans: say so, and give the report's own DPD30+ share as a cross-check.
    ar_aging_used = False
    known_ll = set()
    for t in tables:
        if "loan_id" in t["map"] and {"origination_date", "origination_amount"} <= set(t["map"]):
            known_ll |= set(t["df"][t["map"]["loan_id"]].fillna("").astype(str).str.strip()) - {""}
    kn_up_ll = {k.upper(): k for k in known_ll}
    for t in tables:
        bands_ = [c for c in t["df"].columns if AGING_BAND_RE.match(str(c))]
        if "loan_id" in t["map"] or len(bands_) < 3 or not kn_up_ll:
            continue
        vals_ = pd.DataFrame({c: parse_numbers(t["df"][c], "amount")[0] for c in bands_}).fillna(0)
        live = vals_.abs().sum(axis=1) > 0.005
        tot_row = t["df"].apply(lambda r: any(re.match(r"(?i)^\s*(total|jumlah|grand total|kabuuan|合计|总计)\b", str(x)) for x in r.values[:2]), axis=1)
        live = live & ~tot_row
        txt = [c for c in t["df"].columns if c not in bands_ and norm(c) not in ("total", "jumlah", "kabuuan")
               and t["df"][c].fillna("").astype(str).str.contains(r"[A-Za-z]").mean() >= 0.5]
        best_ = (0.0, None, None)
        for c in txt:
            ex = t["df"][c].fillna("").astype(str).map(lambda x: next((kn_up_ll[tok.upper()] for tok in
                 re.findall(r"[A-Za-z0-9][A-Za-z0-9/_.\-]*[A-Za-z0-9]|[A-Za-z0-9]", x) if tok.upper() in kn_up_ll), ""))
            hit = (ex[live] != "").mean() if live.any() else 0.0
            if hit > best_[0]:
                best_ = (hit, c, ex)
        if best_[0] >= 0.8:
            nc = f"{best_[1]} (loan no.)"
            t["df"][nc] = best_[2].values
            t["df"] = t["df"][t["df"][nc] != ""].reset_index(drop=True)   # drops the TOTAL and title-block rows
            t["map"]["loan_id"], t["how"]["loan_id"], t["score"]["loan_id"] = nc, "text", round(best_[0], 2)
            t["pii"] = [c for c in t["pii"] if c != best_[1]]
            t["unused"] = [c for c in t["unused"] if c != best_[1]]
            cl_ = best_[1]
            if re.fullmatch(r"col\d+", str(cl_)):   # a column with no header: name it by its place
                k_ = list(t["df"].columns).index(cl_) + 1
                cl_ = {"zh": f"第 {k_} 列", "en": f"column {k_}", "id": f"kolom {k_}"}[L]
            add("confirm", "ar_aging_ids", file=t["name"], col=cl_, pct=f"{100 * best_[0]:.0f}%")
            ar_aging_used = True
            t["ar_ids"] = True
        else:
            tot_ = vals_[live]
            over30 = [c for c in bands_ if not re.search(r"(?i)current|lancar|semasa|not\s*(yet\s*)?due|belum|kasalukuyan|^\s*(0|1)\s*(-|–|to|s/?d|hingga)\s*30\b", str(c))]
            a_ = tot_[over30].sum().sum() / tot_.sum().sum() if len(tot_) and tot_.sum().sum() else float("nan")
            t["skip_ar_aging"] = True
            add("fyi", "ar_aging_by_customer", file=t["name"], n=int(live.sum()), a=f"{100 * a_:.1f}%" if a_ == a_ else "—")
    for t in tables:
        ag = aging_wide(t["df"], t["map"])
        if ag is None:
            continue
        bands, stat, bal = ag
        t["df"]["_aging_band"], t["df"]["_aging_balance"] = stat.values, bal.map(lambda x: "" if pd.isna(x) else f"{x:.2f}").values
        for f in [f for f, c in t["map"].items() if c in bands or norm(c) in ("total", "jumlah", "kabuuan")]:
            t["map"].pop(f); t["how"].pop(f, None)
        t["map"].update(status="_aging_band", outstanding_principal="_aging_balance")
        t["how"].update(status="aging", outstanding_principal="aging")
        t["unused"] = [c for c in t["unused"] if c not in bands and norm(c) not in ("total", "jumlah", "kabuuan")]
        t["aging"] = bands
        d_ = t["sdate"].strftime("%Y-%m-%d") if t["sdate"] is not None else ("data date" if L == "en" else "数据日期")
        if not t.get("ar_ids"):
            add("fyi", "aging_used", file=t["name"], cols=jn(bands), d=d_)
    # a collection sheet that keeps only the balance left after each payment (a passbook or loan card: date, loan number,
    # balance): each payment is the drop in balance from the row before; the first is taken as that loan's usual drop
    for t in tables:
        mp, df_ = t["map"], t["df"]
        if "loan_id" not in mp or "outstanding_principal" not in mp or {"paid_amount", "paid_principal", "paid_interest", "dpd", "status",
                "collectibility", "arrears_months", "due_date", "installment_number", "origination_date", "snapshot_date"} & set(mp) or t.get("aging"):
            continue
        dcand_ = [c for c in df_.columns if c not in mp.values() and c not in t["pii"] and type_ok(df_[c], fdef["payment_date"])
                  and parse_dates(nonblank(df_[c]).head(400))[0].notna().mean() >= 0.9]
        if len(dcand_) != 1:
            continue
        bal_ = parse_numbers(df_[mp["outstanding_principal"]])[0]
        id_ = df_[mp["loan_id"]].fillna("").astype(str).str.strip()
        when_ = parse_dates(df_[dcand_[0]])[0]
        ok_ = id_.ne("") & bal_.notna() & when_.notna()
        w_ = pd.DataFrame({"id": id_[ok_], "b": bal_[ok_], "d": when_[ok_], "r": np.arange(len(df_))[ok_.values]}).sort_values(["id", "d", "r"], kind="stable")
        n_ = w_.groupby("id").size()
        if len(n_) < 20 or n_.median() < 3:
            continue
        step_ = w_.groupby("id")["b"].diff()
        if (step_.dropna() <= 0).mean() < 0.9 or (step_.dropna() < 0).mean() < 0.5:
            continue
        drop_ = (-step_).clip(lower=0)
        usual_ = drop_.where(drop_ > 0).groupby(w_["id"]).transform("median")
        drop_ = drop_.where(step_.notna(), usual_)
        col_ = pd.Series("", index=df_.index)
        col_.iloc[w_["r"].values] = drop_.map(lambda x: "" if pd.isna(x) else f"{x:.2f}").values
        df_["_paid_from_balance"] = col_.values
        # each loan's first row: its balance is kept, so the first payment can be taken from the loan list (below) where it
        # states the installment; a loan with a single row has no usual drop to fall back on
        first_ = pd.Series("", index=df_.index)
        first_.iloc[w_["r"].values] = w_["b"].where(step_.isna()).map(lambda x: "" if pd.isna(x) else f"{x:.2f}").values
        df_["_bal_first"] = first_.values
        bc_ = mp.pop("outstanding_principal"); t["how"].pop("outstanding_principal", None)
        mp["paid_amount"], t["how"]["paid_amount"] = "_paid_from_balance", "balance"
        t["balcol"] = bc_
        add("confirm", "paid_from_balance", file=t["name"], col=bc_, n=f"{len(n_):,}")
    pd_hits = {}
    for t in tables:
        mp = t["map"]
        if "payment_date" in mp or not ({"paid_amount", "paid_principal", "paid_interest"} & set(mp)) or \
                {"due_date", "installment_number", "origination_date"} & set(mp):
            continue
        fd = fdef["payment_date"]
        cand = [c for c in t["df"].columns if c not in mp.values() and c not in t["pii"] and type_ok(t["df"][c], fd)
                and parse_dates(nonblank(t["df"][c]).head(400))[0].notna().mean() >= 0.9]
        if len(cand) > 1:
            cand = [c for c in cand if "date" in canon_tokens(c)] or cand
        if len(cand) == 1:
            mp["payment_date"], t["how"]["payment_date"], t["score"]["payment_date"] = cand[0], "values", 0.9
            t["unused"] = [c for c in t["unused"] if c != cand[0]]
            pd_hits.setdefault((t["name"].split(":")[0], cand[0]), []).append(t["name"])
    for (wb, c_), names in pd_hits.items():
        add("confirm", "paydate_by_values", file=names[0] if len(names) == 1 else T("sheets_same", L, file=wb, n=len(names)), col=c_)
    # many sheets of one workbook with the same header row (one sheet per loan or per month): a short sheet's few values
    # can leave a column unmatched that a longer sheet matches, so every such sheet takes the mapping of the sheet that
    # matched the most fields
    by_hdr = {}
    for t in tables:
        if t.get("book"):
            by_hdr.setdefault((t["book"], tuple(t["df"].columns)), []).append(t)
    for grp in by_hdr.values():
        if len(grp) < 3:
            continue
        best = max(grp, key=lambda x: (len(x["map"]), len(x["df"])))
        for t in grp:
            if t is best or t["map"] == best["map"]:
                continue
            t["map"], t["how"], t["score"] = dict(best["map"]), dict(best["how"]), dict(best["score"])
            t["pii"] = list(best["pii"])
            t["unused"] = [c for c in best["unused"]]
    for t in tables:
        if "loan_id" in t["map"]:
            v_ = nonblank(t["df"][t["map"]["loan_id"]]).astype(str).str.strip()
            sci = v_.str.fullmatch(r"(?i)\d(\.\d+)?e\+\d+").mean() if len(v_) else 0
            if sci > 0.05:
                add("must" if sci > 0.5 else "confirm", "sci_ids", file=t["name"], pct=pct(int(sci * len(v_)), len(v_)))
    known = set()
    for t in tables:
        if "loan_id" in t["map"] and {"origination_date", "origination_amount"} <= set(t["map"]):
            known |= set(t["df"][t["map"]["loan_id"]].str.strip())
    # an internal key instead of the loan number ("parentAccountKey" = the loans file's "encodedKey"): link through it
    lt_ = next((t for t in tables if "loan_id" in t["map"] and {"origination_date", "origination_amount"} <= set(t["map"])), None)
    for t in tables:
        if lt_ is None or t is lt_ or "loan_id" not in t["map"] or not known:
            continue
        c_ = t["map"]["loan_id"]
        v_ = nonblank(t["df"][c_]).astype(str).str.strip()
        if not len(v_) or v_.isin(known).mean() >= 0.5:
            continue
        lid_ = lt_["map"]["loan_id"]
        for k_ in lt_["df"].columns:
            if k_ == lid_ or k_ in lt_["pii"]:
                continue
            kv = lt_["df"][k_].fillna("").astype(str).str.strip()
            ok_ = (kv != "") & (kv.str.lower() != "nan")
            if ok_.sum() == 0 or kv[ok_].duplicated().any():
                continue
            hit = v_.isin(set(kv[ok_])).mean()
            if hit >= 0.9:
                lut = dict(zip(kv[ok_], lt_["df"].loc[ok_, lid_].fillna("").astype(str).str.strip()))
                t["df"][c_] = t["df"][c_].fillna("").astype(str).str.strip().map(lambda x: lut.get(x, x))
                lt_["unused"] = [c for c in lt_.get("unused", []) if c != k_]
                add("confirm", "id_by_key", file=t["name"], col=c_, kcol=k_, lid=lid_, pct=f"{100 * hit:.0f}%")
                break
    kn_norm_, known_up_, card_hits = None, None, {}
    for t in tables:
        t["groups"] = table_groups(t["map"])
        if "loan_id" in t["map"] or not t["groups"] or not known:
            continue
        # one sheet per loan (a loan card): the loan number is in the lines above the header ("No. Perjanjian: KM/2026/0000")
        # or is the sheet's name, written the way Excel allows ("KM-2026-0000" for KM/2026/0000)
        if t.get("sheet") is not None and ({"paid_amount", "paid_principal", "payment_date"} & set(t["map"])):
            if kn_norm_ is None:
                kn_norm_ = {re.sub(r"[^0-9a-z]", "", k.lower()): k for k in known}
                known_up_ = {k.upper(): k for k in known}
            got = next((known_up_[tok.upper()] for cell in t.get("pre", [])
                        for tok in re.findall(r"[A-Za-z0-9][A-Za-z0-9/_.\-]*[A-Za-z0-9]", str(cell)) if tok.upper() in known_up_), None)
            how_ = "block"
            if got is None:
                got = kn_norm_.get(re.sub(r"[^0-9a-z]", "", t["sheet"].lower())); how_ = "sheet"
            if got:
                tot_ = t["df"].iloc[:, :2].astype(str).apply(lambda c: c.str.match(TOTAL_RE)).any(axis=1)
                t["df"] = t["df"][~tot_].reset_index(drop=True)   # the card's JUMLAH / TOTAL line
                t["df"]["_loan_card_no"] = got
                t["map"]["loan_id"], t["how"]["loan_id"], t["score"]["loan_id"] = "_loan_card_no", "card_" + how_, 1.0
                t["groups"] = table_groups(t["map"])
                card_hits.setdefault(t["book"], {"block": 0, "sheet": 0})[how_] += 1
                continue
        best = (0.0, None)
        for c in t["df"].columns:
            if c in t["map"].values() or c in t["pii"]:
                continue
            v = nonblank(t["df"][c]).str.strip()
            if len(v) and v.isin(known).mean() > best[0]:
                best = (v.isin(known).mean(), c)
        if best[0] >= 0.5:
            t["map"]["loan_id"], t["how"]["loan_id"], t["score"]["loan_id"] = best[1], "values", round(best[0], 2)
            t["unused"] = [c for c in t["unused"] if c != best[1]]
            add("confirm", "id_by_values", file=t["name"], col=best[1], pct=f"{100 * best[0]:.0f}%")
            continue
        # the loan number written inside a memo or description ("Payment PN-2025-01511", "OR#100001 / PN-2025-01511")
        kn_up = {k.upper(): k for k in known if k}
        tb = (0.0, None, None)
        for c in t["df"].columns:
            if c in t["map"].values() or c in t["pii"]:
                continue
            v = t["df"][c].fillna("").astype(str)
            if not (v.str.len() > 0).mean():
                continue
            ex = v.map(lambda x: next((kn_up[tok.upper()] for tok in re.findall(r"[A-Za-z0-9][A-Za-z0-9/_.\-]*[A-Za-z0-9]|[A-Za-z0-9]", x)
                                       if tok.upper() in kn_up), ""))
            hit = (ex != "").mean()
            if hit > tb[0]:
                tb = (hit, c, ex)
        if tb[0] >= 0.5:
            nc = f"{tb[1]} (loan no.)"
            t["df"][nc] = tb[2].values
            t["map"]["loan_id"], t["how"]["loan_id"], t["score"]["loan_id"] = nc, "text", round(tb[0], 2)
            t["unused"] = [c for c in t["unused"] if c != tb[1]]
            t["groups"] = table_groups(t["map"])
            add("confirm", "id_from_text", file=t["name"], col=tb[1], pct=f"{100 * tb[0]:.0f}%")
    for bk, hh in card_hits.items():
        add("confirm", "loan_cards", file=bk, n=f"{hh['block'] + hh['sheet']:,}",
            how=T("loan_cards_block" if hh["block"] >= hh["sheet"] else "loan_cards_sheet", L))
    # a loan list with no repayment history in it: an installment amount or a first/last due date ("Ansuran Bulanan",
    # "Amortization", "Tarikh Ansuran Pertama", "Maturity") is kept as a loan-list field (t["llmap"]); when the history is a
    # collections ledger, reconstruct_schedule uses it for each installment's amount and due date. A split principal /
    # interest amount on a loan list is not used. The total to repay over the loan ("Jumlah Perlu Dibayar", "Total Payable")
    # is a loan-list field too: it sizes the installments when there is no installment amount, and on installment rows
    # (a schedule) it is not used. A due date on a loan list with no term column also gives the term (maturity - start).
    for t in tables:
        for f, g in (("paid_to_date", "paid_amount"), ("last_payment_date", "payment_date")):
            if f in t["map"] and ("loans" not in t["groups"] or "repayments" in t["groups"]):   # on payment rows: that row's amount paid / date
                c = t["map"].pop(f); how_ = t["how"].pop(f, None); sc_ = t["score"].pop(f, None)
                if g == "payment_date" and g in t["map"] and "due_date" in t["map"]:
                    # an installment row with both "repaidDate" (set once it is paid in full) and "lastPaidDate": the
                    # last payment date also dates a part payment, so it is the one to use
                    old_ = t["map"].pop(g); t["how"].pop(g, None); t["score"].pop(g, None)
                    if old_ not in t["unused"]:
                        t["unused"].append(old_)
                if g not in t["map"]:
                    t["map"][g], t["how"][g], t["score"][g] = c, how_, sc_
                elif c not in t["map"].values() and c not in t["unused"]:
                    t["unused"].append(c)
        if "total_payable" in t["map"] and "repayments" in t["groups"]:
            t["how"].pop("total_payable", None); t["score"].pop("total_payable", None)
            c = t["map"].pop("total_payable")
            if c not in t["map"].values() and c not in t["unused"]:
                t["unused"].append(c)
        if "loans" in t["groups"] and "repayments" not in t["groups"]:
            for f in [f for f in ("due_date", "due_amount", "due_principal", "due_interest", "total_payable", "paid_to_date",
                                  "last_payment_date") if f in t["map"]]:
                how_ = t["how"].pop(f, None); t["score"].pop(f, None)
                c = t["map"].pop(f)
                if f in ("due_date", "due_amount", "total_payable", "paid_to_date", "last_payment_date"):
                    t.setdefault("llmap", {})[f] = c
                    t.setdefault("llhow", {})[f] = how_
                elif c not in t["map"].values() and c not in t["unused"]:
                    t["unused"].append(c)
    sig_n, sig_first = {}, {}
    for t in tables:   # one workbook, many sheets with the same columns (one per month): say each thing once
        sig = (t["name"].split(":")[0], tuple(t["pii"]), tuple(t["unused"][:15]), bool(t["groups"]),
               tuple(sorted((f, c) for f, c in t["map"].items() if t["how"][f] == "fuzzy")))
        t["_sig"] = sig
        sig_n[sig] = sig_n.get(sig, 0) + 1
        sig_first.setdefault(sig, t["name"])
    for t in tables:
        mapping_json[t["name"]] = {**t["map"], **t.get("llmap", {})}
        if t.get("journal"):   # an accounting journal: name the columns of the file, not the payment rows built from it
            mapping_json[t["name"]] = {f: t["journal"]["src"].get(c, c) for f, c in mapping_json[t["name"]].items()}
        if t.get("balcol"):    # a balance-only sheet: name the balance column, not the payments worked out from it
            mapping_json[t["name"]] = {f: (t["balcol"] if c == "_paid_from_balance" else c) for f, c in mapping_json[t["name"]].items()}
        if sig_first[t["_sig"]] != t["name"]:
            for f, c in (t["map"].items() if t["groups"] else []):
                mapping_rows.append((t["name"], f, t.get("journal", {}).get("src", {}).get(c, t["balcol"] if c == "_paid_from_balance" and t.get("balcol") else c), t["how"][f], fdef[f]["level"] if f in fdef else "optional"))
            continue
        nm = T("sheets_same", L, file=t["_sig"][0], n=sig_n[t["_sig"]]) if sig_n[t["_sig"]] > 1 else t["name"]
        if t["pii"]:
            add("fyi", "pii_dropped", file=nm, cols=jn(t["pii"]))
        if not t["groups"]:
            if not t.get("skip_ar_aging"):
                add("fyi", "table_skipped", file=nm, cols=jn(list(t["df"].columns[:8])))
            continue
        unused_ = [c for c in t["unused"] if not ("loans" in t["groups"] and is_method_col(t["df"][c])) and not ("loans" in t["groups"] and not c.startswith("_") and
                                                  not STAFF_HDR.search(norm(c)) and segment_candidate(t["df"][c]))]
        if unused_:
            add("fyi", "unmapped", file=nm, cols=q(unused_[:15]))
        fz = [(f, c) for f, c in t["map"].items() if t["how"][f] == "fuzzy"] + \
             [(f, c) for f, c in t.get("llmap", {}).items() if t["llhow"].get(f) == "fuzzy"]
        if fz:
            add("confirm", "fuzzy_map", file=nm, pairs=jn([f"{c} → {f}" for f, c in fz]))
        cx = [(f, c) for f, c in t["map"].items() if t["how"][f] == "context"]
        if cx:
            add("fyi", "context_map", file=nm, pairs=jn([f"{c} → {f}" for f, c in cx]))
        cs = [(f, c) for f, c in t["map"].items() if t["how"][f] == "context_sched"]
        if cs:
            add("fyi", "context_sched", file=nm, pairs=jn([f"{c} → {f}" for f, c in cs]))
        cp_ = [(f, c) for f, c in t["map"].items() if t["how"][f] == "context_sched_p"]
        if cp_:
            add("fyi", "context_sched_p", file=nm, pairs=jn([f"{c} → {f}" for f, c in cp_]))
        if t["how"].get("loan_id") == "rekening":
            add("confirm", "rekening_id", file=nm, col=t["map"]["loan_id"])
        for f, c in t["map"].items():
            mapping_rows.append((t["name"], f, t.get("journal", {}).get("src", {}).get(c, t["balcol"] if c == "_paid_from_balance" and t.get("balcol") else c), t["how"][f], fdef[f]["level"] if f in fdef else "optional"))
        for f, c in t.get("llmap", {}).items():
            mapping_rows.append((t["name"], f, c, t["llhow"].get(f) or "alias", "optional"))
    (out / "mapping_used.json").write_text(json.dumps(mapping_json, ensure_ascii=False, indent=2))

    # a savings & loan cooperative ("Nama Anggota", "Jasa", KSP in a file name): its own industry reference
    lender_guess = None
    coop_words = {"anggota", "koperasi", "simpanan", "ksp", "ksu", "kspps", "kopdit"}
    if any(coop_words & set(norm(c).split("_")) for t in tables for c in t["df"].columns) or \
            any(coop_words & set(norm(t["name"]).split("_")) for t in tables):
        lender_guess = "coop"
        notes.append(T("lender_guess_coop", L))
    country_guess = None
    if not a.country:
        country_guess = guess_country(tables)
        if country_guess:
            notes.append(T("country_guess", L, c=country_guess))
            if country_guess == "PH":
                fallback_order = "mdy"
    # ---- combine tables by kind
    loan_f = [f["field"] for f in spec["loans"]]
    rep_f = [f["field"] for f in spec["repayments"]] + ["status"]
    sn_f = [f["field"] for f in spec["monthly_snapshot"]] + ["as_of_date"]
    def take(t, flist):
        d = pd.DataFrame({f: t["df"][t["map"][f]].astype(str).str.strip() for f in flist if f in t["map"]})
        if flist is loan_f:   # extra columns to compare loans by
            for f_, c_ in t.get("llmap", {}).items():
                d["ll_" + f_] = t["df"][c_].astype(str).str.strip()
            for c in t["unused"]:
                if c in t["df"].columns and "_int_method" not in d:
                    v_ = nonblank(t["df"][c]).astype(str).str.strip().str.lower()
                    if is_method_col(t["df"][c]):
                        d["_int_method"] = t["df"][c].astype(str).str.strip().str.lower().str.contains(DECLINING_RE).map(
                            {True: "declining", False: "flat"})
                        d["_int_method_col"] = c
                        continue
                if c in t["df"].columns and not c.startswith("_") and not STAFF_HDR.search(norm(c)) and segment_candidate(t["df"][c]):
                    d["seg:" + c] = t["df"][c].astype(str).str.strip()
        if flist is led_f and "_bal_first" in t["df"].columns and t["map"].get("paid_amount") == "_paid_from_balance":
            d["_bal_first"] = t["df"]["_bal_first"].astype(str).str.strip()
        d["_tbl"] = t["name"]
        d["_sdate"] = t["sdate"]
        return d
    led_f = ["loan_id", "payment_date", "paid_amount", "paid_principal", "paid_interest", "late_fee_paid", "installment_number", "transaction_type", "is_reversed"]
    # one export per branch (or company) with loan numbers that start again in each: the same number means different loans.
    # Seen as: two or more loan lists, each with unique numbers, sharing many numbers; each other table pairs with one
    # loan list by the rest of its file or sheet name ("pinjaman_Bandung.csv" / "angsuran_Bandung.csv"). The numbers
    # are then read as "<that name part>-<number>" in every table.
    KIND_WORDS = {"loan", "loans", "list", "export", "pinjaman", "daftar", "pencairan", "disbursement", "disbursements",
                  "repayment", "repayments", "schedule", "schedules", "angsuran", "jadwal", "pembayaran", "bayar", "payment",
                  "payments", "collection", "collections", "kutipan", "bayaran", "balik", "rekod", "data", "report", "laporan",
                  "csv", "xlsx", "xls", "sheet", "sheet1", "放款", "放款表", "借款", "借款明细", "还款", "还款计划", "还款表", "明细"}
    def name_key(nm):
        toks = [x for x in re.split(r"[\s_\-.:/()（）]+", str(nm).lower()) if x]
        return tuple(x for x in toks if x not in KIND_WORDS and not re.fullmatch(r"\d{4,8}", x))
    lt_ = [t for t in tables if "loans" in t["groups"] and "repayments" not in t["groups"] and "loan_id" in t["map"]]
    if len(lt_) >= 2:
        idsets = [set(t["df"][t["map"]["loan_id"]].astype(str).str.strip()) - {""} for t in lt_]
        uniq = all(not t["df"][t["map"]["loan_id"]].astype(str).str.strip().duplicated().any() for t in lt_)
        shared = len(set.intersection(*idsets)) if len(idsets) == 2 else max(len(a & b) for i, a in enumerate(idsets) for b in idsets[i + 1:])
        keys = [name_key(t["name"]) for t in lt_]
        if uniq and shared >= 0.2 * min(len(x) for x in idsets) and all(keys) and len(set(keys)) == len(keys):
            others = [t for t in tables if t not in lt_ and "loan_id" in t["map"] and t["groups"]]
            pair = {id(t): next((k for k in keys if k == name_key(t["name"])), None) for t in others}
            if others and all(pair.values()):
                for t, k in [(t, keys[i]) for i, t in enumerate(lt_)] + [(t, pair[id(t)]) for t in others]:
                    c_ = t["map"]["loan_id"]
                    v_ = t["df"][c_].astype(str).str.strip()
                    t["df"][c_] = np.where(v_.ne(""), " ".join(k) + "-" + v_, v_)
                add("fyi", "ids_by_file", n=f"{len(lt_)}", shared=f"{shared:,}", ex=" ".join(keys[0]) + "-" + sorted(idsets[0])[0])
    parts = {"loans": [], "repayments": [], "monthly_snapshot": [], "ledger": [], "writeoffs": []}
    # a grouped export: the loan number only on the first row of each loan's block, the rows under it blank (Excel outlines,
    # reports "grouped by loan"): the number is carried down to the rows below it, up to the next number or a total row
    for t in tables:
        if "loan_id" not in t["map"] or not ({"repayments", "ledger", "monthly_snapshot"} & t["groups"]):
            continue
        ic_ = t["map"]["loan_id"]
        v_ = t["df"][ic_].fillna("").astype(str).str.strip()
        blank_ = v_.eq("")
        if blank_.sum() < 20 or blank_.mean() < 0.2 or blank_.iloc[0]:
            continue
        # each loan's number written once (a block per loan), and not a journal or cash book whose rows without a loan number
        # are other money (savings, fees)
        nb_ = v_[~blank_ & ~v_.str.match(TOTAL_RE)]
        if t.get("journal") is not None or nb_.duplicated().mean() > 0.05:
            continue
        other_ = [c for f, c in t["map"].items() if f != "loan_id" and c in t["df"].columns]
        if not other_:
            continue
        data_ = (t["df"].loc[blank_, other_].fillna("").astype(str).apply(lambda x: x.str.strip()) != "").any(axis=1)
        if data_.mean() < 0.8:
            continue
        filled_ = v_.mask(blank_ & data_.reindex(v_.index, fill_value=False)).ffill().fillna("")
        filled_ = filled_.where(~blank_ | data_.reindex(v_.index, fill_value=False), "")
        n_ = int((filled_.ne("") & blank_ & ~filled_.str.match(TOTAL_RE)).sum())
        if n_:
            t["df"][ic_] = filled_.where(~(blank_ & filled_.str.match(TOTAL_RE)), "")
            add("confirm", "filled_down", file=t["name"], col=ic_, n=f"{n_:,}")
    # the same for the payment date on a collector's sheet kept by day: the date only on the first row of each day's block
    for t in tables:
        if "payment_date" not in t["map"] or "loan_id" not in t["map"] or not ({"repayments", "ledger"} & t["groups"]) or t.get("journal") is not None:
            continue
        dc_ = t["map"]["payment_date"]
        v_ = t["df"][dc_].fillna("").astype(str).str.strip()
        blank_ = v_.eq("")
        if blank_.sum() < 20 or blank_.mean() < 0.2 or blank_.iloc[0]:
            continue
        idv_ = t["df"][t["map"]["loan_id"]].fillna("").astype(str).str.strip()
        rows_ = blank_ & idv_.ne("") & ~idv_.str.match(TOTAL_RE)
        if rows_.sum() < 0.8 * blank_.sum():
            continue
        dt_ = parse_dates(v_[~blank_])[0]
        if dt_.isna().mean() > 0.05 or dt_.duplicated().mean() > 0.05 or (dt_.dropna().diff().dropna() >= pd.Timedelta(0)).mean() < 0.95:
            continue       # the dates written must be each day once, in order: a sheet kept by day
        t["df"][dc_] = v_.mask(blank_).ffill().fillna("").where(~blank_ | rows_, "")
        add("confirm", "filled_down_date", file=t["name"], col=dc_, n=f"{int(rows_.sum()):,}")
    for t in tables:
        if "loan_id" not in t["map"]:
            continue
        if "ledger" in t["groups"] and "loans" in t["groups"] and not t["df"][t["map"]["loan_id"]].duplicated().any():
            t["groups"].discard("ledger")      # one row per loan with a last-payment column: a loan list, not a ledger
        if "repayments" in t["groups"] and "loans" not in t["groups"]:
            t["groups"].discard("monthly_snapshot")   # a status column on installment rows is the installment's status
        for g_, fl in (("loans", loan_f), ("repayments", rep_f), ("monthly_snapshot", sn_f), ("ledger", led_f),
                       ("writeoffs", ["loan_id", "writeoff_date", "writeoff_amount"])):
            if g_ in t["groups"]:
                parts[g_].append(take(t, fl))
    raw = {}
    dropped_rows = 0
    for g_, ps in parts.items():
        if not ps:
            raw[g_] = None
            continue
        d = pd.concat(ps, ignore_index=True).fillna("")
        bad = d["loan_id"].eq("") | d["loan_id"].str.match(TOTAL_RE)
        raw[g_] = d[~bad].reset_index(drop=True)
        if g_ == "ledger" and raw[g_]["_tbl"].nunique() > 1:
            raw[g_], ov_ = drop_overlap(raw[g_])
            for (ta_, tb_, n_, d0_, d1_) in ov_:
                add("confirm", "overlap_rows", a=ta_, b=tb_, n=f"{n_:,}", d0=d0_, d1=d1_)
    for t in tables:
        if "loan_id" in t["map"] and t["groups"]:
            v = t["df"][t["map"]["loan_id"]].astype(str).str.strip()
            dropped_rows += int((v.eq("") | v.str.match(TOTAL_RE)).sum())
    if dropped_rows:
        add("fyi", "total_rows", n=f"{dropped_rows:,}")
    combined = any({"loans", "repayments"} <= t["groups"] for t in tables)
    origcol = {}
    for t in tables:
        for f, c in t["map"].items():
            origcol.setdefault(f, c)
        for f, c in t.get("llmap", {}).items():
            origcol.setdefault("ll_" + f, c)

    def missing_msg(level, kind, field, file):
        near = closest_columns(tables, fdef[field])
        nr = T("near", L, cols=q(near)) if near else ""
        add(level, kind, file=file, field=field, zh=fdef[field]["definition_zh"], en=fdef[field]["definition_en"].rstrip("."), near=nr)

    # which path?
    if raw["loans"] is None:
        cand = max(tables, key=lambda t: (t["hint"] == "loans", len(set(t["map"]) & set(loan_f))), default=None)
        if cand is not None:
            for f in ("loan_id", "origination_date", "origination_amount"):
                if f not in cand["map"]:
                    missing_msg("must", "missing_req", f, cand["name"])
        if cand is None or "loan_id" not in cand["map"]:
            add("must", "loans_missing", detail="")
        if raw["repayments"] is None and raw["monthly_snapshot"] is None and raw["ledger"] is None:
            add("must", "no_history")
        return finish(a, out, L, issues, notes, mapping_rows, None, ready=False)
    if raw["repayments"] is not None:
        level = "full"
    elif raw["ledger"] is not None:
        level = "ledger"
    elif raw["monthly_snapshot"] is not None:
        level = "snapshots"
    else:
        level = None
        rcand = [t for t in tables if t["hint"] == "repayments"]
        for t in rcand:
            for f in ("loan_id", "installment_number", "due_date", "payment_date", "paid_principal"):
                if f not in t["map"]:
                    missing_msg("must", "missing_req", f, t["name"])
        add("must", "no_history")
    # no term column but a due date on the loan list: the term may come from it (worked out after the dates are read)
    term_from_due = "loan_term" not in raw["loans"].columns and "ll_due_date" in raw["loans"].columns
    ll_cols = [origcol[k] for k in ("ll_due_amount", "ll_due_date", "ll_total_payable", "ll_paid_to_date", "ll_last_payment_date")
               if k in raw["loans"].columns and k in origcol
               and not (k == "ll_due_date" and term_from_due)]
    if ll_cols and level in ("full", "snapshots"):
        notes.append(T("ll_unused", L, cols=q(ll_cols), what=T("ll_what_full" if level == "full" else "ll_what_snap", L)))
    for f in ("loan_term", "interest_rate"):
        if f == "loan_term" and term_from_due:
            continue
        if f not in raw["loans"].columns:
            if level == "full":
                missing_msg("must", "missing_req", f, tables_label(raw["loans"]["_tbl"], L))
            else:
                add("confirm", "loan_opt_missing", field=f, zh=fdesc(f), why=T("why_rate" if f == "interest_rate" else "why_term", L))
    if level == "full":
        R = raw["repayments"]
        rname = tables_label(R["_tbl"], L)
        due_from = None
        if "due_principal" not in R.columns and "due_amount" in R.columns:
            due_from = "amount"
            add("confirm", "due_split", col=origcol.get("due_amount", "due_amount"))
        paid_from = None
        if "paid_principal" not in R.columns and ("due_principal" in R.columns or due_from):
            if "paid_amount" in R.columns:
                paid_from = "amount"
                add("confirm", "paid_split", col=origcol.get("paid_amount", "paid_amount"))
            elif "status" in R.columns and parse_status(R["status"])[0].eq(99).mean() > 0.05:
                paid_from = "status"
                add("confirm", "paid_status", vals=q(R.loc[parse_status(R["status"])[0].eq(99), "status"].value_counts().head(3).index.tolist()),
                    pd=origcol.get("payment_date", "payment_date"))
        for f in ("due_date", "payment_date") + (() if due_from else ("due_principal",)) + (() if paid_from else ("paid_principal",)):
            if f not in R.columns:
                missing_msg("must", "missing_req", f, rname)
        miss_int = [f for f in (() if due_from else ("due_interest",)) + (() if paid_from else ("paid_interest",)) if f not in R.columns]
        if miss_int:
            add("confirm", "int_missing", f=jn(miss_int))
            for f in miss_int:
                R[f] = "0"
    if any(l == "must" for l, _ in issues):
        return finish(a, out, L, issues, notes, mapping_rows, None, ready=False)

    def col(fk, field):
        return raw[fk][field] if raw[fk] is not None and field in raw[fk].columns else None
    def has(fk, field):
        return raw[fk] is not None and field in raw[fk].columns
    def fld_level(fk, field):
        return next((f["level"] for f in spec.get(fk, []) if f["field"] == field), "optional")

    def dates(fk, field):
        s, fmt, nph, nbad, amb, phv, ex = parse_dates(col(fk, field), a.date_order if a.date_order != "auto" else "auto")
        if amb and a.date_order == "auto" and fallback_order == "mdy":
            s, fmt, nph, nbad, amb, phv, ex = parse_dates(col(fk, field), "mdy")
            amb = True
        n = len(s) - nph
        if nbad:
            ex_vals = col(fk, field)[s.isna() & ~col(fk, field).map(is_placeholder)].drop_duplicates().head(3).tolist()
            add("must" if nbad / max(n, 1) > 0.01 and fld_level(fk, field) == "required" else "confirm",
                "bad_dates", file=fk, field=field, n=f"{nbad:,}", pct=pct(nbad, n))
            issues[-1] = (issues[-1][0], issues[-1][1] + " " + T("num_bad_ex", L, vals=q(ex_vals)))
        if amb:
            add("confirm", "date_ambig", file=fk, field=field, use=("月/日/年" if ex.get("order") == "mdy" else "日/月/年") if L == "zh" else
                ("bulan/hari/tahun" if ex.get("order") == "mdy" else "hari/bulan/tahun") if L == "id" else ex.get("order"))
        if ex.get("mixed_order"):
            add("confirm", "date_order_mixed", file=fk, field=field, use=ex["order"])
        if ex.get("mixed_formats"):
            notes.append(T("date_mixed", L, file=fk, field=field, fmt=fmt))
        else:
            notes.append(T("date_fmt", L, file=fk, field=field, fmt=fmt))
        return s, phv

    unit_info = {}
    hdr_scaled, hdr_scaled_list = set(), []   # (column, factor): one point in section 2 lists them all
    def nums(fk, field, fill=None):
        s, nbad, ids, info = parse_numbers(col(fk, field), NUM_KIND.get(field, "amount"), a.country)
        unit_info[(fk, field)] = info
        if nbad:
            ex_vals = col(fk, field)[s.isna() & col(fk, field).str.strip().ne("")].drop_duplicates().head(3).tolist()
            add("must" if nbad / max(len(s), 1) > 0.01 and fld_level(fk, field) == "required" else "confirm",
                "bad_nums", file=fk, field=field, n=f"{nbad:,}", pct=pct(nbad, len(s)))
            issues[-1] = (issues[-1][0], issues[-1][1] + " " + T("num_bad_ex", L, vals=q(ex_vals)))
        if ids:
            notes.append(T("num_fmt_id", L, file=fk, field=field))
        if info.get("multiplier"):
            notes.append(T("num_mult", L, file=fk, field=field, n=f"{info['multiplier']:,}"))
        hc = origcol.get(field, "")
        if a.amount_scale == 1 and NUM_KIND.get(field, "amount") == "amount" and hc:
            sc = hdr_scale(hc)
            if sc != 1:
                s = s * sc
                key_ = (hc, sc)
                if key_ not in hdr_scaled:
                    hdr_scaled.add(key_)
                    hdr_scaled_list.append(key_)
        return s.fillna(fill) if fill is not None else s

    # ---- loans
    lo = pd.DataFrame({"loan_id": col("loans", "loan_id").astype(str).str.strip()})
    lo["origination_date"], _ = dates("loans", "origination_date")
    lo["origination_amount"] = nums("loans", "origination_amount") * a.amount_scale
    lo["loan_term_original"] = nums("loans", "loan_term") if has("loans", "loan_term") else np.nan
    lo["_tu_val"] = col("loans", "loan_term").map(term_unit_of).values if has("loans", "loan_term") else None
    lo["rate_raw"] = nums("loans", "interest_rate") if has("loans", "interest_rate") else np.nan
    for opt in ("fee_amount", "previous_loan_count"):
        lo[opt] = nums("loans", opt) if has("loans", opt) else np.nan
    # "pinjaman_ke", "loan_cycle", Fineract's loan_counter: the loan's number for the borrower (1 = first loan), not the
    # count of earlier loans. A column that starts at 1 with no 0 is read that way (a book with no new customer at all is
    # far less likely than a 1-based counter).
    plc = lo["previous_loan_count"]
    if plc.notna().any() and plc.min() == 1 and not (plc == 0).any():
        lo["previous_loan_count"] = plc - 1
        notes.append(T("cycle_from_1", L, col=origcol.get("previous_loan_count", "previous_loan_count"),
                       new=pct(int((plc == 1).sum()), int(plc.notna().sum()))))
    # the loan list's installment amount and first/last due date: read quietly (only a problem with them is reported),
    # under the lender's own header name
    for f_, dst in (("ll_due_amount", "ll_inst"), ("ll_due_date", "ll_due"), ("ll_total_payable", "ll_total"),
                    ("ll_paid_to_date", "ll_paid"), ("ll_last_payment_date", "ll_lastpay")):
        if not has("loans", f_):
            lo[dst] = pd.NaT if dst in ("ll_due", "ll_lastpay") else np.nan
            continue
        n0, i0 = len(notes), len(issues)
        lo[dst] = dates("loans", f_)[0] if dst in ("ll_due", "ll_lastpay") else nums("loans", f_) * a.amount_scale
        del notes[n0:]
        hc_ = origcol.get(f_, f_)
        issues[i0:] = [(lv, tx.replace(f_, hc_)) for lv, tx in issues[i0:]]
    for opt in ("product", "channel", "risk_grade", "customer_type", "customer_id", "currency", "term_unit", "rate_unit"):
        lo[opt] = col("loans", opt).astype(str).str.strip() if has("loans", opt) else ""
    seg_cols = [c for c in raw["loans"].columns if c.startswith("seg:") and raw["loans"][c].fillna("").ne("").mean() >= 0.8][:3]
    for c in seg_cols:
        lo[c] = raw["loans"][c].fillna("").values
    if seg_cols:
        notes.append(T("seg_cols", L, cols=q([c[4:] for c in seg_cols])))
    lo["freq"] = col("loans", "payment_frequency").map(parse_frequency) if has("loans", "payment_frequency") else None
    freq_src = origcol.get("payment_frequency", "payment_frequency")
    if lo["freq"].isna().all() and has("loans", "product"):
        pf = col("loans", "product").map(parse_frequency)
        if pf.notna().mean() >= 0.8:      # "Uri ng Loan: Lingguhan / Buwanan": the product names the repayment frequency
            lo["freq"] = pf.values
            freq_src = origcol.get("product", "product")
    if lo["freq"].notna().any():
        fc = lo["freq"].value_counts(normalize=True)
        notes.append(T("freq_col", L, col=freq_src,
                       freq=jn([f"{FREQ_ZH.get(k, k) if L == 'zh' else k} {v:.0%}" for k, v in fc.head(3).items()])))
    lo["writeoff_date"] = dates("loans", "writeoff_date")[0] if has("loans", "writeoff_date") else pd.NaT
    lo["writeoff_amount"] = nums("loans", "writeoff_amount") * a.amount_scale if has("loans", "writeoff_amount") else np.nan
    lo["parent_loan_id"] = col("loans", "parent_loan_id").astype(str).str.strip() if has("loans", "parent_loan_id") else ""
    if raw.get("writeoffs") is not None:
        # a write-off register apart from the loan list: its dates and amounts go onto the loans it names
        W = "writeoffs"
        wr = pd.DataFrame({"loan_id": col(W, "loan_id").astype(str).str.strip()})
        wr["writeoff_date"] = dates(W, "writeoff_date")[0] if has(W, "writeoff_date") else pd.NaT
        wr["writeoff_amount"] = nums(W, "writeoff_amount") * a.amount_scale if has(W, "writeoff_amount") else np.nan
        wr = wr.drop_duplicates("loan_id", keep="last").set_index("loan_id")
        for c_ in ("writeoff_date", "writeoff_amount"):
            lo[c_] = lo[c_].where(lo[c_].notna(), lo["loan_id"].map(wr[c_]))
        n_in = int(wr.index.isin(set(lo["loan_id"])).sum())
        add("fyi", "wo_register", file=tables_label(raw[W]["_tbl"].unique(), L), n=f"{n_in:,}",
            out=(T("wo_register_out", L, m=f"{len(wr) - n_in:,}") if len(wr) > n_in else ""))
    for c_ in ("writeoff_date", "writeoff_amount"):   # the same loan in the loan list and in a write-off sheet: keep the write-off
        lo[c_] = lo.groupby("loan_id")[c_].transform("first")
    lo["application_date"] = dates("loans", "application_date")[0] if has("loans", "application_date") else pd.NaT
    lo["_tbl"] = raw["loans"]["_tbl"].values
    lo["int_method"] = raw["loans"]["_int_method"].replace("", "flat").values if "_int_method" in raw["loans"] else "flat"
    int_method_col = next((v for v in raw["loans"].get("_int_method_col", pd.Series(dtype=str)) if v), None)
    # disbursement dates that can't be right (typos like 2062 for 2026, or 1900 from an empty Excel date): left out, said once
    today_ = pd.Timestamp.today().normalize()
    badd_ = lo["origination_date"].notna() & ((lo["origination_date"] > today_ + pd.Timedelta(days=31)) | (lo["origination_date"] < pd.Timestamp("1990-01-01")))
    if badd_.any():
        ex_ = list(dict.fromkeys(lo.loc[badd_, "origination_date"].dt.strftime("%Y-%m-%d")))[:3]
        add("confirm", "bad_orig_dates", n=f"{int(badd_.sum()):,}", ex=jn(ex_))
        lo = lo[~badd_].reset_index(drop=True)
    # duplicates: the same loan repeated (several sheets, one row per installment) is fine if it agrees
    dmask = lo["loan_id"].duplicated(keep=False)
    if dmask.any():
        keyed = lo.loc[dmask, ["loan_id", "origination_date", "origination_amount"]].copy()
        keyed["origination_amount"] = keyed["origination_amount"].round(0)
        conflict = keyed.drop_duplicates().duplicated("loan_id").sum()
        if conflict:
            add("must", "dup_key", file="loans", n=f"{conflict:,}", what="loan_id")
        elif not combined:
            add("fyi", "dup_same", n=f"{int(lo['loan_id'].duplicated().sum()):,}")
    loans_in = int(lo["loan_id"].nunique())
    amt_u_ = lo.drop_duplicates("loan_id")["origination_amount"]
    bad_amt = int((amt_u_ <= 0).sum())
    if bad_amt:
        add("confirm", "nonpos_amt", n=f"{bad_amt:,}")
    if int(amt_u_.isna().sum()):
        add("confirm", "noamt_loans", n=f"{int(amt_u_.isna().sum()):,}")
    nodate_ = lo["origination_date"].isna() & (lo["origination_amount"] > 0)
    nodate_ids = set(lo.loc[nodate_, "loan_id"]) - set(lo.loc[~nodate_, "loan_id"])
    if nodate_ids:
        # applications that were never disbursed (pending, rejected, withdrawn) sit in many loan lists with no disbursement date
        vals_ = []
        for fk_ in ("loans", "monthly_snapshot"):
            if has(fk_, "status") and has(fk_, "loan_id") and not vals_:
                sv_ = pd.DataFrame({"id": col(fk_, "loan_id").astype(str).str.strip(), "st": col(fk_, "status").fillna("").astype(str).str.strip()})
                sv_ = sv_[sv_["id"].isin(nodate_ids) & (sv_["st"] != "")]
                vals_ = sv_["st"].value_counts().head(3).index.tolist()
        add("fyi", "no_orig_date", n=f"{len(nodate_ids):,}", col=origcol.get("origination_date", "origination_date"),
            vals=(T("no_orig_vals", L, vals=q(vals_)) if vals_ else ""))
    lo = lo[(lo["origination_amount"] > 0) & lo["origination_date"].notna()].drop_duplicates("loan_id").reset_index(drop=True)

    rp = pd.DataFrame(columns=["loan_id", "installment_number", "due_date", "due_principal", "due_interest", "payment_date",
                               "paid_principal", "paid_interest", "origination_date", "pay_ok"])
    sn = None
    led = None
    # a payments table next to a schedule (Fineract: m_loan_repayment_schedule + m_loan_transaction) dates the installments
    # the schedule shows as partly paid but leaves undated
    if level == "ledger" or (level == "full" and raw["ledger"] is not None):
        G = "ledger"
        led = pd.DataFrame({"loan_id": col(G, "loan_id").astype(str).str.strip()})
        led["payment_date"], _ = dates(G, "payment_date")
        amt = nums(G, "paid_amount") if has(G, "paid_amount") else pd.Series(np.nan, index=led.index)
        pi = sum(nums(G, f, 0.0) for f in ("paid_principal", "paid_interest") if has(G, f))
        if has(G, "paid_principal") and (has(G, "paid_interest") or not has(G, "paid_amount")):
            # principal and interest split; or principal alone (the loan account's own ledger), where an installment is
            # settled once its principal is in
            led["pp_"] = nums(G, "paid_principal", 0.0) * a.amount_scale
            led["pi_"] = nums(G, "paid_interest", 0.0) * a.amount_scale if has(G, "paid_interest") else 0.0
            amt = pd.Series(np.nan, index=led.index)      # the split is better than a total that may hold penalties
        if has(G, "late_fee_paid") and has(G, "paid_amount") and "pp_" not in led:
            fee = nums(G, "late_fee_paid", 0.0)
            withfee = fee > 0
            if withfee.sum() >= 10:
                # does the amount include the late charge? compare with the loan's usual (most common) payment
                tmp = pd.DataFrame({"loan_id": led["loan_id"], "amt": amt.round(2), "net": (amt - fee).round(2), "f": withfee})
                usual = tmp[~tmp["f"]].groupby("loan_id")["amt"].agg(lambda x: x.mode().iloc[0] if len(x.mode()) else np.nan)
                w = tmp[tmp["f"]].assign(u=lambda d: d["loan_id"].map(usual)).dropna(subset=["u"])
                if len(w) >= 10:
                    net_hit = ((w["net"] - w["u"]).abs() <= 0.002 * w["u"] + 0.01).mean()
                    gross_hit = ((w["amt"] - w["u"]).abs() <= 0.002 * w["u"] + 0.01).mean()
                    if net_hit >= 0.5 and net_hit > gross_hit:
                        amt = amt - fee
                        add("fyi", "fee_in_amount", col=origcol.get("paid_amount", "paid_amount"),
                            fee=origcol.get("late_fee_paid", "late_fee_paid"), pct=f"{net_hit:.0%}")
        led["amount"] = amt.fillna(pi if not isinstance(pi, int) else 0.0) * a.amount_scale
        if "_bal_first" in raw[G].columns:
            # a balance-only sheet's first row of each loan: the payment is the loan list's installment, or the total to
            # repay less the balance left; else (no loan list amount) the loan's usual drop stays
            b1_ = parse_numbers(raw[G]["_bal_first"].fillna(""))[0] * a.amount_scale
            lu_ = lo.drop_duplicates("loan_id").set_index("loan_id")
            inst_ = led["loan_id"].map(lu_["ll_inst"]) if "ll_inst" in lu_ else pd.Series(np.nan, index=led.index)
            tot_ = led["loan_id"].map(lu_["ll_total"]) - b1_ if "ll_total" in lu_ else pd.Series(np.nan, index=led.index)
            fill_ = inst_.where(inst_ > 0, tot_.where(tot_ > 0))
            one_ = b1_.notna() & (amt.isna() | fill_.notna())
            led.loc[one_ & fill_.notna(), "amount"] = fill_[one_ & fill_.notna()]
            amt = amt.where(~(one_ & fill_.notna()), 0.0)
        # a blank or unreadable amount is not a reversal: kept apart from the zero-or-negative count
        led["_noamt"] = (amt.isna() & (pd.Series(True, index=led.index) if isinstance(pi, int) else pi.isna())).values
        # collections all written as negative numbers (money out of the loan account, as some ledgers sign them): read as payments
        nz_ = led["amount"][led["amount"].fillna(0) != 0]
        if len(nz_) >= 20 and (nz_ < 0).mean() >= 0.95:
            led["amount"] = -led["amount"]
            for c_ in ("pp_", "pi_"):
                if c_ in led:
                    led[c_] = -led[c_]
            add("confirm", "neg_flipped", col=origcol.get("paid_amount", "paid_amount"), n=f"{int((nz_ < 0).sum()):,}")
        # a reversed / voided flag (Apache Fineract m_loan_transaction.is_reversed): the original row stays in the table
        # with the flag set and no negative row is added, so flagged rows are left out
        rv_ = pd.Series(False, index=led.index)
        if has(G, "is_reversed"):
            fl_ = col(G, "is_reversed").fillna("").astype(str).str.strip().str.lower()
            rv_ = fl_.isin(TRUE_FLAGS)
            if rv_.all():
                rv_[:] = False
            elif rv_.any():
                add("fyi", "reversed_rows", col=origcol.get("is_reversed", "is_reversed"), n=f"{int(rv_.sum()):,}")
        if has(G, "transaction_type"):
            # a ledger of every transaction (core-banking exports): count repayments, net reversals, drop the rest
            tt_raw = col(G, "transaction_type").fillna("").astype(str).str.strip()
            if norm(origcol.get("transaction_type", "")).endswith("enum") and tt_raw[tt_raw != ""].str.fullmatch(r"\d+").all():
                # Apache Fineract / Mifos X stores the type as a code (m_loan_transaction.transaction_type_enum)
                tt_raw = tt_raw.map(lambda v: f"{v} {FINERACT_TX[v]}" if v in FINERACT_TX else v)
            tt = tt_raw.str.lower().str.replace(r"[_\-./]+", " ", regex=True)
            rev_ = tt.str.contains(r"adjust|revers|refund|cancel|void|batal|koreksi|correction|pembatalan")
            pay_ = tt.str.contains(r"repay|payment|collect|receipt|pembayaran|bayar|angsuran|setoran|ansuran|bayaran|hulog|bayad|pelunasan") & \
                ~rev_ & ~tt.str.contains(r"disburs|applied|accru|charge|posting|write ?off|pencairan|cair")
            pay_, rev_ = pay_ & ~rv_, rev_ & ~rv_
            other_ = ~pay_ & ~rev_ & (tt != "") & ~rv_
            if pay_.mean() >= 0.2 and other_.any():
                for c_ in ("amount", "pp_", "pi_"):
                    if c_ in led:
                        led.loc[rev_, c_] = -led.loc[rev_, c_].abs()
                types_ = ("、" if L == "zh" else ", ").join(f"{k} {v:,}" for k, v in tt_raw[(tt_raw != "") & ~rv_].value_counts().head(6).items())
                add("confirm", "tx_types", file=tables_label(raw[G]["_tbl"], L) if "_tbl" in raw[G].columns else G,
                    col=origcol.get("transaction_type", "transaction_type"), types=types_, kept=f"{int(pay_.sum()):,}",
                    n=f"{int(other_.sum()):,}", m=f"{int(rev_.sum()):,}")
                led = led[pay_ | rev_]
        led = led[~rv_.reindex(led.index, fill_value=False)]
        if has(G, "installment_number"):
            led["inst_"] = parse_numbers(col(G, "installment_number"), "count")[0]
        led = led[led["payment_date"].notna()]
    if level == "full":
        # ---- repayments
        R = "repayments"
        rp = pd.DataFrame({"loan_id": col(R, "loan_id").astype(str).str.strip()})
        rp["due_date"], _ = dates(R, "due_date")
        if has(R, "installment_number"):
            rp["installment_number"] = nums(R, "installment_number")
        else:
            rp["installment_number"] = rp.groupby("loan_id")["due_date"].rank(method="first")
            notes.append(T("inst_derived", L))
        if due_from:
            tot_due = nums(R, "due_amount", 0.0) * a.amount_scale
            nper = rp.groupby("loan_id")["loan_id"].transform("size")
            amt_ = rp["loan_id"].map(lo.drop_duplicates("loan_id").set_index("loan_id")["origination_amount"])
            rp["due_principal"] = (amt_ / nper).fillna(0.0).round(2)
            rp["due_interest"] = (tot_due - rp["due_principal"]).clip(lower=0).round(2)
        else:
            rp["due_principal"] = nums(R, "due_principal", 0.0) * a.amount_scale
            rp["due_interest"] = nums(R, "due_interest", 0.0) * a.amount_scale
        rp["payment_date"], ph_vals = dates(R, "payment_date")
        rp["_cancel"] = col(R, "status").fillna("").astype(str).str.contains(REPLACED_RE) if has(R, "status") else False
        # one installment paid in several rows (same loan and installment, the same amounts due, one row per part payment):
        # the parts are added up, and the installment counts as paid on the date the parts reach what was due
        k_ = ["loan_id", "installment_number"]
        split_pay = 0
        if rp.duplicated(k_).any():
            if paid_from == "amount":
                rp["_tot"] = nums(R, "paid_amount", 0.0).values * a.amount_scale
                rp["_pi"] = (nums(R, "paid_interest", 0.0).values * a.amount_scale) if has(R, "paid_interest") else np.nan
            elif paid_from != "status":
                rp["_pp"] = nums(R, "paid_principal", 0.0).values * a.amount_scale
                rp["_pi"] = nums(R, "paid_interest", 0.0).values * a.amount_scale
            d_ = rp[rp.duplicated(k_, keep=False)]
            same_due = d_.groupby(k_)[["due_principal", "due_interest"]].nunique().le(1).all(axis=1)
            many_dates = d_.groupby(k_)["payment_date"].nunique().ge(2)
            paid_d = d_["_tot"] if paid_from == "amount" else (d_["_pp"] + d_["_pi"] if "_pp" in d_ else pd.Series(0.0, index=d_.index))
            reversed_ = (paid_d < 0).groupby([d_[c] for c in k_]).any()     # a payment reversed (bounced, cancelled) and maybe paid again
            ok_keys = same_due & (many_dates | reversed_)
            if paid_from != "status" and ok_keys.any() and ok_keys.mean() >= 0.8:
                rp["_row"] = np.arange(len(rp))
                gk = rp.set_index(k_).index.isin(ok_keys[ok_keys].index)
                one, many = rp[~gk], rp[gk].sort_values(k_ + ["payment_date"])
                due_tot = many["due_principal"] + many["due_interest"]
                paid_ = many["_tot"] if paid_from == "amount" else many["_pp"] + many["_pi"]
                cum = paid_.groupby([many[c] for c in k_]).cumsum()
                # paid on the day the parts reach what was due and stay there (a reversal after it reopens the installment)
                ok_ = cum >= 0.99 * due_tot - 1
                grp_ = [many[c] for c in k_]
                last_ok = ok_.groupby(grp_).transform("last")
                run_start = ok_ & ~ok_.groupby(grp_).shift(1, fill_value=False)
                reach = many.loc[run_start & last_ok].groupby(k_)["payment_date"].max()
                agg = many.groupby(k_, as_index=False).agg(due_date=("due_date", "first"), due_principal=("due_principal", "first"),
                                                          due_interest=("due_interest", "first"), payment_date=("payment_date", "max"),
                                                          _row=("_row", "first"), _cancel=("_cancel", "max"),
                                                          **{c: (c, "sum") for c in ("_tot", "_pi", "_pp") if c in many})
                agg["payment_date"] = agg.set_index(k_).index.map(reach).where(agg.set_index(k_).index.isin(reach.index), agg["payment_date"].values)
                agg["payment_date"] = pd.to_datetime(agg["payment_date"])
                split_pay = int(len(many) - len(agg))
                rp = pd.concat([one, agg], ignore_index=True).sort_values("_row").reset_index(drop=True)
                rk_ = set(reversed_[reversed_].index) & set(ok_keys[ok_keys].index)
                n_rev = len(rk_)
                many_key = pd.MultiIndex.from_frame(many[k_])
                n_rows_split = int((~many_key.isin(list(rk_))).sum()) if rk_ else len(many)
                if len(agg) - n_rev:
                    add("fyi", "split_pay", file=R, n=f"{len(agg) - n_rev:,}", rows=f"{n_rows_split:,}")
                if n_rev:
                    add("fyi", "reversed_pay", file=R, n=f"{n_rev:,}")
        if paid_from == "amount":
            tot = rp["_tot"] if "_tot" in rp else nums(R, "paid_amount", 0.0) * a.amount_scale
            pint = (rp["_pi"] if "_pi" in rp else nums(R, "paid_interest", 0.0) * a.amount_scale) if has(R, "paid_interest") else np.minimum(tot, rp["due_interest"])
            rp["paid_interest"] = pint
            rp["paid_principal"] = np.minimum((tot - pint).clip(lower=0), rp["due_principal"])
            near = rp["paid_principal"] >= rp["due_principal"] * 0.99 - 1     # rounding of the borrower's installment
            rp.loc[near & (tot > 0), "paid_principal"] = rp.loc[near & (tot > 0), "due_principal"]
            # paid before it fell due and covering the principal: an early payoff with the unearned interest waived
            early = (rp["payment_date"] <= rp["due_date"]) & (tot >= rp["due_principal"] * 0.99 - 1) & (rp["paid_principal"] < rp["due_principal"]) \
                if not has(R, "paid_interest") else pd.Series(False, index=rp.index)
            rp.loc[early, "paid_principal"] = rp.loc[early, "due_principal"]
            rp.loc[early, "paid_interest"] = (tot[early] - rp.loc[early, "due_principal"]).clip(lower=0)
        elif paid_from == "status":
            full = parse_status(col(R, "status"))[0].eq(99).values
            rp["paid_principal"] = np.where(full, rp["due_principal"], 0.0)
            rp["paid_interest"] = np.where(full, rp["due_interest"], 0.0)
        else:
            rp["paid_principal"] = rp["_pp"] if "_pp" in rp else nums(R, "paid_principal", 0.0) * a.amount_scale
            rp["paid_interest"] = rp["_pi"] if "_pi" in rp else nums(R, "paid_interest", 0.0) * a.amount_scale
        rp = rp.drop(columns=[c for c in ("_tot", "_pi", "_pp", "_row") if c in rp])
        ph_vals = [v for v in ph_vals if v]
        if ph_vals:
            notes.append(T("unpaid_marker", L, vals=", ".join(repr(v) for v in ph_vals)))
        dupr = rp.duplicated(["loan_id", "installment_number"]).sum()
        if dupr:
            full_dup = rp.duplicated().sum()
            if dupr > full_dup:
                add("must", "dup_key", file=R, n=f"{dupr - full_dup:,}", what="(loan_id, installment_number)")
        rp = rp.drop_duplicates(["loan_id", "installment_number"])
    if raw["monthly_snapshot"] is not None:
        S = "monthly_snapshot"
        sn = pd.DataFrame({"loan_id": col(S, "loan_id").astype(str).str.strip()})
        sd = dates(S, "snapshot_date")[0] if has(S, "snapshot_date") else pd.Series(pd.NaT, index=sn.index)
        how_sd = "snap_dates_col" if has(S, "snapshot_date") else None
        if has(S, "as_of_date") and sd.isna().any():
            sd = sd.fillna(parse_dates(col(S, "as_of_date"), a.date_order)[0]); how_sd = how_sd or "snap_dates_col"
        sname = pd.to_datetime(raw[S]["_sdate"], errors="coerce")
        if sd.isna().any() and sname.notna().any():
            sd = sd.fillna(sname); how_sd = how_sd or "snap_dates_sheet"
        sn["snapshot_date"] = sd
        sn["_how"] = how_sd or "snap_dates_asof"
        sn["_rs"] = col(S, "status").fillna("").astype(str).str.contains(RESTRUCT_RE).values if has(S, "status") else False   # "restructured": a label, not how late
        sn["dpd"] = nums(S, "dpd") if has(S, "dpd") else np.nan
        if not has(S, "dpd") and has(S, "arrears_months"):
            am = nums(S, "arrears_months")
            sn["dpd"] = np.where(am > 0, am * 30 - 15, np.where(am.notna(), 0, np.nan))
            add("confirm", "arrears_months", col=origcol.get("arrears_months", "arrears_months"))
        sb = pd.Series(np.nan, index=sn.index); wo = pd.Series(False, index=sn.index)
        hist_ = raw["repayments"] is not None or raw["ledger"] is not None
        # one loan list, no repayment detail, but the total paid so far ("Paid"): where the status gives no days late
        # ("Open", "Active", "Past Due"), the days late are estimated from it below
        est_ = not hist_ and not has(S, "dpd") and "ll_paid" in lo.columns and lo["ll_paid"].notna().mean() >= 0.8 \
            and not has(S, "snapshot_date") and sname.nunique() <= 1
        est_need = pd.Series(False, index=sn.index)
        n_unk = 0
        for f_, kn in (("status", False), ("collectibility", True)):
            if not has(S, f_):
                continue
            b_, w_, u_, blank_ = parse_status(col(S, f_), a.kol_scheme, kol_numbers=kn)
            unrec = b_.isna() & ~blank_ & ~col(S, f_).str.contains(CANCEL_RE, na=False)
            if unrec.any() and not has(S, "dpd") and not (est_ and ar_aging_used):   # the aging report gives these loans' days late
                vals_ = col(S, f_)[unrec].value_counts().head(5).index.tolist()
                # with repayment records the status column is only a cross-check: words like "Open" (active, no days) don't stop the run
                add("confirm" if (unrec.mean() < 0.2 or hist_ or est_) else "must",
                    "status_unrec_hist" if hist_ else "status_unrec_est" if est_ else "status_unrec",
                    file=tables_label(raw[S]["_tbl"], L), n=f"{int(unrec.sum()):,}", pct=pct(int(unrec.sum()), len(b_)), vals=q(vals_))
            if not has(S, "dpd") and (kn or col(S, f_).str.contains(r"(?i)\bkol|lancar|macet|diragukan|perhatian").mean() > 0.3):
                add("confirm", "status_scheme", scheme=a.kol_scheme, table=kol_text(a.kol_scheme, L))
            sb = sb.fillna(b_); wo = wo | w_
            if est_:
                est_need |= (unrec | u_ | (blank_ & b_.isna())).values
            else:
                n_unk += int((u_ & sn["dpd"].isna()).sum())
        if n_unk:
            add("confirm", "status_unknown_days", n=f"{n_unk:,}")
        sn["bucket"] = np.where(sn["dpd"].notna(), bucket_of(sn["dpd"].fillna(0).values), sb)
        sn.loc[sb.eq(99) & sn["dpd"].fillna(0).eq(0), "bucket"] = 99
        if has(S, "is_written_off"):
            fw = col(S, "is_written_off").str.strip().str.lower()
            wo = wo | fw.isin(FLAG_TRUE) | parse_status(fw)[1]
        sn["wo"] = wo
        sn.loc[sn["wo"], "bucket"] = 7
        sn["_est"] = est_need.values & ~sn["wo"].values & ~sn["bucket"].eq(99).values
        sn["bal"] = nums(S, "outstanding_principal") * a.amount_scale if has(S, "outstanding_principal") else np.nan
        sn["int_paid"] = nums(S, "paid_interest_month") * a.amount_scale if has(S, "paid_interest_month") else np.nan
        if has(S, "status"):   # cancelled / rejected / void loans were never really lent: leave them out
            canc = col(S, "status").str.contains(CANCEL_RE, na=False)
            cids = set(sn.loc[canc.values, "loan_id"])
            if cids:
                add("fyi", "cancelled", n=f"{len(cids):,}", vals=q(col(S, "status")[canc].value_counts().head(3).index.tolist()))
                sn = sn[~sn["loan_id"].isin(cids)]
                lo = lo[~lo["loan_id"].isin(cids)].reset_index(drop=True)
        unrec_ids = set(sn.loc[sn["bucket"].isna() & sn["dpd"].isna() & ~sn["_est"], "loan_id"])
        sn = sn[~sn["loan_id"].isin(unrec_ids)]
        if unrec_ids and not hist_:   # with repayment records the loans stay; only their status rows leave the cross-check
            lo = lo[~lo["loan_id"].isin(unrec_ids)].reset_index(drop=True)
        # the same loan in two status tables (a loan list saying "Open" and an aging report with its band): where one row
        # gives the days late, the estimate from the other is not needed. An estimate only arises with one status date, so
        # the loan number is the key. A receivables aging read by loan number lists every open balance: a loan it leaves out
        # has none, so no loan needs the estimate then.
        if sn["_est"].any():
            known_ = set(sn.loc[~sn["_est"] & sn["bucket"].notna(), "loan_id"])
            drop_ = sn["_est"] if ar_aging_used else (sn["_est"] & sn["loan_id"].isin(known_))
            if drop_.any():
                sn = sn[~drop_]
        if lo.empty:
            add("must", "no_loans_left", why="status not recognised" if L == "en" else "状态认不出来")
            return finish(a, out, L, issues, notes, mapping_rows, None, ready=False)

    # ---- as-of date
    asof_guessed = False
    if a.as_of:
        as_of, how = pd.Timestamp(a.as_of), ("--as-of" if L == "en" else "命令行指定")
    elif level == "full" and has("repayments", "as_of_date"):
        s, *_ = parse_dates(col("repayments", "as_of_date"), a.date_order)
        as_of, how = s.mode().iloc[0], ("as_of_date column" if L == "en" else "取自数据截止日字段")
    elif level == "snapshots" and sn["snapshot_date"].notna().any():
        as_of, how = sn["snapshot_date"].max(), ("latest status date" if L == "en" else "取最新的状态日期")
    else:
        cands = [lo["origination_date"].max()] + ([rp["payment_date"].max()] if level == "full" else []) + \
                ([led["payment_date"].max()] if level == "ledger" else []) + \
                ([lo["ll_lastpay"].max()] if level == "snapshots" and sn["_est"].any() and lo["ll_lastpay"].notna().any() else [])
        as_of = max(c for c in cands if pd.notna(c) and c <= pd.Timestamp.today().normalize() + pd.Timedelta(days=31))
        how = "latest date in the data" if L == "en" else "取数据里最晚的日期"
        asof_guessed = True
        add("confirm", "asof_guess")
    if level == "snapshots":
        sn["snapshot_date"] = sn["snapshot_date"].fillna(as_of)
        sn["ord"] = mord(sn["snapshot_date"]).astype("int64")
        last_ord = int(sn["ord"].max())
        nmon = sn["ord"].nunique()
        if nmon == 1:
            level = "status_only"
        notes.append(T("snap_dates", L, how=T(sn["_how"].iloc[0], L)))
    else:
        ao = as_of.to_period("M")
        last_ord = int(ao.ordinal) if as_of == ao.to_timestamp(how="end").normalize() else int(ao.ordinal) - 1
    notes.insert(0, T("asof", L, d=as_of.strftime("%Y-%m-%d"), how=how, e=month_end([last_ord])[0].strftime("%Y-%m-%d")))

    for frame, nm in ((rp, "repayments"), (led, "ledger"), (sn, "monthly_snapshot")):
        if frame is not None and len(frame):
            mp_, how_ = align_ids(lo["loan_id"], frame["loan_id"])
            if mp_:
                frame["loan_id"] = frame["loan_id"].map(lambda x: mp_.get(x, x))
                k_, v_ = next(iter(mp_.items()))
                r_ = k_.replace(v_, "", 1) if v_ in k_ else ""
                if re.search(r"[^\W\d_]{2}", r_):   # words around the loan number (a borrower's name): not copied into the report
                    k_ = (v_ + " …") if k_.startswith(v_) else ("… " + v_) if k_.endswith(v_) else ("… " + v_ + " …")
                    how_ = "other text next to the loan number"
                add("confirm", "ids_aligned", file=nm, n=f"{len(mp_):,}", how=ID_HOW.get(L, {}).get(how_, how_),
                    ex=f"{k_} → {v_}")
    if level == "full":
        # ---- a restructured / rescheduled loan booked under a new number that names the old one: counted with the old loan
        # (its vintage and amount; the new installments follow on), not as a new disbursement. The old loan's installments
        # not paid by the day the new loan starts were replaced by it: they stay overdue until that day, then end.
        par = lo.set_index("loan_id")["parent_loan_id"]
        par = par[par.ne("") & par.ne("nan") & par.isin(set(lo["loan_id"])) & (par.values != par.index.values)]
        par = par[~par.index.duplicated()]
        close_at = pd.Series(dtype="datetime64[ns]")
        if len(par):
            root = {}
            for c_ in par.index:
                r_, seen_ = c_, set()
                while r_ in par.index and r_ not in seen_:
                    seen_.add(r_); r_ = par[r_]
                root[c_] = r_
            odate = lo.drop_duplicates("loan_id").set_index("loan_id")["origination_date"]
            close_at = pd.Series({c_: odate[c_] for c_ in par.index}).groupby(par).min()   # old loan -> day its replacement starts
            tol_ = 0.01
            oc = rp["loan_id"].map(close_at)
            done_ = rp["payment_date"].notna() & (rp["payment_date"] <= oc) & (rp["paid_principal"] >= rp["due_principal"] - tol_) \
                if "paid_principal" in rp else rp["payment_date"].notna() & (rp["payment_date"] <= oc)
            shut = oc.notna() & ~done_
            rp["_closed"] = oc.where(shut)
            rp.loc[shut, "due_principal"] = rp.loc[shut, "paid_principal"].where(rp.loc[shut, "payment_date"] <= oc[shut], 0.0)
            rp.loc[shut & ~(rp["payment_date"] <= oc), ["paid_principal", "paid_interest"]] = 0.0
            # number the new loan's installments after the old one's, in the order the loans started
            kids = pd.DataFrame({"kid": list(root), "root": [root[k] for k in root], "d": [odate[k] for k in root]}).sort_values("d")
            nmax = rp.groupby("loan_id")["installment_number"].max()
            off, run_ = {}, {}
            for k in kids.itertuples(index=False):
                base = run_.get(k.root, nmax.get(k.root, 0))
                off[k.kid] = base
                run_[k.root] = base + nmax.get(k.kid, 0)
            km = rp["loan_id"].isin(root)
            rp.loc[km, "installment_number"] = rp.loc[km, "installment_number"] + rp.loc[km, "loan_id"].map(off)
            rp.loc[km, "loan_id"] = rp.loc[km, "loan_id"].map(root)
            lo = lo[~lo["loan_id"].isin(root)].reset_index(drop=True)
            add("fyi", "restructured", n=f"{len(root):,}", col=origcol.get("parent_loan_id", "parent_loan_id"), m=f"{len(close_at):,}")
        # a cancelled installment on any other loan is not owed (a cancelled one that was paid stays)
        cx = rp["_cancel"].astype(bool) & ~rp["loan_id"].isin(close_at.index) & ~(rp["paid_principal"] > 0.01)
        if cx.any():
            add("fyi", "cancelled_rows", n=f"{int(cx.sum()):,}")
            rp = rp[~cx]
        rp = rp.drop(columns=["_cancel"])
    ids = set(lo["loan_id"])
    def ids_nomatch(frame, orphan, nm):
        # most repayment loan numbers match no loan and most loans get no repayment: the two files don't share loan numbers,
        # so a report would show nearly every loan as never paid; stop and say so instead
        n_o, n_all = frame.loc[orphan, "loan_id"].nunique(), frame["loan_id"].nunique()
        got = lo["loan_id"].isin(set(frame.loc[~orphan, "loan_id"])).mean() if len(lo) else 1.0
        if n_all and n_o / n_all >= 0.5 and got < 0.5:
            ex_o = frame.loc[orphan, "loan_id"].iloc[0]
            add("must", "ids_nomatch", file=nm, n=f"{n_o:,}", m=f"{n_all:,}", ex=mask_words(ex_o), exl=mask_words(lo["loan_id"].iloc[0]))
        elif n_o >= 20 and n_o >= 0.2 * (lo["loan_id"].nunique() + n_o):
            # many loans with repayments are missing from the loan list: often a list of open loans only, which leaves the
            # paid-off loans out and makes every rate too high
            add("confirm", "orphans_many", file=nm, n=f"{n_o:,}", k=f'{lo["loan_id"].nunique():,}')
    if level == "full":
        # ---- link checks
        orphan = (~rp["loan_id"].isin(ids))
        if orphan.any():
            add("fyi", "orphan_rep", n=f"{rp.loc[orphan, 'loan_id'].nunique():,}")
        ids_nomatch(rp, orphan, "repayments")
        rp = rp[~orphan]
        has_rep = lo["loan_id"].isin(set(rp["loan_id"]))
        # the repayment file exported days before the loan list: the newest loans are not in it yet, and payments made after
        # its export are missing. Seen as: its last payment date well before the last disbursement, and the loans with no
        # repayment rows (nearly all) disbursed after it. The data date becomes the repayment file's last payment date.
        rp_last, lo_last = rp["payment_date"].max(), lo["origination_date"].max()
        if asof_guessed and pd.notna(rp_last) and pd.notna(lo_last) and (lo_last - rp_last).days >= 3 and (~has_rep).any():
            after_ = lo["origination_date"] > rp_last.normalize()
            if (after_ & ~has_rep).sum() >= 0.8 * (~has_rep).sum():
                as_of = rp_last.normalize()
                ao = as_of.to_period("M")
                last_ord = int(ao.ordinal) if as_of == ao.to_timestamp(how="end").normalize() else int(ao.ordinal) - 1
                notes[0] = T("asof", L, d=as_of.strftime("%Y-%m-%d"), how=T("asof_how_rp", L), e=month_end([last_ord])[0].strftime("%Y-%m-%d"))
                add("confirm", "cutoff_mismatch", rp=as_of.strftime("%Y-%m-%d"), lo=lo_last.strftime("%Y-%m-%d"),
                    n=f"{int(after_.sum()):,}", e=month_end([last_ord])[0].strftime("%Y-%m-%d"))
                lo = lo[~after_].reset_index(drop=True)
                has_rep = lo["loan_id"].isin(set(rp["loan_id"]))
        wo_only = ~has_rep & lo["writeoff_date"].notna()    # written-off loans whose schedules left the system with them
        if wo_only.any():
            add("fyi", "wo_only", n=f"{int(wo_only.sum()):,}", d=a.writeoff_dpd)
        has_rep = has_rep | wo_only
        if (~has_rep).any():
            add("must" if (~has_rep).mean() > 0.05 else "confirm", "no_rep", n=f"{(~has_rep).sum():,}", pct=pct((~has_rep).sum(), len(lo)))
        lo = lo[has_rep]
        wo_only_ids = set(lo.loc[wo_only[has_rep], "loan_id"])
        if lo.empty:
            add("must", "no_loans_left", why="no loan has repayment rows" if L == "en" else "没有一笔贷款有还款记录")
            return finish(a, out, L, issues, notes, mapping_rows, None, ready=False)
        first = rp.loc[rp["installment_number"] == 1, "loan_id"]
        nf = (~lo["loan_id"].isin(set(first) | wo_only_ids)).sum()
        if nf:
            add("confirm", "no_first", n=f"{nf:,}")
        g = rp.groupby("loan_id")["installment_number"].agg(["min", "max", "count"])
        gaps = ((g["max"] - g["min"] + 1) != g["count"]).sum()
        if gaps:
            add("confirm", "gaps", n=f"{gaps:,}")
        rp = rp.merge(lo[["loan_id", "origination_date"]], on="loan_id", how="left")
        dbo = (rp["due_date"] < rp["origination_date"]).sum()
        if dbo:
            add("confirm", "due_before_orig", n=f"{dbo:,}")
        nd_ = rp["payment_date"].isna() & (rp["paid_principal"] > 0.01)
        if nd_.any() and led is not None and len(led):
            got_ = dates_from_payments(rp, led, nd_)
            if got_.notna().any():
                rp.loc[got_.index, "payment_date"] = got_
                add("fyi", "dates_from_ledger", n=f"{int(got_.notna().sum()):,}")
        has_date = rp["payment_date"].notna()
        after = has_date & (rp["payment_date"] > as_of)
        if after.any():
            add("confirm", "paid_after_asof", n=f"{after.sum():,}")
        pbo = has_date & (rp["payment_date"] < rp["origination_date"])
        if pbo.any():
            add("fyi", "paid_before_orig", n=f"{pbo.sum():,}")
        rp["pay_ok"] = has_date & ~after
        nodate = (~has_date) & (rp["paid_principal"] > 0.01)
        if nodate.any():
            add("confirm", "paid_no_date", n=f"{nodate.sum():,}")
        part = rp["pay_ok"] & (rp["paid_principal"] > 0.01) & (rp["paid_principal"] < rp["due_principal"] - 0.01)
        if part.any():
            add("fyi", "partial", n=f"{part.sum():,}")
        over = rp["pay_ok"] & (rp["paid_principal"] > rp["due_principal"] + 0.01)
        if over.any():
            add("fyi", "overpaid", n=f"{over.sum():,}")
        sp = rp.groupby("loan_id")["due_principal"].sum()
        ratio = (sp / lo.set_index("loan_id")["origination_amount"]).dropna()
        mism = ((ratio - 1).abs() > 0.01).sum()
        if mism / max(len(ratio), 1) > 0.02:
            add("confirm", "sched_mismatch", n=f"{mism:,}", pct=pct(mism, len(ratio)), ratio=ratio.median())
    elif sn is not None:
        absent = ~lo["loan_id"].isin(set(sn["loan_id"]))
        orphan = ~sn["loan_id"].isin(ids)
        if (orphan & ~sn["loan_id"].isin(nodate_ids)).any():
            add("fyi", "orphan_rep", n=f"{sn.loc[orphan & ~sn['loan_id'].isin(nodate_ids), 'loan_id'].nunique():,}")
        sn = sn[~orphan]

    # ---- frequency, term unit, rate unit
    tinfo = unit_info.get(("loans", "loan_term"), {}).get("units", {})
    tvals = lo["loan_term_original"].dropna()
    tu_col = lo["term_unit"].str.lower().str[:1].map({"m": "months", "b": "months", "d": "days", "h": "days", "w": "weeks", "p": "weeks"})
    hdr_t = unit_hint(origcol.get("loan_term", ""))
    hdr_t = {"daily": "days", "weekly": "weeks", "monthly": "months"}.get(hdr_t)
    span = None
    if level == "full":
        rs = rp.sort_values(["loan_id", "installment_number"])
        gap = rs.groupby("loan_id")["due_date"].diff().dt.days.median()
        ninst = rp.groupby("loan_id").size()
        if (ninst == 1).mean() > 0.8:
            freq, gap = ("bullet" if L == "en" else "一次性还本付息"), (rp["due_date"] - rp["origination_date"]).dt.days.median()
        else:
            freq = {True: ("monthly" if L == "en" else "按月")}.get(25 <= (gap or 0) <= 35,
                   ("weekly" if L == "en" else "按周") if 6 <= (gap or 0) <= 8 else
                   ("bi-weekly" if L == "en" else "双周") if 13 <= (gap or 0) <= 16 else (f"~{gap:.0f}d"))
        notes.append(T("freq", L, freq=freq, gap=float(gap or 0)))
        if not (25 <= (gap or 0) <= 35):
            add("fyi", "freq_note")
        span = (rp.groupby("loan_id")["due_date"].max() - lo.set_index("loan_id")["origination_date"]).dt.days
    term_count = a.term_unit == "auto" and "installment" in canon_tokens(origcol.get("loan_term", "")) and lo["freq"].notna().any()
    if a.term_unit != "auto":
        tunit, thow = a.term_unit, "--term-unit"
    elif term_count:
        tunit, thow = "months", None
    elif tu_col.notna().mean() > 0.9:
        tunit, thow = tu_col.mode().iloc[0], ("term_unit column" if L == "en" else "取自期限单位字段")
    elif tinfo and sum(tinfo.values()) >= 0.8 * len(tvals.unique()):
        tunit = max(tinfo, key=tinfo.get)
        thow = T("term_vals", L, ex=next((v for v in col("loans", "loan_term").head(200) if re.search(r"[a-z]", str(v).lower())), "12 bulan"))
    elif span is not None and len(tvals):
        t = lo.set_index("loan_id")["loan_term_original"]
        best = min(TERM_DAYS, key=lambda u: (np.log((t * TERM_DAYS[u]).reindex(span.index) / span.clip(lower=1))).abs().median())
        tunit, thow = best, ("inferred from schedule length" if L == "en" else "按还款计划长度推断")
    elif hdr_t:
        tunit, thow = hdr_t, T("rate_hdr", L)
    else:
        med = float(tvals.median()) if len(tvals) else 0
        tunit = "days" if med >= 28 and (tvals.isin([7, 14, 21, 28, 30, 45, 60, 90, 120, 180]).mean() > 0.5) else "months"
        thow = "default"
        if len(tvals):
            add("confirm", "term_plaus", unit=tunit, med=med)
    if thow is not None and not term_from_due:
        notes.append(T("term_unit", L, unit=tunit, how=thow))
    lo["loan_term_unit"] = tunit
    if a.term_unit == "auto":
        # mixed books (weekly group loans next to monthly loans): each loan keeps the unit its own row gives
        per = tu_col.where(tu_col.notna(), lo["_tu_val"] if "_tu_val" in lo else None)
        if per is not None and per.dropna().nunique() > 1:
            lo["loan_term_unit"] = per.fillna(tunit)
            mix = lo["loan_term_unit"].value_counts(normalize=True)
            notes.append(T("term_mixed", L, mix=jn([f"{k} {v:.0%}" for k, v in mix.items()])))
    if term_count:
        # the term column counts installments ("Bilang ng Hulog", "No. of installments"): its length follows each loan's frequency
        fd = lo["freq"].map({lab: d for _, lab, d in FREQ_WORDS})
        wk = lo["freq"].eq("weekly")
        dd = fd.notna() & ~wk
        lo.loc[wk, "loan_term_unit"] = "weeks"
        lo.loc[dd, "loan_term_unit"] = "days"
        lo.loc[dd, "loan_term_original"] = (lo.loc[dd, "loan_term_original"] * fd[dd]).round(2)
        lo.loc[lo["freq"].isin(["monthly"]) | lo["freq"].isna(), "loan_term_unit"] = "months"
        notes.append(T("term_count", L, col=origcol["loan_term"]))
    lo["loan_term"] = (lo["loan_term_original"] * lo["loan_term_unit"].map(TERM_DAYS) / TERM_DAYS["months"]).round(2)
    if term_from_due:
        # no term column: maturity date ("Tanggal Jatuh Tempo" in a SLIK-style file, "Maturity Date") minus disbursement
        dcol = origcol.get("ll_due_date", "ll_due_date")
        tt, why_not = term_from_maturity(lo["origination_date"], lo["ll_due"], dcol)
        if tt is None:
            if level == "full":
                missing_msg("must", "missing_req", "loan_term", tables_label(raw["loans"]["_tbl"], L))
            else:
                add("confirm", "loan_opt_missing", field="loan_term", zh=fdesc("loan_term"), why=T("why_term", L))
            if why_not:
                issues[-1] = (issues[-1][0], issues[-1][1] + " " + T("term_due_" + why_not, L, col=dcol))
        else:
            lo["loan_term_original"], lo["loan_term_unit"] = tt["term"].values, tt["unit"].values
            lo["loan_term"] = (lo["loan_term_original"] * lo["loan_term_unit"].map(TERM_DAYS) / TERM_DAYS["months"]).round(2)
            ok_ = lo["loan_term"].notna()
            unit0 = str(lo.loc[ok_, "loan_term_unit"].mode().iloc[0])
            mixv = lo.loc[ok_, "loan_term_original"].round(0).value_counts(normalize=True).head(4)
            lab = {"months": ("个月", "months", "bulan"), "days": ("天", "days", "hari")}[unit0][("zh", "en", "id").index(L)]
            notes.append(T("term_from_due", L, col=dcol, mix=jn([f"{k:g} {lab} {v:.0%}" for k, v in mixv.items()])))
            nbad = int((~ok_).sum())
            if nbad:
                add("fyi", "term_due_partial", col=dcol, n=f"{nbad:,}", pct=pct(nbad, len(lo)))

    lo["ll_due_off"] = False
    if not term_from_due and has("loans", "ll_due_date") and lo["ll_due"].notna().any() and lo["loan_term"].notna().any():
        # term and maturity date both on the loan list: cross-check them (extensions, rescheduling, entry errors)
        dcol, tcol = origcol.get("ll_due_date", "ll_due_date"), origcol.get("loan_term", "loan_term")
        tm = term_maturity_check(lo["origination_date"], lo["ll_due"], lo["loan_term"], dcol)
        if tm is not None and tm["off"].any():
            n_off, m_ = int(tm["off"].sum()), tm["m"]
            lo["ll_due_off"] = tm["off"].values
            if tm["notmat"]:
                mon_ = jn([p_.strftime("%Y-%m") for p_ in tm["mons"]]) if tm["mons"] else ""
                add("confirm", "term_due_notmat", dcol=dcol, tcol=tcol, n=f"{n_off:,}", m=f"{m_:,}", pct=pct(n_off, m_),
                    why=T("term_due_why_" + tm["why"], L, mon=mon_),
                    sched=T("term_due_notmat_ledger", L) if level == "ledger" else "")
            else:
                g = tm["gap"][tm["off"]]
                lab = {"months": ("个月", "months", "bulan"), "days": ("天", "days", "hari"), "weeks": ("周", "weeks", "minggu")}
                li = ("zh", "en", "id").index(L)
                # examples: the most common later gap, the largest later gap, the largest earlier gap (then the largest others)
                gr = g.round(0)
                ex_idx = []
                if (gr > 0).any():
                    ex_idx.append(gr[gr > 0].index[gr[gr > 0].eq(gr[gr > 0].mode().iloc[0])][0])
                    big = g[(g > 0) & (gr != gr[ex_idx[0]])]
                    if len(big):
                        ex_idx.append(big.idxmax())
                if (g < 0).any():
                    ex_idx.append(g.idxmin())
                ex_idx += [i for i in g.abs().sort_values(ascending=False).index if i not in ex_idx][:max(0, 3 - len(ex_idx))]
                exs = []
                for i in ex_idx:
                    r = lo.loc[i]
                    u = lab.get(str(r["loan_term_unit"]), lab["months"])[li]
                    t = f"{r['loan_term_original']:g}{u}" if L == "zh" else f"{r['loan_term_original']:g} {u}"
                    exs.append(T("term_due_ex", L, id=r["loan_id"], t=t, m=f"{r['loan_term'] + tm['gap'][i]:.0f}"))
                add("fyi" if n_off < 0.05 * m_ else "confirm", "term_due_mismatch", tcol=tcol, dcol=dcol, n=f"{n_off:,}", m=f"{m_:,}",
                    pct=pct(n_off, m_), split=T("term_due_split" + ("" if (g > 0).any() and (g < 0).any() else "_late" if (g > 0).any() else "_early"),
                                                L, nl=f"{int((g > 0).sum()):,}", ns=f"{int((g < 0).sum()):,}"),
                    ex=("；" if L == "zh" else "; ").join(exs), sched=T("term_due_sched_ledger", L) if level == "ledger" else "")

    rinfo = unit_info.get(("loans", "interest_rate"), {}).get("units", {})
    rvals = lo["rate_raw"].dropna()
    ru_col = lo["rate_unit"].str.lower()
    hdr = unit_hint(origcol.get("interest_rate", ""))
    hint = {"daily": "daily_pct", "monthly": "monthly_pct", "annual": "annual_pct"}.get(hdr)
    vhint = None
    if rinfo and sum(rinfo.values()) >= 0.8 * max(len(rvals.unique()), 1):
        vhint = {"daily": "daily_pct", "monthly": "monthly_pct", "annual": "annual_pct"}[max(rinfo, key=rinfo.get)]
    impl = pd.Series(dtype=float)
    if level == "full":
        f1 = rp[(rp["installment_number"] == 1) & rp["due_date"].notna()].merge(
            lo[["loan_id", "origination_amount", "rate_raw"]], on="loan_id")
        days1 = (f1["due_date"] - f1["origination_date"]).dt.days
        f1 = f1[(days1 >= 5) & (f1["due_interest"] > 0) & (f1["rate_raw"] > 0)]
        impl = (f1["due_interest"] / f1["origination_amount"] * 365 / days1[f1.index] * 100)
    if a.rate_unit != "auto":
        runit, rhow = a.rate_unit, "--rate-unit"
    elif ru_col.isin(list(RATE_MULT)).mean() > 0.9:
        runit, rhow = ru_col.mode().iloc[0], ("rate_unit column" if L == "en" else "取自利率单位字段")
    elif len(impl) >= 30:
        errs = {u: np.abs(np.log((f1["rate_raw"] * m) / impl)).median() for u, m in RATE_MULT.items()}
        runit = min(errs, key=errs.get)
        hint = vhint or hint
        if errs[runit] < math.log(1.5):
            rhow = ("matches first-installment interest" if L == "en" else "和第一期利息反推的利率吻合")
            if hint and hint != runit and hint.split("_")[0] != runit.split("_")[0]:
                add("confirm", "rate_unit_unclear", impl=impl.median())
        else:
            runit, rhow = (hint or "annual_pct"), ("column name" if hint else "default") if L == "en" else ("列名提示" if hint else "默认")
            add("confirm", "rate_unit_unclear", impl=impl.median())
    elif vhint or hint:
        runit = vhint or hint
        base = runit.split("_")[0]
        med = float(rvals.median()) if len(rvals) else 1
        if med < (0.01 if base == "daily" else 0.2 if base == "monthly" else 1):   # 0.0005 daily / 0.03 monthly / 0.24 annual: a fraction
            runit = base + "_dec"
        rhow = T("rate_vals", L) if vhint else T("rate_hdr", L)
    elif len(rvals) and level != "full" and (amt_ := rate_as_amount(lo)) is not None:
        # "Tubo 1,000.00" on a 5,000 loan: the interest in money for the whole loan, not a rate
        lo["rate_raw"] = amt_
        runit, rhow = "annual_pct", ("interest amount" if L == "en" else "利息金额")
        add("confirm", "rate_is_amount", col=origcol.get("interest_rate", "interest_rate"),
            r=f"{float((lo['rate_raw'] * lo['loan_term'] / 12).median()):.1f}")
    elif len(rvals) and level != "full":
        med = float(rvals.median())
        short = tunit == "days" or (lo["loan_term"].median() if lo["loan_term"].notna().any() else 12) <= 3
        runit = ("daily_dec" if med <= 0.01 else ("daily_pct" if short else "annual_dec") if med < 1 else
                 "monthly_pct" if med < 10 else "annual_pct")
        rhow = "default"
        add("confirm", "rate_plaus", unit=runit, med=med)
    else:
        runit, rhow = "annual_pct", ("default" if L == "en" else "默认")
        if len(rvals):
            add("confirm", "rate_unit_unclear", impl=float(impl.median()) if len(impl) else float("nan"))
    lo["interest_rate"] = (lo["rate_raw"] * RATE_MULT[runit]).round(4)
    if unit_info.get(("loans", "interest_rate"), {}).get("over_term"):
        notes.append(T("rate_over_term", L, n=f"{unit_info[('loans', 'interest_rate')]['over_term']:,}"))
    if len(rvals):
        notes.append(T("rate_unit", L, unit=runit, how=rhow))
    if len(impl):
        notes.append(T("rate_vs_impl", L, impl=impl.median(), rate=lo["interest_rate"].median()))
    med_amt = lo["origination_amount"].median()
    cur = lo["currency"].str.upper().mode().iloc[0] if (lo["currency"] != "").any() else ""
    if med_amt < 50000 and (cur in ("IDR", "VND") or a.country == "ID" or runit.startswith("daily")) and a.amount_scale == 1:
        add("confirm", "amount_scale", med=med_amt)
    lo["orig_ord"] = mord(lo["origination_date"]).astype("int64")
    late = (lo["orig_ord"] > last_ord).sum()
    if late:
        add("fyi", "late_loans", n=f"{late:,}")
    rule = T("writeoff_date", L) if lo["writeoff_date"].notna().any() else T("writeoff_dpd", L, d=a.writeoff_dpd)
    notes.append(T("writeoff", L, rule=rule))

    # ---- build performance
    has_int = True
    if level == "ledger":
        orphan = ~led["loan_id"].isin(ids)
        if orphan.any():
            add("fyi", "orphan_rep", n=f"{led.loc[orphan, 'loan_id'].nunique():,}")
        ids_nomatch(led, orphan, "ledger")
        led = led[~orphan]
        late_pay = led["payment_date"] > as_of
        if late_pay.any():
            add("confirm", "paid_after_asof", n=f"{late_pay.sum():,}")
        led = led[~late_pay]
        ll_inst_col, ll_due_col, ll_tot_col = origcol.get("ll_due_amount"), origcol.get("ll_due_date"), origcol.get("ll_total_payable")
        rp, lst = reconstruct_schedule(lo, led, a.ledger_install, ll_head={"ll_inst": ll_inst_col, "ll_due": ll_due_col})
        rp = rp.merge(lo[["loan_id", "origination_date"]], on="loan_id", how="left")
        rp["pay_ok"] = rp["payment_date"].notna()
        lst_tot = lst["how"] == "total"
        lst_list = lst["how"] == "list" or lst_tot
        dec_ = bool(lst.get("declining") and int_method_col) and not lst_list
        how_ = T("ledger_how_total", L, col=ll_tot_col or ll_inst_col) if lst_tot else T("ledger_how_list", L, col=ll_inst_col) if lst_list else \
            T("ledger_how_declining", L, col=int_method_col) if dec_ else T("ledger_how_" + lst["how"], L)
        kind_ = {"zh": ("等额本金、利息按剩余本金递减", "等额（flat）分期", "贷款清单写明的每期应还额（每期本金相同）",
                        "贷款清单的全部应还总额平均分到各期（每期本金相同）"),
                 "en": ("equal principal installments with interest on the declining balance", "flat installments",
                        "the installment amount stated in your loan list (equal principal each installment)",
                        "equal installments from the total to repay in your loan list (equal principal each installment)"),
                 "id": ("pokok cicilan sama besar dengan bunga dari saldo menurun", "cicilan flat (sama besar)",
                        "nominal cicilan yang tertulis di daftar pinjaman Anda (pokok sama besar setiap cicilan)",
                        "cicilan sama besar dari total yang harus dibayar di daftar pinjaman Anda (pokok sama besar setiap cicilan)")}[L][
                     3 if lst_tot else 2 if lst_list else 0 if dec_ else 1]
        due_list = bool(lst["ll_anchor"]) and lst["ll_due"] >= 0.5 * len(lo)
        due_ = T("ledger_due_" + lst["ll_anchor"], L, col=ll_due_col) if due_list else T("ledger_due_default", L)
        add("confirm", "ledger_assume", how=how_, kind=kind_, due=due_)
        for used_, bad_, col_ in ((lst["ll_inst"], lst["ll_inst_bad"], ll_inst_col), (lst["ll_due"], lst["ll_due_bad"], ll_due_col),
                                  (lst["ll_total"], lst["ll_total_bad"] if lst_tot else 0, ll_tot_col)):
            if col_ and bad_:
                add("fyi", "ll_partial", col=col_, n=f"{bad_:,}", pct=pct(bad_, len(lo)))
        if lst.get("split"):
            notes.append(T("ledger_split", L))
        if lst.get("by_inst"):
            notes.append(T("ledger_by_inst", L))
        notes.insert(1, T("path_ledger", L))
        if lst["neg"]:
            add("confirm", "ledger_neg", n=f"{lst['neg']:,}")
        if lst["no_pay"]:
            add("fyi", "ledger_nopay", n=f"{lst['no_pay']:,}", pct=pct(lst["no_pay"], len(lo)))
        if lst["payoff"]:
            add("fyi", "ledger_payoff", n=f"{lst['payoff']:,}")
        if lst["excess_loans"]:
            add("fyi", "ledger_excess", n=f"{lst['excess_loans']:,}")
        if lst["no_term"]:
            add("confirm", "ledger_noterm", n=f"{lst['no_term']:,}")
        if lst["checked"]:
            add("fyi" if lst["match"] >= 0.7 else "confirm", "ledger_check", pct=f"{100 * lst['match']:.0f}%", n=f"{lst['checked']:,}")
    if level == "full" and wo_only_ids:
        rp = pd.concat([rp, wo_rows(lo[lo["loan_id"].isin(wo_only_ids)], a.writeoff_dpd)], ignore_index=True)
    if level in ("full", "ledger"):
        perf = build_performance(lo, rp, as_of, last_ord, a.writeoff_dpd)
        if sn is not None and len(sn):
            ss = sn[~sn["_rs"].astype(bool)] if "_rs" in sn else sn
            ss = ss.assign(ord=mord(ss["snapshot_date"].fillna(as_of)).astype("int64")).merge(lo[["loan_id", "orig_ord"]], on="loan_id")
            ss["months_on_book"] = ss["ord"] - ss["orig_ord"]
            ss["current_dpd_bucket"] = np.where((ss["bal"].fillna(1) <= 0.01) & ~ss["wo"], 99, ss["bucket"])
            cmp_ = perf.merge(ss[["loan_id", "months_on_book", "bal", "current_dpd_bucket"]],
                              on=["loan_id", "months_on_book"], suffixes=("", "_snap"))
            if len(cmp_):
                bal = ((cmp_["outstanding_balance"] - cmp_["bal"]).abs() <= 1).mean() if cmp_["bal"].notna().any() else float("nan")
                bkt = (cmp_["current_dpd_bucket"] == cmp_["current_dpd_bucket_snap"]).mean()
                snap_note = (T("snapshot_agree_nobal", L, bkt=f"{100 * bkt:.1f}%") if np.isnan(bal) else
                             T("snapshot_agree", L, bal=f"{100 * bal:.1f}%", bkt=f"{100 * bkt:.1f}%"))
                if level == "ledger" and bkt < 0.98:
                    snap_note += " " + T("snapshot_agree_ledger", L)
                issues.append(("confirm" if min(np.nan_to_num(bal, nan=1), bkt) < 0.98 else "fyi", snap_note))
        if level == "full":
            notes.insert(1, T("path_full", L))
    else:
        # balance column that is really the total receivable (principal + unearned interest), common in flat-rate books
        if sn["bal"].notna().mean() > 0.5:
            f0 = sn.sort_values("snapshot_date").drop_duplicates("loan_id").merge(
                lo[["loan_id", "origination_amount", "interest_rate", "loan_term", "orig_ord"]], on="loan_id")
            f0 = f0[(f0["ord"] - f0["orig_ord"] <= 1) & f0["bal"].notna() & (f0["bucket"] != 99)]
            if len(f0) >= 30:
                ratio = f0["bal"] / f0["origination_amount"]
                over = ratio > 1.01
                if over.mean() > 0.2:
                    exp = 1 + f0["interest_rate"].fillna(0) / 100 * f0["loan_term"].fillna(0) / 12
                    r_med, e_med = float(ratio[over].median()), float(exp[over].median())
                    bcol = origcol.get("outstanding_principal", "outstanding_principal")
                    if f0["interest_rate"].notna().mean() > 0.8 and ((ratio[over] / exp[over] - 1).abs() < 0.05).mean() > 0.6:
                        k = sn[["loan_id"]].merge(lo[["loan_id", "interest_rate", "loan_term"]], on="loan_id", how="left")
                        fac = (1 + k["interest_rate"].fillna(0) / 100 * k["loan_term"].fillna(0) / 12).values
                        sn["bal"] = (sn["bal"].values / fac).round(2)
                        add("confirm", "bal_interest", n=f"{int(over.sum()):,}", pct=pct(int(over.sum()), len(f0)), col=bcol, ratio=r_med, exp=e_med)
                    else:
                        add("confirm", "bal_over", n=f"{int(over.sum()):,}", pct=pct(int(over.sum()), len(f0)), col=bcol, ratio=r_med)
        if sn["_est"].any():
            sn = estimate_dpd_from_paid(sn, lo, as_of, a.ledger_install, origcol, L, add)
        perf, st = build_from_snapshots(lo, sn, last_ord, a.writeoff_dpd, single=(level == "status_only"))
        if level == "status_only" and len(lo) >= 30:
            # a list of open loans only (nothing paid off, but loans old enough to have been repaid): older vintages look worse
            if (perf["current_dpd_bucket"] == 99).mean() < 0.01 and lo["loan_term"].notna().any() and \
                    (last_ord - lo["orig_ord"]).max() > lo["loan_term"].median():
                add("confirm", "open_only")
        has_int = bool(sn["int_paid"].notna().any())
        if level == "snapshots":
            ms = st["months"]
            notes.insert(1, T("path_snap", L, n=len(ms), first=month_end([ms[0]])[0].strftime("%Y-%m"),
                              last=month_end([ms[-1]])[0].strftime("%Y-%m"), intx=T("int_yes" if has_int else "int_no", L)))
            if st["dropped"]:
                add("confirm", "snap_closed", n=f"{st['dropped']:,}", po=f"{st['dropped'] - st['dropped_wo']:,}", wo=f"{st['dropped_wo']:,}")
            if st["never"]:
                add("confirm", "snap_never", n=f"{st['never']:,}")
            if st["started_late"] or st["old_never"]:
                add("fyi", "snap_before", n=f"{st['started_late'] + st['old_never']:,}")
            if st["gaps"]:
                add("confirm", "snap_gaps", months=jn([month_end([m])[0].strftime("%Y-%m") for m in st["gaps"]]))
        else:
            notes.insert(1, T("path_status", L, d=as_of.strftime("%Y-%m-%d")))
            if st["never"]:
                add("confirm", "snap_absent", n=f"{st['never']:,}")
        if st["bal_estimated"]:
            add("confirm", "bal_est")

    # ---- write canonical tables
    lo["customer_tenure"] = np.where(lo["previous_loan_count"].notna(),
                                     np.where(lo["previous_loan_count"] == 0, "new", "repeat"),
                                     lo["customer_type"].map(lambda x: tenure_of(x, origcol.get("customer_type", ""))))
    if lo["previous_loan_count"].isna().all() and lo["customer_type"].str.strip().str.lower().isin(
            ["1", "0", "y", "n", "yes", "no", "ya", "tidak", "true", "false", "t", "f", "oo", "hindi"]).mean() > 0.5:
        yes_is = tenure_of("y", origcol.get("customer_type", ""))
        add("confirm", "tenure_flag", col=origcol.get("customer_type", ""), yes=T("tenure_" + yes_is, L) if yes_is else yes_is)
    lo_out = lo.assign(origination_date=dstr(lo["origination_date"]))[
        ["loan_id", "origination_amount", "loan_term", "interest_rate", "origination_date", "loan_term_original",
         "loan_term_unit", "fee_amount", "product", "channel", "risk_grade", "customer_tenure"]]
    lo_out.to_csv(out / "loan_origination.csv", index=False)
    segc = [c for c in lo.columns if c.startswith("seg:")]
    if segc:   # extra loan-level columns to compare loans by; header names as given (stays with the lender like every output)
        lo[["loan_id"] + segc].rename(columns={c: c[4:] for c in segc}).to_csv(out / "loan_segments.csv", index=False)
    pd.DataFrame({"loan_id": lo["loan_id"], "application_date": dstr(lo["application_date"]), "application_decision": "A",
                  "risk_grade": lo["risk_grade"], "customer_id": lo["customer_id"]}).to_csv(out / "loan_application.csv", index=False)
    rp_cols = ["loan_id", "installment_number", "due_date", "due_principal", "due_interest", "payment_date", "paid_principal",
               "paid_interest", "as_of_date"]
    if len(rp):
        rp_out = rp.assign(due_date=dstr(rp["due_date"]), payment_date=dstr(rp["payment_date"].where(rp["pay_ok"])),
                           as_of_date=as_of.strftime("%Y-%m-%d"))[rp_cols]
    else:
        rp_out = pd.DataFrame(columns=rp_cols)
    rp_out.to_csv(out / "installment_repayment.csv", index=False)
    # written in slices, so a book with millions of monthly rows does not need a second copy of the table in memory
    STEP = 200_000
    for i0 in range(0, max(len(perf), 1), STEP):
        po = perf.iloc[i0:i0 + STEP][PERF_COLS].copy()
        po["origination_date"] = dstr(po["origination_date"]); po["observation_date"] = dstr(po["observation_date"])
        po.to_csv(out / "performance_monthly.csv", index=False, header=(i0 == 0), mode="w" if i0 == 0 else "a")
    del po
    (out / "create_tables.sql").write_text(DDL)

    # ---- health checks + first look
    vin, fpd, cm = first_look(perf, rp, lo, as_of)
    mc = markup_check(perf, lo) if level == "full" else None
    live = perf[perf["months_on_book"].eq(perf.groupby("loan_id")["months_on_book"].transform("max"))]
    live = live[live["observation_date"].dt.to_period("M").eq(month_end([last_ord])[0].to_period("M"))]
    stock = {b: float(live[b].sum()) for b in BUCKET_COLS}
    health = {
        "data_level": level, "interest_data": has_int, "country_guess": country_guess, "lender_type_guess": lender_guess,
        "loans_in": loans_in, "loans_used": int(len(lo)), "installments_used": int(len(rp)),
        "performance_rows": int(len(perf)), "origination_amount": float(lo["origination_amount"].sum()),
        "origination_from": lo["origination_date"].min().strftime("%Y-%m-%d"),
        "origination_to": lo["origination_date"].max().strftime("%Y-%m-%d"),
        "as_of": as_of.strftime("%Y-%m-%d"), "max_mob": int(perf["months_on_book"].max()) if len(perf) else 0,
        "weighted_rate_annual_pct": float((lo["origination_amount"] * lo["interest_rate"]).sum() / lo["origination_amount"].sum())
                                    if lo["interest_rate"].notna().any() else float("nan"),
        "loans_with_mob0": int(perf.loc[perf["months_on_book"] == 0, "loan_id"].nunique()),
        "bucket_rows_not_matching": int(((perf[BUCKET_COLS].sum(axis=1) - perf["outstanding_balance"]).abs() > 1).sum()),
        "term_mix": {str(k): int(v) for k, v in lo["loan_term"].round(1).value_counts().sort_index().items()},
        "term_unit": str(lo["loan_term_unit"].mode().iloc[0]) if len(lo) else "months",
        "term_mix_orig": {str(k): int(v) for k, v in lo["loan_term_original"].round(1).value_counts().sort_index().items()},
        "grades": {str(k): int(v) for k, v in lo["risk_grade"].replace("", "(blank)").value_counts().items()} if has("loans", "risk_grade") else {},
        "current_buckets": stock,
    }
    if mc:
        health["markup_check"] = {"mob": mc[0], "implied_rate": round(mc[1], 2), "contract_rate": round(mc[2], 2)}
    charts = [] if a.no_charts else draw_charts(vin, fpd, cm, out / "charts", level)
    vin.to_csv(out / "first_look_vintage.csv", index=False); fpd.to_csv(out / "first_look_fpd3.csv", index=False)
    cm.to_csv(out / "first_look_c_m1.csv", index=False)
    if mc:
        verdict = T("markup_ok", L) if abs(mc[1] / mc[2] - 1) < 0.15 else T("markup_bad", L)
        mk_ok = False
        if abs(mc[1] / mc[2] - 1) >= 0.15 and len(rp):
            # flat (add-on) rates: the same interest every installment, so the effective rate is about 2n/(n+1) times higher
            g_ = rp.groupby("loan_id")["due_interest"].agg(["std", "mean", "size"])
            g_ = g_[g_["size"] >= 3]
            if len(g_) and ((g_["std"].fillna(0) / g_["mean"].replace(0, np.nan)).fillna(1) < 0.01).mean() > 0.7:
                n_ = float(g_["size"].median())
                eff = mc[2] * 2 * n_ / (n_ + 1)
                if mc[2] * 0.85 <= mc[1] <= eff * 1.15:     # between the flat rate and its effective equivalent
                    verdict, mk_ok = T("markup_flat", L, eff=eff), True
        issues.append(("fyi" if abs(mc[1] / mc[2] - 1) < 0.15 or mk_ok else "confirm",
                       T("markup_check", L, mob=mc[0], impl=mc[1], rate=mc[2], verdict=verdict)))
    ready = not any(l == "must" for l, _ in issues)
    if len(hdr_scaled_list) == 1:
        add("confirm", "hdr_scale", col=hdr_scaled_list[0][0], n=f"{hdr_scaled_list[0][1]:,.0f}")
    elif hdr_scaled_list:
        add("confirm", "hdr_scale_n", cols=jn([(f"「{c}」× {f:,.0f}" if L == "zh" else f"'{c}' × {LOCN(f):s}" if L == "id" else f"'{c}' × {f:,.0f}")
                                               for c, f in hdr_scaled_list]))
    return finish(a, out, L, issues, notes, mapping_rows, dict(health=health, vin=vin, fpd=fpd, cm=cm, charts=charts), ready)

def finish(a, out, L, issues, notes, mapping_rows, res, ready):
    zh = L == "zh"
    lines = [f"# Lenty {T('title', L)}", "", T("ready" if ready else "not_ready", L), ""]
    order = {"must": 0, "confirm": 1, "fyi": 2}
    if issues:
        lines += ["## " + ("需要处理或确认的事" if zh else "To fix or confirm"), ""]
        for lv, txt in sorted(issues, key=lambda x: order[x[0]]):
            lines.append(f"- {T(lv, L)} {txt}")
        lines.append("")
    lines += ["## " + ("字段对应" if zh else "Column mapping"), "",
              "| 文件 | 标准字段 | 你方列名 | 怎么认出的 |" if zh else "| File | Lenty field | Your column | Matched by |",
              "|---|---|---|---|"]
    howz = {"exact": "同名", "alias": "别名表", "manual": "手工指定", "fuzzy": "近似名称（请核对）", "values": "按取值判断（请核对）",
            "aging": "账龄表的档位列"}
    # one row per workbook when every sheet maps the same way (one sheet per month)
    groups = {}
    for fk, fld, c, how, lvl in mapping_rows:
        groups.setdefault((fk.split(":")[0], fld, c, how, lvl), []).append(fk)
    for (wb, fld, c, how, lvl), names in groups.items():
        fk = names[0] if len(names) == 1 else tables_label(names, L)
        lines.append(f"| {fk} | {fld}{' *' if lvl == 'required' else ''} | {c} | {howz.get(how, how) if zh else how} |")
    lines += ["", ("* = 必需字段" if zh else "* = required"), "", "## " + ("我们做的转换和假设" if zh else "Conversions and assumptions"), ""]
    lines += [f"- {n}" for n in dict.fromkeys(notes)]
    if res:
        h = res["health"]
        lines += ["", "## " + ("数据体检" if zh else "Health check"), ""]
        rows = [("用上的贷款笔数" if zh else "Loans used", f"{h['loans_used']:,} / {h['loans_in']:,}"),
                ("放款金额合计" if zh else "Total originated", f"{h['origination_amount']:,.0f}"),
                ("放款日期" if zh else "Disbursed", f"{h['origination_from']} – {h['origination_to']}"),
                ("还款计划行数" if zh else "Installment rows", f"{h['installments_used']:,}"),
                ("月末表现行数" if zh else "Monthly rows", f"{h['performance_rows']:,}（MOB0–{h['max_mob']}）" if zh else f"{h['performance_rows']:,} (MOB0–{h['max_mob']})"),
                ("有 MOB0 的贷款" if zh else "Loans with MOB0", f"{h['loans_with_mob0']:,}"),
                ("档位余额≠总余额的行" if zh else "Rows where buckets ≠ balance", f"{h['bucket_rows_not_matching']:,}"),
                ("加权年化合同利率" if zh else "Weighted annual rate", f"{h['weighted_rate_annual_pct']:.1f}%")]
        lvl_name = {"full": ("完整还款记录", "full repayment history"), "snapshots": ("每月状态表", "monthly status tables"),
                    "status_only": ("只有当前状态", "current status only"),
                    "ledger": ("贷款清单 + 收款流水（还款计划为反推）", "loan list + collections ledger (schedule reconstructed)")}[h["data_level"]]
        rows.insert(0, ("数据路径" if zh else "Data path", lvl_name[0 if zh else 1]))
        lines += ["| 项目 | 数 |" if zh else "| Item | Value |", "|---|---|"] + [f"| {k} | {v} |" for k, v in rows]
        vin = res["vin"]
        lines += ["", "## " + ("首批结果（只含聚合数）" if zh else "First look (aggregates only)"), "", T("small_cells", L), ""]
        cb = h.get("current_buckets", {})
        tot = sum(cb.values())
        if tot > 0:
            names = ["正常/Current", "1–30", "31–60", "61–90", "91–120", "121–150", "151–180", "180+"]
            lines.append(("当前在贷余额按逾期档位：" if zh else "Open balance by DPD bucket now: ") +
                         ("；" if zh else "; ").join(f"{n} {100 * cb[b] / tot:.1f}%" for n, b in zip(names, BUCKET_COLS)))
            lines.append("")
        if h.get("data_level") == "status_only":
            v = vin.sort_values("vintage")
            lines.append("| " + ("批次" if zh else "Vintage") + " | " + ("当前账龄" if zh else "MOB now") + " | " +
                         ("笔数" if zh else "Loans") + " | DPD30+ | DPD90+ |")
            lines.append("|---|---|---|---|---|")
            for _, r in v.iterrows():
                lines.append(f"| {r['vintage']} | {int(r['months_on_book'])} | {int(r['loans']):,} | {r['dpd30p']:.2f}% | {r['dpd90p']:.2f}% |")
            lines.append("")
            lines.append("比例 = 逾期余额 ÷ 放款金额，同一个状态日；老批次账龄长，自然更高，不能直接横比。" if zh else
                         "Ratio = delinquent balance / amount disbursed, on one status date; older vintages have aged longer, so compare with care.")
        tab = vin[vin["months_on_book"].isin([3, 6, 9, 12]) & (h.get("data_level") != "status_only")].pivot(index="vintage", columns="months_on_book", values=["dpd30p", "dpd90p"])
        if len(tab):
            mobs = sorted(set(c[1] for c in tab.columns))
            lines.append("| " + ("批次" if zh else "Vintage") + " | " + " | ".join(f"DPD30+ MOB{m}" for m in mobs) + " | " + " | ".join(f"DPD90+ MOB{m}" for m in mobs) + " |")
            lines.append("|---" * (1 + 2 * len(mobs)) + "|")
            for v, r in tab.iterrows():
                cells = [("" if pd.isna(r[("dpd30p", m)]) else f"{r[('dpd30p', m)]:.2f}%") for m in mobs] + \
                        [("" if pd.isna(r[("dpd90p", m)]) else f"{r[('dpd90p', m)]:.2f}%") for m in mobs]
                lines.append(f"| {v} | " + " | ".join(cells) + " |")
        if len(res["fpd"]):
            last = res["fpd"].tail(6)
            lines += ["", ("FPD3+（按首期应还月，最近 6 个完整月）：" if zh else "FPD3+ by first due month (last 6 complete months): ") +
                      ("；" if zh else "; ").join(f"{m} {v:.2f}%" for m, v in zip(last["due_month"], last["fpd3"]))]
        if len(res["cm"]):
            last = res["cm"].tail(6)
            lines += ["", ("C-M1（最近 6 个月）：" if zh else "C-M1 (last 6 months): ") +
                      ("；" if zh else "; ").join(f"{m} {v:.2f}%" for m, v in zip(last["cal_month"], last["c_m1"]))]
        if res["charts"]:
            lines += ["", ("图：" if zh else "Charts: ")] + [f"![{c}](charts/{c})" for c in res["charts"]]
        lines += ["", "## " + ("输出文件" if zh else "Output files"), "",
                  "loan_origination.csv, loan_application.csv, installment_repayment.csv, performance_monthly.csv, create_tables.sql, mapping_used.json, checks.json"]
    (out / "report.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    chk = {"ready": ready, "lang": L, "issues": [{"level": l, "text": t} for l, t in issues], "notes": list(dict.fromkeys(notes))}
    if res:
        chk["health"] = res["health"]
    (out / "checks.json").write_text(json.dumps(chk, ensure_ascii=False, indent=2, default=str))
    print(("READY" if ready else "NOT READY") + f" — report: {out / 'report.md'}")
    for lv, txt in issues:
        if lv == "must":
            print("  - " + txt.splitlines()[0])
    return 0 if ready else 2

if __name__ == "__main__":
    sys.exit(main())
