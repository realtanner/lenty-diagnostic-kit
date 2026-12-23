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
 "dup_key": ("{file} 有 {n} 个重复的{key}。每个{key}只能出现一次。", "{file} has {n} duplicated {key} values; each must appear once."),
 "bad_dates": ("{file} 的「{field}」有 {n} 个值不是日期（例如格式不一），占 {pct}。", "{n} values ({pct}) in {file}.{field} are not dates."),
 "bad_nums": ("{file} 的「{field}」有 {n} 个值不是数字，占 {pct}。", "{n} values ({pct}) in {file}.{field} are not numbers."),
 "date_fmt": ("{file} 的「{field}」按 {fmt} 读取。", "{file}.{field} read as {fmt}."),
 "date_ambig": ("{file} 的「{field}」日和月分不清（例如 03/04 是 3 月 4 日还是 4 月 3 日），按「日/月/年」读取。请确认。",
                "Day and month in {file}.{field} are ambiguous; read as day/month/year. Please confirm."),
 "num_fmt_id": ("{file} 的「{field}」用印尼写法（点分千位、逗号小数），已按此读取。", "{file}.{field} uses dot thousands / comma decimals; read that way."),
 "nonpos_amt": ("有 {n} 笔贷款放款金额为 0 或负数，已排除。", "{n} loans have zero or negative amounts and were excluded."),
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
 "hdr_scale": ("「{col}」的列名说金额以千/百万为单位，已全部乘以 {n}。如果不对，用 --amount-scale 1 重跑。",
               "The column name '{col}' says amounts are in thousands or millions, so they were multiplied by {n}. If that is wrong, rerun with --amount-scale 1."),
 "sci_ids": ("{file} 里 {pct} 的贷款编号是 1.23E+11 这样的科学计数法：Excel 把长编号当成数字改掉了，和其他文件就对不上。请把编号列设成文本再导出（或直接用系统导出的 CSV，不要先用 Excel 打开再保存）。",
             "{pct} of the loan IDs in {file} look like 1.23E+11: Excel turned long IDs into numbers, so they no longer match the other files. Please export the ID column as text (or use the system's CSV directly, without opening and saving it in Excel)."),
 "ids_aligned": ("{file} 里的贷款编号写法和放款表不同（{how}，例如 {ex}），按去掉这些差别后的编号对上了 {n} 笔。请确认是同一套编号。",
                 "Loan IDs in the {file} data are written differently from the loan list ({how}, e.g. {ex}); {n} were matched after ignoring that difference. Please confirm they are the same IDs."),
 "wide_tracker": ("{file} 每期占一组列（{cols}，最多 {n} 期），已转成每期一行再读。", "{file} has one block of columns per installment ({cols}, up to {n} installments); it was turned into one row per installment before reading."),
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
 "id_by_values": ("{file} 没有明显的贷款编号列，按取值判断「{col}」是贷款编号（{pct} 的值能在放款表里找到）。",
                  "{file} has no obvious loan ID column; '{col}' was taken as the loan ID because {pct} of its values match the loans file."),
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
 "ledger_assume": ("没有还款计划，我们按等额（flat）分期反推：每期本金 = 放款金额 ÷ 期数，{how}；应还日 = 放款日之后每月同一天（按周的产品每 7 天，按天的短期产品到期一次还清；有还款频率列写明半月、双周、按周或按天的，按那个间隔）。收款先冲最早一期的利息、再冲本金；一笔付清剩余本金的算提前结清。逾期天数都按这个反推的计划算，和你方真实计划不同的地方会有偏差，请确认还款方式。",
                   "There is no repayment schedule, so we rebuilt one assuming flat installments: principal per installment = amount / number of installments, {how}; due on the disbursement day of each following month (weekly products every 7 days; short daily products as one bullet; where a payment-frequency column says semi-monthly, bi-weekly, weekly or daily, at that spacing). Collections pay the oldest installment's interest first, then principal; one payment covering all remaining principal is treated as an early payoff. Days past due all come from this implied schedule and will be off where your real schedule differs; please confirm how your loans are repaid."),
 "ledger_how_rate": ("每期利息 = 放款金额 × 年利率 × 期限（年）÷ 期数", "interest per installment = amount × annual rate × term in years / number of installments"),
 "ledger_how_norate": ("没有利率，按前置费用（如有）摊到各期，否则只算本金", "with no rate, the upfront fee (if any) is spread over the installments, otherwise principal only"),
 "ledger_how_payments": ("每期应还额取这笔贷款最常见的收款金额（没有可用的利率），多出本金的部分算利息", "the installment is each loan's typical collection (no usable rate); what exceeds principal counts as interest"),
 "ledger_check": ("自检：{n} 笔有 3 次以上收款的贷款里，{pct} 的常见收款额和反推的每期应还额相差不到 10%。低于 70% 说明利率口径或还款方式可能不是 flat，可以用 --ledger-install payments 改按实际收款反推。",
                  "Self-check: for {pct} of {n} loans with 3+ collections, the typical collection is within 10% of the implied installment. Below 70% suggests the rate or repayment method isn't flat; try --ledger-install payments."),
 "ledger_neg": ("收款流水里有 {n} 行金额为 0 或负数（冲正/退款），已和同一天同一笔贷款的收款相抵。请确认冲正怎么记账。", "{n} ledger rows are zero or negative (reversals/refunds); they were netted against the same loan's collections that day. Please confirm how reversals are booked."),
 "ledger_nopay": ("有 {n} 笔贷款（{pct}）在收款流水里一笔收款都没有，按从未还款算逾期。如果流水不全，请补齐。", "{n} loans ({pct}) have no collections at all and are treated as never paid. If the ledger is incomplete, please send the rest."),
 "ledger_payoff": ("有 {n} 笔收款按提前结清处理。", "{n} collections were treated as early payoffs."),
 "ledger_excess": ("有 {n} 笔贷款收到的钱多于反推的全部应还额，多出的部分没有计入（可能是罚息、费用、利率口径不同，或提前结清时你方算的剩余本金比 flat 反推的多）。", "{n} loans collected more than the implied schedule; the excess was ignored (penalties, fees, a different rate, or an early payoff on a larger remaining principal than the flat schedule implies)."),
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
 "status_unknown_days": ("有 {n} 行只写了「逾期」，没写逾期几天，先按逾期 1–30 天算，DPD30+ 可能偏低。", "{n} rows say only 'overdue' with no days; counted as 1–30 days late, so DPD30+ may be understated."),
 "status_scheme": ("状态是五级分类（Kol），按 {scheme} 口径的默认对照表换算成逾期档位，请和你方确认：{table}。（分析师：对照表在 template/kol_mapping.csv，客户确认的版本用 --kol-map 传入。）",
                   "Statuses are collectibility grades (Kol), mapped with the default {scheme} table; please confirm: {table}. (Analyst: table in template/kol_mapping.csv; pass the client's confirmed version with --kol-map.)"),
 "bal_est": ("没有剩余本金，按等额本息还款计划估算（逾期的贷款按欠的期数往回推）。逾期比例按估算余额算，请尽量补剩余本金。",
             "No remaining principal; estimated from an equal-installment schedule (late loans rolled back by the months owed). Please send the remaining principal if you can."),
 "term_plaus": ("期限没写单位，按数值判断为「{unit}」（中位数 {med:g}）。请确认。", "Loan term has no unit; judged to be {unit} from its values (median {med:g}). Please confirm."),
 "term_vals": ("取自期限里写的单位，如「{ex}」", "units written in the term values, e.g. '{ex}'"),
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

def T(key, lang, **kw):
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
_syn("installment", "installment instalment inst angsuran cicilan ansuran hulog hulugan amortization amortisation amort emi")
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
    (r"\blunas|paid ?-?off|fully ?paid|^paid$|closed|^close$|settled|selesai|tutup|complete|bayad ?na|tapos|matured", 99),
    (r"restruktur|restructur|reschedul|penjadwalan ulang|direstrukturisasi|\br/?s\b", 0),
    (r"dalam perhatian khusus|\bdpk\b|special mention", "kol2"),
    (r"kurang lancar|substandard", "kol3"),
    (r"diragukan|doubtful", "kol4"),
    (r"macet|\bbad\b", "kol5"),
    (r"lancar|current|performing|normal|aktif|active|on ?-?time|tepat waktu|berjalan|ongoing|semasa|not ?due|"
     r"belum jatuh tempo|regular|good|maayos|kasalukuyan", 0),
    (r"terlambat|telat|menunggak|tertunggak|overdue|past ?due|delinquent|\blate\b|arrears|nunggak|lewat|atrasado|delayed|"
     r"tindakan|undang|mahkamah|legal|litigation|court|saman|demand letter|\blod\b|kasong|collection agency", -1),
]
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
def norm(s):
    s = str(s).strip().lower()
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    s = re.sub(r"[^0-9a-z]+", "_", s)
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

def detect_header(grid, fields, max_rows=30):
    """Index of the header row: the row whose cells look most like known column names."""
    best, best_i = 0.0, 0
    for i in range(min(max_rows, len(grid))):
        cells = [c for c in grid.iloc[i].tolist() if str(c).strip() and not re.fullmatch(r"[\d.,\s/:-]+", str(c).strip())]
        if len(cells) < 2:
            continue
        sc = sum(1 for c in cells if max(field_score(c, f) for f in fields) >= 0.75) + 0.01 * len(cells)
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
    if h > 0:   # two-row header (group titles merged over sub-columns): blanks in the header row take the cell above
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
                out.append(dict(name=f"{p.name}:{sn}", df=df, hint=hint, sdate=name_date(sn) or name_date(p.stem), header_row=h, enc=None))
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
    v = re.sub(r"[t ]+\d{1,2}[:.]\d{2}([:.]\d{2})?(\.\d+)?\s*(am|pm)?\s*$", "", v.strip())
    v = re.sub(r"(\d)(st|nd|rd|th)\b", r"\1", v).replace(",", " ").replace("'", " ")
    if re.fullmatch(r"\d{5}(\.\d+)?", v) and 20000 <= float(v) <= 60000:
        return ("xl", float(v))
    if re.fullmatch(r"(19|20)\d{6}", v):
        return ("ymd", int(v[:4]), int(v[4:6]), int(v[6:]))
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
    cleaned = {u: _num_clean(u) for u in uniq}
    if kind == "rate":
        for u in uniq:
            ul = u.lower()
            for unit, pat in (("daily", r"hari|harian|day|daily|araw|/\s*d\b"), ("monthly", r"bulan|month|buwan|/\s*mo|\bp\.?m\b|flat"),
                              ("annual", r"tahun|year|annum|\bp\.?a\b|taon|setahun|/\s*yr")):
                if re.search(pat, ul):
                    info["units"][unit] = info["units"].get(unit, 0) + 1
                    break
            cleaned[u] = (re.sub(r"[a-z/.]+$", "", cleaned[u][0]).rstrip("."), cleaned[u][1], cleaned[u][2]) if re.search(r"[a-z]", cleaned[u][0]) else cleaned[u]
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
            ["current", "1-30", "31-60", "61-90", "91-120", "121-150", "151-180", "180+"]
    out = []
    for r in KOL[scheme]["rows"]:
        band = (r["dpd_from"] if r["dpd_to"] == r["dpd_from"] else f"{r['dpd_from']}–{r['dpd_to']}") if r["dpd_to"] else f"{r['dpd_from']}+"
        b = names[int(bucket_of(np.array([float(r["rep_dpd"])]))[0])]
        out.append((f"Kol{r['kol']} {r['name_id']}（{band} 天）→ 按 {r['rep_dpd']} 天算，进「{b}」档") if lang == "zh" else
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
        v = u.lower().strip()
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
    if fld["type"] == "number" and fld["field"] != "is_written_off":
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
    if fld["field"] in ("customer_id", "loan_id"):
        return not looks_names(v)
    if fld["field"] == "payment_frequency":
        return v.astype(str).map(parse_frequency).notna().mean() >= 0.8
    return True

COUNT_LIMIT = {"installment_number": 600, "dpd": 5000, "arrears_months": 120, "loan_term": 2000, "previous_loan_count": 500}
NAME_RE = re.compile(r"^[A-Za-z][A-Za-z.'\-]*(\s+[A-Za-z][A-Za-z.'\-]*){1,5}$")

AGING_BAND_RE = re.compile(r"(?i)^\s*(\d+\s*(-|–|to|s/?d|hingga)\s*\d+|(over|above|>|lebih dari|more than)\s*\d+|\d+\s*\+|\d+\s*(and|&)\s*(above|over)|"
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

HDR_THOUSAND = re.compile(r"(?i)(\(|\s|^)(rp|idr|php|p|rm|myr|usd)?\s*'?000s?\b|\bribu(an)?\b|\bthousands?\b|\(\s*rb\s*\)|\bin\s*k\b|\(\s*k\s*\)")
HDR_MILLION = re.compile(r"(?i)\bjuta(an)?\b|\(\s*jt\s*\)|\bmillions?\b|\(\s*mn\s*\)|\bin\s*m\b|\(\s*m\s*\)")

# columns naming people (field officers, collectors, sales staff) are not used as segments: their values are names
STAFF_HDR = re.compile(r"(^|_)(petugas|officer|collector|kolektor|penagih|agent|ao|cmo|staff|pegawai|karyawan|marketing|sales|surveyor|"
                       r"account_officer|loan_officer|ro|pic|handler|approver|analyst|analis|user|operator|teller|kasir|cashier)(_|$)")

ID_NORMS = [
    ("case and punctuation", lambda x: re.sub(r"[^0-9a-z]", "", x.lower())),
    ("leading zeros", lambda x: re.sub(r"(?<![0-9])0+(?=[0-9])", "", re.sub(r"[^0-9a-z]", "", x.lower()))),
    ("prefix letters and leading zeros", lambda x: (re.sub(r"\D", "", x).lstrip("0") or "0") if len(re.sub(r"\D", "", x)) >= 4 else x.lower()),
]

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
    if re.search(r"repeat|ulang|lama|existing|returning|\bold\b|\bro\b|top ?up|renewal|luma|dati", x):
        return "repeat"
    if re.search(r"\bnew\b|baru|first|bago|fresh|\bntb\b", x):
        return "new"
    yes = x in ("1", "y", "yes", "ya", "true", "t", "oo")
    no = x in ("0", "n", "no", "tidak", "false", "f", "hindi", "bukan")
    if not (yes or no):
        return ""
    h = norm(header)
    flag_new = bool(re.search(r"new|baru|first|bago|pertama", h)) and not re.search(r"repeat|ulang|lama|existing", h)
    return ("new" if yes else "repeat") if flag_new else ("repeat" if yes else "new")

def term_unit_of(v):
    """Unit written in one term value ('25 minggu', '6 bulan', '30 days'), or None."""
    v = str(v).lower()
    for unit, pat in (("days", r"hari|day|araw"), ("weeks", r"minggu|week|linggo|\bwk"), ("months", r"bulan|month|buwan|\bmos?\b|\bbln\b|\bbl\b")):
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
    (r"week|minggu|linggo|mingguan", "weekly", 7),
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
            if c in used or c in pii_cols:
                continue
            s = field_score(c, fld)
            if s >= 0.7 and not (fld["field"] in ("dpd", "arrears_months", "installment_number")
                                 and canon_tokens(c) & {"amount", "balance", "principal", "interest", "fee"}):
                cands.append((s, fld["field"], c))
    for s, f, c in sorted(cands, key=lambda x: -x[0]):
        if f in mapping or c in used or not type_ok(df[c], byname[f]):
            continue
        mapping[f], how[f], score[f] = c, "fuzzy", round(s, 2)
        used.add(c)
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
    if ({"installment_number", "due_date"} & has) and ({"payment_date", "paid_principal", "paid_interest", "due_principal"} & has):
        g.add("repayments")
    if {"dpd", "collectibility", "status"} & has:
        g.add("monthly_snapshot")
    if "repayments" not in g and "payment_date" in has and ({"paid_amount", "paid_principal", "paid_interest"} & has):
        g.add("ledger")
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
        "loan_id": np.repeat(lo["loan_id"].values, n_mob),
        "months_on_book": np.concatenate([np.arange(k) for k in n_mob]) if len(n_mob) else np.array([], int),
    })
    grid["ord"] = np.repeat(lo["orig_ord"].values, n_mob) + grid["months_on_book"]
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
    end = np.minimum(end.astype("int64"), last_ord + 1)
    k = np.clip(end - start, 0, None)
    if k.sum() > 0:
        rid = np.repeat(np.arange(len(ins)), k)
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


def reconstruct_schedule(lo, led, mode="auto", tol=0.01, rtol=0.01):
    """Payment-ledger data (loan list + collections, no schedule): rebuild an implied schedule and allocate the
    collections to it. Schedule = flat installments: principal = amount / n, interest = amount x annual rate x term / 12 / n
    (or the upfront fee spread over n if there is no rate), due on the disbursement day of each following month (weekly /
    daily terms: every 7 days / one bullet). mode 'payments' (or 'auto' without a rate) sizes each loan's installment
    from its typical collection instead. Collections are applied oldest installment first, interest before principal; a
    collection that covers all principal still owed (plus interest already due) closes the loan as an early payoff."""
    st = dict(payoff=0, neg=int((led["amount"] <= 0).sum()), no_pay=0, excess_loans=0, no_term=0, checked=0, match=0.0)
    daily = led.groupby(["loan_id", "payment_date"], as_index=False)["amount"].sum()   # reversals net out on the day
    daily = daily[daily["amount"] > 0]
    pays = {k: g.sort_values("payment_date") for k, g in daily.groupby("loan_id")}
    has_rate = lo["interest_rate"].notna().mean() > 0.5
    use_pay = mode == "payments" or (mode == "auto" and not has_rate)
    st["how"] = "payments" if use_pay else ("rate" if has_rate else "norate")
    rows, n_match, n_check = [], 0, 0
    for r in lo.itertuples(index=False):
        amt, orig = float(r.origination_amount), r.origination_date
        unit, t_orig, term = r.loan_term_unit, r.loan_term_original, r.loan_term
        if not (np.isfinite(term) and term > 0):
            st["no_term"] += 1
            term, t_orig, unit = 1.0, 1.0, "months"
        fq = getattr(r, "freq", None)
        fdays = next((d for _, lab, d in FREQ_WORDS if lab == fq), None) if isinstance(fq, str) else None
        if fq == "bullet":
            n = 1; dues = [orig + pd.Timedelta(days=int(round(term * TERM_DAYS["months"])))]
        elif fdays and fq != "weekly" or (fq == "weekly" and unit != "weeks"):
            # payment frequency column: semi-monthly salary loans, bi-weekly, daily collection, weekly on a term in months
            n = max(int(round(term * TERM_DAYS["months"] / fdays)), 1)
            dues = [(orig + pd.Timedelta(days=fdays * k)).normalize() for k in range(1, n + 1)]
        elif unit == "weeks":
            n = max(int(round(t_orig)), 1); dues = [orig + pd.Timedelta(days=7 * k) for k in range(1, n + 1)]
        elif unit == "days" and t_orig <= 45:
            n = 1; dues = [orig + pd.Timedelta(days=int(round(t_orig)))]
        else:
            n = max(int(round(term)), 1); dues = [orig + pd.DateOffset(months=k) for k in range(1, n + 1)]
        P = pays.get(r.loan_id)
        amounts = P["amount"].values if P is not None else np.array([])
        rate = r.interest_rate if r.interest_rate == r.interest_rate else np.nan
        tot_int = amt * rate / 100 * term / 12 if np.isfinite(rate) else (r.fee_amount if r.fee_amount == r.fee_amount else 0.0)
        if use_pay and len(amounts) >= 2:
            inst = float(np.median(amounts[:-1])) if len(amounts) > 2 else float(np.min(amounts))
            tot_int = max(inst * n - amt, 0.0)
        dp = np.full(n, amt / n); di = np.full(n, tot_int / n)
        if len(amounts) >= 3:        # check: does the implied installment look like what the borrower pays?
            n_check += 1
            n_match += abs(np.median(amounts[:-1]) / (dp[0] + di[0]) - 1) <= 0.1
        pp, pi = np.zeros(n), np.zeros(n)
        settle, touch = [pd.NaT] * n, [pd.NaT] * n
        excess = 0.0
        if P is None:
            st["no_pay"] += 1
        else:
            for d, x in zip(P["payment_date"], amounts):
                d = max(d, orig)
                unpaid_p = (dp - pp).clip(min=0)
                due_now = np.array([du <= d for du in dues])
                owed_i = ((di - pi).clip(min=0) * due_now).sum()
                if unpaid_p.sum() > tol and x >= (unpaid_p.sum() + owed_i) * (1 - rtol) - tol and (~due_now & (unpaid_p > tol)).any():
                    st["payoff"] += 1
                    for j in range(n):
                        add_i = (di[j] - pi[j]) if due_now[j] else 0.0
                        pi[j] += max(add_i, 0); pp[j] = dp[j]
                        if settle[j] is pd.NaT:
                            settle[j] = d
                        touch[j] = d
                    excess += max(x - unpaid_p.sum() - owed_i, 0)
                    continue
                for j in range(n):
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
    return rp, st

# ---------------------------------------------------------------- metrics + charts
def first_look(perf, rp, lo, as_of, min_n=30):
    p = perf.copy()
    p["vintage"] = p["origination_date"].dt.strftime("%Y-%m")
    d30 = BUCKET_COLS[2:]; d90 = BUCKET_COLS[4:]
    vin = p.groupby(["vintage", "months_on_book"]).agg(loans=("loan_id", "size"), orig=("origination_amount", "sum"),
                                                       d30=(d30[0], "size")).reset_index()
    sums = p.groupby(["vintage", "months_on_book"])[d30].sum().sum(axis=1).values
    sums90 = p.groupby(["vintage", "months_on_book"])[d90].sum().sum(axis=1).values
    vin["dpd30p"] = 100 * sums / vin["orig"]
    vin["dpd90p"] = 100 * sums90 / vin["orig"]
    vin = vin.drop(columns="d30")
    vin = vin[vin["loans"] >= min_n]
    # FPD3+ (Lenty: short-paid principal is unpaid; only due months fully past due+3)
    if not len(rp):
        fpd = pd.DataFrame(columns=["due_month", "loans_due", "fpd3"])
        c = p[p["prior_dpd_bucket"] == 0].copy()
        c["cal_month"] = c["observation_date"].dt.strftime("%Y-%m")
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
    c = p[p["prior_dpd_bucket"] == 0].copy()
    c["cal_month"] = c["observation_date"].dt.strftime("%Y-%m")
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
    ap.add_argument("--kol-scheme", default="bank", choices=["bank", "p2p"], help="which rows of the Kol table to use")
    ap.add_argument("--kol-map", default=str(HERE / "template" / "kol_mapping.csv"), help="Kol grade -> DPD table (client-confirmed copy)")
    ap.add_argument("--ledger-install", default="auto", choices=["auto", "rate", "payments"],
                    help="payment-ledger data: installment size from the contract rate (flat) or from each loan's typical payment")
    ap.add_argument("--mapping"); ap.add_argument("--spec", default=str(HERE / "template" / "field_spec.csv"))
    ap.add_argument("--out", default="onboarding_out"); ap.add_argument("--lang", default="zh", choices=["zh", "en"])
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
        w_ = unwide(t["df"])
        if w_ is not None:
            t["df"], blocks_, nk_ = w_
            add("fyi", "wide_tracker", file=t["name"], cols=jn(blocks_), n=nk_)
    mapping_rows, mapping_json = [], {}
    hdr_notes = []
    for t in tables:
        ov = {**override.get(t["hint"] or "", {}), **override.get(t["name"], {})}
        t["map"], t["how"], t["score"], t["pii"], t["unused"] = map_table(t["df"], fields, ov, pii_alias)
        if t["header_row"]:
            hdr_notes.append(T("header_row", L, file=t["name"], n=t["header_row"]))
        if t["enc"] and t["enc"] != "utf-8-sig":
            notes.append(T("encoding", L, file=t["name"], enc=t["enc"]))
    if len(hdr_notes) > 3:
        hdr_notes = [T("header_rows_many", L, n=len(hdr_notes))]
    notes += hdr_notes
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
        add("fyi", "aging_used", file=t["name"], cols=jn(bands), d=d_)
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
    for t in tables:
        t["groups"] = table_groups(t["map"])
        if "loan_id" in t["map"] or not t["groups"] or not known:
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
    sig_n, sig_first = {}, {}
    for t in tables:   # one workbook, many sheets with the same columns (one per month): say each thing once
        sig = (t["name"].split(":")[0], tuple(t["pii"]), tuple(t["unused"][:15]), bool(t["groups"]),
               tuple(sorted((f, c) for f, c in t["map"].items() if t["how"][f] == "fuzzy")))
        t["_sig"] = sig
        sig_n[sig] = sig_n.get(sig, 0) + 1
        sig_first.setdefault(sig, t["name"])
    for t in tables:
        mapping_json[t["name"]] = dict(t["map"])
        if sig_first[t["_sig"]] != t["name"]:
            for f, c in (t["map"].items() if t["groups"] else []):
                mapping_rows.append((t["name"], f, c, t["how"][f], fdef[f]["level"] if f in fdef else "optional"))
            continue
        nm = T("sheets_same", L, file=t["_sig"][0], n=sig_n[t["_sig"]]) if sig_n[t["_sig"]] > 1 else t["name"]
        if t["pii"]:
            add("fyi", "pii_dropped", file=nm, cols=jn(t["pii"]))
        if not t["groups"]:
            add("fyi", "table_skipped", file=nm, cols=jn(list(t["df"].columns[:8])))
            continue
        if t["unused"]:
            add("fyi", "unmapped", file=nm, cols=q(t["unused"][:15]))
        fz = [(f, c) for f, c in t["map"].items() if t["how"][f] == "fuzzy"]
        if fz:
            add("confirm", "fuzzy_map", file=nm, pairs=jn([f"{c} → {f}" for f, c in fz]))
        for f, c in t["map"].items():
            mapping_rows.append((t["name"], f, c, t["how"][f], fdef[f]["level"] if f in fdef else "optional"))
    (out / "mapping_used.json").write_text(json.dumps(mapping_json, ensure_ascii=False, indent=2))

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
            for c in t["unused"]:
                if c in t["df"].columns and not c.startswith("_") and not STAFF_HDR.search(norm(c)) and segment_candidate(t["df"][c]):
                    d["seg:" + c] = t["df"][c].astype(str).str.strip()
        d["_tbl"] = t["name"]
        d["_sdate"] = t["sdate"]
        return d
    led_f = ["loan_id", "payment_date", "paid_amount", "paid_principal", "paid_interest"]
    parts = {"loans": [], "repayments": [], "monthly_snapshot": [], "ledger": []}
    for t in tables:
        if "loan_id" not in t["map"]:
            continue
        if "ledger" in t["groups"] and "loans" in t["groups"] and not t["df"][t["map"]["loan_id"]].duplicated().any():
            t["groups"].discard("ledger")      # one row per loan with a last-payment column: a loan list, not a ledger
        if "repayments" in t["groups"] and "loans" not in t["groups"]:
            t["groups"].discard("monthly_snapshot")   # a status column on installment rows is the installment's status
        for g_, fl in (("loans", loan_f), ("repayments", rep_f), ("monthly_snapshot", sn_f), ("ledger", led_f)):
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
    for f in ("loan_term", "interest_rate"):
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
        return next((f["level"] for f in spec[fk] if f["field"] == field), "optional")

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
            add("confirm", "date_ambig", file=fk, field=field, use=("月/日/年" if ex.get("order") == "mdy" else "日/月/年") if L == "zh" else ex.get("order"))
        if ex.get("mixed_order"):
            add("confirm", "date_order_mixed", file=fk, field=field, use=ex["order"])
        if ex.get("mixed_formats"):
            notes.append(T("date_mixed", L, file=fk, field=field, fmt=fmt))
        else:
            notes.append(T("date_fmt", L, file=fk, field=field, fmt=fmt))
        return s, phv

    unit_info = {}
    hdr_scaled = set()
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
            sc = 1e6 if HDR_MILLION.search(hc) else 1e3 if HDR_THOUSAND.search(hc) else 1
            if sc != 1:
                s = s * sc
                key_ = (hc, sc)
                if key_ not in hdr_scaled:
                    hdr_scaled.add(key_)
                    add("confirm", "hdr_scale", col=hc, n=f"{sc:,.0f}")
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
    for opt in ("product", "channel", "risk_grade", "customer_type", "customer_id", "currency", "term_unit", "rate_unit"):
        lo[opt] = col("loans", opt).astype(str).str.strip() if has("loans", opt) else ""
    seg_cols = [c for c in raw["loans"].columns if c.startswith("seg:") and raw["loans"][c].fillna("").ne("").mean() >= 0.8][:3]
    for c in seg_cols:
        lo[c] = raw["loans"][c].fillna("").values
    if seg_cols:
        notes.append(T("seg_cols", L, cols=q([c[4:] for c in seg_cols])))
    lo["freq"] = col("loans", "payment_frequency").map(parse_frequency) if has("loans", "payment_frequency") else None
    if lo["freq"].notna().any():
        fc = lo["freq"].value_counts(normalize=True)
        notes.append(T("freq_col", L, col=origcol.get("payment_frequency", "payment_frequency"),
                       freq=jn([f"{FREQ_ZH.get(k, k) if L == 'zh' else k} {v:.0%}" for k, v in fc.head(3).items()])))
    lo["writeoff_date"] = dates("loans", "writeoff_date")[0] if has("loans", "writeoff_date") else pd.NaT
    lo["application_date"] = dates("loans", "application_date")[0] if has("loans", "application_date") else pd.NaT
    lo["_tbl"] = raw["loans"]["_tbl"].values
    # duplicates: the same loan repeated (several sheets, one row per installment) is fine if it agrees
    dmask = lo["loan_id"].duplicated(keep=False)
    if dmask.any():
        keyed = lo.loc[dmask, ["loan_id", "origination_date", "origination_amount"]].copy()
        keyed["origination_amount"] = keyed["origination_amount"].round(0)
        conflict = keyed.drop_duplicates().duplicated("loan_id").sum()
        if conflict:
            add("must", "dup_key", file="loans", n=f"{conflict:,}", key="loan_id")
        elif not combined:
            add("fyi", "dup_same", n=f"{int(lo['loan_id'].duplicated().sum()):,}")
    loans_in = int(lo["loan_id"].nunique())
    bad_amt = (lo.drop_duplicates("loan_id")["origination_amount"].fillna(0) <= 0).sum()
    if bad_amt:
        add("confirm", "nonpos_amt", n=f"{bad_amt:,}")
    lo = lo[(lo["origination_amount"] > 0) & lo["origination_date"].notna()].drop_duplicates("loan_id").reset_index(drop=True)

    rp = pd.DataFrame(columns=["loan_id", "installment_number", "due_date", "due_principal", "due_interest", "payment_date",
                               "paid_principal", "paid_interest", "origination_date", "pay_ok"])
    sn = None
    led = None
    if level == "ledger":
        G = "ledger"
        led = pd.DataFrame({"loan_id": col(G, "loan_id").astype(str).str.strip()})
        led["payment_date"], _ = dates(G, "payment_date")
        amt = nums(G, "paid_amount") if has(G, "paid_amount") else pd.Series(np.nan, index=led.index)
        pi = sum(nums(G, f, 0.0) for f in ("paid_principal", "paid_interest") if has(G, f))
        led["amount"] = amt.fillna(pi if not isinstance(pi, int) else 0.0) * a.amount_scale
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
        if paid_from == "amount":
            tot = nums(R, "paid_amount", 0.0) * a.amount_scale
            pint = nums(R, "paid_interest", 0.0) * a.amount_scale if has(R, "paid_interest") else np.minimum(tot, rp["due_interest"])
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
            rp["paid_principal"] = nums(R, "paid_principal", 0.0) * a.amount_scale
            rp["paid_interest"] = nums(R, "paid_interest", 0.0) * a.amount_scale
        ph_vals = [v for v in ph_vals if v]
        if ph_vals:
            notes.append(T("unpaid_marker", L, vals=", ".join(repr(v) for v in ph_vals)))
        dupr = rp.duplicated(["loan_id", "installment_number"]).sum()
        if dupr:
            full_dup = rp.duplicated().sum()
            if dupr > full_dup:
                add("must", "dup_key", file=R, n=f"{dupr - full_dup:,}", key="(loan_id, installment_number)")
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
        sn["dpd"] = nums(S, "dpd") if has(S, "dpd") else np.nan
        if not has(S, "dpd") and has(S, "arrears_months"):
            am = nums(S, "arrears_months")
            sn["dpd"] = np.where(am > 0, am * 30 - 15, np.where(am.notna(), 0, np.nan))
            add("confirm", "arrears_months", col=origcol.get("arrears_months", "arrears_months"))
        sb = pd.Series(np.nan, index=sn.index); wo = pd.Series(False, index=sn.index)
        n_unk = 0
        for f_, kn in (("status", False), ("collectibility", True)):
            if not has(S, f_):
                continue
            b_, w_, u_, blank_ = parse_status(col(S, f_), a.kol_scheme, kol_numbers=kn)
            unrec = b_.isna() & ~blank_ & ~col(S, f_).str.contains(CANCEL_RE, na=False)
            if unrec.any() and not has(S, "dpd"):
                vals_ = col(S, f_)[unrec].value_counts().head(5).index.tolist()
                add("confirm" if unrec.mean() < 0.2 else "must", "status_unrec", file=tables_label(raw[S]["_tbl"], L), n=f"{int(unrec.sum()):,}",
                    pct=pct(int(unrec.sum()), len(b_)), vals=q(vals_))
            if not has(S, "dpd") and (kn or col(S, f_).str.contains(r"(?i)\bkol|lancar|macet|diragukan|perhatian").mean() > 0.3):
                add("confirm", "status_scheme", scheme=a.kol_scheme, table=kol_text(a.kol_scheme, L))
            sb = sb.fillna(b_); wo = wo | w_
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
        sn["bal"] = nums(S, "outstanding_principal") * a.amount_scale if has(S, "outstanding_principal") else np.nan
        sn["int_paid"] = nums(S, "paid_interest_month") * a.amount_scale if has(S, "paid_interest_month") else np.nan
        if has(S, "status"):   # cancelled / rejected / void loans were never really lent: leave them out
            canc = col(S, "status").str.contains(CANCEL_RE, na=False)
            cids = set(sn.loc[canc.values, "loan_id"])
            if cids:
                add("fyi", "cancelled", n=f"{len(cids):,}", vals=q(col(S, "status")[canc].value_counts().head(3).index.tolist()))
                sn = sn[~sn["loan_id"].isin(cids)]
                lo = lo[~lo["loan_id"].isin(cids)].reset_index(drop=True)
        unrec_ids = set(sn.loc[sn["bucket"].isna() & sn["dpd"].isna(), "loan_id"])
        sn = sn[~sn["loan_id"].isin(unrec_ids)]
        if unrec_ids:
            lo = lo[~lo["loan_id"].isin(unrec_ids)].reset_index(drop=True)
        if lo.empty:
            add("must", "no_loans_left", why="status not recognised" if L == "en" else "状态认不出来")
            return finish(a, out, L, issues, notes, mapping_rows, None, ready=False)

    # ---- as-of date
    if a.as_of:
        as_of, how = pd.Timestamp(a.as_of), ("--as-of" if L == "en" else "命令行指定")
    elif level == "full" and has("repayments", "as_of_date"):
        s, *_ = parse_dates(col("repayments", "as_of_date"), a.date_order)
        as_of, how = s.mode().iloc[0], ("as_of_date column" if L == "en" else "取自数据截止日字段")
    elif level == "snapshots" and sn["snapshot_date"].notna().any():
        as_of, how = sn["snapshot_date"].max(), ("latest status date" if L == "en" else "取最新的状态日期")
    else:
        cands = [lo["origination_date"].max()] + ([rp["payment_date"].max()] if level == "full" else []) + \
                ([led["payment_date"].max()] if level == "ledger" else [])
        as_of = max(c for c in cands if pd.notna(c))
        how = "latest date in the data" if L == "en" else "取数据里最晚的日期"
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
                add("confirm", "ids_aligned", file=nm, n=f"{len(mp_):,}", how=how_,
                    ex=f"{next(iter(mp_))} → {mp_[next(iter(mp_))]}")
    ids = set(lo["loan_id"])
    if level == "full":
        # ---- link checks
        orphan = (~rp["loan_id"].isin(ids))
        if orphan.any():
            add("fyi", "orphan_rep", n=f"{rp.loc[orphan, 'loan_id'].nunique():,}")
        rp = rp[~orphan]
        has_rep = lo["loan_id"].isin(set(rp["loan_id"]))
        if (~has_rep).any():
            add("must" if (~has_rep).mean() > 0.05 else "confirm", "no_rep", n=f"{(~has_rep).sum():,}", pct=pct((~has_rep).sum(), len(lo)))
        lo = lo[has_rep]
        if lo.empty:
            add("must", "no_loans_left", why="no loan has repayment rows" if L == "en" else "没有一笔贷款有还款记录")
            return finish(a, out, L, issues, notes, mapping_rows, None, ready=False)
        first = rp.loc[rp["installment_number"] == 1, "loan_id"]
        nf = (~lo["loan_id"].isin(set(first))).sum()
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
        if orphan.any():
            add("fyi", "orphan_rep", n=f"{sn.loc[orphan, 'loan_id'].nunique():,}")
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
    if a.term_unit != "auto":
        tunit, thow = a.term_unit, "--term-unit"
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
    notes.append(T("term_unit", L, unit=tunit, how=thow))
    lo["loan_term_unit"] = tunit
    if a.term_unit == "auto":
        # mixed books (weekly group loans next to monthly loans): each loan keeps the unit its own row gives
        per = tu_col.where(tu_col.notna(), lo["_tu_val"] if "_tu_val" in lo else None)
        if per is not None and per.dropna().nunique() > 1:
            lo["loan_term_unit"] = per.fillna(tunit)
            mix = lo["loan_term_unit"].value_counts(normalize=True)
            notes.append(T("term_mixed", L, mix=jn([f"{k} {v:.0%}" for k, v in mix.items()])))
    lo["loan_term"] = (lo["loan_term_original"] * lo["loan_term_unit"].map(TERM_DAYS) / TERM_DAYS["months"]).round(2)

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
        led = led[~orphan]
        late_pay = led["payment_date"] > as_of
        if late_pay.any():
            add("confirm", "paid_after_asof", n=f"{late_pay.sum():,}")
        led = led[~late_pay]
        rp, lst = reconstruct_schedule(lo, led, a.ledger_install)
        rp = rp.merge(lo[["loan_id", "origination_date"]], on="loan_id", how="left")
        rp["pay_ok"] = rp["payment_date"].notna()
        add("confirm", "ledger_assume", how=T("ledger_how_" + lst["how"], L))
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
    if level in ("full", "ledger"):
        perf = build_performance(lo, rp, as_of, last_ord, a.writeoff_dpd)
        if sn is not None and len(sn):
            ss = sn.assign(ord=mord(sn["snapshot_date"].fillna(as_of)).astype("int64")).merge(lo[["loan_id", "orig_ord"]], on="loan_id")
            ss["months_on_book"] = ss["ord"] - ss["orig_ord"]
            ss["current_dpd_bucket"] = np.where((ss["bal"].fillna(1) <= 0.01) & ~ss["wo"], 99, ss["bucket"])
            cmp_ = perf.merge(ss[["loan_id", "months_on_book", "bal", "current_dpd_bucket"]],
                              on=["loan_id", "months_on_book"], suffixes=("", "_snap"))
            if len(cmp_):
                bal = ((cmp_["outstanding_balance"] - cmp_["bal"]).abs() <= 1).mean() if cmp_["bal"].notna().any() else float("nan")
                bkt = (cmp_["current_dpd_bucket"] == cmp_["current_dpd_bucket_snap"]).mean()
                snap_note = T("snapshot_agree", L, bal=f"{100 * bal:.1f}%", bkt=f"{100 * bkt:.1f}%")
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
    po = perf.copy()
    po["origination_date"] = dstr(po["origination_date"]); po["observation_date"] = dstr(po["observation_date"])
    po[PERF_COLS].to_csv(out / "performance_monthly.csv", index=False)
    (out / "create_tables.sql").write_text(DDL)

    # ---- health checks + first look
    vin, fpd, cm = first_look(perf, rp, lo, as_of)
    mc = markup_check(perf, lo) if level == "full" else None
    live = perf[perf["months_on_book"].eq(perf.groupby("loan_id")["months_on_book"].transform("max"))]
    live = live[live["observation_date"].dt.to_period("M").eq(month_end([last_ord])[0].to_period("M"))]
    stock = {b: float(live[b].sum()) for b in BUCKET_COLS}
    health = {
        "data_level": level, "interest_data": has_int, "country_guess": country_guess,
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
    chk = {"ready": ready, "issues": [{"level": l, "text": t} for l, t in issues], "notes": list(dict.fromkeys(notes))}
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
