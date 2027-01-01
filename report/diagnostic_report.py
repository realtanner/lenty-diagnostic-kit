#!/usr/bin/env python3
"""Lenty portfolio diagnostic: client report generator (v0.2, 2026-12-22, internal tool).

Turns a lender's mapped data (the output folder of ../lenty_onboard.py) into the client-facing
diagnostic report: Markdown + PDF, in English, Chinese or Indonesian (--lang id), plus internal analyst notes.

Usage
  # one step: map the raw files and build the report
  python3 -I diagnostic_report.py --loans LOANS --repayments REPAYMENTS --country ID \
      --client "Lender name" --lang en --out OUT_DIR [--currency IDR] [lenty_onboard options after --onboard-args]
  # messy exports: --data FILES... (each table's kind detected), or --loans LOANS --snapshot STATUS_FILES...
  # when there is no repayment history; the report then leaves out what that data can't support (FPD, curves)
  # or from an existing onboarding folder (run lenty_onboard.py with the same --lang)
  python3 -I diagnostic_report.py --onboard-dir ONBOARD_OUT --country ID --client "Lender name" --out OUT_DIR

Outputs in OUT_DIR
  diagnostic-report-<lang>.md / .pdf   the client report (aggregates only, cells under --min-n loans hidden)
  charts/*.png                         charts used by the report
  tables/*.csv                         every table behind the report, for checking and re-use
  analyst-notes.md                     internal: what to check and edit before sending (never send)
Section 7 gives each recommendation a how-to (next_steps.py) and appendix B the queries it points to.

Definitions follow Lenty's semantic layer: dollar-based point-in-time Vintage DPD rates
(balance at MOB / amount originated, charged-off balance kept in 90+), portfolio 90+ ratio excluding
written-off loans (same basis as OJK TWP90), C-M1 and roll rates on balances, FPD by first due month
(complete months only), segment net margin to MOB m = interest collected - 90+ balance - funding cost.
"""
import argparse, json, math, re, shutil, subprocess, sys
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
ONBOARD = HERE.parent / "lenty_onboard.py"
KOL_SCHEMES = ("multifinance", "p2p")   # lender types with their own Kol day bands in template/kol_mapping.csv
BUCKETS = ["balance_current", "balance_dpd_1_30", "balance_dpd_31_60", "balance_dpd_61_90",
           "balance_dpd_91_120", "balance_dpd_121_150", "balance_dpd_151_180", "balance_dpd_180_plus"]
D30, D90 = BUCKETS[2:], BUCKETS[4:]

# ======================================================================== text
S = {
 "en": {
  "title": "Portfolio Diagnostic Report",
  "cover_for": "Prepared for {client}",
  "cover_by": "Lenty AI · {date} · Confidential",
  "cover_scope": "Data: {loans} loans, {amount} originated{cur}, {first} to {last}; performance observed through {obs}.",
  "cover_privacy": "Only aggregated results appear in this report. Cells with fewer than {n} loans are not shown.",
  "h_exec": "1. Executive summary",
  "h_dq": "2. Data read and data quality",
  "h_aq": "3. Asset quality by vintage",
  "h_ew": "4. Early warning: first payment default and roll rates",
  "h_seg": "5. Segment hot spots",
  "h_bm": "6. Comparison with {country}",
  "h_rec": "7. Recommendations",
  "h_next": "8. What a paid first phase would add",
  "h_app": "Appendix A: definitions and method",
  # exec
  "exec_findings": "Key findings",
  "exec_actions": "Recommended actions (details in section 7)",
 "gl_head": "Words used on this page",
  "gl_r90": "90+ ratio: the balance more than 90 days late as a share of everything still owed today (written-off loans left out{twp})",
  "gl_twp": "; the same basis as OJK's TWP90",
  "gl_vin": "vintage: the loans disbursed in one month, followed together",
  "gl_mob": "MOB{m}: month {m} after disbursement (MOB = month on book)",
  "gl_dpd": "DPD90+ / DPD30+: the balance more than 90 / 30 days late, as a share of what that vintage originally lent",
  "gl_fpd": "FPD{k}+: loans whose first installment is still not fully paid {k} days after it fell due",
  "gl_roll": "roll rate: the share of a month's balance that slips one step further behind by the next month (for example from current to 1–30 days late)",
  "hl_bm_above": "Your 90+ ratio is {own} against {bm} for {bmlabel}, so your ratio is higher (worse) than the industry figure.",
  "hl_bm_below": "Your 90+ ratio is {own} against {bm} for {bmlabel}, so your ratio is lower (better) than the industry figure.",
  "hl_bm_near": "Your 90+ ratio is {own}, close to the {bm} for {bmlabel}.",
  "hl_trend_worse": "Recent vintages are performing worse than earlier ones at the same age ({metric} at MOB{mob}: {new} vs {old}).",
  "hl_trend_better": "Recent vintages are performing better than earlier ones at the same age ({metric} at MOB{mob}: {new} vs {old}).",
  "hl_trend_flat": "Recent vintages perform about the same as earlier ones at the same age ({metric} at MOB{mob}: {new} vs {old}).",
  "hl_trend_small": "Recent and earlier vintages are not clearly different at the same age ({metric} at MOB{mob}: {new} vs {old}); with {loans} loans in the comparison, a gap this size is within normal chance variation.",
  "dq_path": "Data path",
  "path_ledger": "loan list + collections ledger (repayment schedule reconstructed)",
  "dq_intro_ledger": "We read a loan list and a ledger of collections in your environment, but no repayment schedule. We mapped them to Lenty's standard tables, rebuilt an implied schedule (see below) and rebuilt month-end performance from it. {nmap} fields were recognised; personal data columns were dropped before any analysis.",
  "dq_ledger_note": "**How the repayment schedule was rebuilt.** Your data has no repayment schedule, so we assumed flat (equal) installments: each installment's principal is the loan amount divided by the number of installments, and its interest is the loan amount times the annual rate times the term in years, divided by the number of installments; installments fall due on the disbursement day of each following month (weekly products every 7 days; where your loan list gives a payment frequency such as semi-monthly, at that spacing). Collections pay the oldest installment's interest first, then its principal; a collection that covers all remaining principal counts as an early payoff. Every past-due figure in this report comes from this implied schedule. Where your real schedule differs (for example declining-balance interest, grace periods or rescheduled loans), days past due and balances will differ; we can rerun with your actual schedule.",
  "dq_ledger_head": "**How the repayment schedule was rebuilt.**",
  "dq_ledger_tail": "We can rerun with your actual schedule.",
  "rec_hist_b_ledger": "This diagnostic rebuilt the repayment schedule from your collections under an assumed installment pattern (see section 2). Your actual schedule (due dates and amounts per installment) would remove that assumption and make days past due exact.",
  "path_full": "full repayment history", "path_snapshots": "monthly loan status, no installment history", "path_status_only": "current loan status only",
  "ew_no_fpd": "First payment default needs installment-level repayment history, which this data does not include, so it is not shown.",
  "ew_fpd_small": "No month yet has {n} or more loans with a first installment due, so first payment default is not shown; a rate on fewer loans would mostly be chance.",
  "aq_small": "No monthly batch has {n} or more loans yet, so the vintage table is left out; a rate on fewer loans would mostly be chance. The whole-book figures are in section 6.",
  "seg_small": "Comparing segments needs at least 300 loans that are three months or older. This book has fewer, so the section is left empty for now.",
  "ew_no_roll": "Roll rates need loan status in at least two consecutive months, which this data does not include.",
 "ew_fpd_pooled": " Taking all months together, {fpd} of the {n} loans whose first installment has fallen due were still not fully paid {k} days later.",
 "ew_roll_small": "Each month fewer than {n} loans sit in each delinquency step, so monthly roll rates are not shown.",
 "ew_roll_pooled": " Over the last six months together, {cm1} of the current balance slipped into 1–30 days late each month (C-M1).",
 "hl_small_book": "Across the whole book: at the last month-end {r30} of the balance still owed was more than 30 days late and {r90} more than 90 days late.{more}",
  "aq_status_intro": "This data shows each loan's status on one date only ({d}), so each vintage appears once, at its current age. Rates are the past-due balance divided by the amount originated. Older vintages have had longer to fall behind, so compare vintages of similar age; full vintage curves need monthly history.",
  "aq_t_mob": "MOB now",
  "ch_vin_now": "Current DPD30+ and DPD90+ by vintage (one status date)",
  "seg_intro_status": "Segments are compared on the {nl} loans ({amt}) at least {mob} months old on the status date, using their {metric} balance on that date. Interest collected is not in this data, so net margin is not shown.",
  "seg_intro_noint": "Segments are compared at MOB{mob}, using the {nl} loans ({amt}) old enough to have reached it. Interest collected is not in this data, so net margin is not shown.",
  "seg_unk": "Without interest data we can't tell whether its price covers the extra risk.",
  "hl_hot_noint": "{seglabel}: {share} of the amount lent but {share90} of the {metric} balance at MOB{mob}, a rate {mult} times the book's.",
  "rec_hotn_t": "Look closely at {seglabel}",
  "rec_hotn_b": "This segment is {share} of the amount lent but {share90} of the {metric} balance at MOB{mob}, at {mult} times the book's rate. With interest collected we could check whether its price covers this; until then, review its approval rules and watch its newest loans.",
  "rec_hist_t": "Send repayment history to complete the picture",
  "rec_sched_t": "Send the actual repayment schedule",
  "rec_hist_b_snapshots": "This diagnostic used monthly loan status only. Installment-level repayment history would add first payment default, the earliest warning signal, and exact yield.",
  "rec_hist_b_status_only": "This diagnostic used each loan's current status only. Monthly status history or installment-level repayments would add full vintage curves, first payment default and roll rates, which show where losses start.",
  "hl_hot": "{seglabel}: {share} of the amount lent but {share90} of the {metric} balance at MOB{mob}, a rate {mult} times the book's.",
  "hl_hot_cov": "{seglabel}: {mult} times the book's {metric} rate at MOB{mob} ({share90} of the {metric} balance on {share} of the amount), but its price covers it: net margin {net} vs {booknet} for the book.",
  "hl_ew2": "Early warning signals: FPD{k}+ averaged {fpd} over the last {nm} complete months ({fpdtrend}); C-M1 averaged {cm1} and {m12} of the 1-30 days past-due balance rolled on to 31-60 days.",
  "hl_young": " Most of the book is young, though, so this ratio flatters it (see section 6).",
  "bm_coop_note": "There is no public monthly delinquency series for cooperatives (koperasi), so the closest public figure is used: multifinance companies, which also lend in monthly installments over one to three years. P2P platforms lend shorter and riskier, so their TWP90 is shown only as context.",
  "hl_bank_ref": " The reference is for banks; non-bank lenders serve riskier borrowers and usually run higher, so read it as the low end of the range.",
  "hl_too_small": "With {loans} loans, few monthly batches reach {n} loans, so the vintage, segment and early-warning findings are left out rather than reading chance variation as a pattern. Section 6 shows the figures for the whole book, and the findings fill in as the book grows.",
  "ew_pooled": "Last {nm} months, pooled",
  "seg_term_note": "Shorter terms have repaid most of their balance by MOB{mob}, so their past-due rates look lower at the same age. Compare terms with care; they are not used for the hot spots below.",
  "seg_cov": "Its price covers the extra risk.",
  "seg_uncov": "Its price does not cover the extra risk.",
  "hl_nohot": "No single segment stands out: every grade, term and amount band with enough loans sits within 1.3 times the book's {metric} rate at MOB{mob}.",
  "hl_ew": "Early warning signals: FPD{k}+ averaged {fpd} over the last {nm} complete months ({fpdtrend}); on current roll rates, {flow} of each current balance reaches 90+ days within four months.",
  "trend_up": "rising", "trend_down": "falling", "trend_flat": "stable",
  # dq
  "dq_intro_snapshots": "We read loan data and monthly loan status tables in your environment (no installment history), mapped them to Lenty's standard tables and built month-end performance from the monthly status. {nmap} fields were recognised; personal data columns were dropped before any analysis.",
  "dq_intro_status_only": "We read loan data with each loan's current status in your environment (no history), mapped it to Lenty's standard tables and measured delinquency on that one status date. {nmap} fields were recognised; personal data columns were dropped before any analysis.",
  "dq_intro": "We read a loan file and an installment repayment file in your environment, mapped them to Lenty's standard tables and rebuilt month-end performance from the repayment history. {nmap} fields were recognised; personal data columns were dropped before any analysis.",
  "dq_ready": "The data was complete enough to run every part of this report.",
  "dq_notready": "Some required data was missing. Parts of this report may be incomplete; see the points below.",
  "dq_t_item": "Item", "dq_t_val": "Value",
  "dq_loans": "Loans used", "dq_amount": "Amount originated", "dq_period": "Origination period",
  "dq_asof": "Data date", "dq_rows": "Repayment schedule rows", "dq_perf": "Month-end performance rows",
  "dq_rate": "Weighted annual contract rate", "dq_terms": "Main terms", "dq_check": "Interest self-check",
  "dq_check_val": "{implied} implied vs {contract} contract (MOB{mob})",
  "dq_confirm": "Points to confirm with your team",
  "dq_fyi": "For your information",
  "dq_assume": "Assumptions we made",
  "dq_none": "None.",
  # aq
  "aq_intro": "Each row is a vintage (loans originated in the same month). Rates are the past-due balance at a given month on book (MOB) divided by the amount originated, so they are comparable across vintages of different size. Charged-off balance stays in the 90+ figure.",
  "aq_t_vin": "Vintage", "aq_t_loans": "Loans", "aq_t_amt": "Amount",
  "aq_trend_note": "Comparing the {n} most recent vintages that have reached MOB{mob} with the {n} before them: {metric} {new} vs {old}.",
  "ch_vin30": "Vintage DPD30+ (past-due balance / amount originated)",
  "ch_vin90": "Vintage DPD90+ (past-due balance / amount originated)",
  # ew
  "ew_fpd_intro": "First payment default (FPD3+ and FPD{k}+) counts loans whose first installment was not fully paid within 3 or {k} days of its due date, by the month the first installment fell due. Only complete months are shown. FPD3+ mostly measures payment habits; FPD{k}+ is closer to real early default.",
  "ew_t_month": "First due month", "ew_t_due": "Loans due",
  "ew_roll_intro": "Roll rates show how much balance moves one bucket further behind each month. C-M1 is the share of last month's current balance that is 1-30 days past due this month; M1-M2 the share of 1-30 that becomes 31-60, and so on.",
  "ew_t_cal": "Month", "ew_flow": "Multiplying the four average rates of the last {nm} months, {flow} of a current balance reaches 90+ days past due four months later.",
  "ch_fpd": "First payment default by first due month",
  "ch_roll": "Roll rates by calendar month (balance-based)",
  # seg
  "seg_intro": "Segments are compared at MOB{mob}, using the {nl} loans ({amt}) old enough to have reached it. Net margin to MOB{mob} = interest collected to MOB{mob} minus the {metric} balance (treated as loss) minus funding cost at {ftp}% a year, all as a share of the amount originated. It understates lifetime loss but ranks segments reliably.",
  "seg_t_level": "Segment", "seg_t_loans": "Loans", "seg_t_share": "Share of amount", "seg_t_rate": "Avg rate",
  "seg_t_risk": "{metric} at MOB{mob}", "seg_t_mult": "vs book", "seg_t_net": "Net margin to MOB{mob}",
  "seg_book": "Whole book",
  "seg_hot_h": "Hot spots",
  "seg_hot_item": "**{seglabel}**: {share} of the amount, {share90} of the {metric} balance, {mult}× the book's rate; net margin {net} vs {booknet} for the book.",
  "seg_nohot": "No segment with at least 5% of the amount runs above 1.3 times the book's {metric} rate.",
  "seg_cool_h": "Room to grow",
  "seg_cool_item": "**{seglabel}**: {mult}× the book's {metric} rate with net margin {net}, above the book's {booknet}.",
  "dim_risk_grade": "Risk grade", "dim_term": "Term", "dim_amount": "Loan amount", "dim_product": "Product",
  "dim_channel": "Channel", "dim_customer_tenure": "New or repeat customer",
  "term_lvl": "{t:g} months", "other": "Other", "term_lvl_weeks": "{t:g} weeks", "term_lvl_days": "{t:g} days",
  "ch_seg": "{metric} at MOB{mob} by {dim}",
  # benchmark
  "bm_intro": "Industry figures come from {source}. {note}",
  "bm_t_metric": "Measure", "bm_t_val": "Value",
  "bm_own": "Your book, 90+ ratio, {month}",
  "bm_own30": "Your book, 30+ ratio, {month}",
  "bm_own_growth": "Your book, outstanding balance growth over 12 months to {month}",
  "bm_gap_flag": "Your 90+ ratio is {gap} points {dir} the {line}.",
  "bm_cap_row": "Your loans priced above {cap}% a year, share of amount lent",
  "bm_cap_note": "{share} of the amount you lent carries a contract rate above {cap}% a year, {label}. Check which of these loans the cap applies to; for loans it covers, every segment's margin needs to work at {cap}% or below.",
  "rec_cap_t": "Check pricing against the {cap}% cap",
  "rec_cap_b": "{share} of the amount lent is priced above {cap}% a year. Confirm which loans the cap covers, then recompute each segment's net margin at {cap}% to see which segments still earn a return after losses.",
  "above": "above", "below": "below",
  "bm_growth_warn": "Your outstanding balance grew {g} in the last 12 months. In a fast-growing book most loans are too young to have gone 90+ days late, so the stock ratio flatters you; the vintage view in section 3 is the fairer comparison.",
  "bm_date_warn": "Your data ends in {own}, while the industry figures are for {bm}. The comparison shows the size of the gap, not today's position.",
  "ch_bm": "Your 90+ ratio by month, with industry reference lines",
  "ch_p1": "Your 90+ ratio, last {n} months", "ch_p1_vin": "DPD30+ at MOB3 by vintage",
  "bm_line": "Industry, {m}",
  # recs
  "rec_hot_t": "Tighten or reprice {seglabel}",
  "rec_hot_b": "This segment is {share} of the amount lent but {share90} of the {metric} balance at MOB{mob}, at {mult} times the book's rate, and its net margin ({net}) is below the book's ({booknet}), so the price does not cover the risk. Test a stricter cut-off or a higher price on new loans in this segment for one or two months and compare its MOB3 DPD30+ with the rest of the book.",
  "rec_neg_t": "Stop or reprice {seglabel}",
  "rec_neg_b": "After losses and funding cost this segment earns {net} of the amount lent by MOB{mob}, against {booknet} for the book. Either price it to at least break even or stop new lending in it.",
  "rec_cool_t": "Grow {seglabel}",
  "rec_cool_b": "This segment's {metric} rate is {mult} times the book's and its net margin ({net}) is above the book's ({booknet}). It can take a larger share of new lending with little added risk; raise limits or marketing here first.",
  "rec_vin_t": "Find out what changed in the recent vintages",
  "rec_vin_b": "{metric} at MOB{mob} is {new} for the latest vintages against {old} before. Compare channel, product and score mix between the two groups and check whether a policy or model change lines up with the turn.",
  "rec_roll_t": "Act earlier in collections",
  "rec_roll_b": "{rate} of the 1-30 days past-due balance rolls on to 31-60 days. Contacting borrowers in the first days after the due date usually costs little and is where most of the cure happens; track M1-M2 monthly as the result.",
  "rec_fpd_t": "Review onboarding and fraud checks for recent months",
  "rec_fpd_b": "FPD{k}+ rose from {old} to {new} over the last {nm} complete months. First-payment defaults usually point to identity, fraud or affordability checks at onboarding rather than to collections.",
  "rec_flag_t": "Plan for the {line}",
  "rec_flag_b": "Your 90+ ratio is {own}, {gap} points from the line. Track it monthly together with the vintage view and agree in advance which segments to slow if it gets within one point.",
  "rec_flag_above_t": "Bring the 90+ ratio back under the {line}",
  "rec_flag_above_b": "Your 90+ ratio is {own}, already {gap} points above the line. Slow new lending in the weakest segments (section 5), move collections earlier, and track the ratio monthly with the vintage view until it is back under the line.",
  "rec_growth_t": "Manage risk by vintage, not by the month-end ratio",
  "rec_growth_b": "The book grew {g} in a year, so the month-end 90+ ratio ({own}) mostly reflects young loans. Use vintage DPD90+ at MOB6 and MOB12 as the main risk targets and report the month-end ratio alongside them.",
  "rec_data_t": "Agree the data definitions with your team",
  "rec_data_b": "{n} points in section 2 need confirming, for example: {first} Settling them makes the monthly figures stable enough to run every month.",
  "rec_mon_t": "Track three early indicators every month",
  "rec_mon_b": "MOB3 DPD30+ by vintage, FPD{k}+ by first due month and C-M1 respond within one to three months of a change in underwriting, well before the 90+ figures move.",
  # next
  "next_intro": "This diagnostic is a one-time view. A first phase of paid service turns it into a monthly routine run in your own environment, so your risk team sees every month which segments are getting worse and which can grow.",
  "next_m1": "**Month 1:** monthly portfolio monitoring report (vintages, FPD, roll rates, distance to the regulatory line) and a worked plan for recommendation 1, such as a back-test of the score or price change.",
  "next_m2": "**Month 2:** monthly monitoring, plus a pricing and approval rehearsal under rate caps or new rules, by segment.",
  "next_m3": "**Month 3:** monthly monitoring, plus one topic you choose (for example collections strategy or channel return), and a review with a proposal for the year.",
  "next_how": "Same way of working as the diagnostic: your analysts use Claude with Lenty in your environment, read-only, and only aggregated results reach the AI. Lenty keeps a set of metric definitions agreed with you, so by month 3 your analysts can run the monthly monitoring on their own. One 45-minute review meeting a month.",
  "next_price": "First phase: USD 1,500 a month for 3 months, paid monthly, and you can stop at any month end.",
  "next_cta": "Reply to this report or write to eric@lentyai.com to discuss.",
  "h_next_ss": "8. Next step: a free review with a Lenty analyst",
  "ss_intro": "This report was drafted automatically from your files, by rules that don't know your business. In a free 2-week diagnostic, a Lenty analyst works through it with your team: checks every assumption in section 2 with you, adds the cuts that matter for your products (for example risk grade × term, or channel × new and repeat customers), and turns the recommendations into a short action plan.",
  "ss_how": "Same way of working as this report: the analysis runs in your environment, read-only, and your loan data stays with you. One short kick-off call and one 45-minute readout. Free for our first lenders, with no obligation to continue.",
  "ss_cta": "Write to eric@lentyai.com to book it, or request it at https://lentyai.com/?utm_source=kit-report#apply.",
  # appendix
  "app_items": [
   "**Vintage DPD30+ / DPD90+:** balance more than 30 / 90 days past due at a given month on book, divided by the amount originated in that vintage. Point-in-time, balance-based; charged-off balance stays in 90+.",
   "**Month on book (MOB):** MOB0 is the month-end of the origination month.",
   "**90+ ratio (portfolio):** balance more than 90 days past due divided by outstanding balance, excluding written-off loans. Same basis as OJK's TWP90.",
   "**Write-off rule:** a loan is treated as written off at the first month-end more than {wo} days past due, unless your data gives a write-off date.",
   "**FPD{k}+:** first installment not fully paid within {k} days of its due date, by first due month; months not yet complete are left out.",
   "**Roll rates:** balance moving one bucket further behind from one month-end to the next, divided by the balance in the earlier bucket last month.",
   "**Partly paid installments** count as unpaid and keep ageing.",
   "**Net margin to MOB m:** interest collected to MOB m, minus the 90+ balance at MOB m, minus funding cost (annual rate × cumulative month-end balance ÷ 12), all over the amount originated.",
   "**Privacy:** all figures are aggregates; cells with fewer than {n} loans are not shown.",
  ],
 },
 "zh": {
  "title": "资产组合诊断报告",
  "cover_for": "{client}",
  "cover_by": "Lenty AI · {date} · 保密",
  "cover_scope": "数据：{loans} 笔贷款，放款 {amount}{cur}，放款月份 {first} 至 {last}；表现观察到 {obs}。",
  "cover_privacy": "报告只含聚合结果，少于 {n} 笔的格子不展示。",
  "h_exec": "1. 一页结论",
  "h_dq": "2. 数据读取与数据质量",
  "h_aq": "3. 资产质量（按放款批次）",
  "h_ew": "4. 早期预警：首期违约和迁徙率",
  "h_seg": "5. 客群热点",
  "h_bm": "6. 与{country}行业对比",
  "h_rec": "7. 建议",
  "h_next": "8. 首期服务能增加什么",
  "h_app": "附录 A：口径和方法",
  "exec_findings": "主要发现",
  "exec_actions": "建议（详见第 7 节）",
 "gl_head": "这一页用到的词",
  "gl_r90": "90+ 比例：逾期超过 90 天的余额占现在所有在贷余额的比例（不含已核销{twp}）",
  "gl_twp": "，和 OJK 的 TWP90 同口径",
  "gl_vin": "批次：同一个月放出去的贷款，放在一起跟踪",
  "gl_mob": "MOB{m}：放款后第 {m} 个月（MOB 即账龄，放款后第几个月）",
  "gl_dpd": "DPD90+ / DPD30+：逾期超过 90 / 30 天的余额，占这一批当初放款额的比例",
  "gl_fpd": "FPD{k}+：第一期到期 {k} 天后还没还清的贷款占比",
  "gl_roll": "迁徙率：每月有多少余额到下个月又往后滚了一档（比如从正常滚到逾期 1–30 天）",
  "hl_bm_above": "你方 90+ 比例 {own}，行业参照（{bmlabel}）是 {bm}，你方比例高于行业（更差）。",
  "hl_bm_below": "你方 90+ 比例 {own}，行业参照（{bmlabel}）是 {bm}，你方比例低于行业（更好）。",
  "hl_bm_near": "你方 90+ 比例 {own}，和行业参照（{bmlabel}）的 {bm} 接近。",
  "hl_trend_worse": "近期批次比早期批次在同一账龄上更差（MOB{mob} {metric}：{new} 对 {old}）。",
  "hl_trend_better": "近期批次比早期批次在同一账龄上更好（MOB{mob} {metric}：{new} 对 {old}）。",
  "hl_trend_flat": "近期批次和早期批次在同一账龄上差不多（MOB{mob} {metric}：{new} 对 {old}）。",
  "hl_trend_small": "近期批次和早期批次在同一账龄上看不出明显差别（MOB{mob} {metric}：{new} 对 {old}）；参与比较的只有 {loans} 笔，这么大的差距在正常的随机波动范围内。",
  "dq_path": "数据路径",
  "path_ledger": "贷款清单 + 收款流水（还款计划为反推）",
  "dq_intro_ledger": "我们在你方环境里读取了贷款清单和收款流水，没有还款计划。映射到 Lenty 标准表后，先反推了还款计划（见下），再用它重建月末表现。共认出 {nmap} 个字段；个人信息列在分析前已丢弃。",
  "dq_ledger_note": "**还款计划是怎么反推的。** 你方数据里没有还款计划，我们按等额（flat）分期假设：每期本金 = 放款金额 ÷ 期数，每期利息 = 放款金额 × 年利率 × 期限（年）÷ 期数；应还日为放款日之后每月的同一天（按周的产品每 7 天；放款表写明还款频率的，例如半月一期，按那个间隔）。收款先冲最早一期的利息、再冲本金；一笔付清剩余本金的算提前结清。本报告里所有逾期数字都基于这个反推的计划；你方实际计划不同的地方（例如按剩余本金计息、宽限期、展期）逾期天数和余额会有偏差，拿到实际还款计划后可以重跑。",
  "dq_ledger_head": "**还款计划是怎么反推的。**",
  "dq_ledger_tail": "拿到实际还款计划后可以重跑。",
  "rec_hist_b_ledger": "这次诊断是用收款流水反推还款计划算的（假设见第 2 节）。提供实际还款计划（每期应还日和应还金额）就能去掉这个假设，逾期天数会更准。",
  "path_full": "完整还款记录", "path_snapshots": "每月贷款状态（没有逐期还款记录）", "path_status_only": "只有贷款当前状态",
  "ew_no_fpd": "首期违约需要逐期的还款记录，这份数据里没有，所以这一节不列。",
  "ew_fpd_small": "还没有哪个月首期到期的贷款达到 {n} 笔，所以先不列首期违约；笔数太少时比例多半是偶然。",
  "aq_small": "还没有哪个月的放款批次达到 {n} 笔，所以批次表先不列；笔数太少时比例多半是偶然。全盘数字见第 6 节。",
  "seg_small": "客群对比需要至少 300 笔放款满 3 个月的贷款，这份数据还不够，所以这一节先空着。",
  "ew_no_roll": "迁徙率需要至少连续两个月的贷款状态，这份数据里没有。",
 "ew_fpd_pooled": "把所有月份合起来看，首期已到期的 {n} 笔贷款里，{fpd} 在到期 {k} 天后还没还清。",
 "ew_roll_small": "每个月处在同一逾期档的贷款都不到 {n} 笔，所以按月的迁徙率先不列。",
 "ew_roll_pooled": "把最近 6 个月合起来看，每月有 {cm1} 的正常余额滚进逾期 1–30 天（C-M1）。",
 "hl_small_book": "全盘看：最近一个月末，在贷余额里逾期 30 天以上的占 {r30}，90 天以上的占 {r90}。{more}",
  "aq_status_intro": "这份数据只有每笔贷款在一个日期（{d}）的状态，所以每个批次只出现一次，对应它现在的账龄。比例 = 逾期余额 ÷ 放款金额。老批次逾期的时间更长，只宜和账龄相近的批次比较；完整的批次曲线需要月度历史数据。",
  "aq_t_mob": "当前账龄",
  "ch_vin_now": "各批次当前 DPD30+ 和 DPD90+（同一状态日）",
  "seg_intro_status": "客群比较用状态日账龄至少 {mob} 个月的 {nl} 笔贷款（{amt}），看它们在状态日的{metric}余额。数据里没有实收利息，所以不列净利差。",
  "seg_intro_noint": "客群在 MOB{mob} 比较，用已到这个账龄的 {nl} 笔贷款（{amt}）。数据里没有实收利息，所以不列净利差。",
  "seg_unk": "没有利息数据，判断不了定价是否覆盖了多出的风险。",
  "hl_hot_noint": "{seglabel}占放款额 {share}，却占 MOB{mob} {metric}余额的 {share90}，比例是全盘的 {mult} 倍。",
  "rec_hotn_t": "重点看一下：{seglabel}",
  "rec_hotn_b": "它占放款额 {share}，却占 MOB{mob} {metric}余额的 {share90}，是全盘的 {mult} 倍。有了实收利息就能判断定价是否覆盖风险；在那之前，建议复查这个客群的准入规则，盯住它最新放出的贷款。",
  "rec_hist_t": "补上还款记录，诊断会更完整",
  "rec_sched_t": "提供实际还款计划",
  "rec_hist_b_snapshots": "这次诊断只用了每月贷款状态。补上逐期还款记录，可以加上最早的预警信号首期违约（FPD），收益也会更准。",
  "rec_hist_b_status_only": "这次诊断只用了每笔贷款的当前状态。补上每月状态历史或逐期还款记录，可以出完整的批次曲线、首期违约和迁徙率，看清损失从哪里开始。",
  "hl_hot": "{seglabel}占放款额 {share}，却占 MOB{mob} {metric}余额的 {share90}，比例是全盘的 {mult} 倍。",
  "hl_hot_cov": "{seglabel}的 MOB{mob} {metric}是全盘的 {mult} 倍（放款额占 {share}，{metric}余额占 {share90}），但定价覆盖了风险：净利差 {net}，全盘 {booknet}。",
  "hl_ew2": "早期信号：最近 {nm} 个完整月 FPD{k}+ 平均 {fpd}（{fpdtrend}）；C-M1 平均 {cm1}，逾期 1–30 天的余额有 {m12} 滚到 31–60 天。",
  "hl_young": "不过盘子大部分是新贷款，这个比例偏好看（见第 6 节）。",
  "bm_coop_note": "合作社（koperasi）没有公开的月度逾期数据，这里用最接近的公开数字：多融资公司（同样是 1–3 年按月分期）。P2P 平台期限更短、风险更高，它的 TWP90 只作背景参考。",
  "hl_bank_ref": "这个参照是银行口径；非银行放贷机构的客群风险更高，比例通常也更高，可以把它当作下限来看。",
  "hl_too_small": "你方共 {loans} 笔贷款，能凑够 {n} 笔的月度批次很少，所以批次、客群和早期预警的结论先不下，免得把偶然波动当成规律。第 6 节有全盘数字，贷款量上来后这些结论会自动补上。",
  "ew_pooled": "最近 {nm} 个月合计",
  "seg_term_note": "期限短的贷款到 MOB{mob} 已经还掉大部分余额，同账龄下逾期率天然偏低。期限之间的比较要谨慎，下面的热点不按期限挑。",
  "seg_cov": "定价覆盖了多出的风险。",
  "seg_uncov": "定价没有覆盖多出的风险。",
  "hl_nohot": "没有特别突出的客群：笔数够的评级、期限、额度段，MOB{mob} {metric}都在全盘的 1.3 倍以内。",
  "hl_ew": "早期信号：最近 {nm} 个完整月 FPD{k}+ 平均 {fpd}（{fpdtrend}）；按当前迁徙率，正常余额中有 {flow} 会在四个月后进入 90+。",
  "trend_up": "在上升", "trend_down": "在下降", "trend_flat": "基本稳定",
  "dq_intro_snapshots": "我们在你方环境里读取了放款数据和每月贷款状态表（没有逐期还款记录），映射到 Lenty 标准表，并用每月状态建了月末表现。共认出 {nmap} 个字段；个人信息列在分析前已丢弃。",
  "dq_intro_status_only": "我们在你方环境里读取了放款数据和每笔贷款的当前状态（没有历史），映射到 Lenty 标准表，在这一个状态日上计算逾期。共认出 {nmap} 个字段；个人信息列在分析前已丢弃。",
  "dq_intro": "我们在你方环境里读取了放款表和分期还款表，映射到 Lenty 标准表，并用还款记录重建了月末表现。共认出 {nmap} 个字段；个人信息列在分析前已丢弃。",
  "dq_ready": "数据足够完成本报告的全部内容。",
  "dq_notready": "缺少部分必需数据，报告有些部分可能不完整，见下面各条。",
  "dq_t_item": "项目", "dq_t_val": "数值",
  "dq_loans": "用上的贷款笔数", "dq_amount": "放款金额", "dq_period": "放款期间",
  "dq_asof": "数据截止日", "dq_rows": "还款计划行数", "dq_perf": "月末表现行数",
  "dq_rate": "加权年化合同利率", "dq_terms": "主要期限", "dq_check": "利息自检",
  "dq_check_val": "反推 {implied}，合同 {contract}（MOB{mob}）",
  "dq_confirm": "需要和你方确认",
  "dq_fyi": "供参考",
  "dq_assume": "我们做的假设",
  "dq_none": "无。",
  "aq_intro": "每行是一个放款批次（同一月放款）。比例 = 某账龄（MOB）时的逾期余额 ÷ 该批次放款金额，不同规模的批次可以直接比较。已核销余额留在 90+ 里。",
  "aq_t_vin": "批次", "aq_t_loans": "笔数", "aq_t_amt": "放款额",
  "aq_trend_note": "最近 {n} 个已到 MOB{mob} 的批次和之前 {n} 个比：{metric} {new} 对 {old}。",
  "ch_vin30": "Vintage DPD30+（逾期余额 / 放款额）",
  "ch_vin90": "Vintage DPD90+（逾期余额 / 放款额）",
  "ew_fpd_intro": "首期违约（FPD3+、FPD{k}+）= 首期在到期后 3 天或 {k} 天内没有还清的贷款占比，按首期到期月统计，只列完整月份。FPD3+ 主要反映还款习惯，FPD{k}+ 更接近真正的早期违约。",
  "ew_t_month": "首期到期月", "ew_t_due": "到期笔数",
  "ew_roll_intro": "迁徙率看每个月有多少余额往后滚一档。C-M1 = 上月正常余额中本月逾期 1–30 天的比例；M1-M2 = 1–30 天中滚到 31–60 天的比例，以此类推。",
  "ew_t_cal": "月份", "ew_flow": "把最近 {nm} 个月四个迁徙率的平均值相乘：正常余额中有 {flow} 会在四个月后逾期 90 天以上。",
  "ch_fpd": "首期违约（按首期到期月）",
  "ch_roll": "迁徙率（按日历月，余额口径）",
  "seg_intro": "客群在 MOB{mob} 比较，用已到这个账龄的 {nl} 笔贷款（{amt}）。到 MOB{mob} 的净利差 = 到 MOB{mob} 收到的利息 − {metric}余额（当作损失）− 年化 {ftp}% 的资金成本，都除以放款额。它会低估全周期损失，但给客群排序是可靠的。",
  "seg_t_level": "客群", "seg_t_loans": "笔数", "seg_t_share": "放款额占比", "seg_t_rate": "平均利率",
  "seg_t_risk": "MOB{mob} {metric}", "seg_t_mult": "相对全盘", "seg_t_net": "到 MOB{mob} 净利差",
  "seg_book": "全盘",
  "seg_hot_h": "热点",
  "seg_hot_item": "**{seglabel}**：占放款额 {share}，占 {metric}余额 {share90}，是全盘的 {mult} 倍；净利差 {net}，全盘 {booknet}。",
  "seg_nohot": "占放款额 5% 以上的客群里，没有 {metric} 超过全盘 1.3 倍的。",
  "seg_cool_h": "可以多放的客群",
  "seg_cool_item": "**{seglabel}**：{metric}是全盘的 {mult} 倍，净利差 {net}，高于全盘的 {booknet}。",
  "dim_risk_grade": "风险评级", "dim_term": "期限", "dim_amount": "放款额", "dim_product": "产品",
  "dim_channel": "渠道", "dim_customer_tenure": "新老客",
  "term_lvl": "{t:g} 个月", "other": "其他", "term_lvl_weeks": "{t:g} 周", "term_lvl_days": "{t:g} 天",
  "ch_seg": "{dim}：MOB{mob} {metric}",
  "bm_intro": "行业数据来自{source}。{note}",
  "bm_t_metric": "指标", "bm_t_val": "数值",
  "bm_own": "你方 90+ 比例，{month}",
  "bm_own30": "你方 30+ 比例，{month}",
  "bm_own_growth": "你方在贷余额 12 个月增速（到 {month}）",
  "bm_gap_flag": "你方 90+ 比例{dir}{line} {gap} 个点。",
  "bm_cap_row": "你方合同年利率高于 {cap}% 的贷款，占放款额",
  "bm_cap_note": "你方放款额中有 {share} 的合同年利率高于 {cap}%（{label}）。请核对其中哪些贷款受上限约束；受约束的部分，每个客群都要在 {cap}% 及以下还能赚钱。",
  "rec_cap_t": "按 {cap}% 上限复核定价",
  "rec_cap_b": "放款额中有 {share} 的年利率高于 {cap}%。先确认哪些贷款受上限约束，再把各客群净利差按 {cap}% 重算，看扣掉损失后哪些客群还赚钱。",
  "above": "高于", "below": "低于",
  "bm_growth_warn": "你方在贷余额过去 12 个月增长 {g}。增长快的盘子里大部分贷款还太新，来不及逾期 90 天，时点比例会偏好看；第 3 节的批次口径更公平。",
  "bm_date_warn": "你方数据截至 {own}，行业数据是 {bm}。这里的对比只说明差距大小，不代表今天的位置。",
  "ch_bm": "你方 90+ 比例（按月），含行业参考线",
  "ch_p1": "你方 90+ 比例，最近 {n} 个月", "ch_p1_vin": "各批次 MOB3 的 DPD30+",
  "bm_line": "行业，{m}",
  "rec_hot_t": "收紧或提价：{seglabel}",
  "rec_hot_b": "它占放款额 {share}，却占 MOB{mob} {metric}余额的 {share90}，是全盘的 {mult} 倍，净利差（{net}）低于全盘（{booknet}），定价没有覆盖风险。建议对这个客群的新贷款试行 1–2 个月更严的准入线或更高定价，并和其他客群比较 MOB3 DPD30+。",
  "rec_neg_t": "停放或重新定价：{seglabel}",
  "rec_neg_b": "扣掉损失和资金成本后，到 MOB{mob} 净利差 {net}，全盘是 {booknet}。要么把定价提到至少保本，要么停止新放款。",
  "rec_cool_t": "多放：{seglabel}",
  "rec_cool_b": "它的 {metric}是全盘的 {mult} 倍，净利差（{net}）高于全盘（{booknet}）。可以在新放款里占更大份额而风险增加不多，提额或营销先投这里。",
  "rec_vin_t": "查清近期批次变了什么",
  "rec_vin_b": "最近批次 MOB{mob} {metric} {new}，之前是 {old}。比较两组的渠道、产品、评分分布，看是否和某次政策或模型调整时间对得上。",
  "rec_roll_t": "催收前移",
  "rec_roll_b": "逾期 1–30 天的余额有 {rate} 滚到 31–60 天。到期后头几天就联系借款人，成本低、回正最多；每月用 M1-M2 看效果。",
  "rec_fpd_t": "复查近几个月的进件和反欺诈",
  "rec_fpd_b": "最近 {nm} 个完整月 FPD{k}+ 从 {old} 升到 {new}。首期违约通常指向进件时的身份、欺诈或还款能力核查，而不是催收。",
  "rec_flag_t": "为{line}提前准备",
  "rec_flag_b": "你方 90+ 比例 {own}，离线 {gap} 个点。每月和批次口径一起看，并事先约定：离线不到 1 个点时先收哪些客群。",
  "rec_flag_above_t": "把 90+ 比例压回{line}以下",
  "rec_flag_above_b": "你方 90+ 比例 {own}，已经高出这条线 {gap} 个点。建议先收紧第 5 节里最弱的客群、催收前移，每月和批次口径一起盯，直到回到线下。",
  "rec_growth_t": "按批次管风险，而不是看月末比例",
  "rec_growth_b": "盘子一年增长 {g}，月末 90+ 比例（{own}）主要反映的是新贷款。建议把 MOB6、MOB12 的批次 DPD90+ 作为主要风险目标，月末比例并列报告。",
  "rec_data_t": "和你方团队对齐数据口径",
  "rec_data_b": "第 2 节有 {n} 处需要确认，例如：{first} 口径定下来，月度数字才能稳定地每月跑。",
  "rec_mon_t": "每月盯三个早期指标",
  "rec_mon_b": "批次 MOB3 DPD30+、按到期月的 FPD{k}+、C-M1，在准入变化后 1–3 个月就有反应，比 90+ 指标早得多。",
  "next_intro": "这次诊断是一次性的。首期服务把它变成在你方环境里每月跑的例行工作，风控团队每月都能看到哪些客群在变坏、哪些可以放量。",
  "next_m1": "**第 1 个月：** 月度组合监控报告（批次、FPD、迁徙率、离监管线的距离），以及建议 1 的落地方案，例如评分或定价调整的回测。",
  "next_m2": "**第 2 个月：** 月度监控，加按客群的利率上限或新规下的定价与准入预演。",
  "next_m3": "**第 3 个月：** 月度监控，加一个你方指定的专题（例如催收策略或渠道回报），以及复盘和年度建议。",
  "next_how": "工作方式和诊断相同：你方分析师在自己环境里用 Claude + Lenty，只读，只有聚合结果进入 AI。Lenty 维护一套和你方约定的指标口径，第 3 个月起你方分析师可以独立跑月度监控。每月一次 45 分钟结果解读会。",
  "next_price": "首期服务：每月 1,500 美元，共 3 个月，按月付款，可在任一月末终止。",
  "next_cta": "回复本报告或写信到 eric@lentyai.com 即可沟通。",
  "h_next_ss": "8. 下一步：Lenty 分析师免费复核",
  "ss_intro": "这份报告是按你方文件自动生成的，规则并不了解你方业务。在免费的 2 周诊断里，Lenty 分析师和你方团队一起过一遍：逐条确认第 2 节的假设，加上对你方产品重要的交叉分析（例如评级 × 期限、渠道 × 新老客），把建议变成一份简短的行动计划。",
  "ss_how": "工作方式和这份报告相同：分析在你方环境里只读进行，贷款数据不出你方环境。一次简短的启动沟通，一次 45 分钟结果解读会。前几家出借方免费，之后是否继续由你方决定。",
  "ss_cta": "写信到 eric@lentyai.com 预约，或在 https://lentyai.com/zh?utm_source=kit-report#apply 申请。",
  "app_items": [
   "**Vintage DPD30+ / DPD90+：** 某账龄时逾期超过 30 / 90 天的余额 ÷ 该批次放款额。时点、金额口径；已核销余额留在 90+ 里。",
   "**账龄（MOB）：** MOB0 是放款当月月末。",
   "**90+ 比例（组合）：** 逾期超过 90 天的余额 ÷ 在贷余额，不含已核销，和 OJK 的 TWP90 同口径。",
   "**核销规则：** 第一个逾期超过 {wo} 天的月末记为核销；你方数据有核销日期时以数据为准。",
   "**FPD{k}+：** 首期在到期后 {k} 天内没有还清，按首期到期月统计，未走完的月份不列。",
   "**迁徙率：** 本月末比上月末往后滚一档的余额 ÷ 上月末该档余额。",
   "**部分还款的分期**仍算未还清，继续计逾期。",
   "**到 MOB m 的净利差：** 到 MOB m 收到的利息 − MOB m 的 90+ 余额 − 资金成本（年利率 × 累计月末余额 ÷ 12），都除以放款额。",
   "**隐私：** 所有数字都是聚合结果；少于 {n} 笔的格子不展示。",
  ],
 },
 "id": {
  "title": "Laporan Diagnostik Portofolio",
  "cover_for": "Disiapkan untuk {client}",
  "cover_by": "Lenty AI · {date} · Rahasia",
  "cover_scope": "Data: {loans} pinjaman, nominal pencairan {amount}{cur}, dicairkan {first} sampai {last}; kinerja diamati sampai {obs}.",
  "cover_privacy": "Laporan ini hanya berisi hasil agregat. Sel dengan kurang dari {n} pinjaman tidak ditampilkan.",
  "h_exec": "1. Ringkasan",
  "h_dq": "2. Data yang dibaca dan kualitas data",
  "h_aq": "3. Kualitas aset per vintage",
  "h_ew": "4. Peringatan dini: gagal bayar cicilan pertama dan roll rate",
  "h_seg": "5. Segmen yang perlu diperhatikan",
  "h_bm": "6. Perbandingan dengan industri di {country}",
  "h_rec": "7. Rekomendasi",
  "h_next": "8. Yang ditambahkan oleh layanan tahap pertama",
  "h_app": "Lampiran A: definisi dan metode",
  "exec_findings": "Temuan utama",
  "exec_actions": "Langkah yang disarankan (rincian di bagian 7)",
 "gl_head": "Istilah di halaman ini",
  "gl_r90": "rasio 90+: saldo yang terlambat lebih dari 90 hari dibagi seluruh saldo yang masih berjalan hari ini (tanpa pinjaman yang dihapus buku{twp})",
  "gl_twp": "; dasar yang sama dengan TWP90 OJK",
  "gl_vin": "vintage: pinjaman yang dicairkan pada bulan yang sama, dipantau bersama",
  "gl_mob": "MOB{m}: bulan ke-{m} setelah pencairan (MOB = bulan sejak pencairan)",
  "gl_dpd": "DPD90+ / DPD30+: saldo yang terlambat lebih dari 90 / 30 hari, dibagi nominal yang dicairkan vintage itu",
  "gl_fpd": "FPD{k}+: pinjaman yang cicilan pertamanya belum lunas {k} hari setelah jatuh tempo",
  "gl_roll": "roll rate: bagian saldo suatu bulan yang bergeser satu kelompok lebih terlambat pada bulan berikutnya (misalnya dari lancar ke terlambat 1–30 hari)",
  "hl_bm_above": "Rasio 90+ Anda {own}, dibandingkan {bm} untuk {bmlabel}, jadi rasio Anda lebih tinggi (lebih buruk) dari angka industri.",
  "hl_bm_below": "Rasio 90+ Anda {own}, dibandingkan {bm} untuk {bmlabel}, jadi rasio Anda lebih rendah (lebih baik) dari angka industri.",
  "hl_bm_near": "Rasio 90+ Anda {own}, mendekati {bm} untuk {bmlabel}.",
  "hl_trend_worse": "Vintage terbaru berkinerja lebih buruk daripada vintage sebelumnya pada umur yang sama ({metric} pada MOB{mob}: {new} vs {old}).",
  "hl_trend_better": "Vintage terbaru berkinerja lebih baik daripada vintage sebelumnya pada umur yang sama ({metric} pada MOB{mob}: {new} vs {old}).",
  "hl_trend_flat": "Vintage terbaru berkinerja kurang lebih sama dengan vintage sebelumnya pada umur yang sama ({metric} pada MOB{mob}: {new} vs {old}).",
  "hl_trend_small": "Vintage terbaru tidak berbeda secara jelas dari vintage sebelumnya pada umur yang sama ({metric} pada MOB{mob}: {new} vs {old}); dengan {loans} pinjaman dalam perbandingan ini, selisih sebesar itu masih dalam batas variasi acak yang wajar.",
  "dq_path": "Jalur data",
  "path_ledger": "daftar pinjaman + catatan pembayaran masuk (jadwal angsuran direkonstruksi)",
  "dq_intro_ledger": "Kami membaca daftar pinjaman dan catatan pembayaran masuk di lingkungan Anda, tanpa jadwal angsuran. Keduanya kami petakan ke tabel standar Lenty, lalu kami menyusun jadwal angsuran (lihat di bawah) dan menghitung ulang kinerja akhir bulan darinya. {nmap} kolom dikenali; kolom data pribadi dibuang sebelum analisis apa pun.",
  "dq_ledger_note": "**Cara jadwal angsuran disusun.** Data Anda tidak memuat jadwal angsuran, jadi kami mengasumsikan cicilan flat (sama besar): pokok setiap cicilan = nominal pinjaman dibagi jumlah cicilan, dan bunga setiap cicilan = nominal pinjaman × bunga per tahun × tenor dalam tahun, dibagi jumlah cicilan; cicilan jatuh tempo pada tanggal pencairan setiap bulan berikutnya (produk mingguan setiap 7 hari; jika daftar pinjaman Anda menyebut frekuensi pembayaran, misalnya setengah bulanan, mengikuti jarak itu). Pembayaran masuk melunasi bunga cicilan tertua lebih dulu, lalu pokoknya; pembayaran yang menutup seluruh sisa pokok dihitung sebagai pelunasan dipercepat. Semua angka keterlambatan di laporan ini berasal dari jadwal rekonstruksi ini. Jika jadwal Anda yang sebenarnya berbeda (misalnya bunga dari saldo menurun, masa tenggang, atau pinjaman yang direstrukturisasi), hari keterlambatan dan saldo akan berbeda; kami bisa menghitung ulang dengan jadwal Anda yang sebenarnya.",
  "dq_ledger_head": "**Cara jadwal angsuran disusun.**",
  "dq_ledger_tail": "Kami bisa menghitung ulang dengan jadwal Anda yang sebenarnya.",
  "rec_hist_b_ledger": "Diagnostik ini menyusun jadwal angsuran dari pembayaran masuk Anda dengan asumsi pola cicilan tertentu (lihat bagian 2). Jadwal Anda yang sebenarnya (tanggal jatuh tempo dan nominal setiap cicilan) akan menghapus asumsi itu dan membuat hari keterlambatan menjadi tepat.",
  "path_full": "riwayat angsuran lengkap", "path_snapshots": "status pinjaman bulanan, tanpa riwayat per cicilan", "path_status_only": "hanya status pinjaman terkini",
  "ew_no_fpd": "Gagal bayar cicilan pertama memerlukan riwayat pembayaran per cicilan, yang tidak ada di data ini, jadi tidak ditampilkan.",
  "ew_fpd_small": "Belum ada bulan dengan {n} pinjaman atau lebih yang cicilan pertamanya jatuh tempo, jadi gagal bayar cicilan pertama tidak ditampilkan; rasio dari pinjaman yang lebih sedikit sebagian besar hanya kebetulan.",
  "aq_small": "Belum ada kelompok bulanan dengan {n} pinjaman atau lebih, jadi tabel vintage tidak ditampilkan; rasio dari pinjaman yang lebih sedikit sebagian besar hanya kebetulan. Angka seluruh portofolio ada di bagian 6.",
  "seg_small": "Perbandingan segmen memerlukan setidaknya 300 pinjaman yang berumur tiga bulan atau lebih. Portofolio ini belum mencapainya, jadi bagian ini dikosongkan untuk sementara.",
  "ew_no_roll": "Roll rate memerlukan status pinjaman pada setidaknya dua bulan berturut-turut, yang tidak ada di data ini.",
 "ew_fpd_pooled": " Jika semua bulan digabung, {fpd} dari {n} pinjaman yang cicilan pertamanya sudah jatuh tempo belum lunas {k} hari kemudian.",
 "ew_roll_small": "Setiap bulan kurang dari {n} pinjaman berada di tiap kelompok keterlambatan, jadi roll rate bulanan tidak ditampilkan.",
 "ew_roll_pooled": " Jika enam bulan terakhir digabung, {cm1} saldo lancar bergeser ke terlambat 1–30 hari setiap bulan (C-M1).",
 "hl_small_book": "Untuk seluruh portofolio: pada akhir bulan terakhir {r30} saldo yang masih berjalan terlambat lebih dari 30 hari dan {r90} lebih dari 90 hari.{more}",
  "aq_status_intro": "Data ini hanya menunjukkan status setiap pinjaman pada satu tanggal ({d}), jadi setiap vintage muncul sekali, pada umurnya saat ini. Rasio adalah saldo terlambat dibagi nominal pencairan. Vintage yang lebih tua punya waktu lebih lama untuk tertunggak, jadi bandingkan vintage dengan umur yang mirip; kurva vintage lengkap memerlukan riwayat bulanan.",
  "aq_t_mob": "MOB saat ini",
  "ch_vin_now": "DPD30+ dan DPD90+ terkini per vintage (satu tanggal status)",
  "seg_intro_status": "Segmen dibandingkan pada {nl} pinjaman ({amt}) yang berumur setidaknya {mob} bulan pada tanggal status, memakai saldo {metric} mereka pada tanggal itu. Bunga yang diterima tidak ada di data ini, jadi margin bersih tidak ditampilkan.",
  "seg_intro_noint": "Segmen dibandingkan pada MOB{mob}, memakai {nl} pinjaman ({amt}) yang sudah mencapai umur itu. Bunga yang diterima tidak ada di data ini, jadi margin bersih tidak ditampilkan.",
  "seg_unk": "Tanpa data bunga, kami belum bisa menilai apakah harganya menutup risiko tambahan.",
  "hl_hot_noint": "{seglabel}: {share} dari nominal pinjaman tetapi {share90} dari saldo {metric} pada MOB{mob}, rasio {mult} kali portofolio.",
  "rec_hotn_t": "Periksa lebih dekat: {seglabel}",
  "rec_hotn_b": "Segmen ini {share} dari nominal pinjaman tetapi {share90} dari saldo {metric} pada MOB{mob}, {mult} kali rasio portofolio. Dengan data bunga yang diterima, kami bisa menilai apakah harganya menutup risiko ini; sampai saat itu, tinjau aturan persetujuan segmen ini dan pantau pinjaman terbarunya.",
  "rec_hist_t": "Kirim riwayat angsuran untuk melengkapi gambaran",
  "rec_sched_t": "Kirim jadwal angsuran yang sebenarnya",
  "rec_hist_b_snapshots": "Diagnostik ini hanya memakai status pinjaman bulanan. Riwayat pembayaran per cicilan akan menambahkan gagal bayar cicilan pertama, sinyal peringatan paling awal, dan imbal hasil yang tepat.",
  "rec_hist_b_status_only": "Diagnostik ini hanya memakai status terkini setiap pinjaman. Riwayat status bulanan atau pembayaran per cicilan akan menambahkan kurva vintage lengkap, gagal bayar cicilan pertama, dan roll rate, yang menunjukkan dari mana kerugian mulai.",
  "hl_hot": "{seglabel}: {share} dari nominal pinjaman tetapi {share90} dari saldo {metric} pada MOB{mob}, rasio {mult} kali portofolio.",
  "hl_hot_cov": "{seglabel}: {mult} kali rasio {metric} portofolio pada MOB{mob} ({share90} dari saldo {metric} pada {share} dari nominal), tetapi harganya menutup risiko itu: margin bersih {net} vs {booknet} untuk portofolio.",
  "hl_ew2": "Sinyal peringatan dini: FPD{k}+ rata-rata {fpd} dalam {nm} bulan lengkap terakhir ({fpdtrend}); C-M1 rata-rata {cm1} dan {m12} saldo terlambat 1–30 hari bergulir ke 31–60 hari.",
  "hl_young": " Namun sebagian besar portofolio masih muda, sehingga rasio ini terlihat lebih baik dari kenyataannya (lihat bagian 6).",
  "hl_bank_ref": " Acuan ini untuk bank; pemberi pinjaman non-bank melayani peminjam yang lebih berisiko dan biasanya lebih tinggi, jadi anggap ini batas bawah rentangnya.",
  "hl_too_small": "Dengan {loans} pinjaman, sedikit kelompok bulanan yang mencapai {n} pinjaman, jadi temuan vintage, segmen, dan peringatan dini tidak ditampilkan agar variasi kebetulan tidak dibaca sebagai pola. Bagian 6 menunjukkan angka seluruh portofolio, dan temuan akan terisi seiring portofolio bertumbuh.",
  "ew_pooled": "{nm} bulan terakhir, digabung",
  "seg_term_note": "Tenor yang lebih pendek sudah melunasi sebagian besar saldonya pada MOB{mob}, jadi rasio keterlambatannya terlihat lebih rendah pada umur yang sama. Bandingkan tenor dengan hati-hati; tenor tidak dipakai untuk memilih segmen di bawah.",
  "seg_cov": "Harganya menutup risiko tambahan.",
  "seg_uncov": "Harganya tidak menutup risiko tambahan.",
  "hl_nohot": "Tidak ada satu segmen pun yang menonjol: setiap grade, tenor, dan kelompok nominal dengan pinjaman yang cukup berada dalam 1,3 kali rasio {metric} portofolio pada MOB{mob}.",
  "hl_ew": "Sinyal peringatan dini: FPD{k}+ rata-rata {fpd} dalam {nm} bulan lengkap terakhir ({fpdtrend}); dengan roll rate saat ini, {flow} dari saldo lancar akan mencapai keterlambatan 90+ hari dalam empat bulan.",
  "trend_up": "naik", "trend_down": "turun", "trend_flat": "stabil",
  "dq_intro_snapshots": "Kami membaca data pinjaman dan tabel status pinjaman bulanan di lingkungan Anda (tanpa riwayat per cicilan), memetakannya ke tabel standar Lenty, dan menyusun kinerja akhir bulan dari status bulanan. {nmap} kolom dikenali; kolom data pribadi dibuang sebelum analisis apa pun.",
  "dq_intro_status_only": "Kami membaca data pinjaman beserta status terkini setiap pinjaman di lingkungan Anda (tanpa riwayat), memetakannya ke tabel standar Lenty, dan mengukur keterlambatan pada satu tanggal status itu. {nmap} kolom dikenali; kolom data pribadi dibuang sebelum analisis apa pun.",
  "dq_intro": "Kami membaca file pinjaman dan file angsuran di lingkungan Anda, memetakannya ke tabel standar Lenty, dan menghitung ulang kinerja akhir bulan dari riwayat angsuran. {nmap} kolom dikenali; kolom data pribadi dibuang sebelum analisis apa pun.",
  "dq_ready": "Datanya cukup lengkap untuk menjalankan semua bagian laporan ini.",
  "dq_notready": "Sebagian data wajib tidak ada. Beberapa bagian laporan ini mungkin tidak lengkap; lihat poin di bawah.",
  "dq_t_item": "Item", "dq_t_val": "Nilai",
  "dq_loans": "Pinjaman yang dipakai", "dq_amount": "Nominal pencairan", "dq_period": "Periode pencairan",
  "dq_asof": "Tanggal data", "dq_rows": "Baris jadwal angsuran", "dq_perf": "Baris kinerja akhir bulan",
  "dq_rate": "Bunga kontrak per tahun (tertimbang)", "dq_terms": "Tenor utama", "dq_check": "Cek mandiri bunga",
  "dq_check_val": "{implied} hasil hitung vs {contract} kontrak (MOB{mob})",
  "dq_confirm": "Poin yang perlu dikonfirmasi dengan tim Anda",
  "dq_fyi": "Sebagai informasi",
  "dq_assume": "Asumsi yang kami pakai",
  "dq_none": "Tidak ada.",
  "aq_intro": "Setiap baris adalah satu vintage (pinjaman yang dicairkan pada bulan yang sama). Rasio adalah saldo terlambat pada bulan sejak pencairan (MOB) tertentu dibagi nominal pencairan, sehingga bisa dibandingkan antar-vintage yang berbeda ukuran. Saldo yang dihapus buku tetap dihitung di angka 90+.",
  "aq_t_vin": "Vintage", "aq_t_loans": "Pinjaman", "aq_t_amt": "Nominal",
  "aq_trend_note": "Membandingkan {n} vintage terbaru yang sudah mencapai MOB{mob} dengan {n} vintage sebelumnya: {metric} {new} vs {old}.",
  "ch_vin30": "Vintage DPD30+ (saldo terlambat / nominal pencairan)",
  "ch_vin90": "Vintage DPD90+ (saldo terlambat / nominal pencairan)",
  "ew_fpd_intro": "Gagal bayar cicilan pertama (FPD3+ dan FPD{k}+) menghitung pinjaman yang cicilan pertamanya belum lunas dalam 3 atau {k} hari setelah jatuh tempo, per bulan jatuh tempo cicilan pertama. Hanya bulan yang lengkap yang ditampilkan. FPD3+ lebih banyak mengukur kebiasaan membayar; FPD{k}+ lebih dekat ke gagal bayar awal yang sebenarnya.",
  "ew_t_month": "Bulan jatuh tempo pertama", "ew_t_due": "Pinjaman jatuh tempo",
  "ew_roll_intro": "Roll rate menunjukkan berapa banyak saldo yang bergeser satu kelompok lebih terlambat setiap bulan. C-M1 adalah porsi saldo lancar bulan lalu yang terlambat 1–30 hari bulan ini; M1-M2 porsi saldo 1–30 hari yang menjadi 31–60 hari, dan seterusnya.",
  "ew_t_cal": "Bulan", "ew_flow": "Dengan mengalikan empat roll rate rata-rata dari {nm} bulan terakhir, {flow} dari saldo lancar mencapai keterlambatan 90+ hari empat bulan kemudian.",
  "ch_fpd": "Gagal bayar cicilan pertama per bulan jatuh tempo pertama",
  "ch_roll": "Roll rate per bulan kalender (berbasis saldo)",
  "seg_intro": "Segmen dibandingkan pada MOB{mob}, memakai {nl} pinjaman ({amt}) yang sudah mencapai umur itu. Margin bersih sampai MOB{mob} = bunga yang diterima sampai MOB{mob} dikurangi saldo {metric} (dianggap kerugian) dikurangi biaya dana {ftp}% per tahun, semuanya sebagai porsi dari nominal pencairan. Ukuran ini mengecilkan kerugian sepanjang umur pinjaman, tetapi urutan antarsegmennya bisa diandalkan.",
  "seg_t_level": "Segmen", "seg_t_loans": "Pinjaman", "seg_t_share": "Porsi nominal", "seg_t_rate": "Bunga rata-rata",
  "seg_t_risk": "{metric} pada MOB{mob}", "seg_t_mult": "vs portofolio", "seg_t_net": "Margin bersih sampai MOB{mob}",
  "seg_book": "Seluruh portofolio",
  "seg_hot_h": "Segmen bermasalah",
  "seg_hot_item": "**{seglabel}**: {share} dari nominal, {share90} dari saldo {metric}, {mult}× rasio portofolio; margin bersih {net} vs {booknet} untuk portofolio.",
  "seg_nohot": "Tidak ada segmen dengan porsi minimal 5% nominal yang berada di atas 1,3 kali rasio {metric} portofolio.",
  "seg_cool_h": "Ruang untuk tumbuh",
  "seg_cool_item": "**{seglabel}**: {mult}× rasio {metric} portofolio dengan margin bersih {net}, di atas {booknet} untuk portofolio.",
  "dim_risk_grade": "Grade risiko", "dim_term": "Tenor", "dim_amount": "Nominal pinjaman", "dim_product": "Produk",
  "dim_channel": "Kanal", "dim_customer_tenure": "Nasabah baru atau berulang",
  "term_lvl": "{t:g} bulan", "other": "Lainnya", "term_lvl_weeks": "{t:g} minggu", "term_lvl_days": "{t:g} hari",
  "ch_seg": "{metric} pada MOB{mob} per {dim}",
  "bm_intro": "Angka industri berasal dari {source}. {note}",
  "bm_t_metric": "Ukuran", "bm_t_val": "Nilai",
  "bm_own": "Portofolio Anda, rasio 90+, {month}",
  "bm_own30": "Portofolio Anda, rasio 30+, {month}",
  "bm_own_growth": "Portofolio Anda, pertumbuhan saldo outstanding 12 bulan sampai {month}",
  "bm_gap_flag": "Rasio 90+ Anda {gap} poin persentase {dir} {line}.",
  "bm_cap_row": "Pinjaman Anda dengan harga di atas {cap}% per tahun, porsi dari nominal pinjaman",
  "bm_cap_note": "{share} dari nominal yang Anda salurkan memiliki bunga kontrak di atas {cap}% per tahun, {label}. Periksa pinjaman mana yang terkena batas itu; untuk pinjaman yang terkena, margin setiap segmen harus tetap positif pada {cap}% atau lebih rendah.",
  "rec_cap_t": "Periksa harga terhadap batas {cap}%",
  "rec_cap_b": "{share} dari nominal pinjaman berharga di atas {cap}% per tahun. Pastikan pinjaman mana yang terkena batas, lalu hitung ulang margin bersih setiap segmen pada {cap}% untuk melihat segmen mana yang masih menghasilkan setelah kerugian.",
  "above": "di atas", "below": "di bawah",
  "bm_growth_warn": "Saldo outstanding Anda tumbuh {g} dalam 12 bulan terakhir. Di portofolio yang tumbuh cepat, sebagian besar pinjaman masih terlalu muda untuk terlambat 90 hari, sehingga rasio akhir bulan ini terlihat lebih baik dari kenyataannya; tampilan vintage di bagian 3 adalah perbandingan yang lebih adil.",
  "bm_date_warn": "Data Anda berakhir pada {own}, sedangkan angka industri untuk {bm}. Perbandingan ini menunjukkan besarnya selisih, bukan posisi hari ini.",
  "ch_bm": "Rasio 90+ Anda per bulan, dengan garis acuan industri",
  "ch_p1": "Rasio 90+ Anda, {n} bulan terakhir", "ch_p1_vin": "DPD30+ pada MOB3 per angkatan",
  "bm_line": "Industri, {m}",
  "rec_hot_t": "Perketat atau naikkan harga: {seglabel}",
  "rec_hot_b": "Segmen ini {share} dari nominal pinjaman tetapi {share90} dari saldo {metric} pada MOB{mob}, {mult} kali rasio portofolio, dan margin bersihnya ({net}) di bawah portofolio ({booknet}), jadi harganya tidak menutup risiko. Uji batas persetujuan yang lebih ketat atau harga yang lebih tinggi untuk pinjaman baru di segmen ini selama satu atau dua bulan, lalu bandingkan DPD30+ MOB3-nya dengan bagian portofolio lainnya.",
  "rec_neg_t": "Hentikan atau tetapkan ulang harga: {seglabel}",
  "rec_neg_b": "Setelah kerugian dan biaya dana, segmen ini menghasilkan {net} dari nominal pinjaman sampai MOB{mob}, dibandingkan {booknet} untuk portofolio. Naikkan harganya setidaknya sampai impas, atau hentikan pinjaman baru di segmen ini.",
  "rec_cool_t": "Kembangkan: {seglabel}",
  "rec_cool_b": "Rasio {metric} segmen ini {mult} kali portofolio dan margin bersihnya ({net}) di atas portofolio ({booknet}). Segmen ini bisa mendapat porsi lebih besar dari pinjaman baru dengan sedikit tambahan risiko; naikkan plafon atau pemasaran di sini lebih dulu.",
  "rec_vin_t": "Cari tahu apa yang berubah pada vintage terbaru",
  "rec_vin_b": "{metric} pada MOB{mob} adalah {new} untuk vintage terbaru dibandingkan {old} sebelumnya. Bandingkan komposisi kanal, produk, dan skor antara kedua kelompok, dan periksa apakah ada perubahan kebijakan atau model yang waktunya sama dengan perubahan ini.",
  "rec_roll_t": "Mulai penagihan lebih awal",
  "rec_roll_b": "{rate} dari saldo terlambat 1–30 hari bergulir ke 31–60 hari. Menghubungi peminjam di hari-hari pertama setelah jatuh tempo biasanya murah dan di situlah sebagian besar pemulihan terjadi; pantau M1-M2 setiap bulan untuk melihat hasilnya.",
  "rec_fpd_t": "Tinjau proses pengajuan dan pemeriksaan penipuan beberapa bulan terakhir",
  "rec_fpd_b": "FPD{k}+ naik dari {old} menjadi {new} dalam {nm} bulan lengkap terakhir. Gagal bayar cicilan pertama biasanya menunjuk ke pemeriksaan identitas, penipuan, atau kemampuan bayar saat pengajuan, bukan ke penagihan.",
  "rec_flag_t": "Bersiap menghadapi {line}",
  "rec_flag_b": "Rasio 90+ Anda {own}, {gap} poin persentase dari batas itu. Pantau setiap bulan bersama tampilan vintage, dan sepakati sejak awal segmen mana yang diperlambat jika jaraknya tinggal satu poin.",
  "rec_flag_above_t": "Turunkan rasio 90+ kembali di bawah {line}",
  "rec_flag_above_b": "Rasio 90+ Anda {own}, sudah {gap} poin persentase di atas batas itu. Perlambat pinjaman baru di segmen terlemah (bagian 5), mulai penagihan lebih awal, dan pantau rasionya setiap bulan bersama tampilan vintage sampai kembali di bawah batas.",
  "rec_growth_t": "Kelola risiko per vintage, bukan dengan rasio akhir bulan",
  "rec_growth_b": "Portofolio tumbuh {g} dalam setahun, jadi rasio 90+ akhir bulan ({own}) sebagian besar mencerminkan pinjaman muda. Pakai DPD90+ vintage pada MOB6 dan MOB12 sebagai target risiko utama dan laporkan rasio akhir bulan di sampingnya.",
  "rec_data_t": "Sepakati definisi data dengan tim Anda",
  "rec_data_b": "{n} poin di bagian 2 perlu dikonfirmasi, misalnya: {first} Setelah disepakati, angka bulanan cukup stabil untuk dijalankan setiap bulan.",
  "rec_mon_t": "Pantau tiga indikator awal setiap bulan",
  "rec_mon_b": "DPD30+ MOB3 per vintage, FPD{k}+ per bulan jatuh tempo pertama, dan C-M1 bereaksi dalam satu sampai tiga bulan setelah ada perubahan dalam penilaian kredit, jauh sebelum angka 90+ bergerak.",
  "next_intro": "Diagnostik ini adalah gambaran satu kali. Layanan berbayar tahap pertama menjadikannya rutinitas bulanan yang berjalan di lingkungan Anda sendiri, sehingga tim risiko Anda setiap bulan melihat segmen mana yang memburuk dan mana yang bisa dikembangkan.",
  "next_m1": "**Bulan 1:** laporan pemantauan portofolio bulanan (vintage, FPD, roll rate, jarak ke batas regulator) dan rencana kerja untuk rekomendasi 1, misalnya uji mundur (back-test) perubahan skor atau harga.",
  "next_m2": "**Bulan 2:** pemantauan bulanan, ditambah simulasi harga dan persetujuan per segmen di bawah batas bunga atau aturan baru.",
  "next_m3": "**Bulan 3:** pemantauan bulanan, ditambah satu topik pilihan Anda (misalnya strategi penagihan atau imbal hasil per kanal), dan evaluasi beserta usulan untuk setahun ke depan.",
  "next_how": "Cara kerjanya sama seperti diagnostik: analis Anda memakai Claude dengan Lenty di lingkungan Anda dengan akses read-only, dan hanya hasil agregat yang sampai ke AI. Lenty menjaga satu set definisi metrik yang disepakati dengan Anda, sehingga pada bulan ke-3 analis Anda bisa menjalankan pemantauan bulanan sendiri. Satu rapat evaluasi 45 menit setiap bulan.",
  "next_price": "Tahap pertama: USD 1.500 per bulan selama 3 bulan, dibayar bulanan, dan bisa dihentikan di akhir bulan mana pun.",
  "next_cta": "Balas laporan ini atau tulis ke eric@lentyai.com untuk berdiskusi.",
  "h_next_ss": "8. Langkah berikutnya: tinjauan gratis bersama analis Lenty",
  "ss_intro": "Laporan ini disusun otomatis dari file Anda, dengan aturan yang tidak mengenal bisnis Anda. Dalam diagnostik gratis 2 minggu, analis Lenty membahasnya bersama tim Anda: memeriksa setiap asumsi di bagian 2 bersama Anda, menambahkan potongan analisis yang penting untuk produk Anda (misalnya grade risiko × tenor, atau kanal × nasabah baru dan berulang), dan mengubah rekomendasi menjadi rencana aksi singkat.",
  "ss_how": "Cara kerjanya sama seperti laporan ini: analisis berjalan di lingkungan Anda dengan akses read-only, dan data pinjaman Anda tetap di tempat Anda. Satu panggilan singkat untuk memulai dan satu sesi pembahasan hasil selama 45 menit. Gratis untuk penyedia pinjaman pertama kami, tanpa kewajiban untuk melanjutkan.",
  "ss_cta": "Tulis ke eric@lentyai.com untuk menjadwalkannya, atau ajukan di https://lentyai.com/id?utm_source=kit-report#apply.",
  "bm_coop_note": "Tidak ada data keterlambatan bulanan yang dipublikasikan untuk koperasi, jadi dipakai angka publik yang paling dekat: perusahaan pembiayaan (multifinance), yang juga menyalurkan pinjaman dengan cicilan bulanan selama satu sampai tiga tahun. Platform P2P memberi pinjaman yang lebih pendek dan lebih berisiko, jadi TWP90-nya hanya ditampilkan sebagai konteks.",
  "app_items": [
   "**Vintage DPD30+ / DPD90+:** saldo yang terlambat lebih dari 30 / 90 hari pada bulan sejak pencairan tertentu, dibagi nominal pencairan vintage itu. Pada satu titik waktu, berbasis saldo; saldo yang dihapus buku tetap di 90+.",
   "**Bulan sejak pencairan (MOB):** MOB0 adalah akhir bulan pencairan.",
   "**Rasio 90+ (portofolio):** saldo yang terlambat lebih dari 90 hari dibagi saldo outstanding, tidak termasuk pinjaman yang dihapus buku. Sama dengan dasar TWP90 OJK (tingkat wanprestasi 90 hari; TKB90 = 100% − TWP90).",
   "**Aturan hapus buku:** pinjaman dianggap dihapus buku pada akhir bulan pertama dengan keterlambatan lebih dari {wo} hari, kecuali data Anda memuat tanggal hapus buku.",
   "**FPD{k}+:** cicilan pertama belum lunas dalam {k} hari setelah jatuh tempo, per bulan jatuh tempo pertama; bulan yang belum lengkap tidak ditampilkan.",
   "**Roll rate:** saldo yang bergeser satu kelompok lebih terlambat dari satu akhir bulan ke akhir bulan berikutnya, dibagi saldo di kelompok sebelumnya pada bulan lalu.",
   "**Cicilan yang dibayar sebagian** dihitung belum lunas dan keterlambatannya terus bertambah.",
   "**Margin bersih sampai MOB m:** bunga yang diterima sampai MOB m, dikurangi saldo 90+ pada MOB m, dikurangi biaya dana (bunga per tahun × akumulasi saldo akhir bulan ÷ 12), semuanya dibagi nominal pencairan.",
   "**Privasi:** semua angka adalah agregat; sel dengan kurang dari {n} pinjaman tidak ditampilkan.",
  ],
 },
}

def short_point(text, limit=160):
    """First sentence of a data-check point, short enough to quote in a recommendation."""
    import re as _re
    t = _re.split(r"(?<=[.。])\s", text.strip(), maxsplit=1)[0]
    return t if len(t) <= limit else t[:limit].rsplit(" ", 1)[0] + " …"

def tr(lang, key, **kw):
    return S[lang][key].format(**kw) if kw else S[lang][key]

LANG = "en"   # language of the report being built: Indonesian writes 1.234,5 (dot thousands, comma decimals)
_SWAP = str.maketrans({",": ".", ".": ","})

def LOC(t):
    return t.translate(_SWAP) if LANG == "id" else t

def bl(d, lang):
    """A benchmark label in the report language (English when benchmarks.json has none)."""
    return d.get(lang) or d.get("en", "")

def _units():
    return ((1e12, " triliun"), (1e9, " miliar"), (1e6, " jt")) if LANG == "id" else ((1e12, "tn"), (1e9, "bn"), (1e6, "m"))

def P(x, d=2):
    if x is None or (isinstance(x, float) and not np.isfinite(x)):
        return "–"
    return LOC(f"{x:,.{d}f}%") if LANG == "id" else f"{x:.{d}f}%"   # Indonesian: 1.549,7%

def N(x):
    return LOC(f"{x:,.0f}")

def money(x):
    x = float(x)
    for v, s in _units():
        if abs(x) >= v:
            return LOC(f"{x / v:,.2f}") + s
    return LOC(f"{x:,.0f}")

def unit_for(vals):
    m = max(abs(float(v)) for v in vals) if len(vals) else 0
    for v, s in _units():
        if m >= v * 10:
            return v, s
    return 1, ""

def amt_u(x, u):
    v, s = u
    return LOC(f"{float(x) / v:,.2f}") + s if s else LOC(f"{float(x):,.0f}")

def mult(x):
    return LOC(f"{x:.1f}")

# ======================================================================== data
def read_any(d, name, dates):
    for ext in (".csv.gz", ".csv"):
        p = d / (name + ext)
        if p.exists():
            # read in slices, dates parsed per slice: a big book's monthly table has millions of rows, and reading it
            # whole at once needs several times its size in memory
            parts = []
            for df in pd.read_csv(p, dtype={"loan_id": str}, low_memory=False, chunksize=200_000):
                for c in dates:
                    if c in df.columns:
                        df[c] = pd.to_datetime(df[c], errors="coerce")
                parts.append(df)
            return pd.concat(parts, ignore_index=True) if len(parts) > 1 else parts[0]
    raise SystemExit(f"missing {name}.csv(.gz) in {d}")

def load(d):
    lo = read_any(d, "loan_origination", ["origination_date"])
    if (d / "loan_segments.csv").exists():   # extra loan-list columns to compare loans by (secured/unsecured, branch...)
        xs = pd.read_csv(d / "loan_segments.csv", dtype=str, keep_default_na=False)
        lo = lo.merge(xs.rename(columns={c: "x:" + c for c in xs.columns if c != "loan_id"}), on="loan_id", how="left")
    rp = read_any(d, "installment_repayment", ["due_date", "payment_date", "as_of_date"])
    pf = read_any(d, "performance_monthly", ["origination_date", "observation_date"])
    checks = json.loads((d / "checks.json").read_text())
    mapping = json.loads((d / "mapping_used.json").read_text()) if (d / "mapping_used.json").exists() else {}
    pf["months_on_book"] = pd.to_numeric(pf["months_on_book"]).astype(int)
    for c in BUCKETS + ["prior_" + b for b in BUCKETS] + ["outstanding_balance", "cumulative_paid_interest"]:
        pf[c] = pd.to_numeric(pf[c], errors="coerce").fillna(0.0) if not c.startswith("prior_") else pd.to_numeric(pf[c], errors="coerce")
    pf["d30"] = pf[D30].sum(axis=1)
    pf["d90"] = pf[D90].sum(axis=1)
    pf["vintage"] = pf["origination_date"].dt.to_period("M").astype(str)
    pf["obs_month"] = pf["observation_date"].dt.to_period("M").astype(str)
    return lo, rp, pf, checks, mapping

# ======================================================================== metrics
def vintage_table(pf, min_n):
    g = pf.groupby(["vintage", "months_on_book"]).agg(loans=("loan_id", "size"), orig=("origination_amount", "sum"),
                                                     d30=("d30", "sum"), d90=("d90", "sum")).reset_index()
    g["dpd30p"] = 100 * g["d30"] / g["orig"]
    g["dpd90p"] = 100 * g["d90"] / g["orig"]
    return g[g["loans"] >= min_n].reset_index(drop=True)

def vintage_trend(vin, n=3):
    """Compare latest n vintages reaching a MOB with the n before. Prefer MOB6 DPD90+, else MOB3 DPD30+."""
    for mob, col, metric in ((6, "dpd90p", "DPD90+"), (3, "dpd30p", "DPD30+")):
        v = vin[vin["months_on_book"] == mob].sort_values("vintage")
        if len(v) >= 2 * n:
            new, old = v.tail(n), v.iloc[-2 * n:-n]
            wn = (new[col] * new["orig"]).sum() / new["orig"].sum()
            wo = (old[col] * old["orig"]).sum() / old["orig"].sum()
            rel = (wn - wo) / wo if wo > 0 else (1.0 if wn > 0 else 0.0)
            # small books: is the gap bigger than chance alone would give for this many loans? (two-proportion test on counts)
            n1, n2 = float(new["loans"].sum()), float(old["loans"].sum())
            pp = (wn * n1 + wo * n2) / (n1 + n2) / 100
            se = 100 * np.sqrt(max(pp * (1 - pp), 1e-9) * (1 / max(n1, 1) + 1 / max(n2, 1)))
            return dict(mob=mob, metric=metric, new=wn, old=wo, rel=rel, n=n, loans=int(n1 + n2), sig=abs(wn - wo) > 1.96 * se)
    return None

def portfolio_stock(pf, min_n):
    live = pf[(pf["is_charged_off"] == 0) & (pf["current_dpd_bucket"] != 99)]
    st = live.groupby("obs_month").agg(loans=("loan_id", "size"), bal=("outstanding_balance", "sum"),
                                       d30=("d30", "sum"), d90=("d90", "sum")).reset_index()
    st["r30"] = 100 * st["d30"] / st["bal"]
    st["r90"] = 100 * st["d90"] / st["bal"]
    return st[st["loans"] >= min_n].reset_index(drop=True)

def fpd_table(rp, lo, as_of, k, min_n):
    f = rp[(pd.to_numeric(rp["installment_number"]) == 1) & rp["due_date"].notna()].merge(lo[["loan_id"]], on="loan_id")
    f = f.copy()
    pay_ok = f["payment_date"].notna() & (f["payment_date"] <= as_of)
    settled = pay_ok & (f["paid_principal"].fillna(0) >= f["due_principal"].fillna(0) - 0.01)
    late = settled & ((f["payment_date"] - f["due_date"]).dt.days > k)
    unpaid = ~settled & ((as_of - f["due_date"]).dt.days > k)
    f["fpd"] = (late | unpaid).astype(int)
    f["due_month"] = f["due_date"].dt.to_period("M")
    f = f[(f["due_month"].dt.to_timestamp(how="end").dt.normalize() + pd.Timedelta(days=k)) <= as_of]
    t = f.groupby(f["due_month"].astype(str)).agg(loans_due=("fpd", "size"), fpd=("fpd", "mean")).reset_index()
    t["fpd"] *= 100
    return t[t["loans_due"] >= min_n].reset_index(drop=True)

def roll_table(pf, min_n):
    rows = []
    names = ["C-M1", "M1-M2", "M2-M3", "M3-M4"]
    for k in range(4):
        q = pf[pf["prior_dpd_bucket"] == k]
        g = q.groupby("obs_month").agg(n=("loan_id", "size"), base=("prior_" + BUCKETS[k], "sum"),
                                       num=(BUCKETS[k + 1], "sum")).reset_index()
        g["rate"] = 100 * g["num"] / g["base"].replace(0, np.nan)
        g.loc[g["n"] < min_n, "rate"] = np.nan
        g["flow"] = names[k]
        rows.append(g)
    allr = pd.concat(rows)
    t = allr.pivot(index="obs_month", columns="flow", values="rate").reindex(columns=names).reset_index()
    return t, allr

def pooled_roll(allr, months, min_n):
    """Balance-weighted roll rates pooled over the given calendar months."""
    out = {}
    for f, g in allr[allr["obs_month"].isin(months)].groupby("flow"):
        out[f] = 100 * g["num"].sum() / g["base"].sum() if g["n"].sum() >= min_n and g["base"].sum() > 0 else np.nan
    return {k: out.get(k, np.nan) for k in ["C-M1", "M1-M2", "M2-M3", "M3-M4"]}

def nice_edges(x, q=(0.25, 0.5, 0.75)):
    out = []
    for v in np.quantile(x, q):
        if v <= 0:
            continue
        mag = 10 ** math.floor(math.log10(v))
        e = round(v / mag) * mag
        if e not in out and e > (out[-1] if out else 0):
            out.append(e)
    return out

def seg_mob(pf, nloans):
    maxmob = pf.groupby("loan_id")["months_on_book"].max()
    if pf.groupby("loan_id").size().max() == 1:     # one status date: loans at least m months old
        for m in (6, 3):
            k = int((maxmob >= m).sum())
            if k >= max(300, 0.2 * nloans):
                return m, maxmob[maxmob >= m].index
        return None, None
    for m in (6, 3):
        k = int((maxmob >= m).sum())
        if k >= max(300, 0.2 * nloans):
            return m, maxmob[maxmob >= m].index
    return None, None

def segments(pf, lo, lang, min_n, ftp, level="full", has_int=True):
    m, ids = seg_mob(pf, lo["loan_id"].nunique())
    if m is None:
        return None
    if level == "status_only":
        q = pf[pf["loan_id"].isin(ids)]
        dur = q.groupby("loan_id")["outstanding_balance"].sum() * np.nan
        at = q.set_index("loan_id")[["d30", "d90", "cumulative_paid_interest"]]
    else:
        q = pf[pf["loan_id"].isin(ids) & (pf["months_on_book"] <= m)]
        dur = q.groupby("loan_id")["outstanding_balance"].sum()
        at = q[q["months_on_book"] == m].set_index("loan_id")[["d30", "d90", "cumulative_paid_interest"]]
    L = lo.set_index("loan_id").loc[ids].copy()
    L = L.join(at).join(dur.rename("dur_bal"))
    L["origination_amount"] = pd.to_numeric(L["origination_amount"])
    L["interest_rate"] = pd.to_numeric(L["interest_rate"], errors="coerce")
    L["rate_amt"] = L["interest_rate"] * L["origination_amount"]
    risk, metric = ("d90", "DPD90+") if m >= 6 else ("d30", "DPD30+")
    # dimensions
    dims = {}
    if "risk_grade" in L and L["risk_grade"].notna().any():
        dims["risk_grade"] = L["risk_grade"].astype(str)
    terms = pd.to_numeric(L["loan_term"], errors="coerce")
    tkey = "term_lvl"
    if "loan_term_unit" in L and "loan_term_original" in L and L["loan_term_unit"].astype(str).isin(["weeks", "days"]).mean() > 0.5:
        tkey = "term_lvl_" + L["loan_term_unit"].astype(str).mode().iloc[0]
        terms = pd.to_numeric(L["loan_term_original"], errors="coerce").round(1)
    big = terms.value_counts(normalize=True)
    keep = set(big[big >= 0.05].index)
    dims["term"] = terms.map(lambda t: tr(lang, tkey, t=t) if t in keep else tr(lang, "other"))
    edges = nice_edges(L["origination_amount"].values)
    if edges:
        lab = []
        b = [-np.inf] + edges + [np.inf]
        for i in range(len(b) - 1):
            lab.append(f"< {N(b[1])}" if i == 0 else (f"≥ {N(b[i])}" if i == len(b) - 2 else f"{N(b[i])}–{N(b[i + 1] - 1)}"))
        dims["amount"] = pd.cut(L["origination_amount"], bins=b, labels=lab, right=False).astype(str)
        band_order = {x: i for i, x in enumerate(lab)}
        bands = {x: (b[i], b[i + 1]) for i, x in enumerate(lab)}   # amount band bounds, for the appendix B queries
    for c in ("product", "channel", "customer_tenure"):
        if c in L and L[c].notna().sum() > 0.5 * len(L) and L[c].nunique() > 1:
            dims[c] = L[c].astype(str)
    for c in [c for c in L.columns if str(c).startswith("x:")]:
        v = L[c].fillna("").astype(str)
        if (v != "").mean() > 0.5 and v[v != ""].nunique() > 1:
            dims[c] = v.where(v != "", "nan")
    if not edges:
        bands = {}
    tot_amt = L["origination_amount"].sum()
    tot_risk = L[risk].sum()

    def agg(frame):
        a = frame["origination_amount"].sum()
        markup = frame["cumulative_paid_interest"].sum() / a
        durr = frame["dur_bal"].sum() / a
        loss = frame[risk].sum() / a
        return dict(loans=len(frame), amt=a, share=100 * a / tot_amt, share_risk=100 * frame[risk].sum() / tot_risk if tot_risk else np.nan,
                    rate=frame["rate_amt"].sum() / a, risk=100 * loss,
                    d30=100 * frame["d30"].sum() / a, d90=100 * frame["d90"].sum() / a,
                    net=100 * (markup - loss - ftp / 100 * durr / 12) if has_int else np.nan, excess=frame[risk].sum() - loss * 0)
    book = agg(L)
    rows = []
    for dk, s in dims.items():
        for lvl, fr in L.groupby(s):
            if len(fr) < min_n or lvl in ("nan", "None"):
                continue
            r = agg(fr)
            r.update(dim=dk, level=str(lvl))
            r["mult"] = r["risk"] / book["risk"] if book["risk"] > 0 else np.nan
            r["excess"] = (r["risk"] - book["risk"]) / 100 * r["amt"]
            rows.append(r)
    seg = pd.DataFrame(rows)
    order = {k: i for i, k in enumerate(dims)}
    seg["o"] = seg["dim"].map(order)
    def tkey(r):
        if r["dim"] == "term":
            m_ = re.match(r"([\d.]+)", r["level"])
            return float(m_.group(1)) if m_ else 1e9
        if r["dim"] == "amount":
            return band_order.get(r["level"], 99)
        return 0
    seg["lk"] = seg.apply(tkey, axis=1)
    seg = seg.sort_values(["o", "lk", "level"]).drop(columns=["o", "lk"]).reset_index(drop=True)
    # a hot or cool pick must differ from the rest of the book by more than chance alone would give for its loan count
    nb_, pb_ = book["loans"], book["risk"] / 100
    def _sig(r):
        n1, n2 = r["loans"], max(nb_ - r["loans"], 1)
        p2 = (pb_ * nb_ - r["risk"] / 100 * n1) / n2
        pp = pb_
        se = np.sqrt(max(pp * (1 - pp), 1e-9) * (1 / max(n1, 1) + 1 / n2))
        return abs(r["risk"] / 100 - p2) > 1.96 * se
    seg["sig"] = seg.apply(_sig, axis=1) if len(seg) else []
    # term is left out of hot/cool picks: shorter terms have repaid most of their balance by MOB m
    cand = seg[(seg["dim"] != "term") & (seg["level"] != tr(lang, "other")) & seg["sig"]]
    hot = cand[((cand["mult"] >= 1.3) & (cand["share"] >= 3)) | ((cand["net"] < 0) & (cand["share"] >= 3))].copy()
    hot["covered"] = (hot["net"] >= book["net"]) if has_int else False
    hot["shortfall"] = (book["net"] - hot["net"]).clip(lower=0) / 100 * hot["amt"] + hot["excess"].clip(lower=0)
    hot = hot.sort_values(["covered", "shortfall"], ascending=[True, False])
    cool = cand[(cand["mult"] <= 0.7) & (cand["net"] > book["net"]) & (cand["share"] >= 5)].sort_values("net", ascending=False)
    if not has_int:
        cool = cand[(cand["mult"] <= 0.7) & (cand["share"] >= 5)].sort_values("mult")
    return dict(mob=(f"≥{m}" if level == "status_only" else m), metric=metric, risk=risk, book=book, seg=seg, hot=hot, cool=cool,
                dims=list(dims), nloans=len(L), amt=tot_amt, has_int=has_int, level=level, bands=bands)

# ======================================================================== charts
# CJK fonts tried for Chinese charts (first one found is used; LENTY_CJK_FONT overrides).
CJK_FONTS = ["/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
             "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
             "/usr/share/fonts/google-noto-cjk/NotoSansCJK-Regular.ttc", "/Library/Fonts/Arial Unicode.ttf",
             "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf"]
def charts(out, lang, vin, fpd3, fpdk, k, roll, stock, seginfo, bm, level="full"):
    import matplotlib
    matplotlib.use("Agg")
    import logging
    logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)   # "findfont: ..." lines mean nothing to a user
    import matplotlib.pyplot as plt
    from matplotlib import font_manager
    if lang == "zh":
        import os
        for f in [os.environ.get("LENTY_CJK_FONT", "")] + CJK_FONTS:
            if f and Path(f).exists():
                font_manager.fontManager.addfont(f)
                plt.rcParams["font.family"] = font_manager.FontProperties(fname=f).get_name()
                break
    plt.rcParams.update({"axes.spines.top": False, "axes.spines.right": False, "font.size": 9})
    from matplotlib.ticker import FuncFormatter
    def _save(fig, path, **kw):
        if lang == "id":     # 2,5 not 2.5 on the value axis
            for a in fig.axes:
                a.yaxis.set_major_formatter(FuncFormatter(lambda v, _p: LOC(f"{v:g}")))
        fig.savefig(path, **kw)
    cdir = out / "charts" / lang; cdir.mkdir(parents=True, exist_ok=True)
    files = {}
    BLUE, ORANGE, GREY, RED = "#2a6f97", "#dd8452", "#8c8c8c", "#c44e52"
    if level == "status_only":
        v = vin.sort_values("vintage")
        x = np.arange(len(v))
        fig, ax = plt.subplots(figsize=(9, 3.6))
        ax.bar(x - 0.2, v["dpd30p"], 0.4, color=BLUE, label="DPD30+")
        ax.bar(x + 0.2, v["dpd90p"], 0.4, color=RED, label="DPD90+")
        ax.set_xticks(x); ax.set_xticklabels([f"{a}\nMOB{b}" for a, b in zip(v["vintage"], v["months_on_book"])], fontsize=6.5)
        ax.set_ylabel("%"); ax.grid(axis="y", alpha=.3); ax.legend(frameon=False, fontsize=8)
        ax.set_title(tr(lang, "ch_vin_now"), fontsize=10)
        fig.tight_layout(); _save(fig, cdir / "vintage_curves.png", dpi=150); plt.close(fig)
        files["ch_vin"] = f"charts/{lang}/vintage_curves.png"
        vin = vin.iloc[0:0]
    fig, axs = plt.subplots(1, 2, figsize=(10, 3.9), sharex=True)
    vs = sorted(vin["vintage"].unique())
    cmap = plt.get_cmap("viridis", max(len(vs), 2))
    for ax, (col, key) in zip(axs, (("dpd30p", "ch_vin30"), ("dpd90p", "ch_vin90"))):
        for i, v in enumerate(vs):
            d = vin[vin["vintage"] == v]
            ax.plot(d["months_on_book"], d[col], color=cmap(i), lw=1.5, label=v)
        ax.set_xlabel("MOB"); ax.set_ylabel("%"); ax.set_title(tr(lang, key), fontsize=9); ax.grid(alpha=.3)
    if len(vs):
        axs[1].legend(ncol=1, fontsize=6.5, frameon=False, bbox_to_anchor=(1.01, 1), loc="upper left")
    if len(vs):
        fig.tight_layout(); _save(fig, cdir / "vintage_curves.png", dpi=150)
        files["ch_vin"] = f"charts/{lang}/vintage_curves.png"
    plt.close(fig)
    if len(fpd3) or len(fpdk):
        fig, ax = plt.subplots(figsize=(8.5, 3.0))
        if len(fpd3):
            ax.plot(fpd3["due_month"], fpd3["fpd"], marker="o", color=BLUE, label="FPD3+")
        if len(fpdk):
            ax.plot(fpdk["due_month"], fpdk["fpd"], marker="s", color=ORANGE, label=f"FPD{k}+")
        ax.set_title(tr(lang, "ch_fpd"), fontsize=10); ax.set_ylabel("%"); ax.legend(frameon=False)
        ax.tick_params(axis="x", rotation=60, labelsize=7); ax.grid(alpha=.3); ax.set_ylim(bottom=0)
        fig.tight_layout(); _save(fig, cdir / "fpd.png", dpi=150); plt.close(fig); files["ch_fpd"] = f"charts/{lang}/fpd.png"
    r = roll.dropna(how="all", subset=["C-M1", "M1-M2", "M2-M3", "M3-M4"]).tail(12)
    if len(r):
        fig, axs = plt.subplots(1, 2, figsize=(8.5, 3.0))
        axs[0].plot(r["obs_month"], r["C-M1"], marker="o", color=BLUE); axs[0].set_title("C-M1", fontsize=9)
        for c, col in (("M1-M2", ORANGE), ("M2-M3", RED), ("M3-M4", GREY)):
            if r[c].notna().sum() == 0:
                continue
            axs[1].plot(r["obs_month"], r[c], marker="o", color=col, label=c)
        axs[1].legend(frameon=False, fontsize=7); axs[1].set_title("M1-M2 / M2-M3 / M3-M4", fontsize=9)
        for a in axs:
            a.tick_params(axis="x", rotation=60, labelsize=7); a.grid(alpha=.3); a.set_ylabel("%"); a.set_ylim(bottom=0)
        fig.suptitle(tr(lang, "ch_roll"), fontsize=10)
        fig.tight_layout(); _save(fig, cdir / "roll_rates.png", dpi=150); plt.close(fig); files["ch_roll"] = f"charts/{lang}/roll_rates.png"
    if seginfo is not None:
        sg = seginfo["seg"]
        dim = seginfo["dims"][0]
        d = sg[sg["dim"] == dim]
        fig, ax = plt.subplots(figsize=(8.5, 3.4))
        cols = [RED if (x >= 1.3) else BLUE for x in d["mult"]]
        ax.bar(d["level"], d["risk"], color=cols)
        ax.axhline(seginfo["book"]["risk"], color=GREY, ls="--", lw=1)
        ax.text(len(d) - 0.5, seginfo["book"]["risk"], " " + tr(lang, "seg_book"), va="bottom", ha="right", fontsize=8, color=GREY)
        for i, (x, y) in enumerate(zip(d["level"], d["risk"])):
            ax.text(i, y, LOC(f"{y:.2f}%"), ha="center", va="bottom", fontsize=7)
        ax.set_ylabel("%"); ax.grid(axis="y", alpha=.3)
        ax.set_title(tr(lang, "ch_seg", metric=seginfo["metric"], mob=seginfo["mob"], dim=dimname(lang, dim)), fontsize=10)
        fig.tight_layout(); _save(fig, cdir / "segments.png", dpi=150); plt.close(fig); files["ch_seg"] = f"charts/{lang}/segments.png"
    if len(stock) and bm:
        s = stock.tail(12)
        fig, ax = plt.subplots(figsize=(8.5, 3.4))
        ax.plot(s["obs_month"], s["r90"], marker="o", color=BLUE, label="90+")
        ax.axhline(bm["headline"]["value"], color=ORANGE, ls="--", lw=1.2)
        ax.text(0, bm["headline"]["value"], " " + bl(bm["headline"]["label"], lang), va="bottom", fontsize=7.5, color=ORANGE)
        if bm.get("flag_line"):
            ax.axhline(bm["flag_line"]["value"], color=RED, ls=":", lw=1.2)
            ax.text(0, bm["flag_line"]["value"], " " + bl(bm["flag_line"]["label"], lang), va="top", fontsize=7.5, color=RED)
        top = max(s["r90"].max(), bm["headline"]["value"]) * 1.25
        ax.set_ylim(0, top); ax.set_ylabel("%"); ax.grid(alpha=.3)
        ax.tick_params(axis="x", rotation=60, labelsize=7)
        ax.set_title(tr(lang, "ch_bm"), fontsize=10)
        fig.tight_layout(); _save(fig, cdir / "benchmark.png", dpi=150); plt.close(fig); files["ch_bm"] = f"charts/{lang}/benchmark.png"
    return files

# ======================================================================== report text
def md_table(headers, rows):
    out = ["| " + " | ".join(headers) + " |", "|" + "|".join(["---"] * len(headers)) + "|"]
    out += ["| " + " | ".join(str(c) for c in r) + " |" for r in rows]
    return "\n".join(out)

def drop_net(t):
    """Remove the net-margin clause when there is no interest data."""
    t = re.sub(r"[;；]\s*(net margin|净利差|margin bersih)[^.。]*([.。])", r"\2", t)
    t = re.sub(r"\s*(with net margin|，净利差|dengan margin bersih)[^.。]*([.。])", r"\2", t)
    return t

KEEP_CLI = False   # self-serve: the reader runs the kit, so rerun options stay in the text

def clean_issue(t):
    if KEEP_CLI:
        return t.strip()
    t = re.sub(r"\s*[（(][^（）()]*--[a-z][^（）()]*[）)]", "", t)   # drop CLI hints like (fix with --amount-scale 1000)
    t = re.sub(r"--[a-z-]+ ?\S*", "", t)
    return t.strip()

CUR = ""   # --currency of the report being built ("" = not given): amount bands say which currency their numbers are in

def amt_cur(lang):
    """Currency note for loan-amount bands such as "< 2.000": the --currency code, or "the data's own currency"."""
    if CUR:
        return {"zh": f"（{CUR}）", "en": f" (in {CUR})", "id": f" (dalam {CUR})"}[lang]
    return {"zh": "（数据原币种）", "en": " (in the data's currency)", "id": " (dalam mata uang data)"}[lang]

def dimname(lang, dim):
    """Name of a segment dimension: a built-in one, or the lender's own column ("x:Bercagar / Tidak")."""
    if str(dim).startswith("x:"):
        return dim[2:]
    return tr(lang, "dim_" + dim) + (amt_cur(lang) if dim == "amount" else "")

def seglabel(lang, r, cap=False):
    if r["dim"] == "customer_tenure" and r["level"] in ("new", "repeat"):
        t = {"new": {"zh": "新客", "en": "new customers", "id": "nasabah baru"},
             "repeat": {"zh": "老客", "en": "repeat customers", "id": "nasabah berulang"}}[r["level"]][lang]
        return t[0].upper() + t[1:] if cap and lang != "zh" else t
    if str(r["dim"]).startswith("x:"):
        # the lender's own column: "Cagaran: Ada" reads better than "Ada (Cagaran)" when the values are yes / no
        return f"{r['dim'][2:]}「{r['level']}」" if lang == "zh" else f"{r['dim'][2:]}: {r['level']}"
    d = tr(lang, "dim_" + r["dim"])
    cur = amt_cur(lang) if r["dim"] == "amount" else ""
    if lang == "zh":
        return f"{d}「{r['level']}」{cur}"
    t = f"{d.lower()} {r['level']}{cur}"
    return t[0].upper() + t[1:] if cap else t

def page1_chart(out, lang, stock, vin, bm):
    """One small chart for page 1: the book's 90+ ratio over the last 12 months with the industry line, or, without
    month-end figures, DPD30+ at MOB3 of the latest vintages. Returns the markdown image line, or None."""
    import matplotlib
    matplotlib.use("Agg")
    import logging
    logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)
    import matplotlib.pyplot as plt
    from matplotlib import font_manager
    from matplotlib.ticker import FuncFormatter
    if lang == "zh":
        import os
        for f in [os.environ.get("LENTY_CJK_FONT", "")] + CJK_FONTS:
            if f and Path(f).exists():
                font_manager.fontManager.addfont(f)
                plt.rcParams["font.family"] = font_manager.FontProperties(fname=f).get_name()
                break
    plt.rcParams.update({"axes.spines.top": False, "axes.spines.right": False, "font.size": 8})
    BLUE, ORANGE, RED = "#2a6f97", "#dd8452", "#c44e52"
    s = stock.dropna(subset=["r90"]).tail(12) if len(stock) and "r90" in stock else stock.iloc[0:0]
    v = vin[vin["months_on_book"] == 3].dropna(subset=["dpd30p"]).sort_values("vintage").tail(12) if len(vin) else vin
    fig, ax = plt.subplots(figsize=(7.2, 1.85))
    if len(s) >= 3:
        x = list(range(len(s)))
        ax.plot(x, s["r90"], marker="o", ms=3, color=BLUE, lw=1.6)
        ax.annotate(LOC(f"{s['r90'].iloc[-1]:.2f}%"), (x[-1], s["r90"].iloc[-1]), textcoords="offset points", xytext=(4, 4), fontsize=7.5, color=BLUE)
        top = s["r90"].max()
        if bm:
            ref = bm["headline"]["value"]
            ax.axhline(ref, color=ORANGE, ls="--", lw=1)
            ax.text(0, ref, " " + bl(bm["headline"]["label"], lang), va="bottom", fontsize=6.5, color=ORANGE)
            top = max(top, ref)
            if bm.get("flag_line"):
                fl = bm["flag_line"]["value"]
                ax.axhline(fl, color=RED, ls=":", lw=1)
                top = max(top, fl)
        ax.set_xticks(x); ax.set_xticklabels(list(s["obs_month"]), fontsize=6.5, rotation=0 if len(s) <= 6 else 45)
        ax.set_ylim(0, top * 1.3 if top > 0 else 1)
        ax.set_title(tr(lang, "ch_p1", n=len(s)), fontsize=8.5, loc="left")
    elif len(v) >= 3:
        x = list(range(len(v)))
        ax.bar(x, v["dpd30p"], color=BLUE, width=0.6)
        ax.set_xticks(x); ax.set_xticklabels(list(v["vintage"]), fontsize=6.5, rotation=0 if len(v) <= 6 else 45)
        ax.set_title(tr(lang, "ch_p1_vin"), fontsize=8.5, loc="left")
    else:
        plt.close(fig)
        return None
    ax.set_ylabel("%", fontsize=7); ax.grid(axis="y", alpha=.3); ax.tick_params(axis="y", labelsize=6.5)
    if lang == "id":
        ax.yaxis.set_major_formatter(FuncFormatter(lambda y, _p: LOC(f"{y:g}")))
    cdir = Path(out) / "charts" / lang; cdir.mkdir(parents=True, exist_ok=True)
    fig.tight_layout(); fig.savefig(cdir / "page1.png", dpi=150); plt.close(fig)
    return f"![page1](charts/{lang}/page1.png)"

# ======================================================================== summary tables only (no loan-level data)
S["en"].update({
 "ag_cover": "Data: summary tables ({kinds}){vins}; observed through {obs}.",
 "ag_vins": ", {n} disbursement months from {first} to {last}",
 "ag_vins_amt": ", {n} disbursement months from {first} to {last} ({amount}{cur} disbursed)",
 "ag_k_vintage": "balances by disbursement month and months on book", "ag_k_triangle": "a vintage triangle of rates",
 "ag_k_stock": "month-end balances by days-late band",
 "ag_hl_stock": "At the end of {month}, {r30} of your open balance was more than 30 days late and {r90} more than 90 days late.",
 "ag_hl_stock90": "At the end of {month}, {r90} of your open balance was more than 90 days late.",
 "ag_hl_cm1": "From the month-end totals, about {cm1} of the current balance a month earlier was 1-30 days late a month later (average of the last {nm} months; an approximation, see section 4).",
 "ag_hl_limits": "These are summary tables, so first-payment default, loan-by-loan roll rates and customer groups are not in this report. An export with one row per loan adds them (section 7).",
 "ag_dq_intro": "We read summary tables in your environment instead of one row per loan ({kinds}). Each column was read as listed below; nothing was rebuilt or estimated.",
 "ag_dq_t_file": "File", "ag_dq_t_col": "Your column", "ag_dq_t_read": "Read as",
 "ag_aq_none": "These tables have no balances by disbursement month and months on book, so the vintage view is not shown. A vintage summary (disbursement month by months on book, with the late balances and the amount disbursed) or loan-level data adds it.",
 "ag_aq_noloans": "The tables give no loan counts, so vintages with few loans are not hidden. Rates of small vintages jump around; read them with care.",
 "ag_ew_fpd": "First payment default needs each loan's first installment, which summary tables don't have, so it is not shown.",
 "ag_ew_cm1": "With month-end totals only, C-M1 is approximated as this month's 1-30 days late balance divided by last month's current balance. Loans disbursed during the month, and loans that catch up or pay off, move this figure, so read it as a trend rather than an exact rate. Later roll rates (M1-M2 and on) need loan-level status and are not shown.",
 "ag_ew_nocm1": "Roll rates need month-end balances by days-late band in consecutive months (at least current and 1-30 days late), which these tables don't have.",
 "ag_t_c30": "30+ ratio", "ag_t_c90": "90+ ratio", "ag_t_bal": "Open balance", "ag_t_cm1": "C-M1 (approx.)",
 "ag_seg": "Comparing customer groups (product, term, amount, new and repeat customers) needs one row per loan, which these tables don't have.",
 "ag_bm_nostock": "The industry figures are a 90+ ratio of the open balance at month end. Your tables give no month-end balances by days-late band, so only the industry figures are listed.",
 "ag_rec_export_t": "Export one row per loan for the full diagnostic",
 "ag_rec_export_b": "Summary tables show where the book stands, not why. The loan list with repayments (or monthly loan status) adds first-payment default, loan-by-loan roll rates and the customer groups behind the losses. The kit reads the usual exports of loan software; section 5 of the documentation lists which ones to take.",
 "ag_rec_watch_t": "Add each new vintage to the table every month",
 "ag_rec_watch_b": "{metric} at MOB{mob}: the last {n} vintages {new}, the {n} before {old}. Keep the same table each month and look into any vintage that passes 1.25 times the average of the six before it.",
 "ag_rec_watch_b0": "Keep the same table each month and look into any vintage whose DPD30+ at MOB3 passes 1.25 times the average of the six before it.",
 "ag_rec_stock_t": "Add month-end balances by days-late band",
 "ag_rec_stock_b": "A month-end table of the open balance split by days late (current, 1-30, 31-60, 61-90, 91-180, over 180) gives the whole book's 30+ and 90+ ratios, the industry comparison and an approximate C-M1. Most loan software can export it as an aging report.",
 "ag_rec_flag_b": "Your 90+ ratio is {own}, already {gap} points above the line. Move collections earlier on the balances 1-30 and 31-60 days late, see which disbursement months carry most of the late balance (section 3), and track the ratio monthly until it is back under the line. Loan-level data would show which customer groups to slow.",
 "ag_app": "Summary tables: vintage rates are the late balance (or the rate in your table) at each month on book divided by the amount disbursed in that month; the book's 30+ and 90+ ratios are the late balance at month end divided by the open balance; C-M1 is approximated from month-end totals as described in section 4.",
})
S["zh"].update({
 "ag_cover": "数据：汇总表（{kinds}）{vins}；表现观察到 {obs}。",
 "ag_vins": "，{n} 个放款月，{first} 至 {last}",
 "ag_vins_amt": "，{n} 个放款月，{first} 至 {last}（放款 {amount}{cur}）",
 "ag_k_vintage": "按放款月和账龄的余额", "ag_k_triangle": "批次逾期率三角表", "ag_k_stock": "按月末的逾期档位余额",
 "ag_hl_stock": "{month} 月末，在贷余额中逾期 30 天以上占 {r30}，90 天以上占 {r90}。",
 "ag_hl_stock90": "{month} 月末，在贷余额中逾期 90 天以上占 {r90}。",
 "ag_hl_cm1": "按月末合计粗算，上月正常的余额大约有 {cm1} 在一个月后逾期 1–30 天（最近 {nm} 个月平均；是近似值，见第 4 节）。",
 "ag_hl_limits": "这些是汇总表，报告里没有首期逾期、按笔算的迁徙率和客群对比；有逐笔数据（每笔贷款一行）就能补上（见第 7 节）。",
 "ag_dq_intro": "在你方环境里读的是汇总表，不是逐笔数据（{kinds}）。每一列怎么读的列在下面；没有反推，也没有估算。",
 "ag_dq_t_file": "文件", "ag_dq_t_col": "你方列名", "ag_dq_t_read": "读作",
 "ag_aq_none": "这些表里没有按放款月和账龄的余额，所以没有批次表现。有一张批次汇总表（放款月 × 账龄，带逾期余额和放款金额），或者逐笔数据，就能补上。",
 "ag_aq_noloans": "表里没有放款笔数，笔数少的批次没法藏起来；小批次的比例波动大，读的时候留意。",
 "ag_ew_fpd": "首期逾期要看每笔贷款的第一期，汇总表里没有，所以不展示。",
 "ag_ew_cm1": "只有月末合计时，C-M1 用「本月逾期 1–30 天的余额 ÷ 上月正常的余额」粗算。当月新放的贷款、追上还款或提前结清的贷款都会影响这个数，所以看趋势，不当精确比例。后面几档的迁徙率（M1-M2 等）要逐笔状态，不展示。",
 "ag_ew_nocm1": "迁徙率要连续几个月的月末分档余额（至少有正常和逾期 1–30 天），这些表里没有。",
 "ag_t_c30": "30+ 比例", "ag_t_c90": "90+ 比例", "ag_t_bal": "在贷余额", "ag_t_cm1": "C-M1（近似）",
 "ag_seg": "客群对比（产品、期限、金额、新老客）要每笔贷款一行的数据，这些表里没有。",
 "ag_bm_nostock": "行业数字是月末在贷余额里 90 天以上的占比。你方的表里没有月末分档余额，所以只列行业数字。",
 "ag_rec_export_t": "导出逐笔数据，做完整诊断",
 "ag_rec_export_b": "汇总表能看出盘子现在怎样，看不出为什么。贷款清单加还款记录（或每月贷款状态）能补上首期逾期、按笔算的迁徙率，以及损失集中在哪些客群。诊断包能读常见放贷软件的导出；文档第 5 节写了各家导出哪几张。",
 "ag_rec_watch_t": "每月把新批次加进这张表",
 "ag_rec_watch_b": "MOB{mob} 的 {metric}：最近 {n} 个批次 {new}，之前 {n} 个 {old}。每月照同一张表更新，某个批次超过前 6 个批次平均的 1.25 倍就查原因。",
 "ag_rec_watch_b0": "每月照同一张表更新，某个批次 MOB3 的 DPD30+ 超过前 6 个批次平均的 1.25 倍就查原因。",
 "ag_rec_stock_t": "补一张月末分档余额表",
 "ag_rec_stock_b": "按月末把在贷余额按逾期天数分档（正常、1–30、31–60、61–90、91–180、180 天以上），就能算全盘 30+ 和 90+ 比例、和行业比，还能粗算 C-M1。多数放贷软件能导出账龄报表。",
 "ag_rec_flag_b": "你方 90+ 比例 {own}，已经高出这条线 {gap} 个点。建议催收前移到逾期 1–30 天和 31–60 天的余额，看哪些放款月占了大部分逾期余额（第 3 节），每月盯这个比例直到回到线下。有逐笔数据就能看出该收紧哪些客群。",
 "ag_app": "汇总表：批次比例 = 每个账龄的逾期余额（或表里给的比例）÷ 该月放款金额；全盘 30+、90+ 比例 = 月末逾期余额 ÷ 在贷余额；C-M1 按第 4 节写的办法用月末合计粗算。",
})
S["id"].update({
 "ag_cover": "Data: tabel ringkasan ({kinds}){vins}; kinerja diamati hingga {obs}.",
 "ag_vins": ", {n} bulan pencairan dari {first} sampai {last}",
 "ag_vins_amt": ", {n} bulan pencairan dari {first} sampai {last} ({amount}{cur} dicairkan)",
 "ag_k_vintage": "saldo per bulan pencairan dan bulan sejak pencairan", "ag_k_triangle": "tabel segitiga rasio per angkatan",
 "ag_k_stock": "saldo akhir bulan per rentang hari keterlambatan",
 "ag_hl_stock": "Pada akhir {month}, {r30} dari saldo terbuka Anda terlambat lebih dari 30 hari dan {r90} lebih dari 90 hari.",
 "ag_hl_stock90": "Pada akhir {month}, {r90} dari saldo terbuka Anda terlambat lebih dari 90 hari.",
 "ag_hl_cm1": "Dari total akhir bulan, sekitar {cm1} dari saldo lancar sebulan sebelumnya menjadi terlambat 1-30 hari sebulan kemudian (rata-rata {nm} bulan terakhir; angka perkiraan, lihat bagian 4).",
 "ag_hl_limits": "Ini tabel ringkasan, jadi gagal bayar cicilan pertama, roll rate per pinjaman dan kelompok nasabah tidak ada di laporan ini. Data satu baris per pinjaman menambahkannya (bagian 7).",
 "ag_dq_intro": "Yang kami baca di lingkungan Anda adalah tabel ringkasan, bukan satu baris per pinjaman ({kinds}). Setiap kolom dibaca seperti di bawah; tidak ada yang direkonstruksi atau diperkirakan.",
 "ag_dq_t_file": "File", "ag_dq_t_col": "Kolom Anda", "ag_dq_t_read": "Dibaca sebagai",
 "ag_aq_none": "Tabel ini tidak berisi saldo per bulan pencairan dan bulan sejak pencairan, jadi kinerja per angkatan tidak ditampilkan. Tabel ringkasan angkatan (bulan pencairan × bulan sejak pencairan, dengan saldo terlambat dan nominal pencairan) atau data per pinjaman menambahkannya.",
 "ag_aq_noloans": "Tabel tidak memuat jumlah pinjaman, jadi angkatan dengan sedikit pinjaman tidak disembunyikan. Rasio angkatan kecil naik-turun tajam; bacalah dengan hati-hati.",
 "ag_ew_fpd": "Gagal bayar cicilan pertama memerlukan cicilan pertama tiap pinjaman, yang tidak ada di tabel ringkasan, jadi tidak ditampilkan.",
 "ag_ew_cm1": "Dengan total akhir bulan saja, C-M1 diperkirakan sebagai saldo terlambat 1-30 hari bulan ini dibagi saldo lancar bulan lalu. Pinjaman yang dicairkan dalam bulan itu, serta pinjaman yang mengejar ketinggalan atau lunas, ikut menggeser angka ini, jadi bacalah sebagai tren, bukan rasio yang tepat. Roll rate berikutnya (M1-M2 dan seterusnya) memerlukan status per pinjaman dan tidak ditampilkan.",
 "ag_ew_nocm1": "Roll rate memerlukan saldo akhir bulan per rentang hari keterlambatan pada bulan-bulan berturut-turut (minimal lancar dan terlambat 1-30 hari), yang tidak ada di tabel ini.",
 "ag_t_c30": "Rasio 30+", "ag_t_c90": "Rasio 90+", "ag_t_bal": "Saldo terbuka", "ag_t_cm1": "C-M1 (perkiraan)",
 "ag_seg": "Perbandingan kelompok nasabah (produk, tenor, nominal, nasabah baru dan lama) memerlukan satu baris per pinjaman, yang tidak ada di tabel ini.",
 "ag_bm_nostock": "Angka industri adalah rasio 90+ dari saldo terbuka pada akhir bulan. Tabel Anda tidak memuat saldo akhir bulan per rentang hari keterlambatan, jadi hanya angka industri yang dicantumkan.",
 "ag_rec_export_t": "Ekspor satu baris per pinjaman untuk diagnosis lengkap",
 "ag_rec_export_b": "Tabel ringkasan menunjukkan posisi portofolio, bukan penyebabnya. Daftar pinjaman beserta pembayaran (atau status pinjaman bulanan) menambahkan gagal bayar cicilan pertama, roll rate per pinjaman, dan kelompok nasabah yang menjadi sumber kerugian. Kit membaca ekspor umum dari perangkat lunak pinjaman; bagian 5 dokumentasi menyebutkan apa yang perlu diekspor.",
 "ag_rec_watch_t": "Tambahkan setiap angkatan baru ke tabel setiap bulan",
 "ag_rec_watch_b": "{metric} pada MOB{mob}: {n} angkatan terakhir {new}, {n} angkatan sebelumnya {old}. Perbarui tabel yang sama setiap bulan dan periksa angkatan yang melewati 1,25 kali rata-rata enam angkatan sebelumnya.",
 "ag_rec_watch_b0": "Perbarui tabel yang sama setiap bulan dan periksa angkatan yang DPD30+ pada MOB3-nya melewati 1,25 kali rata-rata enam angkatan sebelumnya.",
 "ag_rec_stock_t": "Tambahkan saldo akhir bulan per rentang hari keterlambatan",
 "ag_rec_stock_b": "Tabel akhir bulan yang membagi saldo terbuka menurut hari keterlambatan (lancar, 1-30, 31-60, 61-90, 91-180, lebih dari 180) memberi rasio 30+ dan 90+ seluruh portofolio, perbandingan industri dan perkiraan C-M1. Sebagian besar perangkat lunak pinjaman dapat mengekspornya sebagai laporan umur piutang (aging).",
 "ag_rec_flag_b": "Rasio 90+ Anda {own}, sudah {gap} poin di atas batas itu. Majukan penagihan pada saldo yang terlambat 1-30 dan 31-60 hari, lihat bulan pencairan mana yang menyumbang sebagian besar saldo terlambat (bagian 3), dan pantau rasionya setiap bulan sampai kembali di bawah batas. Data per pinjaman akan menunjukkan kelompok nasabah mana yang perlu diperketat.",
 "ag_app": "Tabel ringkasan: rasio angkatan = saldo terlambat (atau rasio di tabel Anda) pada tiap bulan sejak pencairan dibagi nominal yang dicairkan pada bulan itu; rasio 30+ dan 90+ portofolio = saldo terlambat akhir bulan dibagi saldo terbuka; C-M1 diperkirakan dari total akhir bulan seperti dijelaskan di bagian 4.",
})

def build_aggregate(args, d, checks):
    """Shorter report from summary tables (lenty_onboard.py wrote agg_vintage.csv and agg_stock.csv)."""
    lang = args.lang
    out = Path(args.out); out.mkdir(parents=True, exist_ok=True)
    (out / "tables" / lang).mkdir(parents=True, exist_ok=True)
    H = checks["health"]
    if not args.country and H.get("country_guess"):
        args.country = H["country_guess"]
    min_n, k = args.min_n, args.fpd_days
    bms = json.loads((HERE / "benchmarks.json").read_text())
    bm = bms.get(args.country) if args.country else None
    lt = getattr(args, "lender_type", "unknown")
    global KEEP_CLI
    KEEP_CLI = bool(getattr(args, "selfserve", False))
    cur = f" {args.currency}" if args.currency else ""
    vin = pd.read_csv(d / "agg_vintage.csv", dtype={"vintage": str})
    stock = pd.read_csv(d / "agg_stock.csv", dtype={"obs_month": str})
    mapping = json.loads((d / "mapping_used.json").read_text()).get("aggregate", [])
    issues = checks.get("issues", [])
    has_n = len(vin) and vin["loans"].notna().any()
    if has_n:
        vin = vin[vin["loans"].isna() | (vin["loans"] >= min_n)].reset_index(drop=True)
    vtr = vintage_trend(vin.assign(loans=vin["loans"].fillna(0))) if len(vin) else None
    if vtr and not has_n:
        vtr["sig"] = True
    roll = pd.DataFrame({"obs_month": stock["obs_month"] if len(stock) else [], "C-M1": stock["cm1"] if len(stock) else [],
                         "M1-M2": np.nan, "M2-M3": np.nan, "M3-M4": np.nan})
    empty_f = pd.DataFrame(columns=["due_month", "loans_due", "fpd"])
    st_ = stock.dropna(subset=["r90"]) if len(stock) else stock
    files = charts(out, lang, vin if len(vin) else pd.DataFrame(columns=vin.columns), empty_f, empty_f, k, roll.iloc[0:0], st_, None, bm)
    cm_ = stock.dropna(subset=["cm1"]).tail(12) if len(stock) else stock
    if len(cm_):
        import matplotlib.pyplot as plt
        from matplotlib.ticker import FuncFormatter
        fig, ax = plt.subplots(figsize=(8.5, 3.0))
        ax.plot(cm_["obs_month"], cm_["cm1"], marker="o", color="#2a6f97")
        ax.set_title(tr(lang, "ag_t_cm1"), fontsize=10); ax.set_ylabel("%"); ax.set_ylim(bottom=0)
        ax.tick_params(axis="x", rotation=60, labelsize=7); ax.grid(alpha=.3)
        if lang == "id":
            ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _p: LOC(f"{v:g}")))
        fig.tight_layout(); fig.savefig(out / "charts" / lang / "roll_rates.png", dpi=150); plt.close(fig)
        files["ch_roll"] = f"charts/{lang}/roll_rates.png"
    vin.to_csv(out / "tables" / lang / "vintage.csv", index=False)
    stock.to_csv(out / "tables" / lang / "portfolio_stock.csv", index=False)
    last = st_.iloc[-1] if len(st_) else None
    cm = stock.dropna(subset=["cm1"]).tail(6) if len(stock) else stock
    kinds = ("；" if lang == "zh" else "; ").join(tr(lang, "ag_k_" + x) for x in H.get("agg_kinds", []))

    recs = []
    if bm and last is not None and bm.get("flag_line") and lt in ("p2p", "unknown"):
        gap_ = last["r90"] - bm["flag_line"]["value"]
        line_ = bl(bm["flag_line"]["label"], lang)
        if gap_ > 0:
            recs.append((tr(lang, "rec_flag_above_t", line=line_), tr(lang, "ag_rec_flag_b", own=P(last["r90"]), gap=LOC(f"{gap_:.2f}"))))
        elif gap_ > -1:
            recs.append((tr(lang, "rec_flag_t", line=line_), tr(lang, "rec_flag_b", own=P(last["r90"]), gap=LOC(f"{-gap_:.2f}"))))
    if not len(vin):
        recs.append((tr(lang, "ag_rec_export_t"), tr(lang, "ag_rec_export_b")))
    if len(vin):
        recs.append((tr(lang, "ag_rec_watch_t"), tr(lang, "ag_rec_watch_b", metric=vtr["metric"], mob=vtr["mob"], n=vtr["n"], new=P(vtr["new"]), old=P(vtr["old"]))
                     if vtr else tr(lang, "ag_rec_watch_b0")))
        recs.append((tr(lang, "ag_rec_export_t"), tr(lang, "ag_rec_export_b")))
    if last is None:
        recs.append((tr(lang, "ag_rec_stock_t"), tr(lang, "ag_rec_stock_b")))

    L = []
    w = L.append
    date = args.date or pd.Timestamp.today().strftime("%Y-%m-%d")
    w(f"# {tr(lang, 'title')}"); w("")
    w(f"**{tr(lang, 'cover_for', client=args.client)}**"); w("")
    w(f"*{tr(lang, 'cover_by', date=date)}*"); w("")
    vins = ""
    if len(vin):
        nv = vin["vintage"].nunique()
        vins = tr(lang, "ag_vins_amt", n=nv, first=vin["vintage"].min(), last=vin["vintage"].max(), amount=money(H["origination_amount"]), cur=cur) \
            if H.get("origination_amount") else tr(lang, "ag_vins", n=nv, first=vin["vintage"].min(), last=vin["vintage"].max())
    w(tr(lang, "ag_cover", kinds=kinds, vins=vins, obs=(H.get("as_of") or "")[:7])); w("")
    w(f"## {tr(lang, 'h_exec')}"); w("")
    headline = []
    if bm and last is not None:
        own, ref = last["r90"], bm["headline"]["value"]
        key = "hl_bm_near" if abs(own - ref) / ref < 0.15 else ("hl_bm_above" if own > ref else "hl_bm_below")
        h = tr(lang, key, own=P(own), bm=P(ref), bmlabel=bl(bm["headline"]["label"], lang))
        if "bank" in bm["headline"]["label"]["en"].lower() and lt != "bank":
            h += tr(lang, "hl_bank_ref")
        headline.append(h)
    if vtr:
        key = "hl_trend_worse" if vtr["rel"] > 0.1 else ("hl_trend_better" if vtr["rel"] < -0.1 else "hl_trend_flat")
        if key != "hl_trend_flat" and not vtr.get("sig", True):
            key = "hl_trend_small"
        headline.append(tr(lang, key, metric=vtr["metric"], mob=vtr["mob"], new=P(vtr["new"]), old=P(vtr["old"]), loans=N(vtr.get("loans", 0))))
    if last is not None:
        headline.append(tr(lang, "ag_hl_stock", month=last["obs_month"], r30=P(last["r30"]), r90=P(last["r90"])) if pd.notna(last["r30"])
                        else tr(lang, "ag_hl_stock90", month=last["obs_month"], r90=P(last["r90"])))
    if len(cm):
        headline.append(tr(lang, "ag_hl_cm1", cm1=P(cm["cm1"].mean()), nm=len(cm)))
    headline.append(tr(lang, "ag_hl_limits"))
    w(f"**{headline[0]}**"); w("")
    p1 = page1_chart(out, lang, st_, vin, bm)
    if p1:
        w(p1); w("")
    w(f"### {tr(lang, 'exec_findings')}"); w("")
    for i, f_ in enumerate(headline[1:], 1):
        w(f"{i}. {f_}")
    w("")
    w(f"### {tr(lang, 'exec_actions')}"); w("")
    for i, (t, _) in enumerate(recs, 1):
        w(f"{i}. {t}")
    w("")
    page1 = "\n".join(headline + [t for t, _ in recs])
    gl = [g for g, pat in (("gl_r90", r"90\+ ratio|90\+ 比例|[Rr]asio 90\+|TWP90"), ("gl_vin", r"[Vv]intage|批次|angkatan"), ("gl_mob", r"MOB"),
                           ("gl_dpd", r"DPD\d+\+"), ("gl_roll", r"roll rate|迁徙率|Roll rate|C-M1")) if re.search(pat, page1)]
    if gl:
        sep = "；" if lang == "zh" else "; "
        m_ = re.search(r"MOB(\d+)", page1)
        kw_ = {"gl_mob": dict(m=m_.group(1) if m_ else 6), "gl_r90": dict(twp=tr(lang, "gl_twp") if "TWP90" in page1 else "")}
        w(f"*{tr(lang, 'gl_head')}{'：' if lang == 'zh' else ': '}" + sep.join(tr(lang, g_, **kw_.get(g_, {})) for g_ in gl) + ("。" if lang == "zh" else ".") + "*")
        w("")
    w("<!-- pagebreak -->")
    # 2. data
    w(f"## {tr(lang, 'h_dq')}"); w("")
    w(tr(lang, "ag_dq_intro", kinds=kinds)); w("")
    w(md_table([tr(lang, "ag_dq_t_file"), tr(lang, "ag_dq_t_col"), tr(lang, "ag_dq_t_read")], [[m["file"], m["column"], m["read_as"]] for m in mapping]))
    w("")
    rows = [[tr(lang, "dq_asof"), H.get("as_of") or "–"]]
    if H.get("loans_used"):
        rows.append([tr(lang, "dq_loans"), N(H["loans_used"])])
    if H.get("origination_amount"):
        rows.append([tr(lang, "dq_amount"), money(H["origination_amount"]) + cur])
    if len(vin):
        rows.append([tr(lang, "dq_period"), f"{vin['vintage'].min()} – {vin['vintage'].max()}"])
    w(md_table([tr(lang, "dq_t_item"), tr(lang, "dq_t_val")], rows)); w("")
    for lv, key in (("confirm", "dq_confirm"), ("fyi", "dq_fyi")):
        pts = [i["text"] for i in issues if i["level"] == lv]
        if pts:
            w(f"**{tr(lang, key)}**"); w("")
            for p_ in pts:
                w("- " + p_)
            w("")
    w("<!-- pagebreak -->")
    # 3. vintages
    w(f"## {tr(lang, 'h_aq')}"); w("")
    if len(vin):
        w(tr(lang, "aq_intro")); w("")
        if not has_n:
            w(tr(lang, "ag_aq_noloans")); w("")
        mobs = [m for m in (3, 6, 9, 12) if (vin["months_on_book"] == m).any()]
        piv30 = vin.pivot(index="vintage", columns="months_on_book", values="dpd30p")
        piv90 = vin.pivot(index="vintage", columns="months_on_book", values="dpd90p")
        base = vin.groupby("vintage")[["loans", "orig"]].max()
        u = unit_for(base["orig"].dropna().values) if base["orig"].notna().any() else None
        rows = []
        for v in sorted(base.index):
            r = [v] + ([N(base.loc[v, "loans"]) if pd.notna(base.loc[v, "loans"]) else "–"] if has_n else []) + \
                ([amt_u(base.loc[v, "orig"], u) if pd.notna(base.loc[v, "orig"]) else "–"] if u else [])
            r += [P(piv30.loc[v, m]) if m in piv30.columns and pd.notna(piv30.loc[v, m]) else "" for m in mobs]
            r += [P(piv90.loc[v, m]) if m in piv90.columns and pd.notna(piv90.loc[v, m]) else "" for m in mobs if m >= 6]
            rows.append(r)
        hdr = [tr(lang, "aq_t_vin")] + ([tr(lang, "aq_t_loans")] if has_n else []) + ([tr(lang, "aq_t_amt")] if u else []) + \
              [f"DPD30+ MOB{m}" for m in mobs] + [f"DPD90+ MOB{m}" for m in mobs if m >= 6]
        w(md_table(hdr, rows)); w("")
        if vtr:
            w(tr(lang, "aq_trend_note", n=vtr["n"], mob=vtr["mob"], metric=vtr["metric"], new=P(vtr["new"]), old=P(vtr["old"]))); w("")
        if "ch_vin" in files:
            w(f"![vintage]({files['ch_vin']})"); w("")
    else:
        w(tr(lang, "ag_aq_none")); w("")
    w("<!-- pagebreak -->")
    # 4. early warning
    w(f"## {tr(lang, 'h_ew')}"); w("")
    w(tr(lang, "ag_ew_fpd")); w("")
    if len(cm):
        w(tr(lang, "ag_ew_cm1")); w("")
    else:
        w(tr(lang, "ag_ew_nocm1")); w("")
    if len(st_):
        s12 = stock.tail(12)
        u = unit_for(s12["bal"].values)
        w(md_table([tr(lang, "ew_t_cal"), tr(lang, "ag_t_bal"), tr(lang, "ag_t_c30"), tr(lang, "ag_t_c90")] + ([tr(lang, "ag_t_cm1")] if len(cm) else []),
                   [[r["obs_month"], amt_u(r["bal"], u), P(r["r30"]), P(r["r90"])] + ([P(r["cm1"])] if len(cm) else []) for _, r in s12.iterrows()]))
        w("")
    if "ch_roll" in files:
        w(f"![roll]({files['ch_roll']})"); w("")
    w("<!-- pagebreak -->")
    # 5. segments
    w(f"## {tr(lang, 'h_seg')}"); w("")
    w(tr(lang, "ag_seg")); w("")
    # 6. benchmark
    if bm:
        w(f"## {tr(lang, 'h_bm', country=bl(bm['country'], lang))}"); w("")
        w(tr(lang, "bm_intro", source=bl(bm["source"], lang), note=bl(bm["metric_note"], lang))); w("")
        rows = []
        if last is not None:
            rows.append([f"**{tr(lang, 'bm_own', month=last['obs_month'])}**", f"**{P(last['r90'])}**"])
            if pd.notna(last["r30"]):
                rows.append([tr(lang, "bm_own30", month=last["obs_month"]), P(last["r30"])])
        rows.append([bl(bm["headline"]["label"], lang), P(bm["headline"]["value"])])
        if bm.get("flag_line"):
            fl = bl(bm["flag_line"]["label"], lang)
            rows.append([fl[:1].upper() + fl[1:] if lang == "id" else fl, P(bm["flag_line"]["value"], 1)])
        for rf in bm.get("refs", []):
            rows.append([bl(rf["label"], lang), P(rf["value"])])
        w(md_table([tr(lang, "bm_t_metric"), tr(lang, "bm_t_val")], rows)); w("")
        if last is None:
            w(tr(lang, "ag_bm_nostock")); w("")
        elif bm.get("flag_line") and lt in ("p2p", "unknown"):
            gap = last["r90"] - bm["flag_line"]["value"]
            w(tr(lang, "bm_gap_flag", gap=LOC(f"{abs(gap):.2f}"), dir=tr(lang, "above" if gap > 0 else "below"), line=bl(bm["flag_line"]["label"], lang))); w("")
        if last is not None and (pd.Period(bm["as_of"], "M") - pd.Period(last["obs_month"], "M")).n > 6:
            w(tr(lang, "bm_date_warn", own=last["obs_month"], bm=bm["as_of"])); w("")
        if "ch_bm" in files:
            w(f"![{tr(lang, 'ch_bm')}]({files['ch_bm']})"); w("")
        w("<!-- pagebreak -->")
    # 7. recommendations
    w(f"## {tr(lang, 'h_rec')}"); w("")
    for i, (t, body) in enumerate(recs, 1):
        w(f"**{i}. {t}**"); w(""); w(body); w("")
    if getattr(args, "selfserve", False):
        w(f"## {tr(lang, 'h_next_ss')}"); w("")
        for key in ("ss_intro", "ss_how", "ss_cta"):
            w(tr(lang, key)); w("")
    else:
        w(f"## {tr(lang, 'h_next')}"); w("")
        w(tr(lang, "next_intro")); w("")
        for key in ("next_m1", "next_m2", "next_m3"):
            w("- " + tr(lang, key))
        w("")
        w(tr(lang, "next_how")); w("")
        if not args.no_price:
            w(f"**{tr(lang, 'next_price')}**"); w("")
        w(tr(lang, "next_cta")); w("")
    w("<!-- pagebreak -->")
    w(f"## {tr(lang, 'h_app')}"); w("")
    w("- " + tr(lang, "ag_app"))
    for i_ in (0, 1, 2, 5) + ((8,) if has_n else ()):   # vintage, MOB, 90+ ratio, roll rates, privacy (not write-off, FPD, partial pay, margin)
        w("- " + S[lang]["app_items"][i_].format(k=k, n=min_n, wo=args.writeoff_dpd))
    w("")
    md = "\n".join(L)
    stem = f"diagnostic-report-{lang}"
    (out / f"{stem}.md").write_text(md)
    A = ["# 分析师核对清单（内部，不发给客户）", "",
         f"报告：{stem}.md / .pdf。生成于 {pd.Timestamp.now():%Y-%m-%d %H:%M}，客户：{args.client}，国家：{args.country or '无'}。", "",
         "## 发出前必须看", "",
         "- 这是汇总表路径（没有逐笔数据）：报告只有批次比例、全盘月末比例和粗算的 C-M1；先看第 2 节「怎么读的」每一列对不对，档位天数尤其要和客户确认。",
         "- 汇总表是客户自己算的，口径（逾期余额含不含核销、放款金额是本金还是到手金额）要在解读会上问清楚。",
         "- 下一步主推逐笔数据导出（文档第 5 节）。",
         "- 不写客户名以外的任何出借方名称；样例跑出的报告对外一律叫「样例数据」。"]
    if lang == "id":
        A.append("- 这是印尼语版：文字由 Claude 起草，没有经过印尼语母语者审校。")
    (out / f"analyst-notes-{lang}.md").write_text("\n".join(A) + "\n")
    if not args.no_pdf:
        import lenty_md2pdf as md2pdf
        md2pdf.render(out / f"{stem}.md", out / f"{stem}.pdf", lang=lang,
                      title=tr(lang, "title"), footer=f"Lenty AI · {args.client} · " + {"en": "Confidential", "zh": "保密", "id": "Rahasia"}[lang])
    return out / f"{stem}.md"

def build(args):
    global LANG, CUR
    lang = LANG = args.lang
    CUR = (args.currency or "").strip()
    d = Path(args.onboard_dir)
    out = Path(args.out); out.mkdir(parents=True, exist_ok=True)
    (out / "tables" / lang).mkdir(parents=True, exist_ok=True)
    checks0 = json.loads((d / "checks.json").read_text())
    if checks0.get("health", {}).get("data_level") == "aggregate":   # summary tables only: a shorter report
        return build_aggregate(args, d, checks0)
    lo, rp, pf, checks, mapping = load(d)
    H = checks["health"]
    if not args.country and H.get("country_guess"):
        args.country = H["country_guess"]     # from the data (section 2 says so)
    level = H.get("data_level", "full")
    has_int = bool(H.get("interest_data", True))
    as_of = pd.Timestamp(H["as_of"])
    min_n = args.min_n
    bms = json.loads((HERE / "benchmarks.json").read_text())
    bm = bms.get(args.country) if args.country else None
    lt = getattr(args, "lender_type", "unknown")
    if lt == "unknown" and H.get("lender_type_guess"):
        lt = H["lender_type_guess"]           # from the column names (section 2 says so)
    global KEEP_CLI
    KEEP_CLI = bool(getattr(args, "selfserve", False))
    if bm and args.country == "ID" and lt in ("multifinance", "coop"):
        # a multifinance company is compared with multifinance NPF, not the P2P TWP90 line; a cooperative too (no public
        # monthly series for koperasi; multifinance installment loans are the closest public figure), with a note
        nf = next((r for r in bm.get("refs", []) if "Multifinance" in r["label"]["en"]), None)
        if nf:
            bm = {**bm, "headline": {"metric": "NPF", "value": nf["value"], "label": nf["label"]},
                  "refs": ([bm["headline"]] if lt == "coop" else []) + [r for r in bm["refs"] if r is not nf], "flag_line": None, "growth": None,
                  "context": {"en": tr("en", "bm_coop_note"), "zh": tr("zh", "bm_coop_note"), "id": tr("id", "bm_coop_note")} if lt == "coop" else None}
    cur = f" {args.currency}" if args.currency else ""

    vin = vintage_table(pf, min_n)
    vtr = vintage_trend(vin)
    stock = portfolio_stock(pf, min_n)
    fpd3 = fpd_table(rp, lo, as_of, 3, min_n)
    fpdk = fpd_table(rp, lo, as_of, args.fpd_days, min_n)
    roll, roll_all = roll_table(pf, min_n)
    # a small book: no single month reaches min_n, but all months together may (said as such, never as a monthly figure)
    small_fpd = small_cm1 = None
    if not len(fpdk):
        try:
            fa = fpd_table(rp, lo, as_of, args.fpd_days, 0)
            if fa["loans_due"].sum() >= min_n:
                small_fpd = dict(fpd=float((fa["fpd"] * fa["loans_due"]).sum() / fa["loans_due"].sum()), n=int(fa["loans_due"].sum()))
        except Exception:
            small_fpd = None
    if len(roll_all) and roll.dropna(how="all", subset=["C-M1", "M1-M2", "M2-M3", "M3-M4"]).empty:
        months_ = sorted(roll_all["obs_month"].unique())[-6:]
        c_ = pooled_roll(roll_all, months_, min_n)["C-M1"]
        small_cm1 = float(c_) if np.isfinite(c_) else None
    seg = segments(pf, lo, lang, min_n, args.ftp, level, has_int)
    files = charts(out, lang, vin, fpd3, fpdk, args.fpd_days, roll, stock, seg, bm, level)
    k = args.fpd_days

    # save tables
    vin.to_csv(out / "tables" / lang / "vintage.csv", index=False)
    stock.to_csv(out / "tables" / lang / "portfolio_stock.csv", index=False)
    fpd3.to_csv(out / "tables" / lang / "fpd3.csv", index=False)
    fpdk.to_csv(out / "tables" / lang / f"fpd{k}.csv", index=False)
    roll.to_csv(out / "tables" / lang / "roll_rates.csv", index=False)
    if seg is not None:
        seg["seg"].to_csv(out / "tables" / lang / "segments.csv", index=False)

    # ---------- derived facts
    last = stock.iloc[-1] if len(stock) else None
    growth = None
    tmx = {float(k): v for k, v in H.get("term_mix", {}).items()}
    tot_ = sum(tmx.values()) or 1
    acc_, med_term = 0, 12.0
    for t_, c_ in sorted(tmx.items()):
        acc_ += c_
        if acc_ >= tot_ / 2:
            med_term = t_; break
    long_book = med_term >= 3          # with loans of a month or two, growth does not hide losses
    if len(stock) >= 13:
        growth = 100 * (stock.iloc[-1]["bal"] / stock.iloc[-13]["bal"] - 1)
    nm = 6
    f_recent = fpdk.tail(nm)
    fpd_avg = f_recent["fpd"].mean() if len(f_recent) else None
    fpd_tr = None
    if len(fpdk) >= 6:
        a, b = fpdk["fpd"].iloc[-3:].mean(), fpdk["fpd"].iloc[-6:-3].mean()
        fpd_tr = dict(new=a, old=b, rel=(a - b) / b if b > 0 else 0)
        # the rise must be larger than chance alone would give for the number of loans due
        n1, n2 = fpdk["loans_due"].iloc[-3:].sum(), fpdk["loans_due"].iloc[-6:-3].sum()
        pp = (a * n1 + b * n2) / max(n1 + n2, 1) / 100
        se = np.sqrt(max(pp * (1 - pp), 1e-9) * (1 / max(n1, 1) + 1 / max(n2, 1)))
        fpd_tr["sig"] = abs(a - b) / 100 > 1.96 * se
    rr = roll.dropna(subset=["C-M1"]).tail(nm)
    avg_roll = pooled_roll(roll_all, list(rr["obs_month"]), min_n) if len(rr) else {}
    flow = None
    if avg_roll and all(np.isfinite(v) for v in avg_roll.values()):
        flow = 100 * np.prod([avg_roll[c] / 100 for c in avg_roll])
    cm1_rise = None
    if len(rr) >= 4:
        cm1_rise = (rr["C-M1"].iloc[-1] - rr["C-M1"].iloc[:-1].mean()) / rr["C-M1"].iloc[:-1].mean()
    issues = checks.get("issues", [])
    confirms = [clean_issue(i["text"]) for i in issues if i["level"] in ("must", "confirm")]
    fyis = [clean_issue(i["text"]) for i in issues if i["level"] == "fyi"]

    # ---------- recommendations: (score, title, body, (how kind, facts for next_steps.how_lines))
    recs = []
    metric = seg["metric"] if seg else "DPD90+"
    sdims = seg["dims"] if seg else []
    base_f = dict(level=level, dims=sdims, k=k, ftp=args.ftp)

    def seg_f(r):
        import next_steps as NS
        cond = NS.seg_condition(r, seg.get("bands"))
        return dict(base_f, seglabel=seglabel(lang, r), mob=seg["mob"] if isinstance(seg["mob"], int) else 6,
                    cond=cond, own_cond=None if cond else NS.own_column_condition(r))
    if seg is not None:
        b = seg["book"]
        if not has_int:
            for _, r in seg["hot"].head(2).iterrows():
                recs.append((2.8 + 100 * max(r["excess"], 0) / max(seg["amt"], 1), tr(lang, "rec_hotn_t", seglabel=seglabel(lang, r)),
                             tr(lang, "rec_hotn_b", share=P(r["share"], 1), share90=P(r["share_risk"], 1), metric=seg["metric"],
                                mob=seg["mob"], mult=mult(r["mult"])), ("hotn", seg_f(r))))
        unc = seg["hot"][~seg["hot"]["covered"] & (seg["hot"]["net"] >= 0)]
        for _, r in unc.head(2).iterrows():
            recs.append((3 + 100 * r["shortfall"] / max(seg["amt"], 1), tr(lang, "rec_hot_t", seglabel=seglabel(lang, r)),
                         tr(lang, "rec_hot_b", share=P(r["share"], 1), share90=P(r["share_risk"], 1), metric=seg["metric"],
                            mob=seg["mob"], mult=mult(r["mult"]), net=P(r["net"]), booknet=P(b["net"])), ("hot", seg_f(r))))
        neg = seg["seg"][(seg["seg"]["net"] < 0) & (seg["seg"]["share"] >= 3) & (seg["seg"]["dim"] != "term")].sort_values("net")
        for _, r in neg.head(1).iterrows():
            recs.append((3.5, tr(lang, "rec_neg_t", seglabel=seglabel(lang, r)),
                         tr(lang, "rec_neg_b", net=P(r["net"]), booknet=P(b["net"]), mob=seg["mob"]), ("neg", seg_f(r))))
        for _, r in (seg["cool"] if has_int else seg["cool"].iloc[0:0]).head(1).iterrows():
            recs.append((1.5, tr(lang, "rec_cool_t", seglabel=seglabel(lang, r)),
                         tr(lang, "rec_cool_b", metric=seg["metric"], mult=mult(r["mult"]), net=P(r["net"]), booknet=P(b["net"])),
                         ("cool", seg_f(r))))
    if vtr and vtr["rel"] > 0.2 and vtr.get("sig", True):
        recs.append((2.5 + vtr["rel"], tr(lang, "rec_vin_t"),
                     tr(lang, "rec_vin_b", metric=vtr["metric"], mob=vtr["mob"], new=P(vtr["new"]), old=P(vtr["old"])),
                     ("vin", dict(base_f, metric=vtr["metric"], mob=vtr["mob"], new=P(vtr["new"]), old=P(vtr["old"]), thr=P(1.25 * vtr["old"])))))
    if avg_roll and (avg_roll["M1-M2"] >= 35 or (cm1_rise is not None and cm1_rise > 0.2)):
        recs.append((2.0 + avg_roll["M1-M2"] / 100, tr(lang, "rec_roll_t"), tr(lang, "rec_roll_b", rate=P(avg_roll["M1-M2"], 1)),
                     ("roll", dict(base_f, rate=P(avg_roll["M1-M2"], 1), target=P(0.85 * avg_roll["M1-M2"], 1)))))
    if fpd_tr and fpd_tr["rel"] > 0.2 and fpd_tr["sig"]:
        recs.append((2.2 + fpd_tr["rel"], tr(lang, "rec_fpd_t"),
                     tr(lang, "rec_fpd_b", k=k, old=P(fpd_tr["old"]), new=P(fpd_tr["new"]), nm=6),
                     ("fpd", dict(base_f, old=P(fpd_tr["old"]), new=P(fpd_tr["new"]), thr=P(1.25 * fpd_tr["old"])))))
    cap_share = None
    if bm and bm.get("rate_cap"):
        _r = pd.to_numeric(lo["interest_rate"], errors="coerce")
        _a = pd.to_numeric(lo["origination_amount"], errors="coerce")
        if _r.notna().mean() > 0.5 and _a.sum() > 0:
            cap_share = 100 * _a[_r > bm["rate_cap"]["value"] + 1e-9].sum() / _a[_r.notna()].sum()
            if cap_share >= 5:
                capv = bm["rate_cap"]["value"]
                recs.append((2.7 + cap_share / 100, tr(lang, "rec_cap_t", cap=f"{capv:g}"),
                             tr(lang, "rec_cap_b", share=P(cap_share, 1), cap=f"{capv:g}"),
                             ("cap", dict(base_f, cap=LOC(f"{capv:g}"), cap_v=capv,
                                          mob=seg["mob"] if seg is not None and isinstance(seg["mob"], int) else 6))))
    if bm and bm.get("flag_line") and lt == "p2p" and last is not None and last["r90"] >= 0.8 * bm["flag_line"]["value"]:
        above = last["r90"] > bm["flag_line"]["value"]
        recs.append((3.2 if above else 2.6, tr(lang, "rec_flag_above_t" if above else "rec_flag_t", line=bl(bm["flag_line"]["label"], lang)),
                     tr(lang, "rec_flag_above_b" if above else "rec_flag_b", own=P(last["r90"]), gap=LOC(f"{abs(bm['flag_line']['value'] - last['r90']):.2f}")),
                     ("flag_above" if above else "flag", dict(base_f, own=P(last["r90"]), line=P(bm["flag_line"]["value"])))))
    b6 = None
    _v6 = vin[vin["months_on_book"] == 6].sort_values("vintage").tail(6)
    if len(_v6) >= 3:
        b6 = (_v6["dpd90p"] * _v6["orig"]).sum() / _v6["orig"].sum()
    _v3 = vin[vin["months_on_book"] == 3].sort_values("vintage").tail(6)
    b3 = (_v3["dpd30p"] * _v3["orig"]).sum() / _v3["orig"].sum() if len(_v3) >= 3 else None
    if growth is not None and growth > 50 and long_book:
        recs.append((1.8, tr(lang, "rec_growth_t"), tr(lang, "rec_growth_b", g=P(growth, 0), own=P(last["r90"])),
                     ("growth", dict(base_f, b6=P(b6) if b6 is not None else None, thr=P(1.25 * b6) if b6 is not None else None))))
    if confirms:
        recs.append((1.2, tr(lang, "rec_data_t"), tr(lang, "rec_data_b", n=len(confirms), first=short_point(confirms[0])), ("data", dict(base_f))))
    _cm1 = avg_roll.get("C-M1") if avg_roll else None
    recs.append((1.0, tr(lang, "rec_mon_t"), tr(lang, "rec_mon_b", k=k),
                 ("mon", dict(base_f, b3=P(b3) if b3 is not None else None, fpd=P(fpd_avg) if fpd_avg is not None and np.isfinite(fpd_avg) else None,
                              cm1=P(_cm1) if _cm1 is not None and np.isfinite(_cm1) else None))))
    if level != "full":
        recs.append((1.9 if level == "status_only" else 1.4, tr(lang, "rec_hist_t" if level != "ledger" else "rec_sched_t"), tr(lang, "rec_hist_b_" + level),
                     ("hist" if level != "ledger" else "sched", dict(base_f))))
    recs = sorted(recs, key=lambda x: -x[0])[:5]

    # ---------- markdown
    L = []
    w = L.append
    date = args.date or pd.Timestamp.today().strftime("%Y-%m-%d")
    w(f"# {tr(lang, 'title')}")
    w("")
    w(f"**{tr(lang, 'cover_for', client=args.client)}**")
    w("")
    w(f"*{tr(lang, 'cover_by', date=date)}*")
    w("")
    obs = stock["obs_month"].iloc[-1] if len(stock) else H["as_of"][:7]
    w(tr(lang, "cover_scope", loans=N(H["loans_used"]), amount=money(H["origination_amount"]), cur=cur,
         first=H["origination_from"][:7], last=H["origination_to"][:7], obs=obs))
    w("")
    w(tr(lang, "cover_privacy", n=min_n))
    w("")
    # exec summary
    w(f"## {tr(lang, 'h_exec')}")
    w("")
    headline = []
    if bm and last is not None:
        own, ref = last["r90"], bm["headline"]["value"]
        key = "hl_bm_near" if abs(own - ref) / ref < 0.15 else ("hl_bm_above" if own > ref else "hl_bm_below")
        h = tr(lang, key, own=P(own), bm=P(ref), bmlabel=bl(bm["headline"]["label"], lang))
        if growth is not None and growth > 50 and long_book and own < ref:
            h += tr(lang, "hl_young")
        if "bank" in bm["headline"]["label"]["en"].lower() and lt != "bank":
            h += tr(lang, "hl_bank_ref")
        headline.append(h)
    if vtr:
        key = "hl_trend_worse" if vtr["rel"] > 0.1 else ("hl_trend_better" if vtr["rel"] < -0.1 else "hl_trend_flat")
        if key != "hl_trend_flat" and not vtr.get("sig", True):
            key = "hl_trend_small"
        headline.append(tr(lang, key, metric=vtr["metric"], mob=vtr["mob"], new=P(vtr["new"]), old=P(vtr["old"]), loans=N(vtr.get("loans", 0))))
    w(f"**{headline[0]}**" if headline else "")
    w("")
    p1 = page1_chart(out, lang, stock, vin, bm) if level != "status_only" else None
    if p1:
        w(p1)
        w("")
    w(f"### {tr(lang, 'exec_findings')}")
    w("")
    finds = headline[1:]
    if seg is not None:
        if len(seg["hot"]):
            r = seg["hot"].iloc[0]
            finds.append(tr(lang, "hl_hot_noint" if not has_int else "hl_hot" if not r["covered"] else "hl_hot_cov", seglabel=seglabel(lang, r, cap=True), share=P(r["share"], 1), share90=P(r["share_risk"], 1),
                            metric=seg["metric"], mob=seg["mob"], mult=mult(r["mult"]), net=P(r["net"]), booknet=P(seg["book"]["net"])))
        else:
            finds.append(tr(lang, "hl_nohot", metric=seg["metric"], mob=seg["mob"]))
    if fpd_avg is not None:
        trd = "trend_flat"
        if fpd_tr and fpd_tr["sig"]:
            trd = "trend_up" if fpd_tr["rel"] > 0.1 else ("trend_down" if fpd_tr["rel"] < -0.1 else "trend_flat")
        if flow is not None:
            finds.append(tr(lang, "hl_ew", k=k, fpd=P(fpd_avg), nm=len(f_recent), fpdtrend=tr(lang, trd), flow=P(flow, 2)))
        elif avg_roll and np.isfinite(avg_roll.get("M1-M2", np.nan)):
            finds.append(tr(lang, "hl_ew2", k=k, fpd=P(fpd_avg), nm=len(f_recent), fpdtrend=tr(lang, trd),
                            cm1=P(avg_roll["C-M1"]), m12=P(avg_roll["M1-M2"], 1)))
    if not finds:
        finds.append(tr(lang, "hl_too_small", loans=N(H["loans_used"]), n=min_n))
        if last is not None and pd.notna(last.get("r30")):
            more = (tr(lang, "ew_fpd_pooled", fpd=P(small_fpd["fpd"]), n=N(small_fpd["n"]), k=args.fpd_days) if small_fpd else "") + \
                   (tr(lang, "ew_roll_pooled", cm1=P(small_cm1)) if small_cm1 is not None else "")
            finds.append(tr(lang, "hl_small_book", r30=P(last["r30"]), r90=P(last["r90"]), more=more))
    for i, f_ in enumerate(finds, 1):
        w(f"{i}. {f_}")
    w("")
    w(f"### {tr(lang, 'exec_actions')}")
    w("")
    for i, (_, t, _, _) in enumerate(recs, 1):
        w(f"{i}. {t}")
    w("")
    # plain words for the terms this page uses, for an owner with no risk team (definitions as in appendix A)
    page1 = "\n".join(headline + finds + [t for _, t, _, _ in recs])
    gl = [k for k, pat in (("gl_r90", r"90\+ ratio|90\+ 比例|[Rr]asio 90\+|TWP90"), ("gl_vin", r"[Vv]intage|批次"), ("gl_mob", r"MOB"),
                           ("gl_dpd", r"DPD\d+\+"), ("gl_fpd", r"FPD\d+\+"), ("gl_roll", r"roll rate|迁徙率|Roll rate|C-M1"))
          if re.search(pat, page1)]
    if gl:
        sep = "；" if lang == "zh" else "; "
        m_ = re.search(r"MOB(\d+)", page1); f_ = re.search(r"FPD(\d+)\+", page1)
        kw_ = {"gl_mob": dict(m=m_.group(1) if m_ else 6), "gl_fpd": dict(k=f_.group(1) if f_ else 30),
               "gl_r90": dict(twp=tr(lang, "gl_twp") if "TWP90" in page1 else "")}
        w(f"*{tr(lang, 'gl_head')}{'：' if lang == 'zh' else ': '}" + sep.join(tr(lang, g_, **kw_.get(g_, {})) for g_ in gl) + ("。" if lang == "zh" else ".") + "*")
        w("")
    w("<!-- pagebreak -->")
    # data quality
    w(f"## {tr(lang, 'h_dq')}")
    w("")
    nmap = len(set().union(*[set(v) for v in mapping.values()])) if mapping else 0
    w(tr(lang, "dq_intro" if level == "full" else "dq_intro_" + level, nmap=nmap) + " " + tr(lang, "dq_ready" if checks.get("ready", True) else "dq_notready"))
    w("")
    if level == "ledger":
        # Describe the schedule the kit actually rebuilt (flat, declining balance, from typical payments ...),
        # taken from the data step's own assumption; the generic note is only a fallback.
        assumed = next((c for c in confirms if c.startswith(("There is no repayment schedule", "没有还款计划", "Tidak ada jadwal angsuran"))), None)
        sp = "" if lang == "zh" else " "
        w(f"{tr(lang, 'dq_ledger_head')}{sp}{assumed}{sp}{tr(lang, 'dq_ledger_tail')}" if assumed else tr(lang, "dq_ledger_note"))
        w("")
    tu = H.get("term_unit", "months")
    tmix = H.get("term_mix_orig") if tu in ("weeks", "days") and H.get("term_mix_orig") else H.get("term_mix", {})
    tkey = "term_lvl_" + tu if tu in ("weeks", "days") and H.get("term_mix_orig") else "term_lvl"
    terms = sorted(((float(t), c) for t, c in tmix.items()), key=lambda x: -x[1])[:3]
    tot = sum(tmix.values()) or 1
    rows = [[tr(lang, "dq_path"), tr(lang, "path_" + level)],
            [tr(lang, "dq_loans"), f"{N(H['loans_used'])} / {N(H['loans_in'])}"],
            [tr(lang, "dq_amount"), money(H["origination_amount"]) + cur],
            [tr(lang, "dq_period"), f"{H['origination_from']} – {H['origination_to']}"],
            [tr(lang, "dq_asof"), H["as_of"]],
            *([[tr(lang, "dq_rows"), N(H["installments_used"])]] if level in ("full", "ledger") else []),
            [tr(lang, "dq_perf"), f"{N(H['performance_rows'])} (MOB0–{H['max_mob']})"],
            [tr(lang, "dq_rate"), P(H["weighted_rate_annual_pct"], 1)],
            [tr(lang, "dq_terms"), ", ".join(f"{tr(lang, tkey, t=t)} {100 * c / tot:.0f}%" for t, c in terms)]]
    mc = H.get("markup_check")
    if mc:
        rows.append([tr(lang, "dq_check"), tr(lang, "dq_check_val", implied=P(mc["implied_rate"], 1),
                                              contract=P(mc["contract_rate"], 1), mob=mc["mob"])])
    w(md_table([tr(lang, "dq_t_item"), tr(lang, "dq_t_val")], rows))
    w("")
    w(f"### {tr(lang, 'dq_confirm')}")
    w("")
    shown = [c for c in confirms if not (level == "ledger" and c.startswith(("There is no repayment schedule", "没有还款计划", "Tidak ada jadwal angsuran")))]
    for c in shown or [tr(lang, "dq_none")]:
        w(f"- {c}")
    w("")
    w(f"### {tr(lang, 'dq_fyi')}")
    w("")
    for c in fyis or [tr(lang, "dq_none")]:
        w(f"- {c}")
    w("")
    w(f"### {tr(lang, 'dq_assume')}")
    w("")
    for c in checks.get("notes", []):
        # the data step points to its CONFIRM list, which the report shows as the note at the start of this section
        c = (c.replace("(see the assumption under CONFIRM)", "(see the note at the start of this section)")
              .replace("（见上面【请确认】里的假设）", "（见本节开头的说明）")
              .replace("(lihat asumsi di bawah MOHON KONFIRMASI)", "(lihat penjelasan di awal bagian ini)"))
        w(f"- {clean_issue(c)}")
    w("")
    w("<!-- pagebreak -->")
    # asset quality
    w(f"## {tr(lang, 'h_aq')}")
    w("")
    if level == "status_only":
        w(tr(lang, "aq_status_intro", d=H["as_of"]))
        w("")
        vv = vin.sort_values("vintage")
        u = unit_for(vv["orig"].values)
        w(md_table([tr(lang, "aq_t_vin"), tr(lang, "aq_t_mob"), tr(lang, "aq_t_loans"), tr(lang, "aq_t_amt"), "DPD30+", "DPD90+"],
                   [[r["vintage"], int(r["months_on_book"]), N(r["loans"]), amt_u(r["orig"], u), P(r["dpd30p"]), P(r["dpd90p"])] for _, r in vv.iterrows()]))
        w("")
    else:
        w(tr(lang, "aq_intro"))
        w("")
    mobs = [m for m in (3, 6, 9, 12) if (vin["months_on_book"] == m).any()] if level != "status_only" else []
    piv30 = vin.pivot(index="vintage", columns="months_on_book", values="dpd30p")
    piv90 = vin.pivot(index="vintage", columns="months_on_book", values="dpd90p")
    base = vin[vin["months_on_book"] == 0].set_index("vintage")
    u = unit_for(base["orig"].values)
    rows = []
    for v in sorted(base.index):
        r = [v, N(base.loc[v, "loans"]), amt_u(base.loc[v, "orig"], u)]
        r += [P(piv30.loc[v, m]) if m in piv30.columns and pd.notna(piv30.loc[v, m]) else "" for m in mobs]
        r += [P(piv90.loc[v, m]) if m in piv90.columns and pd.notna(piv90.loc[v, m]) else "" for m in mobs if m >= 6]
        rows.append(r)
    hdr = [tr(lang, "aq_t_vin"), tr(lang, "aq_t_loans"), tr(lang, "aq_t_amt")] + [f"DPD30+ MOB{m}" for m in mobs] + \
          [f"DPD90+ MOB{m}" for m in mobs if m >= 6]
    if level != "status_only":
        w(md_table(hdr, rows) if rows else tr(lang, "aq_small", n=min_n))
        w("")
    if vtr:
        w(tr(lang, "aq_trend_note", n=vtr["n"], mob=vtr["mob"], metric=vtr["metric"], new=P(vtr["new"]), old=P(vtr["old"])))
        w("")
    if "ch_vin" in files:
        w(f"![vintage]({files['ch_vin']})")
        w("")
    w("<!-- pagebreak -->")
    # early warning
    w(f"## {tr(lang, 'h_ew')}")
    w("")
    if not len(fpd3) and not len(fpdk):
        has_inst = len(rp) > 0 and rp["due_date"].notna().any() and rp["payment_date"].notna().any()
        w(tr(lang, "ew_fpd_small", n=min_n) + (tr(lang, "ew_fpd_pooled", fpd=P(small_fpd["fpd"]), n=N(small_fpd["n"]), k=args.fpd_days)
                                                if small_fpd else "") if has_inst else tr(lang, "ew_no_fpd"))
        w("")
    else:
        w(tr(lang, "ew_fpd_intro", k=k))
        w("")
    ft = fpd3.merge(fpdk, on="due_month", how="outer", suffixes=("_3", "_k")).sort_values("due_month").tail(9)
    rows = [[r["due_month"], N(r["loans_due_3"] if pd.notna(r.get("loans_due_3")) else r["loans_due_k"]),
             P(r["fpd_3"]) if pd.notna(r.get("fpd_3")) else "", P(r["fpd_k"]) if pd.notna(r.get("fpd_k")) else ""] for _, r in ft.iterrows()]
    if rows:
        w(md_table([tr(lang, "ew_t_month"), tr(lang, "ew_t_due"), "FPD3+", f"FPD{k}+"], rows))
        w("")
    if "ch_fpd" in files:
        w(f"![{tr(lang, 'ch_fpd')}]({files['ch_fpd']})")
        w("")
    rt = roll.dropna(how="all", subset=["C-M1", "M1-M2", "M2-M3", "M3-M4"])
    w(tr(lang, "ew_roll_intro") if len(rt) else
      (tr(lang, "ew_roll_small", n=min_n) + (tr(lang, "ew_roll_pooled", cm1=P(small_cm1)) if small_cm1 is not None else ""))
      if len(roll_all) and roll_all["n"].sum() > 0 else tr(lang, "ew_no_roll"))
    w("")
    rt = roll.dropna(how="all", subset=["C-M1", "M1-M2", "M2-M3", "M3-M4"]).tail(6)
    rows = [[r["obs_month"]] + [P(r[c]) if pd.notna(r[c]) else "" for c in ("C-M1", "M1-M2", "M2-M3", "M3-M4")] for _, r in rt.iterrows()]
    if avg_roll:
        rows.append([f"**{tr(lang, 'ew_pooled', nm=len(rr))}**"] + [f"**{P(avg_roll[c])}**" if np.isfinite(avg_roll[c]) else "" for c in ("C-M1", "M1-M2", "M2-M3", "M3-M4")])
    if rows:
        w(md_table([tr(lang, "ew_t_cal"), "C-M1", "M1-M2", "M2-M3", "M3-M4"], rows))
        w("")
    if flow is not None:
        w(tr(lang, "ew_flow", nm=len(rr), flow=P(flow, 2)))
        w("")
    if "ch_roll" in files:
        w(f"![{tr(lang, 'ch_roll')}]({files['ch_roll']})")
        w("")
    w("<!-- pagebreak -->")
    # segments
    if seg is not None:
        b = seg["book"]
        w(f"## {tr(lang, 'h_seg')}")
        w("")
        sk = "seg_intro_status" if level == "status_only" else "seg_intro" if has_int else "seg_intro_noint"
        w(tr(lang, sk, mob=str(seg["mob"]).lstrip("≥"), nl=N(seg["nloans"]), amt=money(seg["amt"]) + cur, metric=seg["metric"], ftp=f"{args.ftp:g}"))
        w("")
        hdr = [tr(lang, "seg_t_level"), tr(lang, "seg_t_loans"), tr(lang, "seg_t_share"), tr(lang, "seg_t_rate"),
               tr(lang, "seg_t_risk", metric=seg["metric"], mob=seg["mob"]), tr(lang, "seg_t_mult"), tr(lang, "seg_t_net", mob=seg["mob"])]
        rows = [[f"**{tr(lang, 'seg_book')}**", N(b["loans"]), "100%", P(b["rate"], 1), P(b["risk"]), mult(1.0), P(b["net"])]]
        for _, r in seg["seg"].iterrows():
            rows.append([seglabel(lang, r, cap=True), N(r["loans"]), P(r["share"], 1), P(r["rate"], 1), P(r["risk"]), mult(r["mult"]), P(r["net"])])
        if not has_int:
            hdr, rows = hdr[:-1], [r_[:-1] for r_ in rows]
        w(md_table(hdr, rows))
        w("")
        if "term" in seg["dims"]:
            w(tr(lang, "seg_term_note", mob=seg["mob"]))
            w("")
        w(f"### {tr(lang, 'seg_hot_h')}")
        w("")
        if len(seg["hot"]):
            for _, r in seg["hot"].head(4).iterrows():
                w("- " + (drop_net if not has_int else str)(tr(lang, "seg_hot_item", seglabel=seglabel(lang, r, cap=True), share=P(r["share"], 1), share90=P(r["share_risk"], 1),
                            metric=seg["metric"], mult=mult(r["mult"]), net=P(r["net"]), booknet=P(b["net"])))
                  + " " + tr(lang, "seg_unk" if not has_int else "seg_cov" if r["covered"] else "seg_uncov"))
        else:
            w("- " + tr(lang, "seg_nohot", metric=seg["metric"]))
        w("")
        if len(seg["cool"]):
            w(f"### {tr(lang, 'seg_cool_h')}")
            w("")
            for _, r in seg["cool"].head(3).iterrows():
                w("- " + (drop_net if not has_int else str)(tr(lang, "seg_cool_item", seglabel=seglabel(lang, r, cap=True), metric=seg["metric"], mult=mult(r["mult"]),
                            net=P(r["net"]), booknet=P(b["net"]))))
            w("")
        if "ch_seg" in files:
            w(f"![seg]({files['ch_seg']})")
            w("")
        w("<!-- pagebreak -->")
    else:
        w(f"## {tr(lang, 'h_seg')}")
        w("")
        w(tr(lang, "seg_small"))
        w("")
    # benchmark
    date_gap = None
    if bm:
        w(f"## {tr(lang, 'h_bm', country=bl(bm['country'], lang))}")
        w("")
        w(tr(lang, "bm_intro", source=bl(bm["source"], lang), note=bl(bm["metric_note"], lang)))
        w("")
        rows = []
        if last is not None:
            rows.append([f"**{tr(lang, 'bm_own', month=last['obs_month'])}**", f"**{P(last['r90'])}**"])
            rows.append([tr(lang, "bm_own30", month=last["obs_month"]), P(last["r30"])])
        rows.append([bl(bm["headline"]["label"], lang), P(bm["headline"]["value"])])
        if bm.get("flag_line"):
            fl = bl(bm["flag_line"]["label"], lang)
            rows.append([fl[:1].upper() + fl[1:] if lang == "id" else fl, P(bm["flag_line"]["value"], 1)])
        for rf in bm.get("refs", []):
            rows.append([bl(rf["label"], lang), P(rf["value"])])
        if growth is not None:
            rows.append([tr(lang, "bm_own_growth", month=last["obs_month"]), P(growth, 1)])
        if bm.get("growth"):
            rows.append([bl(bm["growth"]["label"], lang), P(bm["growth"]["value"], 1)])
        if cap_share is not None:
            rows.append([tr(lang, "bm_cap_row", cap=f"{bm['rate_cap']['value']:g}"), P(cap_share, 1)])
        w(md_table([tr(lang, "bm_t_metric"), tr(lang, "bm_t_val")], rows))
        w("")
        if last is not None and bm.get("flag_line") and lt in ("p2p", "unknown"):
            gap = last["r90"] - bm["flag_line"]["value"]
            w(tr(lang, "bm_gap_flag", gap=LOC(f"{abs(gap):.2f}"), dir=tr(lang, "above" if gap > 0 else "below"), line=bl(bm["flag_line"]["label"], lang)))
            w("")
        if cap_share is not None and cap_share >= 1:
            capv = f"{bm['rate_cap']['value']:g}"
            w(tr(lang, "bm_cap_note", share=P(cap_share, 1), cap=capv, label=bl(bm["rate_cap"]["label"], lang)))
            w("")
        if bm.get("context"):
            w(bl(bm["context"], lang))
            w("")
        if growth is not None and growth > 50 and long_book:
            w(tr(lang, "bm_growth_warn", g=P(growth, 0)))
            w("")
        if last is not None:
            own_p, bm_p = pd.Period(last["obs_month"], "M"), pd.Period(bm["as_of"], "M")
            date_gap = (bm_p - own_p).n
            if date_gap > 6:
                w(tr(lang, "bm_date_warn", own=last["obs_month"], bm=bm["as_of"]))
                w("")
        if "ch_bm" in files:
            w(f"![{tr(lang, 'ch_bm')}]({files['ch_bm']})")
            w("")
        w("<!-- pagebreak -->")
    # recommendations
    w(f"## {tr(lang, 'h_rec')}")
    w("")
    import next_steps as NS
    plan = NS.Plan(lang)
    w(NS.T[lang]["intro"])
    intro_at = len(L) - 1
    w("")
    for i, (_, t, body, how) in enumerate(recs, 1):
        w(f"**{i}. {t}**")
        w("")
        w(body)
        w("")
        for line in NS.how_lines(lang, how[0], how[1], plan):
            w(line)
        w("")
    if not plan.items:   # no query to point to (e.g. current status only): no appendix B, so the intro does not mention it
        L[intro_at] = NS.T[lang]["intro_noq"]
    # next
    if getattr(args, "selfserve", False):
        w(f"## {tr(lang, 'h_next_ss')}")
        w("")
        for key in ("ss_intro", "ss_how", "ss_cta"):
            w(tr(lang, key))
            w("")
    else:
        w(f"## {tr(lang, 'h_next')}")
        w("")
        w(tr(lang, "next_intro"))
        w("")
        for key in ("next_m1", "next_m2", "next_m3"):
            w("- " + tr(lang, key))
        w("")
        w(tr(lang, "next_how"))
        w("")
        if not args.no_price:
            w(f"**{tr(lang, 'next_price')}**")
            w("")
        w(tr(lang, "next_cta"))
        w("")
    w("<!-- pagebreak -->")
    w(f"## {tr(lang, 'h_app')}")
    w("")
    for it in S[lang]["app_items"]:
        w("- " + it.format(k=k, n=min_n, wo=args.writeoff_dpd))
    w("")
    if plan.items:
        w("<!-- pagebreak -->")
        for line in NS.appendix(lang, plan, min_n):
            w(line)
    md = "\n".join(L)
    stem = f"diagnostic-report-{lang}"
    (out / f"{stem}.md").write_text(md)

    # ---------- analyst notes (internal, Chinese)
    A = ["# 分析师核对清单（内部，不发给客户）", "",
         f"报告：{stem}.md / .pdf。生成于 {pd.Timestamp.now():%Y-%m-%d %H:%M}，客户：{args.client}，国家：{args.country or '无'}。", "",
         "## 发出前必须看", ""]
    A.append(f"- 一页结论的每个数字回到 tables/ 里核对一遍；建议是规则自动起草的，按客户实际情况改写或删掉（当前 {len(recs)} 条）。")
    if level == "ledger":
        A.append("- 还款计划是从收款流水反推的（方式见第 2 节：贷款清单写了每期应还额（或只有全部应还总额）、首期或到期应还日的，诊断包已按这些列排，否则按 flat 等额分期）。先看第 2 节的自检（常见收款额和反推每期应还额对得上的比例），低于 70% 就和客户确认还款方式，或用 lenty_onboard.py --ledger-install payments 重跑；拿到实际计划就换成完整路径。")
    elif level != "full":
        A.append("- 数据路径不是完整还款记录（" + tr("zh", "path_" + level) + "），报告已按这条路径删掉了算不了的部分，结果解读会上先讲清楚。")
    if any("Kol" in i["text"] for i in issues):
        A.append("- 用了 Kol 五级分类换算：默认对照表在 template/kol_mapping.csv（bank / multifinance / p2p 三套，--lender-type p2p 或 multifinance 会自动用对应那套），和客户逐级确认天数区间，确认后的版本用 lenty_onboard.py --kol-map 重跑。")
    if confirms:
        A.append(f"- 第 2 节有 {len(confirms)} 条「需要确认」：最好在结果解读会前和客户确认，确认后用 lenty_onboard.py 的相应参数重跑。")
    if date_gap is not None and date_gap > 6:
        A.append(f"- 客户数据截至 {last['obs_month']}，行业数据是 {bm['as_of']}，差 {date_gap} 个月；报告里已加说明。真实客户若差这么多，先问是否有更新数据。")
    if growth is not None and growth > 50 and long_book:
        A.append(f"- 盘子 12 个月增长 {growth:.0f}%，时点 90+ 比例偏好看；报告已提示，结果解读会上口头再讲一遍。")
    if seg is not None:
        A.append(f"- 客群在 MOB{seg['mob']} 比较（{seg['nloans']} 笔）。维度：{', '.join(seg['dims'])}。新老客、渠道、产品缺失时报告里就没有，可以向客户要这几列再跑。")
        if not len(seg["hot"]):
            A.append("- 没找到热点客群：考虑交叉维度（评级 × 期限）或向客户要更多字段，再决定结论怎么写。")
    if bm is None:
        A.append("- 没有指定国家，报告里没有行业对比。")
    if lang == "id":
        A.append("- 这是印尼语版：文字由 Claude 起草，没有经过印尼语母语者审校。发给客户前请母语者通读一遍（第 2 节「需要确认」的条目也是自动生成的印尼语）。")
    A.append("- 第 7 节每条建议下的「怎么做」和附录 B 的查询也是规则起草的：阈值（自己前 6 期平均的 1.25 倍、连续两个月；试点客群回到其他客群 1.3 倍以内；M1-M2 三个月降约 15%）是起点，按客户的产品和数据量改；附录 B 的查询标了 PostgreSQL 的要在 Postgres 上跑，其余 PostgreSQL / SQLite 都能跑。")
    A.append("- 不写客户名以外的任何出借方名称；样例跑出的报告对外一律叫「样例数据」。")
    A.append("- 价格页：" + ("已含首期服务价格（每月 1,500 美元，3 个月）。不想写价格就加 --no-price 重跑。" if not args.no_price else "已去掉价格（--no-price）。"))
    A += ["", "## 自动起草的建议（按得分排序）", ""]
    for s_, t, body, how in recs:
        A.append(f"- [{s_:.2f}] {t}（怎么做：{how[0]}）")
    A += ["", "## 关键数字", "",
          f"- 最近 90+ 比例：{P(last['r90']) if last is not None else '–'}（{last['obs_month'] if last is not None else ''}）",
          (f"- 批次趋势：MOB{vtr['mob']} {vtr['metric']} 最近 {vtr['n']} 批 {P(vtr['new'])}，之前 {P(vtr['old'])}（相对变化 {100 * vtr['rel']:+.0f}%）"
           if vtr else "- 批次趋势：批次不够，无法比较"),
          f"- FPD{k}+ 近 {len(f_recent)} 月平均：{P(fpd_avg)}" + (f"；最近 3 月 {P(fpd_tr['new'])}，之前 3 月 {P(fpd_tr['old'])}" if fpd_tr else ""),
          f"- 迁徙率（近 {len(rr)} 月合计）：" + "，".join(f"{c} {P(v)}" for c, v in avg_roll.items()) + f"；四个月后进 90+：{P(flow, 3) if flow is not None else '–（有档位笔数不足）'}"]
    (out / f"analyst-notes-{lang}.md").write_text("\n".join(A) + "\n")

    if not args.no_pdf:
        import lenty_md2pdf as md2pdf
        md2pdf.render(out / f"{stem}.md", out / f"{stem}.pdf", lang=lang,
                      title=tr(lang, "title"), footer=f"Lenty AI · {args.client} · " + {"en": "Confidential", "zh": "保密", "id": "Rahasia"}[lang])
    return out / f"{stem}.md"

def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    src = ap.add_mutually_exclusive_group(required=True)
    src.add_argument("--onboard-dir", nargs="+", help="output folder(s) of lenty_onboard.py; the language of each is detected (give an en and a zh run for --lang both)")
    src.add_argument("--loans", nargs="+", help="raw loan file(s); runs lenty_onboard.py first")
    src.add_argument("--data", nargs="+", help="raw files of any kind (kinds detected); runs lenty_onboard.py first")
    ap.add_argument("--repayments", nargs="+", default=[])
    ap.add_argument("--snapshot", nargs="+", default=[], help="loan status file(s), if there is no repayment history")
    ap.add_argument("--onboard-args", nargs=argparse.REMAINDER, default=[], help="extra lenty_onboard.py options, put last")
    ap.add_argument("--client", default="Sample lender (sample data)")
    ap.add_argument("--country", choices=["ID", "PH", "MY"], help="benchmark country (see benchmarks.json)")
    ap.add_argument("--currency", default="")
    ap.add_argument("--lang", default="both", help="report language(s): zh, en, id, a comma list such as en,id, "
                                                    "both (zh + en, the default) or all (zh + en + id)")
    ap.add_argument("--out", required=True)
    ap.add_argument("--min-n", type=int, default=30)
    ap.add_argument("--fpd-days", type=int, default=30)
    ap.add_argument("--ftp", type=float, default=6.0, help="annual funding cost %% for net margin")
    ap.add_argument("--writeoff-dpd", type=int, default=180, help="only used for the appendix text; set the same in onboarding")
    ap.add_argument("--date", help="report date shown on the cover (default today)")
    ap.add_argument("--no-price", action="store_true", help="leave the first-phase price out")
    ap.add_argument("--selfserve", action="store_true", help="self-serve run: section 8 offers the free analyst review instead of the paid first phase")
    ap.add_argument("--no-pdf", action="store_true")
    ap.add_argument("--lender-type", default="unknown", choices=["p2p", "multifinance", "bank", "coop", "other", "unknown"],
                    help="what kind of lender: picks the industry figure to compare with (ID: P2P TWP90 vs multifinance NPF) and "
                         "whether the regulator's P2P flag line applies")
    a = ap.parse_args(argv)
    sys.path.insert(0, str(HERE))
    langs = {"both": ["zh", "en"], "all": ["zh", "en", "id"]}.get(a.lang) or [x.strip() for x in a.lang.split(",") if x.strip()]
    if not langs or any(x not in ("zh", "en", "id") for x in langs):
        ap.error("--lang takes zh, en, id, a comma list of them, both or all")
    jobs = []  # (lang, onboard_dir)
    if a.loans or a.data:
        files = []
        for flag, v in (("--loans", a.loans), ("--data", a.data), ("--repayments", a.repayments), ("--snapshot", a.snapshot)):
            if v:
                files += [flag] + list(v)
        for lg in langs:
            od = Path(a.out) / ("data" if len(langs) == 1 else f"data-{lg}")
            cmd = [sys.executable, "-I", str(ONBOARD)] + files + ["--out", str(od), "--lang", lg, "--no-charts", "--writeoff-dpd", str(a.writeoff_dpd)] + ([] if "--country" in a.onboard_args or not a.country else ["--country", a.country]) + ([] if "--kol-scheme" in a.onboard_args or a.lender_type not in KOL_SCHEMES else ["--kol-scheme", a.lender_type]) + a.onboard_args
            rc = subprocess.run(cmd).returncode
            if rc not in (0,):
                print(f"lenty_onboard.py exit {rc}: fix the data issues in {od}/report.md first", file=sys.stderr)
                return rc
            jobs.append((lg, str(od)))
    else:
        found = {}
        for d in a.onboard_dir:
            found.setdefault(onboard_lang(Path(d)), d)
        for lg in langs:
            if lg in found:
                jobs.append((lg, found[lg]))
            elif len(langs) == 1 and len(a.onboard_dir) == 1:
                print(f"warning: {a.onboard_dir[0]} looks like a {onboard_lang(Path(a.onboard_dir[0]))} onboarding run; "
                      f"section 2 texts will not be in {lg}. Rerun lenty_onboard.py with --lang {lg}.", file=sys.stderr)
                jobs.append((lg, a.onboard_dir[0]))
            else:
                print(f"warning: no {lg} onboarding run given, so no {lg} report. Use the one-step mode (--data/--loans) "
                      f"or add an onboarding folder run with --lang {lg}.", file=sys.stderr)
    for lg, od in jobs:
        b = argparse.Namespace(**vars(a))
        b.lang, b.onboard_dir = lg, od
        if lg == "zh" and b.client == "Sample lender (sample data)":
            b.client = "样例出借方（样例数据）"
        if lg == "id" and b.client == "Sample lender (sample data)":
            b.client = "Pemberi pinjaman contoh (data sampel)"
        p = build(b)
        print("report:", p)
    return 0 if jobs else 2

def onboard_lang(d):
    """Language an onboarding run was written in (its issue and note texts)."""
    try:
        c = json.loads((d / "checks.json").read_text())
    except Exception:
        return "en"
    if c.get("lang") in ("zh", "en", "id"):
        return c["lang"]
    txt = " ".join(i.get("text", "") for i in c.get("issues", [])) + " ".join(c.get("notes", []))
    return "zh" if any("\u4e00" <= ch <= "\u9fff" for ch in txt) else "en"

if __name__ == "__main__":
    sys.exit(main())
