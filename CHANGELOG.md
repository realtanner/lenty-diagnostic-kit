# Changelog

What changed in each version of the Lenty self-serve diagnostic kit. Each version is a git tag and a GitHub release with the same notes. To check that your copy matches a version, see "Version and checksums" in the README.

## v0.1.8 (unreleased)

- General ledgers grouped by account (a "Buku Besar" / General Ledger export with an account heading above each block and no account column): the headings are read as the account, and one entry's lines in different blocks are put back together by date and number. When only the loan account's block is exported, its credits are read as principal repaid (an installment counts as paid once its principal is in) and section 2 asks to confirm that no write-offs sit in it.
- Ledgers of the cash and bank accounts alone (no loan account): money received is read as a payment only where its description holds a loan number from the loan list; savings deposits and other income are left out, and section 2 says so.
- Transaction lists by customer from accounting software ("Transaction List by Customer", customer payment lists: a type column with Invoice and Payment rows and one Amount, no debit and credit): only the payment rows are read as repayments, customer heading and total rows are left out, and the loan number is found in the number or memo text.
- Header row of a journal export with title rows above it: the kit now counts the journal's own column names (Account, Debit, Credit and their Indonesian, Malay and Chinese names) when it looks for the header, so a data row with loan words in it is no longer taken for the header.
- Report page 1 has one small chart under the headline: the book's 90+ ratio over the last 12 months with the industry figure (and the regulator's flag line where there is one), or, without month-end figures, DPD30+ at MOB3 of the latest vintages.

## v0.1.7 (2026-12-31)

- Apache Fineract / Mifos X transaction table (m_loan_transaction): the type code in transaction_type_enum is read (2 repayment counted; disbursements, accruals, waivers and the rest left out), and rows flagged is_reversed = 1 are left out. Next to the repayment schedule, it dates the part-paid installments the schedule leaves undated (collections applied to the oldest installment first), so they no longer count as unpaid. New optional column is_reversed (also reversed, is_voided, dibatalkan).
- A column headed like a term ("期数", "No. of repayments") on installment rows (a due date, no disbursement date) whose values count 1, 2, 3 ... within each loan is read as the installment number; the column mapping no longer calls it the loan term.
- First run: missing packages are installed quietly (no pip notices, no font warnings in the output). If they can't be installed (no pip, a system-managed Python, no internet), the kit says why and prints the three commands to set up a separate Python environment, with your own file names filled in. Python older than 3.10 gets a plain message. README: Windows commands and checksum check.
- Report page 1 ends with the words it uses, in plain language (90+ ratio, vintage, MOB, DPD, FPD, roll rate; only those on the page, as defined in appendix A), for owners with no risk team.
- Collections kept in accounting software (a journal or general-ledger export from QuickBooks, Xero, Jurnal.id, Accurate, AutoCount, SQL Account, Kingdee, Yonyou and the like, with English, Indonesian, Malay or Chinese account names: Account, Debit, Credit, one line per account): a deposit that debits cash or a bank and credits a loan account is read as one payment, using the cash received; loan releases, write-offs, voided entries and expenses are left out, and an amount credited to a late-charge account is read as the late fee. The loan number can sit inside a memo, description or reference ("Payment PN-2025-01511"); the kit finds it by matching the loan list. Section 2 says which accounts were read.
- Apache Fineract / Mifos X database exports (m_loan with m_loan_repayment_schedule): the schedule is linked through the loan's internal id, "principal_amount" on installment rows is read as the principal due, the period-unit codes (term_period_frequency_enum 0 / 1 / 2 / 3 = days / weeks / months / years) are read, and numeric status codes such as 300 / 600 are no longer taken for Kol grades. Part-paid installments carry no date in that table, so they count as unpaid and section 2 says so.
- Small books (a few hundred loans, no month with 30 loans): page 1 now gives the whole book's current 30+ and 90+ ratios with the pooled first-payment default and C-M1 roll rate, and section 4 shows the pooled figures and says how many loans a month needs, instead of saying the data has no history.
- Summary tables only (no loan-level data): balances by disbursement month and months on book, a vintage triangle of rates (one sheet per DPD30+ / DPD90+), or month-end balances by days-late band, with headers in any of the kit's languages. The kit reads the bands' days from the column names and makes a shorter report: vintage rates, the book's 30+ and 90+ ratios with the industry comparison, an approximate C-M1 from month-end totals, and a sentence for each part that needs one row per loan. check_columns and the header check page say "summary tables". Mixed with loan-level files, a summary table is left out with a note.
- Report, section 8: the free analyst review now links to the request form on lentyai.com (in the report's language) besides the email address.
- Installment schedules exported from core-banking systems (one row per installment, money as dotted paths such as "principal.amount.expected", "principal.amount.paid", "interest.amount.due"): the expected amounts are read as due, the paid amounts as paid, and ".due" (what is still unpaid on the installment) is not taken for an amount due or the loan amount. "number" is the installment number, and when an installment has both a date paid in full ("repaidDate") and a last payment date ("lastPaidDate"), the last payment date is used, so part payments keep their date. Fee and penalty amounts per installment are read by exact name only. With such a schedule the kit takes the full path (no schedule rebuilt from collections).

## v0.1.6 (2026-12-30)

- Loan term and maturity date both in the loan list: the kit now checks them against each other. Section 2 lists the loans where the maturity is more than 1.5 months off the term (count, later or earlier, three example loan numbers), which usually means an extension, rescheduling or an entry error; the term column is used. If most dates are off, or the off ones all fall in one or two months, section 2 says the column is probably not the maturity date (for example a next due date).
- Loan status words from common loan software: "Defaulted", "In default", "Missed repayment", "Past maturity" and "Gagal bayar" are read as overdue (days unknown); "Not defaulted" as current. Rates written with a capitalised unit ("5% / Month", "36% P.A.") are read.
- Indonesian report for Philippine or Malaysian books: the industry comparison text is now in Indonesian too.
- Section 2: when the monthly snapshot has no balance column, the snapshot check says so instead of printing "nan%".
- Unrecognised status words no longer stop the run or drop loans when there are repayment records: lateness comes from the repayments, and only those snapshot rows are left out of the status cross-check (section 2 still asks what the words mean).
- Core-banking API exports (e.g. a flattened loan-account and transaction dump): camelCase and dotted field names ("loanAmount", "disbursementDetails.disbursementDate") are read, ISO dates with a time zone are read, a transactions file of every type counts only repayments (adjustments and reversals are netted, disbursements and interest or fee postings are left out; section 2 says so), a transaction file that links by the loan's internal key instead of the loan number is linked through the loan list, applications that were never disbursed (no disbursement date) are left out with a note, and "Active (in arrears)" / ACTIVE_IN_ARREARS is read as overdue.
- Loan lists exported from Loandisk-style software: a "Repayment Cycle" column is read as the payment frequency, and a "Due" column that holds the total to repay (not the installment) is used as the total.
- Loan list only, with a total-paid column ("Paid") and statuses that give no days late ("Open", "Active", "Defaulted"): the kit no longer stops. It rebuilds each loan's schedule (as for a collections ledger) and applies the total paid to it oldest installment first; the first installment due by the data date and not covered gives the days late. Section 2 says these are estimates. A "Last Repayment" column is the cross-check and, with no data date given, sets it. A balance column that is really the remaining total to repay is replaced by the schedule's principal left. Section 7 no longer points to appendix B when there are no queries for it.
- Chinese column headers (exports of Chinese-run lenders' systems): 借据号, 放款日期, 放款金额（元）, 期数 / 借款期限（天）, 日利率 / 月利率, 应还日期, 应还本金, 实还金额, 实还日期, 逾期天数, 剩余本金 and others are read like their English names, and 姓名 / 手机号 / 身份证号 are dropped as personal data. Chinese status words (正常, 逾期, 已结清, 核销, 关注 / 次级 / 可疑 / 损失), 是 / 否 in a repeat-customer column, and dates written 2026年1月14日 are read. English and Indonesian PDF reports now show a lender's Chinese column names instead of blanks.

## v0.1.5 (2026-12-29)

v0.1.4 was not released on its own; everything planned for it is in this version.

- Report, section 7: every recommendation now comes with a short how-to (first step, what to watch, when to act, how often). New appendix B gives the matching SQL on the standard tables (`create_tables.sql` loads them into PostgreSQL; most queries also run on SQLite). Code blocks are kept in the PDF.
- Loan lists with no repayment history: the installment amount and the first or last due date in the list are now used to rebuild the schedule (before, the kit assumed flat equal installments). If the list has only the total amount to repay, the installment is worked out from that total.
- Loan term: when there is no term column, the kit takes the term from the maturity (last due date) column, in days or whole months. Section 2 says so.
- A loan-number column that starts at 1 (first loan = 1) is read as such; the new-customer share is shown in section 2.
- More column names for Indonesian exports (SLIK, cooperative software, multifinance; about 60 aliases), Malaysian and Philippine maturity and total-due columns.
- Report wording: the industry comparison says whether your ratio is higher (worse) or lower (better) than the industry figure, and loan-amount bands say which currency they are in. Indonesian wording fixes.
- check_columns preview and the kit now read every column the same way (checked on 19 test books, CSV and Excel).

## v0.1.3 (2026-12-24)

- Report, section 2: for a loan list plus a collections ledger, the note now describes the schedule the kit actually rebuilt (flat, or equal principal with interest on the declining balance).
- Report, sections 7 and 8: recommendations no longer assume a flat rate; the follow-up meeting is a 45-minute results session.
- An installment amount or due date in a loan list with no repayment history is listed as not used (it was shown as mapped).
- About 60 more column-name aliases for public Southeast Asian formats (OJK Pusdafil, SLIK, Mifos, Malaysian moneylender ledgers).
- Indonesian wording fixes; Indonesian percentages are written as 1.234,5.

## v0.1.2 (2026-12-23)

- Reads three more kinds of small-lender export: Indonesian cooperative books (No. Rekening and payment history), Philippine Taglish books with weekly and monthly loans mixed, and Malaysian receipt ledgers with late charges.
- Indonesian collectibility (Kol) grades follow the current OJK day bands: the 5-grade P2P bands, and a separate set for multifinance companies. `--lender-type p2p|multifinance` picks the right one.
- Indonesian report: `--lang id`.
- Cooperatives are compared with the multifinance NPF figure.
- Report, section 2, says the data was read in the lender's own environment. The run ends with a note on which output files hold aggregates only.

## v0.1.1 (2026-12-23)

- Reads a month-only column (Bulan, Jan-2026, 2025-03) as the snapshot month, so monthly long-format status tables work.

## v0.1.0 (2026-12-23)

- First public version. Reads a lender's loan list plus any repayment schedule or history, monthly status, aging report or collections ledger (CSV or Excel; column names in English, Indonesian, Malay or Tagalog), drops personal-data columns on read, and writes an ~8-page diagnostic report in English or Chinese, Markdown and PDF: vintage DPD30+/90+ curves, first payment default, roll rates, segment hot spots, comparison with Indonesia, Philippines or Malaysia industry figures, and recommendations. No network calls.
