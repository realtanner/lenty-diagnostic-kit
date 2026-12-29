"""'How to do it' steps under each recommendation (report section 7) and the query appendix (appendix B).

Each recommendation in diagnostic_report.py carries a kind (hot, neg, roll, fpd, ...) and a few facts from the lender's own
data. This module turns them into four short lines (first step, what to watch, when to act, how often) and collects the
queries those lines point to. The queries run on Lenty's four canonical tables (the kit's CSV output + create_tables.sql),
follow the same definitions as the report (amount-based, point-in-time DPD, charged-off balance kept in vintage 90+,
portfolio ratio without written-off loans, C-M1 on balances, FPD by first due month), and are written so that most run
on both PostgreSQL and SQLite; the ones with date arithmetic are PostgreSQL and say so.

Thresholds are starting points drafted from the lender's own levels (Lenty reactive-analytics practice: compare with a
rolling baseline and require two periods in a row, so one noisy month does not raise an alarm):
  - early indicators: 2 months in a row above 1.25x the lender's own average of the previous 6 periods
  - a segment under test: back within 1.3x the rest of the book (the same 1.3x that picks hot segments in section 5)
  - growing a segment: stop adding volume when it is worse than the rest of the book 2 months in a row
  - collections: a first 3-month target of about 15% lower M1-M2
"""

# ======================================================================== text
T = {
"en": {
  "intro_noq": "Under each recommendation, **How to do it** gives the first step, what to watch, when to act and how often to look. The thresholds are starting points drafted from your own current levels; adjust them as you learn. To get the numbers each month, run this diagnostic again on the new month's export with the same settings and read the tables/ folder.",
  "intro": "Under each recommendation, **How to do it** gives the first step, what to watch, when to act and how often to look. The thresholds are starting points drafted from your own current levels; adjust them as you learn. There are two ways to get the numbers each month: run this diagnostic again on the new month's export with the same settings and read the tables/ folder, or run the queries in appendix B in your own database.",
  "how": "How to do it",
  "do": "First step:", "watch": "Watch:", "act": "When to act:", "freq": "How often:",
  "qref": "query {q} in appendix B", "qrefs": "queries {q} in appendix B", "qref2": "queries {q1} and {q2} in appendix B",
  "hot_do": "Pick one stricter rule for this segment (for example one score band higher, or a lower first-loan limit) or a higher price, apply it to new loans only and run it for one or two months. Leave the other segments as they are, so they serve as the comparison.",
  "hotn_do": "List the approval rules this segment goes through today (score cut-off, limits, income checks), pick the loosest one and tighten it for new loans for one or two months.",
  "seg_watch": "MOB3 DPD30+ of the loans made during the test against the rest of the book ({ref}; the condition for {seglabel} is already filled in).",
  "seg_act": "If the test loans come back within 1.3 times the rest of the book, use the new rule for all new loans in this segment. If they are still above 1.3 times, tighten one more step or stop new lending there.",
  "seg_freq": "Monthly. The first reading comes when the test loans reach MOB3, about 4–5 months after the start; until then look at their first payment default.",
  "seg_freq_nofpd": "Monthly. The first reading comes when the test loans reach MOB3, about 4–5 months after the start.",
  "neg_do": "Work out this segment's net margin to MOB{mob} for each vintage and the price rise it would need ({ref}). The last column is the annual rate increase needed to break even: missing margin × 12 ÷ months of balance outstanding.",
  "neg_act": "If that rise is within the legal cap and what your borrowers will accept, raise the price on new loans. If it is not, stop new lending in this segment.",
  "neg_freq": "Once now to decide; then every quarter, with the newest vintages, to check the segment is back above zero.",
  "cool_do": "Grow it in steps: raise this segment's new lending by about 20% a month (higher limits, more marketing, or slightly looser approval), changing one lever at a time.",
  "cool_watch": "MOB3 DPD30+ of the new loans against the rest of the book ({ref}).",
  "cool_act": "Keep growing while its MOB3 DPD30+ stays at or below the rest of the book. If it is above the rest two months in a row, hold its share where it is.",
  "monthly": "Monthly.",
  "vin_do": "Split the amount lent in the last 3 vintages and the 3 before by {dim} ({ref}) and look for any value whose share moved by more than 5 points. Then list the policy, model and channel changes of the same months with their dates and see which one lines up.",
  "vin_watch": "{metric} at MOB{mob} of each new vintage ({ref}); the latest vintages are at {new}, the ones before at {old}.",
  "vin_act": "Treat the value you find the way section 5 does: tighten or reprice it. If two new vintages in a row are above {thr} (1.25 times {old}), do not wait: undo or tighten the most recent change first.",
  "vin_freq": "Once now; then monthly for each new vintage.",
  "roll_do": "Every day, pull a list of loans 1–10 days past due and not fully paid, largest amount first, and contact each one that day; send a reminder 1–3 days before each due date. {ref} is that list on the standard tables.",
  "roll_do_nolist": "Every day, pull a list of loans 1–10 days past due from your system, largest amount first, and contact each one that day; send a reminder 1–3 days before each due date.",
  "roll_watch": "The monthly M1-M2 roll rate ({ref}), now {rate}.",
  "roll_act": "Set a first target for the next three months: {target} (about 15% lower). If it has not come down by then, move the first contact to the due date itself or add a second contact.",
  "roll_freq": "The list daily; the roll rate monthly.",
  "fpd_do": "For the next two months, pull a weekly list of new loans whose first installment is more than 3 days late ({ref}) and read their applications: do they share a channel, an agent, an area or a device, and are the contact details real?",
  "fpd_watch": "FPD{k}+ by first due month, split by {dim} ({ref}); the last 3 months are at {new}, the 3 before at {old}.",
  "fpd_watch_nodim": "FPD{k}+ by first due month ({ref}); the last 3 months are at {new}, the 3 before at {old}.",
  "fpd_act": "Where the late first payments cluster, stop or add checks on that source first. If FPD{k}+ is above {thr} (1.25 times {old}) two months in a row, tighten identity and affordability checks on all new applications.",
  "fpd_freq": "The list weekly; FPD monthly. A due month is complete only {k} days after it ends.",
  "cap_do": "List the products the cap applies to. Check the share of each month's new lending priced above {cap}% ({ref1}) and each segment's net margin to MOB{mob} with interest cut back to {cap}% ({ref2}; see the column net_margin_at_cap_pct).",
  "cap_do_nonet": "List the products the cap applies to and check the share of each month's new lending priced above {cap}% ({ref1}). With monthly loan status or repayment history, appendix B adds a query for each segment's net margin at the cap.",
  "neg_do_status": "Take this segment's net margin from section 5 (tables/segments.csv, column net). The annual rate increase needed to break even is about the missing margin × 12 ÷ the months of balance outstanding.",
  "cap_act": "Once you know which loans the cap covers, the share of covered new loans above the cap should be zero. Segments whose net margin turns negative at the cap need stricter approval or no new lending (section 5).",
  "cap_freq": "The new-loan share monthly; the net margin again after every price change.",
  "flag_do": "Write down now the one or two weakest segments in section 5 that you would slow first, and who decides, so you can act the same week the ratio gets close.",
  "flag_above_do": "This week, tighten approval for the weakest segments in section 5 and move the first collections contact to the first days after the due date (see the daily list in the collections recommendation, if there is one).",
  "flag_watch": "The monthly 90+ ratio without written-off loans ({ref}), now {own} against a line of {line}.",
  "flag_act": "Within one point of the line: tighten the segments you wrote down and act earlier in collections. Over the line: stop new lending in those segments until the ratio is back under it.",
  "flag_above_act": "The ratio should fall every month. If it has not fallen for two months in a row, pause new lending in those segments.",
  "flag_freq": "Monthly; every two weeks once the ratio is within one point of the line.",
  "flag_above_freq": "Every two weeks until the ratio is back under the line; monthly after that.",
  "growth_do": "Put vintage DPD90+ at MOB6 and MOB12 on the first line of your monthly risk report ({ref}), with the month-end ratio next to it.",
  "growth_watch": "DPD90+ at MOB6 of each new vintage; the last 6 vintages average {b6}.",
  "growth_watch_nob": "DPD90+ at MOB6 of each new vintage.",
  "growth_act": "If two new vintages in a row are above {thr} (1.25 times that average), find the segment behind it with section 5 and tighten it.",
  "growth_act_nob": "Set the target from the first 6 vintages that reach MOB6; if two new vintages in a row are above 1.25 times that average, find the segment behind it with section 5 and tighten it.",
  "mon_watch": "{items} ({ref}).",
  "mon_watch_plain": "{items}.",
  "mon_item_vin": "MOB3 DPD30+ of each vintage (your last 6 vintages average {v})",
  "mon_item_fpd": "FPD{k}+ by first due month (last 6 months average {v})",
  "mon_item_cm1": "C-M1 by month (last 6 months {v})",
  "mon_item_cur": "current DPD30+ of each vintage (section 3)",
  "mon_item_vin_n": "MOB3 DPD30+ of each vintage", "mon_item_fpd_n": "FPD{k}+ by first due month", "mon_item_cm1_n": "C-M1 by month",
  "mon_act": "When any of them is above 1.25 times its own average of the previous 6 periods two months in a row, use the segment split in section 5 to find which segment changed.",
  "mon_freq": "Monthly, after month-end. The simplest way: export the same files every month, run this diagnostic again with the same settings and read the new last row of {files} in the tables/ folder.",
  "mon_freq_status": "Monthly, after month-end: export the current status file again, run this diagnostic with the same settings and compare section 3 with the month before.",
  "data_do": "Give each point marked to confirm in section 2 to the person who runs your system exports and write down your answer for each (for example whether the amount lent is before or after fees), on one page.",
  "data_act": "With the definitions written down, run the diagnostic again with the same export and settings and check that those points are gone. Do the same whenever the export format changes.",
  "data_freq": "Once; again whenever the export changes.",
  "hist_do": "Export the installment repayment table from your system, one row per installment: loan ID, installment number, due date, principal due, interest due, payment date, principal paid, interest paid. Run the diagnostic again with it and the loan file.",
  "sched_do": "Export the repayment schedule from your system, one row per installment: loan ID, installment number, due date, principal due, interest due. Run the diagnostic again with it and the files you used this time.",
  "once": "Once.",
  "dim_grade": "risk grade", "dim_product": "product", "dim_channel": "channel", "dim_tenure": "new and repeat customers", "dim_term": "term",
  "app_h": "Appendix B: queries for the monthly routine",
  "app_intro": "These queries run on Lenty's four standard tables. The kit writes them as CSV files with create_tables.sql, so they load straight into a database. Unless marked PostgreSQL, a query runs on both PostgreSQL and SQLite. Definitions are the report's: amounts, not counts; charged-off balance stays in vintage 90+; the portfolio ratio leaves written-off loans out. Results from fewer than {n} loans move a lot from month to month; read them with care.",
  "pg_only": "PostgreSQL (date arithmetic).", "pg_list": "PostgreSQL (date arithmetic). Run it on your live database, so that today's date means today.",
  "q_vintage": "Vintage DPD30+ at MOB3, DPD90+ at MOB6 and MOB12",
  "q_seg_vintage": "{seglabel} against the rest of the book: MOB3 DPD30+ by vintage",
  "q_net": "Net margin to MOB{mob} by {grp}, and the price rise needed to break even",
  "q_net_seg": "{seglabel} against the rest: net margin to MOB{mob} and the price rise needed to break even",
  "q_roll": "Monthly C-M1 and M1-M2 roll rates (balances)",
  "q_stock": "Monthly portfolio DPD30+ and 90+ ratio (written-off loans left out)",
  "q_mix": "Amount lent by {dim} in each vintage (share of the vintage)",
  "q_cap_share": "Share of each month's new lending priced above {cap}% a year",
  "q_fpd": "FPD{k}+ by first due month and {dim}",
  "q_fpd_all": "FPD{k}+ by first due month",
  "q_fpd_list": "New loans whose first installment is more than 3 days late (last 60 days)",
  "q_collect": "Daily early collections list: installments 1–10 days past due and not fully paid",
},
"zh": {
  "intro_noq": "每条建议下面的「怎么做」写了第一步、盯什么、什么时候动、多久看一次。阈值是按你方现在的水平起草的起点，用一段时间后可以按经验调整。每月的数字：用新一个月导出的文件、同样的参数把这份诊断再跑一次，看 tables/ 文件夹里的表。",
  "intro": "每条建议下面的「怎么做」写了第一步、盯什么、什么时候动、多久看一次。阈值是按你方现在的水平起草的起点，用一段时间后可以按经验调整。每月的数字有两种拿法：用新一个月导出的文件、同样的参数把这份诊断再跑一次，看 tables/ 文件夹里的表；或者在你方数据库里跑附录 B 的查询。",
  "how": "怎么做",
  "do": "第一步：", "watch": "盯什么：", "act": "什么时候动：", "freq": "多久看一次：",
  "qref": "附录 B 查询 {q}", "qrefs": "附录 B 查询 {q}", "qref2": "附录 B 查询 {q1} 和 {q2}",
  "hot_do": "给这个客群选一条更严的规则（例如评分线提高一档、首贷额度下调），或者提高它的新贷款利率，只用在新放款上，先试 1–2 个月；其他客群不动，作为对照。",
  "hotn_do": "把这个客群现在要过的准入规则（评分线、额度、收入核查）列出来，挑最松的一条，对新贷款先收紧 1–2 个月。",
  "seg_watch": "试点期间放出的贷款，和其他客群比 MOB3 DPD30+（{ref}，{seglabel}的条件已经写好）。",
  "seg_act": "试点贷款降到其他客群的 1.3 倍以内，就把新规则用到这个客群的全部新贷款；仍高于 1.3 倍，再收紧一档或停放。",
  "seg_freq": "每月一次。试点贷款到 MOB3 才有第一个读数，大约在开始后 4–5 个月；在那之前先看它们的首期违约。",
  "seg_freq_nofpd": "每月一次。试点贷款到 MOB3 才有第一个读数，大约在开始后 4–5 个月。",
  "neg_do": "算出这个客群每个批次到 MOB{mob} 的净利差和要补的利率（{ref}）。最后一列是保本需要提高的年利率：亏掉的净利差 × 12 ÷ 资金占用月数。",
  "neg_act": "补的利率在监管上限以内、借款人也能接受，就对新贷款提价；补不上，就停止这个客群的新放款。",
  "neg_freq": "现在算一次做决定；之后每季度用最新批次复算，确认净利差回到 0 以上。",
  "cool_do": "分步放量：每月把这个客群的新放款额提高 20% 左右（提额、加营销或略放宽准入），一次只动一个杠杆。",
  "cool_watch": "新放出的贷款和其他客群比 MOB3 DPD30+（{ref}）。",
  "cool_act": "只要它的 MOB3 DPD30+ 不高于其他客群，就继续放量；连续两个月高于其他客群，就停在当前份额。",
  "monthly": "每月一次。",
  "vin_do": "把最近 3 个批次和之前 3 个批次的放款额按{dim}拆开（{ref}），找份额变化超过 5 个百分点的类别；再把同一段时间的政策、模型、渠道调整按日期列出来，看哪一项时间对得上。",
  "vin_watch": "每个新批次 MOB{mob} 的 {metric}（{ref}），最近几批是 {new}，之前是 {old}。",
  "vin_act": "找到的类别按第 5 节的做法收紧或提价；新批次连续两批高于 {thr}（{old} 的 1.25 倍），不用等原因查清，先撤回或收紧最近的那次调整。",
  "vin_freq": "现在查一次；之后每月看每个新批次。",
  "roll_do": "每天拉一张名单：逾期 1–10 天、还没还清的贷款，按欠款金额从大到小，当天逐个联系；每期到期前 1–3 天发一次提醒。{ref} 是这张名单在标准表上的写法。",
  "roll_do_nolist": "每天从系统里拉一张逾期 1–10 天的贷款名单，按欠款金额从大到小，当天逐个联系；每期到期前 1–3 天发一次提醒。",
  "roll_watch": "每月的 M1-M2 迁徙率（{ref}），现在是 {rate}。",
  "roll_act": "先定三个月的目标：降到 {target}（低约 15%）；三个月后没降，就把第一次联系提前到到期当天，或者加一次联系。",
  "roll_freq": "名单每天；迁徙率每月一次。",
  "fpd_do": "接下来两个月，每周拉一张首期逾期超过 3 天的新贷款名单（{ref}），逐笔看进件资料：是否集中在同一渠道、同一推广人、同一地区或同一设备，联系方式是否真实。",
  "fpd_watch": "按首期到期月、按{dim}拆开的 FPD{k}+（{ref}），最近 3 个月是 {new}，之前 3 个月是 {old}。",
  "fpd_watch_nodim": "按首期到期月的 FPD{k}+（{ref}），最近 3 个月是 {new}，之前 3 个月是 {old}。",
  "fpd_act": "首期逾期集中在哪个来源，就先停掉或对它加核查；FPD{k}+ 连续两个月高于 {thr}（{old} 的 1.25 倍），就收紧全部新进件的身份和还款能力核查。",
  "fpd_freq": "名单每周；FPD 每月一次。一个到期月要在月底后 {k} 天才完整。",
  "cap_do": "列出受上限约束的产品。看每月新放款里年利率高于 {cap}% 的金额占比（{ref1}），再看各客群按 {cap}% 封顶重算利息后到 MOB{mob} 的净利差（{ref2}，看 net_margin_at_cap_pct 这一列）。",
  "cap_do_nonet": "列出受上限约束的产品，看每月新放款里年利率高于 {cap}% 的金额占比（{ref1}）。补上每月状态或还款记录后，附录 B 会加上各客群封顶后净利差的查询。",
  "neg_do_status": "这个客群的净利差见第 5 节（tables/segments.csv 的 net 列）。保本需要提高的年利率约等于 亏掉的净利差 × 12 ÷ 资金占用月数。",
  "cap_act": "确认哪些贷款受约束后，受约束的新贷款里超上限的占比应该是 0；封顶后净利差变成负数的客群，按第 5 节收紧准入或停放。",
  "cap_freq": "新贷款占比每月看一次；每次调价后重算净利差。",
  "flag_do": "现在就把第 5 节里最弱的 1–2 个客群写下来，作为比例接近线时先收的对象，并定好谁来拍板，这样接近时当周就能动手。",
  "flag_above_do": "本周就收紧第 5 节里最弱客群的准入，并把第一次催收联系提前到到期后头几天（有催收那条建议时，按它的每日名单做）。",
  "flag_watch": "每月不含已核销贷款的 90+ 比例（{ref}），现在是 {own}，线是 {line}。",
  "flag_act": "离线不到 1 个点：收紧写下的客群，催收前移；超过线：停止这些客群的新放款，直到回到线下。",
  "flag_above_act": "比例应该每月下降；连续两个月没降，就暂停这些客群的新放款。",
  "flag_freq": "每月一次；离线不到 1 个点后改为每两周一次。",
  "flag_above_freq": "每两周一次，直到回到线下；之后每月一次。",
  "growth_do": "把 MOB6、MOB12 的批次 DPD90+ 放在每月风险报告的第一行（{ref}），月末比例放在旁边。",
  "growth_watch": "每个新批次 MOB6 的 DPD90+，最近 6 个批次平均是 {b6}。",
  "growth_watch_nob": "每个新批次 MOB6 的 DPD90+。",
  "growth_act": "新批次连续两批高于 {thr}（这个平均的 1.25 倍），用第 5 节找出是哪个客群，收紧它。",
  "growth_act_nob": "等前 6 个批次到了 MOB6，用它们的平均定目标；新批次连续两批高于平均的 1.25 倍，用第 5 节找出是哪个客群，收紧它。",
  "mon_watch": "{items}（{ref}）。",
  "mon_watch_plain": "{items}。",
  "mon_item_vin": "批次 MOB3 DPD30+（你方最近 6 个批次平均 {v}）",
  "mon_item_fpd": "按首期到期月的 FPD{k}+（最近 6 个月平均 {v}）",
  "mon_item_cm1": "每月 C-M1（最近 6 个月 {v}）",
  "mon_item_cur": "各批次当前 DPD30+（第 3 节）",
  "mon_item_vin_n": "批次 MOB3 DPD30+", "mon_item_fpd_n": "按首期到期月的 FPD{k}+", "mon_item_cm1_n": "每月 C-M1",
  "mon_act": "任何一个连续两个月高于它自己前 6 期平均的 1.25 倍，就用第 5 节的客群拆分找出是哪个客群变了。",
  "mon_freq": "每月一次，月结后。最省事的做法：每月导出同样的文件，用同样的参数把这份诊断再跑一次，看 tables/ 里 {files} 新增的最后一行。",
  "mon_freq_status": "每月一次，月结后：重新导出当前状态文件，用同样的参数再跑一次诊断，和上个月的第 3 节比。",
  "data_do": "把第 2 节里「需要确认」的每一条交给负责系统导出的同事，逐条写下你方的口径（例如放款金额是扣费前还是扣费后），整理成一页说明。",
  "data_act": "口径写定后，用同样的导出和参数再跑一次诊断，确认这些提示消失；以后导出格式一变就再核对一次。",
  "data_freq": "一次；导出格式变化时再做。",
  "hist_do": "从系统导出逐期还款表，每期一行：贷款编号、期数、应还日、应还本金、应还利息、实还日、实还本金、实还利息，和贷款表一起再跑一次诊断。",
  "sched_do": "从系统导出还款计划，每期一行：贷款编号、期数、应还日、应还本金、应还利息，和这次用的文件一起再跑一次诊断。",
  "once": "一次。",
  "dim_grade": "风险评级", "dim_product": "产品", "dim_channel": "渠道", "dim_tenure": "新老客", "dim_term": "期限",
  "app_h": "附录 B：每月例行用的查询",
  "app_intro": "下面的查询跑在 Lenty 标准四表上。诊断包输出的 CSV 和 create_tables.sql 可以直接建表载入。没有标 PostgreSQL 的查询在 PostgreSQL 和 SQLite 上都能跑。口径和报告一致：按金额而不是笔数；已核销余额留在批次 90+ 里；组合比例不含已核销贷款。少于 {n} 笔贷款的结果月度波动大，看的时候要留意。",
  "pg_only": "PostgreSQL（用到日期运算）。", "pg_list": "PostgreSQL（用到日期运算）。要跑在每天更新的库上，「今天」才是今天。",
  "q_vintage": "批次 MOB3 DPD30+、MOB6 和 MOB12 DPD90+",
  "q_seg_vintage": "{seglabel}和其他客群比：按批次的 MOB3 DPD30+",
  "q_net": "按{grp}的 MOB{mob} 净利差，以及保本需要提高的利率",
  "q_net_seg": "{seglabel}和其他客群比：MOB{mob} 净利差，以及保本需要提高的利率",
  "q_roll": "每月 C-M1 和 M1-M2 迁徙率（按余额）",
  "q_stock": "每月组合 DPD30+ 和 90+ 比例（不含已核销贷款）",
  "q_mix": "每个批次按{dim}的放款额（占该批次的份额）",
  "q_cap_share": "每月新放款中年利率高于 {cap}% 的金额占比",
  "q_fpd": "按首期到期月和{dim}的 FPD{k}+",
  "q_fpd_all": "按首期到期月的 FPD{k}+",
  "q_fpd_list": "首期逾期超过 3 天的新贷款（最近 60 天）",
  "q_collect": "每日早期催收名单：逾期 1–10 天且没还清的分期",
},
"id": {
  "intro_noq": "Di bawah setiap rekomendasi, **Cara menjalankannya** memuat langkah pertama, apa yang dipantau, kapan bertindak, dan seberapa sering dilihat. Ambang batasnya adalah titik awal yang disusun dari tingkat Anda saat ini; sesuaikan seiring pengalaman. Untuk mendapatkan angkanya setiap bulan, jalankan diagnostik ini lagi pada ekspor bulan baru dengan pengaturan yang sama lalu baca folder tables/.",
  "intro": "Di bawah setiap rekomendasi, **Cara menjalankannya** memuat langkah pertama, apa yang dipantau, kapan bertindak, dan seberapa sering dilihat. Ambang batasnya adalah titik awal yang disusun dari tingkat Anda saat ini; sesuaikan seiring pengalaman. Ada dua cara mendapatkan angkanya setiap bulan: jalankan diagnostik ini lagi pada ekspor bulan baru dengan pengaturan yang sama lalu baca folder tables/, atau jalankan kueri di lampiran B pada basis data Anda sendiri.",
  "how": "Cara menjalankannya",
  "do": "Langkah pertama:", "watch": "Pantau:", "act": "Kapan bertindak:", "freq": "Seberapa sering:",
  "qref": "kueri {q} di lampiran B", "qrefs": "kueri {q} di lampiran B", "qref2": "kueri {q1} dan {q2} di lampiran B",
  "hot_do": "Pilih satu aturan yang lebih ketat untuk segmen ini (misalnya batas skor satu tingkat lebih tinggi, atau plafon pinjaman pertama lebih rendah) atau harga yang lebih tinggi, terapkan hanya pada pinjaman baru selama satu atau dua bulan. Biarkan segmen lain seperti sekarang sebagai pembanding.",
  "hotn_do": "Daftarkan aturan persetujuan yang dilalui segmen ini sekarang (batas skor, plafon, pengecekan penghasilan), pilih yang paling longgar dan perketat untuk pinjaman baru selama satu atau dua bulan.",
  "seg_watch": "DPD30+ pada MOB3 dari pinjaman yang dicairkan selama uji coba, dibandingkan dengan bagian portofolio lainnya ({ref}; kondisi untuk {seglabel} sudah diisi).",
  "seg_act": "Jika pinjaman uji coba kembali ke paling banyak 1,3 kali bagian portofolio lainnya, pakai aturan baru untuk semua pinjaman baru di segmen ini. Jika masih di atas 1,3 kali, perketat satu langkah lagi atau hentikan pencairan baru di sana.",
  "seg_freq": "Bulanan. Angka pertama muncul saat pinjaman uji coba mencapai MOB3, sekitar 4–5 bulan setelah mulai; sebelum itu, lihat gagal bayar cicilan pertamanya.",
  "seg_freq_nofpd": "Bulanan. Angka pertama muncul saat pinjaman uji coba mencapai MOB3, sekitar 4–5 bulan setelah mulai.",
  "neg_do": "Hitung margin bersih segmen ini sampai MOB{mob} untuk setiap vintage dan kenaikan harga yang dibutuhkan ({ref}). Kolom terakhir adalah kenaikan bunga tahunan untuk impas: margin yang kurang × 12 ÷ jumlah bulan saldo beredar.",
  "neg_act": "Jika kenaikan itu masih di bawah batas bunga regulator dan dapat diterima peminjam, naikkan harga pinjaman baru. Jika tidak, hentikan pencairan baru di segmen ini.",
  "neg_freq": "Sekali sekarang untuk memutuskan; lalu setiap kuartal dengan vintage terbaru, untuk memastikan margin bersihnya kembali di atas nol.",
  "cool_do": "Kembangkan bertahap: naikkan pencairan baru segmen ini sekitar 20% per bulan (plafon lebih tinggi, pemasaran, atau persetujuan sedikit lebih longgar), ubah satu tuas setiap kali.",
  "cool_watch": "DPD30+ pada MOB3 dari pinjaman baru dibandingkan dengan bagian portofolio lainnya ({ref}).",
  "cool_act": "Teruskan selama DPD30+ MOB3-nya tidak lebih tinggi dari bagian lainnya. Jika lebih tinggi dua bulan berturut-turut, tahan porsinya di tingkat sekarang.",
  "monthly": "Bulanan.",
  "vin_do": "Pisahkan nominal pencairan 3 vintage terakhir dan 3 vintage sebelumnya menurut {dim} ({ref}) dan cari nilai yang porsinya bergeser lebih dari 5 poin. Lalu daftarkan perubahan kebijakan, model, dan kanal pada bulan-bulan yang sama beserta tanggalnya, dan lihat mana yang waktunya cocok.",
  "vin_watch": "{metric} pada MOB{mob} untuk setiap vintage baru ({ref}); vintage terbaru di {new}, sebelumnya di {old}.",
  "vin_act": "Tangani nilai yang ditemukan seperti di bagian 5: perketat atau naikkan harganya. Jika dua vintage baru berturut-turut di atas {thr} (1,25 kali {old}), jangan menunggu: batalkan atau perketat perubahan terakhir lebih dulu.",
  "vin_freq": "Sekali sekarang; lalu bulanan untuk setiap vintage baru.",
  "roll_do": "Setiap hari, tarik daftar pinjaman yang terlambat 1–10 hari dan belum lunas, dari nominal terbesar, lalu hubungi masing-masing pada hari itu juga; kirim pengingat 1–3 hari sebelum setiap jatuh tempo. {ref} adalah daftar itu pada tabel standar.",
  "roll_do_nolist": "Setiap hari, tarik daftar pinjaman yang terlambat 1–10 hari dari sistem Anda, dari nominal terbesar, lalu hubungi masing-masing pada hari itu juga; kirim pengingat 1–3 hari sebelum setiap jatuh tempo.",
  "roll_watch": "Roll rate M1-M2 bulanan ({ref}), sekarang {rate}.",
  "roll_act": "Tetapkan target tiga bulan pertama: {target} (sekitar 15% lebih rendah). Jika belum turun, majukan kontak pertama ke hari jatuh tempo atau tambah satu kontak lagi.",
  "roll_freq": "Daftar setiap hari; roll rate bulanan.",
  "fpd_do": "Selama dua bulan ke depan, tarik daftar mingguan pinjaman baru yang cicilan pertamanya terlambat lebih dari 3 hari ({ref}) dan baca berkas pengajuannya: apakah berasal dari kanal, agen, wilayah, atau perangkat yang sama, dan apakah data kontaknya benar?",
  "fpd_watch": "FPD{k}+ menurut bulan jatuh tempo pertama, dipisah menurut {dim} ({ref}); 3 bulan terakhir di {new}, 3 bulan sebelumnya di {old}.",
  "fpd_watch_nodim": "FPD{k}+ menurut bulan jatuh tempo pertama ({ref}); 3 bulan terakhir di {new}, 3 bulan sebelumnya di {old}.",
  "fpd_act": "Di sumber tempat keterlambatan cicilan pertama mengumpul, hentikan atau tambahkan pengecekan lebih dulu. Jika FPD{k}+ di atas {thr} (1,25 kali {old}) dua bulan berturut-turut, perketat pengecekan identitas dan kemampuan bayar untuk semua pengajuan baru.",
  "fpd_freq": "Daftar mingguan; FPD bulanan. Satu bulan jatuh tempo baru lengkap {k} hari setelah bulan itu berakhir.",
  "cap_do": "Daftarkan produk yang terkena batas bunga. Periksa porsi pencairan baru setiap bulan yang berbunga di atas {cap}% ({ref1}) dan margin bersih setiap segmen sampai MOB{mob} dengan bunga dipotong ke {cap}% ({ref2}; lihat kolom net_margin_at_cap_pct).",
  "cap_do_nonet": "Daftarkan produk yang terkena batas bunga dan periksa porsi pencairan baru setiap bulan yang berbunga di atas {cap}% ({ref1}). Dengan status pinjaman bulanan atau riwayat pembayaran, lampiran B menambahkan kueri margin bersih setiap segmen pada batas itu.",
  "neg_do_status": "Ambil margin bersih segmen ini dari bagian 5 (tables/segments.csv, kolom net). Kenaikan bunga tahunan untuk impas kira-kira margin yang kurang × 12 ÷ jumlah bulan saldo beredar.",
  "cap_act": "Setelah jelas pinjaman mana yang terkena batas, porsi pinjaman baru yang terkena dan berada di atas batas harus nol. Segmen yang margin bersihnya menjadi negatif pada batas itu perlu persetujuan lebih ketat atau dihentikan pencairannya (bagian 5).",
  "cap_freq": "Porsi pinjaman baru bulanan; margin bersih dihitung ulang setiap kali harga berubah.",
  "flag_do": "Tuliskan sekarang satu atau dua segmen terlemah di bagian 5 yang akan diperlambat lebih dulu, dan siapa yang memutuskan, agar Anda bisa bertindak pada minggu yang sama saat rasio mendekati batas.",
  "flag_above_do": "Minggu ini, perketat persetujuan untuk segmen terlemah di bagian 5 dan majukan kontak penagihan pertama ke hari-hari awal setelah jatuh tempo (lihat daftar harian di rekomendasi penagihan, jika ada).",
  "flag_watch": "Rasio 90+ bulanan tanpa pinjaman yang dihapus buku ({ref}), sekarang {own} terhadap batas {line}.",
  "flag_act": "Dalam satu poin dari batas: perketat segmen yang sudah ditulis dan majukan penagihan. Di atas batas: hentikan pencairan baru di segmen itu sampai rasio kembali di bawah batas.",
  "flag_above_act": "Rasio harus turun setiap bulan. Jika tidak turun dua bulan berturut-turut, hentikan sementara pencairan baru di segmen itu.",
  "flag_freq": "Bulanan; setiap dua minggu setelah rasio berada dalam satu poin dari batas.",
  "flag_above_freq": "Setiap dua minggu sampai rasio kembali di bawah batas; bulanan setelah itu.",
  "growth_do": "Taruh DPD90+ vintage pada MOB6 dan MOB12 di baris pertama laporan risiko bulanan Anda ({ref}), dengan rasio akhir bulan di sebelahnya.",
  "growth_watch": "DPD90+ pada MOB6 untuk setiap vintage baru; rata-rata 6 vintage terakhir {b6}.",
  "growth_watch_nob": "DPD90+ pada MOB6 untuk setiap vintage baru.",
  "growth_act": "Jika dua vintage baru berturut-turut di atas {thr} (1,25 kali rata-rata itu), cari segmen penyebabnya dengan bagian 5 dan perketat.",
  "growth_act_nob": "Tetapkan target dari 6 vintage pertama yang mencapai MOB6; jika dua vintage baru berturut-turut di atas 1,25 kali rata-rata itu, cari segmen penyebabnya dengan bagian 5 dan perketat.",
  "mon_watch": "{items} ({ref}).",
  "mon_watch_plain": "{items}.",
  "mon_item_vin": "DPD30+ pada MOB3 setiap vintage (rata-rata 6 vintage terakhir Anda {v})",
  "mon_item_fpd": "FPD{k}+ menurut bulan jatuh tempo pertama (rata-rata 6 bulan terakhir {v})",
  "mon_item_cm1": "C-M1 per bulan (6 bulan terakhir {v})",
  "mon_item_cur": "DPD30+ terkini setiap vintage (bagian 3)",
  "mon_item_vin_n": "DPD30+ pada MOB3 setiap vintage", "mon_item_fpd_n": "FPD{k}+ menurut bulan jatuh tempo pertama", "mon_item_cm1_n": "C-M1 per bulan",
  "mon_act": "Jika salah satunya di atas 1,25 kali rata-ratanya sendiri dari 6 periode sebelumnya dua bulan berturut-turut, gunakan pemisahan segmen di bagian 5 untuk menemukan segmen yang berubah.",
  "mon_freq": "Bulanan, setelah tutup bulan. Cara termudah: ekspor berkas yang sama setiap bulan, jalankan diagnostik ini lagi dengan pengaturan yang sama, dan baca baris terakhir yang baru di {files} dalam folder tables/.",
  "mon_freq_status": "Bulanan, setelah tutup bulan: ekspor lagi berkas status terkini, jalankan diagnostik dengan pengaturan yang sama, dan bandingkan bagian 3 dengan bulan sebelumnya.",
  "data_do": "Serahkan setiap poin yang perlu dikonfirmasi di bagian 2 kepada orang yang menangani ekspor sistem Anda, dan tuliskan jawaban Anda untuk setiap poin (misalnya apakah nominal pencairan sebelum atau sesudah biaya) dalam satu halaman.",
  "data_act": "Setelah definisinya tertulis, jalankan diagnostik lagi dengan ekspor dan pengaturan yang sama dan pastikan poin-poin itu hilang. Lakukan hal yang sama setiap kali format ekspor berubah.",
  "data_freq": "Sekali; lagi setiap kali format ekspor berubah.",
  "hist_do": "Ekspor tabel pembayaran angsuran dari sistem Anda, satu baris per cicilan: ID pinjaman, nomor cicilan, tanggal jatuh tempo, pokok terutang, bunga terutang, tanggal bayar, pokok dibayar, bunga dibayar. Jalankan diagnostik lagi dengan tabel itu dan berkas pinjaman.",
  "sched_do": "Ekspor jadwal angsuran dari sistem Anda, satu baris per cicilan: ID pinjaman, nomor cicilan, tanggal jatuh tempo, pokok terutang, bunga terutang. Jalankan diagnostik lagi dengan jadwal itu dan berkas yang dipakai kali ini.",
  "once": "Sekali.",
  "dim_grade": "tingkat risiko", "dim_product": "produk", "dim_channel": "kanal", "dim_tenure": "nasabah baru dan berulang", "dim_term": "tenor",
  "app_h": "Lampiran B: kueri untuk rutinitas bulanan",
  "app_intro": "Kueri ini berjalan pada empat tabel standar Lenty. Kit menuliskannya sebagai berkas CSV beserta create_tables.sql, sehingga bisa langsung dimuat ke basis data. Kecuali bertanda PostgreSQL, kueri berjalan di PostgreSQL maupun SQLite. Definisinya sama dengan laporan: berdasarkan nominal, bukan jumlah pinjaman; saldo yang dihapus buku tetap di 90+ vintage; rasio portofolio tidak memasukkan pinjaman yang dihapus buku. Hasil dari kurang dari {n} pinjaman bergerak banyak dari bulan ke bulan; bacalah dengan hati-hati.",
  "pg_only": "PostgreSQL (memakai aritmetika tanggal).", "pg_list": "PostgreSQL (memakai aritmetika tanggal). Jalankan pada basis data harian Anda, agar tanggal hari ini memang hari ini.",
  "q_vintage": "DPD30+ vintage pada MOB3, DPD90+ pada MOB6 dan MOB12",
  "q_seg_vintage": "{seglabel} dibandingkan dengan bagian lainnya: DPD30+ MOB3 per vintage",
  "q_net": "Margin bersih sampai MOB{mob} menurut {grp}, dan kenaikan harga untuk impas",
  "q_net_seg": "{seglabel} dibandingkan dengan bagian lainnya: margin bersih sampai MOB{mob} dan kenaikan harga untuk impas",
  "q_roll": "Roll rate C-M1 dan M1-M2 bulanan (berdasarkan saldo)",
  "q_stock": "Rasio DPD30+ dan 90+ portofolio bulanan (tanpa pinjaman yang dihapus buku)",
  "q_mix": "Nominal pencairan menurut {dim} di setiap vintage (porsi dari vintage)",
  "q_cap_share": "Porsi pencairan baru setiap bulan yang berbunga di atas {cap}% per tahun",
  "q_fpd": "FPD{k}+ menurut bulan jatuh tempo pertama dan {dim}",
  "q_fpd_all": "FPD{k}+ menurut bulan jatuh tempo pertama",
  "q_fpd_list": "Pinjaman baru yang cicilan pertamanya terlambat lebih dari 3 hari (60 hari terakhir)",
  "q_collect": "Daftar penagihan awal harian: cicilan terlambat 1–10 hari dan belum lunas",
},
}

DIM_KEY = {"risk_grade": "dim_grade", "product": "dim_product", "channel": "dim_channel",
           "customer_tenure": "dim_tenure", "loan_term": "dim_term"}

# ======================================================================== SQL
D30 = ("balance_dpd_31_60 + balance_dpd_61_90 + balance_dpd_91_120 + balance_dpd_121_150\n"
       "           + balance_dpd_151_180 + balance_dpd_180_plus")
D90 = "balance_dpd_91_120 + balance_dpd_121_150 + balance_dpd_151_180 + balance_dpd_180_plus"


def lit(v):
    """A SQL string literal."""
    return "'" + str(v).replace("'", "''") + "'"


def seg_condition(r, bands=None):
    """SQL condition on loan_origination (alias o) that picks a section-5 segment, or None when the segment is one of the
    lender's own columns, which the standard tables don't carry."""
    dim, lvl = str(r["dim"]), str(r["level"])
    if dim in ("risk_grade", "product", "channel", "customer_tenure"):
        return f"o.{dim} = {lit(lvl)}"
    if dim == "amount" and bands and lvl in bands:
        lo, hi = bands[lvl]
        parts = []
        if lo is not None and lo > float("-inf"):
            parts.append(f"o.origination_amount >= {lo:g}")
        if hi is not None and hi < float("inf"):
            parts.append(f"o.origination_amount < {hi:g}")
        return " and ".join(parts) or None
    return None


def own_column_condition(r):
    col = str(r["dim"])[2:] if str(r["dim"]).startswith("x:") else str(r["dim"])
    return f"o.your_column = {lit(r['level'])}  /* {col}: add this column to loan_origination first */"


def q_vintage():
    return f"""with p as (
  select substr(origination_date, 1, 7) as vintage_month,
         cast(months_on_book as integer) as mob,
         origination_amount,
         {D30} as dpd30,
         {D90} as dpd90
  from performance_monthly
)
select vintage_month,
       sum(case when mob = 0 then 1 else 0 end) as loans,
       sum(case when mob = 0 then origination_amount else 0 end) as amount,
       round(100.0 * sum(case when mob = 3 then dpd30 end)
             / sum(case when mob = 0 then origination_amount end), 2) as mob3_dpd30_pct,
       round(100.0 * sum(case when mob = 6 then dpd90 end)
             / sum(case when mob = 0 then origination_amount end), 2) as mob6_dpd90_pct,
       round(100.0 * sum(case when mob = 12 then dpd90 end)
             / sum(case when mob = 0 then origination_amount end), 2) as mob12_dpd90_pct
from p
group by vintage_month
order by vintage_month;"""


def q_seg_vintage(cond):
    return f"""with p as (
  select substr(m.origination_date, 1, 7) as vintage_month,
         case when {cond} then 'segment' else 'rest' end as grp,
         cast(m.months_on_book as integer) as mob,
         m.origination_amount,
         {D30.replace('balance_', 'm.balance_')} as dpd30
  from performance_monthly m
  join loan_origination o on o.loan_id = m.loan_id
)
select vintage_month, grp,
       sum(case when mob = 0 then 1 else 0 end) as loans,
       sum(case when mob = 0 then origination_amount else 0 end) as amount,
       round(100.0 * sum(case when mob = 3 then dpd30 end)
             / sum(case when mob = 0 then origination_amount end), 2) as mob3_dpd30_pct
from p
group by vintage_month, grp
order by vintage_month, grp;"""


def q_net(grp_expr, mob, ftp, cap=None):
    loss = D90 if mob >= 6 else D30.replace("\n           ", " ")
    capf = f"case when o.interest_rate > {cap:g} then {cap:g} * 1.0 / o.interest_rate else 1 end" if cap else "1"
    return f"""-- funding cost {ftp:g}% a year; loss = {'DPD90+' if mob >= 6 else 'DPD30+'} balance at MOB{mob}
with p as (
  select {grp_expr} as grp,
         cast(m.months_on_book as integer) as mob,
         m.origination_amount, m.outstanding_balance, m.paid_interest,
         {capf} as cap_factor,
         {loss.replace('balance_', 'm.balance_')} as loss
  from performance_monthly m
  join loan_origination o on o.loan_id = m.loan_id
  where cast(m.months_on_book as integer) <= {mob}
    and m.loan_id in (select loan_id from performance_monthly
                      where cast(months_on_book as integer) = {mob})
),
g as (
  select grp,
         sum(case when mob = 0 then 1 else 0 end) as loans,
         sum(case when mob = 0 then origination_amount else 0 end) as amount,
         sum(coalesce(paid_interest, 0)) as interest,
         sum(coalesce(paid_interest, 0) * cap_factor) as interest_at_cap,
         sum(case when mob = {mob} then loss else 0 end) as loss,
         sum(outstanding_balance) as balance_months
  from p
  group by grp
)
select grp, loans, amount,
       round(100.0 * interest / amount, 2) as markup_pct,
       round(100.0 * loss / amount, 2) as loss_pct,
       round(1.0 * balance_months / amount, 2) as duration_months,
       round(100.0 * (interest - loss) / amount - {ftp:g} / 12.0 * balance_months / amount, 2) as net_margin_pct,
       round(100.0 * (interest_at_cap - loss) / amount - {ftp:g} / 12.0 * balance_months / amount, 2)
         as net_margin_at_cap_pct,
       round(case when interest < loss + {ftp:g} / 1200.0 * balance_months
             then 1200.0 * (loss + {ftp:g} / 1200.0 * balance_months - interest) / balance_months
             end, 2) as rate_rise_to_break_even_pct
from g
order by grp;"""


def q_roll():
    return """select substr(observation_date, 1, 7) as calendar_month,
       round(100.0 * sum(case when prior_dpd_bucket = 0 then balance_dpd_1_30 else 0 end)
             / nullif(sum(case when prior_dpd_bucket = 0 then prior_balance_current else 0 end), 0), 2)
         as c_m1_pct,
       round(100.0 * sum(case when prior_dpd_bucket = 1 then balance_dpd_31_60 else 0 end)
             / nullif(sum(case when prior_dpd_bucket = 1 then prior_balance_dpd_1_30 else 0 end), 0), 2)
         as m1_m2_pct
from performance_monthly
group by substr(observation_date, 1, 7)
order by calendar_month;"""


def q_stock():
    return f"""select substr(observation_date, 1, 7) as calendar_month,
       count(*) as loans,
       sum(outstanding_balance) as balance,
       round(100.0 * sum({D30}) / sum(outstanding_balance), 2) as dpd30_pct,
       round(100.0 * sum({D90}) / sum(outstanding_balance), 2) as dpd90_pct
from performance_monthly
where is_charged_off = 0 and current_dpd_bucket <> 99   -- 99 = closed
group by substr(observation_date, 1, 7)
order by calendar_month;"""


def q_mix(col):
    return f"""select substr(o.origination_date, 1, 7) as vintage_month,
       coalesce(cast(o.{col} as text), '(blank)') as {col},
       sum(o.origination_amount) as amount,
       round(100.0 * sum(o.origination_amount)
             / sum(sum(o.origination_amount)) over (partition by substr(o.origination_date, 1, 7)), 1)
         as share_pct
from loan_origination o
group by substr(o.origination_date, 1, 7), coalesce(cast(o.{col} as text), '(blank)')
order by vintage_month, {col};"""


def q_cap_share(cap):
    return f"""select substr(origination_date, 1, 7) as month,
       sum(origination_amount) as amount,
       round(100.0 * sum(case when interest_rate > {cap:g} then origination_amount else 0 end)
             / sum(origination_amount), 1) as above_cap_pct
from loan_origination
where interest_rate is not null
group by substr(origination_date, 1, 7)
order by month;"""


def _fpd_cte(grp_expr):
    return f"""with f as (
  select {grp_expr} as grp,
         case when length(r.due_date) = 10 then r.due_date::date end as due_d,
         case when length(r.payment_date) = 10 then r.payment_date::date end as pay_d,
         case when length(r.as_of_date) = 10 then r.as_of_date::date end as asof_d,
         coalesce(r.paid_principal, 0) as paid, coalesce(r.due_principal, 0) as due
  from installment_repayment r
  join loan_origination o on o.loan_id = r.loan_id
  where cast(r.installment_number as integer) = 1
)"""


def q_fpd(k, grp_expr):
    return _fpd_cte(grp_expr) + f"""
select to_char(due_d, 'YYYY-MM') as due_month, grp,
       count(*) as loans_due,
       round(100.0 * sum(case
         when pay_d is not null and pay_d <= asof_d and paid >= due - 0.01      -- paid in full
           then case when pay_d - due_d > {k} then 1 else 0 end               -- ... but late
         else case when asof_d - due_d > {k} then 1 else 0 end                -- still unpaid
       end) / count(*), 2) as fpd{k}_pct
from f
where due_d is not null
  and (date_trunc('month', due_d) + interval '1 month' - interval '1 day')::date + {k} <= asof_d
group by to_char(due_d, 'YYYY-MM'), grp
order by due_month, grp;"""


def q_fpd_list():
    return """select o.loan_id, o.origination_date, o.channel, o.product, o.risk_grade,
       r.due_date, r.due_principal, r.paid_principal, r.payment_date
from installment_repayment r
join loan_origination o on o.loan_id = r.loan_id
where cast(r.installment_number as integer) = 1
  and length(r.due_date) = 10
  and r.due_date::date >= current_date - 60
  and r.due_date::date < current_date - 3
  and (coalesce(r.paid_principal, 0) < coalesce(r.due_principal, 0) - 0.01
       or length(coalesce(r.payment_date, '')) <> 10
       or r.payment_date::date - r.due_date::date > 3)
order by r.due_date;"""


def q_collect():
    return """select r.loan_id, r.installment_number, r.due_date,
       current_date - r.due_date::date as days_past_due,
       coalesce(r.due_principal, 0) + coalesce(r.due_interest, 0)
         - coalesce(r.paid_principal, 0) - coalesce(r.paid_interest, 0) as amount_unpaid
from installment_repayment r
where length(r.due_date) = 10
  and r.due_date::date between current_date - 10 and current_date - 1
  and coalesce(r.paid_principal, 0) + coalesce(r.paid_interest, 0)
      < coalesce(r.due_principal, 0) + coalesce(r.due_interest, 0) - 0.01
order by amount_unpaid desc;"""


# ======================================================================== plan
class Plan:
    """Collects the queries the how-to lines point to, numbered Q1, Q2, ... in the order they are first used."""

    def __init__(self, lang):
        self.lang, self.items = lang, []

    def ref(self, key, sql, pg=False, **kw):
        for i, it in enumerate(self.items, 1):
            if it["sql"] == sql:
                return f"Q{i}"
        title = T[self.lang][key].format(**kw)
        if self.lang != "zh":
            title = title[0].upper() + title[1:]
        self.items.append(dict(title=title, sql=sql, pg=pg))
        return f"Q{len(self.items)}"


def group_column(dims):
    """The lender column to split mix and FPD by: the first of these that section 5 found filled in."""
    for c in ("channel", "product", "risk_grade", "customer_tenure"):
        if c in (dims or []):
            return c
    return None


def how_lines(lang, kind, f, plan):
    """The how-to bullet lines for one recommendation. f holds the facts (already formatted for the report language)."""
    t = T[lang]
    has_fpd = f.get("level") in ("full", "ledger")
    has_curves = f.get("level") != "status_only"
    has_inst = has_fpd
    lines = {}

    def ref(*qs):
        return t["qref"].format(q=qs[0]) if len(qs) == 1 else t["qref2"].format(q1=qs[0], q2=qs[1])

    def seg_q():
        cond = f.get("cond") or f.get("own_cond")
        return plan.ref("q_seg_vintage", q_seg_vintage(cond), seglabel=f["seglabel"])

    if kind in ("hot", "hotn"):
        lines["do"] = t[kind + "_do"]
        if has_curves:
            lines["watch"] = t["seg_watch"].format(ref=ref(seg_q()), seglabel=f["seglabel"])
        lines["act"] = t["seg_act"]
        lines["freq"] = t["seg_freq" if has_fpd else "seg_freq_nofpd"]
    elif kind == "neg" and not has_curves:
        lines["do"] = t["neg_do_status"]
        lines["act"] = t["neg_act"]
        lines["freq"] = t["neg_freq"]
    elif kind == "neg":
        cond = f.get("cond") or f.get("own_cond")
        q = plan.ref("q_net_seg", q_net(f"case when {cond} then 'segment' else 'rest' end", f["mob"], f["ftp"]),
                     seglabel=f["seglabel"], mob=f["mob"])
        lines["do"] = t["neg_do"].format(mob=f["mob"], ref=ref(q))
        lines["act"] = t["neg_act"]
        lines["freq"] = t["neg_freq"]
    elif kind == "cool":
        lines["do"] = t["cool_do"]
        if has_curves:
            lines["watch"] = t["cool_watch"].format(ref=ref(seg_q()))
        lines["act"] = t["cool_act"]
        lines["freq"] = t["monthly"]
    elif kind == "vin":
        col = group_column(f.get("dims")) or "loan_term"
        dim = t[DIM_KEY[col]]
        q1 = plan.ref("q_mix", q_mix(col), dim=dim)
        q2 = plan.ref("q_vintage", q_vintage())
        lines["do"] = t["vin_do"].format(dim=dim, ref=ref(q1))
        lines["watch"] = t["vin_watch"].format(metric=f["metric"], mob=f["mob"], new=f["new"], old=f["old"], ref=ref(q2))
        lines["act"] = t["vin_act"].format(thr=f["thr"], old=f["old"])
        lines["freq"] = t["vin_freq"]
    elif kind == "roll":
        if has_inst:
            q1 = plan.ref("q_collect", q_collect(), pg="list")
            r1 = ref(q1)
            lines["do"] = t["roll_do"].format(ref=r1 if lang == "zh" else r1[0].upper() + r1[1:])
        else:
            lines["do"] = t["roll_do_nolist"]
        q2 = plan.ref("q_roll", q_roll())
        lines["watch"] = t["roll_watch"].format(rate=f["rate"], ref=ref(q2))
        lines["act"] = t["roll_act"].format(target=f["target"])
        lines["freq"] = t["roll_freq"]
    elif kind == "fpd":
        col = group_column(f.get("dims"))
        q1 = plan.ref("q_fpd_list", q_fpd_list(), pg="list")
        if col:
            q2 = plan.ref("q_fpd", q_fpd(f["k"], f"coalesce(cast(o.{col} as text), '(blank)')"), pg=True, k=f["k"], dim=t[DIM_KEY[col]])
            lines["watch"] = t["fpd_watch"].format(k=f["k"], dim=t[DIM_KEY[col]], new=f["new"], old=f["old"], ref=ref(q2))
        else:
            q2 = plan.ref("q_fpd_all", q_fpd(f["k"], "'all'"), pg=True, k=f["k"])
            lines["watch"] = t["fpd_watch_nodim"].format(k=f["k"], new=f["new"], old=f["old"], ref=ref(q2))
        lines["do"] = t["fpd_do"].format(ref=ref(q1))
        lines["act"] = t["fpd_act"].format(k=f["k"], thr=f["thr"], old=f["old"])
        lines["freq"] = t["fpd_freq"].format(k=f["k"])
    elif kind == "cap":
        q1 = plan.ref("q_cap_share", q_cap_share(f["cap_v"]), cap=f["cap"])
        col = group_column(f.get("dims")) or "risk_grade"
        if not has_curves:
            lines["do"] = t["cap_do_nonet"].format(cap=f["cap"], ref1=ref(q1))
            lines["act"] = t["cap_act"]
            lines["freq"] = t["cap_freq"]
            return [f"- **{t[k]}** {lines[k]}" for k in ("do", "watch", "act", "freq") if k in lines]
        q2 = plan.ref("q_net", q_net(f"coalesce(cast(o.{col} as text), '(blank)')", f["mob"], f["ftp"], f["cap_v"]),
                      mob=f["mob"], grp=t[DIM_KEY[col]])
        lines["do"] = t["cap_do"].format(cap=f["cap"], mob=f["mob"], ref1=ref(q1), ref2=ref(q2))
        lines["act"] = t["cap_act"]
        lines["freq"] = t["cap_freq"]
    elif kind in ("flag", "flag_above"):
        q = plan.ref("q_stock", q_stock())
        lines["do"] = t[kind + "_do"]
        lines["watch"] = t["flag_watch"].format(own=f["own"], line=f["line"], ref=ref(q))
        lines["act"] = t[kind + "_act"]
        lines["freq"] = t[kind + "_freq"]
    elif kind == "growth":
        q = plan.ref("q_vintage", q_vintage())
        lines["do"] = t["growth_do"].format(ref=ref(q))
        if f.get("b6"):
            lines["watch"] = t["growth_watch"].format(b6=f["b6"])
            lines["act"] = t["growth_act"].format(thr=f["thr"])
        else:
            lines["watch"] = t["growth_watch_nob"]
            lines["act"] = t["growth_act_nob"]
        lines["freq"] = t["monthly"]
    elif kind == "mon":
        items, files = [], []
        if not has_curves:
            items.append(t["mon_item_cur"])
        else:
            items.append(t["mon_item_vin"].format(v=f["b3"]) if f.get("b3") else t["mon_item_vin_n"])
            files.append("vintage.csv")
            if has_fpd:
                items.append(t["mon_item_fpd"].format(k=f["k"], v=f["fpd"]) if f.get("fpd") else t["mon_item_fpd_n"].format(k=f["k"]))
                files.append(f"fpd{f['k']}.csv")
            items.append(t["mon_item_cm1"].format(v=f["cm1"]) if f.get("cm1") else t["mon_item_cm1_n"])
            files.append("roll_rates.csv")
        sep, lsep = ("；", "、") if lang == "zh" else ("; ", ", ")
        joined = sep.join(items)
        if lang != "zh":
            joined = joined[0].upper() + joined[1:]
        if has_curves:
            qs = [plan.ref("q_vintage", q_vintage())]
            if has_fpd:
                qs.append(plan.ref("q_fpd_all", q_fpd(f["k"], "'all'"), pg=True, k=f["k"]))
            qs.append(plan.ref("q_roll", q_roll()))
            lines["watch"] = t["mon_watch"].format(items=joined, ref=t["qrefs" if len(qs) > 1 else "qref"].format(q=lsep.join(qs)))
            lines["act"] = t["mon_act"]
            lines["freq"] = t["mon_freq"].format(files=lsep.join(files))
        else:
            lines["watch"] = t["mon_watch_plain"].format(items=joined)
            lines["act"] = t["mon_act"]
            lines["freq"] = t["mon_freq_status"]
    elif kind == "data":
        lines["do"] = t["data_do"]
        lines["act"] = t["data_act"]
        lines["freq"] = t["data_freq"]
    elif kind in ("hist", "sched"):
        lines["do"] = t[kind + "_do"]
        lines["freq"] = t["once"]
    else:
        return []
    return [f"- **{t[k]}** {lines[k]}" for k in ("do", "watch", "act", "freq") if k in lines]


def appendix(lang, plan, min_n):
    if not plan.items:
        return []
    t = T[lang]
    out = [f"## {t['app_h']}", "", t["app_intro"].format(n=min_n), ""]
    for i, it in enumerate(plan.items, 1):
        out.append(f"### Q{i}. {it['title']}")
        out.append("")
        if it["pg"]:
            out.append(f"*{t['pg_list' if it['pg'] == 'list' else 'pg_only']}*")
            out.append("")
        out += ["```sql", it["sql"], "```", ""]
    return out
