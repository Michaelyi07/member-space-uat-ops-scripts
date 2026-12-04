# Verification Log — Operations Specialist UAT Scripts

Real commands and raw output. Environment: Windows 10 (MINGW64_NT-10.0-19045),
Python 3.13.14 (project venv), openpyxl 3.1.5. Date: 2026-12-04 13:10-13:13 local.
All workbook data is fictional.

## Workbook generation (real run)

```
$ python generate_uat_workbook.py
saved UAT_Scripts_Operations_Specialist.xlsx
sheets: ['封面', '场景总览', 'UAT脚本', '审核关卡检查点', '缺陷记录', '虚构数据清单']
```

The workbook is rebuilt deterministically from the generator; it is committed
to the repository so it can be inspected directly.

## Mechanical acceptance gates (real run)

`verify_gates.py` reloads the workbook with openpyxl and asserts the acceptance
criteria against the actual sheet content:

```
$ python verify_gates.py
[PASS] G1 workbook sheets
       sheets=['封面', '场景总览', 'UAT脚本', '审核关卡检查点', '缺陷记录', '虚构数据清单'] missing=[]
[PASS] G2 >=8 scenes
       10 scenes: S1,S2,S3,S4,S4B,S5,S6,S6B,S7,S8
[PASS] G3 order-named scenarios verbatim
       missing=none
[PASS] G4 all scenes have steps with action/data/expectation
       scenes=10 rows=34 bad=none
[PASS] G5 negative checks incl. S6.3 publish-block
       negative rows=5 S6.3 expect=系统拦截发布，提示“总结草稿必须审核通过后才能发布”；不产生发布状态...
[PASS] G6 AC2 checkpoint rule verbatim + negative check referenced
       rule_ok=True neg_ok=True
[PASS] G7 executor/date/env-version/evidence columns present and blank
       cols=['实际结果', '通过(P/F/B)', '执行人', '执行日期', '环境版本', '证据编号']
[PASS] G8 fictional-data statement + register
       cover_states_fictional=True register_rows=15
[PASS] G9 recording method per scenario
       all overview rows carry 记录方式
[PASS] G10 boundary scenes have executable steps
       missing=none
ALL GATES: PASS
```

Highlight check for the negative-check rows (the guide tells executors to rely
on the in-sheet highlight):

```
$ python -c "from openpyxl import load_workbook; ..."
negative rows: 5 | fill colors on 步骤类型 cells: {'00FCE4D6'}
```

All 5 rows whose 步骤类型 is 负向检查 carry the orange highlight fill (FCE4D6).

## What each gate proves (AC mapping)

- G2/G3 → AC1 "At least 8 scenes": 10 scenarios; the 8 ticket-named scenarios
  appear verbatim in 场景总览 (checked against sheet content, not source lists).
- G5/G6 → AC2 checkpoint: sheet 审核关卡检查点 row CK-1 states the rule
  「会后总结草稿必须审核通过后才能发布；未经审核直接发布被系统拦截」; step S6.3 is a
  highlighted negative check (direct publish without review is blocked), and the
  S6B revision loop (退回→修改→重提→通过→发布) is written as executable steps.
- G7/G9 → recording method: every step row has executor / execution date /
  environment version / evidence number columns (blank for execution), and every
  scenario carries a recording method plus evidence type in the overview.
- G8 → AC3 fictional data: cover statement + 15-row fictional data register.

## Reproduce

```
pip install openpyxl
python generate_uat_workbook.py
python verify_gates.py
```
