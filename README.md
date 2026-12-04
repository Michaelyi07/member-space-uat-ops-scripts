# Operations Specialist UAT Scripts (Member Space Platform, S4-UAT-002)

UAT script workbook for the Operations Specialist role, Stage IV (User
Acceptance & Compatibility Testing): 10 scenarios (8 primary + 2 boundary),
each with prerequisite data, steps, expected results, and a recording method.
Deliverable format: Excel workbook + execution instructions.

All data fictional; no real personal or enterprise information; no client name.

## What is inside

| File | Content |
|---|---|
| `UAT_Scripts_Operations_Specialist.xlsx` | The UAT workbook: 封面 (cover with fictional-data statement), 场景总览 (scenario overview), UAT脚本 (script steps with executor/date/env-version/evidence columns), 审核关卡检查点 (review-gate checkpoint), 缺陷记录 (defect log), 虚构数据清单 (fictional data register) |
| `EXECUTION_GUIDE.md` | Execution instructions (Chinese, for the executing ops staff): environment prep, recording rules, P/F/B definitions, evidence requirements, defect handling |
| `generate_uat_workbook.py` | Reproducible generator — `python generate_uat_workbook.py` rebuilds the workbook with openpyxl |
| `verify_gates.py` | Mechanical acceptance checks: reloads the xlsx and asserts scenario count, verbatim scenario names, the AC2 checkpoint, execution columns, negative checks |
| `verification_log.md` | Real command output of the generator and the gate checks |

## Scenario list (8 primary, verbatim from the ticket)

1. S1 创建活动并配置报名规则 (create an event and configure registration rules)
2. S2 审核闭门会报名 (review closed-door meeting registrations)
3. S3 发布活动到小程序 (publish the event to the mini-program)
4. S4 查看报名列表与候补 (view the registration list and waitlist)
5. S5 发送会后问卷 (send a post-event survey)
6. S6 生成会后总结草稿并提交审核 (generate a post-event summary draft and submit it for review) — carries the AC2 checkpoint
7. S7 更新知识库的活动策划模板 (update the event planning template in the knowledge base)
8. S8 处理 SOP 待办 (handle SOP to-dos)

Boundary scenes: S4B 候补递补 (waitlist promotion), S6B 总结修订环 (reviewer
requests changes → resubmit → approve → publish).

## Acceptance criteria mapping

| AC | Where |
|---|---|
| At least 8 scenes | 10 scene rows in 场景总览 (S1-S8 + S4B + S6B), asserted by `verify_gates.py` |
| Summary draft must be reviewed before publication (checkpoint in script) | Dedicated sheet 审核关卡检查点 (CK-1) + negative-check step S6.3 (direct publish without review is blocked) + revision loop S6B |
| Entirely fictional data | Cover-sheet statement + 虚构数据清单 register; all names/values fictional |

## Recording method

Every script row carries blank executor / execution date / environment version /
evidence number columns to be filled during execution; the guide defines P/F/B
and requires evidence (screenshot or export) per row, so "passed" is never
self-asserted. Negative-check rows are highlighted in-sheet.

## Integration points (S4-E2E dependency, stubbed per ticket)

| Dependency | Stub in this delivery | Swap point when S4-E2E lands |
|---|---|---|
| Workbench backend + mini program | stub/mock environment per ticket conventions | same scenarios re-run on the integrated environment, no script change |
| Review workflow for summaries | CK-1 checkpoint against stub flow | identical steps |

## Regenerate / verify

```bash
pip install openpyxl
python generate_uat_workbook.py     # rebuild UAT_Scripts_Operations_Specialist.xlsx
python verify_gates.py              # mechanical acceptance checks, exit 0 = all pass
```

`verify_gates.py` reloads the generated workbook with openpyxl and asserts:
6 sheets present; ≥8 scenarios; the 8 order-named scenarios verbatim; every
scenario has steps including negative checks; CK-1 contains the review-before-
publication rule verbatim and the negative check; execution columns present;
cover statement of fictional data.
