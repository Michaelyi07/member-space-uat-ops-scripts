# -*- coding: utf-8 -*-
"""verify_gates.py — mechanical acceptance checks for ticket S4-UAT-002.

Reloads the generated workbook and asserts the acceptance criteria against the
actual sheet content (not against the generator's source lists).
Exit code 0 = all gates pass.
"""
from __future__ import annotations

import sys

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

from openpyxl import load_workbook

XLSX = "UAT_Scripts_Operations_Specialist.xlsx"

results: list[tuple[str, bool, str]] = []


def gate(name: str, ok: bool, detail: str) -> None:
    results.append((name, ok, detail))


def sheet_rows(ws):
    return list(ws.iter_rows(min_row=2, values_only=True))


def main() -> None:
    wb = load_workbook(XLSX)

    # G1: workbook structure
    expected_sheets = ["封面", "场景总览", "UAT脚本", "审核关卡检查点", "缺陷记录", "虚构数据清单"]
    missing = [s for s in expected_sheets if s not in wb.sheetnames]
    gate("G1 workbook sheets", not missing, f"sheets={wb.sheetnames} missing={missing}")

    # G2 (AC1): at least 8 scenarios in the overview sheet
    ov = sheet_rows(wb["场景总览"])
    scene_ids = [r[0] for r in ov if r[0]]
    gate("G2 >=8 scenes", len(scene_ids) >= 8, f"{len(scene_ids)} scenes: {','.join(scene_ids)}")

    # G3: the 8 order-named scenarios verbatim (plus the 2 boundary scenes)
    order_scenes = [
        "创建活动并配置报名规则", "审核闭门会报名", "发布活动到小程序",
        "查看报名列表与候补", "发送会后问卷", "生成会后总结草稿并提交审核",
        "更新知识库的活动策划模板", "处理 SOP 待办",
        "候补递补（边界）", "总结修订环（边界）",
    ]
    names = [str(r[1]) for r in ov if r[0]]
    miss = [s for s in order_scenes if s not in names]
    gate("G3 order-named scenarios verbatim", not miss, f"missing={miss or 'none'}")

    # G4: every scenario has steps; every step row has prerequisite/expectation filled
    sc = sheet_rows(wb["UAT脚本"])
    per_scene: dict[str, int] = {}
    bad_rows = []
    for r in sc:
        if not r[0]:
            continue
        per_scene[r[0]] = per_scene.get(r[0], 0) + 1
        if not r[3] or not r[4] or not r[5]:
            bad_rows.append(r[1])
    for sid in scene_ids:
        if sid not in per_scene:
            bad_rows.append(f"scene {sid} has no steps")
    gate("G4 all scenes have steps with action/data/expectation",
         not bad_rows, f"scenes={len(per_scene)} rows={len(sc)} bad={bad_rows or 'none'}")

    # G5: negative checks exist and S6.3 blocks publish-without-review
    neg = [r for r in sc if r[2] == "负向检查"]
    s63 = [r for r in sc if r[1] == "6.3"]
    ck63 = bool(s63) and "拦截" in str(s63[0][5]) and "审核" in str(s63[0][5])
    gate("G5 negative checks incl. S6.3 publish-block",
         len(neg) >= 4 and ck63,
         f"negative rows={len(neg)} S6.3 expect={str(s63[0][5])[:40] if s63 else 'MISSING'}...")

    # G6 (AC2): checkpoint sheet states the review-before-publication rule verbatim
    cp = sheet_rows(wb["审核关卡检查点"])
    rule_ok = any(
        "必须审核通过后才能发布" in str(r[2]) and "未经审核直接发布被系统拦截" in str(r[2])
        for r in cp if r[0]
    )
    neg_ok = any("S6.3" in str(r[5]) for r in cp if r[0])
    gate("G6 AC2 checkpoint rule verbatim + negative check referenced", rule_ok and neg_ok,
         f"rule_ok={rule_ok} neg_ok={neg_ok}")

    # G7: recording columns present and blank for execution
    headers = [c.value for c in wb["UAT脚本"][1]]
    rec_cols = ["实际结果", "通过(P/F/B)", "执行人", "执行日期", "环境版本", "证据编号"]
    idx = {h: headers.index(h) for h in rec_cols if h in headers}
    blank_ok = len(idx) == 6 and all(r[idx[h]] in (None, "") for r in sc if r[0] for h in rec_cols)
    gate("G7 executor/date/env-version/evidence columns present and blank",
         blank_ok, f"cols={list(idx.keys())}")

    # G8 (AC3): cover states fictional data; data register populated
    cover_text = " ".join(str(r[1]) for r in sheet_rows(wb["封面"]) if r[0])
    fd_rows = [r for r in sheet_rows(wb["虚构数据清单"]) if r[0]]
    gate("G8 fictional-data statement + register",
         "虚构" in cover_text and "不含任何真实" in cover_text and len(fd_rows) >= 10,
         f"cover_states_fictional={'虚构' in cover_text} register_rows={len(fd_rows)}")

    # G9: recording method defined per scenario
    rec_ok = all(r[6] for r in ov if r[0])
    gate("G9 recording method per scenario", rec_ok, "all overview rows carry 记录方式")

    # G10: boundary scenes are executable, not just mentioned (S4B steps + S6B loop)
    step_ids = {str(r[1]) for r in sc if r[0]}
    need = {"4B.1", "4B.2", "6B.1", "6B.2", "6B.3"}
    gate("G10 boundary scenes have executable steps", need <= step_ids,
         f"missing={sorted(need - step_ids) or 'none'}")

    print("=" * 60)
    ok_all = True
    for name, ok, detail in results:
        ok_all = ok_all and ok
        print(f"[{'PASS' if ok else 'FAIL'}] {name}\n       {detail}")
    print("=" * 60)
    print("ALL GATES:", "PASS" if ok_all else "FAIL")
    sys.exit(0 if ok_all else 1)


if __name__ == "__main__":
    main()
