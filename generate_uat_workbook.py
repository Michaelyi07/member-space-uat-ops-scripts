# -*- coding: utf-8 -*-
"""Generate UAT_Scripts_Operations_Specialist.xlsx — UAT scripts for the
Operations Specialist role (ticket S4-UAT-002).

Re-run this script to regenerate the workbook byte-for-byte in content terms:
    python generate_uat_workbook.py
All data is fictional. Each scenario carries prerequisite data, steps,
expected results, and a recording method (executor / date / environment
version / evidence number are left blank for execution).
"""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

OUT = "UAT_Scripts_Operations_Specialist.xlsx"

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
NEGATIVE_FILL = PatternFill("solid", fgColor="FCE4D6")  # negative-check rows
CHECKPOINT_FILL = PatternFill("solid", fgColor="FFF2CC")  # checkpoint rows
WRAP = Alignment(wrap_text=True, vertical="top")


def style_header(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"


def add_table(ws, headers, rows, widths, negative_col=None, negative_marker="负向检查"):
    ws.append(headers)
    for row in rows:
        ws.append(row)
        if negative_col is not None and negative_marker in str(row[negative_col]):
            for c in ws[ws.max_row]:
                c.fill = NEGATIVE_FILL
    style_header(ws, widths)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = WRAP


wb = Workbook()

# ---------------------------------------------------------------- 封面
cover = wb.active
cover.title = "封面"
cover_rows = [
    ["项目", "会员空间平台（Member Space Platform）"],
    ["票单", "S4-UAT-002 运营专员岗位 UAT 脚本"],
    ["角色", "运营专员（Operations Specialist）"],
    ["阶段/模块", "Stage IV – 集成试运行与上线 · 用户验收与兼容测试"],
    ["版本", "v1.0"],
    ["场景数", "10（8 个主场景 + 2 个边界场景）"],
    ["数据声明", "本工作簿全部数据均为虚构（活动、会员、报名、候补、问卷、模板均为测试虚构数据），不含任何真实个人或企业信息；交付物不出现客户名称。"],
    ["使用前提", "按订单约定，S4-E2E（端到端集成与回归测试）依赖在 stub/mock 环境执行；对接点见 EXECUTION_GUIDE.md。"],
    ["配套文件", "EXECUTION_GUIDE.md（执行说明）、README.md、verification_log.md、verify_gates.py"],
]
cover.append(["项目", "内容"])
for r in cover_rows:
    cover.append(r)
style_header(cover, [18, 110])
for row in cover.iter_rows(min_row=2):
    for c in row:
        c.alignment = WRAP

# ---------------------------------------------------------------- 场景总览
ov = wb.create_sheet("场景总览")
ov_headers = ["场景ID", "场景名称", "对应订单功能点（原文）", "前置数据", "步骤数",
              "预计时长(分)", "记录方式", "证据形态"]
ov_rows = [
    ["S1", "创建活动并配置报名规则", "create an event and configure registration rules",
     "D-01 运营专员账号已登录工作台后台；D-10 活动策划模板可用", 3, 15,
     "脚本表逐行填写实际结果/通过(P/F/B)/执行人/执行日期/环境版本/证据编号", "活动详情页与报名规则页截图"],
    ["S2", "审核闭门会报名", "review closed-door meeting registrations",
     "D-02 闭门会（审核制，名额20）；D-03 三条虚构待审报名（含一条重复报名）", 5, 20,
     "脚本表逐行填写实际结果/通过(P/F/B)/执行人/执行日期/环境版本/证据编号", "审核操作后报名列表截图"],
    ["S3", "发布活动到小程序", "publish the event to the mini-program",
     "D-01 草稿活动信息完整；D-11 信息不完整的草稿活动（用于负向检查）", 3, 15,
     "脚本表逐行填写实际结果/通过(P/F/B)/执行人/执行日期/环境版本/证据编号", "小程序端（或模拟器）活动详情页截图"],
    ["S4", "查看报名列表与候补", "view the registration list and waitlist",
     "D-04 名额20已满（20条已通过虚构报名）；D-05 候补队列2人", 3, 10,
     "脚本表逐行填写实际结果/通过(P/F/B)/执行人/执行日期/环境版本/证据编号", "报名列表截图 + 导出文件"],
    ["S4B", "候补递补（边界）", "waitlist promotion（S4 边界）",
     "D-05 候补队列2人（承接 S4）", 2, 10,
     "脚本表逐行填写实际结果/通过(P/F/B)/执行人/执行日期/环境版本/证据编号", "递补通知与状态变更截图"],
    ["S5", "发送会后问卷", "send a post-event survey",
     "D-02 活动已结束；D-06 问卷模板；D-07 已通过报名会员名单", 3, 15,
     "脚本表逐行填写实际结果/通过(P/F/B)/执行人/执行日期/环境版本/证据编号", "问卷统计页截图（含部分回收）"],
    ["S6", "生成会后总结草稿并提交审核", "generate a post-event summary draft and submit it for review",
     "D-08 问卷回收数据；D-09 审核人账号；D-12 总结草稿模板", 6, 25,
     "脚本表逐行填写实际结果/通过(P/F/B)/执行人/执行日期/环境版本/证据编号；6.3 为负向检查，必须留拦截提示截图", "拦截提示 + 审核流转截图"],
    ["S6B", "总结修订环（边界）", "revision loop（S6 边界：审核退回→修改→重提）",
     "D-13 第二份总结草稿；D-09 审核人账号", 3, 15,
     "脚本表逐行填写实际结果/通过(P/F/B)/执行人/执行日期/环境版本/证据编号", "退回意见与重新提交截图"],
    ["S7", "更新知识库的活动策划模板", "update the event planning template in the knowledge base",
     "D-14 知识库模板 v1.0；无编辑权限的对照账号", 3, 15,
     "脚本表逐行填写实际结果/通过(P/F/B)/执行人/执行日期/环境版本/证据编号", "版本历史截图"],
    ["S8", "处理 SOP 待办", "handle SOP to-dos",
     "D-15 SOP 工作台自动生成的 3 条待办（含 1 条逾期）", 3, 10,
     "脚本表逐行填写实际结果/通过(P/F/B)/执行人/执行日期/环境版本/证据编号", "待办列表截图"],
]
add_table(ov, ov_headers, ov_rows, [8, 26, 44, 44, 8, 10, 40, 30])

# ---------------------------------------------------------------- UAT 脚本
sc = wb.create_sheet("UAT脚本")
sc_headers = ["场景ID", "步骤号", "步骤类型", "操作描述", "输入/数据", "预期结果",
              "实际结果", "通过(P/F/B)", "执行人", "执行日期", "环境版本", "证据编号"]
B = ""  # execution columns left blank for the executor


def step(sid, n, typ, action, data, expect):
    return [sid, n, typ, action, data, expect, B, B, B, B, B, B]


sc_rows = [
    # S1
    step("S1", "1.1", "操作", "进入 活动管理 > 新建活动，填写名称、时间、地点、简介", "名称=资源对接日（虚构）；时间=2027-01-15 14:00；地点=平台3号厅（虚构）", "保存成功；活动列表出现新活动，状态=草稿"),
    step("S1", "1.2", "操作", "配置报名规则：审核制、名额、候补队列、报名截止时间", "报名方式=审核制；名额=20；候补=开启；截止=2027-01-10 18:00", "规则保存成功；活动详情页正确显示报名规则"),
    step("S1", "1.3", "负向检查", "名额字段输入 0 与 -1 尝试保存", "名额=0 / -1", "表单校验拦截并提示，规则无法保存"),
    # S2
    step("S2", "2.1", "操作", "进入 活动管理 > 报名审核，筛选闭门会", "活动=供应链专题闭门会（虚构）", "显示 3 条待审报名（D-03）"),
    step("S2", "2.2", "操作", "审核通过 1 条合规报名", "报名人=测试会员A（虚构，UAT-m-001）", "状态=已通过；会员收到通过通知"),
    step("S2", "2.3", "操作", "驳回 1 条不符合条件的报名并填写理由", "报名人=测试会员B（虚构，UAT-m-002）；理由=行业不符", "状态=已驳回；驳回理由对会员可见"),
    step("S2", "2.4", "负向检查", "同一会员（测试会员A）再次提交报名", "重复报名", "系统提示重复报名，不重复占用名额"),
    step("S2", "2.5", "检查", "核对已通过人数计数", "通过 1 条后", "已通过人数 = 1，计数准确"),
    # S3
    step("S3", "3.1", "操作", "对信息完整的草稿活动点击 发布到小程序", "活动=资源对接日（虚构）", "发布成功；状态=已发布"),
    step("S3", "3.2", "检查", "小程序端（或模拟器）打开活动详情页", "—", "名称/时间/地点/报名规则与后台一致"),
    step("S3", "3.3", "负向检查", "对缺封面图的草稿活动尝试发布", "活动=UAT-evt-x-02（虚构，缺封面图）", "系统拦截发布并提示缺失项；状态仍为草稿"),
    # S4
    step("S4", "4.1", "操作", "进入报名列表页查看", "活动=资源对接日（虚构，名额20已满）", "已通过 20 人、候补 2 人，分页与计数一致"),
    step("S4", "4.2", "检查", "按状态筛选候补并核对排序", "候补队列", "候补 2 人（UAT-m-010/011）按报名先后排序"),
    step("S4", "4.3", "操作", "导出报名列表", "导出", "导出文件字段完整，可作为执行证据"),
    # S4B
    step("S4B", "4B.1", "操作", "已通过会员（测试会员C，UAT-m-005）取消报名", "名额空出 1 个", "系统自动递补候补第 1 位（UAT-m-010）"),
    step("S4B", "4B.2", "检查", "核对递补后状态与通知", "UAT-m-010", "状态候补→已通过；会员收到递补通知；候补队列剩余 1 人"),
    # S5
    step("S5", "5.1", "操作", "选择已结束活动，关联问卷模板，设置发送对象", "模板=活动满意度问卷（虚构）；对象=已通过报名会员", "问卷发送任务创建成功"),
    step("S5", "5.2", "操作", "发送问卷", "小程序订阅消息", "已通过报名会员收到问卷"),
    step("S5", "5.3", "检查", "部分回收核对：1 人提交、1 人未填", "UAT-m-001 提交 / UAT-m-005 未填", "已填/未填统计正确（部分回收不报错）"),
    # S6 —— AC2 检查点场景
    step("S6", "6.1", "操作", "进入 会后总结 > 从模板生成草稿", "数据来源=D-08 问卷回收数据", "草稿生成，含活动数据与问卷统计"),
    step("S6", "6.2", "操作", "编辑草稿并保存", "补充会后要点", "草稿保存成功"),
    step("S6", "6.3", "负向检查", "未提交审核直接点击发布", "草稿状态=未提交审核", "系统拦截发布，提示“总结草稿必须审核通过后才能发布”；不产生发布状态"),
    step("S6", "6.4", "操作", "点击 提交审核", "审核人=D-09", "状态=待审核；审核人收到待审通知"),
    step("S6", "6.5", "操作", "审核人审核通过", "UAT-reviewer-001", "状态=已通过（可发布）"),
    step("S6", "6.6", "操作", "发布总结", "已通过状态", "发布成功；小程序/官网可见"),
    # S6B
    step("S6B", "6B.1", "操作", "审核人对第二份草稿选择 退回修改 并填写意见", "意见=补充报名转化数据", "状态=已退回；意见对起草人可见"),
    step("S6B", "6B.2", "操作", "起草人按意见修改后重新提交审核", "修改后提交", "状态=待审核"),
    step("S6B", "6B.3", "操作", "审核通过后发布", "第二轮审核", "发布成功（修订环走通，非仅正路）"),
    # S7
    step("S7", "7.1", "操作", "打开知识库「活动策划模板 v1.0（虚构）」编辑，新增“候补队列管理”要点", "编辑人=运营专员", "保存为新版本 v1.1"),
    step("S7", "7.2", "检查", "查看版本历史", "v1.0 / v1.1", "历史可见两版，可回滚到 v1.0"),
    step("S7", "7.3", "负向检查", "无编辑权限的对照账号尝试编辑模板", "对照账号", "系统拒绝编辑（权限校验生效）"),
    # S8
    step("S8", "8.1", "操作", "进入 SOP 工作台查看待办列表", "D-15 三条待办", "待办来源与截止时间正确"),
    step("S8", "8.2", "操作", "完成 1 条待办（标记完成）", "闭门会报名审核截止提醒", "状态变更，处理记录留痕"),
    step("S8", "8.3", "检查", "核对逾期待办呈现", "1 条逾期待办", "逾期待办标红/提醒呈现"),
]
add_table(sc, sc_headers, sc_rows, [8, 8, 10, 40, 34, 40, 16, 10, 10, 12, 12, 10],
          negative_col=2)

# ---------------------------------------------------------------- 审核关卡检查点
cp = wb.create_sheet("审核关卡检查点")
cp_headers = ["关卡ID", "关卡名称", "关卡规则（原文）", "关联场景", "验证方式", "负向检查", "记录方式"]
cp_rows = [
    ["CK-1", "会后总结发布审核关卡",
     "会后总结草稿必须审核通过后才能发布；未经审核直接发布被系统拦截（post-event summary draft must be reviewed before publication）",
     "S6 / S6B",
     "执行 S6.4→S6.5→S6.6：提交审核→审核通过→发布成功",
     "执行 S6.3：未提交审核直接点击发布，必须观察到系统拦截且不产生发布状态；S6B.1→6B.3 修订环必须走通",
     "S6.3 拦截提示截图为必交证据；通过(P/F/B)列不得自证，须与截图/导出文件对应"],
]
add_table(cp, cp_headers, cp_rows, [8, 18, 52, 12, 34, 46, 40])
for c in cp[2]:
    c.fill = CHECKPOINT_FILL

# ---------------------------------------------------------------- 缺陷记录
dl = wb.create_sheet("缺陷记录")
dl_headers = ["缺陷编号", "发现场景", "描述", "严重级", "截图/证据编号", "状态", "处理人"]
dl_rows = [
    ["DEF-001", "（执行时填写）", "（现象描述）", "P0/P1/P2", "（证据编号）", "新建/处理中/已修复/挂起", "（处理人）"],
]
add_table(dl, dl_headers, dl_rows, [10, 10, 50, 10, 14, 18, 10])

# ---------------------------------------------------------------- 虚构数据清单
fd = wb.create_sheet("虚构数据清单")
fd_headers = ["数据编号", "类型", "名称/值", "用途场景"]
fd_rows = [
    ["D-01", "账号/活动", "运营专员账号 UAT-ops-001（虚构）；活动「资源对接日」（虚构，审核制，名额20，候补开启）", "S1/S3/S4/S4B"],
    ["D-02", "活动", "「供应链专题闭门会」（虚构，审核制，名额20）；活动已结束状态用于 S5", "S2/S5"],
    ["D-03", "报名", "测试会员A（UAT-m-001，合规）、测试会员B（UAT-m-002，驳回对象）、重复报名记录", "S2"],
    ["D-04", "报名", "20 条已通过虚构报名（UAT-m-005 等，填满名额）", "S4"],
    ["D-05", "候补", "UAT-m-010、UAT-m-011（候补队列 2 人）", "S4/S4B"],
    ["D-06", "问卷模板", "「活动满意度问卷」（虚构）", "S5"],
    ["D-07", "会员名单", "已通过报名会员名单（虚构）", "S5"],
    ["D-08", "问卷数据", "问卷回收数据（1 人提交、1 人未填的部分回收状态）", "S6"],
    ["D-09", "账号", "审核人账号 UAT-reviewer-001（虚构）", "S6/S6B"],
    ["D-10", "模板", "活动策划模板（工作台侧可用）", "S1"],
    ["D-11", "活动", "草稿活动 UAT-evt-x-02（虚构，缺封面图）", "S3 负向检查"],
    ["D-12", "草稿模板", "会后总结草稿模板", "S6"],
    ["D-13", "草稿", "第二份总结草稿（用于修订环）", "S6B"],
    ["D-14", "知识库模板", "「活动策划模板 v1.0」（虚构）", "S7"],
    ["D-15", "待办", "SOP 待办 3 条：闭门会报名审核截止提醒、会后问卷发送、总结提审（含 1 条逾期）", "S8"],
]
add_table(fd, fd_headers, fd_rows, [10, 12, 70, 18])

wb.save(OUT)
print("saved", OUT)
print("sheets:", wb.sheetnames)
