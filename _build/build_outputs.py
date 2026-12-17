# -*- coding: utf-8 -*-
import math
from pathlib import Path
from collections import OrderedDict, Counter

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles.differential import DifferentialStyle

from checklist_data import ITEMS, OFFICIAL_DOCS, DOMAINS

OUT_DIR = Path(__file__).resolve().parent.parent
XLSX_PATH = OUT_DIR / "APP隐私合规检查表.xlsx"
MD_PATH = OUT_DIR / "07_APP隐私合规检查表.md"

FONT_CN = "微软雅黑"
COLOR_DARK = "1F4E79"
COLOR_LIGHT = "D9E2F3"
COLOR_HEADER = "2E75B6"
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
DOMAIN_COLORS = {
    "合规基础与制度": "E8F1FB",
    "告知同意与隐私政策": "EAF5EA",
    "最小必要与权限收集": "FFF4E5",
    "敏感信息与第三方处理": "FCE9F1",
    "个人权利与响应机制": "EDE9F6",
    "数据安全与等保2.0": "E6F4F7",
    "数据安全法与跨境": "F2EFE4",
}
RISK_STYLE = {
    "高": ("FCE4D6", "9C0006"),
    "中": ("FFEB9C", "9C5700"),
    "低": ("E2EFDA", "375623"),
}


def num_items():
    """给每个域内的检查项编号，返回 (编号, domain, item, desc, basis, risk, method)。"""
    counters = {}
    out = []
    for domain, item, desc, basis, risk, method in ITEMS:
        idx = counters.get(domain, 0) + 1
        counters[domain] = idx
        out.append((f"{DOMAINS.index(domain) + 1}.{idx}", domain, item, desc, basis, risk, method))
    return out


NUMBERED = num_items()


def style_range(ws, cell_range, font=None, fill=None, align=None, border=None):
    for row in ws[cell_range]:
        for cell in row:
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if align:
                cell.alignment = align
            if border:
                cell.border = border


def build_xlsx():
    wb = Workbook()
    wb.properties.title = "APP隐私合规检查表（PIPL/DSL/等保2.0）"
    wb.properties.creator = "合规整理"
    wb.properties.description = "依据《数据安全法》《个人信息保护法》、等保2.0及App专项规则整理的APP隐私合规检查表"

    # ---------------- 检查表 ----------------
    ws = wb.active
    ws.title = "检查表"
    headers = ["编号", "检查域", "检查项", "检查内容与判定标准", "主要依据", "风险等级", "检查方法/证据", "自查结果", "备注/整改建议"]
    widths = [7, 16, 22, 62, 30, 9, 38, 12, 26]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.merge_cells("A1:I1")
    tcell = ws["A1"]
    tcell.value = "APP 隐私合规检查表（依据《数据安全法》《个人信息保护法》、等保2.0及APP专项规则）"
    tcell.font = Font(name=FONT_CN, size=16, bold=True, color="FFFFFF")
    tcell.fill = PatternFill("solid", start_color=COLOR_DARK, end_color=COLOR_DARK)
    tcell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    ws.merge_cells("A2:I2")
    sub = ws["A2"]
    sub.value = ("整理日期：2026-12-16    共 %d 项检查项 / %d 个检查域    结果填写：合规 / 部分合规 / 不合规 / 不适用 / 未检查    "
                 "依据简称：PIPL=个人信息保护法，DSL=数据安全法，网数条例=网络数据安全管理条例，认定方法=App违法违规收集使用个人信息行为认定方法，审计办法=个人信息保护合规审计管理办法（含审计指引）" % (len(ITEMS), len(DOMAINS)))
    sub.font = Font(name=FONT_CN, size=9, italic=True, color="404040")
    sub.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 28

    header_row = 3
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=header_row, column=col, value=h)
        c.font = Font(name=FONT_CN, size=10.5, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color=COLOR_HEADER, end_color=COLOR_HEADER)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[header_row].height = 26

    first_data_row = header_row + 1
    for i, (num, domain, item, desc, basis, risk, method) in enumerate(NUMBERED):
        r = first_data_row + i
        vals = [num, domain, item, desc, basis, risk, method, "未检查", ""]
        for col, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=col, value=v)
            c.font = Font(name=FONT_CN, size=10, color="000000")
            c.border = BORDER
            c.alignment = Alignment(horizontal="left" if col in (3, 4, 5, 7, 9) else "center", vertical="top", wrap_text=True)
        # 域底色
        ws.cell(row=r, column=2).fill = PatternFill("solid", start_color=DOMAIN_COLORS.get(domain, "FFFFFF"), end_color=DOMAIN_COLORS.get(domain, "FFFFFF"))
        # 风险底色
        rf, rfont = RISK_STYLE[risk]
        risk_cell = ws.cell(row=r, column=6)
        risk_cell.fill = PatternFill("solid", start_color=rf, end_color=rf)
        risk_cell.font = Font(name=FONT_CN, size=10, bold=True, color=rfont)
        # 行高估算
        line_counts = []
        for col_idx, text in zip(range(1, 10), vals):
            if col_idx in (3, 4, 5, 7, 9):
                capacity = max(6, widths[col_idx - 1] / 2.0)
                line_counts.append(math.ceil(len(str(text)) / capacity))
            elif col_idx == 2:
                line_counts.append(math.ceil(len(str(text)) / 8.0))
            else:
                line_counts.append(1)
        lines = max(line_counts + [1])
        ws.row_dimensions[r].height = max(30, min(150, lines * 14 + 6))

    last_row = first_data_row + len(NUMBERED) - 1
    ws.auto_filter.ref = f"A{header_row}:I{last_row}"
    ws.freeze_panes = f"A{first_data_row}"

    # 数据验证
    dv = DataValidation(type="list", formula1='"未检查,合规,部分合规,不合规,不适用"', allow_blank=True,
                        showDropDown=False, showErrorMessage=True, errorTitle="输入无效",
                        error="请选择：未检查 / 合规 / 部分合规 / 不合规 / 不适用")
    ws.add_data_validation(dv)
    dv.add(f"H{first_data_row}:H{last_row}")

    # 条件格式（自查结果）
    rng = f"H{first_data_row}:H{last_row}"
    rules = [
        ('$H{row}="合规"', "C6EFCE", "006100"),
        ('$H{row}="部分合规"', "FFEB9C", "9C5700"),
        ('$H{row}="不合规"', "FFC7CE", "9C0006"),
        ('$H{row}="不适用"', "D9D9D9", "595959"),
    ]
    for formula, fill, font_color in rules:
        ws.conditional_formatting.add(
            rng,
            FormulaRule(
                formula=[formula.format(row=first_data_row)],
                stopIfTrue=False,
                fill=PatternFill("solid", start_color=fill, end_color=fill),
                font=Font(name=FONT_CN, color=font_color, bold=True),
            ),
        )

    # 打印设置
    ws.print_title_rows = f"{header_row}:{header_row}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.25
    ws.page_margins.top = ws.page_margins.bottom = 0.4

    # ---------------- 使用说明 ----------------
    ws2 = wb.create_sheet("使用说明")
    ws2.column_dimensions["A"].width = 20
    ws2.column_dimensions["B"].width = 120
    ws2.merge_cells("A1:B1")
    ws2["A1"] = "APP 隐私合规检查表 · 使用说明"
    ws2["A1"].font = Font(name=FONT_CN, size=16, bold=True, color="FFFFFF")
    ws2["A1"].fill = PatternFill("solid", start_color=COLOR_DARK, end_color=COLOR_DARK)
    ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 32

    guide_rows = [
        ("适用范围", "本表适用于移动互联网应用程序（含小程序）运营者开展个人信息保护合规自查、等保2.0对标与监管迎检准备，覆盖 7 个检查域、75 项检查项。"),
        ("依据文件", "《中华人民共和国数据安全法》《中华人民共和国个人信息保护法》《网络数据安全管理条例》《App违法违规收集使用个人信息行为认定方法》《常见类型移动互联网应用程序必要个人信息范围规定》《个人信息保护合规审计管理办法》（含审计指引）、GB/T 22239-2019 等保2.0系列标准、GB/T 35273-2020、GB/T 41391-2022 等。官方链接见“官方文件清单”工作表及《00_官方文件总览与清单.md》。"),
        ("使用方法", "1）先读“使用说明”和“官方文件清单”；2）逐项核对“检查内容与判定标准”，在“检查表”的“自查结果”列下拉选择；3）在“备注/整改建议”记录证据位置、问题描述、整改责任人、期限；4）按风险等级和结果排序（可用筛选）制定整改计划；5）整改完成后复测并更新结果。"),
        ("结果定义", "合规：有充分证据满足检查项；部分合规：已采取部分措施但存在缺陷；不合规：未采取措施或存在明确违反；不适用：经论证该检查项不适用于本App/业务（须在备注说明理由）；未检查：尚未核查。"),
        ("风险等级", "高：直接涉及法定告知同意/单独同意/最小必要/敏感信息/出境/等保三级核心控制等，可能引发监管处罚或测评不通过；中：影响合规完整性或可能被通报；低：管理完善类事项。风险等级为自查优先级建议，不代替法律判断。"),
        ("检查方法", "常见方法包括：App隐私合规检测工具/抓包分析、静态代码扫描、动态行为监控（权限、剪贴板、自启动、SDK）、安装包与SDK清单比对、隐私政策文本比对、页面与弹窗走查（首次启动、退出、注销）、权限拒绝测试、后台日志与配置核查、制度与合同文本审查、人员访谈。"),
        ("评分与结论建议", "可按“合规=1、部分合规=0.5、不合规=0、不适用不计入”计算加权得分；建议将全部“高风险且不合规/部分合规”项列为必须整改项。统计工作表提供按域、风险、结果的汇总。"),
        ("版本与日期", "整理日期：2026-12-16。法规标准如有更新，以国家网信办、全国人大、国家标准全文公开系统等官方发布的最新版本为准。"),
        ("免责说明", "本表为合规自查工作底稿，不构成法律意见；具体案件请结合业务场景和专业律师意见判断。"),
    ]
    r = 3
    for label, text in guide_rows:
        ws2.cell(row=r, column=1, value=label).font = Font(name=FONT_CN, size=10.5, bold=True)
        ws2.cell(row=r, column=1).fill = PatternFill("solid", start_color=COLOR_LIGHT, end_color=COLOR_LIGHT)
        ws2.cell(row=r, column=1).alignment = Alignment(vertical="top", wrap_text=True)
        ws2.cell(row=r, column=1).border = BORDER
        ws2.cell(row=r, column=2, value=text).font = Font(name=FONT_CN, size=10.5)
        ws2.cell(row=r, column=2).alignment = Alignment(vertical="top", wrap_text=True)
        ws2.cell(row=r, column=2).border = BORDER
        ws2.row_dimensions[r].height = max(30, math.ceil(len(text) / 60.0) * 16 + 8)
        r += 1

    # ---------------- 官方文件清单 ----------------
    ws3 = wb.create_sheet("官方文件清单")
    doc_headers = ["序号", "类别", "文件/标准名称", "文号/标准号", "日期", "官方链接"]
    doc_widths = [6, 20, 48, 42, 12, 78]
    for i, w in enumerate(doc_widths, 1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    ws3.merge_cells("A1:F1")
    ws3["A1"] = "官方文件与标准清单（2026-12-16 核验）"
    ws3["A1"].font = Font(name=FONT_CN, size=15, bold=True, color="FFFFFF")
    ws3["A1"].fill = PatternFill("solid", start_color=COLOR_DARK, end_color=COLOR_DARK)
    ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 30
    for col, h in enumerate(doc_headers, 1):
        c = ws3.cell(row=2, column=col, value=h)
        c.font = Font(name=FONT_CN, size=10.5, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color=COLOR_HEADER, end_color=COLOR_HEADER)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws3.row_dimensions[2].height = 24
    for i, (cat, name, docno, date, link) in enumerate(OFFICIAL_DOCS, 1):
        rr = 2 + i
        vals = [i, cat, name, docno, date, link]
        for col, v in enumerate(vals, 1):
            c = ws3.cell(row=rr, column=col, value=v)
            c.font = Font(name=FONT_CN, size=10)
            c.border = BORDER
            c.alignment = Alignment(horizontal="left" if col in (3, 4, 6) else "center", vertical="top", wrap_text=True)
        link_cell = ws3.cell(row=rr, column=6)
        link_cell.hyperlink = link
        link_cell.font = Font(name=FONT_CN, size=9, color="0563C1", underline="single")
        ws3.row_dimensions[rr].height = 30
    ws3.freeze_panes = "A3"
    ws3.auto_filter.ref = f"A2:F{2 + len(OFFICIAL_DOCS)}"

    # ---------------- 统计 ----------------
    ws4 = wb.create_sheet("统计")
    ws4.column_dimensions["A"].width = 24
    for col in "BCDEFG":
        ws4.column_dimensions[col].width = 12
    ws4.merge_cells("A1:F1")
    ws4["A1"] = "检查表统计"
    ws4["A1"].font = Font(name=FONT_CN, size=15, bold=True, color="FFFFFF")
    ws4["A1"].fill = PatternFill("solid", start_color=COLOR_DARK, end_color=COLOR_DARK)
    ws4["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws4.row_dimensions[1].height = 30

    ws4["A3"] = "按检查域统计"
    ws4["A3"].font = Font(name=FONT_CN, size=12, bold=True, color=COLOR_DARK)
    hdr4 = ["检查域", "检查项数", "高风险", "中风险", "低风险", "完成率(合规/总数)"]
    for col, h in enumerate(hdr4, 1):
        c = ws4.cell(row=4, column=col, value=h)
        c.font = Font(name=FONT_CN, size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color=COLOR_HEADER, end_color=COLOR_HEADER)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    row = 5
    for dom in DOMAINS:
        subset = [x for x in ITEMS if x[0] == dom]
        ws4.cell(row=row, column=1, value=dom).font = Font(name=FONT_CN, size=10)
        ws4.cell(row=row, column=2, value=len(subset))
        ws4.cell(row=row, column=3, value=sum(1 for x in subset if x[4] == "高"))
        ws4.cell(row=row, column=4, value=sum(1 for x in subset if x[4] == "中"))
        ws4.cell(row=row, column=5, value=sum(1 for x in subset if x[4] == "低"))
        ws4.cell(row=row, column=6, value=f'=IFERROR(COUNTIFS(检查表!$B:$B,$A{row},检查表!$H:$H,"合规")/B{row},"")')
        ws4.cell(row=row, column=6).number_format = "0%"
        for col in range(1, 7):
            ws4.cell(row=row, column=col).border = BORDER
            ws4.cell(row=row, column=col).alignment = Alignment(horizontal="center" if col > 1 else "left", vertical="center")
            if col > 1:
                ws4.cell(row=row, column=col).font = Font(name=FONT_CN, size=10)
        row += 1
    ws4.cell(row=row, column=1, value="合计").font = Font(name=FONT_CN, size=10, bold=True)
    ws4.cell(row=row, column=2, value=len(ITEMS)).font = Font(name=FONT_CN, size=10, bold=True)
    ws4.cell(row=row, column=3, value=sum(1 for x in ITEMS if x[4] == "高")).font = Font(name=FONT_CN, size=10, bold=True)
    ws4.cell(row=row, column=4, value=sum(1 for x in ITEMS if x[4] == "中")).font = Font(name=FONT_CN, size=10, bold=True)
    ws4.cell(row=row, column=5, value=sum(1 for x in ITEMS if x[4] == "低")).font = Font(name=FONT_CN, size=10, bold=True)
    ws4.cell(row=row, column=6, value=f'=IFERROR(COUNTIF(检查表!$H:$H,"合规")/B{row},"")').font = Font(name=FONT_CN, size=10, bold=True)
    ws4.cell(row=row, column=6).number_format = "0%"
    for col in range(1, 7):
        ws4.cell(row=row, column=col).border = BORDER
        ws4.cell(row=row, column=col).alignment = Alignment(horizontal="center" if col > 1 else "left", vertical="center")

    row += 2
    ws4.cell(row=row, column=1, value="按自查结果统计").font = Font(name=FONT_CN, size=12, bold=True, color=COLOR_DARK)
    row += 1
    for col, h in enumerate(["自查结果", "数量", "占比"], 1):
        c = ws4.cell(row=row, column=col, value=h)
        c.font = Font(name=FONT_CN, size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color=COLOR_HEADER, end_color=COLOR_HEADER)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDER
    results = ["合规", "部分合规", "不合规", "不适用", "未检查"]
    start_stat = row + 1
    for i, res in enumerate(results):
        rr = start_stat + i
        ws4.cell(row=rr, column=1, value=res).font = Font(name=FONT_CN, size=10)
        ws4.cell(row=rr, column=2, value=f'=COUNTIF(检查表!$H:$H,"{res}")').font = Font(name=FONT_CN, size=10)
        ws4.cell(row=rr, column=3, value=f'=IFERROR(B{rr}/COUNTA(检查表!$H$4:$H$1000),"")').font = Font(name=FONT_CN, size=10)
        ws4.cell(row=rr, column=3).number_format = "0%"
        for col in range(1, 4):
            ws4.cell(row=rr, column=col).border = BORDER
            ws4.cell(row=rr, column=col).alignment = Alignment(horizontal="center" if col > 1 else "left", vertical="center")

    wb.save(XLSX_PATH)
    print("saved", XLSX_PATH)


def md_escape(s):
    return str(s).replace("|", "\\|").replace("\n", " ")


def build_md():
    lines = []
    lines.append("# APP 隐私合规检查表（75 项）")
    lines.append("")
    lines.append("- 整理日期：2026-12-16")
    lines.append("- 对应工作簿：`APP隐私合规检查表.xlsx`（含下拉选择、条件格式、统计公式、官方文件清单）")
    lines.append("- 依据：《中华人民共和国数据安全法》《中华人民共和国个人信息保护法》《网络数据安全管理条例》《App违法违规收集使用个人信息行为认定方法》《常见类型移动互联网应用程序必要个人信息范围规定》《个人信息保护合规审计管理办法》（含指引）、等保 2.0 系列标准（GB/T 22239-2019 等）、GB/T 35273-2020、GB/T 41391-2022 等。")
    lines.append("- 用途：APP 隐私合规自查、等保 2.0 对标、监管迎检准备。")
    lines.append("")
    lines.append("## 使用说明")
    lines.append("")
    lines.append("1. 先对照官方文件原文确认适用场景（见 `00_官方文件总览与清单.md`）。")
    lines.append("2. 逐项核对检查内容与判定标准，在 Excel 的「自查结果」列选择：合规 / 部分合规 / 不合规 / 不适用 / 未检查。")
    lines.append("3. 「备注/整改建议」记录证据位置（截图、抓包文件、配置路径、制度编号）、问题描述、责任人和整改期限。")
    lines.append("4. 建议优先整改全部「高风险且不合规/部分合规」项。")
    lines.append("")
    # 统计
    risk_counter = Counter(x[4] for x in ITEMS)
    lines.append(f"共 {len(ITEMS)} 项，{len(DOMAINS)} 个检查域；高风险 {risk_counter.get('高',0)} 项、中风险 {risk_counter.get('中',0)} 项、低风险 {risk_counter.get('低',0)} 项。")
    lines.append("")
    lines.append("| 检查域 | 检查项数 | 高风险 | 中风险 | 低风险 |")
    lines.append("|---|---:|---:|---:|---:|")
    for di, dom in enumerate(DOMAINS, 1):
        sub = [x for x in ITEMS if x[0] == dom]
        rc = Counter(x[4] for x in sub)
        lines.append(f"| {di}. {dom} | {len(sub)} | {rc.get('高',0)} | {rc.get('中',0)} | {rc.get('低',0)} |")
    lines.append("")

    # 按域
    for di, dom in enumerate(DOMAINS, 1):
        sub = [(n, d, it, de, b, r, m) for (n, d, it, de, b, r, m) in NUMBERED if d == dom]
        lines.append(f"## {di}. {dom}（{len(sub)} 项）")
        lines.append("")
        lines.append("| 编号 | 检查项 | 检查内容与判定标准 | 主要依据 | 风险 | 检查方法/证据 |")
        lines.append("|---|---|---|---|---|---|")
        for (n, d, it, de, b, r, m) in sub:
            lines.append(f"| {n} | {md_escape(it)} | {md_escape(de)} | {md_escape(b)} | {r} | {md_escape(m)} |")
        lines.append("")

    lines.append("## 附：官方文件与标准索引")
    lines.append("")
    lines.append("| 序号 | 类别 | 文件/标准 | 文号/标准号 | 日期 | 官方链接 |")
    lines.append("|---:|---|---|---|---|---|")
    for i, (cat, name, docno, date, link) in enumerate(OFFICIAL_DOCS, 1):
        lines.append(f"| {i} | {cat} | {name} | {docno} | {date} | [打开]({link}) |")
    lines.append("")
    lines.append("> 说明：检查表为合规自查工作底稿，不构成法律意见；法规标准如有更新，以官方最新发布为准。")
    lines.append("")

    MD_PATH.write_text("\n".join(lines), encoding="utf-8")
    print("saved", MD_PATH)


if __name__ == "__main__":
    build_xlsx()
    build_md()
