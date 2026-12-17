# -*- coding: utf-8 -*-
import math
from pathlib import Path

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.opc.constants import RELATIONSHIP_TYPE as RT

from checklist_data import ITEMS, OFFICIAL_DOCS, DOMAINS

OUT_DIR = Path(__file__).resolve().parent.parent
DOCX_PATH = OUT_DIR / "APP隐私合规_官方文件汇编与检查表.docx"
FONT = "微软雅黑"
DARK = RGBColor(0x1F, 0x4E, 0x79)
GRAY = RGBColor(0x59, 0x59, 0x59)


def run_font(run, size=10.5, bold=False, color=None, name=FONT, italic=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), name)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)


def add_hyperlink(paragraph, url, text="官方页面", size=8.5):
    part = paragraph.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), FONT)
    rFonts.set(qn("w:hAnsi"), FONT)
    rFonts.set(qn("w:eastAsia"), FONT)
    rPr.append(rFonts)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    rPr.append(sz)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    t.set(qn("xml:space"), "preserve")
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def shade(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color_hex)
    tcPr.append(shd)


def set_cell_margins(cell, top=40, start=60, bottom=40, end=60):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for tag, val in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = OxmlElement(f"w:{tag}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def cell_text(cell, text, size=9, bold=False, color=None, align=None):
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.05
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    run_font(r, size=size, bold=bold, color=color)
    set_cell_margins(cell)


def shade_table_header(table, color="1F4E79"):
    for cell in table.rows[0].cells:
        shade(cell, color)
        for p in cell.paragraphs:
            for r in p.runs:
                r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                r.font.bold = True


def add_table(doc, headers, rows, widths, font_size=9, header_size=9):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    hdr = table.rows[0]
    for i, h in enumerate(headers):
        hdr.cells[i].width = Cm(widths[i])
        cell_text(hdr.cells[i], h, size=header_size, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
    shade_table_header(table)
    # repeat header
    trPr = hdr._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cells[i].width = Cm(widths[i])
            if isinstance(val, tuple) and val and val[0] == "__LINK__":
                p = cells[i].paragraphs[0]
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                add_hyperlink(p, val[1], val[2] if len(val) > 2 else "官方页面", size=font_size)
                set_cell_margins(cells[i])
            else:
                cell_text(cells[i], str(val), size=font_size)
    return table


def add_heading(doc, text, level=1):
    h = doc.add_heading(level=level)
    r = h.add_run(text)
    if level == 1:
        run_font(r, size=16, bold=True, color=DARK)
        h.paragraph_format.space_before = Pt(16)
        h.paragraph_format.space_after = Pt(8)
    elif level == 2:
        run_font(r, size=13, bold=True, color=DARK)
        h.paragraph_format.space_before = Pt(12)
        h.paragraph_format.space_after = Pt(4)
    else:
        run_font(r, size=11, bold=True, color=DARK)
        h.paragraph_format.space_before = Pt(8)
        h.paragraph_format.space_after = Pt(2)
    return h


def add_para(doc, text, size=10.5, bold=False, color=None, space_after=4, align=None, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.35
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    run_font(r, size=size, bold=bold, color=color)
    r.italic = italic
    return p


def add_bullets(doc, items, size=10.5):
    for it in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.3
        r = p.add_run(it)
        run_font(r, size=size)


def build():
    doc = Document()
    # page setup A4
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.0)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.0)

    # normal style
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(10.5)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

    # footer
    footer_p = sec.footer.paragraphs[0]
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer_p.add_run("APP 隐私合规官方文件汇编与检查表 · 2026-12-16 · 供合规自查参考")
    run_font(fr, size=8, color=GRAY)

    # ---- 封面 ----
    for _ in range(4):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("APP 隐私合规")
    run_font(r, size=28, bold=True, color=DARK)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("官方文件汇编与检查表")
    run_font(r, size=24, bold=True, color=DARK)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("《数据安全法》《个人信息保护法》与等保 2.0 要求")
    run_font(r, size=14, color=RGBColor(0x40, 0x40, 0x40))
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("整理日期：2026 年 12 月 16 日")
    run_font(r, size=11, color=GRAY)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(f"官方文件 {len(OFFICIAL_DOCS)} 项（已核验） · 检查表 {len(ITEMS)} 项 / {len(DOMAINS)} 个检查域")
    run_font(r, size=11, color=GRAY)
    doc.add_page_break()

    # ---- 说明 ----
    add_heading(doc, "编制说明", 1)
    add_para(doc, "本汇编面向移动互联网应用程序（含小程序）运营者，用于开展 APP 个人信息保护合规自查、网络安全等级保护 2.0 对标以及监管迎检准备。内容由三部分组成：")
    add_bullets(doc, [
        "官方文件清单：法律、行政法规、部门规章、规范性文件，以及等保 2.0 核心标准与个人信息保护相关国家标准，附官方来源链接。",
        "核心要求速览：《数据安全法》《个人信息保护法》《个人信息保护合规审计管理办法》《App 违法违规收集使用个人信息行为认定方法》及等保 2.0 的关键义务。",
        "APP 隐私合规检查表：75 项检查项，覆盖 7 个检查域，逐项给出判定标准、依据、风险等级和检查方法；完整可筛选、可统计的版本见同目录 Excel 工作簿。",
    ], size=10.5)
    add_para(doc, "核验说明：清单中标注“已核验”的链接均已实际访问并取得官方页面；其余配套文件建议在对应部委官网按标题复核最新版本与时效。本汇编为合规自查工作底稿，不构成法律意见。", size=10, color=GRAY)

    # ---- 一、官方文件清单 ----
    add_heading(doc, "一、官方文件清单", 1)
    add_heading(doc, "1.1 法律、行政法规、部门规章及规范性文件", 2)
    law_docs = [d for d in OFFICIAL_DOCS if d[0] in ("法律", "行政法规", "部门规章", "规范性文件")]
    rows = []
    for i, (cat, name, docno, date, link) in enumerate(law_docs, 1):
        rows.append([str(i), f"{name}\n{cat}｜{docno}", date, ("__LINK__", link, "打开官方页面")])
    add_table(doc, ["序号", "文件名称 / 文号", "日期", "官方来源"], rows, [1.0, 8.6, 2.0, 5.4], font_size=8.5, header_size=9)

    add_heading(doc, "1.2 等保 2.0 核心标准与个人信息相关国家标准", 2)
    std_docs = [d for d in OFFICIAL_DOCS if "国家标准" in d[0]]
    rows = []
    for i, (cat, name, docno, date, link) in enumerate(std_docs, 1):
        rows.append([str(i), f"{name}\n{docno}", date, ("__LINK__", link, "打开标准页面")])
    add_table(doc, ["序号", "标准名称 / 标准号", "发布/实施", "官方来源"], rows, [1.0, 8.6, 2.0, 5.4], font_size=8.5, header_size=9)

    add_heading(doc, "1.3 工信部 APP 专项整治与专项监管文件（延伸参考）", 2)
    ext_rows = [
        ["1", "《关于开展 App 违法违规收集使用个人信息专项治理的公告》", "2019-01", "专项治理启动"],
        ["2", "《关于开展 APP 侵害用户权益专项整治工作的通知》（工信部信管函〔2019〕274号）", "2019-11", "超范围收集、违规使用、违规索权、账号注销难等"],
        ["3", "《关于开展纵深推进 APP 侵害用户权益专项整治行动的通知》（工信部信管函〔2020〕164号）", "2020-07", "强制频繁过度索权、频繁自启动和关联启动等"],
        ["4", "《关于开展信息通信服务感知提升行动的通知》（工信部信管函〔2021〕292号）", "2021-11", "“524”服务感知提升、权限调用与隐私政策"],
        ["5", "《工业和信息化部关于进一步提升移动互联网应用服务能力的通知》（工信部信管〔2023〕26号）", "2023-02", "全流程服务、弹窗、权限、下载安装、个人信息保护"],
        ["6", "《工业和信息化部关于开展移动互联网应用程序备案工作的通知》（工信部信管〔2023〕105号）", "2023-07", "App 备案（ICP 备案延伸到 App）"],
    ]
    add_table(doc, ["序号", "文件名称 / 文号", "时间", "关注点"], ext_rows, [1.0, 8.6, 1.5, 5.9], font_size=8.3, header_size=9)
    add_para(doc, "获取方式：工业和信息化部官网 www.miit.gov.cn，政务公开—政策文件—通知，按标题或文号检索；国家网信办配套规章可在 www.cac.gov.cn 检索。", size=8.5, color=GRAY)

    # ---- 二、核心要求速览 ----
    add_heading(doc, "二、核心合规要求速览", 1)
    add_heading(doc, "2.1 《数据安全法》关键义务", 2)
    add_bullets(doc, [
        "第 21 条：建立数据分类分级保护制度，重要数据目录管理、重点保护。",
        "第 27 条：建立健全全流程数据安全管理制度，开展教育培训，采取技术措施和其他必要措施；利用互联网开展数据处理活动，应当在网络安全等级保护制度的基础上履行数据安全保护义务；重要数据处理者应明确数据安全负责人和管理机构。",
        "第 29 条：加强风险监测，发现缺陷、漏洞立即补救；发生数据安全事件立即处置，按规定及时告知用户并向主管部门报告。",
        "第 30 条：重要数据处理者定期开展风险评估并向主管部门报送风险评估报告。",
        "第 31 条：重要数据出境安全评估；第 24 条数据安全审查；第 32、33、36 条合法收集、数据交易审核、境内数据对外提供限制。",
    ], size=10)
    add_heading(doc, "2.2 《个人信息保护法》关键义务", 2)
    add_bullets(doc, [
        "第 5-7 条：合法、正当、必要、诚信；目的明确合理、直接相关、最小范围；公开透明。",
        "第 13-16 条：处理个人信息的合法性基础；同意须充分知情、自愿、明确；变更重获同意；撤回同意便捷；不得因不同意/撤回而拒绝提供非必需服务。",
        "第 17 条：告知处理者名称/联系方式、处理目的、方式、种类、保存期限、权利行使方式程序等。第 19 条：保存期限为实现处理目的所必要的最短时间。",
        "第 21、23 条：委托处理协议与监督；向其他处理者提供须告知接收方并取得单独同意。",
        "第 24 条：自动化决策透明度、公平公正、非个性化选项或便捷拒绝、禁止不合理差别待遇。",
        "第 25-27 条：公开、公共场所图像采集、已公开个人信息处理的限制。",
        "第 28-31 条：敏感个人信息（生物识别、宗教信仰、特定身份、医疗健康、金融账户、行踪轨迹及不满14周岁未成年人信息）单独同意、必要性告知；不满14周岁须监护人同意并制定专门处理规则。",
        "第 38-40 条：个人信息出境安全评估/认证/标准合同等路径；告知并取得单独同意；达到规定数量的处理者境内存储。",
        "第 44-50 条：个人知情决定权、查阅复制转移、更正补充、删除、解释说明、近亲属权利、申请受理机制。",
        "第 51-58 条：内部制度与操作规程、分类管理、加密去标识化、权限管理与培训、应急预案；达到数量标准的保护负责人；定期合规审计；PIA；泄露通知；大型平台额外义务。",
    ], size=10)
    add_heading(doc, "2.3 等保 2.0 与 APP 隐私合规交汇点", 2)
    add_bullets(doc, [
        "定级备案：按 GB/T 22240-2020 定级；第二级以上系统按规定备案；第三级及以上系统按规定定期开展等级测评（第三级一般每年至少一次，第四级一般每半年至少一次）。",
        "安全计算环境：身份鉴别、访问控制、安全审计、入侵防范、恶意代码防范、可信验证、数据完整性、数据保密性、数据备份恢复、剩余信息保护、个人信息保护。",
        "个人信息保护控制点：仅采集和保存业务必需的用户个人信息；禁止未授权访问和非法使用用户个人信息。",
        "移动互联安全扩展要求：移动终端管控、移动应用管控（签名、白名单、版本管理、分发管理）、无线接入安全。",
        "安全管理：安全管理制度、机构、人员、建设管理、运维管理，与 PIPL 第 51 条的制度和人员要求相互支撑。",
    ], size=10)
    add_heading(doc, "2.4 《App违法违规收集使用个人信息行为认定方法》六大违法类型", 2)
    ext_types = [
        ["1", "未公开收集使用规则", "无隐私政策；首次运行未弹窗提示；规则难以访问（进入主界面后需多于 4 次点击）；文字过小过密、颜色过淡、模糊不清或无简体中文版。"],
        ["2", "未明示目的、方式和范围", "未逐一列出 App 及第三方 SDK 收集使用目的、方式、范围；规则变更未告知；申请权限/敏感信息未同步告知目的；内容晦涩冗长。"],
        ["3", "未经用户同意收集使用", "同意前收集或开权限；拒绝后仍收集或频繁征求；超授权范围；默认勾选；更新后恢复默认权限；未提供非定向推送选项；欺诈诱骗；无撤回同意渠道；违反声明规则。"],
        ["4", "违反必要原则", "类型/权限与业务无关；不同意非必要信息即拒绝业务功能；新增业务超范围；频度超出需要；以改善服务等为由强制同意；一次性捆绑多个权限。"],
        ["5", "未经同意向他人提供", "客户端/SDK 直接向第三方提供；后台向第三方提供；接入第三方应用未经同意提供。"],
        ["6", "未提供删除、更正、注销及投诉举报", "无有效功能；设置不合理条件；未在承诺时限（不超过15个工作日）处理；注销后后台未完成；未公布投诉举报渠道或未按时限受理。"],
    ]
    add_table(doc, ["序号", "违法类型", "主要表现"], ext_types, [1.0, 3.6, 12.4], font_size=8.8, header_size=9)

    add_heading(doc, "2.5 数量门槛与审计要求（《个人信息保护合规审计管理办法》）", 2)
    add_bullets(doc, [
        "处理超过 1000 万人个人信息的处理者：每两年至少开展一次个人信息保护合规审计。",
        "处理 100 万人以上个人信息的处理者：指定个人信息保护负责人，负责个人信息保护合规审计工作。",
        "保护部门可要求委托专业机构审计的情形：存在严重影响个人权益或严重缺乏安全措施等较大风险；可能侵害众多个人权益；发生导致 100 万人以上个人信息或 10 万人以上敏感个人信息泄露、篡改、丢失、毁损的安全事件。",
        "整改完成后 15 个工作日内向保护部门报送整改情况报告。",
    ], size=10)

    # ---- 三、检查表 ----
    doc.add_page_break()
    add_heading(doc, "三、APP 隐私合规检查表（75 项）", 1)
    add_para(doc, "完整检查内容、依据、检查方法及可填写的自查结果见 Excel 工作簿《APP隐私合规检查表.xlsx》。下表为检查项索引与判定标准要点，便于打印和会议使用。", size=9.5, color=GRAY)
    # 统计表
    stats_rows = []
    for dom in DOMAINS:
        sub = [x for x in ITEMS if x[0] == dom]
        stats_rows.append([dom, str(len(sub)),
                           str(sum(1 for x in sub if x[4] == "高")),
                           str(sum(1 for x in sub if x[4] == "中")),
                           str(sum(1 for x in sub if x[4] == "低"))])
    stats_rows.append(["合计", str(len(ITEMS)),
                       str(sum(1 for x in ITEMS if x[4] == "高")),
                       str(sum(1 for x in ITEMS if x[4] == "中")),
                       str(sum(1 for x in ITEMS if x[4] == "低"))])
    add_table(doc, ["检查域", "项数", "高风险", "中风险", "低风险"], stats_rows, [7.2, 1.8, 1.8, 1.8, 1.8], font_size=9, header_size=9)

    # 逐项
    counters = {}
    for dom in DOMAINS:
        add_heading(doc, f"{DOMAINS.index(dom) + 1}. {dom}", 2)
        for (d, item, desc, basis, risk, method) in ITEMS:
            if d != dom:
                continue
            idx = counters.get(dom, 0) + 1
            counters[dom] = idx
            num = f"{DOMAINS.index(dom) + 1}.{idx}"
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.2
            r = p.add_run(f"{num}  ")
            run_font(r, size=9.2, bold=True, color=DARK)
            r = p.add_run(item)
            run_font(r, size=9.2, bold=True)
            r = p.add_run(f"（{risk}风险）")
            run_font(r, size=8.5, bold=True, color=RGBColor(0x9C, 0x00, 0x06) if risk == "高" else (RGBColor(0x9C, 0x57, 0x00) if risk == "中" else RGBColor(0x37, 0x56, 0x23)))
            p2 = doc.add_paragraph()
            p2.paragraph_format.left_indent = Cm(0.6)
            p2.paragraph_format.space_after = Pt(1)
            p2.paragraph_format.line_spacing = 1.15
            r = p2.add_run(desc)
            run_font(r, size=8.8, color=RGBColor(0x26, 0x26, 0x26))
            p3 = doc.add_paragraph()
            p3.paragraph_format.left_indent = Cm(0.6)
            p3.paragraph_format.space_after = Pt(4)
            p3.paragraph_format.line_spacing = 1.15
            r = p3.add_run(f"依据：{basis}    检查方法：{method}")
            run_font(r, size=8, color=GRAY, italic=True)

    # ---- 四、使用说明 ----
    doc.add_page_break()
    add_heading(doc, "四、使用说明", 1)
    add_bullets(doc, [
        "先阅读官方文件原文确认适用场景；对不适用本 App/业务的检查项选择“不适用”并记录理由。",
        "在 Excel 工作簿的“检查表”工作表中，逐项在“自查结果”列选择：合规 / 部分合规 / 不合规 / 不适用 / 未检查；在“备注/整改建议”记录证据位置（截图、抓包文件、配置路径、制度编号）、问题、责任人、整改期限。",
        "建议优先整改全部“高风险且不合规/部分合规”项，并按“统计”工作表的完成率跟踪整改进度。",
        "整改完成后复测并更新结果；保留检查证据和整改记录，作为迎检与合规审计资料。",
    ], size=10)
    add_para(doc, "免责说明：本汇编为合规自查工作底稿，不构成法律意见；法规标准如有更新，以全国人大、国家网信办、国家标准全文公开系统等官方发布的最新版本为准。", size=9, color=GRAY)

    doc.core_properties.title = "APP隐私合规官方文件汇编与检查表"
    doc.core_properties.subject = "数据安全法 / 个人信息保护法 / 等保2.0 / App隐私合规检查表"
    doc.core_properties.author = "合规整理"
    doc.save(DOCX_PATH)
    print("saved", DOCX_PATH)


if __name__ == "__main__":
    build()
