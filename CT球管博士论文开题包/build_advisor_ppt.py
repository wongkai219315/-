#!/usr/bin/env python3
"""Generate advisor meeting PPT integrating all thesis planning content."""

from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

BASE = Path(__file__).resolve().parent
OUT_DIR = BASE / "WPS格式"
OUT_FILE = OUT_DIR / "00_导师沟通汇报.pptx"

# Theme colors
TITLE_COLOR = RGBColor(0x1F, 0x4E, 0x79)
ACCENT_COLOR = RGBColor(0x2E, 0x75, 0xB6)
TEXT_COLOR = RGBColor(0x33, 0x33, 0x33)


def set_run(run, size=18, bold=False, color=TEXT_COLOR):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = "PingFang SC"


def add_title_slide(prs, title, subtitle=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    tx = slide.shapes.add_textbox(Inches(0.8), Inches(2.2), Inches(11.7), Inches(1.5))
    p = tx.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = title
    set_run(r, size=32, bold=True, color=TITLE_COLOR)

    if subtitle:
        tx2 = slide.shapes.add_textbox(Inches(0.8), Inches(3.8), Inches(11.7), Inches(2))
        tf = tx2.text_frame
        for i, line in enumerate(subtitle.split("\n")):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = line
            set_run(r, size=16, color=TEXT_COLOR)


def add_section_slide(prs, title):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tx = slide.shapes.add_textbox(Inches(0.8), Inches(3.0), Inches(11.7), Inches(1.2))
    p = tx.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = title
    set_run(r, size=36, bold=True, color=ACCENT_COLOR)


def add_content_slide(prs, title, bullets, sub_bullets=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Title bar
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12.3), Inches(0.8))
    p = title_box.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = title
    set_run(r, size=28, bold=True, color=TITLE_COLOR)

    # Content
    body = slide.shapes.add_textbox(Inches(0.7), Inches(1.3), Inches(12), Inches(5.8))
    tf = body.text_frame
    tf.word_wrap = True

    for i, item in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(10)
        r = p.add_run()
        r.text = item if item.startswith("•") or item.startswith("　") else f"• {item}"
        set_run(r, size=18)

        if sub_bullets and i < len(sub_bullets) and sub_bullets[i]:
            for sub in sub_bullets[i]:
                sp = tf.add_paragraph()
                sp.level = 1
                sp.space_after = Pt(4)
                sr = sp.add_run()
                sr.text = sub if sub.startswith("　") else f"　{sub}"
                set_run(sr, size=15, color=RGBColor(0x55, 0x55, 0x55))


def add_table_slide(prs, title, headers, rows):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12.3), Inches(0.8))
    p = title_box.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = title
    set_run(r, size=28, bold=True, color=TITLE_COLOR)

    cols = len(headers)
    table = slide.shapes.add_table(
        len(rows) + 1, cols, Inches(0.5), Inches(1.4), Inches(12.3), Inches(0.5 + 0.45 * (len(rows) + 1))
    ).table

    for j, h in enumerate(headers):
        cell = table.cell(0, j)
        cell.text = h
        for p in cell.text_frame.paragraphs:
            for run in p.runs:
                set_run(run, size=14, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        cell.fill.solid()
        cell.fill.fore_color.rgb = ACCENT_COLOR

    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = table.cell(i + 1, j)
            cell.text = val
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    set_run(run, size=13)


def build_ppt():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # 1 Cover
    add_title_slide(
        prs,
        "液态金属轴承 CT 球管失效机理与可靠性研究",
        "博士论文选题沟通汇报\n汇报人：[姓名]　|　2024级　|　2026年8月\n导师：[导师姓名]",
    )

    # 2 Agenda
    add_content_slide(
        prs,
        "汇报提纲",
        [
            "一、研究背景与选题依据",
            "二、我的资源条件与优势",
            "三、研究问题、目标与创新点",
            "四、论文结构与技术路线",
            "五、数据来源与合作计划",
            "六、时间规划（2024—2029）",
            "七、当前进展与近期计划",
            "八、需导师指导的问题",
        ],
    )

    add_section_slide(prs, "一、研究背景与选题依据")

    # 4 Background
    add_content_slide(
        prs,
        "研究背景",
        [
            "CT 球管是医学影像装备的核心部件，决定成像质量与设备可用性",
            "高端 CT 向高功率、大热容量、长寿命方向发展",
            "液态金属轴承（LMB）是高端 CT 球管的重要技术路线",
            "LMB 优势：低磨损、长寿命、适应高转速高真空、兼具润滑与传热",
            "工程痛点：轴承区热负荷、启停过渡、振动稳定性、失效演化复杂",
            "现有研究不足：缺乏基于大规模真实售后数据的 LMB 球管系统研究",
        ],
    )

    # 5 Why this topic
    add_content_slide(
        prs,
        "为什么选这个题？",
        [
            "课题方向：液态金属轴承高功率大热容量 CT 球管关键技术",
            "我的切入点：从「真实世界怎么坏」出发，做失效机理与可靠性",
            "与纯设计/纯仿真路线不同：数据驱动 + 机理验证 + 工程落地",
            "符合我的职业背景：长期接触 CT 球管售后维修与失效案例",
            "可形成完整博士论文：统计规律 → 机理分析 → 实验验证 → 工程建议",
        ],
    )

    add_section_slide(prs, "二、我的资源条件与优势")

    # 7 Resources
    add_content_slide(
        prs,
        "资源条件",
        [
            "【售后维修企业】可获取大规模 CT 球管失效/维修记录（脱敏）",
            "　覆盖多品牌、多机型、多医院类型，反映真实临床工况",
            "【浙江智束科技】董事长为好友，可合作提供测试与失效件数据",
            "　2027年可合作开展 1 个小型验证实验",
            "【个人优势】熟悉故障现象、拆机结论、维修流程与工程语言",
            "【学制情况】2024年入学，3年制，最晚8年；计划2029年答辩",
        ],
    )

    # 8 Advisor situation
    add_content_slide(
        prs,
        "客观情况说明",
        [
            "导师目前对课题无硬性指标要求，实验/设备支持有限",
            "因此选择「售后大数据 + 企业合作验证」的自立型路线",
            "不依赖大型台架或完整样机研制，以真实数据为核心资产",
            "实验规模可控：仅验证 1–2 类主导失效模式",
            "时间充裕：从现在到2029年约3年，可按质量推进",
        ],
    )

    add_section_slide(prs, "三、研究问题、目标与创新点")

    # 10 RQ
    add_content_slide(
        prs,
        "三个研究问题（Research Questions）",
        [
            "RQ1：真实售后场景下，LMB CT 球管主要失效模式有哪些？",
            "　各类失效占比、演化路径及与工况的关联是什么？",
            "RQ2：球管寿命分布特征如何？哪些因素显著影响失效风险？",
            "RQ3：针对最主要的 LMB 相关失效，机理是什么？",
            "　能否通过测试数据与实验验证，并形成工程建议？",
        ],
    )

    # 11 Goals
    add_content_slide(
        prs,
        "研究目标",
        [
            "建立 CT 球管失效分类体系，完成 LMB 相关失效识别与失效谱构建",
            "基于多源脱敏数据，完成寿命统计、可靠性建模及影响因素分析",
            "筛选典型 LMB 失效案例，重构「工况—异常—失效」演化链条",
            "围绕主导失效模式设计验证实验，提出设计/使用/维修建议",
            "形成「数据统计—机理分析—实验验证」的完整方法路径",
        ],
    )

    # 12 Innovation
    add_content_slide(
        prs,
        "三个创新点",
        [
            "创新点1：面向 LMB CT 球管的售后失效分类框架与失效谱",
            "　基于真实多源脱敏数据，弥补公开领域大样本统计不足",
            "创新点2：融合售后记录与企业测试数据的可靠性分析模型",
            "　揭示寿命分布特征及关键影响因素，服务更换决策",
            "创新点3：主导失效模式的「案例 + 实验」双重验证",
            "　实现统计规律—机理解释—工程应用的闭环",
        ],
    )

    add_section_slide(prs, "四、论文结构与技术路线")

    # 14 Structure
    add_table_slide(
        prs,
        "论文章节安排（七章）",
        ["章节", "内容", "状态"],
        [
            ["第1章", "绪论：背景、问题、方法、创新点", "初稿已完成"],
            ["第2章", "CT球管与LMB技术及可靠性综述", "待写"],
            ["第3章", "数据来源、样本构建、失效分类体系", "框架已完成"],
            ["第4章", "失效模式统计 + 寿命/可靠性建模", "待数据"],
            ["第5章", "LMB关键失效案例与机理分析", "待数据"],
            ["第6章", "关键失效机制实验验证", "2027-2028"],
            ["第7章", "结论与展望", "未开始"],
        ],
    )

    # 15 Tech route
    add_content_slide(
        prs,
        "技术路线",
        [
            "Step 1：整合售后失效数据 + 智束科技测试/失效件数据",
            "Step 2：数据清洗、脱敏、分类 → 构建样本库",
            "Step 3：失效模式统计 + Kaplan-Meier + Weibull + 影响因素分析",
            "Step 4：筛选 TOP 失效模式 → 典型案例机理链条重构",
            "Step 5：设计 1 个验证实验（温升/振动/热循环/启停）",
            "Step 6：形成工程建议 → 全文统稿 → 答辩",
        ],
    )

    # 16 Methods
    add_content_slide(
        prs,
        "主要研究方法",
        [
            "失效模式与影响分析（FMEA）→ 建立分类体系",
            "描述性统计 → 失效谱、占比分析",
            "Kaplan-Meier 生存分析 → 寿命曲线",
            "Weibull 分布拟合 → 寿命建模",
            "Cox 回归 / 逻辑回归 → 影响因素",
            "案例研究法 → 典型 LMB 失效机理",
            "实验验证法 → 第6章关键机制验证",
        ],
    )

    add_section_slide(prs, "五、数据来源与合作计划")

    # 18 Data sources
    add_table_slide(
        prs,
        "数据来源",
        ["来源", "内容", "用途"],
        [
            ["售后维修企业", "失效记录、拆机结论、维修方式", "第3-5章主数据"],
            ["浙江智束科技", "测试报告、失效件、测试曲线", "机理分析+交叉验证"],
            ["智束科技（2027）", "1个小型验证实验", "第6章实验验证"],
        ],
    )

    # 19 Data fields
    add_content_slide(
        prs,
        "失效数据库设计（已建好模板）",
        [
            "已建立 Excel 数据库模板（37个字段，4个工作表）",
            "主表：品牌、型号、是否LMB、安装/失效日期、寿命、扫描量",
            "分类：一级/二级失效模式、是否LMB相关、根因、拆机结论",
            "字典：失效模式分类标准 + 字段说明 + 质量检查清单",
            "目标样本量：100条（2026底）→ 300条（中期）→ 500条（定稿）",
        ],
    )

    # 20 Zhibond plan
    add_content_slide(
        prs,
        "浙江智束科技合作计划",
        [
            "第一阶段（2026）：获取脱敏测试报告、失效件资料、测试曲线",
            "第二阶段（2027上）：联合分析 TOP 失效模式，确定实验方案",
            "第三阶段（2027下-2028）：合作 1 个验证实验",
            "合作原则：全部脱敏、不涉及商业机密、发表前可审阅",
            "实验规模：只验证 1 种主导失效，周期与成本可控",
        ],
    )

    add_section_slide(prs, "六、时间规划（2024—2029）")

    # 22 Timeline
    add_table_slide(
        prs,
        "总体时间规划",
        ["时间", "阶段", "主要任务"],
        [
            ["2026.08-12", "博三上", "定题、收数据、第1-2章、第一版统计"],
            ["2027.01-06", "博三下", "第3-5章初稿、中期检查、确定实验方案"],
            ["2027.09-2028.06", "博四", "验证实验、第6章、全文初稿"],
            ["2028.09-2029.06", "博五", "修改定稿、预答辩、正式答辩"],
        ],
    )

    # 23 Milestones
    add_content_slide(
        prs,
        "关键里程碑",
        [
            "2026.12：100+ 条失效数据，第一版失效统计图",
            "2027.06：300+ 条数据，中期检查通过",
            "2027.12：与智束科技启动验证实验",
            "2028.06：实验完成，全文初稿",
            "2029.06：正式答辩毕业",
        ],
    )

    add_section_slide(prs, "七、当前进展与近期计划")

    # 25 Progress
    add_content_slide(
        prs,
        "当前已完成",
        [
            "论文题目、研究问题、创新点已初步确定",
            "第1章绪论初稿已完成（约4500字）",
            "失效数据库 Excel 模板已建立（含分类字典）",
            "数据分析 Python 脚本已写好（统计+图表）",
            "智束科技合作说明已准备好（待发送）",
            "中期检查 PPT 大纲已完成",
        ],
    )

    # 26 Next 30 days
    add_content_slide(
        prs,
        "近30天计划",
        [
            "与导师确认选题方向与研究问题 ← 今天",
            "整理第一批 50-100 条脱敏失效记录",
            "联系智束科技，发送数据需求说明",
            "继续写第2章文献综述",
            "出第一版失效模式统计图（哪怕只有100条）",
        ],
    )

    add_section_slide(prs, "八、需导师指导的问题")

    # 28 Questions for advisor
    add_content_slide(
        prs,
        "恳请导师指导的问题",
        [
            "1. 选题方向是否认可？从「可靠性/失效机理」切入是否合适？",
            "2. 论文题目是否需要调整？",
            "3. 创新点表述是否足够？是否需要补充或修改？",
            "4. 中期检查预计时间？需要提前准备哪些材料？",
            "5. 学院对工程博士/data-driven 论文有无特殊要求？",
            "6. 是否建议在读期间发表小论文？目标期刊/会议？",
            "7. 实验部分规模：1个验证实验是否足够？",
        ],
    )

    # 29 Recommended title
    add_content_slide(
        prs,
        "建议论文题目（供讨论）",
        [
            "主选：",
            "《液态金属轴承 CT 球管失效机理与可靠性研究",
            "　　　——基于售后数据与实验验证》",
            "",
            "备选：",
            "《高功率 CT 球管液态金属轴承失效模式识别与寿命评估研究》",
            "《基于多源数据的 LMB CT 球管可靠性建模与关键失效机制验证》",
        ],
    )

    # 30 Closing
    add_title_slide(
        prs,
        "谢谢导师指导！",
        "汇报人：[姓名]\n期待您的意见与建议",
    )

    OUT_DIR.mkdir(exist_ok=True)
    prs.save(OUT_FILE)
    print(f"Created: {OUT_FILE}")


if __name__ == "__main__":
    build_ppt()
