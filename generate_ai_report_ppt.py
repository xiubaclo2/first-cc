#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
2026年人工智能发展趋势报告PPT生成脚本（美化版）
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ── 配色方案（科技蓝 + 渐变紫） ──
NAVY       = RGBColor(10, 22, 40)      # #0A1628  深海军蓝
DEEP_BLUE  = RGBColor(0, 51, 102)      # #003366
PRIMARY    = RGBColor(0, 102, 255)     # #0066FF  主色蓝
CYAN       = RGBColor(0, 212, 255)     # #00D4FF  强调青
PURPLE     = RGBColor(123, 97, 255)    # #7B61FF  强调紫
WHITE      = RGBColor(255, 255, 255)
OFF_WHITE  = RGBColor(245, 247, 250)   # #F5F7FA  内容区背景
LIGHT_BLUE = RGBColor(230, 240, 255)   # 卡片背景
MID_GRAY   = RGBColor(100, 116, 139)   # #64748B
DARK_GRAY  = RGBColor(51, 65, 85)      # #334155
FOOTER_CLR = RGBColor(148, 163, 184)   # #94A3B8

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
REPORT_TITLE = "2026年人工智能发展趋势报告"

_slide_counter = 0


def _next_slide_num():
    global _slide_counter
    _slide_counter += 1
    return _slide_counter


def _gradient_fill(shape, c1, c2, angle=270):
    """为形状设置双色渐变填充"""
    fill = shape.fill
    fill.gradient()
    fill.gradient_angle = angle
    fill.gradient_stops[0].color.rgb = c1
    fill.gradient_stops[0].position = 0.0
    fill.gradient_stops[1].color.rgb = c2
    fill.gradient_stops[1].position = 1.0


def _no_line(shape):
    shape.line.fill.background()


def _add_bg_rect(slide, color=OFF_WHITE):
    """内容页浅色背景"""
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H)
    bg.fill.solid()
    bg.fill.fore_color.rgb = color
    _no_line(bg)
    return bg


def _add_decor_circles(slide, dark=True):
    """角落装饰圆（营造科技感）"""
    circles = [
        (Inches(10.5), Inches(-1.2), Inches(3.5), PURPLE, 0.08),
        (Inches(-1.5), Inches(5.5), Inches(2.8), CYAN, 0.10),
        (Inches(11.8), Inches(5.8), Inches(1.6), PRIMARY, 0.12),
    ]
    for x, y, size, color, alpha in circles:
        c = slide.shapes.add_shape(MSO_SHAPE.OVAL, x, y, size, size)
        c.fill.solid()
        c.fill.fore_color.rgb = color
        c.fill.transparency = alpha
        _no_line(c)


def _add_header_bar(slide, title, accent=PURPLE):
    """顶部渐变标题栏"""
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, Inches(1.35))
    _gradient_fill(bar, NAVY, DEEP_BLUE, angle=0)
    _no_line(bar)

    accent_line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, Inches(1.35), SLIDE_W, Inches(0.06)
    )
    _gradient_fill(accent_line, CYAN, accent, angle=0)
    _no_line(accent_line)

    box = slide.shapes.add_textbox(Inches(0.7), Inches(0.32), Inches(11.5), Inches(0.85))
    tf = box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(30)
    p.font.bold = True
    p.font.color.rgb = WHITE


def _add_footer(slide, num=None):
    """页脚：报告名 + 页码"""
    if num is None:
        num = _slide_counter
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(7.05), Inches(11.933), Inches(0.015)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(226, 232, 240)
    _no_line(line)

    left = slide.shapes.add_textbox(Inches(0.7), Inches(7.1), Inches(8), Inches(0.35))
    p = left.text_frame.paragraphs[0]
    p.text = REPORT_TITLE
    p.font.size = Pt(10)
    p.font.color.rgb = FOOTER_CLR

    right = slide.shapes.add_textbox(Inches(11.5), Inches(7.1), Inches(1.2), Inches(0.35))
    p = right.text_frame.paragraphs[0]
    p.text = str(num)
    p.font.size = Pt(10)
    p.font.color.rgb = FOOTER_CLR
    p.alignment = PP_ALIGN.RIGHT


def _add_bullet_items(slide, items, start_y=1.75, col_x=0.85, col_w=11.5):
    """卡片式要点列表"""
    card_h = min(Inches(0.72), Inches(5.0) / max(len(items), 1))
    gap = Inches(0.12)
    y = start_y

    for i, item in enumerate(items):
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, col_x, y, col_w, card_h
        )
        card.fill.solid()
        card.fill.fore_color.rgb = LIGHT_BLUE if i % 2 == 0 else WHITE
        card.line.color.rgb = RGBColor(203, 213, 225)
        card.line.width = Pt(0.75)

        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            col_x + Inches(0.18), y + card_h / 2 - Inches(0.14),
            Inches(0.28), Inches(0.28),
        )
        _gradient_fill(dot, PRIMARY, CYAN, angle=45)
        _no_line(dot)

        tb = slide.shapes.add_textbox(
            col_x + Inches(0.62), y + Inches(0.1),
            col_w - Inches(0.8), card_h - Inches(0.15),
        )
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = item
        p.font.size = Pt(17)
        p.font.color.rgb = DARK_GRAY
        y += card_h + gap


def add_content_slide(prs, title, content_items):
    """美化内容幻灯片"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_bg_rect(slide)
    _add_decor_circles(slide, dark=False)
    _add_header_bar(slide, title)
    _add_bullet_items(slide, content_items)
    _add_footer(slide)
    return slide


def add_table_slide(prs, title, headers, rows):
    """美化表格幻灯片"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_bg_rect(slide)
    _add_header_bar(slide, title)

    cols = len(headers)
    n_rows = len(rows) + 1
    row_h = min(Inches(0.55), Inches(5.2) / n_rows)
    tbl_h = row_h * n_rows

    table = slide.shapes.add_table(
        n_rows, cols, Inches(0.6), Inches(1.65), Inches(12.133), tbl_h
    ).table

    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        p = cell.text_frame.paragraphs[0]
        p.font.bold = True
        p.font.size = Pt(14)
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.CENTER
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE

    accent_colors = [PRIMARY, PURPLE, CYAN]
    for ri, row in enumerate(rows):
        bg = OFF_WHITE if ri % 2 == 0 else LIGHT_BLUE
        for ci, text in enumerate(row):
            cell = table.cell(ri + 1, ci)
            cell.text = str(text)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(13)
            p.font.color.rgb = DARK_GRAY
            p.alignment = PP_ALIGN.CENTER if ci == 0 else PP_ALIGN.LEFT
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if ci == 0:
                p.font.bold = True
                p.font.color.rgb = accent_colors[ri % 3]

    _add_footer(slide)
    return slide


def add_title_slide(prs, chapter_num, chapter_title):
    """美化章节分隔页"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H)
    _gradient_fill(bg, NAVY, DEEP_BLUE, angle=135)
    _no_line(bg)

    _add_decor_circles(slide, dark=True)

    num_display = chapter_num[1] if len(chapter_num) >= 2 and chapter_num[0] == "第" else chapter_num
    big_num = slide.shapes.add_textbox(Inches(0.5), Inches(0.8), Inches(12), Inches(3.5))
    p = big_num.text_frame.paragraphs[0]
    p.text = num_display
    p.font.size = Pt(200)
    p.font.bold = True
    p.font.color.rgb = RGBColor(30, 60, 100)
    p.alignment = PP_ALIGN.CENTER

    accent = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(4.5), Inches(3.6), Inches(4.333), Inches(0.07)
    )
    _gradient_fill(accent, CYAN, PURPLE, angle=0)
    _no_line(accent)

    title_box = slide.shapes.add_textbox(Inches(1), Inches(3.85), Inches(11.333), Inches(1.2))
    p = title_box.text_frame.paragraphs[0]
    p.text = chapter_title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    sub = slide.shapes.add_textbox(Inches(1), Inches(5.1), Inches(11.333), Inches(0.6))
    p = sub.text_frame.paragraphs[0]
    p.text = chapter_num
    p.font.size = Pt(20)
    p.font.color.rgb = CYAN
    p.alignment = PP_ALIGN.CENTER

    return slide


# ── 各页内容 ──

def create_cover_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H)
    _gradient_fill(bg, NAVY, RGBColor(0, 40, 90), angle=160)
    _no_line(bg)

    _add_decor_circles(slide, dark=True)

    glow = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(4.2), Inches(1.0), Inches(5), Inches(5)
    )
    glow.fill.solid()
    glow.fill.fore_color.rgb = PRIMARY
    glow.fill.transparency = 0.88
    _no_line(glow)

    badge = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(5.2), Inches(1.3), Inches(2.933), Inches(0.45)
    )
    badge.fill.solid()
    badge.fill.fore_color.rgb = RGBColor(255, 255, 255)
    badge.fill.transparency = 0.85
    _no_line(badge)
    bt = slide.shapes.add_textbox(Inches(5.2), Inches(1.35), Inches(2.933), Inches(0.4))
    p = bt.text_frame.paragraphs[0]
    p.text = "AI TREND REPORT 2026"
    p.font.size = Pt(11)
    p.font.bold = True
    p.font.color.rgb = CYAN
    p.alignment = PP_ALIGN.CENTER

    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(2.2), Inches(11.733), Inches(1.5))
    p = title_box.text_frame.paragraphs[0]
    p.text = "2026年人工智能发展趋势"
    p.font.size = Pt(52)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    accent = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(5.0), Inches(3.85), Inches(3.333), Inches(0.06)
    )
    _gradient_fill(accent, CYAN, PURPLE, angle=0)
    _no_line(accent)

    sub = slide.shapes.add_textbox(Inches(0.8), Inches(4.05), Inches(11.733), Inches(0.7))
    p = sub.text_frame.paragraphs[0]
    p.text = "主题报告 · 趋势预测与战略分析"
    p.font.size = Pt(24)
    p.font.color.rgb = RGBColor(180, 220, 255)
    p.alignment = PP_ALIGN.CENTER

    tags = ["大模型", "多模态", "AI Agent", "产业变革"]
    tag_x = Inches(3.2)
    for tag in tags:
        pill = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, tag_x, Inches(5.1), Inches(1.7), Inches(0.42)
        )
        pill.fill.solid()
        pill.fill.fore_color.rgb = RGBColor(255, 255, 255)
        pill.fill.transparency = 0.82
        _no_line(pill)
        tb = slide.shapes.add_textbox(tag_x, Inches(5.15), Inches(1.7), Inches(0.35))
        p = tb.text_frame.paragraphs[0]
        p.text = tag
        p.font.size = Pt(12)
        p.font.color.rgb = CYAN
        p.alignment = PP_ALIGN.CENTER
        tag_x += Inches(1.85)

    footer = slide.shapes.add_textbox(Inches(0.8), Inches(6.6), Inches(11.733), Inches(0.4))
    p = footer.text_frame.paragraphs[0]
    p.text = "发布日期：2026年7月  |  AI战略研究组"
    p.font.size = Pt(14)
    p.font.color.rgb = FOOTER_CLR
    p.alignment = PP_ALIGN.CENTER


def create_toc_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_bg_rect(slide)
    _add_decor_circles(slide, dark=False)
    _add_header_bar(slide, "目 录", accent=CYAN)

    chapters = [
        ("01", "技术突破", "大模型 · 多模态 · AI Agent"),
        ("02", "应用场景", "企业级 · 垂直行业 · 消费级"),
        ("03", "行业影响", "就业变革 · 竞争力重构"),
        ("04", "监管政策", "全球格局 · 核心议题"),
        ("05", "市场投资", "资本动态 · 产业链 · 风险"),
        ("06", "未来展望", "2027-2030 趋势预判"),
        ("07", "结论建议", "核心洞察 · 战略行动"),
    ]

    col1_x, col2_x = Inches(0.75), Inches(6.95)
    y_start = Inches(1.75)
    card_h = Inches(1.05)
    gap = Inches(0.18)

    for i, (num, name, desc) in enumerate(chapters):
        col_x = col1_x if i < 4 else col2_x
        row = i if i < 4 else i - 4
        y = y_start + row * (card_h + gap)

        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, col_x, y, Inches(5.85), card_h
        )
        card.fill.solid()
        card.fill.fore_color.rgb = WHITE
        card.line.color.rgb = RGBColor(203, 213, 225)
        card.line.width = Pt(0.75)

        num_circle = slide.shapes.add_shape(
            MSO_SHAPE.OVAL, col_x + Inches(0.2), y + Inches(0.22), Inches(0.6), Inches(0.6)
        )
        _gradient_fill(num_circle, PRIMARY, PURPLE, angle=135)
        _no_line(num_circle)

        nb = slide.shapes.add_textbox(
            col_x + Inches(0.2), y + Inches(0.28), Inches(0.6), Inches(0.5)
        )
        p = nb.text_frame.paragraphs[0]
        p.text = num
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.CENTER

        tb = slide.shapes.add_textbox(col_x + Inches(1.0), y + Inches(0.15), Inches(4.6), Inches(0.75))
        tf = tb.text_frame
        p = tf.paragraphs[0]
        p.text = name
        p.font.size = Pt(20)
        p.font.bold = True
        p.font.color.rgb = NAVY
        p2 = tf.add_paragraph()
        p2.text = desc
        p2.font.size = Pt(12)
        p2.font.color.rgb = MID_GRAY

    _add_footer(slide)


def create_executive_summary(prs):
    add_content_slide(prs, "执行摘要 · 核心发现", [
        "人工智能技术在2026年进入全面成熟期，大模型能力持续突破",
        "多模态AI成为主流，视觉、语言、音频深度融合",
        "AI Agent大规模应用，企业智能化转型加速",
        "全球AI监管框架初步形成，合规成为企业刚需",
        "AI投资理性化，商业化落地成为核心评价指标",
        "AI对就业市场产生深远影响，新职业不断涌现",
        "预计2026年全球AI市场规模将超过5000亿美元",
    ])
    add_content_slide(prs, "执行摘要 · 关键数据", [
        "全球大模型数量：超过1000个，较2025年增长80%",
        "AI企业应用渗透率：达到45%，中小企业加速采用",
        "AI创造就业岗位：新增1200万个，主要集中在AI运维和优化领域",
        "全球AI投资总额：超过1500亿美元，同比增长35%",
        "多模态AI市场份额：占整体AI市场40%",
        "AI Agent企业部署率：大型企业60%，中小企业25%",
        "AI相关专利申请：全球超过15万件，中国占比最高",
    ])


def create_chapter1_slides(prs):
    add_title_slide(prs, "第一章", "技术突破")
    add_content_slide(prs, "大模型技术演进", [
        "模型规模持续扩大：参数量突破万亿级别，效率优化成为重点",
        "推理能力显著提升：复杂逻辑推理准确率达到85%以上",
        "训练成本大幅下降：单位参数训练成本降低60%",
        "开源生态蓬勃发展：开源模型性能逼近闭源模型",
        "垂直领域模型崛起：医疗、法律、金融等专业模型广泛应用",
        "模型压缩技术成熟：边缘设备部署成为可能",
    ])
    add_content_slide(prs, "多模态AI突破", [
        "视觉-语言模型：GPT-5V、Gemini 2.0等实现图像深度理解",
        "音频处理：实时语音识别准确率超过99%，支持100+语言",
        "视频理解：长视频内容理解与生成能力大幅提升",
        "跨模态生成：文本生成图像、视频、3D模型质量显著提高",
        "多模态融合：实现视觉、听觉、触觉等多感官协同",
        "实时多模态交互：延迟降低至100ms以内",
    ])
    add_content_slide(prs, "AI Agent技术进展", [
        "自主规划能力：Agent可独立完成复杂任务分解与执行",
        "工具调用能力：无缝集成API、数据库、外部系统",
        "记忆与学习：具备长期记忆和持续学习能力",
        "多Agent协作：支持团队协作完成大型项目",
        "安全与可控：完善的权限管理和行为审计机制",
        "人机协同：实现人类与AI Agent的高效协作",
    ])


def create_chapter2_slides(prs):
    add_title_slide(prs, "第二章", "应用场景")
    add_content_slide(prs, "企业应用场景", [
        "智能客服：85%的咨询由AI自动处理，客户满意度提升40%",
        "智能办公：AI助手处理日常事务，员工效率提升50%",
        "代码开发：AI辅助编程工具普及率达70%，开发效率提升3倍",
        "数据分析：AI驱动的BI系统实现自然语言查询",
        "营销自动化：个性化营销响应率提升60%",
        "供应链优化：AI预测准确率达95%，库存成本降低25%",
    ])
    add_table_slide(prs, "垂直行业AI应用现状", [
        "行业", "应用场景", "渗透率", "典型案例",
    ], [
        ["医疗健康", "辅助诊断、药物研发", "65%", "AI辅助诊断准确率92%"],
        ["金融服务", "风控、投顾、反欺诈", "70%", "AI风控减少损失30%"],
        ["制造业", "质量检测、预测性维护", "55%", "设备故障预测准确率90%"],
        ["零售电商", "个性化推荐、库存管理", "75%", "推荐系统提升转化率35%"],
        ["教育", "个性化学习、智能批改", "50%", "学习效率提升40%"],
        ["交通物流", "路线优化、自动驾驶", "45%", "物流成本降低20%"],
        ["能源", "智能电网、预测维护", "40%", "能耗降低15%"],
        ["农业", "精准农业、病虫害识别", "30%", "产量提升25%"],
    ])


def create_chapter3_slides(prs):
    add_title_slide(prs, "第三章", "行业影响")
    add_table_slide(prs, "就业市场变革分析", [
        "影响类型", "具体变化", "影响规模", "时间维度",
    ], [
        ["岗位消失", "重复性工作、简单决策", "约800万岗位", "2026-2030"],
        ["岗位转型", "需要AI协作能力", "约5000万岗位", "2026-2028"],
        ["新增岗位", "AI开发、运维、伦理", "约1200万岗位", "2026-2030"],
        ["技能升级", "AI工具使用能力", "约1亿劳动力", "持续进行"],
        ["薪资变化", "AI技能溢价", "平均+25%", "2026-2028"],
    ])
    add_content_slide(prs, "新兴技能需求", [
        "AI工具应用：熟练使用各类AI工具成为基础能力",
        "提示工程：高质量Prompt编写成为高薪技能",
        "AI系统集成：企业需要大量AI系统集成人才",
        "AI伦理与合规：AI治理成为企业刚需",
        "数据标注与管理：高质量数据需求持续增长",
        "AI模型优化：模型微调与优化人才稀缺",
        "AI产品经理：连接技术与业务的桥梁角色",
    ])


def create_chapter4_slides(prs):
    add_title_slide(prs, "第四章", "监管政策")
    add_table_slide(prs, "全球AI监管格局", [
        "地区/国家", "主要法规", "监管重点", "实施状态",
    ], [
        ["欧盟", "AI法案2.0", "风险分级、透明度", "全面实施"],
        ["美国", "AI权利法案", "公平性、可解释性", "部分州实施"],
        ["中国", "生成式AI管理办法", "内容安全、算法备案", "全面实施"],
        ["英国", "AI监管框架", "行业自律、风险导向", "试点阶段"],
        ["新加坡", "AI治理框架", "测试认证、国际合作", "全面实施"],
        ["日本", "AI战略指南", "创新友好、伦理原则", "指导性实施"],
    ])
    add_content_slide(prs, "AI监管核心议题", [
        "算法透明度：要求AI决策过程可解释、可审计",
        "数据隐私保护：严格的数据使用与跨境传输规定",
        "AI偏见与公平性：防止算法歧视，确保公平决策",
        "安全与鲁棒性：AI系统的安全测试与认证要求",
        "责任归属：AI造成损害的责任认定机制",
        "知识产权：AI生成内容的版权归属问题",
        "Deepfake监管：深度伪造内容的识别与管控",
    ])


def create_chapter5_slides(prs):
    add_title_slide(prs, "第五章", "市场投资")
    add_content_slide(prs, "资本市场态势", [
        "全球AI投资总额突破1500亿美元，同比增长35%",
        "大模型领域投资占比40%，基础设施建设成为重点",
        "AI应用层投资占比35%，商业化落地成为焦点",
        "AI芯片领域投资占比15%，算力需求持续旺盛",
        "投资更趋理性，从概念炒作转向价值评估",
        "盈利能力成为核心投资标准",
        "并购活动活跃，行业整合加速",
    ])
    add_table_slide(prs, "AI产业链格局", [
        "层级", "核心玩家", "市场集中度", "发展趋势",
    ], [
        ["基础设施", "NVIDIA、AWS、Azure", "高", "算力需求持续增长"],
        ["大模型", "OpenAI、Google、Anthropic", "中高", "开源生态崛起"],
        ["MLOps", "Databricks、SageMaker", "中", "工具链完善"],
        ["AI应用", "Salesforce、Microsoft", "低", "垂直化、定制化"],
        ["AI芯片", "NVIDIA、AMD、Intel", "高", "专用芯片增多"],
        ["数据服务", "标注、清洗、治理", "低", "数据质量成关键"],
    ])
    add_content_slide(prs, "投资风险与挑战", [
        "技术风险：模型能力边界、幻觉问题、安全漏洞",
        "市场风险：竞争加剧、盈利模式不清晰",
        "监管风险：政策变化、合规成本上升",
        "人才风险：AI人才争夺激烈，人力成本高企",
        "数据风险：数据质量、数据隐私、数据获取",
        "供应链风险：芯片供应、算力瓶颈",
        "估值风险：部分项目估值过高，存在泡沫",
    ])


def create_chapter6_slides(prs):
    add_title_slide(prs, "第六章", "未来展望")
    add_table_slide(prs, "技术演进路线图", [
        "时间", "大模型", "多模态", "AI Agent", "算力",
    ], [
        ["2026", "万亿参数", "视觉语言融合", "单Agent成熟", "1000EFLOPS"],
        ["2027", "十万亿参数", "全模态融合", "多Agent协作", "5000EFLOPS"],
        ["2028", "效率优化", "实时交互", "自主学习", "10000EFLOPS"],
        ["2029", "AGI雏形", "感知决策一体", "完全自主", "50000EFLOPS"],
        ["2030", "通用智能", "人机融合", "社会级应用", "100000EFLOPS"],
    ])
    add_content_slide(prs, "新兴应用方向", [
        "个人AI助理：成为每个人的专属智能伙伴",
        "AI医疗助手：从预防到治疗的全流程辅助",
        "智能制造4.0：AI驱动的自适应生产系统",
        "自动驾驶L4+：城市级自动驾驶网络",
        "AI教育：真正的个性化自适应学习",
        "AI创意产业：人机协作的创作新时代",
        "元宇宙与AI：AI驱动的虚拟世界构建",
    ])


def create_chapter7_slides(prs):
    add_title_slide(prs, "第七章", "结论与战略建议")
    add_content_slide(prs, "七大核心洞察", [
        "洞察一：AI技术已从实验走向规模应用，商业化成为主旋律",
        "洞察二：多模态与AI Agent是2026年最重要的技术趋势",
        "洞察三：AI人才缺口巨大，教育与培训体系亟待升级",
        "洞察四：监管框架逐步完善，合规能力成为核心竞争力",
        "洞察五：投资更趋理性，盈利能力是生存关键",
        "洞察六：AI对就业影响深远，需要系统性应对",
        "洞察七：中国AI产业机遇与挑战并存，需加强基础研究",
    ])
    add_table_slide(prs, "2026-2030关键数据预测", [
        "指标", "2026年", "2027年", "2028年", "2030年",
    ], [
        ["全球AI市场规模", "5000亿美元", "7000亿美元", "10000亿美元", "20000亿美元"],
        ["企业AI渗透率", "45%", "60%", "75%", "90%"],
        ["AI就业岗位", "新增1200万", "新增2000万", "新增3000万", "新增5000万"],
        ["大模型参数", "万亿级", "十万亿级", "百万亿级", "千万亿级"],
        ["算力需求", "1000EFLOPS", "5000EFLOPS", "10000EFLOPS", "100000EFLOPS"],
    ])
    add_content_slide(prs, "三大战略建议", [
        "【企业战略】制定AI转型路线图 · 建立AI卓越中心 · 构建数据飞轮",
        "【投资战略】关注基础设施与应用层 · 重视AI合规与安全 · 把握行业融合机会",
        "【人才战略】大力投资AI培训 · 建立人才梯队 · 营造AI创新文化",
    ])


def create_ending_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, SLIDE_H)
    _gradient_fill(bg, DEEP_BLUE, NAVY, angle=45)
    _no_line(bg)
    _add_decor_circles(slide, dark=True)

    ring = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(5.4), Inches(1.5), Inches(2.533), Inches(2.533)
    )
    ring.fill.background()
    ring.line.color.rgb = CYAN
    ring.line.width = Pt(2)

    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(2.9), Inches(11.733), Inches(1.1))
    p = title_box.text_frame.paragraphs[0]
    p.text = "谢谢观看"
    p.font.size = Pt(54)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    accent = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(5.5), Inches(4.05), Inches(2.333), Inches(0.06)
    )
    _gradient_fill(accent, CYAN, PURPLE, angle=0)
    _no_line(accent)

    sub = slide.shapes.add_textbox(Inches(0.8), Inches(4.25), Inches(11.733), Inches(0.6))
    p = sub.text_frame.paragraphs[0]
    p.text = "Thank You · 把握AI浪潮，立于不败之地"
    p.font.size = Pt(20)
    p.font.color.rgb = RGBColor(180, 220, 255)
    p.alignment = PP_ALIGN.CENTER

    footer = slide.shapes.add_textbox(Inches(0.8), Inches(6.5), Inches(11.733), Inches(0.4))
    p = footer.text_frame.paragraphs[0]
    p.text = REPORT_TITLE
    p.font.size = Pt(13)
    p.font.color.rgb = FOOTER_CLR
    p.alignment = PP_ALIGN.CENTER


def create_presentation():
    global _slide_counter
    _slide_counter = 0

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    create_cover_slide(prs)
    create_toc_slide(prs)
    create_executive_summary(prs)
    create_chapter1_slides(prs)
    create_chapter2_slides(prs)
    create_chapter3_slides(prs)
    create_chapter4_slides(prs)
    create_chapter5_slides(prs)
    create_chapter6_slides(prs)
    create_chapter7_slides(prs)
    create_ending_slide(prs)

    return prs


def main():
    print("正在生成美化版PPT...")
    prs = create_presentation()
    output_path = "D:/first-cc/2026年AI发展趋势报告.pptx"
    prs.save(output_path)
    print(f"PPT已成功生成！")
    print(f"文件路径: {output_path}")
    print(f"总幻灯片数: {len(prs.slides)}")


if __name__ == "__main__":
    main()
