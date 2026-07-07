#!/usr/bin/env python3
"""
生成2026年AI发展趋势报告PPT
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RgbColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import nsmap
from pptx.oxml import parse_xml

# 创建演示文稿对象
prs = Presentation()
prs.slide_width = Inches(13.333)  # 宽屏16:9
prs.slide_height = Inches(7.5)

# 定义颜色方案
TITLE_COLOR = RgbColor(0, 82, 155)  # 深蓝色
ACCENT_COLOR = RgbColor(0, 150, 199)  # 亮蓝色
TEXT_COLOR = RgbColor(51, 51, 51)  # 深灰色
BG_COLOR = RgbColor(240, 248, 255)  # 浅蓝色背景

def add_title_slide(title, subtitle=""):
    """添加标题幻灯片"""
    slide_layout = prs.slide_layouts[6]  # 空白布局
    slide = prs.slides.add_slide(slide_layout)

    # 添加背景色
    background = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0), Inches(0),
        prs.slide_width, prs.slide_height
    )
    background.fill.solid()
    background.fill.fore_color.rgb = BG_COLOR
    background.line.fill.background()

    # 添加装饰条
    accent_bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0), Inches(2.5),
        Inches(13.333), Inches(0.1)
    )
    accent_bar.fill.solid()
    accent_bar.fill.fore_color.rgb = ACCENT_COLOR
    accent_bar.line.fill.background()

    # 添加标题
    title_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(2.8),
        Inches(12.333), Inches(1.5)
    )
    tf = title_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = TITLE_COLOR
    p.alignment = PP_ALIGN.CENTER

    # 添加副标题
    if subtitle:
        subtitle_box = slide.shapes.add_textbox(
            Inches(0.5), Inches(4.5),
            Inches(12.333), Inches(0.8)
        )
        tf = subtitle_box.text_frame
        p = tf.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(20)
        p.font.color.rgb = TEXT_COLOR
        p.alignment = PP_ALIGN.CENTER

    return slide

def add_section_slide(title):
    """添加章节分隔幻灯片"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    # 添加背景色
    background = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0), Inches(0),
        prs.slide_width, prs.slide_height
    )
    background.fill.solid()
    background.fill.fore_color.rgb = TITLE_COLOR
    background.line.fill.background()

    # 添加章节标题
    title_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(3),
        Inches(12.333), Inches(1.5)
    )
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(48)
    p.font.bold = True
    p.font.color.rgb = RgbColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER

    return slide

def add_content_slide(title, content_items, is_numbered=False):
    """添加内容幻灯片"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    # 添加标题
    title_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(0.3),
        Inches(12.333), Inches(0.8)
    )
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = TITLE_COLOR

    # 添加装饰线
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.5), Inches(1.2),
        Inches(2), Inches(0.05)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = ACCENT_COLOR
    line.line.fill.background()

    # 添加内容
    content_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(1.5),
        Inches(12.333), Inches(5.5)
    )
    tf = content_box.text_frame
    tf.word_wrap = True

    for i, item in enumerate(content_items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()

        if is_numbered:
            p.text = f"{i+1}. {item}"
        else:
            p.text = f"• {item}"

        p.font.size = Pt(18)
        p.font.color.rgb = TEXT_COLOR
        p.space_after = Pt(12)

    return slide

def add_table_slide(title, headers, rows):
    """添加表格幻灯片"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    # 添加标题
    title_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(0.3),
        Inches(12.333), Inches(0.8)
    )
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = TITLE_COLOR

    # 添加装饰线
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.5), Inches(1.2),
        Inches(2), Inches(0.05)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = ACCENT_COLOR
    line.line.fill.background()

    # 计算表格尺寸
    num_rows = len(rows) + 1  # 包含表头
    num_cols = len(headers)
    table_width = Inches(12)
    table_height = Inches(5)

    # 添加表格
    table = slide.shapes.add_table(
        num_rows, num_cols,
        Inches(0.666), Inches(1.8),
        table_width, table_height
    ).table

    # 设置表头
    for col_idx, header in enumerate(headers):
        cell = table.cell(0, col_idx)
        cell.text = header
        cell.fill.solid()
        cell.fill.fore_color.rgb = TITLE_COLOR

        paragraph = cell.text_frame.paragraphs[0]
        paragraph.font.bold = True
        paragraph.font.size = Pt(14)
        paragraph.font.color.rgb = RgbColor(255, 255, 255)
        paragraph.alignment = PP_ALIGN.CENTER

    # 设置表格内容
    for row_idx, row in enumerate(rows):
        for col_idx, cell_text in enumerate(row):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = cell_text

            paragraph = cell.text_frame.paragraphs[0]
            paragraph.font.size = Pt(12)
            paragraph.font.color.rgb = TEXT_COLOR
            paragraph.alignment = PP_ALIGN.CENTER

            # 设置交替行背景色
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RgbColor(240, 248, 255)

    return slide

def add_key_insights_slide(title, insights):
    """添加关键洞察幻灯片"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    # 添加标题
    title_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(0.3),
        Inches(12.333), Inches(0.8)
    )
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = TITLE_COLOR

    # 添加装饰线
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.5), Inches(1.2),
        Inches(2), Inches(0.05)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = ACCENT_COLOR
    line.line.fill.background()

    # 添加洞察内容
    y_position = 1.6
    for i, insight in enumerate(insights):
        # 添加数字圆圈
        circle = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(0.5), Inches(y_position),
            Inches(0.5), Inches(0.5)
        )
        circle.fill.solid()
        circle.fill.fore_color.rgb = ACCENT_COLOR
        circle.line.fill.background()

        # 添加数字文本
        number_box = slide.shapes.add_textbox(
            Inches(0.5), Inches(y_position + 0.05),
            Inches(0.5), Inches(0.4)
        )
        tf = number_box.text_frame
        p = tf.paragraphs[0]
        p.text = str(i + 1)
        p.font.size = Pt(20)
        p.font.bold = True
        p.font.color.rgb = RgbColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER

        # 添加洞察文本
        text_box = slide.shapes.add_textbox(
            Inches(1.2), Inches(y_position),
            Inches(11.633), Inches(0.6)
        )
        tf = text_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = insight
        p.font.size = Pt(18)
        p.font.color.rgb = TEXT_COLOR

        y_position += 0.8

    return slide

def add_closing_slide(main_text, sub_text=""):
    """添加结束幻灯片"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    # 添加背景色
    background = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0), Inches(0),
        prs.slide_width, prs.slide_height
    )
    background.fill.solid()
    background.fill.fore_color.rgb = TITLE_COLOR
    background.line.fill.background()

    # 添加装饰条
    accent_bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0), Inches(3.5),
        Inches(13.333), Inches(0.1)
    )
    accent_bar.fill.solid()
    accent_bar.fill.fore_color.rgb = ACCENT_COLOR
    accent_bar.line.fill.background()

    # 添加主要文本
    main_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(3.7),
        Inches(12.333), Inches(1)
    )
    tf = main_box.text_frame
    p = tf.paragraphs[0]
    p.text = main_text
    p.font.size = Pt(40)
    p.font.bold = True
    p.font.color.rgb = RgbColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER

    # 添加副文本
    if sub_text:
        sub_box = slide.shapes.add_textbox(
            Inches(0.5), Inches(4.8),
            Inches(12.333), Inches(0.6)
        )
        tf = sub_box.text_frame
        p = tf.paragraphs[0]
        p.text = sub_text
        p.font.size = Pt(20)
        p.font.color.rgb = RgbColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER

    return slide

# ========== 开始生成PPT ==========

# 幻灯片1：封面
add_title_slide(
    "2026年人工智能发展趋势主题报告",
    "发布日期：2026年7月 | 报告类型：趋势预测与战略分析"
)

# 幻灯片2：目录
add_content_slide(
    "报告目录",
    [
        "执行摘要",
        "一、技术突破：从量变到质变",
        "二、应用场景：从单点到全域",
        "三、行业影响：重塑产业格局",
        "四、监管政策：规范与发展并重",
        "五、市场投资：理性与泡沫并存",
        "六、未来展望：2027-2030趋势预判",
        "七、结论与战略建议"
    ],
    is_numbered=True
)

# 幻灯片3：执行摘要
add_content_slide(
    "执行摘要",
    [
        "2026年是AI从"实验性技术"向"基础设施化"转型的关键转折点",
        "大语言模型能力持续突破，多模态AI走向成熟",
        "AI Agent成为企业数字化转型的核心驱动力",
        "本报告从技术、应用、行业、监管、投资五大维度系统分析",
        "为决策者提供前瞻性洞察与战略建议"
    ]
)

# 幻灯片4：章节一标题
add_section_slide("一、技术突破：从量变到质变")

# 幻灯片5：大语言模型演进
add_content_slide(
    "1.1 大语言模型演进 - 模型能力跃升",
    [
        "推理能力突破：复杂逻辑推理、数学证明准确率提升40%以上",
        "长上下文处理：100万+ token上下文窗口成为标配",
        "实时学习机制：部分模型支持在线知识更新",
        "混合专家模型（MoE）：性价比提升5-10倍",
        "多模型协作框架：专业化模型组合实现"1+1>2"效果"
    ]
)

# 幻灯片6：多模态AI
add_content_slide(
    "1.2 多模态AI成熟",
    [
        "视觉-语言融合：理解场景、情绪、文化背景",
        "视频理解突破：实时分析长视频内容",
        "跨模态生成：文本→视频、图像→3D模型",
        "具身智能进展：通用机器人操作系统商用",
        "自动驾驶L4级：限定场景大规模部署"
    ]
)

# 幻灯片7：AI Agent
add_content_slide(
    "1.3 AI Agent生态系统",
    [
        "自主规划与执行：完成多步骤复杂任务",
        "工具调用智能化：决策准确率超90%",
        "多Agent协作：完成企业级复杂业务流程",
        "主流框架涌现：LangChain、AutoGPT、CrewAI",
        "企业级部署：安全、可控、可审计的Agent平台"
    ]
)

# 幻灯片8：章节二标题
add_section_slide("二、应用场景：从单点到全域")

# 幻灯片9：企业级应用
add_content_slide(
    "2.1 企业级应用",
    [
        "智能客服：一级解决率从60%提升至85%",
        "知识管理：智能检索问答效率提升70%",
        "代码开发：AI编程助手普及率75%（vs 2024年30%）",
        "代码生成质量：复杂业务逻辑准确率超80%",
        "全栈开发支持：需求→设计→编码→测试→部署全流程AI辅助"
    ]
)

# 幻灯片10：垂直行业应用表格
add_table_slide(
    "2.2 垂直行业应用",
    ["行业", "主要应用", "关键成果"],
    [
        ["医疗健康", "诊断辅助、药物研发", "药物研发周期缩短50%"],
        ["金融科技", "智能投顾、风险控制", "欺诈检测准确率99.5%+"],
        ["制造业", "预测性维护、智能排产", "生产效率提升15-20%"],
        ["教育", "个性化学习、虚拟教师", "自适应学习系统普及"],
        ["法律", "合同审查、案例检索", "风险识别准确率90%+"]
    ]
)

# 幻灯片11：章节三标题
add_section_slide("三、行业影响：重塑产业格局")

# 幻灯片12：就业市场变革
add_table_slide(
    "3.1 就业市场变革",
    ["影响类型", "受影响职业", "新增职业"],
    [
        ["高替代风险", "数据录入员、初级翻译", "AI训练师、提示词工程师"],
        ["中度影响", "程序员、分析师、设计师", "AI伦理专家、模型审计师"],
        ["低替代风险", "创意总监、战略顾问", "人机协作设计师"]
    ]
)

# 幻灯片13：技能需求转变
add_content_slide(
    "3.1 技能需求转变",
    [
        "AI素养：成为基础技能，类比计算机操作",
        "人机协作能力：与AI高效配合的价值凸显",
        "创新能力：AI难以替代的创造性工作更受重视",
        "情感智能：人际沟通、同理心能力更加珍贵",
        "持续学习：知识更新速度加快，终身学习成为常态"
    ]
)

# 幻灯片14：章节四标题
add_section_slide("四、监管政策：规范与发展并重")

# 幻灯片15：全球监管格局
add_table_slide(
    "4.1 全球监管格局",
    ["地区", "核心法规", "重点内容"],
    [
        ["欧盟", "AI法案全面实施", "风险分级、透明度、高额罚款"],
        ["美国", "联邦AI监管框架", "国家安全、消费者保护"],
        ["中国", "生成式AI管理办法", "数据安全、内容合规、算法备案"]
    ]
)

# 幻灯片16：核心监管议题
add_content_slide(
    "4.2 核心监管议题",
    [
        "算法透明度：高风险场景强制要求决策可追溯",
        "算法审计：第三方独立审计制度建立",
        "用户知情权：AI生成内容强制标识",
        "数据治理：训练数据版权问题法律界定",
        "安全风险：深度伪造、AI滥用、模型后门防御"
    ]
)

# 幻灯片17：章节五标题
add_section_slide("五、市场投资：理性与泡沫并存")

# 幻灯片18：投资规模
add_content_slide(
    "5.1 资本市场动态",
    [
        "全球AI投资：2026年预计达1500亿美元，年增长30%",
        "生成式AI占40%，企业AI应用占35%，基础设施占25%",
        "大模型研发投资占比30%，增长率25%",
        "AI基础设施投资占比25%，增长率40%",
        "AI Agent投资占比15%，增长率80%（最高增速）"
    ]
)

# 幻灯片19：产业链格局
add_table_slide(
    "5.2 产业链格局",
    ["层级", "主要方向", "关键玩家"],
    [
        ["上游", "算力与数据", "NVIDIA、AWS、数据服务商"],
        ["中游", "模型与平台", "OpenAI、Anthropic、Hugging Face"],
        ["下游", "应用与服务", "企业软件、消费应用、专业服务"]
    ]
)

# 幻灯片20：风险与挑战
add_content_slide(
    "5.3 风险与挑战",
    [
        "技术风险：能力天花板、幻觉问题、算力瓶颈",
        "商业风险：盈利困境、同质化竞争、客户留存",
        "宏观风险：地缘政治、监管不确定性、人才争夺",
        "成本结构变化：人力成本降20-30%，算力成本占比30%+",
        "数据价值凸显：高质量数据成为核心资产"
    ]
)

# 幻灯片21：章节六标题
add_section_slide("六、未来展望：2027-2030趋势预判")

# 幻灯片22：技术演进路线
add_table_slide(
    "6.1 技术演进路线",
    ["时间", "主要突破"],
    [
        ["2027", "多模态AI主流化、边缘AI成本降50%"],
        ["2028-2029", "具身智能商用、AI辅助科研常态化"],
        ["2030", "AGI实质进展、AI+脑机接口初见成效"]
    ]
)

# 幻灯片23：新兴应用领域
add_content_slide(
    "6.2 新兴应用领域",
    [
        "太空探索：AI辅助火星任务规划",
        "气候变化：AI优化能源系统、碳捕获技术",
        "生命科学：AI加速基因编辑、蛋白质设计",
        "教育公平：AI缩小教育差距",
        "医疗可及性：AI提升基层医疗水平"
    ]
)

# 幻灯片24：章节七标题
add_section_slide("七、结论与战略建议")

# 幻灯片25：七大核心洞察
add_key_insights_slide(
    "七大核心洞察",
    [
        "AI基础设施化：从"锦上添花"转向"必需品"",
        "多模态成熟：视觉-语言融合、视频理解、具身智能突破",
        "Agent主导：自主规划执行、工具调用智能化、多Agent协作",
        "垂直深耕：医疗、金融、制造、教育、法律等行业专属AI",
        "监管落地：欧盟AI法案实施、中国管理办法生效",
        "就业变革：新职业涌现、技能需求转变",
        "理性投资：从泡沫炒作转向价值投资"
    ]
)

# 幻灯片26：关键数据预测
add_table_slide(
    "关键数据预测",
    ["指标", "2026预测值", "对比基准"],
    [
        ["全球AI投资规模", "1500亿美元", "年增长30%"],
        ["AI编程助手普及率", "75%", "vs 2024年30%"],
        ["智能客服一级解决率", "85%", "vs 当前60%"],
        ["药物研发周期缩短", "50%", "革命性突破"],
        ["制造业生产效率提升", "15-20%", "显著提升"]
    ]
)

# 幻灯片27：战略建议 - 企业
add_content_slide(
    "战略建议 - 对企业",
    [
        "制定AI战略：将AI纳入企业核心战略",
        "投资基础设施：数据、算力、人才储备",
        "试点先行：小规模验证，快速迭代",
        "关注合规：提前布局监管合规",
        "商业模式创新：探索AI-as-a-Service、订阅制"
    ],
    is_numbered=True
)

# 幻灯片28：战略建议 - 个人
add_content_slide(
    "战略建议 - 对个人",
    [
        "提升AI素养：学习使用AI工具",
        "培养独特能力：创造力、情感智能、批判性思维",
        "保持学习：持续更新知识与技能",
        "人机协作思维：将AI视为增强而非替代",
        "拥抱变化：适应新的工作模式"
    ],
    is_numbered=True
)

# 幻灯片29：战略建议 - 政策
add_content_slide(
    "战略建议 - 对政策制定者",
    [
        "平衡创新与监管：避免过度监管抑制创新",
        "投资公共AI基础设施：降低中小企业AI门槛",
        "建立安全网：应对AI导致的就业冲击",
        "国际合作：参与全球AI治理规则制定",
        "人才培养：加强AI教育与技能培训"
    ],
    is_numbered=True
)

# 幻灯片30：关键结论
add_key_insights_slide(
    "关键结论",
    [
        "AI不再是"锦上添花"，而是"必需品"",
        "数据、算力、人才成为新时代的"石油"",
        "监管与创新将在博弈中寻求平衡",
        "人机协作是未来主流工作模式",
        "未来已来，唯变不变"
    ]
)

# 幻灯片31：结束页
add_closing_slide(
    "把握AI浪潮，立于不败之地",
    "感谢观看 | 如需详细报告请参阅Markdown版本"
)

# 保存演示文稿
output_path = "D:/first-cc/2026年AI发展趋势报告.pptx"
prs.save(output_path)
print(f"✓ PPT已成功生成：{output_path}")
print(f"✓ 共生成 {len(prs.slides)} 张幻灯片")