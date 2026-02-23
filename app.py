"""
学术报告格式调整工具
功能：支持两种生成方式：
  1. 直接上传Word文档进行格式转换
  2. 手动填写信息生成文档
模板文件：桌面上的"模板1.docx"
"""

import streamlit as st
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import io

# ══════════════════════════════════════════════════════════════════════════════
# 格式常量（基于模板1.docx）
# ══════════════════════════════════════════════════════════════════════════════

# 字体
FONT_NAME = '仿宋'

# 字号
TITLE_SIZE = Pt(15)        # 标题15pt，加粗
LABEL_SIZE = Pt(14)        # 标签14pt（主题、主讲、时间等）
CONTENT_SIZE = Pt(14)      # 正文14pt

# 行距（固定值28磅）
LINE_SPACING = Pt(28)  # 固定值28磅
FIXED_LINE_SPACING = Pt(28)  # 固定值28磅

# 首行缩进：2字符
FIRST_LINE_INDENT = Inches(0.5)

# 页边距
TOP_MARGIN = Inches(1.0)
BOTTOM_MARGIN = Inches(1.0)
LEFT_MARGIN = Inches(1.25)
RIGHT_MARGIN = Inches(1.25)

def clear_paragraph_indent(para):
    """完全清除段落的所有缩进设置"""
    # 获取段落格式元素
    pPr = para._element.get_or_add_pPr()
    
    # 清除左缩进
    ind = OxmlElement('w:ind')
    ind.set(qn('w:left'), '0')
    ind.set(qn('w:firstLine'), '0')
    ind.set(qn('w:leftChars'), '0')
    ind.set(qn('w:firstLineChars'), '0')
    
    # 移除已存在的ind元素（如果有）
    for child in pPr.findall(qn('w:ind')):
        pPr.remove(child)
    
    # 添加清除的ind元素
    pPr.append(ind)

# ══════════════════════════════════════════════════════════════════════════════
# 辅助函数
# ══════════════════════════════════════════════════════════════════════════════

def create_formatted_doc(
    report_type, speaker_name, topic, date_str, time_str,
    location, organizer, undertaker, speaker_title, speaker_intro,
    body_content=None
):
    """创建符合格式的Word文档"""
    # 创建新文档
    doc = Document()
    
    # 设置页面边距
    section = doc.sections[0]
    section.top_margin = TOP_MARGIN
    section.bottom_margin = BOTTOM_MARGIN
    section.left_margin = LEFT_MARGIN
    section.right_margin = RIGHT_MARGIN
    
    # 设置全局样式
    style = doc.styles['Normal']
    style.font.name = FONT_NAME
    style.font.size = CONTENT_SIZE
    style._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    style.paragraph_format.line_spacing_rule = None
    style.paragraph_format.line_spacing = LINE_SPACING
    # 完全清除缩进设置
    style.paragraph_format.left_indent = None
    style.paragraph_format.first_line_indent = None
    style.paragraph_format.right_indent = None
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)
    
    # ── 1. 标题 ──
    title = f"{report_type}[{speaker_name}][{topic}][{date_str}]"
    title_para = doc.add_paragraph()
    title_run = title_para.add_run(title)
    title_run.font.name = FONT_NAME
    title_run.font.size = TITLE_SIZE
    title_run.font.bold = True
    title_run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    title_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    title_para.paragraph_format.line_spacing = LINE_SPACING
    
    # ── 空行 ──
    blank_para = doc.add_paragraph()
    blank_para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    blank_para.paragraph_format.line_spacing = Pt(28)
    blank_para.paragraph_format.space_before = Pt(0)
    blank_para.paragraph_format.space_after = Pt(0)
    
    # ── 2. 主题 ──
    topic_para = doc.add_paragraph()
    topic_label = topic_para.add_run("主题：")
    topic_label.font.name = FONT_NAME
    topic_label.font.size = LABEL_SIZE
    topic_label._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    topic_content = topic_para.add_run(topic)
    topic_content.font.name = FONT_NAME
    topic_content.font.size = LABEL_SIZE
    topic_content.font.bold = True
    topic_content._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    topic_para.paragraph_format.line_spacing = LINE_SPACING
    topic_para.paragraph_format.left_indent = Pt(0)
    topic_para.paragraph_format.first_line_indent = Pt(0)
    clear_paragraph_indent(topic_para)
    
    # ── 3. 主讲 ──
    speaker_para = doc.add_paragraph()
    speaker_label = speaker_para.add_run("主讲：")
    speaker_label.font.name = FONT_NAME
    speaker_label.font.size = LABEL_SIZE
    speaker_label._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    speaker_content = speaker_para.add_run(f"{speaker_name}  {speaker_title}")
    speaker_content.font.name = FONT_NAME
    speaker_content.font.size = CONTENT_SIZE
    speaker_content._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    speaker_para.paragraph_format.line_spacing = LINE_SPACING
    speaker_para.paragraph_format.left_indent = Pt(0)
    speaker_para.paragraph_format.first_line_indent = Pt(0)
    clear_paragraph_indent(speaker_para)
    
    # ── 4. 时间 ──
    time_para = doc.add_paragraph()
    time_run = time_para.add_run(f"时间：{time_str}")
    time_run.font.name = FONT_NAME
    time_run.font.size = LABEL_SIZE
    time_run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    time_para.paragraph_format.line_spacing = LINE_SPACING
    time_para.paragraph_format.left_indent = Pt(0)
    time_para.paragraph_format.first_line_indent = Pt(0)
    clear_paragraph_indent(time_para)
    
    # ── 5. 地点 ──
    location_para = doc.add_paragraph()
    location_run = location_para.add_run(f"地点：{location}")
    location_run.font.name = FONT_NAME
    location_run.font.size = LABEL_SIZE
    location_run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    location_para.paragraph_format.line_spacing = LINE_SPACING
    location_para.paragraph_format.left_indent = Pt(0)
    location_para.paragraph_format.first_line_indent = Pt(0)
    clear_paragraph_indent(location_para)
    
    # ── 6. 主办 ──
    organizer_para = doc.add_paragraph()
    organizer_run = organizer_para.add_run(f"主办：{organizer}")
    organizer_run.font.name = FONT_NAME
    organizer_run.font.size = LABEL_SIZE
    organizer_run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    organizer_para.paragraph_format.line_spacing = LINE_SPACING
    organizer_para.paragraph_format.left_indent = Pt(0)
    organizer_para.paragraph_format.first_line_indent = Pt(0)
    clear_paragraph_indent(organizer_para)
    
    # ── 7. 承办 ──
    undertaker_para = doc.add_paragraph()
    undertaker_run = undertaker_para.add_run(f"承办：{undertaker}")
    undertaker_run.font.name = FONT_NAME
    undertaker_run.font.size = LABEL_SIZE
    undertaker_run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    undertaker_para.paragraph_format.line_spacing = LINE_SPACING
    undertaker_para.paragraph_format.left_indent = Pt(0)
    undertaker_para.paragraph_format.first_line_indent = Pt(0)
    clear_paragraph_indent(undertaker_para)
    
    # ── 空行 ──
    doc.add_paragraph()
    
    # ── 8. 主讲介绍 ──
    intro_label_para = doc.add_paragraph()
    intro_label = intro_label_para.add_run("主讲介绍：")
    intro_label.font.name = FONT_NAME
    intro_label.font.size = LABEL_SIZE
    intro_label._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    intro_label_para.paragraph_format.line_spacing = LINE_SPACING
    intro_label_para.paragraph_format.left_indent = Pt(0)
    intro_label_para.paragraph_format.first_line_indent = Pt(0)
    clear_paragraph_indent(intro_label_para)
    
    # 主讲介绍内容
    intro_content_para = doc.add_paragraph()
    intro_content = intro_content_para.add_run(speaker_intro)
    intro_content.font.name = FONT_NAME
    intro_content.font.size = CONTENT_SIZE
    intro_content._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    intro_content_para.paragraph_format.first_line_indent = FIRST_LINE_INDENT
    intro_content_para.paragraph_format.line_spacing = LINE_SPACING
    
    # ── 9. 正文内容 ──
    if body_content:
        for para in body_content:
            text = para.text.strip()
            if not text:
                continue
            if any(keyword in text for keyword in ["备注", "主题：", "主讲：", "时间：", "地点：", "主办：", "承办：", "主讲介绍："]):
                if text.startswith("备注"):
                    break
                continue
            
            new_para = doc.add_paragraph()
            for run in para.runs:
                new_run = new_para.add_run(run.text)
                new_run.font.name = FONT_NAME
                new_run.font.size = CONTENT_SIZE
                new_run.font.bold = run.font.bold
                new_run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
            new_para.paragraph_format.first_line_indent = FIRST_LINE_INDENT
            new_para.paragraph_format.line_spacing = LINE_SPACING
    
    return doc


def convert_document_format(uploaded_file):
    """仅转换文档格式（保留原内容）"""
    # 读取上传的文档
    uploaded_doc = Document(uploaded_file)
    
    # 创建新文档
    doc = Document()
    
    # 设置页面边距
    section = doc.sections[0]
    section.top_margin = TOP_MARGIN
    section.bottom_margin = BOTTOM_MARGIN
    section.left_margin = LEFT_MARGIN
    section.right_margin = RIGHT_MARGIN
    
    # 设置全局样式
    style = doc.styles['Normal']
    style.font.name = FONT_NAME
    style.font.size = CONTENT_SIZE
    style._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    style.paragraph_format.line_spacing_rule = None
    style.paragraph_format.line_spacing = LINE_SPACING
    # 完全清除缩进设置
    style.paragraph_format.left_indent = None
    style.paragraph_format.first_line_indent = None
    style.paragraph_format.right_indent = None
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)
    
    # 逐段处理，保留原内容但应用新格式
    for para in uploaded_doc.paragraphs:
        text = para.text.strip()
        if not text:
            doc.add_paragraph()
            continue
        
        new_para = doc.add_paragraph()
        
        # 判断段落类型
        is_title = text.startswith("外聘专家学术报告") or text.startswith("校内专家学术讲座")
        is_topic = text.startswith("主题：")
        is_element = any(text.startswith(keyword) for keyword in ["主讲：", "时间：", "地点：", "主办：", "承办："])
        is_intro_label = text.startswith("主讲介绍：")
        
        if is_title:
            # 标题：顶格，无缩进，居中
            new_run = new_para.add_run(text)
            new_run.font.name = FONT_NAME
            new_run.font.size = TITLE_SIZE
            new_run.font.bold = True
            new_run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
            new_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            # 清除所有缩进
            new_para.paragraph_format.left_indent = Pt(0)
            new_para.paragraph_format.first_line_indent = Pt(0)
            clear_paragraph_indent(new_para)
        elif is_topic:
            # 主题：标签不加粗，具体内容加粗
            # 提取标签和内容
            label_text = "主题："
            content_text = text[len(label_text):]
            
            # 添加标签（不加粗）
            topic_label = new_para.add_run(label_text)
            topic_label.font.name = FONT_NAME
            topic_label.font.size = LABEL_SIZE
            topic_label._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
            
            # 添加内容（加粗）
            topic_content = new_para.add_run(content_text)
            topic_content.font.name = FONT_NAME
            topic_content.font.size = LABEL_SIZE
            topic_content.font.bold = True
            topic_content._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
            
            # 清除所有缩进
            new_para.paragraph_format.left_indent = Pt(0)
            new_para.paragraph_format.first_line_indent = Pt(0)
            clear_paragraph_indent(new_para)
        elif is_element or is_intro_label:
            # 其他要素区/主讲介绍标签：顶格，无缩进，不加粗
            new_run = new_para.add_run(text)
            new_run.font.name = FONT_NAME
            new_run.font.size = LABEL_SIZE
            new_run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
            # 清除所有缩进
            new_para.paragraph_format.left_indent = Pt(0)
            new_para.paragraph_format.first_line_indent = Pt(0)
            clear_paragraph_indent(new_para)
        else:
            # 正文段落
            for run in para.runs:
                new_run = new_para.add_run(run.text)
                new_run.font.name = FONT_NAME
                new_run.font.size = CONTENT_SIZE
                new_run.font.bold = run.font.bold
                new_run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
            # 先清除所有缩进（确保原始文档的特殊格式被清除）
            new_para.paragraph_format.left_indent = Pt(0)
            new_para.paragraph_format.first_line_indent = Pt(0)
            clear_paragraph_indent(new_para)
            # 再设置首行缩进2字符
            new_para.paragraph_format.first_line_indent = FIRST_LINE_INDENT
        
        new_para.paragraph_format.line_spacing = LINE_SPACING
    
    return doc


# ══════════════════════════════════════════════════════════════════════════════
# 页面配置
# ══════════════════════════════════════════════════════════════════════════════

st.set_page_config(
    page_title="学术报告格式调整工具",
    page_icon="📄",
    layout="centered"
)

st.title("📄 学术报告格式调整工具")
st.markdown("---")

# ══════════════════════════════════════════════════════════════════════════════
# 选择生成方式
# ══════════════════════════════════════════════════════════════════════════════

st.subheader("📋 选择生成方式")
generation_mode = st.radio(
    "请选择：",
    ["方式一：上传Word文档直接转换格式", "方式二：手动填写信息生成文档"],
    horizontal=True
)

# ══════════════════════════════════════════════════════════════════════════════
# 方式一：上传文档直接转换格式
# ══════════════════════════════════════════════════════════════════════════════

if generation_mode == "方式一：上传Word文档直接转换格式":
    st.markdown("### 📤 上传文档直接转换")
    st.info("上传Word文档，将自动保留原内容并转换为模板格式（仿宋、14pt、行距1.3倍）")
    
    # 显示参考模板
    st.markdown("### 📄 参考模板")
    with st.expander("点击查看参考模板格式"):
        st.markdown("""
        **word模板内容：**
        
        ```
        外聘专家学术报告[魏宇][我国碳中和债券对的分散化效应：基于最小连通性投资组合的方法][3-26]
        
        主题：我国碳中和债券对的分散化效应：基于最小连通性投资组合的方法
        主讲：魏宇  教授
        时间：2024-3-26  15：00-17:00
        地点：朝阳楼102教室
        主办：社科处
        承办：商学院
        
        主讲介绍：
        魏宇，博士，教授（二级），博士生导师，云南财经大学首席教授，国家级人才计划领军人才、百千万人才工程国家级人选、国家有突出贡献中青年专家、全国文化名家暨四个一批人才（理论界）、爱思唯尔2020、2021、2022年中国高被引学者、入选2020、2021、2022年斯坦福大学全球前2%顶尖科学家榜单、国际知名学术平台Research.com发布的社会科学与人文学领域2023年度全球顶尖科学家榜单、全球学者库网站公布的全球顶尖前10万科学家排名榜单、享受国务院政府特殊津贴专家、教育部新世纪优秀人才支持计划入选者、霍英东教育基金会高等院校青年教师奖获得者。
        主要研究领域为金融工程、风险管理和能源金融，研究兴趣聚焦于非有效市场环境下的能源和金融市场收益和波动率预测、风险测度、跨市场风险传染刻画以及基于以上结论的衍生产品定价、避险策略设计和投资组合优化等问题。在Journal of Banking & Finance、Journal of Empirical Finance等学术期刊上发表论文多篇。先后有20余篇论文入选ESI热点或高被引论文。
        ```
        
        **格式要求：**
        1. 字体：仿宋，大小14pt，行距1.3倍
        2. 标题开头写明"外聘专家学术报告"或"校内专家学术讲座"
        3. 主题的具体内容加粗
        4. 主讲人写明职称或职务
        5. 时间写法：2024-3-26  15：00-17:00
        6. 主办写社科处
        7. 主讲介绍的具体内容另起一行，空两格开始写
        """)
    
    uploaded_file = st.file_uploader(
        "上传Word文档",
        type=["docx"],
        help="上传要转换格式的Word文档"
    )
    
    if st.button("🎯 开始转换", type="primary", use_container_width=True):
        if not uploaded_file:
            st.error("❌ 请先上传Word文档！")
        else:
            try:
                doc = convert_document_format(uploaded_file)
                
                # 保存
                buffer = io.BytesIO()
                doc.save(buffer)
                buffer.seek(0)
                
                # 解析文件名：外聘专家学术报告[主讲][主题][月日]
                original_name = uploaded_file.name
                # 去掉.docx后缀
                if original_name.endswith('.docx'):
                    original_name = original_name[:-5]
                
                # 使用原文件名作为生成的文件名
                new_file_name = original_name + ".docx"
                
                st.success("✅ 格式转换成功！")
                st.download_button(
                    label="⬇ 下载转换后的文档",
                    data=buffer,
                    file_name=new_file_name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    use_container_width=True
                )
            except Exception as e:
                st.error(f"❌ 转换失败：{str(e)}")

# ══════════════════════════════════════════════════════════════════════════════
# 方式二：手动填写信息生成文档
# ══════════════════════════════════════════════════════════════════════════════

else:
    st.markdown("### 📝 手动填写信息")
    st.info("填写报告信息，上传正文文档（可选），生成符合模板格式的文档")
    
    # 报告信息表单
    col1, col2 = st.columns(2)
    with col1:
        report_type = st.selectbox(
            "报告类型",
            ["外聘专家学术报告", "校内专家学术讲座"],
            help="选择报告类型"
        )
        speaker_name = st.text_input("主讲人姓名", "", help="填写主讲人姓名")
        topic = st.text_input("报告主题", "", help="填写报告主题")
        
    with col2:
        # 日期选择
        col_date1, col_date2 = st.columns(2)
        with col_date1:
            year = st.selectbox("年份", list(range(2020, 2031)), index=4, help="选择年份")
            month = st.selectbox("月份", list(range(1, 13)), index=5, help="选择月份")
        with col_date2:
            day = st.selectbox("日期", list(range(1, 32)), index=6, help="选择日期")
        # 时间选择
        col_time1, col_time2 = st.columns(2)
        with col_time1:
            start_hour = st.selectbox("开始小时", list(range(24)), index=14, help="开始小时")
            start_minute = st.selectbox("开始分钟", [0, 15, 30, 45], index=0, help="开始分钟")
        with col_time2:
            end_hour = st.selectbox("结束小时", list(range(24)), index=16, help="结束小时")
            end_minute = st.selectbox("结束分钟", [0, 15, 30, 45], index=2, help="结束分钟")
        
        date_str = f"{year}-{month}-{day}"
        start_time = f"{start_hour}:{start_minute:02d}"
        end_time = f"{end_hour}:{end_minute:02d}"
        time_str = f"{date_str} {start_time}-{end_time}"
        
        location = st.text_input("地点", "", help="填写地点")

    col3, col4 = st.columns(2)
    with col3:
        organizer = st.text_input("主办单位", "社科处", help="固定为社科处")
        undertaker = st.text_input("承办单位", "法学院", help="填写承办单位")

    with col4:
        speaker_title = st.text_input("主讲人职称", "", help="如：教授、副教授等")

    speaker_intro = st.text_area(
        "主讲介绍",
        value="",
        height=3,
        help="填写主讲人简介，另起一行，空两格开始写"
    )

    # 正文文档（可选）
    st.markdown("---")
    st.subheader("📄 主讲介绍word方式上传（可选）")
    body_file = st.file_uploader(
        "上传正文文档（可选）",
        type=["docx"],
        help="上传包含正文内容的Word文档，如不需要可留空"
    )

    # ══════════════════════════════════════════════════════════════════════════════
    # 生成文档
    # ══════════════════════════════════════════════════════════════════════════════

    if st.button("🎯 生成文档", type="primary", use_container_width=True):
        # 验证所有必填字段
        if not speaker_name or not topic or not location or not organizer or not undertaker or not speaker_title or not speaker_intro:
            st.error("❌ 请填写所有必填字段！")
        else:
            try:
                body_content = None
                if body_file:
                    body_doc = Document(body_file)
                    body_content = body_doc.paragraphs
                
                doc = create_formatted_doc(
                    report_type=report_type,
                    speaker_name=speaker_name,
                    topic=topic,
                    date_str=date_str,
                    time_str=time_str,
                    location=location,
                    organizer=organizer,
                    undertaker=undertaker,
                    speaker_title=speaker_title,
                    speaker_intro=speaker_intro,
                    body_content=body_content
                )
                
                # 保存
                buffer = io.BytesIO()
                doc.save(buffer)
                buffer.seek(0)
                
                st.success("✅ 文档生成成功！")
                # 文件名格式：外聘专家学术报告[姓名][主题][月日]
                month_day = f"{month}-{day}"
                st.download_button(
                    label="⬇ 下载文档",
                    data=buffer,
                    file_name=f"外聘专家学术报告[{speaker_name}][{topic}][{month_day}].docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    use_container_width=True
                )
            except Exception as e:
                st.error(f"❌ 生成失败：{str(e)}")

# ══════════════════════════════════════════════════════════════════════════════
# 底部说明
# ══════════════════════════════════════════════════════════════════════════════

st.markdown("---")
st.caption("📌 格式说明：")
st.caption("• 字体：仿宋")
st.caption("• 标题：15pt加粗，居中")
st.caption("• 正文：14pt，行距1.3倍，首行缩进2字符")
st.caption("• 页边距：上1.0英寸，下1.0英寸，左1.25英寸，右1.25英寸")
