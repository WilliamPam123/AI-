"""
AI+硬件协同设计愿景自动化简报生成器
"""

import os
import json
import PyPDF2
from openai import OpenAI
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor


from config import config


def read_pdf(pdf_path):
    """读取PDF文件，返回全部文本内容"""
    text = ""
    try:
        with open(pdf_path, 'rb') as file:
            pdf_reader = PyPDF2.PdfReader(file)
            num_pages = len(pdf_reader.pages)
            print(f"   PDF总页数: {num_pages}")
            
            for page_num in range(num_pages):
                page = pdf_reader.pages[page_num]
                page_text = page.extract_text()
                text += page_text + "\n"
                
                if (page_num + 1) % 10 == 0:
                    print(f"   已读取 {page_num + 1}/{num_pages} 页")
                    
    except FileNotFoundError:
        print(f"❌ 错误：找不到文件 {pdf_path}")
        return None
    except Exception as e:
        print(f"❌ 读取PDF时出错：{e}")
        return None
    
    print(f"   总字符数: {len(text)}")
    return text


def chunk_text(text, chunk_size=1500, overlap=200):
    """将长文本切分成小块"""
    if not text:
        return []
    
    paragraphs = text.split('\n')
    chunks = []
    current_chunk = ""
    
    for para in paragraphs:
        if len(para) > chunk_size:
            if current_chunk:
                chunks.append(current_chunk)
                current_chunk = ""
            for i in range(0, len(para), chunk_size - overlap):
                chunk_piece = para[i:i + chunk_size]
                if chunk_piece:
                    chunks.append(chunk_piece)
            continue
        
        if len(current_chunk) + len(para) + 1 > chunk_size:
            if current_chunk:
                chunks.append(current_chunk)
                if overlap > 0 and len(current_chunk) > overlap:
                    current_chunk = current_chunk[-overlap:] + "\n" + para
                else:
                    current_chunk = para
            else:
                current_chunk = para
        else:
            if current_chunk:
                current_chunk += "\n" + para
            else:
                current_chunk = para
    
    if current_chunk:
        chunks.append(current_chunk)
    
    print(f"   切分完成，共 {len(chunks)} 个文本块")
    return chunks


def call_llm_extract(chunks, api_key):
    """
    调用千问 LLM 从文本块中提取关键信息和排版建议
    """
    context = "\n".join(chunks[:8])
    
    system_prompt = """你是一位资深的技术分析师和PPT设计师，擅长从学术论文中提取关键信息。
请严格按照 JSON 格式输出，不要输出任何其他解释文字。"""

    user_prompt = f"""
请从以下论文内容中提取信息：

1. "1000倍效率提升"的定义：论文中提到的 Intelligence per Joule 具体是指什么？
   请用一段中文概括，2-3句话。

2. 三大抽象层级：论文第2.2节提到的三个层级（Hardware、Algorithm、Application）
   - 每个层级的名称
   - 每个层级的关键特征（用1-2句话概括，要详细有料）

3. 技术趋势时间轴：
   - 近期（2-5年）：列出关键技术趋势名称和简要说明（4-5个）
   - 远期（6-10年）：列出关键技术趋势名称和简要说明（4-5个）

论文内容：
{context}

输出格式（必须是严格的 JSON）：
{{
    "core_definition": "这里写1000倍效率提升的定义原文或总结",
    "three_levels": [
        {{"level": "Hardware", "features": "详细的关键特征描述，50-100字"}},
        {{"level": "Algorithm", "features": "详细的关键特征描述，50-100字"}},
        {{"level": "Application", "features": "详细的关键特征描述，50-100字"}}
    ],
    "timeline": {{
        "near_term": [{{"name": "技术1", "desc": "简要说明"}}, {{"name": "技术2", "desc": "简要说明"}}],
        "long_term": [{{"name": "技术1", "desc": "简要说明"}}, {{"name": "技术2", "desc": "简要说明"}}]
    }}
}}
"""
    
    client = OpenAI(
        api_key=api_key,
        base_url="https://dashscope.aliyuncs.com/compatible-mode/v1"
    )
    
    response = client.chat.completions.create(
        model="qwen-turbo",
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt}
        ],
        temperature=0.3,
        response_format={"type": "json_object"}
    )
    
    result_text = response.choices[0].message.content
    result = json.loads(result_text)
    
    return result


def hex_to_rgb(hex_color):
    """将十六进制颜色转换为 RGBColor 对象"""
    hex_color = hex_color.lstrip('#')
    return RGBColor(int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16))


def add_decorations(slide, prs, primary_color):
    """
    添加科技感装饰元素（线条、圆点、几何图形）
    """
    # 左上角装饰圆点组
    for i in range(3):
        dot = slide.shapes.add_shape(9, Inches(0.2 + i * 0.15), Inches(0.2), Inches(0.08), Inches(0.08))
        dot.fill.solid()
        dot.fill.fore_color.rgb = primary_color
        dot.line.fill.background()
        dot.fill.transparency = 0.3 + i * 0.2
    
    # 右下角装饰线条
    line1 = slide.shapes.add_shape(1, prs.slide_width - Inches(1.5), prs.slide_height - Inches(0.8), Inches(1.2), Inches(0.02))
    line1.fill.solid()
    line1.fill.fore_color.rgb = primary_color
    line1.line.fill.background()
    line1.fill.transparency = 0.5
    
    line2 = slide.shapes.add_shape(1, prs.slide_width - Inches(1.2), prs.slide_height - Inches(1.1), Inches(0.9), Inches(0.02))
    line2.fill.solid()
    line2.fill.fore_color.rgb = primary_color
    line2.line.fill.background()
    line2.fill.transparency = 0.3
    
    # 右下角圆点
    dot = slide.shapes.add_shape(9, prs.slide_width - Inches(0.4), prs.slide_height - Inches(0.4), Inches(0.12), Inches(0.12))
    dot.fill.solid()
    dot.fill.fore_color.rgb = primary_color
    dot.line.fill.background()


def add_grid_background(slide, prs):
    """
    添加极浅的网格背景（科技感）
    """
    grid_color = RGBColor(220, 230, 245)
    
    # 垂直线
    for x in range(0, int(prs.slide_width.inches) * 2):
        line = slide.shapes.add_shape(1, Inches(x * 0.5), 0, Inches(0.01), prs.slide_height)
        line.fill.solid()
        line.fill.fore_color.rgb = grid_color
        line.line.fill.background()
        line.fill.transparency = 0.7
    
    # 水平线
    for y in range(0, int(prs.slide_height.inches) * 2):
        line = slide.shapes.add_shape(1, 0, Inches(y * 0.5), prs.slide_width, Inches(0.01))
        line.fill.solid()
        line.fill.fore_color.rgb = grid_color
        line.line.fill.background()
        line.fill.transparency = 0.7


def create_ppt(data, output_path="output/briefing.pptx"):
    """
    根据提取的数据生成极简科技风 PPT
    """
    print("\n[模块3] 正在生成精美 PPT...")
    
    prs = Presentation()
    
    # 定义配色
    primary = hex_to_rgb('#1A73E8')      # 科技蓝
    secondary = hex_to_rgb('#5C9EFF')    # 浅蓝
    accent = hex_to_rgb('#00B4D8')       # 青绿
    light_bg = hex_to_rgb('#F8FAFE')     # 极浅灰蓝
    
    title_size = 36
    body_size = 13
    
    # ========== 第1页：封面页 ==========
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    # 纯白背景
    bg = slide.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(255, 255, 255)
    bg.line.fill.background()
    
    # 添加装饰
    add_decorations(slide, prs, primary)
    
    # 顶部装饰条
    top_bar = slide.shapes.add_shape(1, 0, 0, prs.slide_width, Inches(0.08))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = primary
    top_bar.line.fill.background()
    
    # 大标题
    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(2), Inches(8.4), Inches(1.2))
    title_frame = title_box.text_frame
    title_frame.text = "AI+HW 2035"
    title_frame.paragraphs[0].font.size = Pt(56)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = primary
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # 副标题
    subtitle_box = slide.shapes.add_textbox(Inches(0.8), Inches(3.3), Inches(8.4), Inches(0.6))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "Shaping the Next Decade of AI+Hardware Co-Design"
    subtitle_frame.paragraphs[0].font.size = Pt(16)
    subtitle_frame.paragraphs[0].font.color.rgb = RGBColor(100, 110, 130)
    subtitle_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # 核心愿景区域（白色卡片 + 左侧色条）
    card = slide.shapes.add_shape(1, Inches(1.5), Inches(4.2), Inches(7), Inches(1.6))
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(255, 255, 255)
    card.line.color.rgb = RGBColor(230, 235, 245)
    card.line.width = Pt(1)
    
    # 左侧色条
    color_bar = slide.shapes.add_shape(1, Inches(1.5), Inches(4.2), Inches(0.08), Inches(1.6))
    color_bar.fill.solid()
    color_bar.fill.fore_color.rgb = primary
    color_bar.line.fill.background()
    
    # 愿景文本
    vision_text = slide.shapes.add_textbox(Inches(1.9), Inches(4.4), Inches(6.3), Inches(1.2))
    vision_frame = vision_text.text_frame
    vision_frame.word_wrap = True
    vision_frame.text = "⚡ 核心愿景 · 1000× 效率提升\n\n"
    vision_frame.text += data['core_definition']
    for i, para in enumerate(vision_frame.paragraphs):
        para.font.size = Pt(body_size + 1)
        para.font.color.rgb = RGBColor(60, 70, 90)
        if i == 0:
            para.font.bold = True
            para.font.color.rgb = primary
    
    # ========== 第2页：三大层级 ==========
    slide = prs.slides.add_slide(slide_layout)
    
    bg = slide.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(255, 255, 255)
    bg.line.fill.background()
    
    add_decorations(slide, prs, primary)
    
    # 顶部装饰条
    top_bar = slide.shapes.add_shape(1, 0, 0, prs.slide_width, Inches(0.05))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = primary
    top_bar.line.fill.background()
    
    # 标题
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "三大抽象层级协同设计"
    title_frame.paragraphs[0].font.size = Pt(title_size)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = primary
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # 三个卡片（轻量化设计）
    card_width = Inches(2.9)
    card_height = Inches(3.8)
    start_x = Inches(0.4)
    y_pos = Inches(1.3)
    gap = Inches(0.15)
    
    colors = [primary, hex_to_rgb('#2D8CFF'), hex_to_rgb('#5C9EFF')]
    
    for i, level_info in enumerate(data['three_levels']):
        x_pos = start_x + i * (card_width + gap)
        
        # 卡片背景（白色带浅边框）
        card = slide.shapes.add_shape(1, x_pos, y_pos, card_width, card_height)
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(255, 255, 255)
        card.line.color.rgb = RGBColor(220, 228, 240)
        card.line.width = Pt(1)
        
        # 顶部色块
        top_color = slide.shapes.add_shape(1, x_pos, y_pos, card_width, Inches(0.12))
        top_color.fill.solid()
        top_color.fill.fore_color.rgb = colors[i % len(colors)]
        top_color.line.fill.background()
        
        # 层级标题
        level_title = slide.shapes.add_textbox(x_pos + Inches(0.15), y_pos + Inches(0.3), card_width - Inches(0.3), Inches(0.5))
        level_frame = level_title.text_frame
        level_frame.text = level_info['level']
        level_frame.paragraphs[0].font.size = Pt(20)
        level_frame.paragraphs[0].font.bold = True
        level_frame.paragraphs[0].font.color.rgb = primary
        level_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        
        # 特征描述
        desc_box = slide.shapes.add_textbox(x_pos + Inches(0.15), y_pos + Inches(0.9), card_width - Inches(0.3), Inches(2.7))
        desc_frame = desc_box.text_frame
        desc_frame.word_wrap = True
        desc_frame.text = level_info['features']
        for para in desc_frame.paragraphs:
            para.font.size = Pt(body_size)
            para.font.color.rgb = RGBColor(80, 90, 110)
            para.space_before = Pt(6)
    
    # ========== 第3页：时间轴 ==========
    slide = prs.slides.add_slide(slide_layout)
    
    bg = slide.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(255, 255, 255)
    bg.line.fill.background()
    
    add_decorations(slide, prs, primary)
    
    top_bar = slide.shapes.add_shape(1, 0, 0, prs.slide_width, Inches(0.05))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = primary
    top_bar.line.fill.background()
    
    # 标题
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "技术发展时间轴"
    title_frame.paragraphs[0].font.size = Pt(title_size)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = primary
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # 时间轴主线
    line = slide.shapes.add_shape(1, Inches(1.2), Inches(2.3), Inches(7.6), Inches(0.02))
    line.fill.solid()
    line.fill.fore_color.rgb = primary
    line.line.fill.background()
    
    # 近期标题
    left_title = slide.shapes.add_textbox(Inches(0.8), Inches(1), Inches(3.5), Inches(0.45))
    left_title_frame = left_title.text_frame
    left_title_frame.text = "📌 近期 (2-5年)"
    left_title_frame.paragraphs[0].font.size = Pt(16)
    left_title_frame.paragraphs[0].font.bold = True
    left_title_frame.paragraphs[0].font.color.rgb = primary
    
    # 远期标题
    right_title = slide.shapes.add_textbox(Inches(5.7), Inches(1), Inches(3.5), Inches(0.45))
    right_title_frame = right_title.text_frame
    right_title_frame.text = "🚀 远期 (6-10年)"
    right_title_frame.paragraphs[0].font.size = Pt(16)
    right_title_frame.paragraphs[0].font.bold = True
    right_title_frame.paragraphs[0].font.color.rgb = primary
    
    # 时间轴节点（近期）
    for i in range(len(data['timeline']['near_term'])):
        dot = slide.shapes.add_shape(9, Inches(1.6 + i * 1.4), Inches(2.25), Inches(0.1), Inches(0.1))
        dot.fill.solid()
        dot.fill.fore_color.rgb = secondary
        dot.line.fill.background()
    
    # 时间轴节点（远期）
    for i in range(len(data['timeline']['long_term'])):
        dot = slide.shapes.add_shape(9, Inches(4.4 + i * 1.4), Inches(2.25), Inches(0.1), Inches(0.1))
        dot.fill.solid()
        dot.fill.fore_color.rgb = secondary
        dot.line.fill.background()
    
    # 近期内容
    left_content = slide.shapes.add_textbox(Inches(0.8), Inches(2.7), Inches(4), Inches(3))
    left_content_frame = left_content.text_frame
    left_content_frame.word_wrap = True
    
    for tech in data['timeline']['near_term']:
        left_content_frame.text += f"• {tech['name']}\n"
        left_content_frame.text += f"  {tech['desc']}\n\n"
    
    for para in left_content_frame.paragraphs:
        para.font.size = Pt(body_size)
        para.font.color.rgb = RGBColor(70, 80, 100)
    
    # 远期内容
    right_content = slide.shapes.add_textbox(Inches(5.2), Inches(2.7), Inches(4), Inches(3))
    right_content_frame = right_content.text_frame
    right_content_frame.word_wrap = True
    
    for tech in data['timeline']['long_term']:
        right_content_frame.text += f"• {tech['name']}\n"
        right_content_frame.text += f"  {tech['desc']}\n\n"
    
    for para in right_content_frame.paragraphs:
        para.font.size = Pt(body_size)
        para.font.color.rgb = RGBColor(70, 80, 100)
    
    # 中心箭头
    arrow = slide.shapes.add_shape(1, Inches(4.55), Inches(3.6), Inches(0.9), Inches(0.06))
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = hex_to_rgb('#00B4D8')
    arrow.line.fill.background()
    
    # 保存 PPT
    prs.save(output_path)
    print(f"   ✅ 精美 PPT 已保存到 {output_path}")
    return output_path


def main():
    """主函数"""
    print("=== AI+硬件简报生成器启动 ===")
    
    pdf_path = "data/AI_HW_2035.pdf"
    api_key = config.DASHSCOPE_API_KEY
    
    if not api_key or api_key == "sk-你的千问真实密钥":
        print("❌ 错误：请先在 config/config.py 中配置真实的千问 API Key")
        return
    
    # 模块1
    print("\n[模块1] 正在读取PDF...")
    full_text = read_pdf(pdf_path)
    if full_text is None:
        return
    
    print("\n[模块1] 正在切分文本...")
    chunks = chunk_text(full_text)
    print("\n✅ 模块1完成")
    
    # 模块2
    print("\n[模块2] 正在调用千问 LLM 提取信息...")
    print("   ⏳ 可能需要20-40秒...")
    
    try:
        extracted_data = call_llm_extract(chunks, api_key)
        print("   ✅ 信息提取成功")
        print(f"\n   📌 1000倍定义: {extracted_data['core_definition'][:80]}...")
        
        os.makedirs("output", exist_ok=True)
        with open("output/extracted_data.json", "w", encoding="utf-8") as f:
            json.dump(extracted_data, f, ensure_ascii=False, indent=2)
            
    except Exception as e:
        print(f"❌ 模块2失败：{e}")
        return
    
    # 模块3
    ppt_path = create_ppt(extracted_data, "output/briefing.pptx")
    
    print(f"\n🎉 全部完成！")
    print(f"   简报文件: {ppt_path}")


if __name__ == "__main__":
    main()