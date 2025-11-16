from pptx import Presentation
from pptx.util import Inches, Pt
from PIL import Image
import os
import io
import tempfile


class PPTProcessor:
    """PPT 处理核心类"""
    
    def __init__(self, template_folder):
        """
        初始化 PPT 处理器
        :param template_folder: 模板文件夹路径
        """
        self.template_folder = template_folder
        self.templates = self._load_templates()
    
    def _load_templates(self):
        """
        加载模板文件
        支持两种方式：
        1. 单个完整模板文件（推荐）- MAI PPT Template 2025.pptx
        2. 多个独立模板文件（备用）
        """
        templates = {}
        
        # 方式1: 检查是否有完整模板文件
        full_template_path = os.path.join(self.template_folder, 'MAI PPT Template 2025.pptx')
        
        # 如果主模板不存在，尝试备用名称
        if not os.path.exists(full_template_path):
            full_template_path = os.path.join(self.template_folder, 'Stylized Slide Examples.pptx')
        
        if os.path.exists(full_template_path):
            try:
                full_template = Presentation(full_template_path)
                self.full_template_prs = full_template
                self.full_template_path = full_template_path
                
                # 定义每种类型在完整模板中的页码范围（索引从0开始）
                self.template_slide_mapping = {
                    'Title': list(range(0, 8)),                    # 第1-8页
                    'Agenda/Chapter': list(range(8, 11)),          # 第9-11页
                    'Content (Imagery)': list(range(11, 17)),      # 第12-17页
                    'Content (No Imagery)': list(range(17, 30)),   # 第18-30页
                    'Data/Highlight': list(range(30, 39)),         # 第31-39页
                    'Product Feature': list(range(39, 49)),        # 第40-49页
                    'Break Page': list(range(49, 55)),             # 第50-55页
                    'Stylized Slide': list(range(55, 66)),         # 第56-66页
                    'Ending': list(range(66, 68))                  # 第67-68页
                }
                
                print(f"✓ 加载完整模板文件: {os.path.basename(full_template_path)} ({len(full_template.slides)} 页)")
                print(f"  - Title: {len(self.template_slide_mapping['Title'])} 个模板")
                print(f"  - Agenda/Chapter: {len(self.template_slide_mapping['Agenda/Chapter'])} 个模板")
                print(f"  - Content (Imagery): {len(self.template_slide_mapping['Content (Imagery)'])} 个模板")
                print(f"  - Content (No Imagery): {len(self.template_slide_mapping['Content (No Imagery)'])} 个模板")
                print(f"  - Data/Highlight: {len(self.template_slide_mapping['Data/Highlight'])} 个模板")
                print(f"  - Product Feature: {len(self.template_slide_mapping['Product Feature'])} 个模板")
                print(f"  - Break Page: {len(self.template_slide_mapping['Break Page'])} 个模板")
                print(f"  - Ending: {len(self.template_slide_mapping['Ending'])} 个模板")
                
                # 为兼容性，仍然返回一个虚拟的 templates 字典
                for type_name in self.template_slide_mapping.keys():
                    templates[type_name] = full_template
                
                return templates
                
            except Exception as e:
                print(f"✗ 加载完整模板失败: {e}")
        
        # 方式2: 加载独立模板文件（备用）
        template_mapping = {
            'Title.pptx': 'Title',
            'Agenda:Chapter.pptx': 'Agenda/Chapter',
            'Content(imagery).pptx': 'Content (Imagery)',
            'Content(no imagery).pptx': 'Content (No Imagery)',
            'Data:Highlight.pptx': 'Data/Highlight',
            'Product Feature.pptx': 'Product Feature',
            'Break Pages.pptx': 'Break Page',
            'Stylized Slide.pptx': 'Stylized Slide',
            'Ending.pptx': 'Ending'
        }
        
        self.full_template_prs = None
        self.full_template_path = None
        
        for filename, type_name in template_mapping.items():
            file_path = os.path.join(self.template_folder, filename)
            if os.path.exists(file_path):
                try:
                    templates[type_name] = Presentation(file_path)
                    print(f"✓ 加载独立模板: {type_name}")
                except Exception as e:
                    print(f"✗ 加载模板失败 {type_name}: {e}")
        
        return templates
    
    def get_available_types(self):
        """获取所有可用的模板类型"""
        return list(self.templates.keys())
    
    def extract_slide_info(self, ppt_path):
        """
        提取 PPT 中每页的基本信息
        :param ppt_path: PPT 文件路径
        :return: 幻灯片信息列表
        """
        prs = Presentation(ppt_path)
        slides_info = []
        
        for idx, slide in enumerate(prs.slides):
            # 提取文本
            texts = []
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    texts.append(shape.text.strip())
            
            # 统计图片数量
            image_count = sum(1 for shape in slide.shapes if shape.shape_type == 13)  # 13 = PICTURE
            
            # 统计文本框数量
            textbox_count = sum(1 for shape in slide.shapes if hasattr(shape, "text"))
            
            # 将所有文本用换行分隔，保留更多内容
            text_preview = '\n'.join(texts) if texts else '(无文本内容)'
            if len(text_preview) > 500:
                text_preview = text_preview[:500] + '...'
            
            slides_info.append({
                'index': idx,
                'text_preview': text_preview,
                'image_count': image_count,
                'textbox_count': textbox_count
            })
        
        return slides_info
    
    def generate_slide_preview(self, ppt_path, slide_index):
        """
        使用 PowerPoint 导出幻灯片为图片（保留完整样式）
        :param ppt_path: PPT 文件路径
        :param slide_index: 幻灯片索引
        :return: 预览图路径
        """
        import subprocess
        from PIL import ImageDraw, ImageFont
        
        temp_dir = tempfile.gettempdir()
        preview_dir = os.path.join(temp_dir, f"ppt_preview_{os.path.basename(ppt_path)}")
        os.makedirs(preview_dir, exist_ok=True)
        
        preview_path = os.path.join(preview_dir, f"slide_{slide_index}.png")
        
        # 如果预览图已存在，直接返回
        if os.path.exists(preview_path):
            return preview_path
        
        # 方法1: 使用 PowerPoint (macOS) 通过 AppleScript 导出
        try:
            abs_ppt_path = os.path.abspath(ppt_path)
            abs_preview_path = os.path.abspath(preview_path)
            
            applescript = f'''
            tell application "Microsoft PowerPoint"
                set thePresentation to open POSIX file "{abs_ppt_path}"
                set theSlide to slide {slide_index + 1} of thePresentation
                save theSlide in POSIX file "{abs_preview_path}" as save as PNG
                close thePresentation saving no
            end tell
            '''
            
            result = subprocess.run(
                ['osascript', '-e', applescript],
                capture_output=True,
                text=True,
                timeout=30
            )
            
            if result.returncode == 0 and os.path.exists(preview_path):
                print(f"✓ 使用 PowerPoint 生成预览: slide {slide_index}")
                return preview_path
            else:
                print(f"PowerPoint 导出失败: {result.stderr}")
        except Exception as e:
            print(f"PowerPoint 方法失败: {e}")
        
        # 方法2: 如果 PowerPoint 不可用，生成简化预览
        print(f"使用简化预览方法: slide {slide_index}")
        prs = Presentation(ppt_path)
        slide = prs.slides[slide_index]
        
        # 创建白色背景的画布
        # 获取 PPT 的实际尺寸
        prs_width = prs.slide_width
        prs_height = prs.slide_height
        
        # 转换为像素 (1 inch = 914400 EMUs, 1 inch = 96 pixels)
        width = int(prs_width / 914400 * 96)
        height = int(prs_height / 914400 * 96)
        
        # 限制最大尺寸
        max_width = 960
        if width > max_width:
            height = int(height * max_width / width)
            width = max_width
        
        img = Image.new('RGB', (width, height), color=(255, 255, 255))
        draw = ImageDraw.Draw(img)
        
        # 尝试提取并绘制幻灯片中的所有元素
        try:
            # 准备字体
            try:
                font_title = ImageFont.truetype("/System/Library/Fonts/PingFang.ttc", 36)
                font_text = ImageFont.truetype("/System/Library/Fonts/PingFang.ttc", 24)
                font_small = ImageFont.truetype("/System/Library/Fonts/PingFang.ttc", 18)
            except:
                font_title = ImageFont.load_default()
                font_text = ImageFont.load_default()
                font_small = ImageFont.load_default()
            
            # 1. 提取并放置图片
            for shape in slide.shapes:
                if shape.shape_type == 13:  # PICTURE
                    try:
                        # 提取图片
                        image = shape.image
                        image_bytes = image.blob
                        img_stream = io.BytesIO(image_bytes)
                        pic = Image.open(img_stream)
                        
                        # 修正坐标计算
                        left = int(shape.left / prs_width * width)
                        top = int(shape.top / prs_height * height)
                        pic_width = int(shape.width / prs_width * width)
                        pic_height = int(shape.height / prs_height * height)
                        
                        # 调整图片大小并粘贴
                        pic = pic.resize((pic_width, pic_height), Image.LANCZOS)
                        img.paste(pic, (left, top))
                    except Exception as e:
                        print(f"图片提取失败: {e}")
            
            # 2. 绘制文本框
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    try:
                        # 修正坐标计算
                        left = int(shape.left / prs_width * width)
                        top = int(shape.top / prs_height * height)
                        
                        # 判断是否为标题（通常位置靠上）
                        is_title = top < height * 0.3
                        font = font_title if is_title else font_text
                        
                        # 绘制文本
                        text = shape.text.strip()
                        lines = text.split('\n')
                        line_height = 45 if is_title else 35
                        
                        for i, line in enumerate(lines[:8]):  # 最多8行
                            if left >= 0 and top >= 0:  # 确保坐标有效
                                draw.text((left + 5, top + 5 + i * line_height), 
                                        line[:80],  # 显示更多字符
                                        fill=(30, 30, 30), 
                                        font=font)
                    except Exception as e:
                        print(f"文本绘制失败: {e}")
            
        except Exception as e:
            print(f"绘制预览出错: {e}")
        
        # 添加底部提示
        draw.text((10, height - 30), "📌 简化预览 - 美化后将保留完整原始样式", 
                 fill=(100, 100, 100), font=font_small)
        
        img.save(preview_path)
        return preview_path
    
    def beautify_ppt(self, input_path, output_path, slide_types):
        """
        美化 PPT - 使用完整模板文件，为每页用户内容复制对应的模板页
        :param input_path: 输入 PPT 路径
        :param output_path: 输出 PPT 路径
        :param slide_types: 每页的类型标注 [{"index": 0, "type": "Title"}, ...]
        """
        import random
        
        # 加载原始 PPT
        original_prs = Presentation(input_path)
        
        # 创建类型映射表
        type_map = {item['index']: item['type'] for item in slide_types}
        
        # 使用完整模板文件
        if self.full_template_prs and self.full_template_path:
            print("使用完整模板文件进行美化")
            
            # 使用模板文件作为基础（保留母版和布局）
            import shutil
            shutil.copy(self.full_template_path, output_path)
            result_prs = Presentation(output_path)
            
            # 为每一页用户内容选择对应的模板页
            template_selections = []  # [(template_idx, original_slide), ...]
            
            for idx, original_slide in enumerate(original_prs.slides):
                slide_type = type_map.get(idx, 'Content (No Imagery)')
                print(f"处理用户第 {idx + 1} 页，类型: {slide_type}")
                
                # 从完整模板中获取对应类型的页码列表
                template_slide_indices = self.template_slide_mapping.get(slide_type, [])
                
                if not template_slide_indices:
                    print(f"  ⚠️ 未配置类型 {slide_type} 的模板页码，使用第一页")
                    template_slide_indices = [0]
                
                # 随机选择一个该类型的模板页
                template_idx = random.choice(template_slide_indices)
                
                if template_idx >= len(result_prs.slides):
                    print(f"  ⚠️ 模板页码 {template_idx} 超出范围，使用第一页")
                    template_idx = 0
                
                print(f"  → 使用模板第 {template_idx + 1} 页")
                template_selections.append((template_idx, original_slide))
            
            # 在选中的模板页上替换用户内容
            for idx, (template_idx, original_slide) in enumerate(template_selections):
                if template_idx < len(result_prs.slides):
                    template_slide = result_prs.slides[template_idx]
                    
                    try:
                        # 直接在模板幻灯片上替换文本，保留所有样式
                        self._replace_slide_content(template_slide, original_slide)
                        print(f"  ✓ 第 {idx + 1} 页内容替换完成")
                    except Exception as e:
                        print(f"  ✗ 第 {idx + 1} 页内容替换失败: {e}")
            
            # 删除未使用的模板页（从后往前删）
            used_indices = set([idx for idx, _ in template_selections])
            for i in range(len(result_prs.slides) - 1, -1, -1):
                if i not in used_indices:
                    rId = result_prs.slides._sldIdLst[i].rId
                    result_prs.part.drop_rel(rId)
                    del result_prs.slides._sldIdLst[i]
            
            # 保存新 PPT
            result_prs.save(output_path)
            
            print(f"✓ PPT 美化完成: {output_path}")
            print(f"  生成了 {len(original_prs.slides)} 页美化后的幻灯片")
            return
        
        # 备用方案：使用独立模板文件
        print("使用独立模板文件进行美化")
        self._beautify_with_individual_templates(input_path, output_path, slide_types)
    
    def _beautify_with_individual_templates(self, input_path, output_path, slide_types):
        """
        使用独立模板文件进行美化（备用方案）
        """
        import shutil
        
        original_prs = Presentation(input_path)
        type_map = {item['index']: item['type'] for item in slide_types}
        
        # 直接复制原文件作为基础
        shutil.copy(input_path, output_path)
        new_prs = Presentation(output_path)
        
        # 为每一页应用样式（简化版）
        for idx, original_slide in enumerate(original_prs.slides):
            slide_type = type_map.get(idx, 'Content (No Imagery)')
            print(f"处理第 {idx + 1} 页，类型: {slide_type}")
            
            # 获取对应的模板
            template_prs = self.templates.get(slide_type)
            
            if template_prs and len(template_prs.slides) > 0:
                template_slide = template_prs.slides[0]
                # 这里只能做有限的样式应用
                # 真实场景建议使用完整模板文件
        
        new_prs.save(output_path)
        print(f"✓ PPT 美化完成（简化模式）: {output_path}")
    
    def _replace_slide_content(self, template_slide, original_slide):
        """
        将用户的内容替换到模板幻灯片中
        :param template_slide: 模板幻灯片（会被修改）
        :param original_slide: 用户的原始幻灯片（提取内容）
        """
        # 提取用户的所有文本内容
        user_texts = []
        for shape in original_slide.shapes:
            if hasattr(shape, "text") and shape.text.strip():
                user_texts.append(shape.text.strip())
        
        # 找到模板中的所有文本框（按位置排序）
        template_textboxes = []
        for shape in template_slide.shapes:
            if hasattr(shape, "text_frame") and shape.has_text_frame:
                template_textboxes.append(shape)
        
        # 按从上到下、从左到右排序
        template_textboxes.sort(key=lambda x: (x.top, x.left))
        
        # 用用户内容替换模板中的文本
        for i, textbox in enumerate(template_textboxes):
            if i < len(user_texts):
                # 清空原有文本
                textbox.text_frame.clear()
                
                # 设置新文本
                p = textbox.text_frame.paragraphs[0]
                p.text = user_texts[i]
                
                print(f"    替换文本框 {i + 1}: {user_texts[i][:30]}...")
            else:
                # 如果用户内容不够，清空多余的文本框
                textbox.text_frame.clear()
        
        # 如果用户有图片，尝试替换模板中的图片（可选功能）
        # 这里暂时不实现，可以后续扩展
    
    def _create_fallback_slide(self, original_slide, target_prs):
        """
        创建备用幻灯片（当找不到模板时）
        """
        blank_layout = target_prs.slide_layouts[6] if len(target_prs.slide_layouts) > 6 else target_prs.slide_layouts[0]
        new_slide = target_prs.slides.add_slide(blank_layout)
        self._copy_content_to_slide(original_slide, new_slide)
        return new_slide
    
    def _duplicate_slide_from_template(self, template_slide, original_slide, target_prs):
        """
        从模板幻灯片复制完整的样式和布局，然后填充原始内容
        :param template_slide: 模板幻灯片
        :param original_slide: 原始幻灯片（提取内容）
        :param target_prs: 目标演示文稿
        :return: 新幻灯片
        """
        from pptx.oxml.xmlchemy import OxmlElement
        
        # 使用空白布局添加幻灯片
        blank_layout = target_prs.slide_layouts[6] if len(target_prs.slide_layouts) > 6 else target_prs.slide_layouts[0]
        new_slide = target_prs.slides.add_slide(blank_layout)
        
        # 复制模板幻灯片的背景
        if template_slide.background.fill.type:
            try:
                new_slide.background.fill.solid()
                # 这里只是示例，实际背景复制比较复杂
            except:
                pass
        
        # 1. 先复制模板的所有装饰性形状（背景图、装饰元素等）
        for shape in template_slide.shapes:
            if not (hasattr(shape, "text") and shape.has_text_frame):
                # 复制非文本形状（图片、矩形、装饰等）
                self._copy_shape_full(shape, new_slide)
        
        # 2. 提取原始内容
        original_texts = []
        for shape in original_slide.shapes:
            if hasattr(shape, "text") and shape.text.strip():
                original_texts.append({
                    'text': shape.text.strip(),
                    'is_title': shape.top < original_slide.shapes[0].top + 1000000  # 判断是否为标题
                })
        
        # 3. 找到模板中的文本占位符并填充内容
        template_textboxes = [s for s in template_slide.shapes if hasattr(s, "text") and s.has_text_frame]
        template_textboxes.sort(key=lambda x: x.top)  # 按位置排序
        
        # 复制文本框并填充内容
        for i, template_textbox in enumerate(template_textboxes):
            # 创建新的文本框
            new_textbox = new_slide.shapes.add_textbox(
                template_textbox.left,
                template_textbox.top,
                template_textbox.width,
                template_textbox.height
            )
            
            # 复制文本框的格式
            if template_textbox.has_text_frame and new_textbox.has_text_frame:
                # 填充对应的原始内容
                if i < len(original_texts):
                    new_textbox.text = original_texts[i]['text']
                
                # 复制段落格式
                if len(template_textbox.text_frame.paragraphs) > 0 and len(new_textbox.text_frame.paragraphs) > 0:
                    template_para = template_textbox.text_frame.paragraphs[0]
                    new_para = new_textbox.text_frame.paragraphs[0]
                    
                    new_para.alignment = template_para.alignment
                    new_para.level = template_para.level
                    
                    # 复制字体格式
                    if len(template_para.runs) > 0 and len(new_para.runs) > 0:
                        template_run = template_para.runs[0]
                        new_run = new_para.runs[0]
                        
                        try:
                            new_run.font.name = template_run.font.name
                            new_run.font.size = template_run.font.size
                            new_run.font.bold = template_run.font.bold
                            new_run.font.italic = template_run.font.italic
                            if template_run.font.color.type:
                                new_run.font.color.rgb = template_run.font.color.rgb
                        except:
                            pass
        
        return new_slide
    
    def _copy_content_to_slide(self, original_slide, target_slide):
        """
        将原始幻灯片的内容复制到目标幻灯片
        """
        for shape in original_slide.shapes:
            self._copy_shape_full(shape, target_slide)
    
    def _copy_shape_full(self, shape, target_slide):
        """
        完整复制形状（包括图片、文本框等）
        """
        try:
            # 复制图片
            if shape.shape_type == 13:  # PICTURE
                try:
                    image = shape.image
                    image_stream = io.BytesIO(image.blob)
                    target_slide.shapes.add_picture(
                        image_stream,
                        shape.left,
                        shape.top,
                        shape.width,
                        shape.height
                    )
                    return
                except:
                    pass
            
            # 复制文本框
            if hasattr(shape, "text") and shape.has_text_frame:
                textbox = target_slide.shapes.add_textbox(
                    shape.left,
                    shape.top,
                    shape.width,
                    shape.height
                )
                textbox.text = shape.text
                
                # 复制文本格式
                for i, src_para in enumerate(shape.text_frame.paragraphs):
                    if i < len(textbox.text_frame.paragraphs):
                        dst_para = textbox.text_frame.paragraphs[i]
                        dst_para.alignment = src_para.alignment
                        
                        for j, src_run in enumerate(src_para.runs):
                            if j < len(dst_para.runs):
                                dst_run = dst_para.runs[j]
                                try:
                                    dst_run.font.size = src_run.font.size
                                    dst_run.font.bold = src_run.font.bold
                                    dst_run.font.italic = src_run.font.italic
                                except:
                                    pass
                return
            
            # 复制矩形等基本形状
            if shape.shape_type == 1:  # AUTO_SHAPE (矩形等)
                try:
                    target_slide.shapes.add_shape(
                        shape.auto_shape_type,
                        shape.left,
                        shape.top,
                        shape.width,
                        shape.height
                    )
                except:
                    pass
                    
        except Exception as e:
            print(f"复制形状失败: {e}")



    def generate_ppt_outline(self, topic):
        """
        使用 AI 生成 PPT 大纲
        :param topic: 用户输入的主题
        :return: 大纲列表
        """
        # 尝试使用 OpenAI API
        try:
            import openai
            
            # 需要设置环境变量 OPENAI_API_KEY
            # 或者在这里直接设置: openai.api_key = "your-api-key"
            
            prompt = f"""请为以下主题生成一个专业的PPT演示文稿大纲。

主题：{topic}

要求：
1. 自动确定合适的页数（建议8-15页）
2. 第一页必须是 Title（标题页）
3. 最后一页必须是 Ending（结束页）
4. 中间页面根据内容选择合适的类型
5. 每页包含标题和要点内容

可用的页面类型：
- Title: 标题页
- Agenda/Chapter: 目录或章节页
- Content (Imagery): 需要配图的内容页
- Content (No Imagery): 纯文本内容页
- Data/Highlight: 数据展示或重点强调页
- Product Feature: 产品功能介绍页
- Break Page: 过渡页/分隔页
- Ending: 结束页

请以JSON格式返回，每页包含type和content字段。content应包含该页的标题和要点。

示例格式：
[
  {{"type": "Title", "content": "主标题\\n\\n副标题\\n\\n日期"}},
  {{"type": "Agenda/Chapter", "content": "目录\\n\\n1. 第一部分\\n2. 第二部分"}},
  ...
  {{"type": "Ending", "content": "谢谢观看\\n\\n联系方式"}}
]
"""
            
            response = openai.ChatCompletion.create(
                model="gpt-4",
                messages=[
                    {"role": "system", "content": "你是一个专业的PPT演示文稿设计助手。"},
                    {"role": "user", "content": prompt}
                ],
                temperature=0.7
            )
            
            import json
            outline_text = response.choices[0].message.content
            
            # 尝试提取JSON（可能包含在代码块中）
            if "```json" in outline_text:
                outline_text = outline_text.split("```json")[1].split("```")[0]
            elif "```" in outline_text:
                outline_text = outline_text.split("```")[1].split("```")[0]
            
            outline = json.loads(outline_text.strip())
            
            print(f"✓ AI 生成大纲：{len(outline)} 页")
            return outline
            
        except ImportError:
            print("⚠️ OpenAI 库未安装，使用默认大纲生成")
        except Exception as e:
            print(f"⚠️ AI 生成失败: {e}，使用默认大纲生成")
        
        # 降级方案：使用基于规则的生成
        return self._generate_default_outline(topic)
    
    def _generate_default_outline(self, topic):
        """
        基于规则生成默认大纲（备用方案）
        """
        import random
        
        # 基础结构
        outline = [
            {
                'type': 'Title',
                'content': f'{topic}\n\n专业演示文稿\n\n{self._get_current_date()}'
            }
        ]
        
        # 根据主题长度决定内容页数（5-12页）
        content_pages = min(max(len(topic) // 20, 5), 12)
        
        # 添加目录页（可选）
        if content_pages >= 6:
            outline.append({
                'type': 'Agenda/Chapter',
                'content': '目录\n\n' + '\n'.join([f'{i}. 章节 {i}' for i in range(1, min(content_pages, 6))])
            })
        
        # 生成内容页
        content_types = [
            'Content (No Imagery)',
            'Content (Imagery)', 
            'Data/Highlight',
            'Product Feature'
        ]
        
        for i in range(content_pages):
            page_type = random.choice(content_types)
            outline.append({
                'type': page_type,
                'content': f'内容页 {i + 1}\n\n这里是关于 {topic} 的详细内容。\n\n• 要点 1\n• 要点 2\n• 要点 3'
            })
            
            # 每3-4页添加一个过渡页
            if (i + 1) % 4 == 0 and i < content_pages - 1:
                outline.append({
                    'type': 'Break Page',
                    'content': f'第 {(i + 1) // 4 + 1} 部分'
                })
        
        # 添加结束页
        outline.append({
            'type': 'Ending',
            'content': '谢谢观看\n\n期待与您的合作\n\ncontact@example.com'
        })
        
        print(f"✓ 生成默认大纲：{len(outline)} 页")
        return outline
    
    def _get_current_date(self):
        """获取当前日期"""
        from datetime import datetime
        return datetime.now().strftime('%Y年%m月%d日')
    
    def create_ppt_from_outline(self, outline, output_path):
        """
        从大纲创建 PPT（纯文本内容，测试模板样式保留）
        :param outline: 大纲列表 [{"type": "Title", "content": "..."}, ...]
        :param output_path: 输出文件路径
        """
        import random
        from pptx.util import Inches
        
        if not self.full_template_prs or not self.full_template_path:
            raise Exception("未找到完整模板文件")
        
        print(f"从大纲创建 PPT：{len(outline)} 页")
        
        # 使用模板文件作为基础（保留母版和布局）
        import shutil
        shutil.copy(self.full_template_path, output_path)
        result_prs = Presentation(output_path)
        
        # 为每页大纲选择并标记对应的模板页
        template_selections = []  # [(template_idx, content), ...]
        
        for idx, slide_info in enumerate(outline):
            slide_type = slide_info['type']
            content = slide_info['content']
            
            print(f"处理第 {idx + 1} 页，类型: {slide_type}")
            
            # 获取对应类型的模板页列表
            template_indices = self.template_slide_mapping.get(slide_type, [])
            
            if not template_indices:
                print(f"  ⚠️ 未找到类型 {slide_type} 的模板，使用第一页")
                template_indices = [0]
            
            # 随机选择一个模板页
            template_idx = random.choice(template_indices)
            
            if template_idx >= len(result_prs.slides):
                print(f"  ⚠️ 模板索引 {template_idx} 超出范围，使用第一页")
                template_idx = 0
            
            print(f"  → 使用模板第 {template_idx + 1} 页")
            template_selections.append((template_idx, content))
        
        # 替换选中模板页的文本内容
        for idx, (template_idx, content) in enumerate(template_selections):
            if template_idx < len(result_prs.slides):
                slide = result_prs.slides[template_idx]
                
                try:
                    # 直接在模板幻灯片上替换文本，保留所有样式
                    self._fill_slide_with_text(slide, content)
                    print(f"  ✓ 第 {idx + 1} 页文本替换完成")
                except Exception as e:
                    print(f"  ✗ 第 {idx + 1} 页文本替换失败: {e}")
        
        # 删除未使用的模板页（从后往前删）
        used_indices = set([idx for idx, _ in template_selections])
        for i in range(len(result_prs.slides) - 1, -1, -1):
            if i not in used_indices:
                rId = result_prs.slides._sldIdLst[i].rId
                result_prs.part.drop_rel(rId)
                del result_prs.slides._sldIdLst[i]
        
        # 保存新 PPT
        result_prs.save(output_path)
        actual_pages = len(result_prs.slides)
        print(f"✓ PPT 创建完成: {output_path}")
        print(f"  预期生成 {len(outline)} 页，实际生成 {actual_pages} 页")
    
    def _copy_slide_to_presentation(self, source_slide, target_prs):
        """
        将源幻灯片直接克隆到目标演示文稿（保留完整样式）
        直接使用幻灯片的布局，不复制形状，保持与母版的关联
        :param source_slide: 源幻灯片
        :param target_prs: 目标演示文稿
        :return: 新创建的幻灯片
        """
        try:
            # 获取源幻灯片的布局
            source_layout = source_slide.slide_layout
            
            # 在目标演示文稿中查找同名布局
            target_layout = None
            for layout in target_prs.slide_layouts:
                if layout.name == source_layout.name:
                    target_layout = layout
                    break
            
            # 如果找不到同名布局，使用第一个布局
            if target_layout is None:
                target_layout = target_prs.slide_layouts[0]
            
            # 使用相同布局创建新幻灯片（这样会保留布局的所有样式）
            new_slide = target_prs.slides.add_slide(target_layout)
            
            print(f"    → 使用布局: {target_layout.name}")
            return new_slide
            
        except Exception as e:
            print(f"    ✗ 创建幻灯片失败: {e}")
            raise
    
    def _copy_shape_to_slide(self, source_shape, target_slide):
        """
        将形状复制到目标幻灯片（保留所有属性和样式）
        :param source_shape: 源形状
        :param target_slide: 目标幻灯片
        """
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        from pptx.util import Pt
        
        try:
            # 文本框
            if source_shape.shape_type == MSO_SHAPE_TYPE.TEXT_BOX:
                new_shape = target_slide.shapes.add_textbox(
                    source_shape.left, source_shape.top,
                    source_shape.width, source_shape.height
                )
                self._copy_text_frame(source_shape.text_frame, new_shape.text_frame)
            
            # 自选图形
            elif source_shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                new_shape = target_slide.shapes.add_shape(
                    source_shape.auto_shape_type,
                    source_shape.left, source_shape.top,
                    source_shape.width, source_shape.height
                )
                if source_shape.has_text_frame:
                    self._copy_text_frame(source_shape.text_frame, new_shape.text_frame)
                # 复制填充和线条
                self._copy_shape_format(source_shape, new_shape)
            
            # 图片
            elif source_shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                image = source_shape.image
                image_stream = image.blob
                new_shape = target_slide.shapes.add_picture(
                    io.BytesIO(image_stream),
                    source_shape.left, source_shape.top,
                    source_shape.width, source_shape.height
                )
            
            # 表格
            elif source_shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                new_shape = target_slide.shapes.add_table(
                    len(source_shape.table.rows),
                    len(source_shape.table.columns),
                    source_shape.left, source_shape.top,
                    source_shape.width, source_shape.height
                )
                # 复制表格内容
                for i, row in enumerate(source_shape.table.rows):
                    for j, cell in enumerate(row.cells):
                        new_shape.table.rows[i].cells[j].text = cell.text
            
            # 占位符
            elif source_shape.shape_type == MSO_SHAPE_TYPE.PLACEHOLDER:
                # 占位符通常包含文本，尝试作为文本框复制
                new_shape = target_slide.shapes.add_textbox(
                    source_shape.left, source_shape.top,
                    source_shape.width, source_shape.height
                )
                if source_shape.has_text_frame:
                    self._copy_text_frame(source_shape.text_frame, new_shape.text_frame)
            
            # 其他类型的形状
            else:
                # 尝试复制为文本框
                if hasattr(source_shape, 'has_text_frame') and source_shape.has_text_frame:
                    new_shape = target_slide.shapes.add_textbox(
                        source_shape.left, source_shape.top,
                        source_shape.width, source_shape.height
                    )
                    self._copy_text_frame(source_shape.text_frame, new_shape.text_frame)
        
        except Exception as e:
            print(f"    ⚠️ 复制形状失败: {e}")
    
    def _copy_text_frame(self, source_tf, target_tf):
        """
        复制文本框的内容和格式
        :param source_tf: 源文本框
        :param target_tf: 目标文本框
        """
        try:
            # 清空目标文本框
            target_tf.clear()
            
            # 复制每个段落
            for i, source_para in enumerate(source_tf.paragraphs):
                if i == 0:
                    target_para = target_tf.paragraphs[0]
                else:
                    target_para = target_tf.add_paragraph()
                
                # 复制段落文本和格式
                target_para.text = source_para.text
                target_para.level = source_para.level
                target_para.alignment = source_para.alignment
                
                # 复制字体格式
                if source_para.runs:
                    for j, source_run in enumerate(source_para.runs):
                        if j == 0 and target_para.runs:
                            target_run = target_para.runs[0]
                        else:
                            target_run = target_para.add_run()
                        
                        target_run.text = source_run.text
                        
                        # 复制字体属性
                        if source_run.font:
                            if source_run.font.name:
                                target_run.font.name = source_run.font.name
                            if source_run.font.size:
                                target_run.font.size = source_run.font.size
                            if source_run.font.bold is not None:
                                target_run.font.bold = source_run.font.bold
                            if source_run.font.italic is not None:
                                target_run.font.italic = source_run.font.italic
                            if hasattr(source_run.font, 'color') and source_run.font.color.type:
                                try:
                                    target_run.font.color.rgb = source_run.font.color.rgb
                                except:
                                    pass
        except Exception as e:
            print(f"    ⚠️ 复制文本框格式失败: {e}")
    
    def _copy_shape_format(self, source_shape, target_shape):
        """
        复制形状的填充和线条格式
        :param source_shape: 源形状
        :param target_shape: 目标形状
        """
        try:
            # 复制填充
            if source_shape.fill.type:
                if source_shape.fill.type == 1:  # 纯色填充
                    target_shape.fill.solid()
                    target_shape.fill.fore_color.rgb = source_shape.fill.fore_color.rgb
            
            # 复制线条
            if source_shape.line:
                if hasattr(source_shape.line, 'color'):
                    target_shape.line.color.rgb = source_shape.line.color.rgb
                if hasattr(source_shape.line, 'width'):
                    target_shape.line.width = source_shape.line.width
        except Exception as e:
            print(f"    ⚠️ 复制形状格式失败: {e}")
    
    def _fill_slide_with_text(self, slide, text_content):
        """
        用纯文本填充幻灯片的文本框，保留原有格式
        :param slide: 幻灯片对象
        :param text_content: 文本内容（可能包含换行）
        """
        # 将内容按段落分割
        paragraphs = [p.strip() for p in text_content.split('\n') if p.strip()]
        
        # 找到所有文本框
        textboxes = []
        for shape in slide.shapes:
            if hasattr(shape, "text_frame") and shape.has_text_frame:
                textboxes.append(shape)
        
        # 按位置排序
        textboxes.sort(key=lambda x: (x.top, x.left))
        
        # 填充文本
        for i, textbox in enumerate(textboxes):
            if i < len(paragraphs):
                # 保留格式地替换文本
                text_frame = textbox.text_frame
                new_text = paragraphs[i]
                
                # 如果有段落，在第一个段落的第一个run中替换文本
                if len(text_frame.paragraphs) > 0:
                    para = text_frame.paragraphs[0]
                    if len(para.runs) > 0:
                        # 只替换第一个run的文本，保留其格式
                        para.runs[0].text = new_text
                        # 删除其他runs
                        while len(para.runs) > 1:
                            para._element.remove(para.runs[-1]._r)
                    else:
                        # 如果没有runs，创建一个新run
                        para.text = new_text
                    
                    # 删除其他段落
                    while len(text_frame.paragraphs) > 1:
                        text_frame._element.remove(text_frame.paragraphs[-1]._p)
                else:
                    # 如果没有段落，用text属性（会创建默认格式）
                    text_frame.text = new_text
                
                print(f"    填充文本框 {i + 1}: {paragraphs[i][:30]}...")
            else:
                # 清空多余的文本框（保留格式，只清空文本）
                text_frame = textbox.text_frame
                if len(text_frame.paragraphs) > 0:
                    para = text_frame.paragraphs[0]
                    if len(para.runs) > 0:
                        para.runs[0].text = ""
                        while len(para.runs) > 1:
                            para._element.remove(para.runs[-1]._r)
                    while len(text_frame.paragraphs) > 1:
                        text_frame._element.remove(text_frame.paragraphs[-1]._p)


if __name__ == "__main__":
    # 测试代码
    processor = PPTProcessor("templates")
    print(f"可用模板类型: {processor.get_available_types()}")
