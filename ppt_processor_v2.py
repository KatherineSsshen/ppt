"""
PPT Processor V2 - 克隆模式
采用精确匹配替换的方案
"""
import os
import shutil
from pptx import Presentation
from datetime import datetime


class PPTProcessorV2:
    def __init__(self, template_dir):
        self.template_dir = template_dir
        self.full_template_path = os.path.join(template_dir, "MAI PPT Template 2025.pptx")
        
        if not os.path.exists(self.full_template_path):
            raise FileNotFoundError(f"模板文件不存在: {self.full_template_path}")
        
        print(f"✓ 加载模板: {self.full_template_path}")
        
        # 加载模板并分析
        self._analyze_template()
    
    def _analyze_template(self):
        """分析模板，提取每一页的所有文本"""
        prs = Presentation(self.full_template_path)
        
        print(f"\n{'='*70}")
        print(f"📋 模板分析 - 共 {len(prs.slides)} 页")
        print('='*70)
        
        self.template_texts = {}
        
        for i, slide in enumerate(prs.slides):
            texts = []
            for shape in slide.shapes:
                if hasattr(shape, 'text') and shape.text.strip():
                    texts.append(shape.text)
            
            self.template_texts[i] = texts
            
            if i < 10:  # 只显示前10页
                print(f"\n第 {i+1} 页 ({len(texts)} 个文本框):")
                for j, text in enumerate(texts[:5], 1):  # 只显示前5个
                    display = text[:50].replace('\n', '\\n')
                    print(f"  {j}. {display !r}")
                if len(texts) > 5:
                    print(f"  ... (还有 {len(texts)-5} 个)")
    
    def create_ppt_from_mappings(self, slide_mappings, output_path):
        """
        从映射表创建PPT
        
        Args:
            slide_mappings: 列表，每个元素是一个字典:
                {
                    'template_index': 0,  # 使用模板的第几页
                    'replacements': {     # 替换映射表
                        '原文1': '新内容1',
                        '原文2': '新内容2'
                    }
                }
            output_path: 输出文件路径
        """
        print(f"\n{'='*70}")
        print(f"🚀 开始生成PPT (克隆模式)")
        print('='*70)
        
        # 1. 复制模板文件
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        shutil.copy(self.full_template_path, output_path)
        print(f"✓ 复制模板到: {output_path}")
        
        # 2. 打开复制的文件
        prs = Presentation(output_path)
        
        # 3. 确保有足够的幻灯片
        needed_slides = len(slide_mappings)
        current_slides = len(prs.slides)
        
        if needed_slides > current_slides:
            print(f"⚠️ 需要 {needed_slides} 页，但模板只有 {current_slides} 页")
            return False
        
        # 4. 处理每一页
        stats = {
            'total_replacements': 0,
            'successful': 0,
            'failed': 0,
            'pages_processed': 0
        }
        
        for page_idx, mapping in enumerate(slide_mappings):
            template_idx = mapping['template_index']
            replacements = mapping['replacements']
            
            if template_idx >= len(prs.slides):
                print(f"⚠️ 跳过第 {page_idx+1} 页: 模板索引 {template_idx} 超出范围")
                continue
            
            slide = prs.slides[template_idx]
            print(f"\n处理第 {page_idx+1} 页 (使用模板第 {template_idx+1} 页):")
            print(f"  需要替换 {len(replacements)} 处文本")
            
            page_replaced = 0
            page_failed = 0
            
            # 遍历该页的所有形状
            for shape in slide.shapes:
                if not hasattr(shape, 'text_frame'):
                    continue
                
                original_text = shape.text
                
                # 检查是否需要替换这个文本
                for old_text, new_text in replacements.items():
                    if original_text.strip() == old_text.strip():
                        # 找到匹配！使用保留格式的方式替换
                        success = self._replace_text_preserve_format(shape, new_text)
                        
                        if success:
                            page_replaced += 1
                            stats['successful'] += 1
                            display_old = old_text[:30].replace('\n', '\\n')
                            display_new = new_text[:30].replace('\n', '\\n')
                            print(f"    ✓ '{display_old}' → '{display_new}'")
                        else:
                            page_failed += 1
                            stats['failed'] += 1
                            print(f"    ✗ 替换失败: {old_text[:30]}")
                        
                        break
            
            stats['total_replacements'] += len(replacements)
            stats['pages_processed'] += 1
            
            if page_failed > 0:
                print(f"  ⚠️ 本页: {page_replaced} 成功, {page_failed} 失败")
            else:
                print(f"  ✅ 本页: {page_replaced}/{len(replacements)} 替换成功")
        
        # 5. 删除多余的幻灯片
        slides_to_keep = set(m['template_index'] for m in slide_mappings)
        slides_to_delete = [i for i in range(len(prs.slides)) if i not in slides_to_keep]
        
        # 从后往前删除（避免索引变化）
        for idx in sorted(slides_to_delete, reverse=True):
            rId = prs.slides._sldIdLst[idx].rId
            prs.part.drop_rel(rId)
            del prs.slides._sldIdLst[idx]
        
        print(f"\n✓ 删除了 {len(slides_to_delete)} 页未使用的模板页")
        
        # 6. 保存
        prs.save(output_path)
        
        # 7. 统计
        print(f"\n{'='*70}")
        print(f"📊 生成统计:")
        print(f"  处理页数: {stats['pages_processed']}")
        print(f"  总替换数: {stats['total_replacements']}")
        print(f"  成功: {stats['successful']}")
        print(f"  失败: {stats['failed']}")
        print(f"  最终页数: {len(slide_mappings)}")
        
        file_size = os.path.getsize(output_path) / (1024 * 1024)
        print(f"  文件大小: {file_size:.2f} MB")
        print('='*70)
        
        return True
    
    def _replace_text_preserve_format(self, shape, new_text):
        """
        保留格式地替换文本
        关键：不使用 shape.text = new_text（会丢格式）
        而是修改 run.text（保留格式）
        """
        try:
            text_frame = shape.text_frame
            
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
                # 如果没有段落，用text属性
                text_frame.text = new_text
            
            return True
        except Exception as e:
            print(f"      替换失败: {e}")
            return False
    
    def verify_output(self, output_path):
        """验证生成的PPT"""
        print(f"\n{'='*70}")
        print(f"🔍 验证生成的PPT")
        print('='*70)
        
        template_prs = Presentation(self.full_template_path)
        output_prs = Presentation(output_path)
        
        total_issues = 0
        
        for slide_idx in range(min(len(template_prs.slides), len(output_prs.slides))):
            template_slide = template_prs.slides[slide_idx]
            output_slide = output_prs.slides[slide_idx]
            
            # 提取文本
            template_texts = set()
            for shape in template_slide.shapes:
                if hasattr(shape, 'text') and shape.text.strip():
                    template_texts.add(shape.text.strip())
            
            output_texts = set()
            for shape in output_slide.shapes:
                if hasattr(shape, 'text') and shape.text.strip():
                    output_texts.add(shape.text.strip())
            
            # 找到未替换的文本（在模板和输出中都存在）
            unchanged = template_texts & output_texts
            
            if unchanged:
                print(f"第 {slide_idx + 1} 页: ❌ {len(unchanged)} 处未替换")
                for text in list(unchanged)[:3]:  # 只显示前3个
                    display = text[:40].replace('\n', '\\n')
                    print(f"  · {display}")
                total_issues += len(unchanged)
            else:
                print(f"第 {slide_idx + 1} 页: ✅")
        
        print(f"\n{'='*70}")
        if total_issues == 0:
            print("🎉 完美！所有模板文字已成功替换！")
        else:
            print(f"⚠️ 还有 {total_issues} 处未替换")
        print('='*70)
        
        return total_issues == 0


if __name__ == "__main__":
    # 测试代码
    processor = PPTProcessorV2("templates")
    
    # 创建一个简单的测试映射
    test_mappings = [
        {
            'template_index': 0,  # 使用第1页（Title页）
            'replacements': {
                'Date Here': '2025年11月16日',
                'Title of \nPresentation Here': 'AI Agent 系统设计\n克隆模式测试'
            }
        },
        {
            'template_index': 17,  # 使用第18页（Content页）
            'replacements': {
                # 精确的原文（8个"Content goes here\n"）
                'Content goes here\nContent goes here\nContent goes here\nContent goes here\nContent goes here\nContent goes here\nContent goes here\nContent goes here': 
                    '核心能力\n自主推理\n上下文理解\n任务规划\n决策执行\n持续学习\n安全防护\n性能优化',
                'Page Title Here': '系统架构'
            }
        },
        {
            'template_index': 8,  # 使用第9页（Agenda页）
            'replacements': {
                'Agenda': '目录',
                'Performance update\nStrategic update on MAI\nBing\nEd': 
                    '系统概述\n技术架构\n应用场景\n未来规划'
            }
        }
    ]
    
    output = 'outputs/test_clone_mode.pptx'
    processor.create_ppt_from_mappings(test_mappings, output)
    processor.verify_output(output)
    
    print(f"\n✅ 测试完成！请检查: {output}")
