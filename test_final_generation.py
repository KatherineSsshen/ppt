"""
最终测试：使用修复后的代码生成实际PPT
"""
import sys
sys.path.insert(0, '/Users/katherineshen/Desktop/StorytellerAssistantAgent V4')

from ppt_processor import PPTProcessor
import os

print('='*70)
print('🎯 最终功能测试：生成实际PPT')
print('='*70)

# 初始化处理器
processor = PPTProcessor('templates')

# 生成大纲
print('\n【步骤 1】生成PPT大纲...')
outline = processor.generate_ppt_outline('人工智能的未来发展')
print(f'✓ 生成 {len(outline)} 页大纲')
for i, item in enumerate(outline, 1):
    title = item.get("title", item.get("content", ""))[:50]
    print(f'  {i}. [{item["type"]}] {title}')

# 创建PPT
print('\n【步骤 2】创建PPT...')
output_file = 'outputs/test_final_with_format.pptx'
processor.create_ppt_from_outline(outline, output_file)

# 验证结果
print('\n【步骤 3】验证结果...')
from pptx import Presentation

if os.path.exists(output_file):
    prs = Presentation(output_file)
    file_size_mb = os.path.getsize(output_file) / (1024 * 1024)
    
    print(f'✓ 文件已生成: {output_file}')
    print(f'✓ 页数: {len(prs.slides)} 页')
    print(f'✓ 文件大小: {file_size_mb:.2f} MB')
    print(f'✓ 页数匹配: {"是" if len(prs.slides) == len(outline) else "否"}')
    print(f'✓ 样式完整: {"是 (文件大小正常)" if file_size_mb > 5 else "否 (文件过小)"}')
    
    # 检查第一页的格式
    print('\n【步骤 4】检查第一页格式...')
    first_slide = prs.slides[0]
    for shape in first_slide.shapes:
        if hasattr(shape, "text_frame") and shape.text.strip():
            tf = shape.text_frame
            if len(tf.paragraphs) > 0 and len(tf.paragraphs[0].runs) > 0:
                run = tf.paragraphs[0].runs[0]
                font_size = run.font.size.pt if run.font.size else "未设置"
                alignment = tf.paragraphs[0].alignment
                print(f'  文本: "{shape.text[:30]}"')
                print(f'    字体大小: {font_size} pt')
                print(f'    对齐方式: {alignment}')
    
    print('\n' + '='*70)
    print('✅ 测试完成！请检查生成的文件')
    print('='*70)
else:
    print('✗ 文件生成失败')
