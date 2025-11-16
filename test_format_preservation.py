"""
测试脚本：验证格式保留 - 替换文本但保留所有格式
"""
from pptx import Presentation
from pptx.util import Pt
import os

# 加载模板
template_path = 'templates/MAI PPT Template 2025.pptx'
output_path = 'outputs/test_format_preserved.pptx'

print('='*70)
print('🔍 测试：保留格式的文本替换')
print('='*70)

# 复制模板
prs = Presentation(template_path)
print(f'\n✓ 加载模板: {len(prs.slides)} 页')

# 只测试第一页
slide = prs.slides[0]
print(f'\n【处理第 1 页】')

replaced_count = 0

for shape in slide.shapes:
    if hasattr(shape, "text_frame") and shape.has_text_frame:
        text_frame = shape.text_frame
        original_text = shape.text
        
        if original_text.strip():
            print(f'\n原始文本: "{original_text[:50]}"')
            
            # 分析原始格式
            if len(text_frame.paragraphs) > 0:
                para = text_frame.paragraphs[0]
                if len(para.runs) > 0:
                    run = para.runs[0]
                    print(f'  原始字体大小: {run.font.size.pt if run.font.size else "未设置"} pt')
                    print(f'  原始对齐: {para.alignment}')
                    print(f'  原始粗体: {run.font.bold}')
                    
                    # 保留格式地替换文本
                    run.text = "zhy保留格式测试"
                    
                    # 删除其他runs
                    for _ in range(len(para.runs) - 1):
                        para._element.remove(para.runs[-1]._element)
                    
                    # 验证格式是否保留
                    print(f'  ✓ 替换后字体大小: {run.font.size.pt if run.font.size else "未设置"} pt')
                    print(f'  ✓ 替换后对齐: {para.alignment}')
                    print(f'  ✓ 替换后粗体: {run.font.bold}')
                    
                    replaced_count += 1
                
                # 删除其他段落
                for _ in range(len(text_frame.paragraphs) - 1):
                    text_frame._element.remove(text_frame.paragraphs[-1]._element)

# 保存结果
os.makedirs('outputs', exist_ok=True)
prs.save(output_path)

# 检查文件大小
file_size_mb = os.path.getsize(output_path) / (1024 * 1024)

print('\n' + '='*70)
print('📊 统计结果:')
print(f'  • 替换文本数: {replaced_count}')
print(f'  • 输出文件: {output_path}')
print(f'  • 文件大小: {file_size_mb:.2f} MB')
print('='*70)

if file_size_mb > 5:
    print('✅ 文件大小正常，样式应该保留完整')
else:
    print('⚠️ 文件大小偏小，样式可能丢失')

print(f'\n💡 请检查生成的文件第1页: {output_path}')
print('💡 重点检查 "Title of Presentation Here" 的格式是否保留')
