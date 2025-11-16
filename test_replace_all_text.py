"""
测试脚本：将模板中所有文本替换为"zhy"
用于排查样式丢失问题
"""
from pptx import Presentation
import os

# 加载模板
template_path = 'templates/MAI PPT Template 2025.pptx'
output_path = 'outputs/test_zhy_all_replaced.pptx'

print('='*70)
print('🔍 测试：替换所有文本为"zhy"')
print('='*70)

# 复制模板
prs = Presentation(template_path)
print(f'\n✓ 加载模板: {len(prs.slides)} 页')

# 统计信息
total_shapes = 0
replaced_count = 0

# 遍历所有幻灯片
for slide_idx, slide in enumerate(prs.slides):
    print(f'\n处理第 {slide_idx + 1} 页:')
    
    for shape in slide.shapes:
        total_shapes += 1
        
        # 检查是否有文本框
        if hasattr(shape, "text_frame") and shape.has_text_frame:
            text_frame = shape.text_frame
            original_text = shape.text
            
            if original_text.strip():  # 如果有文本内容
                # 保留格式地替换文本
                if len(text_frame.paragraphs) > 0:
                    para = text_frame.paragraphs[0]
                    if len(para.runs) > 0:
                        # 只替换第一个run的文本，保留其格式
                        para.runs[0].text = "zhy"
                        # 删除其他runs
                        while len(para.runs) > 1:
                            para._element.remove(para.runs[-1]._r)
                    else:
                        # 如果没有runs，创建一个新run
                        para.text = "zhy"
                    
                    # 删除其他段落
                    while len(text_frame.paragraphs) > 1:
                        text_frame._element.remove(text_frame.paragraphs[-1]._p)
                else:
                    # 如果没有段落，用text属性（会创建默认格式）
                    text_frame.text = "zhy"
                
                replaced_count += 1
                print(f'  ✓ 替换: "{original_text[:30]}..." → "zhy"')
        
        # 检查表格 - 需要先判断shape类型
        elif shape.shape_type == 19:  # 19 = TABLE
            try:
                for row in shape.table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            # 表格单元格也需要保留格式
                            text_frame = cell.text_frame
                            if len(text_frame.paragraphs) > 0:
                                para = text_frame.paragraphs[0]
                                if len(para.runs) > 0:
                                    para.runs[0].text = "zhy"
                                    while len(para.runs) > 1:
                                        para._element.remove(para.runs[-1]._r)
                                else:
                                    para.text = "zhy"
                                while len(text_frame.paragraphs) > 1:
                                    text_frame._element.remove(text_frame.paragraphs[-1]._p)
                            replaced_count += 1
            except:
                pass

# 保存结果
os.makedirs('outputs', exist_ok=True)
prs.save(output_path)

# 检查文件大小
file_size_mb = os.path.getsize(output_path) / (1024 * 1024)

print('\n' + '='*70)
print('📊 统计结果:')
print(f'  • 总形状数: {total_shapes}')
print(f'  • 替换文本数: {replaced_count}')
print(f'  • 输出文件: {output_path}')
print(f'  • 文件大小: {file_size_mb:.2f} MB')
print('='*70)

if file_size_mb > 5:
    print('✅ 文件大小正常，样式应该保留完整')
else:
    print('⚠️ 文件大小偏小，样式可能丢失')

print(f'\n💡 请检查生成的文件: {output_path}')
