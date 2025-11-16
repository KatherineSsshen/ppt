"""
查看模板精确原文的工具
用于复制精确的文本（包括特殊字符）
"""
from pptx import Presentation
import sys

template_path = 'templates/MAI PPT Template 2025.pptx'
prs = Presentation(template_path)

if len(sys.argv) > 1:
    # 只查看指定页
    page_idx = int(sys.argv[1]) - 1
    if 0 <= page_idx < len(prs.slides):
        slide = prs.slides[page_idx]
        print(f"\n{'='*70}")
        print(f"第 {page_idx + 1} 页的精确文本")
        print('='*70)
        
        for i, shape in enumerate(slide.shapes, 1):
            if hasattr(shape, 'text') and shape.text.strip():
                text = shape.text
                print(f"\n文本框 {i}:")
                print(f"  内容: {text !r}")
                print(f"  长度: {len(text)}")
                
                # 显示特殊字符
                special_chars = []
                for j, c in enumerate(text):
                    if c in ['\xa0', '\x0b', '\n', '\r', ''', '"', '"', ''']:
                        special_chars.append(f"位置{j}: {c !r} (U+{ord(c):04X})")
                
                if special_chars:
                    print(f"  特殊字符:")
                    for sc in special_chars:
                        print(f"    - {sc}")
else:
    # 查看所有页
    print(f"\n{'='*70}")
    print(f"模板所有页面的精确文本")
    print('='*70)
    
    for i, slide in enumerate(prs.slides):
        print(f"\n第 {i+1} 页:")
        print('-'*70)
        
        texts = []
        for shape in slide.shapes:
            if hasattr(shape, 'text') and shape.text.strip():
                texts.append(shape.text)
        
        if texts:
            for j, text in enumerate(texts, 1):
                display = text[:60].replace('\n', '\\n')
                print(f"  {j}. {display !r}")
        else:
            print("  (无文本)")

print(f"\n{'='*70}")
print("💡 使用方法:")
print("  python show_template_text.py        # 查看所有页")
print("  python show_template_text.py 18     # 查看第18页的详细信息")
print('='*70)
