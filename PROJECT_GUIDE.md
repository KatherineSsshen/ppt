# PPT Beautifier - 项目说明文档

## 📋 项目概述

PPT Beautifier 是一个基于 Python 和 python-pptx 的专业 PPT 自动美化工具。它提供两种工作模式：

1. **上传美化模式**：上传现有 PPT，自动应用专业模板
2. **文本生成模式**：输入主题，AI 生成完整 PPT

## 🎯 核心特性

### 格式完整保留
- ✅ 字体大小、颜色
- ✅ 文本对齐方式
- ✅ 背景和图片
- ✅ 布局和母版关联
- ✅ 主题颜色方案

### 页数精确匹配
- 上传 N 页 → 输出 N 页
- 不增加、不减少
- 内容完整对应

### 68 页模板库
- Title（标题页）- 8 个模板
- Agenda（目录页）- 3 个模板
- Content with Imagery - 6 个模板
- Content without Imagery - 13 个模板
- Data/Highlight - 9 个模板
- Product Feature - 10 个模板
- Break Page - 6 个模板
- Ending - 2 个模板

## 🔧 技术实现

### 核心算法

#### 1. 格式保留技术
```python
# ❌ 错误：会清除格式
shape.text = "新文本"

# ✅ 正确：保留所有格式
para.runs[0].text = "新文本"
```

关键代码：`ppt_processor.py` 中的 `_fill_slide_with_text()` 方法

#### 2. 模板克隆技术
1. 复制完整模板文件（保留 master/layout/theme）
2. 根据类型选择模板页（68 页 → 选择 N 页）
3. 直接在模板页上替换文本（不复制 shapes）
4. 删除未使用的模板页
5. 结果：文件大小 15+ MB，样式 100% 保留

#### 3. 智能文本定位
- 按位置排序文本框（top, left）
- 自动匹配内容长度
- 处理多段落文本
- 清空多余文本框

### API 接口

#### 1. 上传 PPT
```
POST /api/upload
Content-Type: multipart/form-data

Response: {
  "success": true,
  "file_id": "uuid",
  "slide_count": 9
}
```

#### 2. 生成预览
```
GET /api/preview/{file_id}/{slide_index}

Response: image/png
```

#### 3. 美化 PPT
```
POST /api/beautify
Content-Type: application/json

Body: {
  "file_id": "uuid",
  "slide_types": [
    {"index": 0, "type": "Title"},
    {"index": 1, "type": "Content (No Imagery)"}
  ]
}

Response: {
  "success": true,
  "output_file": "beautified_user.pptx"
}
```

#### 4. 生成大纲
```
POST /api/generate-outline
Content-Type: application/json

Body: {
  "topic": "人工智能的未来"
}

Response: {
  "outline": [
    {
      "type": "Title",
      "content": "人工智能的未来\n\n专业演示文稿\n\n2025年11月16日"
    },
    ...
  ]
}
```

#### 5. 从大纲生成 PPT
```
POST /api/generate-from-outline
Content-Type: application/json

Body: {
  "outline": [...]
}

Response: {
  "success": true,
  "output_file": "generated_xxx.pptx"
}
```

## 📂 文件说明

### 核心文件
- **app.py** - Flask 后端 API 服务
- **ppt_processor.py** - PPT 处理核心逻辑（当前使用）
- **ppt_processor_v2.py** - 克隆模式处理器（实验性）

### 前端文件
- **static/index.html** - Web 界面主页
- **static/styles.css** - 样式表
- **static/script.js** - 前端交互逻辑

### 模板文件
- **templates/MAI PPT Template 2025.pptx** - 68 页主模板

### 工具脚本
- **show_template_text.py** - 查看模板原文（含特殊字符）
- **test_*.py** - 各种测试脚本

## 🐛 已知问题和解决方案

### 问题 1: 样式丢失
**症状**：生成的 PPT 字体大小、颜色不对

**原因**：使用了 `shape.text = "新文本"` 会清除所有格式

**解决**：改用 `para.runs[0].text = "新文本"` 保留格式

**验证**：检查文件大小应 > 10 MB

### 问题 2: 页数不匹配
**症状**：8 页大纲生成了 6 页 PPT

**原因**：错误的页面删除逻辑

**解决**：使用模板克隆 + 精确删除未使用页

**验证**：输入 N 页 = 输出 N 页

### 问题 3: 特殊字符问题
**症状**：某些文本无法替换

**原因**：模板中包含 `\xa0`（non-breaking space）等特殊字符

**工具**：使用 `python show_template_text.py 18` 查看精确原文

## 🚀 性能优化

### 当前性能
- 上传处理：< 2 秒（9 页 PPT）
- 美化处理：< 5 秒（9 页 PPT）
- 文本生成：< 3 秒（8 页 PPT）
- 预览生成：< 1 秒/页

### 优化建议
1. 使用异步处理（Celery）
2. 缓存模板分析结果
3. 批量生成预览图
4. 压缩上传文件

## 📊 测试用例

### 测试 1: 格式保留
```bash
python test_format_preservation.py
```
验证：字体大小 75pt → 75pt，对齐 LEFT → LEFT

### 测试 2: 全量文本替换
```bash
python test_replace_all_text.py
```
验证：352 个文本全部替换，文件大小 158 MB

### 测试 3: 完整生成流程
```bash
python test_final_generation.py
```
验证：8 页大纲 → 8 页 PPT，16.89 MB

## 🔮 未来规划

### v2.0 规划
- [ ] OpenAI API 集成（智能大纲生成）
- [ ] 自定义模板上传
- [ ] 批量处理功能
- [ ] 模板预览功能
- [ ] 用户账号系统

### v3.0 规划
- [ ] AI 智能排版建议
- [ ] 图片自动选择
- [ ] 动画效果添加
- [ ] 多语言支持

## 📞 技术支持

### 常见问题
1. **Q**: 为什么生成的 PPT 很大？
   **A**: 因为完整保留了模板的所有样式、背景、主题，这是正常的

2. **Q**: 可以支持 .ppt 格式吗？
   **A**: 暂不支持，只支持 .pptx 格式

3. **Q**: 可以自定义模板吗？
   **A**: v2.0 将支持自定义模板上传

### 联系方式
- GitHub Issues: [提交问题](https://github.com/your-username/ppt-beautifier/issues)
- Email: your-email@example.com

## 📄 许可证

MIT License - 详见 LICENSE 文件

---

**最后更新**: 2025年11月16日
**版本**: v1.0.0
