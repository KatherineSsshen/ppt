# PPT 模板文件

由于模板文件较大（约 160 MB），未包含在 Git 仓库中。

## 📥 获取模板文件

### 方式 1: 从协作者获取（推荐）
请联系项目维护者获取完整的模板文件包，并放置在 `templates/` 目录下。

### 方式 2: 使用自己的模板
将你的 PPT 模板文件重命名为 `MAI PPT Template 2025.pptx`，放置在 `templates/` 目录下。

## 📂 所需模板文件

项目需要以下模板文件在 `templates/` 目录：

### 主模板（必需）
- **MAI PPT Template 2025.pptx** - 68 页完整模板库
  - 包含 8 种页面类型
  - Microsoft Teams 风格设计

### 可选的分类模板（如果使用旧版）
- Title.pptx - 标题页模板
- Agenda:Chapter.pptx - 目录页模板
- Content(imagery).pptx - 带图内容页
- Content(no imagery).pptx - 纯文本内容页
- Data:Highlight.pptx - 数据展示页
- Product Feature.pptx - 产品特性页
- Break Pages.pptx - 过渡页
- Ending.pptx - 结束页
- Stylized Slide.pptx - 风格化幻灯片

## 🔧 模板文件要求

### 格式
- 文件格式：.pptx (PowerPoint 2007+)
- 推荐大小：< 200 MB

### 结构
主模板文件应包含：
1. **Title 页面** - 标题页设计（建议 8 个变体）
2. **Agenda 页面** - 目录/章节页（建议 3 个变体）
3. **Content 页面** - 内容展示页（建议 19 个变体）
4. **Data 页面** - 数据/亮点展示（建议 9 个变体）
5. **Product 页面** - 产品特性展示（建议 10 个变体）
6. **Break 页面** - 章节过渡页（建议 6 个变体）
7. **Ending 页面** - 结束/致谢页（建议 2 个变体）

## ⚙️ 配置模板映射

如果使用自定义模板，需要修改 `ppt_processor.py` 中的模板映射：

```python
self.template_slide_mapping = {
    "Title": list(range(0, 8)),              # 第 1-8 页
    "Agenda": list(range(8, 11)),            # 第 9-11 页
    "Content (Imagery)": list(range(11, 17)), # 第 12-17 页
    # ... 其他映射
}
```

根据你的模板实际页数调整这些范围。

## 🧪 验证模板

使用调试工具查看模板结构：

```bash
# 查看模板所有页面
python show_template_text.py

# 查看特定页面详情
python show_template_text.py 1
```

## 📞 需要帮助？

如果需要模板文件或有任何问题：
1. 联系项目维护者: KatherineSsshen
2. 查看项目 Issues: https://github.com/KatherineSsshen/ppt/issues
3. 发送邮件获取模板包

## ⚠️ 重要提示

- **不要**将大型 PPT 文件提交到 Git 仓库
- 模板文件应存放在本地 `templates/` 目录
- 团队成员通过云盘或其他方式共享模板文件
- 可以使用 Git LFS 管理大文件（可选）

## 📦 使用 Git LFS（可选方案）

如果团队需要版本控制模板文件，可以使用 Git LFS：

```bash
# 安装 Git LFS
brew install git-lfs  # macOS
# 或 apt install git-lfs  # Linux

# 初始化
git lfs install

# 跟踪 PPT 文件
git lfs track "templates/*.pptx"

# 提交
git add .gitattributes
git add templates/*.pptx
git commit -m "Add templates via Git LFS"
git push
```

---

**最后更新**: 2025年11月16日
