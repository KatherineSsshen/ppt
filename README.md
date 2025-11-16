# PPT Beautifier - PPT 自动美化工具 🎨

基于 Python 和 python-pptx 的专业 PPT 自动美化工具，支持两种模式：上传美化和 AI 文本生成。

## ✨ 功能特性

### 模式 1: 上传美化
- 📤 **拖拽上传**：支持 .pptx 文件上传
- 🖼️ **智能预览**：实时查看每页内容
- 🏷️ **类型标注**：为每页选择合适的模板类型
- 🎨 **一键美化**：自动应用专业模板样式
- ✅ **格式保留**：100% 保留原模板的字体、颜色、对齐、背景
- 📊 **页数匹配**：N 页上传 → N 页输出

### 模式 2: AI 文本生成
- ✍️ **主题输入**：输入演示主题自动生成大纲
- 📝 **智能大纲**：自动生成 8 页标准结构
- 🚀 **快速生成**：一键创建完整 PPT
- 🎯 **专业模板**：自动匹配 68 页模板库

## 支持的页面类型

- Title（标题页）
- Content with Imagery（带图内容页）
- Content without Imagery（无图内容页）
- Data/Highlight（数据展示页）
- Agenda/Chapter（章节目录页）
- Product Feature（产品特性页）
- Break Page（过渡页）
- Ending（结束页）

## 🚀 快速开始

### 1. 克隆项目
```bash
git clone https://github.com/KatherineSsshen/ppt.git
cd ppt
```

### 2. 获取模板文件 ⚠️
**重要**: 模板文件未包含在仓库中（文件过大）

请按照以下方式获取：
- 联系项目维护者获取模板文件包
- 或使用自己的 PPT 模板

详见: [templates/README.md](templates/README.md)

### 3. 安装依赖
```bash
# 创建虚拟环境（推荐）
python3 -m venv .venv
source .venv/bin/activate  # macOS/Linux
# .venv\Scripts\activate   # Windows

# 安装依赖
pip install -r requirements.txt
```

### 4. 运行应用
```bash
python app.py
```

### 5. 访问应用
打开浏览器访问: **http://localhost:5000**

## 项目结构

```
├── app.py                 # Flask 后端服务
├── ppt_processor.py       # PPT 处理核心逻辑
├── templates/             # PPT 模板文件库
├── static/                # 前端静态文件
│   ├── index.html
│   ├── styles.css
│   └── script.js
├── uploads/               # 用户上传文件（临时）
└── outputs/               # 美化后的文件（临时）
```

## 使用方法

1. 上传您的 PPT 文件
2. 系统会显示每页的预览图
3. 为每页选择合适的类型标签
4. 点击"开始美化"
5. 下载美化后的 PPT

## 技术栈

- **后端**：Flask + Python
- **PPT 处理**：python-pptx
- **图片处理**：Pillow
- **前端**：HTML5 + CSS3 + Vanilla JavaScript
