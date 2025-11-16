# 快速上手指南

## 📥 克隆项目

```bash
git clone https://github.com/YOUR_USERNAME/ppt-beautifier.git
cd ppt-beautifier
```

## 🔧 安装依赖

### 方式 1: 使用虚拟环境（推荐）
```bash
# 创建虚拟环境
python3 -m venv .venv

# 激活虚拟环境
source .venv/bin/activate  # macOS/Linux
# 或
.venv\Scripts\activate     # Windows

# 安装依赖
pip install -r requirements.txt
```

### 方式 2: 全局安装
```bash
pip install -r requirements.txt
```

## 🚀 运行项目

```bash
python app.py
```

访问: **http://localhost:5000**

## 📖 使用方法

### 模式 1: 上传美化

1. 点击"上传美化"标签
2. 拖拽或选择 .pptx 文件
3. 等待预览加载
4. 为每页选择类型（Title、Content、Data 等）
5. 点击"开始美化"
6. 下载美化后的文件

### 模式 2: 文本生成

1. 点击"文本生成"标签
2. 输入演示主题，例如："人工智能的未来"
3. 点击"生成大纲"
4. 查看生成的 8 页大纲
5. 点击"生成 PPT"
6. 下载生成的 PPT

## 🔍 测试功能

### 查看模板原文
```bash
# 查看所有页面
python show_template_text.py

# 查看特定页面（例如第18页）
python show_template_text.py 18
```

### 运行测试
```bash
# 测试格式保留
python test_format_preservation.py

# 测试全量替换
python test_replace_all_text.py

# 测试完整流程
python test_final_generation.py
```

## 📁 项目结构

```
ppt-beautifier/
├── app.py                          # Flask API 服务
├── ppt_processor.py                # PPT 处理核心
├── requirements.txt                # 依赖列表
├── README.md                       # 项目说明
├── PROJECT_GUIDE.md                # 技术文档
├── templates/                      # 模板库
│   └── MAI PPT Template 2025.pptx
├── static/                         # 前端资源
│   ├── index.html
│   ├── styles.css
│   └── script.js
└── uploads/ outputs/               # 临时文件夹
```

## 🛠️ 开发环境

### 必需
- Python 3.8+
- pip

### 依赖包
- Flask 3.0.0
- python-pptx 0.6.23
- Pillow 10.1.0
- Werkzeug 3.0.1

## 🐛 常见问题

### Q: 启动报错 "Module not found"
**A:** 确保已激活虚拟环境并安装了所有依赖
```bash
source .venv/bin/activate
pip install -r requirements.txt
```

### Q: 上传文件失败
**A:** 检查 `uploads/` 和 `outputs/` 文件夹是否存在且有写权限

### Q: 预览图片不显示
**A:** 确保安装了 Pillow 库
```bash
pip install Pillow
```

### Q: 生成的 PPT 样式不对
**A:** 这是已知问题，确保使用最新版本的代码（已修复）

## 📞 获取帮助

- 查看 [PROJECT_GUIDE.md](PROJECT_GUIDE.md) 了解技术细节
- 查看 [README.md](README.md) 了解完整功能
- 提交 [GitHub Issue](https://github.com/YOUR_USERNAME/ppt-beautifier/issues)

## 🤝 贡献代码

1. Fork 本项目
2. 创建特性分支: `git checkout -b feature/AmazingFeature`
3. 提交更改: `git commit -m 'Add some AmazingFeature'`
4. 推送到分支: `git push origin feature/AmazingFeature`
5. 提交 Pull Request

## 📄 许可证

MIT License - 详见 [LICENSE](LICENSE) 文件

---

⭐ 如果这个项目对你有帮助，请给我们一个 Star！
