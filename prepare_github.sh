#!/bin/bash

# PPT Beautifier - GitHub 上传准备脚本

echo "=========================================="
echo "📦 准备上传到 GitHub"
echo "=========================================="

# 1. 检查是否在正确的目录
if [ ! -f "app.py" ]; then
    echo "❌ 错误：请在项目根目录运行此脚本"
    exit 1
fi

echo ""
echo "【步骤 1】清理临时文件..."
# 清理临时文件和测试输出
rm -rf uploads/*
rm -rf outputs/*
rm -rf __pycache__
find . -name "*.pyc" -delete
find . -name "*.pyo" -delete
find . -name "__pycache__" -type d -exec rm -rf {} + 2>/dev/null
rm -f user.pptx
echo "✅ 临时文件已清理"

echo ""
echo "【步骤 2】检查必需文件..."
# 检查必需文件
required_files=(
    "app.py"
    "ppt_processor.py"
    "requirements.txt"
    "README.md"
    ".gitignore"
    "static/index.html"
    "static/styles.css"
    "static/script.js"
    "templates/MAI PPT Template 2025.pptx"
)

missing_files=()
for file in "${required_files[@]}"; do
    if [ ! -f "$file" ]; then
        missing_files+=("$file")
    else
        echo "  ✓ $file"
    fi
done

if [ ${#missing_files[@]} -gt 0 ]; then
    echo ""
    echo "❌ 缺少以下文件："
    for file in "${missing_files[@]}"; do
        echo "  - $file"
    done
    exit 1
fi
echo "✅ 所有必需文件完整"

echo ""
echo "【步骤 3】检查 .gitignore..."
if [ ! -f ".gitignore" ]; then
    echo "⚠️  .gitignore 不存在，创建默认配置..."
    cat > .gitignore << 'EOL'
# Python
__pycache__/
*.py[cod]
*$py.class
*.so
.Python
.venv/
env/
venv/
ENV/
build/
dist/
*.egg-info/

# Flask
instance/
.webassets-cache

# Uploads and temporary files
uploads/
outputs/
*.pptx~
user.pptx

# Test files
test_*.py
!test_examples/

# IDE
.vscode/
.idea/
*.swp
*.swo

# OS
.DS_Store
Thumbs.db
._*

# Logs
*.log

# Environment variables
.env
.env.local
EOL
    echo "✅ .gitignore 已创建"
else
    echo "✅ .gitignore 已存在"
fi

echo ""
echo "【步骤 4】创建必要的目录..."
mkdir -p uploads
mkdir -p outputs
echo "✅ 目录结构已创建"

echo ""
echo "【步骤 5】初始化 Git 仓库..."
if [ ! -d ".git" ]; then
    git init
    echo "✅ Git 仓库已初始化"
else
    echo "✅ Git 仓库已存在"
fi

echo ""
echo "【步骤 6】添加文件到 Git..."
git add .
git status
echo "✅ 文件已添加到暂存区"

echo ""
echo "=========================================="
echo "✅ 准备完成！"
echo "=========================================="
echo ""
echo "📝 下一步操作："
echo ""
echo "1. 提交更改："
echo "   git commit -m \"Initial commit: PPT Beautifier v1.0\""
echo ""
echo "2. 在 GitHub 创建新仓库："
echo "   访问 https://github.com/new"
echo "   仓库名: ppt-beautifier"
echo "   描述: Professional PPT beautification tool with template matching"
echo "   可见性: Public 或 Private"
echo ""
echo "3. 关联远程仓库并推送："
echo "   git remote add origin https://github.com/YOUR_USERNAME/ppt-beautifier.git"
echo "   git branch -M main"
echo "   git push -u origin main"
echo ""
echo "4. 邀请协作者："
echo "   仓库页面 → Settings → Collaborators → Add people"
echo ""
echo "=========================================="
