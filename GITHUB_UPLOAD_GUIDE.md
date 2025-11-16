# GitHub 上传完整指南

## ✅ 已完成

- [x] 清理临时文件
- [x] 创建 .gitignore
- [x] 初始化 Git 仓库
- [x] 添加所有文件
- [x] 创建初始提交
- [x] 编写项目文档（README.md, PROJECT_GUIDE.md, QUICKSTART.md）

## 📤 下一步：上传到 GitHub

### 步骤 1: 在 GitHub 创建新仓库

1. 访问 **https://github.com/new**

2. 填写仓库信息：
   ```
   Repository name: ppt-beautifier
   Description: Professional PPT beautification tool with 68-page template library and AI text generation
   
   选项：
   ☐ Add a README file (不要勾选，我们已经有了)
   ☐ Add .gitignore (不要勾选，我们已经有了)
   ☐ Choose a license (可选择 MIT License)
   
   可见性：
   ○ Public  - 公开仓库（推荐）
   ○ Private - 私有仓库
   ```

3. 点击 **"Create repository"**

### 步骤 2: 关联远程仓库

在终端执行以下命令（替换 YOUR_USERNAME）：

```bash
cd "/Users/katherineshen/Desktop/StorytellerAssistantAgent V4"

# 关联远程仓库
git remote add origin https://github.com/YOUR_USERNAME/ppt-beautifier.git

# 重命名分支为 main
git branch -M main

# 推送到 GitHub
git push -u origin main
```

如果使用 SSH（推荐）：
```bash
git remote add origin git@github.com:YOUR_USERNAME/ppt-beautifier.git
git branch -M main
git push -u origin main
```

### 步骤 3: 验证上传

访问你的仓库页面：
```
https://github.com/YOUR_USERNAME/ppt-beautifier
```

应该看到：
- ✅ 所有文件已上传
- ✅ README.md 显示在首页
- ✅ 26 个文件
- ✅ 初始提交信息

### 步骤 4: 邀请协作者

1. 在仓库页面，点击 **Settings** （右上角）

2. 左侧菜单选择 **Collaborators**

3. 点击 **Add people**

4. 输入协作者的 GitHub 用户名或邮箱

5. 选择权限级别：
   - **Write** - 可以推送代码（推荐）
   - **Admin** - 完全控制
   - **Read** - 只读访问

6. 发送邀请

### 步骤 5: 协作者接受邀请

协作者需要：
1. 查收 GitHub 邀请邮件
2. 点击 "View invitation"
3. 点击 "Accept invitation"
4. 克隆仓库开始工作

## 👥 协作者工作流程

### 克隆仓库
```bash
git clone https://github.com/YOUR_USERNAME/ppt-beautifier.git
cd ppt-beautifier
```

### 创建虚拟环境并安装依赖
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

### 创建新分支进行开发
```bash
# 创建并切换到新分支
git checkout -b feature/my-new-feature

# 进行修改...

# 添加更改
git add .

# 提交
git commit -m "Add: description of changes"

# 推送到远程
git push origin feature/my-new-feature
```

### 创建 Pull Request
1. 在 GitHub 仓库页面
2. 点击 "Pull requests"
3. 点击 "New pull request"
4. 选择你的分支
5. 填写 PR 描述
6. 点击 "Create pull request"

### 同步主分支最新代码
```bash
# 切换到主分支
git checkout main

# 拉取最新代码
git pull origin main

# 切回你的分支
git checkout feature/my-new-feature

# 合并主分支最新代码
git merge main
```

## 📝 Git 工作流程最佳实践

### 提交信息规范
```bash
# 功能添加
git commit -m "Add: 新增文本替换功能"

# Bug 修复
git commit -m "Fix: 修复样式丢失问题"

# 文档更新
git commit -m "Docs: 更新 README 安装说明"

# 代码重构
git commit -m "Refactor: 优化 PPT 处理逻辑"

# 性能优化
git commit -m "Perf: 提升预览生成速度"

# 测试相关
git commit -m "Test: 添加格式保留测试用例"
```

### 分支命名规范
```bash
feature/description   # 新功能
fix/description       # Bug 修复
docs/description      # 文档更新
refactor/description  # 代码重构
test/description      # 测试相关
```

## 🔒 安全提示

### 不要提交的内容
- ❌ `.venv/` 虚拟环境文件夹（已在 .gitignore）
- ❌ `uploads/` 和 `outputs/` 临时文件（已在 .gitignore）
- ❌ `__pycache__/` 缓存文件（已在 .gitignore）
- ❌ API 密钥和敏感信息
- ❌ 大型二进制文件（除模板文件外）
- ❌ 个人配置文件

### 检查提交内容
```bash
# 查看将要提交的文件
git status

# 查看具体改动
git diff

# 查看暂存区的改动
git diff --staged
```

## 🎯 常用 Git 命令

### 查看状态
```bash
git status              # 查看当前状态
git log                 # 查看提交历史
git log --oneline       # 简洁的提交历史
git branch              # 查看所有分支
git remote -v           # 查看远程仓库
```

### 撤销操作
```bash
git checkout -- file    # 撤销文件修改
git reset HEAD file     # 取消暂存
git commit --amend      # 修改最后一次提交
```

### 分支操作
```bash
git branch name         # 创建分支
git checkout name       # 切换分支
git checkout -b name    # 创建并切换分支
git branch -d name      # 删除分支
git merge branch-name   # 合并分支
```

## 📞 遇到问题？

### 推送被拒绝
```bash
# 先拉取远程更改
git pull origin main --rebase

# 再推送
git push origin main
```

### 合并冲突
```bash
# 1. 打开冲突文件，手动解决冲突
# 2. 标记为已解决
git add conflicted-file

# 3. 完成合并
git commit
```

### 恢复到之前版本
```bash
# 查看提交历史
git log --oneline

# 恢复到特定提交
git reset --hard commit-hash
```

## ✅ 上传完成清单

- [ ] 创建 GitHub 仓库
- [ ] 关联远程仓库
- [ ] 推送代码到 GitHub
- [ ] 验证所有文件已上传
- [ ] 邀请协作者
- [ ] 协作者接受邀请
- [ ] 协作者成功克隆仓库
- [ ] 协作者能正常运行项目

## 🎉 恭喜！

你的项目已成功上传到 GitHub，可以开始协作开发了！

---

**有问题？** 查看 [GitHub 官方文档](https://docs.github.com/)
