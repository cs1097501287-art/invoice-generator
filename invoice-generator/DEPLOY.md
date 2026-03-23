# 📦 发票生成系统 - GitHub Pages 部署指南

## 快速部署步骤

### 方法一：使用部署脚本（推荐）

```bash
# 1. 进入目录
cd /Users/ginger3/.qwen/tmp/invoice-generator

# 2. 给脚本执行权限
chmod +x deploy.sh

# 3. 运行部署脚本（替换为你的 GitHub 用户名和仓库名）
./deploy.sh yourusername/invoice-generator
```

### 方法二：手动部署

```bash
# 1. 进入目录
cd /Users/ginger3/.qwen/tmp/invoice-generator

# 2. 初始化 git
git init
git add -A
git commit -m "Initial commit"

# 3. 创建 gh-pages 分支
git branch -M gh-pages

# 4. 添加远程仓库（替换为你的 GitHub 用户名和仓库名）
git remote add origin https://github.com/YOUR_USERNAME/invoice-generator.git

# 5. 推送
git push -u origin gh-pages --force
```

## GitHub 设置

### 1. 创建仓库
1. 访问 https://github.com/new
2. 仓库名：`invoice-generator`
3. 设为公开（Public）
4. 点击 "Create repository"

### 2. 启用 GitHub Pages
1. 进入仓库 → Settings → Pages
2. Source 选择 `gh-pages` 分支
3. 点击 Save

### 3. 访问你的网站
部署完成后，访问：
```
https://YOUR_USERNAME.github.io/invoice-generator/
```

## 其他部署选项

### Netlify Drop（最简单，无需代码）
1. 访问 https://app.netlify.com/drop
2. 将 `invoice-generator` 文件夹拖入页面
3. 立即生成可分享链接

### Vercel
1. 访问 https://vercel.com
2. 导入 GitHub 仓库
3. 自动部署

## 更新网站

修改文件后，运行：
```bash
cd /Users/ginger3/.qwen/tmp/invoice-generator
git add -A
git commit -m "Update"
git push
```

## 注意事项

- ✅ 所有文件都是静态 HTML/JS，无需服务器
- ✅ GitHub Pages 完全免费
- ✅ 支持自定义域名
- ⚠️ 数据存储在用户浏览器本地（localStorage）
