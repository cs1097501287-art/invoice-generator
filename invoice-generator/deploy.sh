#!/bin/bash
# GitHub Pages 部署脚本

echo "🚀 开始部署到 GitHub Pages..."

# 检查是否输入了仓库名
if [ -z "$1" ]; then
    echo "请提供 GitHub 用户名和仓库名，例如："
    echo "./deploy.sh yourusername/invoice-generator"
    exit 1
fi

REPO=$1
REPO_URL="https://github.com/${REPO}.git"

echo "📦 仓库：$REPO"

# 添加所有文件
git add -A

# 创建提交
git commit -m "Deploy to GitHub Pages"

# 添加远程仓库（如果已存在则更新）
git remote remove origin 2>/dev/null || true
git remote add origin $REPO_URL

# 推送到 gh-pages 分支
echo "📤 推送到 GitHub..."
git branch -M gh-pages
git push -u origin gh-pages --force

echo ""
echo "✅ 部署完成！"
echo ""
echo "📍 接下来请执行以下步骤："
echo "1. 在 GitHub 上创建仓库：${REPO}"
echo "2. 访问 https://github.com/${REPO}/settings/pages"
echo "3. 在 Source 中选择 'gh-pages' 分支，点击 Save"
echo ""
echo "🌐 部署后访问地址：https://${REPO%%/*}.github.io/${REPO##*/}/"
