#!/bin/bash
# 打包分发版本（排除 node_modules）

cd "/Users/mima0000/Claude Code/word-redactor"

VERSION=$(date +"%Y%m%d")
OUTFILE="/Users/mima0000/Claude Code/word-redactor-${VERSION}.zip"

echo "📦 正在打包..."

find . \
  -not -path "*/node_modules/*" \
  -not -path "*/.git/*" \
  -not -name ".DS_Store" \
  -not -name "*.zip" \
  | zip "$OUTFILE" -@

echo "✅ 打包完成：$OUTFILE"
echo "📁 文件大小：$(du -sh "$OUTFILE" | cut -f1)"
