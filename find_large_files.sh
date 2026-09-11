#!/usr/bin/env bash
# 找出当前目录（含子目录）下超过 100MB 的文件，GitHub 单文件上限为 100MB
# 用法：bash find_large_files.sh [阈值MB，默认 100]

LIMIT_MB="${1:-100}"
LIMIT_BYTES=$((LIMIT_MB * 1024 * 1024))

echo "正在查找超过 ${LIMIT_MB}MB 的文件..."

found=0
while IFS= read -r -d '' file; do
    size=$(stat -c %s "$file" 2>/dev/null)
    if [ -n "$size" ] && [ "$size" -gt "$LIMIT_BYTES" ]; then
        size_mb=$(awk "BEGIN{printf \"%.2f\", $size/1024/1024}")
        echo "$size_mb MB  $file"
        found=1
    fi
done < <(find . -type f -print0)

if [ "$found" -eq 0 ]; then
    echo "没有发现超过 ${LIMIT_MB}MB 的文件。"
fi
