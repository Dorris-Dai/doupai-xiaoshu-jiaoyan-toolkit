#!/usr/bin/env bash
# 安装到豆包 Skill 目录；先备份旧版，再整目录复制。
set -euo pipefail

SRC="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
NAME="math-lesson-plan-template"

case "$(uname -s)" in
  Darwin)
    DEST="$HOME/Library/Application Support/Doubao/Default/.doubao/agent_mode/workspace/.user_skills/$NAME"
    ;;
  Linux)
    if [ -d "$HOME/.doubao/agent_mode/workspace/.user_skills" ]; then
      DEST="$HOME/.doubao/agent_mode/workspace/.user_skills/$NAME"
    else
      DEST="$HOME/Library/Application Support/Doubao/Default/.doubao/agent_mode/workspace/.user_skills/$NAME"
    fi
    ;;
  *)
    echo "Windows 请用 install.ps1，或手动复制到 %LOCALAPPDATA%\\Doubao\\Default\\.doubao\\agent_mode\\workspace\\.user_skills\\$NAME" >&2
    exit 1
    ;;
esac

mkdir -p "$(dirname "$DEST")"

if [ -d "$DEST" ]; then
  BAK="${DEST}.bak.$(date +%Y%m%d%H%M%S)"
  mv "$DEST" "$BAK"
  echo "已备份旧版：$BAK"
fi

mkdir -p "$DEST"
cp -R "$SRC/SKILL.md" "$SRC/references" "$SRC/scripts" "$SRC/assets" "$DEST/"
cp "$SRC/VERSION" "$SRC/README.md" "$SRC/CHANGELOG.md" "$SRC/NOTICE.md" "$DEST/" 2>/dev/null || true
cp "$SRC/MANIFEST.sha256" "$DEST/" 2>/dev/null || true

echo "安装完成：$DEST"
echo "校验：$(ls "$DEST" | tr '\n' ' ')"
