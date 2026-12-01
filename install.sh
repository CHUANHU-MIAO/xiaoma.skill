#!/usr/bin/env bash
# 把 xiaoma.skill 安装到豆包办公的用户技能目录
set -euo pipefail

SKILL_NAME="xiaoma"
SRC_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

# 允许通过环境变量覆盖目标目录
DEST_ROOT="${SKILL_DIR:-}"

if [ -z "$DEST_ROOT" ]; then
  for candidate in \
    "$HOME/.doubao/agent_mode/workspace/.user_skills" \
    "/home/user/.doubao/agent_mode/workspace/.user_skills" \
    "$USERPROFILE/.doubao/agent_mode/workspace/.user_skills" \
    "$HOME/.doubao/agent_mode/workspace/.skills"
  do
    if [ -d "$candidate" ]; then
      DEST_ROOT="$candidate"
      break
    fi
  done
fi

if [ -z "$DEST_ROOT" ]; then
  echo "未找到技能目录，请手动指定："
  echo "  SKILL_DIR=~/.doubao/agent_mode/workspace/.user_skills bash install.sh"
  exit 1
fi

DEST="$DEST_ROOT/$SKILL_NAME"

if [ -e "$DEST" ]; then
  echo "目标已存在：$DEST"
  read -r -p "覆盖安装？(y/N) " ans
  case "$ans" in
    y|Y) rm -rf "$DEST" ;;
    *) echo "已取消"; exit 0 ;;
  esac
fi

mkdir -p "$DEST"
cp -R "$SRC_DIR/SKILL.md" "$SRC_DIR/references" "$SRC_DIR/scripts" "$DEST/"

echo "已安装到：$DEST"
echo
echo "检查依赖："
if python3 -c "import docx" 2>/dev/null; then
  echo "  python-docx 已安装 ✓"
else
  echo "  未安装 python-docx，跑脚本前请执行：pip install python-docx"
fi

echo
echo "自检："
python3 "$DEST/scripts/audit_docx.py" --help >/dev/null 2>&1 && echo "  audit_docx.py 可运行 ✓" || echo "  audit_docx.py 需要 python-docx"
echo
echo "完成。新开一个会话，技能列表里出现 xiaoma 即可使用。"
