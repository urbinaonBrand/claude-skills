#!/bin/bash
# Symlinks all .md skills from this repo into ~/.claude/commands/
# Run after cloning or adding new skills

SKILLS_DIR="$(cd "$(dirname "$0")" && pwd)/skills"
TARGET_DIR="$HOME/.claude/commands"

mkdir -p "$TARGET_DIR"

count=0
for file in "$SKILLS_DIR"/**/*.md; do
  [ -f "$file" ] || continue
  name=$(basename "$file")
  ln -sf "$file" "$TARGET_DIR/$name"
  echo "  Linked: $name"
  count=$((count + 1))
done

echo ""
echo "Installed $count skills to $TARGET_DIR"
