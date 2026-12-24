#!/usr/bin/env bash
set -euo pipefail

# Safe installer for Personal Agent Skills (macOS / Linux)
# Runs in dry-run preview mode by default; pass --apply to copy files.

APPLY=false
TARGET="claude"

for arg in "$@"; do
  case "$arg" in
    --apply) APPLY=true ;;
    --target=*) TARGET="${arg#*=}" ;;
    -h|--help)
      echo "Usage: ./scripts/install.sh [--target=claude|codex|antigravity|cursor|all] [--apply]"
      exit 0
      ;;
  esac
done

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SKILLS_ROOT="$(cd "$SCRIPT_DIR/.." && pwd)/skills"
SKILLS=("my-collab-protocol" "zero-format-loss-docx" "multi-model-triage" "course-cram-distiller")

get_dest() {
  case "$1" in
    antigravity) echo "$HOME/.gemini/config/skills" ;;
    claude)      echo "$HOME/.claude/skills" ;;
    codex)       echo "$HOME/.codex/skills" ;;
    cursor)      echo "$HOME/.cursor/skills" ;;
    *) echo "Unknown target: $1" >&2; exit 1 ;;
  esac
}

if [ "$TARGET" = "all" ]; then
  TARGETS=("antigravity" "claude" "codex" "cursor")
else
  TARGETS=("$TARGET")
fi

echo "=== Personal Agent Skills Installer ==="
if [ "$APPLY" = true ]; then
  echo "Mode: APPLY (copying files)"
else
  echo "Mode: DRY-RUN (read-only preview; pass --apply to install)"
fi

for t in "${TARGETS[@]}"; do
  dest_root="$(get_dest "$t")"
  echo ""
  echo "[Target: $t] -> $dest_root"
  for sk in "${SKILLS[@]}"; do
    src="$SKILLS_ROOT/$sk"
    dst="$dest_root/$sk"
    if [ ! -f "$src/SKILL.md" ]; then
      echo "  [WARN] Missing $src/SKILL.md"
      continue
    fi
    if [ "$APPLY" = true ]; then
      mkdir -p "$dest_root"
      rm -rf "$dst"
      cp -R "$src" "$dst"
      echo "  [OK] Installed $sk -> $dst"
    else
      echo "  [DRY-RUN] Would copy $sk -> $dst"
    fi
  done
done

if [ "$APPLY" = false ]; then
  echo ""
  echo "Next: ./scripts/install.sh --target=$TARGET --apply"
fi
