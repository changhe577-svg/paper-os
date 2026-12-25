#!/usr/bin/env bash
set -euo pipefail

# Safe installer for paper-os Skill (macOS / Linux)
# Runs in dry-run preview mode by default; pass --apply to copy files.
# Overwriting an existing install automatically backs up the old directory first.

APPLY=false
TARGET="claude"

usage() {
  echo "Usage: ./scripts/install.sh [--target=claude|codex|antigravity|cursor|all] [--apply]"
}

for arg in "$@"; do
  case "$arg" in
    --apply) APPLY=true ;;
    --target=*) TARGET="${arg#*=}" ;;
    -h|--help)
      usage
      exit 0
      ;;
    *)
      echo "[ERROR] Unknown argument: $arg" >&2
      usage >&2
      exit 1
      ;;
  esac
done

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SKILLS_ROOT="$(cd "$SCRIPT_DIR/.." && pwd)/skills"
SKILLS=("paper-os")
BACKUP_ROOT="$HOME/.paper-os-backups"
TIMESTAMP="$(date +%Y%m%d_%H%M%S)"

get_dest() {
  case "$1" in
    antigravity) echo "$HOME/.gemini/config/skills" ;;
    claude)      echo "$HOME/.claude/skills" ;;
    codex)       echo "$HOME/.codex/skills" ;;
    cursor)      echo "$HOME/.cursor/skills" ;;
    *) echo "[ERROR] Unknown target: $1" >&2; exit 1 ;;
  esac
}

if [ "$TARGET" = "all" ]; then
  TARGETS=("antigravity" "claude" "codex" "cursor")
else
  TARGETS=("$TARGET")
fi

echo "=== Paper OS Skill Installer ==="
if [ "$APPLY" = true ]; then
  echo "Mode: APPLY (backing up existing installs before copying)"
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
      if [ -e "$dst" ]; then
        backup_dir="$BACKUP_ROOT/$t/${sk}_${TIMESTAMP}"
        mkdir -p "$(dirname "$backup_dir")"
        mv "$dst" "$backup_dir"
        echo "  [BACKUP] Existing $dst -> $backup_dir"
      fi
      cp -R "$src" "$dst"
      echo "  [OK] Installed $sk -> $dst"
    else
      if [ -e "$dst" ]; then
        echo "  [DRY-RUN] Would back up existing $dst -> $BACKUP_ROOT/$t/${sk}_${TIMESTAMP}, then copy $sk"
      else
        echo "  [DRY-RUN] Would copy $sk -> $dst"
      fi
    fi
  done
done

if [ "$APPLY" = false ]; then
  echo ""
  echo "Next: ./scripts/install.sh --target=$TARGET --apply"
fi
