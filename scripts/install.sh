#!/usr/bin/env bash
set -euo pipefail

# Safe installer for paper-os Skill (macOS / Linux)
# Runs in dry-run preview mode by default; pass --apply to copy files.
# Overwriting an existing install automatically backs up the old directory first,
# prunes old backups beyond --keep-backups (default 5), and excludes __pycache__ / *.pyc.

APPLY=false
TARGET="claude"
KEEP_BACKUPS=5

usage() {
  echo "Usage: ./scripts/install.sh [--target <claude|codex|antigravity|cursor|all>] [--keep-backups <N>] [--apply]"
  echo "  Default target: claude (aligned with install.ps1). Supports both --target=X and --target X."
}

while [ $# -gt 0 ]; do
  case "$1" in
    --apply)
      APPLY=true
      shift
      ;;
    --target=*)
      TARGET="${1#*=}"
      shift
      ;;
    --target)
      if [ $# -lt 2 ]; then
        echo "[ERROR] --target requires a value" >&2
        usage >&2
        exit 1
      fi
      TARGET="$2"
      shift 2
      ;;
    --keep-backups=*)
      KEEP_BACKUPS="${1#*=}"
      shift
      ;;
    --keep-backups)
      if [ $# -lt 2 ]; then
        echo "[ERROR] --keep-backups requires a value" >&2
        usage >&2
        exit 1
      fi
      KEEP_BACKUPS="$2"
      shift 2
      ;;
    -h|--help)
      usage
      exit 0
      ;;
    *)
      echo "[ERROR] Unknown argument: $1" >&2
      usage >&2
      exit 1
      ;;
  esac
done

if ! [[ "$KEEP_BACKUPS" =~ ^[0-9]+$ ]] || [ "$KEEP_BACKUPS" -lt 1 ]; then
  echo "[ERROR] --keep-backups must be a positive integer (got: $KEEP_BACKUPS)" >&2
  exit 1
fi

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

prune_backups() {
  local bdir="$1"
  local prefix="$2"
  local keep="$3"
  if [ ! -d "$bdir" ]; then
    return
  fi
  local count=0
  local entry
  while IFS= read -r entry; do
    [ -z "$entry" ] && continue
    count=$((count + 1))
    if [ "$count" -gt "$keep" ]; then
      rm -rf "$bdir/$entry"
      echo "  [PRUNE] Removed old backup $bdir/$entry (keeping latest $keep)"
    fi
  done < <(ls -1t "$bdir" 2>/dev/null | grep "^${prefix}_" || true)
}

if [ "$TARGET" = "all" ]; then
  TARGETS=("antigravity" "claude" "codex" "cursor")
else
  TARGETS=("$TARGET")
fi

echo "=== Paper OS Skill Installer ==="
if [ "$APPLY" = true ]; then
  echo "Mode: APPLY (backing up existing installs before copying; keeping latest $KEEP_BACKUPS backups)"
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
        backup_parent="$BACKUP_ROOT/$t"
        mkdir -p "$backup_parent"
        backup_dir="$backup_parent/${sk}_${TIMESTAMP}"
        if [ -e "$backup_dir" ]; then
          backup_dir="${backup_dir}_$$"
        fi
        mv "$dst" "$backup_dir"
        echo "  [BACKUP] Existing $dst -> $backup_dir"
        prune_backups "$backup_parent" "$sk" "$KEEP_BACKUPS"
      fi
      cp -R "$src" "$dst"
      # 清理不应随包安装的 Python 字节码缓存
      find "$dst" -type d -name "__pycache__" -exec rm -rf {} + 2>/dev/null || true
      find "$dst" -type f \( -name "*.pyc" -o -name "*.pyo" \) -delete 2>/dev/null || true
      echo "  [OK] Installed $sk -> $dst"
    else
      if [ -e "$dst" ]; then
        echo "  [DRY-RUN] Would back up existing $dst -> $BACKUP_ROOT/$t/${sk}_${TIMESTAMP}, then copy $sk (excluding __pycache__)"
      else
        echo "  [DRY-RUN] Would copy $sk -> $dst (excluding __pycache__)"
      fi
    fi
  done
done

if [ "$APPLY" = false ]; then
  echo ""
  echo "Next: ./scripts/install.sh --target $TARGET --apply"
fi
