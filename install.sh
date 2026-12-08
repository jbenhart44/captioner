#!/usr/bin/env bash
# captioner install — put captioner in the Claude Code skills directory.
#
# From a downloaded release (zip):   bash captioner-<version>/install.sh
#   copies the folder, so the download can be deleted afterwards.
# From a git checkout:               cd captioner && bash install.sh
#   links to the checkout, so `git checkout <tag>` updates the skill; keep the checkout.
#
# Then restart Claude Code and run:  /captioner <path-to-deck-or-folder>
set -euo pipefail

SKILLS_DIR="${CLAUDE_SKILLS_DIR:-$HOME/.claude/skills}"
REPO_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
TARGET="$SKILLS_DIR/captioner"

if [ -d "$REPO_DIR/.git" ]; then MODE="link"; else MODE="copy"; fi

echo "captioner installer"
echo "  source : $REPO_DIR"
echo "  target : $TARGET"
echo "  method : $MODE ($([ "$MODE" = link ] && echo 'git checkout: keep this folder' || echo 'release download: you can delete this folder afterwards'))"
echo
echo "This installer touches exactly one path on your system:"
echo "  $TARGET"
echo "If a captioner install already exists there it is replaced (announced below)."
echo "Nothing outside that one path is read, written, or deleted."
echo

mkdir -p "$SKILLS_DIR"
REPO_CANON="$(cd "$REPO_DIR" && pwd -P)"
TARGET_CANON=""
if [ -e "$TARGET" ]; then TARGET_CANON="$(cd "$TARGET" && pwd -P)"; fi

if [ "$TARGET_CANON" = "$REPO_CANON" ]; then
  echo "  note   : $TARGET is already this folder; nothing to do"
else
  if [ -e "$TARGET" ] || [ -L "$TARGET" ]; then
    echo "  action : removing the existing $TARGET before installing"
    rm -rf "$TARGET"
  fi
  if [ "$MODE" = link ]; then
    ln -s "$REPO_DIR" "$TARGET"
    echo "  linked : $TARGET -> $REPO_DIR"
  else
    cp -R "$REPO_DIR" "$TARGET"
    echo "  copied : $REPO_DIR -> $TARGET"
  fi
fi

echo
echo "Checking Python packages (python3 = $(command -v python3 || echo 'NOT FOUND'))..."
MISSING=0
for mod in pptx:python-pptx lxml:lxml PIL:Pillow; do
  if python3 -c "import ${mod%%:*}" 2>/dev/null; then
    echo "  ${mod##*:} : OK"
  else
    echo "  ${mod##*:} : MISSING"; MISSING=1
  fi
done
if python3 -c "import spellchecker" 2>/dev/null; then
  echo "  pyspellchecker : OK (optional, for --spellcheck)"
else
  echo "  pyspellchecker : not installed (optional, only for --spellcheck)"
fi
if [ "$MISSING" -eq 1 ]; then
  echo
  echo "  Install the missing packages with:"
  echo "    python3 -m pip install -r \"$TARGET/requirements.txt\""
  echo "  If pip refuses with 'externally-managed-environment', add:  --user --break-system-packages"
fi

echo
echo "Done. Restart Claude Code, then run:  /captioner <path-to-.pptx-or-folder>"
