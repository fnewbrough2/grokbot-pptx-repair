#!/usr/bin/env bash
# Install the PowerPoint pre-delivery checker, optional Open XML validator, and Grok Bot skill.
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
WITH_DOTNET=0
SKILL_DIR=""
SKILL_DIR_SET=0
BIN_DIR="${HOME}/.local/bin"
DEFAULT_SKILL_DIR="/home/box/agent-data/workflows/pptx-repair-check"

usage() {
  cat <<EOF
Usage: ./install.sh [--with-dotnet] [--skill-dir DIR] [--bin-dir DIR]

Installs the Python dependencies (lxml, python-pptx) and links the CLI scripts
into ~/.local/bin (or --bin-dir). When dotnet is on PATH, also builds
ooxml-validate/. Pass --with-dotnet to require that build.

On a Grok Bot computer (when /home/box/agent-data exists) the pptx-repair-check
skill is copied to:
  ${DEFAULT_SKILL_DIR}/SKILL.md
Pass --skill-dir to copy SKILL.md into a different directory.
EOF
}

while [[ $# -gt 0 ]]; do
  case "$1" in
    --with-dotnet)
      WITH_DOTNET=1
      shift
      ;;
    --skill-dir)
      SKILL_DIR="${2:?--skill-dir requires a directory}"
      SKILL_DIR_SET=1
      shift 2
      ;;
    --bin-dir)
      BIN_DIR="${2:?--bin-dir requires a directory}"
      shift 2
      ;;
    -h|--help)
      usage
      exit 0
      ;;
    *)
      echo "unknown option: $1" >&2
      usage >&2
      exit 2
      ;;
  esac
done

if ! command -v python3 >/dev/null 2>&1; then
  echo "python3 is required." >&2
  exit 1
fi

echo "Installing Python dependencies..."
if ! python3 -m pip install --user -r "$ROOT/requirements.txt"; then
  python3 -m pip install --user --break-system-packages -r "$ROOT/requirements.txt"
fi

mkdir -p "$BIN_DIR"
for script in pptx_repair.py pptx_check.py pptx_package_fix.py pptx_nomotion.py; do
  chmod +x "$ROOT/$script"
  ln -sfn "$ROOT/$script" "$BIN_DIR/$script"
done
echo "CLI scripts linked in ${BIN_DIR}:"
echo "  pptx_repair.py check|fix|nomotion"
case ":${PATH}:" in
  *":${BIN_DIR}:"*)
    echo "pptx_repair.py is on PATH."
    ;;
  *)
    echo "Add the CLI to your PATH:"
    echo "  export PATH=\"${BIN_DIR}:\$PATH\""
    ;;
esac

build_validator() {
  echo "Building ooxml-validate..."
  (cd "$ROOT/ooxml-validate" && dotnet build -c Release -o bin)
}

if [[ "$SKILL_DIR_SET" -eq 1 ]]; then
  dest="$SKILL_DIR"
elif [[ -d "/home/box/agent-data" ]]; then
  dest="$DEFAULT_SKILL_DIR"
else
  dest=""
fi

if [[ -n "$dest" ]]; then
  mkdir -p "$dest"
  cp "$ROOT/skills/pptx-repair-check/SKILL.md" "$dest/SKILL.md"
  echo "Installed skill: ${dest}/SKILL.md"
else
  echo "Skill install skipped (not a Grok Bot computer)."
  echo "Re-run with --skill-dir DIR to copy the skill somewhere else."
fi

dotnet_status=0
if command -v dotnet >/dev/null 2>&1; then
  build_validator || dotnet_status=$?
elif [[ "$WITH_DOTNET" -eq 1 && -x "${HOME}/.dotnet/dotnet" ]]; then
  export PATH="${HOME}/.dotnet:${PATH}"
  export DOTNET_ROOT="${HOME}/.dotnet"
  build_validator || dotnet_status=$?
elif [[ "$WITH_DOTNET" -eq 1 ]]; then
  echo "dotnet was not found. Install the .NET 8 SDK, then re-run ./install.sh --with-dotnet." >&2
  echo "  curl -sSL https://dot.net/v1/dotnet-install.sh | bash -s -- --channel 8.0 --install-dir \"\$HOME/.dotnet\"" >&2
  echo "  export PATH=\"\$HOME/.dotnet:\$PATH\"" >&2
  dotnet_status=1
else
  echo "dotnet not found; skipping the optional Open XML SDK validator."
  echo "Python checks still run. See README.md to build the validator later."
fi

if [[ "$dotnet_status" -ne 0 ]]; then
  if [[ "$WITH_DOTNET" -eq 1 ]]; then
    exit "$dotnet_status"
  fi
  echo "Open XML SDK validator build failed; the Python checks are still installed." >&2
fi

echo "Done."
