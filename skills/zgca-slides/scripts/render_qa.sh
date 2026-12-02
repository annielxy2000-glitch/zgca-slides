#!/usr/bin/env bash
# render_qa.sh — Convert a .pptx file to per-slide PNGs for Visual QA.
# Handles sandboxed LibreOffice safely using an isolated /tmp profile.
#
# Usage:
#   bash render_qa.sh <input.pptx> [output_dir] [dpi]

set -euo pipefail

if [ $# -lt 1 ]; then
  echo "Usage: bash render_qa.sh <input.pptx> [output_dir] [dpi]" >&2
  exit 1
fi

INPUT_PPTX="$1"
OUT_DIR="${2:-/tmp/zgca_qa_slides}"
DPI="${3:-150}"

if [ ! -f "$INPUT_PPTX" ]; then
  echo "Error: PPTX file not found: $INPUT_PPTX" >&2
  exit 1
fi

if ! command -v soffice >/dev/null 2>&1; then
  echo "Error: LibreOffice (soffice) not found. Install via: brew install --cask libreoffice" >&2
  exit 1
fi

if ! command -v pdftoppm >/dev/null 2>&1; then
  echo "Error: Poppler (pdftoppm) not found. Install via: brew install poppler" >&2
  exit 1
fi

mkdir -p "$OUT_DIR"
rm -f "$OUT_DIR"/slide-*.png "$OUT_DIR"/*.pdf

BASE_NAME="$(basename "$INPUT_PPTX" .pptx)"
LO_PROFILE="/tmp/lo_profile_zgca_$$"
trap 'rm -rf "$LO_PROFILE"' EXIT

# Ensure macOS CJK fonts are visible to LibreOffice even inside sandboxed runs
mkdir -p "$LO_PROFILE/user/fonts"
for font_path in \
  "/System/Library/Fonts/Hiragino Sans GB.ttc" \
  "/System/Library/Fonts/STHeiti Medium.ttc" \
  "/System/Library/Fonts/STHeiti Light.ttc"; do
  if [ -f "$font_path" ]; then
    ln -sf "$font_path" "$LO_PROFILE/user/fonts/" 2>/dev/null || cp "$font_path" "$LO_PROFILE/user/fonts/"
  fi
done

HOME=/tmp soffice \
  -env:UserInstallation="file://$LO_PROFILE" \
  --headless \
  --convert-to pdf \
  --outdir "$OUT_DIR" \
  "$INPUT_PPTX" >/dev/null

PDF_PATH="$OUT_DIR/${BASE_NAME}.pdf"
if [ ! -f "$PDF_PATH" ]; then
  echo "Error: PDF conversion failed for $INPUT_PPTX" >&2
  exit 1
fi

pdftoppm -png -r "$DPI" "$PDF_PATH" "$OUT_DIR/slide"

echo "Rendered slides:"
ls -1 "$OUT_DIR"/slide-*.png
