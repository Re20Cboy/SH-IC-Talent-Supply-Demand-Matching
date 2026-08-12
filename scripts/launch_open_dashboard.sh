#!/bin/zsh
set -u

SCRIPT_DIR="${0:A:h}"
PROJECT_ROOT="${SCRIPT_DIR:h}"
OUTPUT_DIR="$PROJECT_ROOT/outputs"
DASHBOARD="$OUTPUT_DIR/demo_report.html"

if [ -f "$DASHBOARD" ]; then
  open "$DASHBOARD"
  open "$OUTPUT_DIR"
else
  open "$PROJECT_ROOT"
fi
