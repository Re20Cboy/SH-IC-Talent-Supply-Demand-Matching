#!/bin/zsh
set -u

SCRIPT_DIR="${0:A:h}"
PROJECT_ROOT="${SCRIPT_DIR:h}"
BUNDLED_PYTHON="$HOME/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3"
PYTHON="${SH_IC_PYTHON:-$BUNDLED_PYTHON}"
OUTPUT_DIR="$PROJECT_ROOT/outputs"
LOG="$OUTPUT_DIR/run_latest.log"
DASHBOARD="$OUTPUT_DIR/demo_report.html"

mkdir -p "$OUTPUT_DIR"

if [ ! -x "$PYTHON" ]; then
  PYTHON="$(command -v python3 || true)"
fi

if [ -z "$PYTHON" ] || [ ! -x "$PYTHON" ]; then
  echo "未找到 Python 3，请先安装 Python 3.10 或更高版本。" > "$LOG"
  open "$LOG"
  exit 1
fi

cd "$PROJECT_ROOT" || exit 1

{
  echo "Started: $(date '+%Y-%m-%d %H:%M:%S')"
  echo "Project: $PROJECT_ROOT"
  "$PYTHON" scripts/run_demo.py
  RUN_STATUS=$?
  echo "Finished: $(date '+%Y-%m-%d %H:%M:%S')"
  echo "Exit status: $RUN_STATUS"
} > "$LOG" 2>&1

if [ "$RUN_STATUS" -eq 0 ] && [ -f "$DASHBOARD" ]; then
  open "$DASHBOARD"
  open "$OUTPUT_DIR"
else
  open "$LOG"
fi

exit "$RUN_STATUS"
