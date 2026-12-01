#!/bin/bash
# 泽众竞对分析 · 一键复跑
# 用法：
#   ./run.sh <成交数据.md|.csv> [输出目录] [基准日 YYYY-MM-DD]
# 例：
#   ./run.sh ~/Desktop/泽众线上充值统计.md ./输出 2026-10-29
# 可选环境变量：
#   BASELINE=/path/to/上次facts.json   # 生成与上期的环比
set -euo pipefail

DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
IN="${1:-}"
OUTDIR="${2:-$DIR/输出}"
ASOF="${3:-$(date +%Y-%m-%d)}"

if [ -z "$IN" ]; then
  echo "用法: ./run.sh <成交数据.md|.csv> [输出目录] [基准日 YYYY-MM-DD]" >&2
  exit 1
fi
[ -f "$IN" ] || { echo "找不到输入文件: $IN" >&2; exit 1; }
mkdir -p "$OUTDIR"

export PYTHONPATH="$DIR/scripts"
PY=""
for p in /usr/local/bin/python3 /opt/homebrew/bin/python3 "$(command -v python3 || true)" /usr/bin/python3; do
  [ -n "$p" ] && [ -x "$p" ] || continue
  if "$p" -c "import openpyxl, docx, lxml.etree" >/dev/null 2>&1; then PY="$p"; break; fi
done
if [ -z "$PY" ]; then
  echo "没有找到可用的 Python（需要 lxml + openpyxl + python-docx）。" >&2
  echo "请先执行: pip3 install -r $DIR/requirements.txt" >&2
  exit 1
fi

STAMP="${ASOF//-/}"
BASELINE_ARG=()
[ -n "${BASELINE:-}" ] && [ -f "${BASELINE}" ] && BASELINE_ARG=(--baseline "$BASELINE")

echo "▸ 1/3 计算事实包…"
"$PY" "$DIR/scripts/zfacts.py" --input "$IN" --as-of "$ASOF" \
      --out "$OUTDIR/facts_$STAMP.json" ${BASELINE_ARG[@]+"${BASELINE_ARG[@]}"}

echo "▸ 2/3 生成分析工作簿…"
"$PY" "$DIR/scripts/build_xlsx.py" --facts "$OUTDIR/facts_$STAMP.json" \
      --out "$OUTDIR/泽众竞对分析_$STAMP.xlsx"

echo "▸ 3/3 生成拆解报告…"
"$PY" "$DIR/scripts/build_docx.py" --facts "$OUTDIR/facts_$STAMP.json" \
      --out "$OUTDIR/泽众竞对拆解报告_$STAMP.docx"

echo
echo "✓ 完成，产物在: $OUTDIR"
ls -1 "$OUTDIR" | sed 's/^/   - /'
