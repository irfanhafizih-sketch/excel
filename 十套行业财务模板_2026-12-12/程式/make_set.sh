#!/bin/bash
# make_set.sh <行业> : build 示范版 and 空白版 into ../<folder>/, merged copies into $SCR/<行业>_*.xlsx, then the two-file link checks
set -e
IND=$1
SCR=${SCR:-/tmp/claude-0/s/965542318603/scratchpad/ten/full}
RECALC=/mnt/skills/public/xlsx/scripts/recalc.py
HERE=$(cd "$(dirname "$0")" && pwd)
FOLDER=$(cd "$HERE" && IND=$IND python3 -c "from layout import CFG; print(CFG['folder'])")
OUT="${OUT_BASE:-$HERE/..}/$FOLDER"
mkdir -p "$OUT/示范版" "$OUT/空白版" "$SCR"
cd "$HERE"
IND=$IND python3 -B build.py $IND "$OUT/示范版" $RECALC --demo --merged "$SCR/${IND}_demo.xlsx" 2>&1 | grep -v "UserWarning\|warn(f"
IND=$IND python3 -B build.py $IND "$OUT/空白版" $RECALC --merged "$SCR/${IND}_blank.xlsx" 2>&1 | grep -v "UserWarning\|warn(f"
REP=$(cd "$HERE" && IND=$IND python3 -c "from layout import REPORT_FILE; print(REPORT_FILE)")
shift
IND=$IND python3 -B linkcheck.py "$OUT/示范版/$REP" "$SCR/${IND}_demo.xlsx" "$@" 2>&1 | grep -v "^XX" | tail -12
IND=$IND python3 -B linkcheck.py "$OUT/空白版/$REP" "$SCR/${IND}_blank.xlsx" 2>&1 | grep -v "^XX" | tail -6
