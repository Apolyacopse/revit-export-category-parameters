#!/usr/bin/env bash
# Whole suite: grammar check, then the real script in IronPython 2.7 (as
# Revit 2022) and IronPython 3.4 (as Revit 2025 and 2026) on Mono + Xvfb,
# each run validated by validate.py (CPython, openpyxl, LibreOffice).
#
#   IPY27=/path/IronPython.2.7.12  IPY34=/path/IronPython.3.4.1  OUT=/tmp/cpe \
#       bash run_all.sh [export|ui|all]
#
# The export phase also runs the completeness fixtures (gap_model.py).
#
# Needs: mono, xvfb-run, ImageMagick (import), LibreOffice (soffice),
# python3 with openpyxl and parso==0.7.1.
set -u
HERE="$(cd "$(dirname "$0")" && pwd)"
SCRIPT="$HERE/../AVA_CategoryParameterExport.py"
OUT="${OUT:-/tmp/cpe_tests}"
WHAT="${1:-all}"
export LANG=C.UTF-8 LC_ALL=C.UTF-8
status=0

echo "== grammar (Python 2.7 and 3.4, parso)"
python3 - "$SCRIPT" <<'PY' || status=1
import io, sys, parso
src = io.open(sys.argv[1], encoding="utf-8").read()
bad = 0
for v in ("2.7", "3.4"):
    g = parso.load_grammar(version=v)
    errs = list(g.iter_errors(g.parse(src)))
    print(" ", v, "OK" if not errs else [(e.start_pos, e.message) for e in errs[:5]])
    bad += len(errs)
sys.exit(1 if bad else 0)
PY
echo "== runtime traps (direct IntegerValue, open(encoding=), nonlocal, pyrevit, f-strings)"
if grep -nE "^[^#]*\.IntegerValue\b" "$SCRIPT" | grep -vE "int\(eid\.IntegerValue\)|\"IntegerValue\"" ; then status=1; fi
if grep -nE "\bopen\([^)]*encoding=|\bnonlocal\b|import pyrevit|from pyrevit" "$SCRIPT"; then status=1; fi

run_one () {   # label ipy_exe ipy_lib revit_version
  local label="$1" exe="$2" lib="$3" ver="$4" d="$OUT/$1"
  rm -rf "$d"; mkdir -p "$d"
  export IRONPYTHONPATH="$lib" AVA_REVIT="$ver" HOME="$d"
  if [ "$WHAT" != "ui" ]; then
    echo "== $label export (Revit $ver)"
    timeout 900 mono "$exe" "$HERE/run_ipy.py" export "$d" > "$d/export.log" 2>&1 \
      || { echo "  export phase failed"; tail -20 "$d/export.log"; status=1; return; }
    python3 "$HERE/validate.py" "$d" > "$d/validate.txt" 2>&1 || status=1
    grep -E "FAILS|FAIL " "$d/validate.txt" | head -20
    mkdir -p "$d/gaps"
    timeout 300 mono "$exe" "$HERE/run_ipy.py" gaps "$d/gaps" \
      > "$d/gaps.log" 2>&1 || { tail -20 "$d/gaps.log"; status=1; }
    python3 "$HERE/validate_gaps.py" "$d/gaps" || status=1
  fi
  if [ "$WHAT" != "export" ]; then
    echo "== $label ui (Revit $ver)"
    timeout 600 xvfb-run -a -s "-screen 0 1920x1080x24" mono "$exe" \
      "$HERE/run_ipy.py" ui "$d" > "$d/ui.log" 2>&1 \
      || { echo "  ui phase failed"; tail -20 "$d/ui.log"; status=1; }
    tail -1 "$d/ui.log"
  fi
}

run_one ipy27_rvt2022 "$IPY27/net45/ipy.exe"  "$IPY27/Lib" 2022
run_one ipy34_rvt2025 "$IPY34/net462/ipy.exe" "$IPY34/lib" 2025
run_one ipy34_rvt2026 "$IPY34/net462/ipy.exe" "$IPY34/lib" 2026
echo "== overall: $([ $status -eq 0 ] && echo PASS || echo FAIL)"
exit $status
