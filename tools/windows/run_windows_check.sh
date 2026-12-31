#!/bin/bash
# The Windows Excel check, on the Mac. One command does everything:
#   1. rebuild every file into _local/windows-check/run from this checkout
#   2. start or resume the Parallels VM xlpivot-win and wait until it answers
#   3. run tools/windows/excel_check.py inside Windows (through run_check.ps1)
#   4. copy the results to _local/windows-check/results
#   5. print a summary, and exit non-zero on anything other than SAME
#   6. suspend the VM
# Usage: tools/windows/run_windows_check.sh [--seed N] [--random 200]
# The VM and its Excel are set up as described in docs/WINDOWS_CHECK.md.
set -u
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
VM="${XLPIVOT_VM:-xlpivot-win}"
WORK="$ROOT/_local/windows-check"
PY="${PYTHON:-$ROOT/_local/venv/bin/python}"
[ -x "$PY" ] || PY=python3

command -v prlctl >/dev/null || { echo "prlctl not found: Parallels Desktop is not installed"; exit 2; }
prlctl status "$VM" >/dev/null 2>&1 || { echo "No VM called $VM"; exit 2; }

caffeinate -i -w $$ &  # keep the Mac awake while the check runs
suspend_vm() { prlctl suspend "$VM" >/dev/null 2>&1 && echo "VM $VM suspended"; }
trap suspend_vm EXIT

echo "== 1. building the files"
rm -rf "$WORK/run" "$WORK/results" "$WORK/tools"
mkdir -p "$WORK/run" "$WORK/tools"
"$PY" "$ROOT/tools/windows/build_files.py" "$WORK/run" "$@" || { echo "building the files failed"; exit 2; }
cp "$ROOT/tools/windows/excel_check.py" "$ROOT/tools/windows/run_check.ps1" "$WORK/tools/"

echo "== 2. starting $VM"
state="$(prlctl status "$VM" | awk '{print $NF}')"
case "$state" in
  running) ;;
  suspended|paused) prlctl resume "$VM" >/dev/null || prlctl start "$VM" >/dev/null ;;
  *) prlctl start "$VM" >/dev/null ;;
esac
ready=0
for _ in $(seq 1 60); do
  if prlctl exec "$VM" --current-user cmd /c "echo ready" 2>/dev/null | grep -q ready; then ready=1; break; fi
  sleep 5
done
[ "$ready" = 1 ] || { echo "The VM did not answer within 5 minutes. Not checking."; exit 2; }

echo "== 3. running Excel for Windows"
for attempt in 1 2; do
  prlctl exec "$VM" --current-user powershell -NoProfile -ExecutionPolicy Bypass \
    -File '\\Mac\windows-check\tools\run_check.ps1' | tee "$WORK/last-run.log"
  code=${PIPESTATUS[0]}
  [ -f "$WORK/results/results.json" ] && break
  echo "No results on attempt $attempt (exit code $code)."
  sleep 20
done

echo "== 4. results"
[ -f "$WORK/results/results.json" ] || { echo "No results file came back (exit code $code)"; exit 2; }
"$PY" - "$WORK" <<'PY'
import json, sys
work = sys.argv[1]
r = json.load(open(f"{work}/results/results.json"))
b = json.load(open(f"{work}/run/build.json"))
print(f"Excel {r['excel']}, {r['windows']}, {r['machine']}")
print(f"xlpivot {b['xlpivot']}, random seed {b['seed']}")
print("controls:", ", ".join(f"{k}={'yes' if v else 'NO'}" for k, v in r["controls"].items()))
for g, c in sorted(r["groups"].items()):
    print(f"  {g:8}", ", ".join(f"{k} {v}" for k, v in sorted(c.items())))
print("total (controls left out):", ", ".join(f"{k} {v}" for k, v in sorted(r["counts"].items())))
for f in r["files"]:
    if f["status"] != "SAME" and not f["file"].startswith("control__"):
        print(f"  {f['status']}: {f['file']}: {f['details'][:160]}")
PY
exit $code
