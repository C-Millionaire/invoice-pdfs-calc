#!/bin/bash
# Core tests, then the end-to-end checks on the installed LibreOffice and every version in ~/opt/lo-old, side by side.
cd "$(dirname "$0")"; mkdir -p out; python3 test_core.py || exit 1
pids=(); names=()
run() { GUI=1 NAME=$1 LO=$2 ./run_lo.sh >"out/$1.log" 2>&1 & pids+=($!); names+=("$1"); }
run installed ""
for p in ~/opt/lo-old/*/opt/*/program; do run "$(basename "$(dirname "$p")")" "$p"; done
rc=0; for i in "${!pids[@]}"; do wait "${pids[$i]}" || rc=1; echo "${names[$i]}: $(tail -1 "out/${names[$i]}.log")"; grep -E '^FAIL|^LibreOffice |checks,|Error|Traceback' "out/${names[$i]}.log" | cut -c1-600; done
exit $rc
