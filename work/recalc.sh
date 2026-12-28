#!/bin/bash
# usage: recalc.sh input.xlsx output_dir   (LibreOffice headless recalc via xlsx round-trip)
export LD_LIBRARY_PATH=/tmp/deps/root/usr/lib/x86_64-linux-gnu${LD_LIBRARY_PATH:+:$LD_LIBRARY_PATH}
export HOME=/tmp/lohome
IN="$(realpath "$1")"; OUT="$(realpath -m "$2")"
mkdir -p "$OUT"; rm -f "$OUT/$(basename "$IN")"
/tmp/squashfs-root/AppRun --headless --norestore --convert-to xlsx --outdir "$OUT" "$IN" >/dev/null 2>&1
test -f "$OUT/$(basename "$IN")"
