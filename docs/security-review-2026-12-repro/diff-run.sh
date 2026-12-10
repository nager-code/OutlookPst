#!/bin/bash
# Run one reader on one file, capped: 1 GiB managed heap (.NET) / 2 GB virtual (native), 60 s wall, kill above 3 GiB RSS.
export PATH=/root/.dotnet:$PATH DOTNET_ROOT=/root/.dotnet DOTNET_CLI_TELEMETRY_OPTOUT=1 DOTNET_NOLOGO=1
reader="$1"; file="$2"; H=/tmp/claude-0/s/398643590121/scratchpad/harness
outcome=""; logf=$(mktemp)
start=$(date +%s.%N)
case "$reader" in
  outlookpst|xstreader)
    DOTNET_GCHeapHardLimit=0x40000000 dotnet exec "$H/bin/Release/net10.0/harness.dll" "$reader" "$file" >"$logf" 2>&1 &
    pid=$! ;;
  readpst)
    od=$(mktemp -d)
    ( ulimit -v 2000000; readpst -o "$od" -q -e "$file" >"$logf" 2>&1 ) &
    pid=$! ;;
esac
peak=0
while kill -0 $pid 2>/dev/null; do
  now=$(date +%s.%N)
  if awk "BEGIN{exit !($now-$start>60)}"; then kill -9 $pid 2>/dev/null; outcome="TIMEOUT"; break; fi
  hwm=$(grep -s VmHWM /proc/$pid/status | awk '{print $2}')
  [ -n "$hwm" ] && [ "$hwm" -gt "$peak" ] && peak=$hwm
  if [ -n "$hwm" ] && [ "$hwm" -gt 3145728 ]; then kill -9 $pid 2>/dev/null; outcome="KILLED>3GiB"; break; fi
  sleep 0.05
done
wait $pid 2>/dev/null; rc=$?
end=$(date +%s.%N); wall=$(awk "BEGIN{printf \"%.1f\", $end-$start}")
[ -z "$outcome" ] && case $rc in
  0) outcome="OK: $(grep -a -m1 -oE 'items=[0-9]+' "$logf" || echo ok)";;
  137) outcome="KILLED(OOM/signal)";;
  134) outcome="ABORT/StackOverflow";;
  139) outcome="SEGFAULT";;
  *) first=$(grep -a -m1 -E 'THROW|rror|xception|annot|Abort' "$logf" | head -1 | cut -c1-80); outcome="exit=$rc ${first:-$(head -c80 $logf)}";;
esac
printf "%-11s %-30s %7sMiB %6ss  %s\n" "$reader" "$(basename "$file")" "$((peak/1024))" "$wall" "$outcome"
rm -f "$logf"; [ -n "$od" ] && rm -rf "$od"
