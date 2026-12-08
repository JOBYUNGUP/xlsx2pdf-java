#!/bin/sh
# 개발용: HTML을 Edge headless로 캡처 (shot.sh 입력.html 출력.png [폭] [높이])
IN=$(cygpath -w "$(realpath "$1")")
OUT=$(cygpath -w "$(realpath -m "$2")")
W=${3:-1200}; H=${4:-800}
"/c/Program Files (x86)/Microsoft/Edge/Application/msedge.exe" --headless=new --disable-gpu --hide-scrollbars \
  --force-device-scale-factor=1 --window-size=$W,$H --screenshot="$OUT" "file:///$IN" >/dev/null 2>&1
