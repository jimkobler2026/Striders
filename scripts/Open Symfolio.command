#!/bin/zsh
# Builds Symfolio if needed, then opens it.
set -euo pipefail
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
APP="$ROOT/Symfolio.app"
BIN="$APP/Contents/MacOS/Symfolio"
SRC="$ROOT/scripts/strider_share.swift"
PLIST="$ROOT/scripts/StriderShareInfo.plist"
export PATH="/usr/bin:/bin:/usr/sbin:/sbin:/opt/homebrew/bin:/usr/local/bin:${PATH:-}"

if [[ ! -x "$BIN" || "$SRC" -nt "$BIN" || "$PLIST" -nt "$APP/Contents/Info.plist" ]]; then
  mkdir -p "$APP/Contents/MacOS"
  if [[ -x /usr/bin/swiftc ]]; then
    SWIFT=(/usr/bin/swiftc)
  else
    SWIFT=("$(xcrun -f swiftc)")
  fi
  "${SWIFT[@]}" -parse-as-library -o "$BIN" "$SRC"
  cp "$PLIST" "$APP/Contents/Info.plist"
fi

open "$APP"
