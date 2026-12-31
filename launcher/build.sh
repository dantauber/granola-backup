#!/bin/zsh
# Build and sign ~/Applications/Granola Backup.app.
#
# Rebuilding produces a new signature, so macOS will forget the app's
# Full Disk Access; re-add it in System Settings afterwards. Editing
# backup.py does NOT require a rebuild.
#
# The full path to backup.py is compiled into the app, so rebuild if you
# move this folder.
set -euo pipefail

SRC="${0:A:h}"
SCRIPT="${SRC:h}/backup.py"
APP="$HOME/Applications/Granola Backup.app"

if [[ ! -f "$SCRIPT" ]]; then
    echo "build.sh: $SCRIPT not found" >&2
    exit 1
fi

BUILD="$(mktemp -d)"

mkdir -p "$BUILD/Granola Backup.app/Contents/MacOS"
cp "$SRC/Info.plist" "$BUILD/Granola Backup.app/Contents/Info.plist"
clang -O2 -Wall -Wextra -mmacosx-version-min=12.0 -arch arm64 -arch x86_64 \
    "-DSCRIPT=\"$SCRIPT\"" \
    -o "$BUILD/Granola Backup.app/Contents/MacOS/granola-backup" "$SRC/launcher.c"
codesign --force --sign - --identifier com.dtauber.granola-backup \
    "$BUILD/Granola Backup.app"

mkdir -p "$HOME/Applications"
if [[ -d "$APP" ]]; then
    mv "$APP" "$BUILD/previous.app"
fi
mv "$BUILD/Granola Backup.app" "$APP"
codesign --verify --verbose "$APP"
echo "Built $APP"
echo "It runs $SCRIPT"
