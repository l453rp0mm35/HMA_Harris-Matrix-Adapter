#!/bin/bash
# Creates a shortcut "HMA" with icon on the desktop (macOS, Linux; Linux: also in the application menu).
# macOS: double-click in Finder. Linux: bash Create_Shortcut.command
ROOT="$(cd "$(dirname "$0")" && pwd)" || exit 1
chmod +x "$ROOT/HMA.command"
if [ "$(uname)" = "Darwin" ]; then
  LINK="$HOME/Desktop/HMA.command"
  printf '#!/bin/bash\nexec %q\n' "$ROOT/HMA.command" > "$LINK" || exit 1
  chmod +x "$LINK"
  # give the shortcut the HMA icon (not essential: without it, the shortcut has the standard icon)
  osascript - "$ROOT/icon/HMA_icon.png" "$LINK" >/dev/null 2>&1 <<'AS'
use framework "AppKit"
on run {pic, target}
  set img to current application's NSImage's alloc()'s initWithContentsOfFile:pic
  current application's NSWorkspace's sharedWorkspace()'s setIcon:img forFile:target options:0
end run
AS
  echo "The shortcut \"HMA\" was created on the desktop."
  exit 0
fi
DESK="$(xdg-user-dir DESKTOP 2>/dev/null)"
[ -d "$DESK" ] || DESK="$HOME/Desktop"
MENU="${XDG_DATA_HOME:-$HOME/.local/share}/applications"
mkdir -p "$MENU"
CMD=$(printf '%s' "$ROOT/HMA.command" | sed 's/[\\"`$]/\\&/g; s/\\/\\\\/g; s/%/%%/g')
for DIR in "$MENU" "$DESK"; do
  [ -d "$DIR" ] || continue
  cat > "$DIR/HMA.desktop" <<EOF
[Desktop Entry]
Type=Application
Name=HMA
Comment=HMA - Harris Matrix Adapter
Exec=bash "$CMD"
Icon=$ROOT/icon/HMA_icon.png
Terminal=false
Categories=Education;Science;
EOF
  chmod +x "$DIR/HMA.desktop"
done
gio set "$DESK/HMA.desktop" metadata::trusted true >/dev/null 2>&1
echo "The shortcut \"HMA\" was created in the application menu and, if there is one, on the desktop."
echo "If the desktop icon does not start: right-click it and choose \"Allow Launching\"."
