#!/bin/bash
# Deck Shortcuts - one-line installer for PowerPoint for Mac.
#
#   curl -fsSL https://SITE/install.sh | bash -s -- https://SITE/
#
# Downloads the add-in manifest from the site, fills in the site's address and
# puts it in PowerPoint's add-in folder:
#   ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef
# Nothing else on the Mac is changed. Remove it again with uninstall.sh.

set -euo pipefail

BASE="${1:-}"
if [ -z "$BASE" ]; then
  echo "Give the site address after the command, e.g.:"
  echo "  curl -fsSL https://SITE/install.sh | bash -s -- https://SITE/"
  exit 1
fi
BASE="$(printf '%s' "$BASE" | tr -d '[:space:]')"
BASE="${BASE%index.html}"
BASE="${BASE%/}/"
case "$BASE" in
  https://*) ;;
  *) echo "The address must start with https://"; exit 1 ;;
esac
if [ "$(uname)" != "Darwin" ]; then
  echo "This installer is for PowerPoint for Mac."
  exit 1
fi

echo "Installing Deck Shortcuts from $BASE"
TMP="$(mktemp)"
trap 'rm -f "$TMP"' EXIT
if ! curl -fsSL --max-time 30 "${BASE}manifest.template.xml" -o "$TMP"; then
  echo "Couldn't download ${BASE}manifest.template.xml. Check the address and your connection."
  exit 1
fi
if ! grep -q "{{BASE_URL}}" "$TMP"; then
  echo "${BASE}manifest.template.xml isn't the Deck Shortcuts manifest."
  exit 1
fi

WEF="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"
URL_SED="$(printf '%s' "$BASE" | sed -e 's/[&|\\]/\\&/g')"
mkdir -p "$WEF"
sed "s|{{BASE_URL}}|${URL_SED}|g" "$TMP" > "$WEF/deck-shortcuts.xml"

echo ""
echo "Installed."
echo ""
echo "Next:"
if pgrep -x "Microsoft PowerPoint" >/dev/null 2>&1; then
  echo "  1. Quit PowerPoint completely (Command-Q) and open it again."
else
  echo "  1. Open PowerPoint."
fi
echo "  2. Open any presentation, then choose Home > Add-ins > Deck Shortcuts."
echo "  3. A 'Shortcuts' tab appears. Press Control-Command-I for the shortcut list."
echo ""
echo "Needs PowerPoint for Mac 16.105.2 or later (PowerPoint > About PowerPoint)."
