#!/bin/bash
# Deck Shortcuts - removes the add-in from PowerPoint for Mac.
#   curl -fsSL https://SITE/uninstall.sh | bash
# Deletes only the manifest Deck Shortcuts installed; other add-ins are untouched.

set -euo pipefail
TARGET="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/deck-shortcuts.xml"
if [ -f "$TARGET" ]; then
  rm "$TARGET"
  echo "Deck Shortcuts removed. Quit PowerPoint (Command-Q) and reopen it to finish."
else
  echo "Deck Shortcuts isn't installed."
fi
