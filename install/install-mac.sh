#!/bin/bash
# Installs or updates the reference panel in Word for Mac, for this user only. "remove" as argument takes it away.
main() {
  local id=b6ac47f5-2375-4e67-abeb-ac15fa52a08e
  local url=https://m-nightlight.github.io/word-reference-panel/manifest.xml
  local word="$HOME/Library/Containers/com.microsoft.Word/Data" tmp f
  local dir="$word/Documents/wef"
  printf '\n  Reference panel for Word\n\n'
  if [ ! -d "$word" ]; then
    echo "  Word was not found. Install Word, open it once, and try again."; return 1
  fi
  if ! ls "$word" >/dev/null 2>&1; then blocked; return 1; fi
  if [ "$1" != remove ]; then
    tmp=$(mktemp) || return 1
    if ! curl -fsSL "$url" -o "$tmp" || ! grep -q "$id" "$tmp"; then
      rm -f "$tmp"
      echo "  Could not download the panel. Check the internet connection and try again. Nothing was changed."; return 1
    fi
    mkdir -p "$dir" 2>/dev/null
    if ! cp "$tmp" "$dir/reference-panel.xml" 2>/dev/null; then rm -f "$tmp"; blocked; return 1; fi
    chmod 644 "$dir/reference-panel.xml"; rm -f "$tmp"
  fi
  # earlier copies of this panel, whatever they are called; other add-ins are left alone
  for f in "$dir"/*.xml; do
    [ "$1" != remove ] && [ "$f" = "$dir/reference-panel.xml" ] && continue
    [ -f "$f" ] && grep -q "$id" "$f" && rm -f "$f"
  done
  if [ "$1" = remove ]; then echo "  Removed. Quit Word (Cmd-Q) and open it again."; return 0; fi
  echo "  Done. Quit Word (Cmd-Q) and open it again."
  echo "  Then choose Home > Add-ins > Reference panel."
}
blocked() {
  echo "  The Mac did not allow Terminal to reach Word's folder. Run this again and choose Allow."
  echo "  No question? System Settings > Privacy & Security > App Management or Files & Folders > Terminal."
}
main "$@"
