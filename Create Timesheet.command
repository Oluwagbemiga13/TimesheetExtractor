#!/bin/bash
# Double-click this file in Finder to run Timesheet Extractor on a Mac.
# It needs PowerShell 7 (free, from Microsoft); see "Using it on a Mac" in README.md.
# Options are passed on, e.g. ./"Create Timesheet.command" -ChangeTemplate

# Run from the folder this file is in, wherever Finder or Terminal started it.
cd "$(dirname "$0")" || exit 1

# Files downloaded from the internet carry a "quarantine" mark. Removing it from the
# program's own files stops macOS from asking about them again on later runs.
xattr -dr com.apple.quarantine . 2>/dev/null

# Find PowerShell 7. A double-clicked .command may not have Homebrew's folder on its PATH,
# so the usual install locations are checked too.
PWSH=""
for candidate in pwsh /usr/local/bin/pwsh /opt/homebrew/bin/pwsh /usr/local/microsoft/powershell/7/pwsh; do
    if command -v "$candidate" >/dev/null 2>&1; then
        PWSH="$(command -v "$candidate")"
        break
    fi
done

if [ -z "$PWSH" ]; then
    echo "PowerShell 7 is not installed on this Mac. It is free and needs to be installed once."
    echo "The Microsoft download page opens now. Install it, then double-click this file again."
    open "https://learn.microsoft.com/powershell/scripting/install/install-powershell-on-macos"
    echo
    read -n 1 -s -r -p "Press any key to close this window."
    echo
    exit 1
fi

"$PWSH" -NoProfile -File "./Start-Extractor.ps1" "$@"
status=$?
echo
read -n 1 -s -r -p "Press any key to close this window."
echo
exit $status
