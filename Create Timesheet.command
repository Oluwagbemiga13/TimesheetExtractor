#!/bin/bash
# Double-click this file in Finder to run Timesheet Extractor on a Mac.
# It needs PowerShell 7 (free, from Microsoft); see "Using it on a Mac" in README.md.
# Options are passed on, e.g. ./"Create Timesheet.command" -ChangeTemplate

# The whole script is one function that is called on the last line. Bash reads a script
# piece by piece while it runs; when the program updates this file, a plain script would
# continue at the wrong place in the new file. A function is read completely before it runs.
main() {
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
        RED=$'\033[31m'; YELLOW=$'\033[33m'; RESET=$'\033[0m'
        echo
        echo "${RED}================================================================${RESET}"
        echo "${RED}  PROBLEM: PowerShell is not installed on this Mac.${RESET}"
        echo "${RED}================================================================${RESET}"
        echo
        echo "${YELLOW}  What to do:${RESET}"
        echo "  1. The Microsoft download page opens now. Download the installer"
        echo "     (.pkg): arm64 for Apple M1/M2/M3 Macs, x64 for Intel Macs."
        echo "  2. Open the downloaded file and click through the installer."
        echo "  3. Double-click 'Create Timesheet.command' again."
        echo "${RED}================================================================${RESET}"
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
    return $status
}

main "$@"; exit $?
