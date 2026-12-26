#!/bin/bash
# Same as "Create Timesheet.command", but logs every step (DEBUG level) to the window and
# to the log file in the logs folder. Use it when something goes wrong.
exec "$(dirname "$0")/Create Timesheet.command" -DebugLog "$@"
