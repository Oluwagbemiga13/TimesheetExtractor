# Notes for maintainers

This file is for whoever maintains Timesheet Extractor. Users only need
[README.md](README.md).


## Publishing a new version

Colleagues get a new version automatically once it is on the `main` branch.

1. Make and test your changes.
2. In `version.json`, raise `version` (three numbers, for example `1.0.0` to
   `1.1.0`) and write one short sentence in `notes` about what is new. It is
   shown to users before they update.
3. Commit and push to `main`.

Users are offered the update the next time they start the program (GitHub may
take a few minutes to show the new `version.json`). Only a higher version
number triggers it, so pushes without a version change, such as README fixes,
reach users with the next numbered version.


## How the update works

`Updater.psm1` downloads `version.json` from `raw.githubusercontent.com` (waiting at most `update.timeoutSec`), and on Yes
the ZIP of the branch from `codeload.github.com`. The ZIP is unpacked to a
temporary folder and checked (version matches, main files present, every
script parses). Then each program file is moved into
`backup\before-update-<old version>-<time>` and the new one copied in; files
in `modules` and `lib` that the new version no longer has are moved away too.
User files (`config.json`, `secret.json`, `user-settings.json`, `timesheets`,
`logs`, `backup`) are never touched. If any step fails, every file is moved
back. The `.command` files get their executable bit set again on a Mac. A
folder with a `.git` folder is never updated from the ZIP; it gets the orange
notice and, if chosen, `git pull --ff-only` instead (see "Updating to a newer
version" in README.md). Every check writes one `Update check: ...` line to the log with its result, or why it
was skipped (turned off, no `version.json`, GitHub not reachable).


## Testing an update

To test the update in your own clone, edit `version.json` locally and you will
see the notice, but choice 1 will refuse because of that local change, which
is the safe behaviour. To test a real pull, make a separate test clone, move
it back one commit there (`git reset --hard HEAD~1`, which discards that
clone's newest commit, so never do it in your working folder) and leave
`version.json` untouched.


## How it works

- Sign-in follows the steps of the app's own sign-in page, which uses the
  NextAuth library: `GET /api/auth/csrf` for a form token, then
  `POST /api/auth/callback/credentials` with the email, password and token
  (and `/api/auth/callback/totp` for an authenticator code). The signed-in
  user, including the user id, comes from `GET /api/auth/session`. Requests
  use `System.Net.Http.HttpClient`, which ships with Windows, with an
  in-memory cookie store.
- Timesheet data is read from the app's JSON API
  (`/api/proxy/timesheets/days`). Project names come from
  `/api/proxy/projects/get-active-projects`.
- Spreadsheets are written with the bundled ImportExcel module, which works
  without Excel.
- Errors end up in the `catch` block of `Start-Extractor.ps1`, which logs them
  and calls `Show-ErrorMessage` (in `ErrorHelp.psm1`). That module picks the
  plain-language text by matching the error message, so when you change the
  text of a `throw` in another module, update the matching pattern in
  `Get-ErrorHelp` too. Unmatched errors get a general message.
- The launchers are written so that they can be replaced while they run:
  `cmd.exe` and bash both read a script piece by piece, so the `.cmd` files
  do all their work on one line (ending with `exit /b`) and the `.command`
  file wraps everything in a function. Keep it that way, or an update can
  make the running launcher continue at the wrong place.
- Operating system differences are handled in one place where possible:
  `Get-Platform` (in `Paths.psm1`) returns `Windows`, `MacOS` or `Linux`. On
  macOS the login is kept in
  the Keychain through Apple's `security` tool (DPAPI exists only on Windows;
  `ConvertFrom-SecureString` does not encrypt elsewhere), the file window is
  shown with `osascript`, and the finished file is shown with `open -R`. The
  Mac launcher is a bash script and must keep LF line endings and its executable
  bit; `.gitattributes` fixes the line endings for Git.
- Modules load each other with `Import-Module` and `$PSScriptRoot`, which
  behaves the same on Windows PowerShell 5.1 and PowerShell 7. Each module
  lists its public functions with `Export-ModuleMember`, and every public
  function has comment-based help (`Get-Help <name> -Full` after importing the
  module).
