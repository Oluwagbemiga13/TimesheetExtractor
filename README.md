# Timesheet Extractor

Timesheet Extractor fills in your Excel timesheet for you. It signs in to your
company's timesheet web app with your account, downloads the hours you logged
for a pay period, and writes them into a copy of your own timesheet spreadsheet. You no
longer need to copy dates, times, projects and tasks by hand.

It runs on any Windows 10 or Windows 11 computer. Microsoft Excel does not need
to be installed, and nothing has to be downloaded or installed to use it.


## Contents

- [What it does](#what-it-does)
- [Requirements](#requirements)
- [Getting started](#getting-started)
- [Everyday use](#everyday-use)
- [What gets filled in](#what-gets-filled-in)
- [Options for advanced users](#options-for-advanced-users)
- [Settings](#settings)
- [Sharing with colleagues](#sharing-with-colleagues)
- [Privacy and security](#privacy-and-security)
- [Troubleshooting](#troubleshooting)
- [Folder contents](#folder-contents)
- [Third-party software](#third-party-software)


## What it does

1. Asks which pay period you want: the first half of a month (1st to 15th) or
   the second half (16th to the last day).
2. Opens Microsoft Edge in a separate window and signs in to the timesheet app.
   Your own Edge windows, bookmarks and passwords are not touched.
3. Downloads your timesheet entries for that period directly from the app.
4. Makes a copy of your timesheet spreadsheet, fills in one row for each
   entry, and saves it in the `timesheets` folder.
5. Closes the browser window.

Your original spreadsheet is never changed. If you run the same pay period
again, the previous copy is replaced, so entries never appear twice.


## Requirements

- Windows 10 or Windows 11
- Microsoft Edge (installed on every Windows 10 and 11 computer)
- An account for the timesheet web app
- Your own timesheet spreadsheet (`.xlsx`), with your name and rates filled in

Windows PowerShell, which the program runs on, is part of Windows.


## Getting started

1. Copy the `TimesheetExtractor` folder to your computer, for example to your
   Documents folder. If you received it as a `.zip` file, right-click it and
   choose **Extract All** first.
2. Open the folder and double-click **`Create Timesheet.cmd`**.
3. The first time, the program asks you for three things:
   - **Your timesheet spreadsheet.** A file window opens. Select your own
     timesheet `.xlsx` file and click **Open**. The program remembers your
     choice.
   - **The pay period.** See [Everyday use](#everyday-use).
   - **Your username and password for the timesheet app.** Type them in the black window. The
     password is not shown while you type. They are saved in encrypted form,
     so you do not need to type them again.
4. An Edge window opens, signs in and closes again by itself. Do not close it
   while the program is working.
5. When the program finishes, it shows where your new timesheet was saved, for
   example:

   ```
   Done. Your timesheet for 1/12/2026 - 15/12/2026 is here:
     C:\Users\you\Documents\TimesheetExtractor\timesheets\Timesheet - Smith 1.12-15.12.xlsx
   ```

6. Press any key to close the window.

If Windows shows a blue "Windows protected your PC" message the first time,
click **More info** and then **Run anyway**.


## Everyday use

Double-click **`Create Timesheet.cmd`** and answer the two questions.

**Which month?**

```
Which month?
  1) December 2026 (current month)
  2) November 2026 (previous month)
  3) Other month
Choice [2]:
```

Type a number and press Enter. Pressing Enter on its own picks the suggestion
in brackets. For **Other month**, type the month and year, for example `10/2026`.
"Previous month" always works across the new year: in January it means
December of the year before.

**Which pay period?**

```
Which pay period of November 2026?
  1) 1-15 November
  2) 16-30 November
Choice [2]:
```

The suggestion is always the most recently finished pay period, which is
usually the one you need to hand in.

After that the program works on its own. Your filled-in timesheet is saved in
the `timesheets` folder inside the program folder. The file is named after your
spreadsheet, with the dates of the pay period, for example
`Timesheet - Smith 16.11-30.11.xlsx`.


## What gets filled in

For every block of work logged in the timesheet app, one row is added:

| Column | Content                                                      |
|--------|--------------------------------------------------------------|
| Date   | The day of work                                              |
| Start  | Start time                                                   |
| End    | End time                                                     |
| Lunch  | Lunch break, in hours (empty if none)                        |
| Hours  | Calculated by the spreadsheet: end minus start minus lunch   |
| Project| Project name, as spelled in your spreadsheet's project list  |
| Scope  | The work description you entered in the app                  |
| Rate   | Regular                                                      |
| LOA    | Yes or No (working out of town)                              |

The pay period dates are written next to **Period** at the top. Your name,
rates and the totals row stay as they are in your spreadsheet, and so do its
formatting and its dropdown lists (project, rate and LOA).

Points to check before you hand the timesheet in:

- **Projects.** Every active project in the app is added to the project list
  on the "Supporting - do not delete" sheet, so it can also be picked from the
  Project dropdown. Projects already on the list keep their spelling and are
  not added twice.
- **Travel time** is not included. It is not part of the timesheet.
- **Time zones.** Times are shown as recorded in the app, in Alberta time. If
  you worked in another province, check those days and correct the times if
  needed.
- **Room for entries.** The spreadsheet has room for 23 entries per pay period.
  If there are more, the program stops and tells you.


## Options for advanced users

The program can also be started from a PowerShell window, which allows a few
options:

```powershell
cd C:\Users\you\Documents\TimesheetExtractor
powershell -ExecutionPolicy Bypass -File .\Start-Extractor.ps1 [options]
```

| Option                        | What it does                                                        |
|-------------------------------|---------------------------------------------------------------------|
| `-Year 2026 -Month 12 -Half 1`| Skips the questions and uses this pay period (`-Half 2` for 16th-end) |
| `-ChangeTemplate`             | Asks for the timesheet spreadsheet again                            |
| `-ResetCredentials`           | Asks for the username and password again                            |
| `-DebugLog`                   | Writes a detailed log of every step (see Troubleshooting)           |
| `-KeepBrowserOpen`            | Leaves the Edge window open at the end                              |

`Create Timesheet (detailed log).cmd` is a shortcut for running with `-DebugLog`.

The program works with both Windows PowerShell 5.1 (built into Windows) and
PowerShell 7.


## Settings

Settings are stored in `config\config.json`, a text file that can be opened
with Notepad. Most people never need to change it.

| Setting                          | Meaning                                                                 |
|----------------------------------|-------------------------------------------------------------------------|
| `login.url`                      | Address of the sign-in page                                             |
| `login.timeoutSec`               | How long to wait for sign-in to finish, in seconds                      |
| `login.usernameSelector`, ...    | Only needed if the sign-in page changes and is no longer recognised     |
| `navigation.steps`               | Pages to open after signing in                                          |
| `api.baseUrl`                    | Address of the timesheet app                                            |
| `api.userId`                     | Your user number; leave empty to detect it automatically                |
| `period.firstHalfEndDay`         | Last day of the first pay period (15)                                   |
| `excel.outputFolder`             | Folder for finished timesheets (`timesheets`)                           |
| `excel.sheet`, `excel.firstRow`, `excel.lastRow` | Where in the spreadsheet the entries go                 |
| `browser.headless`               | `true` runs Edge without a visible window                               |
| `browser.edgePath`               | Full path to Edge, only if it is installed in an unusual place          |
| `browser.profileDir`             | Where Edge keeps its sign-in data; empty means your own user folder     |
| `logging.level`                  | `INFO` for normal use, `DEBUG` for a detailed log                       |

Your personal choices (which spreadsheet you use) are kept separately in
`config\user-settings.json`.


## Sharing with colleagues

The folder can be copied to other people. Each person makes their own choices
and signs in with their own account the first time they run it.

Before sharing, remove these personal files and folders if they exist:

| Remove                         | Why                                                   |
|--------------------------------|-------------------------------------------------------|
| `config\secret.json`           | Your saved sign-in (it would not work for them anyway) |
| `config\user-settings.json`    | Points to your own spreadsheet                        |
| `timesheets\`                  | Your finished timesheets                              |
| `logs\`                        | Logs and screenshots of your sessions                 |
| `browser-profile\`             | Only present in older versions; contains your sign-in |

If the folder is kept in Git, the included `.gitignore` file already excludes
these, together with `config\config.json` (your own settings), the `backup` and `data` folders and any `.xlsx` file.

### Setting up from the source code

A fresh copy from Git has no `config\config.json`. The first time the program
runs, it creates one from `config\config.json.example`, which already contains
the web app's addresses, and carries on as normal. No setup is needed.


## Privacy and security

- **Password.** Your username and password are stored in `config\secret.json`,
  encrypted with Windows' built-in data protection. Only your Windows account
  on your computer can decrypt them. They are never written to the logs.
- **Sign-in session.** Edge keeps the app's sign-in cookie in a separate Edge
  profile under your Windows user folder
  (`%LOCALAPPDATA%\TimesheetExtractor\browser-profile`), not in the program
  folder. Next time, the program can often skip signing in. To sign out
  completely, delete that folder.
- **Browser control.** While the program runs, it controls its own Edge window
  through a connection that is only reachable from your own computer. The
  window is closed at the end.
- **Your data stays on your computer.** The program only talks to the timesheet
  app. Timesheets, logs and settings are saved locally.
- **Troubleshooting files.** If something goes wrong, a screenshot and a copy
  of the web page are saved in `logs\diagnostics`. Password fields are removed
  from the saved page, but the files can still show personal information.
  Delete them when no longer needed.


## Troubleshooting

When the program fails, the black window shows a message in red, and the same
message is written to the log file in the `logs` folder.

| Message or problem                                  | What to do                                                                 |
|-----------------------------------------------------|----------------------------------------------------------------------------|
| "Login failed" or "The site rejected the login"     | Answer `Y` when asked, and type your username and password again.          |
| "The file is open in another program"               | Close the timesheet in Excel and run the program again.                    |
| "Microsoft Edge was not found"                      | Set `browser.edgePath` in `config\config.json` to the full path of `msedge.exe`. |
| "Edge did not open its DevTools port"               | Close any Edge window left open by an earlier run and try again. If it keeps happening, your organisation may block this kind of browser control. |
| "Element ... not found" or "No login form found"    | The sign-in page has probably changed. Run `Create Timesheet (detailed log).cmd` and send the log to whoever maintains the program. |
| "There are N rows but the template only has room for 23" | Split the period, or add rows to your spreadsheet and update `excel.lastRow`. |
| Wrong spreadsheet used                              | Run with `-ChangeTemplate`, or delete `config\user-settings.json`.         |

**Getting a detailed log.** Double-click `Create Timesheet (detailed log).cmd`. The log
in the `logs` folder then describes every step, including the pages visited
and what was found on them. It does not contain your password.


## Folder contents

```
TimesheetExtractor\
  Create Timesheet.cmd                  Double-click to run
  Create Timesheet (detailed log).cmd   Same, with a detailed log
  Start-Extractor.ps1                   Main script: runs the steps in order
  config\
    config.json                         Settings (created on first run, not kept in Git)
    config.json.example                 Example settings
  modules\                              The program's building blocks
    Paths.psm1                          Finds files relative to the program folder
    Logger.psm1                         Writes the log file and coloured console output
    Errors.psm1                         Error types shared by all modules
    Config.psm1                         Reads config.json
    UserSettings.psm1                   Remembers the chosen spreadsheet; file window
    Period.psm1                         Pay period calculation and menu
    Secret-Manager.psm1                 Encrypted storage of the username and password
    BrowserHandler.psm1                 Starts and controls Microsoft Edge
    Login.psm1                          Signs in to the app
    Navigation.psm1                     Opens the pages listed in the settings
    Extraction.psm1                     Downloads timesheet entries and project names
    ExcelWriter.psm1                    Fills in the copy of the spreadsheet
  lib\ImportExcel\                      Spreadsheet library (see below)
  timesheets\                           Your finished timesheets (created on first run)
  logs\                                 Log files (created on first run)
```

### How it works, for maintainers

- The browser is controlled through Edge's built-in remote debugging interface
  (Chrome DevTools Protocol) over a local WebSocket, using only .NET classes
  that ship with Windows. There is no Selenium and no driver to keep in step
  with Edge updates.
- Timesheet data is read from the app's JSON API
  (`/api/proxy/timesheets/days`), called from inside the signed-in browser tab
  so that the browser's own session is used. Project names come from
  `/api/proxy/projects/get-active-projects`.
- Spreadsheets are written with the bundled ImportExcel module, which works
  without Excel.
- Modules load each other with `Import-Module` and `$PSScriptRoot`, which
  behaves the same on Windows PowerShell 5.1 and PowerShell 7. Each module
  lists its public functions with `Export-ModuleMember`, and every public
  function has comment-based help (`Get-Help <name> -Full` after importing the
  module).


## Third-party software

The `lib\ImportExcel` folder contains ImportExcel 7.8.10 by Doug Finke
(Apache License 2.0, see `lib\ImportExcel\LICENSE.txt`), which includes the
EPPlus 4.5 library (GNU Library General Public License).
