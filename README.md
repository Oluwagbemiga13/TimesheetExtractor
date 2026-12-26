# Timesheet Extractor

Timesheet Extractor fills in your Excel timesheet for you. It signs in to your
company's timesheet web app with your account, downloads the hours you logged
for a pay period, and writes them into a copy of your own timesheet spreadsheet. You no
longer need to copy dates, times, projects and tasks by hand.

It runs on Windows 10 and Windows 11, where nothing has to be installed, and
on a Mac, which needs the free PowerShell from Microsoft once. Microsoft Excel
does not need to be installed.

**New here?** Follow [Getting started on Windows](#getting-started-on-windows)
or [Getting started on a Mac](#getting-started-on-a-mac) step by step.


## Contents

- [What it does](#what-it-does)
- [Requirements](#requirements)
- [Getting started on Windows](#getting-started-on-windows)
- [Getting started on a Mac](#getting-started-on-a-mac)
- [Updating to a newer version](#updating-to-a-newer-version)
- [Everyday use](#everyday-use)
  - [The quick check](#the-quick-check)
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
2. Signs in to the timesheet app in the background. No browser window opens.
3. Downloads your timesheet entries for that period directly from the app.
4. Makes a copy of your timesheet spreadsheet, fills in one row for each
   entry, and saves it in the `timesheets` folder.

Your original spreadsheet is never changed. If you run the same pay period
again, the previous copy is replaced, so entries never appear twice.


## Requirements

- Windows 10 or Windows 11, or a Mac with PowerShell 7 installed
- An account for the timesheet web app
- Your own timesheet spreadsheet (`.xlsx`), with your name and rates filled in

The program runs on PowerShell. On Windows it is already part of the system.


## Getting started on Windows

You only do this once. It takes about five minutes.

**Before you start,** have these ready:

- your own timesheet spreadsheet (`.xlsx`), with your name and rates filled in
- the email address and password you use for the timesheet app

### Step 1: Download the program

1. Open the link to this page in your web browser.
2. Near the top of the page, click the green **Code** button.
3. In the menu that opens, click **Download ZIP** (at the bottom).
4. Your browser saves a file called `TimesheetExtractor-main.zip`, usually in
   your **Downloads** folder.

### Step 2: Unzip it

1. Open your **Downloads** folder (in File Explorer, it is in the list on the
   left).
2. Right-click `TimesheetExtractor-main.zip` and choose **Extract All...**.
3. Click **Browse...**, choose your **Documents** folder, and click
   **Extract**.
4. A folder called `TimesheetExtractor-main` opens. Keep it in Documents; this
   is where the program and your finished timesheets will live.

Do not run the program from inside the `.zip` file without extracting it: it
will not work there.

### Step 3: Start it

1. In the `TimesheetExtractor-main` folder, double-click **`Create Timesheet`**
   (the file with the gear icon; its type is "Windows Command Script"). Use the
   one **without** "(detailed log)" in its name.
2. Windows may warn you the first time, because the file was downloaded:
   - A blue window **"Windows protected your PC"**: click **More info**, then
     **Run anyway**.
   - A window **"Open File - Security Warning"**: click **Run**.
3. A black window opens. This is the program.

### Step 4: Answer the questions (first time only)

1. **Your timesheet spreadsheet.** A window opens: find your own timesheet
   `.xlsx` file, click it, and click **Open**. The program remembers it.

   If you pick the wrong file, the program says so in red, for example
   "It has no sheet called 'Timesheet', so it is probably not your timesheet
   template." Press any key and the window opens again, so you can choose the
   right file. The same happens when the spreadsheet you used last time was
   moved, deleted or renamed.
2. **Which month and pay period.** Type a number and press Enter, or just
   press Enter to take the suggestion. See [Everyday use](#everyday-use).
3. **Your login for the timesheet app.** Type your email address and press
   Enter, then your password and press Enter. Nothing appears while you type
   the password; that is normal. They are saved encrypted, so you will not be
   asked again.

   If your account uses an authenticator app, the program also asks for the
   6-digit code from the app each time.

### Step 5: Get your timesheet

When the program is finished, it shows a green **DONE!** message and opens
the folder with your new timesheet already selected:

```
================================================================
  DONE! Your timesheet is ready.
================================================================

  Pay period : 1/12/2026 - 15/12/2026
  Entries    : 9
  Total hours: 76.5 on 9 days
  File name  : Timesheet - Smith 1.12-15.12.xlsx
  Saved in   : C:\Users\you\Documents\TimesheetExtractor-main\timesheets

  Quick check:
  - No entry on 1 workday: Mon 8/12
    Fine if that was a holiday or day off. If not, add the hours
    in the timesheet app and run the program again.
  - Wed 10/12: 13.5 hours in one entry (06:00-19:30). Is that
    right?
```

The **Quick check** lists things worth a second look before you hand the
timesheet in. See [The quick check](#the-quick-check).

Double-click the file to open it, check it, and hand it in as usual. Finished
timesheets are always in the `timesheets` folder inside the program folder.
Press any key to close the black window.

Next time, just do Step 3 and answer the pay period question.


## Getting started on a Mac

You only do this once. It takes about ten minutes. Have your timesheet
spreadsheet and your login for the timesheet app ready, as for Windows.

### Step 1: Install PowerShell (free, from Microsoft)

Macs do not come with PowerShell, which the program needs.

1. Find out which kind of Mac you have: click the **Apple menu** (top left) >
   **About This Mac**. If it says **Chip: Apple M1, M2, M3** (or newer), you
   have an Apple silicon Mac. If it says **Processor: Intel**, you have an
   Intel Mac.
2. Open Microsoft's page
   [Installing PowerShell on macOS](https://learn.microsoft.com/powershell/scripting/install/install-powershell-on-macos)
   and download the installer (`.pkg` file) for your kind of Mac: **arm64**
   for Apple silicon, **x64** for Intel.
3. Open the downloaded `.pkg` file and click through the installer
   (**Continue**, **Install**, then your Mac password).

If you use Homebrew, `brew install --cask powershell` does the same.

### Step 2: Download the program

1. Open the link to this page in Safari (or any browser).
2. Click the green **Code** button, then **Download ZIP**.
3. Safari unzips it for you: a folder called `TimesheetExtractor-main` appears
   in your **Downloads** folder. (If you see a `.zip` file instead,
   double-click it.)
4. Drag the `TimesheetExtractor-main` folder into your **Documents** folder.

### Step 3: Start it

1. In the `TimesheetExtractor-main` folder, double-click
   **`Create Timesheet.command`**. Use the one **without** "(detailed log)"
   in its name.
2. The first time, macOS blocks it because it was downloaded from the
   internet. It says the file "cannot be opened" or "could not be verified".
   Click **Done** (or **OK**), then:
   - Open **System Settings** > **Privacy & Security**.
   - Scroll down to **Security**. Next to the message about
     "Create Timesheet.command", click **Open Anyway**.
   - Confirm with **Open Anyway** again and your Mac password.

   On older macOS versions you can instead right-click (or Control-click)
   the file, choose **Open**, and click **Open**.
3. A Terminal window opens. This is the program. From now on, the program
   removes the "downloaded" mark from its own files, so macOS does not ask
   again.

### Step 4 and 5: Answer the questions and get your timesheet

The same as on Windows (see above), with two differences:

- Your spreadsheet is chosen in the usual Finder window.
- Your email and password are saved in your Mac's **Keychain** (where Safari
  keeps passwords), under the name `TimesheetExtractor`.

At the end, a Finder window opens with your new timesheet selected. It is in
the `timesheets` folder inside `TimesheetExtractor-main`.

**If double-clicking says "you do not have appropriate access privileges":**
the file lost its "can be run" mark. Open the **Terminal** app, type
`chmod +x ` (with a space at the end), drag both `.command` files from the
Finder into the Terminal window, press Return, and double-click again.


## Updating to a newer version

The program keeps itself up to date. When it starts, it checks this GitHub
page for a newer version. This takes a moment and nothing about you is sent.
If there is a newer version, it asks:

```
  A new version of the program is available: 1.1.0 (you have 1.0.0).
  What's new: Shows total hours at the end.
  Update now? (Y/N):
```

Type `Y` and press Enter. The program downloads the new version, replaces its
own files and starts again by itself, so you can carry on as usual. Your
login, your settings, your chosen spreadsheet and your finished timesheets are
kept. Type `N` to keep using the current version; it asks again next time.

If the update does not work (for example, the internet connection drops), the
program says so, puts everything back as it was and carries on with your
current version. When there is no internet connection, or GitHub cannot be
reached, the check is skipped without a message.

The previous version's files are kept in the `backup` folder (the last three
updates), in case they are ever needed.

**If you downloaded the program with Git** (developers), it is not replaced
from the ZIP. Instead an orange notice offers three choices:

```
================================================================
  A NEW VERSION IS AVAILABLE: 1.1.0 (this folder has 1.0.0).
  What's new: Shows total hours at the end.

  This folder is a Git checkout, so it is updated with git pull.

    1) Update now (git pull)
    2) Continue with the current version
    3) Quit
================================================================
  Choice [1]:
```

Choice 1 runs `git pull --ff-only`, which only moves your folder forward to
the version on GitHub and never merges or overwrites your own work. It is not
done, and nothing is changed, when Git is not installed, another branch than
`main` is checked out, you have uncommitted changes to tracked files, your
branch has commits that are not on GitHub, or GitHub asks you to sign in. The
program then says why, shows the commands to run by hand, and asks whether to
continue with the current version. After a successful pull, the new version
starts by itself.

**Updating by hand.** If the automatic update is not possible, for example on
a computer that blocks GitHub, download and unzip the new version as in
Step 1 and 2 above. Then copy `config\user-settings.json` and, on Windows,
`config\secret.json` from the old folder into the new one (if you skip this,
the program simply asks again), and move your `timesheets` folder across.


## Everyday use

Double-click **`Create Timesheet.cmd`** (on a Mac, **`Create Timesheet.command`**)
and answer the two questions.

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


### The quick check

At the end, under the green **DONE!** message, the program shows the total
hours and a short check of the pay period. It lists:

- **Workdays with no entry.** Monday to Friday only, and only days up to
  today. These are often holidays or days off, so they are not errors. If you
  did work that day, add the hours in the timesheet app and run the program
  again.
- **Very long entries**, over 12 hours in one entry.
- **Entries with times that do not add up**: no start or end time, ending
  before they start, or two entries on the same day that overlap.
- **Entries without a project or task**, or with a project that has no name
  in the timesheet app.

If nothing stands out, it says "Nothing unusual found." The check changes
nothing in the spreadsheet; it only points things out. Everything it lists is
also written to the log file.


## What gets filled in

For every block of work logged in the timesheet app, one row is added:

| Column | Content                                                      |
|--------|--------------------------------------------------------------|
| Date   | The day of work                                              |
| Start  | Start time of the block                                      |
| End    | End time of the block                                        |
| Lunch  | Lunch break, in hours (empty if none)                        |
| Hours  | Calculated by the spreadsheet: end minus start minus lunch   |
| Project| Project name, as spelled in your spreadsheet's project list  |
| Scope  | The work descriptions you entered, joined with commas        |
| Rate   | Regular                                                      |
| LOA    | Yes or No (working out of town)                              |

The pay period dates are written next to **Period** at the top. Your name,
rates and the totals row stay as they are in your spreadsheet, and so do its
formatting and its dropdown lists (project, rate and LOA).

Points to check before you hand the timesheet in:

- **Projects.** If a project you worked on in this pay period is not yet in
  the project list on the "Supporting - do not delete" sheet, it is added
  there, so the Project dropdown offers it too. Projects already on the list
  keep their spelling and are not added twice.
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
| `-NoOpenFolder`               | Does not open the folder with the finished timesheet at the end     |
| `-SkipUpdateCheck`            | Does not look for a newer version this time                         |
| `-DebugLog`                   | Writes a detailed log of every step (see Troubleshooting)           |

`Create Timesheet (detailed log).cmd` is a shortcut for running with `-DebugLog`.

On a Mac, open Terminal in the program folder and run, for example,
`./"Create Timesheet.command" -ChangeTemplate`. `Create Timesheet (detailed log).command`
is the shortcut for `-DebugLog`.

The program works with Windows PowerShell 5.1 (built into Windows) and
PowerShell 7 on Windows, and with PowerShell 7 on a Mac.


## Settings

Settings are stored in `config\config.json`, a text file that can be opened
with Notepad. Most people never need to change it.

| Setting                          | Meaning                                                                 |
|----------------------------------|-------------------------------------------------------------------------|
| `api.baseUrl`                    | Address of the timesheet app                                            |
| `api.userId`                     | Your user number; leave empty to detect it automatically                |
| `api.timeoutSec`                 | How long to wait for the app to answer, in seconds (30)                 |
| `period.firstHalfEndDay`         | Last day of the first pay period (15)                                   |
| `excel.outputFolder`             | Folder for finished timesheets (`timesheets`)                           |
| `excel.sheet`, `excel.firstRow`, `excel.lastRow` | Where in the spreadsheet the entries go                 |
| `update.checkAtStart`            | `true` to look for a newer version at start, `false` to never look      |
| `update.timeoutSec`              | How long the check may wait for GitHub, in seconds (3)                  |
| `logging.level`                  | `INFO` for normal use, `DEBUG` for a detailed log                       |
| `logging.maxSizeMB`, `logging.keepSizeMB` | When the log file is bigger than `maxSizeMB` (default `1`) at start, only its newest `keepSizeMB` (default `0.25`) are kept. Fractions are allowed. If they are missing from `config.json`, the values in `config.json.example` are used |

Your personal choices (which spreadsheet you use) are kept separately in
`config\user-settings.json`.


## Sharing with colleagues

The easiest way is to send colleagues the link to this GitHub page. They
follow [Getting started on Windows](#getting-started-on-windows) or
[Getting started on a Mac](#getting-started-on-a-mac), and each person signs
in with their own account the first time they run it.

You can also copy your own folder to someone. Before sharing it that way, remove these personal files and folders if they exist:

| Remove                         | Why                                                   |
|--------------------------------|-------------------------------------------------------|
| `config\secret.json`           | Your saved sign-in on Windows (it would not work for them anyway) |
| `config\user-settings.json`    | Points to your own spreadsheet                        |
| `timesheets\`                  | Your finished timesheets                              |
| `logs\`                        | Logs of your sessions                                 |
| `browser-profile\`             | Only present in older versions; contains your sign-in. Safe to delete |

If the folder is kept in Git, the included `.gitignore` file already excludes
these, together with `config\config.json` (your own settings), the `backup` and `data` folders and any `.xlsx` file.

### Setting up from the source code

A fresh copy from Git has no `config\config.json`. The first time the program
runs, it creates one from `config\config.json.example`, which already contains
the web app's addresses, and carries on as normal. No setup is needed.


## Privacy and security

- **Password.** On Windows, your username and password are stored in
  `config\secret.json`, encrypted with Windows' built-in data protection. Only
  your Windows account on your computer can decrypt them. On a Mac they are
  stored in your login Keychain instead, and no file is written. They are
  never written to the logs.
- **Sign-in session.** The program signs in over an encrypted (HTTPS)
  connection each time it runs. The session is kept in memory only and is
  gone when the program closes; nothing about it is saved to disk.
- **Your data stays on your computer.** The program only talks to the timesheet
  app, and to GitHub to look for a newer version. That check is a plain
  download of the public file `version.json`; nothing about you or your
  timesheets is sent. Timesheets, logs and settings are saved locally.


## Troubleshooting

When something goes wrong, the program stops and shows a red box that says
what happened and what to do, for example:

```
================================================================
  PROBLEM: the timesheet was not created.
================================================================

  The timesheet file is open in Excel (or another program).

  What to do:
  1. Close the timesheet in Excel. If Excel is not open, restart
     the computer.
  2. Run the program again.

  Details (for support):
    The file is open in another program (Excel?). Close it and
    run again: C:\Users\you\Documents\TimesheetExtractor-main\timesheets\...
  Log file:
    C:\Users\you\Documents\TimesheetExtractor-main\logs\timesheet.log
================================================================
```

Follow the steps under **What to do**. If that does not help, send the text
under **Details** and the log file to the person who gave you the program.
The table below lists the same problems for reference.

| Message or problem                                  | What to do                                                                 |
|-----------------------------------------------------|----------------------------------------------------------------------------|
| "The site rejected the username or password"        | Answer `Y` when asked, and type your username and password again.          |
| "Too many sign-in attempts"                         | Wait 15 minutes before trying again, or reset your password on the website. |
| "Could not reach ..."                               | Check the internet connection. On a company network, a proxy or firewall may block the program. |
| "The site did not return a sign-in token" or the sign-in stops working after an app update | The app's sign-in has probably changed. Send the detailed log to whoever maintains the program. |
| "The file is open in another program"               | Close the timesheet in Excel and run the program again.                    |
| "There are N rows but the template only has room for 23" | Split the period, or add rows to your spreadsheet and update `excel.lastRow`. |
| "This spreadsheet cannot be used"                   | The file you chose is not your timesheet, is not an `.xlsx` file, or cannot be opened. Press any key and choose the right file in the window that opens. |
| A different, valid spreadsheet should be used       | Run with `-ChangeTemplate`, or delete `config\user-settings.json`, to choose again. |
| Mac: "PowerShell 7 is not installed"                | Install it once, see [Getting started on a Mac](#getting-started-on-a-mac).              |
| Mac: "cannot be opened" or "unidentified developer" | Right-click the file and choose **Open**, or use **Open Anyway** in System Settings > Privacy & Security. |
| Mac: "you do not have appropriate access privileges" | Run `chmod +x` on the `.command` files, see [Getting started on a Mac](#getting-started-on-a-mac). |
| Mac: a Keychain window asks for permission          | Click **Always Allow**, so the program can read the saved login next time. |

**Getting a detailed log.** Double-click `Create Timesheet (detailed log).cmd`
(on a Mac, `Create Timesheet (detailed log).command`). The log
in the `logs` folder then describes every step, including the addresses the
program contacted and what they answered. It does not contain your password.


## Folder contents

```
TimesheetExtractor\
  Create Timesheet.cmd                      Double-click to run (Windows)
  Create Timesheet (detailed log).cmd       Same, with a detailed log
  Create Timesheet.command                  Double-click to run (Mac)
  Create Timesheet (detailed log).command   Same, with a detailed log
  Start-Extractor.ps1                       Main script: runs the steps in order
  version.json                              Version number, used by the automatic update
  config\
    config.json                             Settings (created on first run, not kept in Git)
    config.json.example                     Example settings
  modules\                                  The program's building blocks
    Paths.psm1                              Finds files relative to the program folder
    Logger.psm1                             Writes the log file and coloured console output
    Errors.psm1                             Error types shared by all modules
    ErrorHelp.psm1                          Plain-language error messages with what to do
    Config.psm1                             Reads config.json
    UserSettings.psm1                       Remembers the chosen spreadsheet; file window
    Period.psm1                             Pay period calculation and menu
    Secret-Manager.psm1                     Encrypted storage of the username and password
    WebSession.psm1                         Signs in and calls the app without a browser
    Extraction.psm1                         Downloads timesheet entries and project names
    ExcelWriter.psm1                        Fills in the copy of the spreadsheet
    Review.psm1                             The quick check shown at the end
    Updater.psm1                              Automatic update from GitHub
  lib\ImportExcel\                          Spreadsheet library (see below)
  timesheets\                               Your finished timesheets (created on first run)
  logs\                                     Log files (created on first run)
```

### How it works, for maintainers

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

### Publishing a new version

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

How the update works: `Updater.psm1` downloads `version.json` from
`raw.githubusercontent.com` (waiting at most `update.timeoutSec`), and on Yes
the ZIP of the branch from `codeload.github.com`. The ZIP is unpacked to a
temporary folder and checked (version matches, main files present, every
script parses). Then each program file is moved into
`backup\before-update-<old version>-<time>` and the new one copied in; files
in `modules` and `lib` that the new version no longer has are moved away too.
User files (`config.json`, `secret.json`, `user-settings.json`, `timesheets`,
`logs`, `backup`) are never touched. If any step fails, every file is moved
back. The `.command` files get their executable bit set again on a Mac. A
folder with a `.git` folder is never updated from the ZIP; it gets the orange
notice and, if chosen, `git pull --ff-only` instead (see
[Updating to a newer version](#updating-to-a-newer-version)). Every check
writes one `Update check: ...` line to the log with its result, or why it was
skipped (turned off, no `version.json`, GitHub not reachable).

To test the update in your own clone, edit `version.json` locally and you will
see the notice, but choice 1 will refuse because of that local change, which
is the safe behaviour. To test a real pull, make a separate test clone, move
it back one commit there (`git reset --hard HEAD~1`, which discards that
clone's newest commit, so never do it in your working folder) and leave
`version.json` untouched.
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


## Third-party software

The `lib\ImportExcel` folder contains ImportExcel 7.8.10 by Doug Finke
(Apache License 2.0, see `lib\ImportExcel\LICENSE.txt`), which includes the
EPPlus 4.5 library (GNU Library General Public License).
