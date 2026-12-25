# Errors.psm1 - exception types shared by all modules. No dependencies.
#
# PowerShell note: types made with the 'class' keyword are only visible inside the module that
# defines them, or to code that loads it with 'using module' - and 'using module' between modules
# resolves relative paths differently in Windows PowerShell 5.1 and PowerShell 7.
# Types compiled with Add-Type are visible everywhere in the session, so every module can throw
# and catch them, e.g. catch [TimesheetExtractor.LoginFailedException] { ... }
# A compiled type cannot be replaced in a running session; after changing this file, start a
# new PowerShell window.

if (-not ('TimesheetExtractor.ConnectionException' -as [type]))
{
    # -WarningAction: Windows PowerShell 5.1 warns that the types have no public members, which is fine.
    Add-Type -WarningAction SilentlyContinue -TypeDefinition @'
using System;

namespace TimesheetExtractor
{
    // The timesheet site could not be reached, or answered an API call with an error.
    public class ConnectionException : Exception
    {
        public ConnectionException(string message) : base(message) { }
    }

    // The site rejected the sign-in (wrong password, too many attempts, missing code).
    public class LoginFailedException : Exception
    {
        public LoginFailedException(string message) : base(message) { }
    }
}
'@
}
