# Errors.psm1 - exception types shared by all modules. No dependencies.
#
# PowerShell note: types made with the 'class' keyword are only visible inside the module that
# defines them, or to code that loads it with 'using module' - and 'using module' between modules
# resolves relative paths differently in Windows PowerShell 5.1 and PowerShell 7.
# Types compiled with Add-Type are visible everywhere in the session, so every module can throw
# and catch them, e.g. catch [TimesheetExtractor.LoginFailedException] { ... }

if (-not ('TimesheetExtractor.BrowserException' -as [type]))
{
    # -WarningAction: Windows PowerShell 5.1 warns that the types have no public members, which is fine.
    Add-Type -WarningAction SilentlyContinue -TypeDefinition @'
using System;

namespace TimesheetExtractor
{
    // Anything that goes wrong while talking to Edge.
    public class BrowserException : Exception
    {
        public BrowserException(string message) : base(message) { }
    }

    // An element did not appear: usually a changed page layout or a wrong selector in config.json.
    public class ElementNotFoundException : BrowserException
    {
        public ElementNotFoundException(string message) : base(message) { }
    }

    // The site rejected the login, or the login did not finish in time.
    public class LoginFailedException : Exception
    {
        public LoginFailedException(string message) : base(message) { }
    }
}
'@
}
