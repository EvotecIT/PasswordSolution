# PasswordSolution Release History

## Unreleased

**Check your rules before you update.** `New-PasswordConfigurationRule` ignored `IncludeGroup`, `ExcludeGroup` and `ExcludeName`, so those rules applied to more people than they should. This includes `DisableDays`, which could disable accounts that the rule was meant to leave out. Rules written as hashtables were not affected.

### What's changed
- Fix `IncludeGroup`, `ExcludeGroup` and `ExcludeName` of `New-PasswordConfigurationRule` having no effect
- `IncludeName` and `ExcludeName` need `IncludeNameProperties` and `ExcludeNameProperties`. Without them the configuration is refused with an error, because `ExcludeName` would leave nobody out

## 2.2.0 - 2026.12.29

**This update changes who gets email.** I recommend that you run PasswordSolution with `SendToDefaultEmail` first and check the messages with your test recipients.

Some managers who didn't get an email before will now get one, including Entra managers. If you use `OverwriteManagerProperty` on a rule, the manager named by that rule gets the email. Some false reminders stop because the OU and group filters now apply to manager and security reminders. An unusual Entra password policy such as `DisableStrongPassword` no longer stops the whole run.

### What's changed
- Add `RunPackagePath` to `Start-PasswordSolution`, `New-PasswordConfigurationOption`, `Show-PasswordQuality` and `Find-PasswordQuality`. It saves the data of a run as a package for TestimoX Service. PasswordSolution includes the package writer.
- Fix the notification history naming the wrong account when one manager message disabled several accounts
- Keep a copy of a notification history that can't be read, instead of overwriting it
- Fix log messages about security notifications showing the settings for managers
- Fix who gets an email:
  - Entra users without a password date no longer get the date and days left of the user before them
  - Entra managers get an email. Managers who share a display name each get their own accounts, and cloud-only users can be reported to the service desk and security
  - An Entra user with `DisableStrongPassword` in the password policies no longer stops the whole run. That user follows the tenant policy, or never expires if `DisablePasswordExpiration` is set too. A user with an unknown password policy is left out and logged
  - Entra days left are counted in UTC. Dates are shown in local time, as for Active Directory
  - The manager named by `OverwriteManagerProperty` gets the email, instead of nobody or the manager in the `Manager` attribute. The status of that manager is no longer taken from the user before
  - `OverwriteManagerProperty` of a rule takes effect. The manager it names gets the email for the accounts in that rule. If that manager is disabled or has no valid email address, the account is reported as `ManagerNotCompliant`
  - Managers outside `FilterOrganizationalUnit` get the email at the address from `OverwriteEmailProperty`, instead of the one in `Mail`
  - `ManagerNotCompliant` and `SecurityEscalation` reminders apply only to users that match their OU and group filters
- Fix `Find-Password` leaving out contacts when an earlier user or contact was filtered out, or when more than one OU was selected
- Mark messages sent to a test address in the notification history also without `RunPackagePath`, so later run packages don't count them as real notifications
- Send the security notification without the CSV file, and save the notification history, when that file can't be written

## 2.0.3
- Fix formatting in HTML output
- Fix deletion of log files/reports to specific extensions only [#24](https://github.com/EvotecIT/PasswordSolution/issues/24)

## 2.0.2 - 2024.10.01
- Add `SearchBase` when managers are not required, or the scope for both users and managers is very limited (use FilterOrganizationalUnit instead)

## 2.0.1 - 2024.09.30
- Fixes `AdminSection` not working properly for modern configuration
- Improve error reporting when sending emails

## 2.0.0 - 2024.09.08 - **EXPERIMENTAL**
- Added basic support for Microsoft Entra ID (Azure AD)
- Improved reporting allowing to exclude properties from HTML reports to make them smaller
- Hide **'Manager', 'ManagerDN', 'MemberOf'** by default in HTML reports (zero out ExcludeProperties to get rid of this behavior)
- Made `ScrollX` default to `true` in HTML reports to make them more readable

## 1.3.2 - 2024.08.23
- Improvement on logging
- Small improvement to message

## 1.3.1 - 2024.08.23
- Fixes `FilterOrganizationalUnit` not working properly
- Add more logs

## 1.3.0 - 2024.08.23
- Added `NotifyOnUserMatchingRuleForManager`, `NotifyOnUserMatchingRuleForManagerButNotCompliant` to `New-PasswordConfigurationOption` to allow for more granular control over logging
- Fixes sending emails to managers based on weekdays when using modern setup configuration
- Added additional check logic to prevent wrong rules configuration

## 1.2.9 - 2024.08.22
- Fixes logging functionality when using modern settings

## 1.2.8 - 2024.08.22
- Added `FilterOrganizationalUnit` to `New-PasswordConfigurationOption` to allow for filtering users based on OrganizationalUnit
  This speeds up the process of scanning users, and allows for more granular control over which users are scanned without having to go thru all users in the domain
  The module still gets all the users but only processes the ones that match the filter
- Improved console colors a bit, to prevent some colors from being invisible

```powershell
$Options = @{
    # Logging to file and to screen
    ShowTime                     = $true
    LogFile                      = "$PSScriptRoot\Logs\PasswordSolution_$(($Date).ToString('yyyy-MM-dd_HH_mm_ss')).log"
    TimeFormat                   = "yyyy-MM-dd HH:mm:ss"
    LogMaximum                   = 365
    NotifyOnSkipUserManagerOnly  = $false
    NotifyOnSecuritySend         = $true
    NotifyOnManagerSend          = $true
    NotifyOnUserSend             = $true
    NotifyOnUserMatchingRule     = $false
    NotifyOnUserDaysToExpireNull = $false
    SearchPath                   = "$PSScriptRoot\Search\SearchLog_$((Get-Date).ToString('yyyy-MM')).xml"
    EmailDateFormat              = "yyyy-MM-dd"
    EmailDateFormatUTCConversion = $true
    FilterOrganizationalUnit     = @(
        "*OU=Accounts,OU=Administration,DC=ad,DC=evotec,DC=xyz"
        "*OU=Administration,DC=ad,DC=evotec,DC=xyz"
    )
}
New-PasswordConfigurationOption @Options
```

## 1.2.7 - 2024.08.21
- Adds sending email without credentials (using SMTP server)
- Fixes `SkipCertificateValidation` typo in `New-PasswordConfigurationEmail`
- Small cleanup

## 1.2.6 - 2024.08.12
- Fix wrong publish of cmdlets

## 1.2.5 - 2024.07.16
- Remove duplicate records from external managers

## 1.2.4 - 2024.07.15
- Fixes email address being wrong when using external system and using overwrite property

## 1.2.3 - 2024.06.23
- Small report improvements

## 1.2.2 - 2024.06.23
- Add reporting for replacements of emails from external sources

## 1.2.1 - 2024.06.23
- Allow using DSL and normal configuration at the same time

## 1.2.0 - 2024.06.23
- This version adds ability to allow overwritting email address from external system, or even CSV records based on prepared data
- Added `New-PasswordConfigurationExternalUsers` to allow for overwritting emails with external data in form of array of objects

## 1.1.1 - 2024.01.16
- Small improvement to error message being provided when sending email fails with summary of emails

## 1.1.0 - 2023.11.12
- Add support for weak password hashes (NTLM) in Password Quality Check
  - Add new parameters for `Find-PasswordQuality`
  - Add new parameters for `Show-PasswordQuality`

## 1.0.5 - 2023.10.18
- I can't type apparently so I fixed typo in code

## 1.0.3 - 2023.06.12
- Resolves issue with scanning **Active Directory** without exchange attributes

## 1.0.2 - 2023.06.06
- Improves `New-PasswordConfigurationRuleReminder` by allowing: `New-PasswordConfigurationRuleReminder -Type 'Manager' -ExpirationDays @(-200..-1), 0, 1, 2, 3, 7, 15, 30, 60 -ComparisonType eq` configuration

## 1.0.1 - 2023.06.01
- Fixes AdminSection not working properly

## 1.0.0 - 2023.05.25
- Improves exclusions https://github.com/EvotecIT/PasswordSolution/issues/7
- Simplifies configuration https://github.com/EvotecIT/PasswordSolution/issues/8
- Improves configuration https://github.com/EvotecIT/PasswordSolution/issues/3
- Improves configuration https://github.com/EvotecIT/PasswordSolution/issues/6
- Improve HTML report to be better in naming things
- Allow for overwriting manager field with different properties based on SamAccountName/DN
- New configuration option for Report (NestedRules), making separate tab for all rules in HTML
- Small documentation updates
- Adds defaults for templates meaning it's possible to skip their definitions although not very useful if you want personalized thing for your company users

This actually means:
- We now support DSL language for configuration (see examples)
- We now support much easier way of building configuration
- We now support overwrite email property per rule (global still works)
- We now support overwrite manager property per rule (global still works)

## 0.0.37 - 2023.04.25
- Improve `Maps` in Password Quality
- Improve colors, add column to a report

## 0.0.36 - 2023.04.24
- Added `Maps` to Password Quality
- Improved reporting in Password Quality with countries for Weak Passwords and Duplicate Groups
- Added Logs to Password Quality
- Minor improvements to reporting
- Make report much smaller

## 0.0.35 - 2023.04.19
- Small fix to report

## 0.0.34 - 2023.04.19
- Fixes reporting of quality passwords in overview, charts
- Removed tables for Duplicate Groups in favor of single table (1000 tabs don't seem to work in HTML 🤯)

## 0.0.33 - 2023.04.18
- General improvements
- Added separate duplicate groups tables to report for easier visibility
- Prefer writable DCs when quering AD

## 0.0.32 - 2023.01.18
- Removed DSInternals from required modules (made it optional / disables Password Quality Check). This is to not trigger any security alerts in your environment if you just want to use the module for password expiration and not password quality checks.

## 0.0.31 - 2023.01.17
- Small updates to logging

## 0.0.30 - 2023.01.17
- Add ability to check password quality (requires higher permissions) and based on DSInternals

## 0.0.29 - 2022.10.11
- Fixes to report **ShowSkippedUsers** to skip Contacts

## 0.0.28
- Fixes to report **All Users** to skip Contacts
- Fixes to report conditional formatting which would format unnessecary fields

## 0.0.26
- Remove Body from **EmailConfiguration** in HTML Report
- Fixes an issue with table in reports having borders (from the EmailBody)

## 0.0.25
- Fix ManagerStatus when Overwriteproperty is in use
- Add HTML report to Email to Admins

```powershell
HTMLReports                        = @(
    # Accepts a list of reports to generate. Can be multiple reprorts having different sections, or just one having it all
    [ordered] @{
        Enable                = $true
        ShowHTML              = $true
        Title                 = "Password Solution Summary"
        Online                = $true
        DisableWarnings       = $true
        ShowConfiguration     = $true
        ShowAllUsers          = $true
        ShowRules             = $true
        ShowUsersSent         = $true
        ShowManagersSent      = $true
        ShowEscalationSent    = $true
        ShowSkippedUsers      = $true
        ShowSkippedLocations  = $true
        ShowSearchUsers       = $true
        ShowSearchManagers    = $true
        ShowSearchEscalations = $true
        FilePath              = "$PSScriptRoot\Reporting\PasswordSolution_$(($Date).ToString('yyyy-MM-dd_HH_mm_ss')).html"
        AttachToEmail         = $true # new option
    }
)
```

## 0.0.24
- Bump dependencies of PSWriteHTML, Mailozaurr to newest versions
- Add support for managers of users being a Contact (with an email field)

## 0.0.23
 - Small cleanup
 - Docs update
## 0.0.22
- Fixes dashboard not showing some objects
- Added properties describing which rule was used to find user
- Added some additional logging