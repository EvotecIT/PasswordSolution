function New-PasswordConfigurationRule {
    <#
    .SYNOPSIS
    Short description

    .DESCRIPTION
    Long description

    .PARAMETER ReminderConfiguration
    Parameter description

    .PARAMETER Name
    Parameter description

    .PARAMETER Enable
    Parameter description

    .PARAMETER IncludeExpiring
    Parameter description

    .PARAMETER IncludePasswordNeverExpires
    Parameter description

    .PARAMETER PasswordNeverExpiresDays
    Parameter description

    .PARAMETER IncludeName
    Include user in rule if any of the properties match the value of Name in the properties defined in IncludeNameProperties

    .PARAMETER IncludeNameProperties
    Include user in rule if any of the properties match the value as defined in IncludeName

    .PARAMETER ExcludeName
    Exclude user from rule if any of the properties match the value of Name in the properties defined in ExcludeNameProperties

    .PARAMETER ExcludeNameProperties
    Exclude user from rule if any of the properties match the value as defined in ExcludeName

    .PARAMETER IncludeOU
    Include user in rule if user is in any of the OUs defined in the IncludeOU parameter

    .PARAMETER ExcludeOU
    Exclude user from rule if users are in any of the OUs defined in the ExcludeOU parameter

    .PARAMETER ExcludeOUFromOtherRules
    Exclude users from rule if the user is in any of the OUs defined in the IncludeOU parameter in all other rules above it

    .PARAMETER IncludeGroup
    Include user in rule if users are direct members of any of the groups defined in the IncludeGroup parameter. Groups are given by distinguished name.

    .PARAMETER ExcludeGroup
    Exclude user from rule if users are direct members of any of the groups defined in the ExcludeGroup parameter. Groups are given by distinguished name.

    .PARAMETER ReminderDays
    Days before expiration to send reminder. If not set and ProcessManagersOnly is not set, the rule will throw an error.

    .PARAMETER ManagerReminder
    Parameter description

    .PARAMETER ManagerNotCompliant
    Parameter description

    .PARAMETER ManagerNotCompliantDisplayName
    Parameter description

    .PARAMETER ManagerNotCompliantEmailAddress
    Parameter description

    .PARAMETER ManagerNotCompliantDisabled
    Parameter description

    .PARAMETER ManagerNotCompliantMissing
    Parameter description

    .PARAMETER ManagerNotCompliantMissingEmail
    Parameter description

    .PARAMETER ManagerNotCompliantLastLogonDays
    Parameter description

    .PARAMETER SecurityEscalation
    Parameter description

    .PARAMETER SecurityEscalationDisplayName
    Parameter description

    .PARAMETER SecurityEscalationEmailAddress
    Parameter description

    .PARAMETER OverwriteEmailProperty
    Overwrite email property for specific rule. This is used to overwrite the email address of the user in the rule.
    For example, if the user has an email address in the property 'mail' and you want to use the property 'ExtensionAttribute7' instead,
    you can set this parameter to 'ExtensionAttribute7'. The email address will be used for the user in the rule.

    .PARAMETER OverwriteManagerProperty
    Overwrite manager property for specific rule. This is used to overwrite the manager of the user in the rule.
    For example, if the user has a manager in the property 'manager' and you want to use the property 'ExtensionAttribute8' instead,
    you can set this parameter to 'ExtensionAttribute8'. The manager will be used for the user in the rule.
    For Active Directory the property holds the DistinguishedName or SamAccountName of the manager. Use DistinguishedName
    when several domains have the same SamAccountName. For Entra ID it holds the UserPrincipalName.
    If it is empty, or no such manager is found, the manager from the Manager property is used.

    .PARAMETER OverwriteEmailFromExternalUsers
    Allow to overwrite email from external users for specific rule

    .PARAMETER ProcessManagersOnly
    This parameters is used to process users, but only managers will be notified.
    Sending emails to users within the rule will be skipped completly.
    This is useful if users would have email addresses, that would normally trigger an email to them.

    .PARAMETER DisableDays
    Define days to disable the user. This is used to disable users that are not already expired.

    .PARAMETER DisableWhatIf
    If set, the user will not be disabled, but a message will be shown that the user would be disabled.

    .PARAMETER DisableType
    Type of comparison to use for the DisableDays parameter. Default is 'eq'.
    Possible values are 'eq', 'in', 'lt', 'gt'.
    'eq' - Days of expiration has to be equal to the value of DisableDays
    'in' - Days of expiration has to be in the value of DisableDays
    'lt' - Days of expiration has to be less than the value of DisableDays
    'gt' - Days of expiration has to be greater than the value of DisableDays

    .EXAMPLE
    An example

    .NOTES
    General notes
    #>
    [CmdletBinding()]
    param(
        [scriptblock] $ReminderConfiguration,
        [parameter(Mandatory)][string] $Name,
        [switch] $Enable,
        [switch] $IncludeExpiring,
        [switch] $IncludePasswordNeverExpires,
        [nullable[int]]$PasswordNeverExpiresDays,
        [string[]] $IncludeNameProperties,
        [string[]] $IncludeName,

        [string[]] $ExcludeNameProperties,
        [string[]] $ExcludeName,

        [string[]] $IncludeOU,
        [switch] $ExcludeOUFromOtherRules,

        [string[]] $ExcludeOU,
        [string[]] $IncludeGroup,
        [string[]] $ExcludeGroup,

        [alias('ExpirationDays', 'Days')][Array] $ReminderDays,

        [switch] $ManagerReminder,

        [switch] $ManagerNotCompliant,
        [string] $ManagerNotCompliantDisplayName,
        [string] $ManagerNotCompliantEmailAddress,

        [switch] $ManagerNotCompliantDisabled,
        [switch] $ManagerNotCompliantMissing,
        [switch]$ManagerNotCompliantMissingEmail,
        [nullable[int]] $ManagerNotCompliantLastLogonDays,

        [switch] $SecurityEscalation,
        [string] $SecurityEscalationDisplayName,
        [string] $SecurityEscalationEmailAddress,

        [string] $OverwriteEmailProperty,
        [string] $OverwriteManagerProperty,

        [switch] $ProcessManagersOnly,

        [switch] $OverwriteEmailFromExternalUsers,

        [ValidateSet('eq', 'in', 'lt', 'gt')][string] $DisableType = 'eq',
        [Array] $DisableDays,
        [switch] $DisableWhatIf

    )
    # Check if the parameters are set correctly
    if (-not $ProcessManagersOnly) {
        if ($null -eq $ReminderDays) {
            $ErrorMessage = "'ReminderDays' is required for rule '$Name', unless 'ProcessManagersOnly' is set. This is to make sure the rule is not skipped completly."
            Write-Color -Text "[e]", " Processing rule ", $Name, " failed because of error: ", $ErrorMessage -Color Yellow, White, Red
            return [ordered] @{
                Type  = 'PasswordConfigurationRule'
                Error = $ErrorMessage
            }
        }
    }
    foreach ($Filter in 'IncludeName', 'ExcludeName') {
        # Without the properties to compare, ExcludeName would leave nobody out and IncludeName would find nobody
        if ($PSBoundParameters[$Filter] -and -not $PSBoundParameters["$($Filter)Properties"]) {
            $ErrorMessage = "'$($Filter)Properties' is required for rule '$Name' when '$Filter' is set. It names the properties to compare, such as 'SamAccountName'."
            Write-Color -Text "[e]", " Processing rule ", $Name, " failed because of error: ", $ErrorMessage -Color Yellow, White, Red
            return [ordered] @{
                Type  = 'PasswordConfigurationRule'
                Error = $ErrorMessage
            }
        }
    }
    # Logic to check if the DisableDays is set and if the DisableType is valid
    if ($DisableDays.Count -gt 0) {
        if ($DisableType -in 'eq', 'lt', 'gt') {
            if ($DisableDays.Count -gt 1) {
                $ErrorMessage = "Only one number for 'DisableDays' can be specified for Rule when using comparison types 'eq', 'lt', and 'gt'. Current values are $($DisableDays -join ', ') for '$DisableType'"
                Write-Color -Text "[e]", " Processing rule ", $Name, " failed because of error: ", $ErrorMessage -Color Yellow, White, Red
                return [ordered] @{
                    Type  = 'PasswordConfigurationRule'
                    Error = $ErrorMessage
                }
            } else {
                $DisableDaysToUse = $DisableDays[0]
            }
        } else {
            $DisableDaysToUse = $DisableDays
        }
    }

    $Output = [ordered] @{
        Name                            = $Name
        Enable                          = $Enable.IsPresent
        IncludeExpiring                 = $IncludeExpiring.IsPresent
        IncludePasswordNeverExpires     = $IncludePasswordNeverExpires.IsPresent
        Reminders                       = $ReminderDays
        PasswordNeverExpiresDays        = $PasswordNeverExpiresDays
        IncludeNameProperties           = $IncludeNameProperties
        IncludeName                     = $IncludeName
        ExcludeNameProperties           = $ExcludeNameProperties
        ExcludeName                     = $ExcludeName
        IncludeOU                       = $IncludeOU
        ExcludeOUFromOtherRules         = $ExcludeOUFromOtherRules.IsPresent
        ExcludeOU                       = $ExcludeOU
        IncludeGroup                    = $IncludeGroup
        ExcludeGroup                    = $ExcludeGroup
        SendToManager                   = [ordered] @{}

        ProcessManagersOnly             = $ProcessManagersOnly.IsPresent

        OverwriteEmailProperty          = $OverwriteEmailProperty
        # properties to overwrite manager based on different field
        OverwriteManagerProperty        = $OverwriteManagerProperty

        OverwriteEmailFromExternalUsers = $OverwriteEmailFromExternalUsers.IsPresent

        DisableType                     = $DisableType
        DisableDays                     = $DisableDaysToUse
        DisableWhatIf                   = $DisableWhatIf.IsPresent
    }
    $Output.SendToManager['Manager'] = [ordered] @{
        Enable    = $false
        Reminders = [ordered] @{}
    }
    $Output.SendToManager['ManagerNotCompliant'] = [ordered] @{
        Enable        = $false
        Manager       = [ordered] @{
            DisplayName  = $ManagerNotCompliantDisplayName
            EmailAddress = $ManagerNotCompliantEmailAddress
        }
        Disabled      = $ManagerNotCompliantDisabled
        Missing       = $ManagerNotCompliantMissing
        MissingEmail  = $ManagerNotCompliantMissingEmail
        LastLogon     = if ($PSBoundParameters.ContainsKey('ManagerNotCompliantLastLogonDays')) { $true } else { $false }
        LastLogonDays = $ManagerNotCompliantLastLogonDays
        Reminders     = [ordered] @{ }
    }
    $Output.SendToManager['SecurityEscalation'] = [ordered] @{
        Enable    = $false
        Manager   = [ordered] @{
            DisplayName  = $SecurityEscalationDisplayName
            EmailAddress = $SecurityEscalationEmailAddress
        }
        Reminders = [ordered] @{}
    }
    if ($ManagerReminder) {
        $Output.SendToManager['Manager'].Enable = $true
    }
    if ($ManagerNotCompliant) {
        $Output.SendToManager['ManagerNotCompliant'].Enable = $true
    }
    if ($SecurityEscalation) {
        $Output.SendToManager['SecurityEscalation'].Enable = $true
    }
    if ($ReminderConfiguration) {
        try {
            $RemindersExecution = & $ReminderConfiguration
        } catch {
            Write-Color -Text "[e]", " Processing rule ", $Output.Name, " failed because of error: ", $_.Exception.Message -Color Yellow, White, Red
            return [ordered] @{
                Type  = 'PasswordConfigurationRule'
                Error = $_.Exception.Message
            }
        }
        $ManagerRemindersFound = $false
        foreach ($Reminder in $RemindersExecution) {
            if ($Reminder.Type -eq 'Manager') {
                foreach ($ReminderReminders in $Reminder.Reminders) {
                    $Output.SendToManager['Manager'].Reminders += $ReminderReminders
                    $ManagerRemindersFound = $true
                }
            } elseif ($Reminder.Type -eq 'ManagerNotCompliant') {
                foreach ($ReminderReminders in $Reminder.Reminders) {
                    $Output.SendToManager['ManagerNotCompliant'].Reminders += $ReminderReminders
                    $ManagerRemindersFound = $true
                }
            } elseif ($Reminder.Type -eq 'Security') {
                foreach ($ReminderReminders in $Reminder.Reminders) {
                    $Output.SendToManager['SecurityEscalation'].Reminders += $ReminderReminders
                    $ManagerRemindersFound = $true
                }
            } else {
                # Should not happen
                throw "Invalid reminder type: $($Reminder.Type)"
            }
        }
        if ($ProcessManagersOnly) {
            if (-not $ManagerRemindersFound) {
                $ErrorMessage = "At least 1 reminder in 'ReminderConfiguration' is required for rule '$Name' when 'ProcessManagersOnly' is set. This is to make sure the rule is not skipped completly."
                Write-Color -Text "[e]", " Processing rule ", $Name, " failed because of error: ", $ErrorMessage -Color Yellow, White, Red
                return [ordered] @{
                    Type  = 'PasswordConfigurationRule'
                    Error = $ErrorMessage
                }
            }
        }
    }

    Remove-EmptyValue -Hashtable $Output -Recursive -Rerun 2
    $Configuration = [ordered] @{
        Type     = 'PasswordConfigurationRule'
        Settings = $Output
    }
    $Configuration
}