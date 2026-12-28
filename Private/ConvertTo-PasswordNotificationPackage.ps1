function ConvertTo-PasswordNotificationPackage {
    <#
    .SYNOPSIS
    Turns the state of a notification run into the datasets, figures and findings of a run package.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Collections.IDictionary] $RunData,
        [AllowNull()][System.Collections.IDictionary] $CachedUsers,
        [Parameter(Mandatory)][System.Collections.IDictionary] $Summary,
        [AllowNull()][System.Collections.IDictionary] $SummarySearch,
        [AllowNull()][System.Collections.IDictionary] $UserSection,
        [AllowNull()][System.Collections.IDictionary] $ManagerSection,
        [AllowNull()][System.Collections.IDictionary] $EmailParameters,
        [datetime] $TodayDate,
        [bool] $EntraEnabled,
        [bool] $ManagerOverwritten,
        [datetime] $Started,
        # The result of the run that a retry completes, from Get-PasswordNotificationBaseline
        [AllowNull()][System.Collections.IDictionary] $Baseline
    )
    $Secret = Get-PasswordMailSecret -EmailParameters $EmailParameters

    # Notifications
    $Notifications = @(foreach ($Delivery in $Summary['Deliveries']) {
        $Delivery['Retry'] = $null -ne $Baseline
        if ($Delivery.UserKey) {
            $Identifier = $RunData.Identifiers[$Delivery.UserKey]
            if ($EntraEnabled) { $Delivery['EntraObjectId'] = $Identifier } else { $Delivery['ObjectGuid'] = $Identifier }
        }
        ConvertTo-PasswordNotificationRow -Record $Delivery.Record -RecipientType $Delivery.RecipientType -Delivery $Delivery -Secret $Secret
    })
    if ($Baseline) {
        # A message that was sent again replaces the failed one, so nobody is counted twice
        $Retried = @{}
        foreach ($Row in $Notifications) {
            $Retried["$($Row['domain'])|$($Row['userPrincipalName'])|$($Row['rule'])"] = $true
        }
        $Notifications = @(
            $Baseline.Notifications | Where-Object { $_['recipientType'] -ne 'User' -or -not $Retried["$($_['domain'])|$($_['userPrincipalName'])|$($_['rule'])"] }
            $Notifications
        )
    }
    $Outcomes = @{}
    foreach ($Row in $Notifications | Where-Object { $_['recipientType'] -eq 'User' }) {
        $Outcomes["$($Row['objectGuid'])$($Row['entraObjectId'])"] = switch ($Row['result']) {
            'Sent' { if ($Row['testRecipient']) { 'Sent to a test recipient' } else { 'Notified' } }
            'Uncertain' { 'Delivery uncertain' }
            default { $_ }
        }
    }

    # Users in scope, those who were skipped and managers that can't be used
    $Users = [System.Collections.Generic.List[object]]::new()
    $Skipped = [System.Collections.Generic.List[object]]::new()
    $Managers = [ordered] @{}
    $ManagerProblems = @{
        'Missing'            = 'No manager set'
        'No email'           = 'No email address'
        'Enabled, bad email' = 'Email address is not valid'
        'Disabled'           = 'Manager is disabled'
    }
    $ObjectColumn = if ($EntraEnabled) { 'entraObjectId' } else { 'objectGuid' }
    foreach ($User in $CachedUsers.Values) {
        if ($User.Type -eq 'Contact') {
            continue
        }
        $UserKey = if ($EntraEnabled) { $User.UserPrincipalName } else { $User.DistinguishedName }
        $Coverage = $Summary['Coverage'][$UserKey]
        $Enabled = $User.Enabled -ne $false
        # Without the date of the last password change, everything calculated from it is unknown
        $PasswordLastSet = if ($User.PasswordLastSet -is [datetime] -and $User.PasswordLastSet.Year -gt 1601) { $User.PasswordLastSet }
        $DateExpiry = if ($PasswordLastSet -and $User.DateExpiry -is [datetime] -and $User.DateExpiry.Year -gt 1601) { $User.DateExpiry }
        $Expired = if ($User.PasswordNeverExpires -eq $true) { $false } elseif ($DateExpiry) { $DateExpiry.ToUniversalTime() -lt $TodayDate.ToUniversalTime() }
        $HasEmail = $User.EmailAddress -like '*@*'
        $Name = if ($User.DisplayName) { $User.DisplayName } else { $User.Name }

        $Reason = $null
        $Detail = $null
        $Outcome = $Outcomes["$($RunData.Identifiers[$UserKey])"]
        if ($Outcome) {
            if ($Outcome -eq 'No email address') {
                $Reason = $Outcome
            }
        } elseif (-not $Enabled) {
            $Outcome = 'Account disabled'
        } elseif (-not $RunData.RulesProcessed) {
            $Outcome = $null
        } elseif (-not $Coverage -or -not $Coverage.Rule) {
            $Outcome = 'Skipped'
            $Reason = 'Not covered by a rule'
            $Detail = Join-PasswordPackageList -Value $Coverage.Reasons
        } elseif ($null -eq $User.DaysToExpire) {
            $Outcome = 'Skipped'
            $Reason = 'No password date'
            $Detail = 'The password was never set, must be changed at next logon, or the account that runs the module can not read the date.'
        } elseif ($Summary['Notify'][$UserKey]) {
            $Outcome = 'Skipped'
            if ($UserSection.Enable) {
                $Reason = 'Not processed'
                $Detail = if ($UserSection.SendCountMaximum -gt 0) { "The limit of $($UserSection.SendCountMaximum) messages in one run was reached." } else { 'The run ended before this user.' }
            } else {
                $Reason = 'User notifications are turned off'
            }
        } elseif ($Baseline) {
            # A retry looks only at failed messages. The others keep the outcome of the original run
            $Outcome = $Baseline.Outcomes["$($RunData.Identifiers[$UserKey])"]
        } elseif ($Coverage.ManagersOnly) {
            $Outcome = 'Only the manager is notified'
        } else {
            $Outcome = 'Not due today'
        }

        $Row = ConvertTo-PasswordPackageRow -Values ([ordered] @{
                name                 = $Name
                userPrincipalName    = $User.UserPrincipalName
                samAccountName       = $User.SamAccountName
                domain               = $User.Domain
                enabled              = $User.Enabled
                daysToExpire         = $(if ($PasswordLastSet) { $User.DaysToExpire })
                passwordExpires      = $DateExpiry
                passwordExpired      = $Expired
                passwordAgeDays      = $(if ($PasswordLastSet) { $User.PasswordDays })
                passwordLastSet      = $PasswordLastSet
                passwordNeverExpires = $User.PasswordNeverExpires
                changeAtNextLogon    = if ($EntraEnabled) { $User.ForceChangePasswordNextSignIn } else { $User.PasswordAtNextLogon }
                passwordNotRequired  = $User.PasswordNotRequired
                hasEmailAddress      = $HasEmail
                outcome              = $Outcome
                rule                 = if ($User.RuleName) { $User.RuleName } else { $Coverage.Rule }
                manager              = $User.ManagerDisplayName
                managerEmail         = $User.ManagerEmail
                managerStatus        = $User.ManagerStatus
                lastLogon            = $User.LastLogonDate
                hasMailbox           = $(if ($User.HasMailbox -in 'Yes', 'No') { $User.HasMailbox -eq 'Yes' })
                userType             = $User.UserType
                synchronized         = $User.IsSynchronized
                licensed             = $User.IsLicensed
                organizationalUnit   = $User.OrganizationalUnit
                country              = $(if ($User.Country -ne 'Unknown') { $User.Country })
                $ObjectColumn        = $RunData.Identifiers[$UserKey]
            })
        $Users.Add($Row)

        if ($Reason) {
            $SkippedRow = [ordered] @{}
            foreach ($Column in 'name', 'userPrincipalName', 'samAccountName', 'domain') {
                if ($Row.Contains($Column)) { $SkippedRow[$Column] = $Row[$Column] }
            }
            $SkippedRow['reason'] = $Reason
            if ($Detail) { $SkippedRow['detail'] = ConvertTo-PasswordPackageText -Text $Detail }
            foreach ($Column in 'rule', 'daysToExpire', $ObjectColumn) {
                if ($Row.Contains($Column)) { $SkippedRow[$Column] = $Row[$Column] }
            }
            $Skipped.Add($SkippedRow)
        }

        $Problem = $ManagerProblems["$($User.ManagerStatus)"]
        if ($Enabled -and $Problem) {
            $ManagerName = $User.ManagerDisplayName
            $ManagerIdentifier = $null
            if ($Problem -eq 'No manager set') {
                $ManagerKey = "|$($User.Domain)"
            } elseif ($EntraEnabled) {
                $ManagerIdentifier = $RunData.ManagerIdentifiers[$UserKey]
                $ManagerKey = "$ManagerIdentifier|$ManagerName"
            } elseif ($ManagerOverwritten) {
                # The manager comes from another attribute, so ManagerDN may name somebody else
                $ManagerKey = "$($User.ManagerSamAccountName)|$ManagerName"
            } else {
                $ManagerIdentifier = $RunData.Identifiers["$($User.ManagerDN)"]
                $ManagerKey = "$($User.ManagerDN)"
                if (-not $ManagerName -and -not $User.ManagerSamAccountName -and -not $ManagerIdentifier) {
                    $Problem = 'Manager was not found'
                    $ManagerName = $User.ManagerDN
                }
            }
            if (-not $Managers["$Problem|$ManagerKey"]) {
                $Managers["$Problem|$ManagerKey"] = @{
                    Values   = [ordered] @{
                        problem               = $Problem
                        managerName           = $ManagerName
                        managerSamAccountName = $User.ManagerSamAccountName
                        managerEmail          = $User.ManagerEmail
                        affectedAccounts      = 0
                        accounts              = $null
                        domain                = $User.Domain
                        lastLogonDays         = $User.ManagerLastLogonDays
                        $ObjectColumn         = $ManagerIdentifier
                    }
                    Accounts = [System.Collections.Generic.List[string]]::new()
                }
                if ($Problem -ne 'No manager set' -and -not $EntraEnabled) {
                    # The manager can be in another domain than the account
                    $Managers["$Problem|$ManagerKey"].Values['domain'] = if (-not $ManagerOverwritten -and "$($User.ManagerDN)" -match 'DC=') {
                        (@([regex]::Matches($User.ManagerDN, '(?i)(?<=(^|,)DC=)[^,]+') | ForEach-Object { $_.Value }) -join '.')
                    }
                }
            }
            $Managers["$Problem|$ManagerKey"].Accounts.Add("$(if ($User.SamAccountName) { $User.SamAccountName } else { $User.UserPrincipalName })")
        }
    }
    $ManagerRows = @(foreach ($Manager in $Managers.Values) {
        $Manager.Values['affectedAccounts'] = $Manager.Accounts.Count
        $Manager.Values['accounts'] = Join-PasswordPackageList -Value $Manager.Accounts
        ConvertTo-PasswordPackageRow -Values $Manager.Values
    })

    # Rows are shown in the order they are written, so what needs attention comes first
    $ResultOrder = @{ 'Failed' = 0; 'Uncertain' = 1; 'No email address' = 2; 'Sent' = 3 }
    $SoonestFirst = { if ($_.Contains('daysToExpire')) { $_['daysToExpire'] } else { [int]::MaxValue } }
    $Datasets = [System.Collections.Generic.List[object]]::new()
    # The kind is for Active Directory objects only
    $ObjectKind = if (-not $EntraEnabled) { 'user' }
    $IdentifierColumn = if ($EntraEnabled) {
        @{ Key = 'entraObjectId'; Label = 'Entra object ID'; Type = 'Text' }
    } else {
        @{ Key = 'objectGuid'; Label = 'Object GUID'; Type = 'Text' }
    }
    $Datasets.Add(@{
            Key         = 'notifications'
            Filters     = @('result', 'recipientType', 'retry', 'testRecipient')
            Title       = 'Notifications'
            Description = 'Every message to users, managers, security and administrators with its result. Sent means the mail server accepted it.'
            Columns     = @(
                @{ Key = 'recipientName'; Label = 'Recipient'; Type = 'Text' }
                @{ Key = 'recipientType'; Label = 'Recipient type'; Type = 'Text' }
                @{ Key = 'result'; Label = 'Result'; Type = 'Text'; Tones = @{ 'Failed' = 'Danger'; 'Uncertain' = 'Warning'; 'No email address' = 'Warning'; 'Sent' = 'Success' } }
                @{ Key = 'error'; Label = 'Error'; Type = 'Text' }
                @{ Key = 'daysToExpire'; Label = 'Days left'; Type = 'Number' }
                @{ Key = 'rule'; Label = 'Rule'; Type = 'Text' }
                @{ Key = 'sentTo'; Label = 'Sent to'; Type = 'Text' }
                @{ Key = 'time'; Label = 'Time'; Type = 'DateTime' }
                @{ Key = 'template'; Label = 'Message'; Type = 'Text' }
                @{ Key = 'testRecipient'; Label = 'Went to a test recipient'; Type = 'Boolean' }
                @{ Key = 'retry'; Label = 'Retry of a failed message'; Type = 'Boolean' }
                @{ Key = 'accountCount'; Label = 'Accounts in the message'; Type = 'Number' }
                @{ Key = 'accounts'; Label = 'Accounts'; Type = 'Text' }
                @{ Key = 'accountDisable'; Label = 'Account disabling'; Type = 'Text' }
                @{ Key = 'accountsDisabled'; Label = 'Managed accounts disabled'; Type = 'Number' }
                @{ Key = 'userPrincipalName'; Label = 'User principal name'; Type = 'Text' }
                @{ Key = 'samAccountName'; Label = 'Account name'; Type = 'Text' }
                @{ Key = 'domain'; Label = 'Domain'; Type = 'Text' }
                @{ Key = 'server'; Label = 'Mail server'; Type = 'Text' }
                @{ Key = 'attempts'; Label = 'Attempts'; Type = 'Number' }
                @{ Key = 'objectGuid'; Label = 'Object GUID'; Type = 'Text' }
                @{ Key = 'entraObjectId'; Label = 'Entra object ID'; Type = 'Text' }
            )
            Rows        = @($Notifications | Sort-Object -Property { $ResultOrder[$_['result']] }, { $_['time'] }, { $_['recipientType'] }, { $_['recipientName'] })
        })
    $Datasets.Add(@{
            Key         = 'skipped-users'
            Filters     = @('reason')
            ObjectKind  = $ObjectKind
            Title       = 'Skipped users'
            Description = 'Enabled users who can not be notified or whom no rule covers. Users whose password is not due today are not listed.'
            Columns     = @(
                @{ Key = 'name'; Label = 'Name'; Type = 'Text' }
                @{ Key = 'reason'; Label = 'Reason'; Type = 'Text'; Tones = @{ 'No email address' = 'Warning'; 'No password date' = 'Warning'; 'Not processed' = 'Warning' } }
                @{ Key = 'detail'; Label = 'Detail'; Type = 'Text' }
                @{ Key = 'rule'; Label = 'Rule'; Type = 'Text' }
                @{ Key = 'daysToExpire'; Label = 'Days left'; Type = 'Number' }
                @{ Key = 'domain'; Label = 'Domain'; Type = 'Text' }
                @{ Key = 'userPrincipalName'; Label = 'User principal name'; Type = 'Text' }
                @{ Key = 'samAccountName'; Label = 'Account name'; Type = 'Text' }
                $IdentifierColumn
            )
            Rows        = @($Skipped | Sort-Object -Property $SoonestFirst, { $_['name'] })
        })
    $Datasets.Add(@{
            Key         = 'manager-problems'
            Filters     = @('problem')
            Title       = 'Managers that can not be notified'
            Description = 'Managers of enabled accounts with missing or unusable data. Accounts without a manager are counted per domain.'
            Columns     = @(
                @{ Key = 'problem'; Label = 'Problem'; Type = 'Text'; Tones = @{ 'No email address' = 'Warning'; 'Email address is not valid' = 'Warning'; 'Manager is disabled' = 'Warning'; 'Manager was not found' = 'Warning' } }
                @{ Key = 'managerName'; Label = 'Manager'; Type = 'Text' }
                @{ Key = 'affectedAccounts'; Label = 'Affected accounts'; Type = 'Number' }
                @{ Key = 'accounts'; Label = 'Accounts'; Type = 'Text' }
                @{ Key = 'managerEmail'; Label = 'Manager email'; Type = 'Text' }
                @{ Key = 'managerSamAccountName'; Label = 'Manager account name'; Type = 'Text' }
                @{ Key = 'domain'; Label = 'Domain'; Type = 'Text' }
                @{ Key = 'lastLogonDays'; Label = 'Days since the manager logged on'; Type = 'Number' }
                $IdentifierColumn
            )
            Rows        = @($ManagerRows | Sort-Object -Property @{ Expression = { $_['affectedAccounts'] }; Descending = $true }, { $_['problem'] }, { $_['managerName'] })
        })
    $Datasets.Add(@{
            Key         = 'users'
            Filters     = @('outcome', 'passwordExpired', 'passwordNeverExpires', 'managerStatus')
            ObjectKind  = $ObjectKind
            Title       = 'Users'
            Description = 'Every user in scope with the state of the password and what this run did.'
            Columns     = @(
                @{ Key = 'name'; Label = 'Name'; Type = 'Text' }
                @{ Key = 'outcome'; Label = 'This run'; Type = 'Text'; Tones = @{ 'Failed' = 'Danger'; 'Delivery uncertain' = 'Warning'; 'No email address' = 'Warning'; 'Skipped' = 'Warning'; 'Notified' = 'Success'; 'Sent to a test recipient' = 'Info' } }
                @{ Key = 'daysToExpire'; Label = 'Days left'; Type = 'Number' }
                @{ Key = 'passwordExpires'; Label = 'Password expires'; Type = 'DateTime' }
                @{ Key = 'passwordNeverExpires'; Label = 'Password never expires'; Type = 'Boolean' }
                @{ Key = 'hasEmailAddress'; Label = 'Has an email address'; Type = 'Boolean' }
                @{ Key = 'manager'; Label = 'Manager'; Type = 'Text' }
                @{ Key = 'domain'; Label = 'Domain'; Type = 'Text' }
                @{ Key = 'userPrincipalName'; Label = 'User principal name'; Type = 'Text' }
                @{ Key = 'samAccountName'; Label = 'Account name'; Type = 'Text' }
                @{ Key = 'enabled'; Label = 'Enabled'; Type = 'Boolean' }
                @{ Key = 'passwordExpired'; Label = 'Password expired'; Type = 'Boolean' }
                @{ Key = 'passwordAgeDays'; Label = 'Password age in days'; Type = 'Number' }
                @{ Key = 'passwordLastSet'; Label = 'Password last set'; Type = 'DateTime' }
                @{ Key = 'changeAtNextLogon'; Label = 'Must change password at next logon'; Type = 'Boolean' }
                @{ Key = 'passwordNotRequired'; Label = 'Password not required'; Type = 'Boolean' }
                @{ Key = 'rule'; Label = 'Rule'; Type = 'Text' }
                @{ Key = 'managerEmail'; Label = 'Manager email'; Type = 'Text' }
                @{ Key = 'managerStatus'; Label = 'Manager status'; Type = 'Text'; Tones = @{ 'Missing' = 'Warning'; 'No email' = 'Warning'; 'Enabled, bad email' = 'Warning'; 'Disabled' = 'Warning' } }
                @{ Key = 'lastLogon'; Label = 'Last logon'; Type = 'DateTime' }
                @{ Key = 'hasMailbox'; Label = 'Has a mailbox'; Type = 'Boolean' }
                @{ Key = 'userType'; Label = 'User type'; Type = 'Text' }
                @{ Key = 'synchronized'; Label = 'Synchronized from Active Directory'; Type = 'Boolean' }
                @{ Key = 'licensed'; Label = 'Licensed'; Type = 'Boolean' }
                @{ Key = 'organizationalUnit'; Label = 'Organizational unit'; Type = 'Text' }
                @{ Key = 'country'; Label = 'Country'; Type = 'Text' }
                $IdentifierColumn
            )
            Rows        = @($Users | Sort-Object -Property { $_['enabled'] -eq $false }, $SoonestFirst, { $_['name'] })
        })
    $Days = @()
    if ($SummarySearch) {
        $Days = @(Get-PasswordNotificationDay -SummarySearch $SummarySearch)
        $Datasets.Add(@{
                Key         = 'notification-days'
                Title       = 'Notifications per day'
                Description = 'The saved notification history, one row per day. A person counts once a day, and as not reached only when no message was sent to them. People without an email address are part of those not reached.'
                Columns     = @(
                    @{ Key = 'day'; Label = 'Day'; Type = 'DateTime' }
                    @{ Key = 'notified'; Label = 'People notified'; Type = 'Number' }
                    @{ Key = 'failed'; Label = 'People not reached'; Type = 'Number' }
                    @{ Key = 'uncertain'; Label = 'Delivery uncertain'; Type = 'Number' }
                    @{ Key = 'withoutEmail'; Label = 'People without an email address'; Type = 'Number' }
                    @{ Key = 'managersNotified'; Label = 'Messages to managers'; Type = 'Number' }
                    @{ Key = 'securityNotified'; Label = 'Messages to security'; Type = 'Number' }
                    @{ Key = 'otherFailed'; Label = 'Failed messages to managers and security'; Type = 'Number' }
                )
                Rows        = @($Days | ForEach-Object { $_.Row } | Sort-Object -Property { $_['day'] } -Descending)
            })
    }

    # Figures and findings are about enabled accounts
    $Count = Measure-PasswordNotification -Row $Notifications
    $EnabledUsers = @($Users | Where-Object { $_['enabled'] -ne $false })
    $ExpiredUsers = @($EnabledUsers | Where-Object { $_['passwordExpired'] -eq $true })
    $ExpiringUsers = @($EnabledUsers | Where-Object { $_['passwordExpired'] -eq $false -and $_.Contains('passwordExpires') -and $_['daysToExpire'] -le 7 })
    $WithoutEmail = @($EnabledUsers | Where-Object { -not $_['hasEmailAddress'] })
    $NoManager = @($EnabledUsers | Where-Object { $_['managerStatus'] -eq 'Missing' })
    $NoDate = @($Skipped | Where-Object { $_['reason'] -eq 'No password date' })
    $NotCovered = @($Skipped | Where-Object { $_['reason'] -eq 'Not covered by a rule' })
    $UnusableManagers = @($ManagerRows | Where-Object { $_['problem'] -ne 'No manager set' })
    $FailedUsers = @($Notifications | Where-Object { $_['recipientType'] -eq 'User' -and $_['result'] -eq 'Failed' })
    $UncertainUsers = @($Notifications | Where-Object { $_['recipientType'] -eq 'User' -and $_['result'] -eq 'Uncertain' })
    $FailedOthers = @($Notifications | Where-Object { $_['recipientType'] -ne 'User' -and $_['result'] -ne 'Sent' })
    # Messages to a user and to the manager can both disable the same account. A retry disables none
    $DisabledAccounts = @($Summary['Deliveries'] | ForEach-Object { $_.DisabledAccounts } | Where-Object { $_ } | Sort-Object -Unique).Count
    if ($Baseline) {
        $DisabledAccounts += $Baseline.AccountsDisabled
    }
    $NotProcessed = @($Skipped | Where-Object { $_['reason'] -eq 'Not processed' }).Count
    $NotReached = $Count.NotReached + $NotProcessed
    $Figures = @(
        @{ Key = 'notified'; Label = 'People notified'; Kind = 'Count'; Value = $Count.Notified }
        @{ Key = 'failed'; Label = 'People not reached'; Kind = 'Count'; Value = $NotReached }
        @{ Key = 'expired'; Label = 'Expired passwords'; Kind = 'Count'; Value = $ExpiredUsers.Count }
        @{ Key = 'expiring-7-days'; Label = 'Expiring within 7 days'; Kind = 'Count'; Value = $ExpiringUsers.Count }
        @{ Key = 'skipped'; Label = 'Skipped users'; Kind = 'Count'; Value = $Skipped.Count }
        @{ Key = 'never-expires'; Label = 'Password never expires'; Kind = 'Count'; Value = @($EnabledUsers | Where-Object { $_['passwordNeverExpires'] }).Count }
        @{ Key = 'without-email'; Label = 'Users without an email address'; Kind = 'Count'; Value = $WithoutEmail.Count }
        @{ Key = 'uncertain'; Label = 'Delivery uncertain'; Kind = 'Count'; Value = $Count.Uncertain }
        @{ Key = 'managers-notified'; Label = 'Managers notified'; Kind = 'Count'; Value = $Count.Managers }
        @{ Key = 'security-notified'; Label = 'Security escalations sent'; Kind = 'Count'; Value = $Count.Security }
        @{ Key = 'other-failed'; Label = 'Failed messages to managers, security and administrators'; Kind = 'Count'; Value = $Count.OtherFailed }
        @{ Key = 'test-messages'; Label = 'People whose message went to a test recipient'; Kind = 'Count'; Value = $Count.Test }
        @{ Key = 'accounts-disabled'; Label = 'Accounts disabled by this run'; Kind = 'Count'; Value = $DisabledAccounts }
        @{ Key = 'without-manager'; Label = 'Users without a manager'; Kind = 'Count'; Value = $NoManager.Count }
        @{ Key = 'managers-unusable'; Label = 'Managers that can not be notified'; Kind = 'Count'; Value = $UnusableManagers.Count }
        @{ Key = 'users-enabled'; Label = 'Enabled users in scope'; Kind = 'Count'; Value = $EnabledUsers.Count }
        @{ Key = 'users-disabled'; Label = 'Disabled users in scope'; Kind = 'Count'; Value = $Users.Count - $EnabledUsers.Count }
    )
    $Findings = @(
        if ($FailedUsers.Count) {
            @{ Id = 'notification-failed'; Severity = 'High'; Title = 'Password reminders that were not delivered'; Fix = 'Fix the cause shown for each user, then run Start-PasswordSolution with -RetryFailedOnly.'; Area = 'Notifications'; ObjectCount = $FailedUsers.Count; Objects = @(ConvertTo-PasswordPackageObject -Row $FailedUsers -ReasonColumn 'error') }
        }
        if ($UncertainUsers.Count) {
            @{ Id = 'notification-uncertain'; Severity = 'Medium'; Title = 'Password reminders with an uncertain delivery'; Fix = 'Check in the mail server log whether these messages were delivered before sending them again.'; Area = 'Notifications'; ObjectCount = $UncertainUsers.Count; Objects = @(ConvertTo-PasswordPackageObject -Row $UncertainUsers -ReasonColumn 'error') }
        }
        if ($FailedOthers.Count) {
            @{ Id = 'other-notification-failed'; Severity = 'High'; Title = 'Messages to managers, security or administrators that were not delivered'; Fix = 'Fix the cause shown for each recipient.'; Area = 'Notifications'; ObjectCount = $FailedOthers.Count; Objects = @(ConvertTo-PasswordPackageObject -Row $FailedOthers -Kind 'recipient' -ReasonColumn 'error') }
        }
        if ($ExpiredUsers.Count) {
            @{ Id = 'password-expired'; Severity = 'Medium'; Title = 'Enabled users with an expired password'; Fix = 'Ask the users to change their passwords, or disable accounts nobody uses.'; Area = 'Passwords'; ObjectCount = $ExpiredUsers.Count; Objects = @(ConvertTo-PasswordPackageObject -Row $ExpiredUsers) }
        }
        if ($WithoutEmail.Count) {
            @{ Id = 'user-without-email'; Severity = 'Medium'; Title = 'Enabled users without an email address'; Detail = 'These users can not be reminded about their password.'; Fix = 'Add an email address, or choose another property with OverwriteEmailProperty.'; Area = 'Directory data'; ObjectCount = $WithoutEmail.Count; Objects = @(ConvertTo-PasswordPackageObject -Row $WithoutEmail) }
        }
        if ($NoDate.Count) {
            @{ Id = 'password-date-missing'; Severity = 'Low'; Title = 'Users without a password date'; Detail = 'The password was never set, must be changed at next logon, or the account that runs the module can not read the date.'; Area = 'Directory data'; ObjectCount = $NoDate.Count; Objects = @(ConvertTo-PasswordPackageObject -Row $NoDate) }
        }
        if ($NotCovered.Count) {
            @{ Id = 'user-not-covered'; Severity = 'Low'; Title = 'Enabled users whom no rule covers'; Detail = 'They get no reminder before their password expires.'; Fix = 'Add a rule for them, or keep them out on purpose.'; Area = 'Rules'; ObjectCount = $NotCovered.Count; Objects = @(ConvertTo-PasswordPackageObject -Row $NotCovered -ReasonColumn 'detail') }
        }
        if ($ManagerSection.Enable -and $UnusableManagers.Count) {
            @{ Id = 'manager-unusable'; Severity = 'Medium'; Title = 'Managers that can not be notified'; Fix = 'Correct the email address, or set an active manager on the accounts.'; Area = 'Directory data'; ObjectCount = $UnusableManagers.Count; Objects = @(ConvertTo-PasswordPackageObject -Row $UnusableManagers -ReasonColumn 'problem') }
        }
        if ($ManagerSection.Enable -and $NoManager.Count) {
            @{ Id = 'user-without-manager'; Severity = 'Low'; Title = 'Enabled users without a manager'; Fix = 'Set the manager in the directory.'; Area = 'Directory data'; ObjectCount = $NoManager.Count; Objects = @(ConvertTo-PasswordPackageObject -Row $NoManager) }
        }
    )
    $TestNote = if ($Count.Test) { ", $($Count.Test) sent to a test recipient" }
    $UncertainNote = if ($Count.Uncertain) { ", $($Count.Uncertain) with an uncertain delivery" }
    [Array] $Causes = @(
        @{ Count = $Count.Failed; Only = 'because the delivery failed'; Part = 'failed delivery' }
        @{ Count = $Count.WithoutEmail; Only = 'because they have no email address'; Part = 'no email address' }
        @{ Count = $NotProcessed; Only = 'because the run did not get to them'; Part = 'not processed' }
    ) | Where-Object { $_.Count }
    $Cause = if ($Causes.Count -eq 1) {
        " $($Causes[0].Only)"
    } elseif ($Causes) {
        " ($(($Causes | ForEach-Object { "$($_.Part): $($_.Count)" }) -join ', '))"
    }
    $Verdict = "$($Count.Notified) $(if ($Count.Notified -eq 1) { 'person' } else { 'people' }) notified, $NotReached not reached$Cause$UncertainNote$TestNote."
    @{
        Title   = 'Password notifications'
        Verdict = $Verdict
        Page    = @{
            Title   = 'Password expiry and notifications'
            Summary = 'Which passwords expire, who was reminded, and who could not be reached.'
            Icon    = 'password'
            Group   = 'Directory hygiene'
        }
        Scope   = @($RunData.Scopes)
        Gap     = @($RunData.Gaps | ForEach-Object { ConvertTo-PasswordPackageText -Text $_ -Secret $Secret })
        Figure  = $Figures
        Finding = $Findings
        # Earlier days, so trends don't start with the first package. The day of this run is in the figures
        History = @($Days | Where-Object { $_.Ended -lt $Started.Date } | ForEach-Object {
                @{
                    Ended  = $_.Ended
                    Values = @{
                        'notified'          = $_.Row['notified']
                        'failed'            = $_.Row['failed']
                        'uncertain'         = $_.Row['uncertain']
                        'managers-notified' = $_.Row['managersNotified']
                        'security-notified' = $_.Row['securityNotified']
                    }
                }
            })
        Dataset = $Datasets.ToArray()
    }
}
