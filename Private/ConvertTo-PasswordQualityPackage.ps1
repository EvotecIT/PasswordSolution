function ConvertTo-PasswordQualityPackage {
    <#
    .SYNOPSIS
    Turns the result of Find-PasswordQuality into the datasets, figures and findings of a run package.

    .DESCRIPTION
    Only the columns named here are copied. Passwords, hashes, matched list entries and paths to password lists are
    never read.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Collections.IDictionary] $RunData,
        [AllowNull()][Array] $User
    )
    $Problems = @(
        @{ Property = 'WeakPassword'; Key = 'weak-password'; Label = 'Weak password'; Severity = 'Critical'; Title = 'Enabled accounts with a known weak password'; Fix = 'Have the passwords changed now.' }
        @{ Property = 'EmptyPassword'; Key = 'empty-password'; Label = 'Empty password'; Severity = 'Critical'; Title = 'Enabled accounts with an empty password'; Fix = 'Set a password or disable the accounts.' }
        @{ Property = 'DuplicatePasswordGroups'; Key = 'shared-password'; Label = 'Shared password'; Severity = 'High'; Title = 'Enabled accounts that share a password with another account'; Fix = 'Give every account its own password.' }
        @{ Property = 'ClearTextPassword'; Key = 'clear-text-password'; Label = 'Password stored with reversible encryption'; Severity = 'Critical'; Title = 'Enabled accounts whose password can be read in clear text'; Fix = 'Turn off reversible encryption, then change the passwords.' }
        @{ Property = 'LMHash'; Key = 'lm-hash'; Label = 'LM hash stored'; Severity = 'High'; Title = 'Enabled accounts with a stored LM hash'; Fix = 'Turn off LM hash storage, then change the passwords.' }
        @{ Property = 'PasswordNotRequired'; Key = 'password-not-required'; Label = 'Password not required'; Severity = 'Medium'; Title = 'Enabled accounts that need no password'; Fix = 'Clear the setting that allows an empty password.' }
        @{ Property = 'PasswordNeverExpires'; Key = 'password-never-expires'; Label = 'Password never expires'; Severity = 'Low'; Title = 'Enabled accounts whose password never expires'; Fix = 'Let the password expire, or use managed service accounts.' }
        @{ Property = 'Kerberoastable'; Key = 'kerberoastable'; Label = 'Kerberoastable'; Severity = 'Medium'; Title = 'Enabled accounts open to Kerberoasting'; Fix = 'Use managed service accounts or long random passwords.' }
        @{ Property = 'PreAuthNotRequired'; Key = 'pre-auth-not-required'; Label = 'Kerberos pre-authentication not required'; Severity = 'High'; Title = 'Enabled accounts without Kerberos pre-authentication'; Fix = 'Require Kerberos pre-authentication.' }
        @{ Property = 'DESEncryptionOnly'; Key = 'des-encryption-only'; Label = 'DES encryption only'; Severity = 'High'; Title = 'Enabled accounts limited to DES encryption'; Fix = 'Clear the DES setting.' }
        @{ Property = 'AESKeysMissing'; Key = 'aes-keys-missing'; Label = 'AES keys missing'; Severity = 'Medium'; Title = 'Enabled accounts without AES keys'; Fix = 'Change the passwords, which creates the keys.' }
        @{ Property = 'DelegatableAdmins'; Key = 'delegatable-admin'; Label = 'Administrator that can be delegated'; Severity = 'Medium'; Title = 'Enabled administrators that can be delegated'; Fix = 'Mark the accounts as sensitive, or add them to Protected Users.' }
        @{ Property = 'SmartCardUsersWithPassword'; Key = 'smart-card-with-password'; Label = 'Smart card user with a password'; Severity = 'Medium'; Title = 'Enabled smart card users who still have a password'; Fix = 'Clear and set the smart card requirement again to randomize the password.' }
    )
    # These come from the directory, everything else from the replicated password data
    $DirectoryProperties = 'PasswordNotRequired', 'PasswordNeverExpires'

    # Numbered by size and first member, so the label says nothing about the password
    $Groups = @{}
    foreach ($Account in $User) {
        $Label = $Account.DuplicatePasswordGroups
        if ($Label) {
            if (-not $Groups[$Label]) {
                $Groups[$Label] = @{ Accounts = [System.Collections.Generic.List[object]]::new() }
            }
            $Groups[$Label].Accounts.Add($Account)
        }
    }
    $GroupRows = [System.Collections.Generic.List[object]]::new()
    foreach ($Label in $Groups.Keys) {
        [string[]] $Names = $Groups[$Label].Accounts | ForEach-Object { "$($_.Domain)\$($_.SamAccountName)" }
        [Array]::Sort($Names, [System.StringComparer]::OrdinalIgnoreCase)
        $Groups[$Label]['First'] = $Names[0]
        # Members outside the scope of the report are counted too
        $Groups[$Label]['Members'] = [Math]::Max($Names.Count, [int] $RunData.GroupSizes[$Label])
    }
    $Number = 0
    foreach ($Group in $Groups.Values | Sort-Object -Property @{ Expression = { $_.Members }; Descending = $true }, @{ Expression = { $_.First } }) {
        $Number++
        $Group['Label'] = "Group $Number"
        $EnabledMembers = @($Group.Accounts | Where-Object { $_.Enabled -eq $true }).Count
        $GroupRows.Add([ordered] @{
                group           = $Group.Label
                members         = $Group.Members
                enabledMembers  = $EnabledMembers
                disabledMembers = $Group.Accounts.Count - $EnabledMembers
                domains         = Join-PasswordPackageList -Value ($Group.Accounts.Domain | Sort-Object -Unique)
            })
    }

    $Flagged = @{}
    foreach ($Problem in $Problems) {
        $Flagged[$Problem.Key] = [System.Collections.Generic.List[object]]::new()
    }
    $EnabledCount = 0
    $DisabledCount = 0
    $Rows = @(foreach ($Account in $User) {
        $Enabled = $Account.Enabled -eq $true
        if ($Enabled) { $EnabledCount++ } else { $DisabledCount++ }
        $Checked = $RunData.PasswordsRead -and $Account.Domain -notin $RunData.UnreadDomains
        $Values = [ordered] @{
            name           = if ($Account.DisplayName) { $Account.DisplayName } else { $Account.Name }
            samAccountName = $Account.SamAccountName
            domain         = $Account.Domain
            enabled        = $Account.Enabled
            problems       = 0
        }
        $Found = foreach ($Problem in $Problems) {
            $Property = $Problem.Property
            if ($Property -notin $DirectoryProperties -and (-not $Checked -or ($Property -eq 'WeakPassword' -and -not $RunData.WeakPasswordsChecked))) {
                # Not checked is not the same as no problem
                continue
            }
            $Column = $Property.Substring(0, 1).ToLowerInvariant() + $Property.Substring(1)
            if ($Property -eq 'DuplicatePasswordGroups') {
                $Group = if ($Account.DuplicatePasswordGroups) { $Groups[$Account.DuplicatePasswordGroups] }
                $Values['sharedPassword'] = [bool] $Group
                if ($Group) {
                    $Values['sharedPasswordGroup'] = $Group.Label
                    $Values['sharedPasswordMembers'] = $Group.Members
                    $Problem
                }
            } elseif ($null -ne $Account.$Property) {
                if ($Property -eq 'LMHash') { $Column = 'lmHashStored' }
                if ($Property -eq 'DESEncryptionOnly') { $Column = 'desEncryptionOnly' }
                if ($Property -eq 'AESKeysMissing') { $Column = 'aesKeysMissing' }
                $Values[$Column] = $Account.$Property -eq $true
                if ($Values[$Column]) {
                    $Problem
                }
            }
        }
        $Values['problems'] = @($Found).Count
        $Values['passwordLastSet'] = $Account.PasswordLastSet
        $Values['passwordAgeDays'] = $Account.PasswordDays
        $Values['lastLogon'] = $Account.LastLogonDate
        $Values['manager'] = $Account.ManagerDisplayName
        $Values['userPrincipalName'] = $Account.UserPrincipalName
        $Values['organizationalUnit'] = $Account.OrganizationalUnit
        $Values['country'] = if ($Account.Country -ne 'Unknown') { $Account.Country }
        $Values['objectGuid'] = $RunData.Identifiers["$($Account.DistinguishedName)"]
        $Row = ConvertTo-PasswordPackageRow -Values $Values
        foreach ($Problem in $Found) {
            if ($Enabled) {
                $Flagged[$Problem.Key].Add($Row)
            }
        }
        $Row
    })

    $Reported = $Problems | Where-Object {
        $_.Property -in $DirectoryProperties -or ($RunData.PasswordsRead -and ($_.Property -ne 'WeakPassword' -or $RunData.WeakPasswordsChecked))
    }
    $Figures = @(
        foreach ($Problem in $Reported) {
            @{ Key = $Problem.Key; Label = $Problem.Label; Kind = 'Count'; Value = $Flagged[$Problem.Key].Count }
        }
        if ($RunData.PasswordsRead) {
            @{ Key = 'shared-password-groups'; Label = 'Groups of accounts with the same password'; Kind = 'Count'; Value = $GroupRows.Count }
        }
        @{ Key = 'users-enabled'; Label = 'Enabled accounts checked'; Kind = 'Count'; Value = $EnabledCount }
        @{ Key = 'users-disabled'; Label = 'Disabled accounts checked'; Kind = 'Count'; Value = $DisabledCount }
    )
    $Findings = foreach ($Problem in $Reported) {
        $Affected = $Flagged[$Problem.Key]
        if ($Affected.Count) {
            $ReasonColumn = if ($Problem.Property -eq 'DuplicatePasswordGroups') { 'sharedPasswordGroup' }
            @{
                Id          = $Problem.Key
                Severity    = $Problem.Severity
                Title       = $Problem.Title
                Fix         = $Problem.Fix
                Area        = 'Password quality'
                ObjectCount = $Affected.Count
                Objects     = @(ConvertTo-PasswordPackageObject -Row $Affected.ToArray() -ReasonColumn $ReasonColumn)
            }
        }
    }
    $Gaps = @(
        $RunData.Gaps
        if ($RunData.PasswordsRead -and -not $RunData.WeakPasswordsChecked) {
            'Weak passwords were not checked, because no list of weak passwords was given.'
        }
    )
    @{
        Title   = 'Password quality'
        Verdict = "$(@($Rows | Where-Object { $_['enabled'] -eq $true -and $_['problems'] -gt 0 }).Count) of $EnabledCount enabled accounts have at least one password problem."
        Page    = @{
            Title   = 'Password quality'
            Summary = 'Accounts with weak, shared, empty or badly protected passwords.'
            Icon    = 'key'
            Group   = 'Security'
        }
        Scope   = @($RunData.Scopes)
        Gap     = @($Gaps | ForEach-Object { ConvertTo-PasswordPackageText -Text $_ })
        Figure  = $Figures
        Finding = @($Findings)
        Dataset = @(
            @{
                Key         = 'password-quality'
                Filters     = @('weakPassword', 'emptyPassword', 'sharedPassword', 'clearTextPassword', 'lmHashStored', 'preAuthNotRequired', 'desEncryptionOnly', 'kerberoastable', 'aesKeysMissing', 'delegatableAdmins', 'smartCardUsersWithPassword', 'passwordNotRequired')
                ObjectKind  = 'user'
                Title       = 'Password quality'
                Description = 'Every account with its password problems. A problem that was not checked is left empty.'
                Columns     = @(
                    @{ Key = 'name'; Label = 'Name'; Type = 'Text' }
                    @{ Key = 'domain'; Label = 'Domain'; Type = 'Text' }
                    @{ Key = 'enabled'; Label = 'Enabled'; Type = 'Boolean' }
                    @{ Key = 'problems'; Label = 'Problems'; Type = 'Number' }
                    @{ Key = 'weakPassword'; Label = 'Weak password'; Type = 'Boolean' }
                    @{ Key = 'emptyPassword'; Label = 'Empty password'; Type = 'Boolean' }
                    @{ Key = 'sharedPassword'; Label = 'Shared password'; Type = 'Boolean' }
                    @{ Key = 'clearTextPassword'; Label = 'Reversible encryption'; Type = 'Boolean' }
                    @{ Key = 'samAccountName'; Label = 'Account name'; Type = 'Text' }
                    @{ Key = 'sharedPasswordGroup'; Label = 'Shared password group'; Type = 'Text' }
                    @{ Key = 'sharedPasswordMembers'; Label = 'Accounts in the group'; Type = 'Number' }
                    @{ Key = 'lmHashStored'; Label = 'LM hash stored'; Type = 'Boolean' }
                    @{ Key = 'passwordNotRequired'; Label = 'Password not required'; Type = 'Boolean' }
                    @{ Key = 'passwordNeverExpires'; Label = 'Password never expires'; Type = 'Boolean' }
                    @{ Key = 'kerberoastable'; Label = 'Kerberoastable'; Type = 'Boolean' }
                    @{ Key = 'preAuthNotRequired'; Label = 'Pre-authentication not required'; Type = 'Boolean' }
                    @{ Key = 'desEncryptionOnly'; Label = 'DES encryption only'; Type = 'Boolean' }
                    @{ Key = 'aesKeysMissing'; Label = 'AES keys missing'; Type = 'Boolean' }
                    @{ Key = 'delegatableAdmins'; Label = 'Administrator that can be delegated'; Type = 'Boolean' }
                    @{ Key = 'smartCardUsersWithPassword'; Label = 'Smart card user with a password'; Type = 'Boolean' }
                    @{ Key = 'passwordLastSet'; Label = 'Password last set'; Type = 'DateTime' }
                    @{ Key = 'passwordAgeDays'; Label = 'Password age in days'; Type = 'Number' }
                    @{ Key = 'lastLogon'; Label = 'Last logon'; Type = 'DateTime' }
                    @{ Key = 'manager'; Label = 'Manager'; Type = 'Text' }
                    @{ Key = 'userPrincipalName'; Label = 'User principal name'; Type = 'Text' }
                    @{ Key = 'organizationalUnit'; Label = 'Organizational unit'; Type = 'Text' }
                    @{ Key = 'country'; Label = 'Country'; Type = 'Text' }
                    @{ Key = 'objectGuid'; Label = 'Object GUID'; Type = 'Text' }
                )
                Rows        = @($Rows | Sort-Object -Property { $_['enabled'] -ne $true }, @{ Expression = { $_['problems'] }; Descending = $true }, { $_['name'] })
            }
            @{
                Key         = 'shared-passwords'
                Title       = 'Shared passwords'
                Description = 'Groups of accounts with the same password. The group numbers mean nothing outside this run.'
                Columns     = @(
                    @{ Key = 'group'; Label = 'Group'; Type = 'Text' }
                    @{ Key = 'members'; Label = 'Accounts'; Type = 'Number' }
                    @{ Key = 'enabledMembers'; Label = 'Enabled accounts'; Type = 'Number' }
                    @{ Key = 'disabledMembers'; Label = 'Disabled accounts'; Type = 'Number' }
                    @{ Key = 'domains'; Label = 'Domains'; Type = 'Text' }
                )
                Rows        = $GroupRows.ToArray()
            }
        )
    }
}
