BeforeAll {
    Import-Module Mailozaurr -RequiredVersion 3.0.6 -ErrorAction Stop
    $RepositoryRoot = Split-Path $PSScriptRoot -Parent
    foreach ($File in Get-ChildItem -Path "$RepositoryRoot/Private/*.ps1", "$RepositoryRoot/Public/*.ps1") {
        . $File.FullName
    }

    . "$PSScriptRoot/SyntheticEnvironment.ps1"

    function New-ServiceAccount {
        param([string] $Name = 'service', [string] $NamedManager, [string] $Manager = 'CN=other,OU=Staff,DC=example,DC=com', [int] $Days = 3)
        $Account = New-SyntheticUser -Name $Name -Days $Days -Manager $Manager -Unit 'OU=Services'
        $Account | Add-Member -NotePropertyName 'extensionAttribute1' -NotePropertyValue $NamedManager
        $Account
    }
}

Describe 'Manager from the property named by a rule' {
    BeforeEach {
        Mock Write-Color {}
        $script:Directory = @()
        $script:Contacts = @()
        $script:EntraUsers = @()
        $script:Mail = [System.Collections.Generic.List[object]]::new()
        $script:HistoryPath = Join-Path $TestDrive "$([guid]::NewGuid()).xml"
        $script:ServiceDesk = [PSCustomObject] @{ DisplayName = 'Service desk'; EmailAddress = 'desk@example.com' }
        $script:Rule = @{
            Enable = $true; Name = 'Services'; IncludeExpiring = $true; Reminders = @(3); OverwriteManagerProperty = 'extensionAttribute1'
            SendToManager = @{
                Manager             = @{ Enable = $true; Reminders = @{ Default = @{ Enable = $true } } }
                ManagerNotCompliant = @{ Enable = $true; Manager = $ServiceDesk; Missing = $true; Disabled = $true; MissingEmail = $true; Reminders = @{ Default = @{ Enable = $true; Reminder = @(3) } } }
            }
        }
        $script:Configuration = @{
            EmailParameters = @{ From = 'sender@example.com' }
            UserSection     = @{ Enable = $true }
            ManagerSection  = @{ Enable = $true }
            SecuritySection = @{ Enable = $false }
            AdminSection    = @{ Enable = $false }
            Rules           = @($Rule)
            SearchPath      = $HistoryPath
            TemplateManager = { 'x' }; TemplateManagerSubject = 'Manager'
            TemplateManagerNotCompliant = { 'x' }; TemplateManagerNotCompliantSubject = 'Not compliant'
            TemplateSecurity = { 'x' }; TemplateSecuritySubject = 'Security'; TemplateAdmin = { 'x' }; TemplateAdminSubject = 'Admin'
            TemplatePreExpiry = { 'x' }; TemplatePreExpirySubject = 'User of $ManagerEmail'
        }
        Mock Get-ADUser { if ($Server -eq 'dc1.example.com') { $script:Directory } }
        Mock Get-ADObject { if ($Server -eq 'dc1.example.com') { $script:Contacts } }
        Mock Get-MgDomain { [PSCustomObject] @{ Id = 'example.com'; IsDefault = $true; PasswordValidityPeriodInDays = 90 } }
        Mock Get-MgUser { $script:EntraUsers }
        Mock Send-EmailMessage {
            $script:Mail.Add([PSCustomObject] @{ To = "$To"; Subject = $Subject })
            [PSCustomObject] @{ Status = $true; SentTo = $To; Error = $null; Attempts = @(); DeliveryUnknown = $false }
        }
    }

    It 'Emails an enabled manager found by <Lookup>, <Previous>' -TestCases @(
        foreach ($Lookup in 'DistinguishedName', 'SamAccountName') {
            $Value = if ($Lookup -eq 'SamAccountName') { 'boss' } else { 'CN=boss,OU=Staff,DC=example,DC=com' }
            @{ Lookup = $Lookup; Value = $Value; Previous = 'instead of the one in Manager'; PreviousManager = 'CN=other,OU=Staff,DC=example,DC=com' }
            @{ Lookup = $Lookup; Value = $Value; Previous = 'when Manager is empty'; PreviousManager = $null }
        }
    ) {
        $script:Directory = @(
            New-SyntheticUser -Name 'boss' -Days 60
            New-SyntheticUser -Name 'other' -Days 60
            New-ServiceAccount -NamedManager $Value -Manager $PreviousManager
        )
        Start-PasswordSolution @Configuration

        $Mail.To | Should -Be @('service@example.com', 'boss@example.com')
        # The message to the user names the same manager
        $Mail[0].Subject | Should -Be 'User of boss@example.com'
    }

    It 'Reports the account to the service desk when that manager <Case>' -TestCases @(
        @{ Case = 'is disabled'; Disabled = $true; Address = 'boss@example.com'; Status = 'Manager disabled' }
        @{ Case = 'has no email'; Disabled = $false; Address = ''; Status = 'Manager has no email' }
        @{ Case = 'has a bad email'; Disabled = $false; Address = 'boss'; Status = 'Manager has bad email' }
    ) {
        Mock Add-ManagerInformation { $script:Reported = $ManagerType }
        $script:Directory = @(
            New-SyntheticUser -Name 'boss' -Days 60 -Disabled:$Disabled -Mail $Address
            New-SyntheticUser -Name 'other' -Days 60
            New-ServiceAccount -NamedManager 'boss'
        )
        $script:Reported = $null
        Start-PasswordSolution @Configuration
        $Reported | Should -Be $Status
    }

    It 'Emails the service desk and not the previous manager when that manager is disabled' {
        $script:Directory = @(
            New-SyntheticUser -Name 'boss' -Days 60 -Disabled
            New-SyntheticUser -Name 'other' -Days 60
            New-ServiceAccount -NamedManager 'boss'
        )
        Start-PasswordSolution @Configuration

        $Mail.To | Should -Be @('service@example.com', 'desk@example.com')
    }

    It 'Keeps the manager in Manager when the property <Case>' -TestCases @(
        @{ Case = 'is empty'; Value = $null }
        @{ Case = 'names nobody'; Value = 'nobody' }
    ) {
        $script:Directory = @(New-SyntheticUser -Name 'other' -Days 60; New-ServiceAccount -NamedManager $Value)
        Start-PasswordSolution @Configuration

        $Mail.To | Should -Be @('service@example.com', 'other@example.com')
    }

    It 'Finds a manager outside the selected organizational units by <Lookup>' -TestCases @(
        @{ Lookup = 'DistinguishedName'; Value = 'CN=boss,OU=Staff,DC=example,DC=com' }
        @{ Lookup = 'SamAccountName'; Value = 'boss' }
    ) {
        $Configuration.FilterOrganizationalUnit = @('OU=Services*')
        $script:Directory = @(
            New-SyntheticUser -Name 'boss' -Days 60
            New-SyntheticUser -Name 'other' -Days 60
            New-ServiceAccount -NamedManager $Value
        )
        Start-PasswordSolution @Configuration

        $Mail.To | Should -Be @('service@example.com', 'boss@example.com')
    }

    It 'Uses the address from OverwriteEmailProperty for a manager outside the selected organizational units <Case>' -TestCases @(
        @{ Case = 'named by a rule'; NamedManager = 'boss'; PlainManager = $null }
        @{ Case = 'named by a rule and in Manager of another account'; NamedManager = 'boss'; PlainManager = 'CN=boss,OU=Staff,DC=example,DC=com' }
        @{ Case = 'only in Manager'; NamedManager = $null; PlainManager = 'CN=boss,OU=Staff,DC=example,DC=com' }
    ) {
        $Configuration.FilterOrganizationalUnit = @('OU=Services*')
        $Configuration.OverwriteEmailProperty = 'extensionAttribute5'
        $Boss = New-SyntheticUser -Name 'boss' -Days 60 -Mail 'raw@example.com'
        $Boss | Add-Member -NotePropertyName 'extensionAttribute5' -NotePropertyValue 'configured@example.com'
        # The first account puts the manager in the cache before the rule looks for them
        $script:Directory = @(
            $Boss
            New-ServiceAccount -Name 'plain' -Manager $PlainManager
            New-ServiceAccount -NamedManager $NamedManager -Manager $null
        )
        Start-PasswordSolution @Configuration

        @($Mail | Where-Object { $_.Subject -eq 'Manager' }).To | Should -Be 'configured@example.com'
    }

    It 'Emails a manager who is a contact, and does not report contacts as accounts without a manager' {
        $Dn = 'CN=partner,OU=Staff,DC=example,DC=com'
        $script:Contacts = @([PSCustomObject] @{ DisplayName = 'partner'; Name = 'partner'; Mail = 'partner@example.com'; ObjectClass = 'contact'; DistinguishedName = $Dn })
        # The last account names a disabled manager, which must not be carried over to the contact
        $Rule.SendToManager.ManagerNotCompliant.Remove('Reminders')
        $script:Directory = @(
            New-SyntheticUser -Name 'gone' -Days 60 -Disabled
            New-ServiceAccount -NamedManager $Dn
            New-ServiceAccount -Name 'last' -NamedManager 'gone' -Days 60
        )
        Start-PasswordSolution @Configuration

        $Mail.To | Should -Be @('service@example.com', 'partner@example.com', 'desk@example.com')
        $Desk = @((Import-Clixml -LiteralPath $HistoryPath).EmailManagers.Values | ForEach-Object { $_ } | Where-Object { $_.DisplayName -eq 'Service desk' })
        $Desk.ManagerNotCompliant | Should -Be 'last'
    }

    It 'Uses that manager only in the rule that names the property' {
        $Rule.ProcessManagersOnly = $true
        $Second = @{
            Enable = $true; Name = 'Everyone'; IncludeExpiring = $true; Reminders = @(3); ProcessManagersOnly = $true
            SendToManager = @{ Manager = @{ Enable = $true; Reminders = @{ Default = @{ Enable = $true } } } }
        }
        $Configuration.Rules = @($Rule, $Second)
        $script:Directory = @(
            New-SyntheticUser -Name 'boss' -Days 60
            New-SyntheticUser -Name 'other' -Days 60
            New-ServiceAccount -NamedManager 'boss'
        )
        Start-PasswordSolution @Configuration

        $Mail.To | Should -Be @('boss@example.com', 'other@example.com')
    }

    It 'Finds an Entra manager by user principal name' {
        $Configuration.Entra = @{ Enabled = $true }
        $Rule.OverwriteManagerProperty = 'employeeId'
        $script:EntraUsers = @(
            foreach ($Name in 'boss', 'service') {
                [PSCustomObject] @{
                    DisplayName = $Name; UserPrincipalName = "$Name@example.com"; Mail = "$Name@example.com"; Id = "id-$Name"
                    AccountEnabled = $true; UserType = 'Member'; AssignedLicenses = @(1); Manager = $null
                    employeeId = $(if ($Name -eq 'service') { 'boss@example.com' })
                    lastPasswordChangeDateTime = $(if ($Name -eq 'service') { [datetime]::UtcNow.AddDays(-87).AddHours(12) } else { [datetime]::UtcNow })
                }
            }
        )
        Start-PasswordSolution @Configuration

        $Mail.To | Should -Be @('service@example.com', 'boss@example.com')
    }
}
