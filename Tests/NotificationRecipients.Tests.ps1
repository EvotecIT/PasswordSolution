BeforeAll {
    Import-Module Mailozaurr -RequiredVersion 3.0.6 -ErrorAction Stop
    $RepositoryRoot = Split-Path $PSScriptRoot -Parent
    foreach ($File in Get-ChildItem -Path "$RepositoryRoot/Private/*.ps1", "$RepositoryRoot/Public/*.ps1") {
        . $File.FullName
    }

    . "$PSScriptRoot/SyntheticEnvironment.ps1"

    function New-SyntheticEntraUser {
        param([string] $Name, [object] $PasswordSet, [object] $Manager, [string] $Mail = "$Name@example.com", [object] $PasswordPolicies)
        [PSCustomObject] @{
            DisplayName = $Name; UserPrincipalName = "$Name@example.com"; Mail = $Mail; Id = "id-$Name"
            AccountEnabled = $true; UserType = 'Member'; AssignedLicenses = @(1); Manager = $Manager
            lastPasswordChangeDateTime = $PasswordSet; PasswordPolicies = $PasswordPolicies
        }
    }
    function New-SyntheticEntraManager {
        # The same shape as the directory object that Get-MgUser returns for an expanded manager
        param([string] $Name, [string] $DisplayName = $Name, [string] $Mail = "$Name@example.com", [bool] $Enabled = $true)
        $Values = [System.Collections.Generic.Dictionary[string, object]]::new()
        $Values['displayName'] = $DisplayName
        $Values['mail'] = $Mail
        $Values['userPrincipalName'] = "$Name@example.com"
        $Values['accountEnabled'] = $Enabled
        [PSCustomObject] @{ Id = "id-$Name"; AdditionalProperties = $Values }
    }
}

Describe 'Who gets an email' {
    BeforeEach {
        Mock Write-Color {}
        $script:Directory = @()
        $script:EntraUsers = @()
        $script:Mail = [System.Collections.Generic.List[object]]::new()
        $script:HistoryPath = Join-Path $TestDrive "$([guid]::NewGuid()).xml"
        $script:Security = [PSCustomObject] @{ DisplayName = 'Security team'; EmailAddress = 'security@example.com' }
        $script:ServiceDesk = [PSCustomObject] @{ DisplayName = 'Service desk'; EmailAddress = 'desk@example.com' }
        $script:Rule = @{
            Enable = $true; Name = 'Staff'; IncludeExpiring = $true; Reminders = @(3)
            SendToManager = @{ Manager = @{ Enable = $true; Reminders = @{ Default = @{ Enable = $true } } } }
        }
        $script:Configuration = @{
            EmailParameters = @{ From = 'sender@example.com' }
            UserSection     = @{ Enable = $true }
            ManagerSection  = @{ Enable = $true }
            SecuritySection = @{ Enable = $true }
            AdminSection    = @{ Enable = $false }
            Rules           = @($Rule)
            SearchPath      = $HistoryPath
            TemplateManager = { 'x' }; TemplateManagerSubject = 'Manager'; TemplateSecurity = { 'x' }; TemplateSecuritySubject = 'Security'
            TemplateManagerNotCompliant = { 'x' }; TemplateManagerNotCompliantSubject = 'Not compliant'; TemplateAdmin = { 'x' }; TemplateAdminSubject = 'Admin'
            TemplatePreExpiry = { 'x' }; TemplatePreExpirySubject = 'User'
        }
        Mock Get-ADUser { if ($Server -eq 'dc1.example.com') { $script:Directory } }
        Mock Get-MgDomain { [PSCustomObject] @{ Id = 'example.com'; IsDefault = $true; PasswordValidityPeriodInDays = 90 } }
        Mock Get-MgUser { $script:EntraUsers }
        Mock Send-EmailMessage {
            $script:Mail.Add([PSCustomObject] @{ To = "$To"; Subject = $Subject; Attachment = $Attachment })
            [PSCustomObject] @{ Status = $true; SentTo = $To; Error = $null; Attempts = @(); DeliveryUnknown = $false }
        }
    }

    Context 'Entra ID' {
        BeforeEach {
            $Configuration.Entra = @{ Enabled = $true }
            $script:Due = [datetime]::UtcNow.AddDays(-87).AddHours(12)
        }

        It 'Does not give a user without a password date the date of the previous user' {
            $script:EntraUsers = @(
                New-SyntheticEntraUser -Name 'due' -PasswordSet $Due
                New-SyntheticEntraUser -Name 'nodate'
            )
            Start-PasswordSolution @Configuration

            $Mail.To | Should -Be 'due@example.com'
            $User = Find-PasswordEntra | Where-Object { $_.DisplayName -eq 'nodate' }
            $User.DateExpiry | Should -BeNullOrEmpty
            $User.DaysToExpire | Should -BeNullOrEmpty
        }

        It 'Counts days from the UTC time that Entra returns and shows dates in local time' {
            # Half an hour either side of a whole day, so mixing UTC and local time in a zone away from UTC changes one of them
            $script:EntraUsers = @(
                New-SyntheticEntraUser -Name 'after' -PasswordSet ([datetime]::UtcNow.AddDays(-87).AddMinutes(30))
                New-SyntheticEntraUser -Name 'before' -PasswordSet ([datetime]::UtcNow.AddDays(-87).AddMinutes(-30))
            )
            $Users = Find-PasswordEntra -AsHashTable

            $Users['after@example.com'].DaysToExpire | Should -Be 3
            $Users['after@example.com'].PasswordDays | Should -Be 86
            $Users['before@example.com'].DaysToExpire | Should -Be 2
            $Users['before@example.com'].PasswordDays | Should -Be 87
            $Users['after@example.com'].DateExpiry.Kind | Should -Be 'Local'
            $Users['after@example.com'].PasswordLastSet.Kind | Should -Be 'Local'
            $Users['after@example.com'].PasswordLastSet.ToUniversalTime() | Should -Be $EntraUsers[0].lastPasswordChangeDateTime
        }

        It 'Reads the password policy <Policy> of a user' -TestCases @(
            @{ Policy = 'None'; NeverExpires = $false }
            @{ Policy = 'DisableStrongPassword'; NeverExpires = $false }
            @{ Policy = 'DisablePasswordExpiration'; NeverExpires = $true }
            @{ Policy = 'DisablePasswordExpiration, DisableStrongPassword'; NeverExpires = $true }
            @{ Policy = 'DisableStrongPassword,DisablePasswordExpiration'; NeverExpires = $true }
        ) {
            $script:EntraUsers = @(
                New-SyntheticEntraUser -Name 'policy' -PasswordSet $Due -PasswordPolicies $Policy
                New-SyntheticEntraUser -Name 'due' -PasswordSet $Due
            )
            Start-PasswordSolution @Configuration

            $Mail.To | Should -Be @(if (-not $NeverExpires) { 'policy@example.com' }; 'due@example.com')
            $User = Find-PasswordEntra | Where-Object { $_.DisplayName -eq 'policy' }
            $User.PasswordNeverExpires | Should -Be $NeverExpires
            $User.DaysToExpire | Should -Be $(if (-not $NeverExpires) { 3 })
        }

        It 'Never expires a password with DisableStrongPassword when the tenant policy never expires passwords' {
            Mock Get-MgDomain { [PSCustomObject] @{ Id = 'example.com'; IsDefault = $true; PasswordValidityPeriodInDays = 2147483647 } }
            $script:EntraUsers = @(New-SyntheticEntraUser -Name 'policy' -PasswordSet $Due -PasswordPolicies 'DisableStrongPassword')

            (Find-PasswordEntra).PasswordNeverExpires | Should -BeTrue
        }

        It 'Leaves out only the users with an unknown password policy' {
            $script:EntraUsers = @(
                New-SyntheticEntraUser -Name 'unknown1' -PasswordSet $Due -PasswordPolicies 'FuturePolicy'
                New-SyntheticEntraUser -Name 'unknown2' -PasswordSet $Due -PasswordPolicies 'DisableStrongPassword, FuturePolicy'
                New-SyntheticEntraUser -Name 'due' -PasswordSet $Due
            )
            Start-PasswordSolution @Configuration
            $Mail.To | Should -Be 'due@example.com'

            $RunData = New-PasswordRunData
            (Find-PasswordEntra -RunData $RunData).DisplayName | Should -Be 'due'
            $RunData.Gaps | Should -Be 'Users left out because their password policy (FuturePolicy) is not supported: 2'
            Should -Invoke Write-Color -ParameterFilter { "$Text" -like '*FuturePolicy*unknown1@example.com*' }
        }
        It 'Sends managers their own accounts, also when two managers share a display name' {
            $script:EntraUsers = @(
                New-SyntheticEntraUser -Name 'one' -PasswordSet $Due -Manager (New-SyntheticEntraManager -Name 'boss1' -DisplayName 'Alex Boss')
                New-SyntheticEntraUser -Name 'two' -PasswordSet $Due -Manager (New-SyntheticEntraManager -Name 'boss2' -DisplayName 'Alex Boss')
                New-SyntheticEntraUser -Name 'boss1' -PasswordSet ([datetime]::UtcNow)
            )
            Start-PasswordSolution @Configuration

            ($Mail | Where-Object { $_.Subject -eq 'Manager' }).To | Should -Be @('boss1@example.com', 'boss2@example.com')
            $Records = @((Import-Clixml -LiteralPath $HistoryPath).EmailManagers.Values | ForEach-Object { $_ })
            $Records.AccountsCount | Should -Be @(1, 1)
            # The second manager is not among the users that were read, so the name comes from the manager property
            $Records.DisplayName | Should -Be @('boss1', 'Alex Boss')
        }

        It 'Reports cloud users to the service desk and security' {
            $Rule.SendToManager.ManagerNotCompliant = @{ Enable = $true; Manager = $ServiceDesk; Missing = $true; Reminders = @{ Default = @{ Enable = $true; Reminder = @(3) } } }
            $Rule.SendToManager.SecurityEscalation = @{ Enable = $true; Manager = $Security; Reminders = @{ Default = @{ Enable = $true; Reminder = @(3) } } }
            $script:EntraUsers = @(
                New-SyntheticEntraUser -Name 'one' -PasswordSet $Due
                New-SyntheticEntraUser -Name 'two' -PasswordSet $Due
            )
            Start-PasswordSolution @Configuration

            $Mail.To | Should -Be @('one@example.com', 'two@example.com', 'desk@example.com', 'security@example.com')
            $History = Import-Clixml -LiteralPath $HistoryPath
            @($History.EmailManagers.Values | ForEach-Object { $_ })[0].ManagerNotCompliantCount | Should -Be 2
            @($History.EmailEscalations.Values | ForEach-Object { $_ })[0].AccountsCount | Should -Be 2
        }
    }

    Context 'Manager from another property' {
        BeforeEach {
            $Configuration.OverwriteManagerProperty = 'extensionAttribute1'
            $Rule.SendToManager.ManagerNotCompliant = @{ Enable = $true; Manager = $ServiceDesk; Missing = $true; Disabled = $true; MissingEmail = $true }
            $script:Service = New-SyntheticUser -Name 'service' -Days 3
            $Service | Add-Member -NotePropertyName 'extensionAttribute1' -NotePropertyValue 'boss'
        }

        It 'Sends to that manager whatever the status of the previous manager was' -TestCases @(
            @{ Previous = 'without a manager'; PreviousManager = $null; DeskGets = 1 }
            @{ Previous = 'with a working manager'; PreviousManager = 'CN=other,OU=Staff,DC=example,DC=com'; DeskGets = 0 }
        ) {
            $script:Directory = @(
                New-SyntheticUser -Name 'boss' -Days 60 -Manager 'CN=other,OU=Staff,DC=example,DC=com'
                New-SyntheticUser -Name 'other' -Days 60 -Manager 'CN=boss,OU=Staff,DC=example,DC=com'
                New-SyntheticUser -Name 'previous' -Days 3 -Manager $PreviousManager
                $Service
            )
            Start-PasswordSolution @Configuration

            @($Mail | Where-Object { $_.To -eq 'boss@example.com' }).Count | Should -Be 1
            $Desk = @((Import-Clixml -LiteralPath $HistoryPath).EmailManagers.Values | ForEach-Object { $_ } | Where-Object { $_.DisplayName -eq 'Service desk' })
            $Desk.Count | Should -Be $DeskGets
            $Desk.ManagerNotCompliant | Should -Not -Contain 'service'
        }

        It 'Prefers that manager over the one in the Manager attribute' {
            $Service.Manager = 'CN=other,OU=Staff,DC=example,DC=com'
            $script:Directory = @(New-SyntheticUser -Name 'boss' -Days 60; New-SyntheticUser -Name 'other' -Days 60; $Service)
            Start-PasswordSolution @Configuration

            ($Mail | Where-Object { $_.Subject -eq 'Manager' }).To | Should -Be 'boss@example.com'
        }

        It 'Reports the account when that manager is disabled' {
            $script:Directory = @(New-SyntheticUser -Name 'boss' -Days 60 -Disabled; $Service)
            Start-PasswordSolution @Configuration

            $Mail.To | Should -Be @('service@example.com', 'desk@example.com')
        }
    }

    It 'Applies the filters of <Type> together with its reminders' -TestCases @(
        foreach ($Type in 'ManagerNotCompliant', 'SecurityEscalation') {
            @{ Type = $Type; Filter = 'IncludeOU'; Value = 'OU=Staff*' }
            @{ Type = $Type; Filter = 'ExcludeOU'; Value = 'OU=Other*' }
            @{ Type = $Type; Filter = 'IncludeGroup'; Value = 'CN=Included' }
            @{ Type = $Type; Filter = 'ExcludeGroup'; Value = 'CN=Excluded' }
        }
    ) {
        $Inside = New-SyntheticUser -Name 'inside' -Days 3
        $Inside.MemberOf = @('CN=Included')
        $Outside = New-SyntheticUser -Name 'outside' -Days 3 -Unit 'OU=Other'
        $Outside.MemberOf = @('CN=Excluded')
        $NotDue = New-SyntheticUser -Name 'notdue' -Days 9
        $NotDue.MemberOf = @('CN=Included')
        $script:Directory = @($Inside, $Outside, $NotDue)
        $Today = Get-Date
        $Reminders = @{
            Default      = @{ Enable = $true; Reminder = @(3) }
            OnDay        = @{ Enable = $true; Days = @("$($Today.DayOfWeek)"); ComparisonType = 'lt'; Reminder = 5 }
            OnDayOfMonth = @{ Enable = $true; Days = @($Today.Day); ComparisonType = 'lt'; Reminder = 5 }
        }
        $Rule.SendToManager[$Type] = @{ Enable = $true; Manager = $Security; Missing = $true; $Filter = @($Value); Reminders = $Reminders }
        Start-PasswordSolution @Configuration

        $History = Import-Clixml -LiteralPath $HistoryPath
        $Accounts = if ($Type -eq 'SecurityEscalation') {
            ($History.EmailEscalations.Values | ForEach-Object { $_ }).Accounts
        } else {
            ($History.EmailManagers.Values | ForEach-Object { $_ }).ManagerNotCompliant
        }
        $Accounts | Should -Be 'inside'
    }

    It 'Emails only the users that <Filter> of New-PasswordConfigurationRule leaves in the rule' -TestCases @(
        @{ Filter = 'IncludeGroup'; Parameters = @{ IncludeGroup = 'CN=Included' } }
        @{ Filter = 'ExcludeGroup'; Parameters = @{ ExcludeGroup = 'CN=Excluded' } }
        @{ Filter = 'IncludeName'; Parameters = @{ IncludeName = 'in*'; IncludeNameProperties = 'SamAccountName' } }
        @{ Filter = 'ExcludeName'; Parameters = @{ ExcludeName = 'out*'; ExcludeNameProperties = 'SamAccountName' } }
    ) {
        $Inside = New-SyntheticUser -Name 'inside' -Days 3
        $Inside.MemberOf = @('CN=Included')
        $Outside = New-SyntheticUser -Name 'outside' -Days 3
        $Outside.MemberOf = @('CN=Excluded')
        $script:Directory = @($Inside, $Outside)
        $Configuration.Rules = @((New-PasswordConfigurationRule -Name 'Staff' -Enable -IncludeExpiring -ReminderDays 3 @Parameters).Settings)
        Start-PasswordSolution @Configuration

        $History = Import-Clixml -LiteralPath $HistoryPath
        ($History.EmailSent.Values | ForEach-Object { $_ }).SamAccountName | Should -Be 'inside'
    }

    It 'Refuses <Filter> without the properties to compare' -TestCases @(@{ Filter = 'IncludeName' }, @{ Filter = 'ExcludeName' }) {
        $Name = @{ $Filter = 'svc*' }
        (New-PasswordConfigurationRule -Name 'Staff' -Enable -IncludeExpiring -ReminderDays 3 @Name).Error | Should -BeLike "'$($Filter)Properties' is required*"
    }

    It 'Returns every contact in the selected organizational units' {
        $script:Directory = @(New-SyntheticUser -Name 'elsewhere' -Days 3 -Unit 'OU=Elsewhere')
        Mock Get-ADObject {
            if ($Server -eq 'dc1.example.com') {
                foreach ($Unit in 'Elsewhere', 'Staff', 'Partners') {
                    [PSCustomObject] @{ DisplayName = $Unit; Name = $Unit; Mail = "$Unit@example.com"; ObjectClass = 'contact'; DistinguishedName = "CN=$Unit,OU=$Unit,DC=example,DC=com" }
                }
            }
        }
        $Found = Find-Password -ReturnObjectsType 'Users', 'Contacts' -FilterOrganizationalUnit 'OU=Staff*', 'OU=Partners*'

        $Found.Name | Should -Be @('Staff', 'Partners')
    }

    It 'Still notifies security and saves the history when the CSV file can not be written' {
        $script:Directory = @(New-SyntheticUser -Name 'due' -Days 3)
        $Rule.SendToManager.SecurityEscalation = @{ Enable = $true; Manager = $Security; Reminders = @{ Default = @{ Enable = $true; Reminder = @(3) } } }
        $Configuration.SecuritySection.AttachCSV = $true
        # A folder with the name of the file makes the export fail, while something still exists at that path
        $null = New-Item -ItemType Directory -Path "$TestDrive/temp/ManagedUsersSecurity.csv" -Force
        $Temp = $env:TEMP
        try {
            $env:TEMP = "$TestDrive/temp"
            { Start-PasswordSolution @Configuration } | Should -Not -Throw
        } finally {
            $env:TEMP = $Temp
        }

        $Mail.To | Should -Be @('due@example.com', 'security@example.com')
        $Mail[1].Attachment | Should -BeNullOrEmpty
        $History = Import-Clixml -LiteralPath $HistoryPath
        $History.EmailSent.Count | Should -Be 1
        $History.EmailEscalations.Count | Should -Be 1
        Should -Invoke Write-Color -Times 1 -Exactly -ParameterFilter { "$Text" -like '*without the CSV file*' }
    }
}
