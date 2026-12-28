BeforeAll {
    Import-Module Mailozaurr -RequiredVersion 3.0.6 -ErrorAction Stop
    $RepositoryRoot = Split-Path $PSScriptRoot -Parent
    foreach ($File in Get-ChildItem -Path "$RepositoryRoot/Private/*.ps1", "$RepositoryRoot/Public/*.ps1") {
        . $File.FullName
    }

    # Everything that would reach a directory, a mail server or another module
    function Write-Color { param($Text, $Color, [switch] $NoConsoleOutput) }
    function Start-TimeLog { Get-Date }
    function Stop-TimeLog { param($Time, $Option) 'Synthetic duration' }
    function Get-GitHubVersion { param($Cmdlet, $RepositoryOwner, $RepositoryName) 'Synthetic version' }
    function Set-LoggingCapabilities { param($LogPath, $LogMaximum, $ShowTime, $TimeFormat, $ScriptPath) }
    function Remove-EmptyValue {
        param($Hashtable)
        foreach ($Key in @($Hashtable.Keys)) { if ($null -eq $Hashtable[$Key] -or "$($Hashtable[$Key])" -eq '') { $Hashtable.Remove($Key) } }
    }
    function EmailBody { param($EmailBody, $Parameter) "Synthetic-Body-Marker for $($Parameter.DisplayName)" }
    function Send-EmailMessage {
        [CmdletBinding()]
        param($To, $From, $Subject, $Body, $Attachment, $Server, $Username, $Password, $DeliverySession)
        throw 'A test must provide its synthetic mail result.'
    }
    function Disable-ADAccount { [CmdletBinding(SupportsShouldProcess)] param($Identity) throw 'Synthetic tests must not disable accounts.' }
    function Convert-ADSchemaToGuid { param($SchemaName) }
    function Get-WinADForestDetails {
        param([switch] $PreferWritable, [switch] $Extended, $Forest, $ExcludeDomains, $IncludeDomains, $ExtendedForestInformation)
        @{
            Name                   = 'example.com'
            Forest                 = 'example.com'
            Domains                = 'example.com', 'branch.example.com'
            QueryServers           = @{ 'example.com' = @{ HostName = @('dc1.example.com') }; 'branch.example.com' = @{ HostName = @('dc1.branch.example.com') } }
            DomainsExtendedNetBIOS = @{ EXAMPLE = @{ DnsRoot = 'example.com' }; BRANCH = @{ DnsRoot = 'branch.example.com' } }
        }
    }
    function ConvertFrom-DistinguishedName {
        param($DistinguishedName, [switch] $ToDomainCN, [switch] $ToOrganizationalUnit)
        if (-not $DistinguishedName) { return }
        if ($ToDomainCN) { return ($DistinguishedName -split ',' | Where-Object { $_ -like 'DC=*' } | ForEach-Object { $_.Substring(3) }) -join '.' }
        ($DistinguishedName -split ',' | Select-Object -Skip 1) -join ','
    }
    function Test-EmailAddress { param($EmailAddress) @{ IsValid = $EmailAddress -like '*@*.*' } }
    function Convert-UserAccountControl { param($UserAccountControl) }
    function Convert-CountryCodeToCountry { param($CountryCode) $CountryCode }
    function Convert-CountryToCountryCode { param($CountryName) $CountryName }
    function Convert-CountryToContinent { @{ Poland = 'Europe' } }
    function Get-FileInformation { param($File) [PSCustomObject] @{ FullName = $File } }
    function Get-ADUser { [CmdletBinding()] param($Server, $Filter, $SearchBase, $Properties) throw 'Live directory discovery is prohibited in these tests.' }
    function Get-ADObject { [CmdletBinding()] param($LDAPFilter, $Server, $SearchBase, $Properties) }
    function Get-ADReplAccount { [CmdletBinding()] param([switch] $All, $Server) throw 'Live replication is prohibited in these tests.' }
    function Test-PasswordQuality { [CmdletBinding()] param([Parameter(ValueFromPipeline)] $Account, $WeakPasswords, $WeakPasswordsFile, [switch] $IncludeDisabledAccounts) }
    function Get-MgDomain { [CmdletBinding()] param() throw 'Live tenant discovery is prohibited in these tests.' }
    function Get-MgUser { [CmdletBinding()] param([switch] $All, $Property, $ConsistencyLevel, $ExpandProperty) throw 'Live tenant discovery is prohibited in these tests.' }
    function Export-RunPackage { [CmdletBinding()] param($Path, $ProviderId, $ProductVersion, $RunId, $State, $StateReason, $RunMode, $Page, $Started, $Ended, $Title, $Verdict, $Scope, $Gap, $Figure, $Finding, $History, $Dataset) throw 'A test must capture the package.' }

    function New-SyntheticUser {
        param([string] $Name, [Nullable[int]] $Days, [string] $Mail = "$Name@example.com", [string] $Manager, [string] $Unit = 'OU=Staff', [string] $Domain = 'example.com', [switch] $Disabled, [switch] $NeverExpires)
        $Dc = ($Domain -split '\.' | ForEach-Object { "DC=$_" }) -join ','
        $LastSet = if ($null -ne $Days -or $NeverExpires) { (Get-Date).AddDays(-50) }
        [PSCustomObject] @{
            DisplayName = $Name; Name = $Name; GivenName = $Name; Surname = 'Example'; SamAccountName = $Name
            UserPrincipalName = "$Name@$Domain"; EmailAddress = $Mail; Mail = $Mail; ObjectClass = 'user'; Country = $null
            Enabled = -not $Disabled; Manager = $Manager; MemberOf = @(); LastLogonDate = (Get-Date).AddDays(-2); pwdLastSet = 1
            DistinguishedName = "CN=$Name,$Unit,$Dc"
            ObjectGUID = [guid]::NewGuid()
            PasswordExpired = $null -ne $Days -and $Days -lt 0; PasswordLastSet = $LastSet; PasswordNotRequired = $false; PasswordNeverExpires = [bool] $NeverExpires
            'msDS-UserPasswordExpiryTimeComputed' = if ($NeverExpires) { 9223372036854775807 } elseif ($null -ne $Days) { (Get-Date).AddDays($Days).AddHours($(if ($Days -lt 0) { -1 } else { 1 })).ToFileTime() } else { 0 }
        }
    }
    function Get-Table { param($Package, $Key) ($Package.Dataset | Where-Object { $_.Key -eq $Key }).Rows }
    function Get-Number { param($Package, $Key) ($Package.Figure | Where-Object { $_.Key -eq $Key }).Value }
}

Describe 'Run package of password notifications' {
    BeforeEach {
        Mock Write-Color {}
        Mock Write-Warning {}
        $script:MailPassword = 'Mail-Secret-Value-1'
        $script:Hash = '8846f7eaee8fb117ad06bdd830b7586c'
        $script:HistoryPath = Join-Path $TestDrive "$([guid]::NewGuid()).xml"
        $script:Packages = [System.Collections.Generic.List[object]]::new()
        $script:FailFor = 'failed@example.com'
        $Boss = 'CN=boss,OU=Staff,DC=example,DC=com'
        $Left = 'CN=left,OU=Staff,DC=example,DC=com'
        $script:Directory = @(
            New-SyntheticUser -Name 'boss' -Days 60
            New-SyntheticUser -Name 'left' -Days 60 -Disabled
            New-SyntheticUser -Name 'due' -Days 3 -Manager $Boss
            New-SyntheticUser -Name 'failed' -Days 3 -Manager $Left
            New-SyntheticUser -Name 'nomail' -Days 3 -Mail ''
            New-SyntheticUser -Name 'expired' -Days -4 -Manager $Left
            New-SyntheticUser -Name 'nodate'
            New-SyntheticUser -Name 'service' -NeverExpires
            New-SyntheticUser -Name "HealthMailbox-$Hash" -Days 90 -Unit 'OU=Exchange'
        )
        $Rule = @{
            Enable = $true; Name = 'Staff'; IncludeExpiring = $true; Reminders = @(3); ExcludeOU = @('OU=Exchange*')
            SendToManager = @{
                Manager            = @{ Enable = $true; Reminders = @{ Default = @{ Enable = $true } } }
                SecurityEscalation = @{ Enable = $true; Manager = [PSCustomObject] @{ DisplayName = 'Security team'; EmailAddress = 'security@example.com' }; Reminders = @{ Default = @{ Enable = $true; Reminder = @(-4) } } }
            }
        }
        $script:Configuration = @{
            EmailParameters = @{ From = 'sender@example.com'; Username = 'sender'; Password = $MailPassword }
            UserSection     = @{ Enable = $true }
            ManagerSection  = @{ Enable = $true }
            SecuritySection = @{ Enable = $true }
            AdminSection    = @{ Enable = $true; Manager = @{ DisplayName = 'Administrators'; EmailAddress = 'admins@example.com' } }
            Rules           = @($Rule)
            SearchPath      = $HistoryPath
            TemplateManager = { 'x' }; TemplateManagerSubject = 'x'; TemplateSecurity = { 'x' }; TemplateSecuritySubject = 'x'
            TemplateManagerNotCompliant = { 'x' }; TemplateManagerNotCompliantSubject = 'x'; TemplateAdmin = { 'x' }; TemplateAdminSubject = 'x'
            TemplatePreExpiry = { 'x' }; TemplatePreExpirySubject = 'x'
        }
        Mock Get-ADUser {
            if ($Server -eq 'dc1.branch.example.com') { throw 'The server is not operational' }
            $script:Directory
        }
        Mock Send-EmailMessage {
            if ($To -eq $script:FailFor) {
                throw "Login with $script:MailPassword was refused, tracking $script:Hash"
            }
            [PSCustomObject] @{ Status = $true; SentTo = $To; Error = $null; Server = 'relay.example.com'; Attempts = @(1); DeliveryUnknown = $false }
        }
        Mock Export-RunPackage {
            $script:Packages.Add([PSCustomObject] @{ Path = $Path; ProviderId = $ProviderId; RunId = $RunId; State = $State; StateReason = $StateReason; RunMode = $RunMode; Page = $Page; Title = $Title; Verdict = $Verdict; Scope = $Scope; Gap = $Gap; Figure = $Figure; Finding = $Finding; History = $History; Dataset = $Dataset })
            [PSCustomObject] @{ Path = 'synthetic' }
        }
    }

    It 'Saves users, every notification, skipped users and unusable managers of one run' {
        Start-PasswordSolution @Configuration -RunPackagePath $TestDrive

        $Packages.Count | Should -Be 1
        $Package = $Packages[0]
        $Package.State | Should -Be 'Completed'
        $Package.ProviderId | Should -Be 'passwordsolution-notifications'
        $Package.RunMode | Should -Be 'Applied'
        $Package.Gap | Should -Be @('Users of branch.example.com could not be read: The server is not operational')

        $Sent = @(Get-Table $Package 'notifications')
        ($Sent | ForEach-Object { '{0}:{1}:{2}' -f $_.recipientType, $_.recipientName, $_.result } | Sort-Object) | Should -Be @(
            'Administrator:Administrators:Sent', 'Manager:boss:Sent', 'Security:Security team:Sent'
            'User:due:Sent', 'User:failed:Failed', 'User:nomail:No email address'
        )
        # What needs attention comes first
        $Sent[0, 1].recipientName | Should -Be @('failed', 'nomail')
        ($Sent | Where-Object { $_.recipientName -eq 'due' }).objectGuid | Should -Be "$(($Directory | Where-Object Name -eq 'due').ObjectGUID)"
        $ToManager = $Sent | Where-Object { $_.recipientType -eq 'Manager' }
        $ToManager.accounts | Should -Be 'due'
        $ToManager.rule | Should -Be 'Staff'

        $Users = @(Get-Table $Package 'users')
        $Users.Count | Should -Be 9
        $Users[0].name | Should -Be 'expired'
        $Users[-1].name | Should -Be 'left'
        $Outcome = @{}
        $Users | ForEach-Object { $Outcome[$_.name] = $_.outcome }
        $Outcome['due'] | Should -Be 'Notified'
        $Outcome['boss'] | Should -Be 'Not due today'
        $Outcome['left'] | Should -Be 'Account disabled'
        ($Users | Where-Object { $_.name -eq 'nodate' }).Contains('daysToExpire') | Should -BeFalse

        $Reasons = @{}
        Get-Table $Package 'skipped-users' | ForEach-Object { $Reasons[$_.name] = $_.reason }
        $Reasons.Count | Should -Be 4
        $Reasons['nomail'] | Should -Be 'No email address'
        $Reasons['nodate'] | Should -Be 'No password date'
        $Reasons['service'] | Should -Be 'Not covered by a rule'
        $Reasons['HealthMailbox-[removed]'] | Should -Be 'Not covered by a rule'

        $Problem = Get-Table $Package 'manager-problems' | Where-Object { $_.managerName -eq 'left' }
        $Problem.problem | Should -Be 'Manager is disabled'
        $Problem.affectedAccounts | Should -Be 2

        Get-Number $Package 'notified' | Should -Be 1
        # One delivery failed and one user has no email address
        Get-Number $Package 'failed' | Should -Be 2
        $Package.Verdict | Should -Be '1 person notified, 2 not reached (failed delivery: 1, no email address: 1).'
        Get-Number $Package 'skipped' | Should -Be 4
        Get-Number $Package 'expired' | Should -Be 1
        Get-Number $Package 'expiring-7-days' | Should -Be 3
        Get-Number $Package 'never-expires' | Should -Be 1
        Get-Number $Package 'without-email' | Should -Be 1
    }

    It 'Keeps mail credentials, hashes and email bodies out of the package' {
        Start-PasswordSolution @Configuration -RunPackagePath $TestDrive

        $Json = $Packages[0] | ConvertTo-Json -Depth 10
        $Json | Should -Match 'was refused, tracking'
        $Json | Should -Not -Match $MailPassword
        $Json | Should -Not -Match '(?<![0-9A-Fa-f])[0-9A-Fa-f]{32}(?![0-9A-Fa-f])'
        $Json | Should -Not -Match 'Synthetic-Body-Marker'
    }

    It 'Leaves out the whole error when it contains a very short mail password' {
        $script:MailPassword = 'q7'
        $Configuration.EmailParameters.Password = 'q7'
        Start-PasswordSolution @Configuration -RunPackagePath $TestDrive

        $Failed = Get-Table $Packages[0] 'notifications' | Where-Object { $_.recipientName -eq 'failed' }
        $Failed.result | Should -Be 'Failed'
        $Failed.error | Should -Be '[removed]'
        ($Packages[0].Finding | Where-Object { $_.Id -eq 'notification-failed' }).Objects.Reason | Should -Be '[removed]'
    }

    It 'Sends the same messages with and without a run package' {
        $script:Recipients = [System.Collections.Generic.List[string]]::new()
        Mock Send-EmailMessage {
            $script:Recipients.Add($To)
            [PSCustomObject] @{ Status = $true; SentTo = $To; Error = $null; Attempts = @(); DeliveryUnknown = $false }
        }
        $Output = Start-PasswordSolution @Configuration
        $Without = $Recipients.ToArray()
        $Packages.Count | Should -Be 0
        $Recipients.Clear()
        $OutputWithPackage = Start-PasswordSolution @Configuration -RunPackagePath $TestDrive

        $Without | Should -Be @('due@example.com', 'failed@example.com', 'boss@example.com', 'security@example.com', 'admins@example.com')
        $Recipients.ToArray() | Should -Be $Without
        $Output | Should -BeNullOrEmpty
        $OutputWithPackage | Should -BeNullOrEmpty
    }

    It 'Reports a package that could not be written without stopping or sending again' {
        Mock Export-RunPackage { throw 'The disk is full' }

        { Start-PasswordSolution @Configuration -RunPackagePath $TestDrive } | Should -Not -Throw

        Should -Invoke Write-Warning -Times 1 -Exactly -ParameterFilter { $Message -like '*The disk is full*' }
        Should -Invoke Send-EmailMessage -Times 5 -Exactly
        @(Find-PasswordNotification -SearchPath $HistoryPath | ForEach-Object { $_ }).Count | Should -Be 3
    }

    It 'Saves what was sent, with a note, when the history can not be saved' {
        $Configuration.SearchPath = Join-Path $TestDrive 'missing-folder/history.xml'

        { Start-PasswordSolution @Configuration -RunPackagePath $TestDrive } | Should -Throw

        $Packages.Count | Should -Be 1
        $Packages[0].State | Should -Be 'Completed'
        @($Packages[0].Gap) -like 'The notification history could not be saved*' | Should -HaveCount 1
        @(Get-Table $Packages[0] 'notifications').Count | Should -Be 5
    }

    Context 'Retry' {
        BeforeEach {
            # A retry reads the package of the original run, so these tests keep one on disk
            Mock Export-RunPackage {
                $script:Packages.Add([PSCustomObject] @{ RunId = $RunId; State = $State; RunMode = $RunMode; Started = $Started; Verdict = $Verdict; Figure = $Figure; Dataset = $Dataset })
                $Folder = Join-Path $Path "$ProviderId-$RunId"
                $null = New-Item -ItemType Directory -Path "$Folder/data" -Force
                @{ figures = @($Figure | ForEach-Object { @{ key = $_.Key; value = $_.Value } }) } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath "$Folder/findings.json" -Encoding UTF8
                @{ startedUtc = $Started.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.fff'Z'"); runMode = $RunMode } | ConvertTo-Json | Set-Content -LiteralPath "$Folder/package.json" -Encoding UTF8
                foreach ($Table in $Dataset) {
                    $Rows = @(foreach ($Row in $Table.Rows) {
                            $Copy = [ordered] @{}
                            foreach ($Key in $Row.Keys) { $Copy[$Key] = if ($Row[$Key] -is [datetime]) { $Row[$Key].ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.fff'Z'") } else { $Row[$Key] } }
                            $Copy
                        })
                    ConvertTo-Json -InputObject @{ rows = $Rows } -Depth 5 | Set-Content -LiteralPath "$Folder/data/$($Table.Key).json" -Encoding UTF8
                }
                [PSCustomObject] @{ Path = $Folder }
            }
            $script:Folder = Join-Path $TestDrive "$([guid]::NewGuid())"
            Start-PasswordSolution @Configuration -RunPackagePath $Folder
            $script:FailFor = 'nobody'
            # The history keeps runs apart by the second in which they started
            Start-Sleep -Milliseconds 1100
        }

        It 'Folds the retried messages into the full result of the original run' {
            Start-PasswordSolution @Configuration -RunPackagePath $Folder -RetryFailedOnly

            $Packages.Count | Should -Be 2
            $Retry = $Packages[1]
            $Retry.RunId | Should -Not -Be $Packages[0].RunId
            $Retry.Started.ToString('o').Substring(0, 23) | Should -Be $Packages[0].Started.ToString('o').Substring(0, 23)
            $Rows = @(Get-Table $Retry 'notifications')
            ($Rows | ForEach-Object { '{0}:{1}:{2}:{3}' -f $_.recipientType, $_.recipientName, $_.result, $_.retry } | Sort-Object) | Should -Be @(
                'Administrator:Administrators:Sent:False', 'Manager:boss:Sent:False', 'Security:Security team:Sent:False'
                'User:due:Sent:False', 'User:failed:Sent:True', 'User:nomail:No email address:True'
            )
            $Rows | ForEach-Object { $_.time | Should -BeOfType [datetime] }
            $Before = @{}
            Get-Table $Packages[0] 'users' | ForEach-Object { $Before[$_.name] = $_.outcome }
            Get-Table $Retry 'users' | Where-Object { $_.name -ne 'failed' } | ForEach-Object { $_.outcome | Should -Be $Before[$_.name] }
            Get-Number $Retry 'notified' | Should -Be 2
            Get-Number $Retry 'failed' | Should -Be 1
            $Retry.Verdict | Should -Be '2 people notified, 1 not reached because they have no email address.'
            Get-Number $Retry 'managers-notified' | Should -Be 1
        }

        It 'Sends the retry but saves no package when the original one is gone' {
            Remove-Item -LiteralPath $Folder -Recurse
            Start-PasswordSolution @Configuration -RunPackagePath $Folder -RetryFailedOnly

            # Once in the original run and once in the retry
            Should -Invoke Send-EmailMessage -Times 2 -Exactly -ParameterFilter { $To -eq 'failed@example.com' }
            $Packages.Count | Should -Be 1
            Should -Invoke Write-Warning -Times 1 -Exactly -ParameterFilter { $Message -like '*original run was not found*' }
        }
    }

    It 'Gives trends the earlier days from the saved history' {
        $When = (Get-Date).AddDays(-2).ToString('yyyy-MM-dd HH:mm:ss')
        $Record = { param($Name, $Status, $To) [PSCustomObject] @{ UserPrincipalName = "$Name@example.com"; SamAccountName = $Name; Domain = 'example.com'; Rule = 'Staff'; Status = $Status; StatusWhen = $When; StatusError = $(if (-not $Status) { 'Refused' }); SentTo = $To; DaysToExpire = 3 } }
        $History = @{ EmailManagers = @{}; EmailEscalations = @{}; EmailSent = @{ $When = @(& $Record 'one' $true 'one@example.com'; & $Record 'two' $false 'two@example.com'; & $Record 'two' $true 'two@example.com'; & $Record 'three' $false '') } }
        $History.EmailSent[$When][3].StatusError = 'No email address for user'
        $History | Export-Clixml -LiteralPath $HistoryPath
        Start-PasswordSolution @Configuration -RunPackagePath $TestDrive

        @(Get-Table $Packages[0] 'notification-days' | ForEach-Object { $_ }).Count | Should -Be 2
        $Point = @($Packages[0].History)
        $Point.Count | Should -Be 1
        $Point[0].Ended.ToString('yyyy-MM-dd HH:mm:ss') | Should -Be $When
        $Point[0].Values['notified'] | Should -Be 2
        $Point[0].Values['failed'] | Should -Be 1
        $Point[0].Values.Keys | ForEach-Object { $_ | Should -BeIn $Packages[0].Figure.Key }
    }

    It 'Counts people the run did not get to as not reached' {
        $Configuration.UserSection.SendCountMaximum = 1
        Start-PasswordSolution @Configuration -RunPackagePath $TestDrive

        Get-Number $Packages[0] 'notified' | Should -Be 1
        Get-Number $Packages[0] 'failed' | Should -Be 2
        $Packages[0].Verdict | Should -Be '1 person notified, 2 not reached because the run did not get to them.'
    }

    It 'Marks a run with test recipients as a report and does not count it as notified' {
        $Configuration.UserSection = @{ Enable = $true; SendToDefaultEmail = $true; DefaultEmail = 'test@example.com' }
        $Configuration.ManagerSection = @{ Enable = $false }
        $Configuration.SecuritySection = @{ Enable = $false }
        Start-PasswordSolution @Configuration -RunPackagePath $TestDrive

        $Packages[0].RunMode | Should -Be 'PlanAndReport'
        Get-Number $Packages[0] 'notified' | Should -Be 0
        Get-Number $Packages[0] 'test-messages' | Should -Be 2
    }

    It 'Does not count earlier test messages as real ones after the switch to real recipients' {
        $Configuration.UserSection = @{ Enable = $true; SendToDefaultEmail = $true; DefaultEmail = 'test@example.com' }
        $Configuration.ManagerSection = @{ Enable = $true; SendToDefaultEmail = $true; DefaultEmail = 'test@example.com' }
        Start-PasswordSolution @Configuration -RunPackagePath $TestDrive
        $Saved = Import-Clixml -LiteralPath $HistoryPath

        $Day = Get-PasswordNotificationDay -SummarySearch $Saved
        $Day.Row['notified'] | Should -Be 0
        $Day.Row['managersNotified'] | Should -Be 0
        $Day.Row['securityNotified'] | Should -Be 1
    }

    It 'Takes the folder from the configuration and reports a run without users as failed' {
        $script:Directory = @()
        Start-PasswordSolution -ConfigurationDSL {
            New-PasswordConfigurationOption -RunPackagePath 'configured-folder'
            New-PasswordConfigurationRule -Name 'Staff' -Enable -IncludeExpiring -ReminderDays 3
        }

        $Packages[0].Path | Should -Be 'configured-folder'
        $Packages[0].State | Should -Be 'Failed'
        $Packages[0].StateReason | Should -Be 'No users were found with the current filters.'
    }

    It 'Covers Entra users with their Entra object IDs' {
        Mock Get-MgDomain { [PSCustomObject] @{ Id = 'example.com'; IsDefault = $true; PasswordValidityPeriodInDays = 90 } }
        Mock Get-MgUser {
            foreach ($Name in 'cloud-due', 'cloud-later') {
                [PSCustomObject] @{
                    DisplayName = $Name; UserPrincipalName = "$Name@example.com"; Mail = "$Name@example.com"; Id = "11111111-2222-3333-4444-$(if ($Name -eq 'cloud-due') { '555555555555' } else { '666666666666' })"
                    AccountEnabled = $true; UserType = 'Member'; lastPasswordChangeDateTime = (Get-Date).AddDays($(if ($Name -eq 'cloud-due') { -87 } else { -10 })).AddHours(1)
                    AssignedLicenses = @(1)
                }
            }
        }
        $Configuration.Entra = @{ Enabled = $true }
        $Configuration.ManagerSection = @{ Enable = $false }
        $Configuration.SecuritySection = @{ Enable = $false }
        Start-PasswordSolution @Configuration -RunPackagePath $TestDrive

        $Package = $Packages[0]
        $Package.Scope | Should -Be 'example.com'
        (Get-Table $Package 'notifications' | Where-Object { $_.recipientType -eq 'User' }).entraObjectId | Should -Be '11111111-2222-3333-4444-555555555555'
        @(Get-Table $Package 'users').entraObjectId | Should -Contain '11111111-2222-3333-4444-666666666666'
        Get-Number $Package 'notified' | Should -Be 1
        (Get-Table $Package 'users' | Where-Object { $_.name -eq 'cloud-due' }).outcome | Should -Be 'Notified'
    }

    It 'Names the right account when a manager notification disables several accounts' {
        $script:Directory += New-SyntheticUser -Name 'due2' -Days 3 -Manager 'CN=boss,OU=Staff,DC=example,DC=com'
        $Configuration.UserSection = @{ Enable = $false }
        $Configuration.Rules[0].DisableDays = @(3)
        $Configuration.Rules[0].DisableType = 'in'
        Mock Disable-ADAccount {}
        Start-PasswordSolution @Configuration -RunPackagePath $TestDrive

        $Saved = Import-Clixml -LiteralPath $HistoryPath
        @($Saved.EmailManagers.Values)[0].DisabledAccounts | Should -Be @('due', 'due2')
        Get-Number $Packages[0] 'accounts-disabled' | Should -Be 2
    }

    It 'Counts an account once when the messages to the user and the manager both disable it' {
        $Configuration.Rules[0].DisableDays = @(3)
        $Configuration.Rules[0].DisableType = 'in'
        Mock Disable-ADAccount {}
        Start-PasswordSolution @Configuration -RunPackagePath $TestDrive

        $Rows = Get-Table $Packages[0] 'notifications'
        ($Rows | Where-Object { $_.recipientName -eq 'due' }).accountDisable | Should -Be 'Disabled'
        ($Rows | Where-Object { $_.recipientName -eq 'boss' }).accountsDisabled | Should -Be 1
        # due, failed and nomail
        Get-Number $Packages[0] 'accounts-disabled' | Should -Be 3
    }

    It 'Keeps a copy of a history file it can not read' {
        Set-Content -LiteralPath $HistoryPath -Value 'not a history'
        Start-PasswordSolution @Configuration -RunPackagePath $TestDrive

        $Copy = @(Get-ChildItem -Path "$HistoryPath.unreadable-*")
        $Copy.Count | Should -Be 1
        Get-Content -LiteralPath $Copy[0].FullName | Should -Be 'not a history'
        $Packages[0].Gap | Should -Contain 'The saved notification history could not be read, so older notifications are missing.'
    }
}

Describe 'Run package of password quality' {
    BeforeEach {
        Mock Write-Color {}
        Mock Write-Warning {}
        $script:Weak = 'Weak-Entry-Value-1'
        $script:Hash = '8846f7eaee8fb117ad06bdd830b7586c'
        $script:ListPath = Join-Path $TestDrive 'secret-list-name.txt'
        Set-Content -LiteralPath $ListPath -Value $Weak
        $script:Packages = [System.Collections.Generic.List[object]]::new()
        $script:Directory = @(
            New-SyntheticUser -Name 'alice' -Days 20
            New-SyntheticUser -Name 'bob' -Days 20
            New-SyntheticUser -Name 'carol' -Days 20 -Disabled
            New-SyntheticUser -Name 'dave' -NeverExpires
        )
        $script:Branch = @(New-SyntheticUser -Name 'erin' -Days 20 -Domain 'branch.example.com')
        Mock Get-Command { 'Synthetic command' } -ParameterFilter { $Module -eq 'DSInternals' }
        Mock Get-ADUser { if ($Server -eq 'dc1.branch.example.com') { $script:Branch } else { $script:Directory } }
        Mock Get-ADReplAccount {
            if ($Server -eq 'dc1.branch.example.com') { throw 'Access is denied' }
            [PSCustomObject] @{ NTHash = $script:Hash }
        }
        Mock Test-PasswordQuality {
            [PSCustomObject] @{
                WeakPassword = @('EXAMPLE\alice', 'EXAMPLE\carol'); ClearTextPassword = @(); LMHash = @('EXAMPLE\bob'); EmptyPassword = @()
                AESKeysMissing = @(); PreAuthNotRequired = @(); DESEncryptionOnly = @(); Kerberoastable = @(); DelegatableAdmins = @(); SmartCardUsersWithPassword = @()
                DuplicatePasswordGroups = @(, @('EXAMPLE\dave', 'EXAMPLE\WORKSTATION$')) + @(, @('EXAMPLE\alice', 'EXAMPLE\bob', 'EXAMPLE\carol'))
                NTHash = $script:Hash
            }
        } -ParameterFilter { $IncludeDisabledAccounts }
        Mock Export-RunPackage {
            $script:Packages.Add([PSCustomObject] @{ Path = $Path; ProviderId = $ProviderId; RunId = $RunId; State = $State; StateReason = $StateReason; RunMode = $RunMode; Page = $Page; Title = $Title; Verdict = $Verdict; Scope = $Scope; Gap = $Gap; Figure = $Figure; Finding = $Finding; History = $History; Dataset = $Dataset })
            [PSCustomObject] @{ Path = 'synthetic' }
        }
    }

    It 'Saves problems and shared passwords, and counts only enabled accounts' {
        $Users = Find-PasswordQuality -WeakPasswords $Weak -RunPackagePath $TestDrive

        $Users.Count | Should -Be 5
        $Package = $Packages[0]
        $Package.ProviderId | Should -Be 'passwordsolution-quality'
        $Package.State | Should -Be 'Completed'
        $Rows = @{}
        Get-Table $Package 'password-quality' | ForEach-Object { $Rows[$_.name] = $_ }
        $Rows['alice'].weakPassword | Should -BeTrue
        $Rows['alice'].problems | Should -Be 2
        $Rows['bob'].weakPassword | Should -BeFalse
        $Rows['bob'].lmHashStored | Should -BeTrue
        $Rows['alice'].objectGuid | Should -Be "$($Directory[0].ObjectGUID)"
        # The larger group is first, whatever order the password check returned
        $Rows['alice'].sharedPasswordGroup | Should -Be 'Group 1'
        $Rows['dave'].sharedPasswordGroup | Should -Be 'Group 2'
        $Groups = @(Get-Table $Package 'shared-passwords')
        $Groups.members | Should -Be @(3, 2)
        $Groups[0].disabledMembers | Should -Be 1
        Get-Number $Package 'weak-password' | Should -Be 1
        # Accounts with the most problems first, disabled accounts last
        $Order = @(Get-Table $Package 'password-quality').name
        $Order[0] | Should -BeIn 'alice', 'bob', 'dave'
        $Order[-1] | Should -Be 'carol'
        Get-Number $Package 'password-never-expires' | Should -Be 1
        ($Package.Finding | Where-Object { $_.Id -eq 'weak-password' }).Objects.Name | Should -Be 'alice'
    }

    It 'Leaves out what was not checked instead of reporting no problem' {
        $null = Find-PasswordQuality -RunPackagePath $TestDrive

        $Package = $Packages[0]
        $Erin = Get-Table $Package 'password-quality' | Where-Object { $_.name -eq 'erin' }
        $Erin.Contains('emptyPassword') | Should -BeFalse
        $Erin.Contains('sharedPassword') | Should -BeFalse
        $Erin.passwordNeverExpires | Should -BeFalse
        Get-Number $Package 'weak-password' | Should -BeNullOrEmpty
        $Package.Gap | Should -Be @(
            'Password data of branch.example.com could not be read: Access is denied'
            'Weak passwords were not checked, because no list of weak passwords was given.'
        )
    }

    It 'Keeps passwords, hashes and the paths of password lists out of the package' {
        $null = Find-PasswordQuality -WeakPasswords $Weak -WeakPasswordsFilePath $ListPath -IncludeStatistics -RunPackagePath $TestDrive
        $null = Find-PasswordQuality -WeakPasswordsFilePath "$ListPath.missing" -RunPackagePath $TestDrive

        $Packages.Count | Should -Be 2
        $Packages[1].State | Should -Be 'Failed'
        $Json = $Packages | ConvertTo-Json -Depth 10
        $Json | Should -Match 'alice'
        $Json | Should -Not -Match $Weak
        $Json | Should -Not -Match $Hash
        $Json | Should -Not -Match 'secret-list-name'
    }

    It 'Fails the package when no domain returned password data' {
        Mock Get-ADReplAccount { throw 'Access is denied' }
        $null = Find-PasswordQuality -WeakPasswords $Weak -RunPackagePath $TestDrive

        $Packages[0].State | Should -Be 'Failed'
        $Packages[0].StateReason | Should -Be 'No password data could be read from any domain.'
    }
}
