# Everything that would reach a directory, a mail server or another module
function Write-Color { param($Text, $Color, [switch] $NoConsoleOutput) }
function Start-TimeLog { Get-Date }
function Stop-TimeLog { param($Time, $Option) 'Synthetic duration' }
function Get-GitHubVersion { param($Cmdlet, $RepositoryOwner, $RepositoryName) 'Synthetic version' }
function Set-LoggingCapabilities { param($LogPath, $LogMaximum, $ShowTime, $TimeFormat, $ScriptPath, $ParameterPSDefaultParameterValues) }
function Remove-EmptyValue {
    param($Hashtable)
    # The default parameter values of the module are null here, because the tests load its files without the module
    if ($null -eq $Hashtable) { return }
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
