function Set-PasswordRuleManager {
    <#
    .SYNOPSIS
    Returns the user with the manager from the property that the rule names in OverwriteManagerProperty.

    .DESCRIPTION
    The user is copied, because earlier rules keep their own reference to it and must keep the manager they used.
    A rule that names no property, or a property that leads to nobody, uses the manager the user had at the start.
    #>
    [CmdletBinding()]
    param(
        [PSCustomObject] $User,
        [string] $UserKey,
        [System.Collections.IDictionary] $Rule,
        [System.Collections.IDictionary] $OriginalUsers,
        [System.Collections.IDictionary] $CachedUsers,
        [System.Collections.IDictionary] $DirectoryCache,
        [System.Collections.IDictionary] $GlobalManagersCache,
        [System.Collections.IDictionary] $UsersExternalSystem,
        [string] $OverwriteEmailProperty,
        [DateTime] $TodayDate,
        [System.Collections.IDictionary] $Entra
    )
    $NewManager = $null
    $ManagerName = if ($Rule.OverwriteManagerProperty) { "$($User.$($Rule.OverwriteManagerProperty))" }
    if ($ManagerName) {
        # Users are cached by distinguished name, or by user principal name for Entra
        $NewManager = $CachedUsers[$ManagerName]
        if (-not $NewManager -and $DirectoryCache -and $DirectoryCache[$ManagerName]) {
            # Everyone that was read, by distinguished name and SamAccountName, also outside FilterOrganizationalUnit
            $Found = $DirectoryCache[$ManagerName]
            $ManagerDN = "$($Found.DistinguishedName)"
            $NewManager = $CachedUsers[$ManagerDN]
            if (-not $NewManager) {
                # Notifications to managers take the address of managers outside the filter from this cache
                if (-not $GlobalManagersCache[$ManagerDN]) {
                    # The same order as in Find-Password, which fills this cache with the managers from the Manager attribute
                    $EmailAddress = $Found.Mail
                    if ($UsersExternalSystem.Global -eq $true) {
                        $ExternalUser = $UsersExternalSystem['Users']["$($Found.$($UsersExternalSystem.ActiveDirectoryProperty))"]
                        if ($ExternalUser.$($UsersExternalSystem.EmailProperty) -like '*@*') {
                            $EmailAddress = $ExternalUser.$($UsersExternalSystem.EmailProperty)
                        }
                    }
                    if ($OverwriteEmailProperty -and $Found.$OverwriteEmailProperty -like '*@*') {
                        $EmailAddress = $Found.$OverwriteEmailProperty
                    }
                    $GlobalManagersCache[$ManagerDN] = [PSCustomObject] @{
                        DistinguishedName = $ManagerDN
                        Domain            = ConvertFrom-DistinguishedName -DistinguishedName $ManagerDN -ToDomainCN
                        DisplayName       = $Found.DisplayName
                        SamAccountName    = $Found.SamAccountName
                        EmailAddress      = $EmailAddress
                        Enabled           = $Found.Enabled
                        LastLogonDate     = $Found.LastLogonDate
                        LastLogonDays     = $(if ($Found.LastLogonDate) { ($TodayDate - $Found.LastLogonDate).Days })
                        Type              = $Found.ObjectClass
                    }
                }
                $NewManager = $GlobalManagersCache[$ManagerDN]
            }
        }
    }

    if (-not $NewManager -and -not $OriginalUsers.Contains($UserKey)) {
        return $User
    }
    if (-not $OriginalUsers.Contains($UserKey)) {
        $OriginalUsers[$UserKey] = $User
    }
    $Copy = $User.PSObject.Copy()
    if (-not $NewManager) {
        $Original = $OriginalUsers[$UserKey]
        foreach ($Property in 'Manager', 'ManagerDisplayName', 'ManagerSamAccountName', 'ManagerEmail', 'ManagerStatus', 'ManagerLastLogonDays', 'ManagerType', 'ManagerDN') {
            $Copy.$Property = $Original.$Property
        }
        return $Copy
    }

    $Copy.Manager = $NewManager.DisplayName
    $Copy.ManagerDisplayName = $NewManager.DisplayName
    $Copy.ManagerSamAccountName = $NewManager.SamAccountName
    $Copy.ManagerEmail = $NewManager.EmailAddress
    $Copy.ManagerLastLogonDays = $NewManager.LastLogonDays
    $Copy.ManagerType = $NewManager.Type
    $Copy.ManagerDN = if ($Entra.Enabled) { $NewManager.UserPrincipalName } else { $NewManager.DistinguishedName }
    # Contacts can't be disabled
    $Copy.ManagerStatus = if (-not $NewManager.Enabled -and $NewManager.Type -ne 'Contact') {
        'Disabled'
    } elseif (-not $NewManager.EmailAddress) {
        'No email'
    } elseif ((Test-EmailAddress -EmailAddress $NewManager.EmailAddress).IsValid -eq $true) {
        'Enabled'
    } else {
        'Enabled, bad email'
    }
    $Copy
}