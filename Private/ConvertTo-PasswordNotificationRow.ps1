function ConvertTo-PasswordNotificationRow {
    <#
    .SYNOPSIS
    Turns one saved delivery result into a row of the notifications dataset.

    .DESCRIPTION
    The record is what the module saves in SearchPath. Delivery holds what is known only while the run is in progress,
    so it is missing for records read from the history.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object] $Record,
        [Parameter(Mandatory)][ValidateSet('User', 'Manager', 'Security', 'Administrator')][string] $RecipientType,
        [System.Collections.IDictionary] $Delivery = @{},
        [string[]] $Secret
    )
    $DeliveryUnknown = $Record.DeliveryUnknown -eq $true -or $Delivery.DeliveryUnknown -eq $true
    $Result = if ($Record.Status -eq $true) {
        'Sent'
    } elseif ($Record.StatusError -eq 'No email address for user') {
        'No email address'
    } elseif ($DeliveryUnknown) {
        'Uncertain'
    } else {
        'Failed'
    }
    $Template = if ($Delivery.Template) {
        $Delivery.Template
    } elseif ($RecipientType -eq 'User') {
        if ($Record.DaysToExpire -ge 0) { 'Before expiry' } else { 'After expiry' }
    } elseif ($RecipientType -eq 'Security') {
        'Security escalation'
    } elseif ($Record.AccountsCount -gt 0) {
        'Managed accounts'
    } else {
        'Accounts without a usable manager'
    }
    $When = $null
    if ($Record.StatusWhen -is [datetime]) {
        $When = $Record.StatusWhen
    } elseif ($Record.StatusWhen) {
        $When = [datetime]::ParseExact($Record.StatusWhen, 'yyyy-MM-dd HH:mm:ss', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    $DisableResult = if ($Record.Disabled -eq $true) {
        'Disabled'
    } elseif ($Record.DisabledError -eq 'WhatIf') {
        'Would be disabled'
    } elseif ($Record.DisabledError) {
        "Not disabled: $($Record.DisabledError)"
    }
    # The same person can have several accounts, so managers show which accounts the message was about
    [Array] $Accounts = @($Record.Accounts) + @($Record.ManagerNotCompliant) | Where-Object { $_ }
    ConvertTo-PasswordPackageRow -Values ([ordered] @{
            time              = $When
            recipientType     = $RecipientType
            recipientName     = if ($Delivery.RecipientName) { "$($Delivery.RecipientName)" } else { "$($Record.DisplayName)" }
            sentTo            = @($Record.SentTo | Where-Object { $_ -and $_ -ne '(no recipient configured)' }) -join '; '
            result            = $Result
            error             = if ($Record.StatusError) { ConvertTo-PasswordPackageText -Text $Record.StatusError -Secret $Secret } else { $null }
            rule              = if ($Delivery.Rule) { Join-PasswordPackageList -Value $Delivery.Rule } else { "$($Record.Rule)" }
            template          = $Template
            daysToExpire      = $Record.DaysToExpire
            testRecipient     = if ($null -ne $Delivery.TestRecipient) { $Delivery.TestRecipient } else { $Record.TestRecipient }
            retry             = $Delivery.Retry
            accountCount      = if ($RecipientType -in 'Manager', 'Security') { $Accounts.Count } else { $null }
            accounts          = Join-PasswordPackageList -Value $Accounts
            accountDisable    = if ($DisableResult) { ConvertTo-PasswordPackageText -Text $DisableResult -Secret $Secret } else { $null }
            accountsDisabled  = $Delivery.AccountsDisabled
            userPrincipalName = "$($Record.UserPrincipalName)"
            samAccountName    = "$($Record.SamAccountName)"
            domain            = "$($Record.Domain)"
            server            = "$($Record.Server)"
            attempts          = if ($null -ne $Record.Attempts) { @($Record.Attempts).Count } else { $null }
            objectGuid        = $Delivery.ObjectGuid
            entraObjectId     = $Delivery.EntraObjectId
        })
}
