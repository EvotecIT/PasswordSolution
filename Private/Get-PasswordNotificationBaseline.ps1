function Get-PasswordNotificationBaseline {
    <#
    .SYNOPSIS
    Reads the run package that a retry completes: the package of the last run saved in the notification history.

    .DESCRIPTION
    An importer shows only the newest package. A retry therefore needs the messages and outcomes of the original run,
    or its few messages would replace the whole result. Without the original package this throws, and the retry
    saves no package.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string] $RunPackagePath,
        [Parameter(Mandatory)][System.Collections.IDictionary] $SummarySearch,
        # The retry itself, which can already be in the history
        [Parameter(Mandatory)][string] $Today
    )
    [Array] $Collections = foreach ($Name in 'EmailSent', 'EmailManagers', 'EmailEscalations') {
        if ($SummarySearch.$Name -is [System.Collections.IDictionary]) {
            $SummarySearch.$Name
        }
    }
    $When = $Collections | ForEach-Object { $_.Keys } | Where-Object { $_ -ne $Today } | Sort-Object | Select-Object -Last 1
    $Folder = $null
    if ($When) {
        [Array] $Records = $Collections | ForEach-Object { $_[$When] } | Where-Object { $_ }
        $Folder = Join-Path -Path $RunPackagePath -ChildPath "passwordsolution-notifications-$(Get-PasswordRunIdentifier -When $When -Record $Records)"
    }
    if (-not $Folder -or -not (Test-Path -LiteralPath $Folder)) {
        throw 'The package of the original run was not found, and a retry alone would hide its result.'
    }
    $Read = {
        param([string] $File)
        Get-Content -LiteralPath (Join-Path -Path $Folder -ChildPath $File) -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    }
    $ToDate = {
        param([object] $Value)
        # PowerShell 7 already returns dates, Windows PowerShell returns text
        if ($Value -is [datetime]) {
            $Value.ToLocalTime()
        } else {
            [datetime]::Parse($Value, [System.Globalization.CultureInfo]::InvariantCulture)
        }
    }
    $Package = & $Read 'package.json'
    $Outcomes = @{}
    foreach ($User in (& $Read 'data/users.json').rows) {
        $Identifier = if ($User.objectGuid) { $User.objectGuid } else { $User.entraObjectId }
        if ($Identifier) {
            $Outcomes["$Identifier"] = $User.outcome
        }
    }
    @{
        Started          = & $ToDate $Package.startedUtc
        RunMode          = $Package.runMode
        Outcomes         = $Outcomes
        AccountsDisabled = [int] ((& $Read 'findings.json').figures | Where-Object { $_.key -eq 'accounts-disabled' }).value
        Notifications    = @(foreach ($Item in (& $Read 'data/notifications.json').rows) {
                $Row = [ordered] @{}
                foreach ($Property in $Item.PSObject.Properties) {
                    $Row[$Property.Name] = if ($Property.Name -eq 'time') { & $ToDate $Property.Value } else { $Property.Value }
                }
                $Row
            })
    }
}
