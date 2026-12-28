function ConvertTo-PasswordPackageRow {
    <#
    .SYNOPSIS
    Prepares one row of a run package dataset. Values that are empty or unknown are left out.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Collections.IDictionary] $Values
    )
    $Row = [ordered] @{}
    foreach ($Name in $Values.Keys) {
        $Value = $Values[$Name]
        if ($null -eq $Value) {
            continue
        }
        if ($Value -is [string]) {
            if ([string]::IsNullOrWhiteSpace($Value)) {
                continue
            }
            if ($Value.Length -ge 32) {
                $Value = ConvertTo-PasswordPackageText -Text $Value
            }
        } elseif ($Value -is [datetime] -and $Value.Year -le 1601) {
            # Active Directory uses 1601 for a date that is not set
            continue
        }
        $Row[$Name] = $Value
    }
    $Row
}
