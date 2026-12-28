function Get-PasswordMailSecret {
    <#
    .SYNOPSIS
    Returns the secrets of the mail configuration, so they can be removed from error texts before those are saved.
    #>
    [CmdletBinding()]
    param(
        [System.Collections.IDictionary] $EmailParameters
    )
    if (-not $EmailParameters) {
        return
    }
    $Secrets = foreach ($Key in $EmailParameters.Keys) {
        if ($Key -notmatch 'password|secret|credential|token|apikey') {
            continue
        }
        $Value = $EmailParameters[$Key]
        if ($Value -is [string]) {
            $Value
        } elseif ($Value -is [pscredential]) {
            $Value.GetNetworkCredential().Password
        } elseif ($Value -is [securestring]) {
            [System.Net.NetworkCredential]::new('', $Value).Password
        }
    }
    # A shorter value would remove parts of ordinary words
    $Secrets | Where-Object { $_.Length -ge 4 } | Sort-Object -Property Length -Descending
}
