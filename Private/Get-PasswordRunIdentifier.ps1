function Get-PasswordRunIdentifier {
    <#
    .SYNOPSIS
    Returns the ID of a run saved in the notification history. The same saved run always gets the same ID,
    so a retry can find the package of the run it completes.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string] $When,
        [AllowNull()][Array] $Record
    )
    [string[]] $Parts = foreach ($Item in $Record) {
        '{0}|{1}|{2}|{3}' -f $Item.Domain, $Item.UserPrincipalName, $Item.SamAccountName, $Item.StatusWhen
    }
    if ($Parts) {
        [Array]::Sort($Parts, [System.StringComparer]::Ordinal)
    }
    $Algorithm = [System.Security.Cryptography.SHA256]::Create()
    try {
        $Hash = $Algorithm.ComputeHash([System.Text.Encoding]::UTF8.GetBytes("passwordsolution`n$When`n$($Parts -join "`n")"))
    } finally {
        $Algorithm.Dispose()
    }
    [guid]::new([byte[]] $Hash[0..15])
}
