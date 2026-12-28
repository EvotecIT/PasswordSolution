function ConvertTo-PasswordPackageText {
    <#
    .SYNOPSIS
    Makes a text safe for a run package: no known secret, no value that looks like a password hash, limited length.

    .DESCRIPTION
    A package that holds a bare 32-character hexadecimal value is refused as a whole. Such values also appear in
    harmless places, such as the names of Exchange health mailboxes and the tracking IDs in mail server errors.
    #>
    [CmdletBinding()]
    param(
        [string] $Text,
        [string[]] $Secret,
        [int] $Limit = 4000
    )
    foreach ($Value in $Secret) {
        if ($Value) {
            $Text = $Text.Replace($Value, '[removed]')
        }
    }
    if ($Text.Length -ge 32) {
        $Text = [regex]::Replace($Text, '(?<![0-9A-Fa-f])[0-9A-Fa-f]{32}(?![0-9A-Fa-f])', '[removed]')
    }
    if ($Text.Length -gt $Limit) {
        $Text = $Text.Substring(0, $Limit - 3) + '...'
    }
    $Text
}
