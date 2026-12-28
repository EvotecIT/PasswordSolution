function Join-PasswordPackageList {
    <#
    .SYNOPSIS
    Joins values into one text that fits a run package column and says how many values did not fit.
    #>
    [CmdletBinding()]
    param(
        [AllowNull()][Array] $Value,
        [int] $Limit = 3900
    )
    [Array] $Values = $Value | Where-Object { $_ }
    $Text = [System.Text.StringBuilder]::new()
    for ($Index = 0; $Index -lt $Values.Count; $Index++) {
        if ($Text.Length + "$($Values[$Index])".Length + 2 -gt $Limit) {
            $null = $Text.Append("; and $($Values.Count - $Index) more")
            break
        }
        if ($Index -gt 0) {
            $null = $Text.Append('; ')
        }
        $null = $Text.Append($Values[$Index])
    }
    $Text.ToString()
}
