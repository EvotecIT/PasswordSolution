function Add-PasswordRuleCoverage {
    <#
    .SYNOPSIS
    Remembers whether a rule covers a user, or why it doesn't, so a run package can explain who was skipped.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][System.Collections.IDictionary] $Coverage,
        [string] $UserKey,
        [System.Collections.IDictionary] $Rule,
        [string] $Reason
    )
    if (-not $Coverage[$UserKey]) {
        $Coverage[$UserKey] = @{
            Rule         = $null
            ManagersOnly = $true
            Reasons      = [System.Collections.Generic.List[string]]::new()
        }
    }
    if ($Reason) {
        $Coverage[$UserKey].Reasons.Add("$($Rule.Name): $Reason")
    } else {
        if (-not $Coverage[$UserKey].Rule) {
            $Coverage[$UserKey].Rule = $Rule.Name
        }
        if (-not $Rule.ProcessManagersOnly) {
            $Coverage[$UserKey].ManagersOnly = $false
        }
    }
}
