function ConvertTo-PasswordPackageObject {
    <#
    .SYNOPSIS
    Turns dataset rows into the objects listed for a finding. The finding keeps the full count.
    #>
    [CmdletBinding()]
    param(
        [Array] $Row,
        [string] $Kind = 'user',
        [string] $ReasonColumn
    )
    foreach ($Item in $Row | Select-Object -First 5000) {
        $Name = foreach ($Column in 'name', 'managerName', 'recipientName', 'samAccountName', 'managerSamAccountName', 'userPrincipalName', 'sentTo') {
            if ($Item[$Column]) {
                $Item[$Column]
                break
            }
        }
        $Object = @{
            Name = ConvertTo-PasswordPackageText -Text $(if ($Name) { $Name } else { 'Unknown' }) -Limit 512
            Kind = $Kind
        }
        if ($Item['objectGuid']) {
            $Object['ObjectGuid'] = $Item['objectGuid']
        }
        if ($Item['domain']) {
            $Object['Domain'] = $Item['domain']
        }
        if ($ReasonColumn -and $Item[$ReasonColumn]) {
            $Object['Reason'] = $Item[$ReasonColumn]
        }
        $Object
    }
}
