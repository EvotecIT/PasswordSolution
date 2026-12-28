function Measure-PasswordNotification {
    <#
    .SYNOPSIS
    Counts people and messages in notification rows. A person counts once, and as failed only when no message reached them.
    #>
    [CmdletBinding()]
    param(
        [AllowNull()][Array] $Row
    )
    $People = @{}
    $Rank = @{ 'No email address' = 1; 'Failed' = 2; 'Uncertain' = 3; 'Test' = 4; 'Sent' = 5 }
    $Count = @{ Manager = 0; Security = 0; Administrator = 0; OtherFailed = 0 }
    foreach ($Item in $Row) {
        $Result = if ($Item['result'] -eq 'Sent' -and $Item['testRecipient']) { 'Test' } else { $Item['result'] }
        if ($Item['recipientType'] -eq 'User') {
            # The saved history has no object IDs
            $Person = "$($Item['objectGuid'])$($Item['entraObjectId'])"
            if (-not $Person) {
                $Person = "$($Item['domain'])|$($Item['userPrincipalName'])|$($Item['samAccountName'])"
            }
            if (-not $People[$Person] -or $Rank[$Result] -gt $Rank[$People[$Person]]) {
                $People[$Person] = $Result
            }
        } elseif ($Result -eq 'Sent') {
            $Count[$Item['recipientType']]++
        } elseif ($Result -ne 'Test') {
            $Count['OtherFailed']++
        }
    }
    $Results = @($People.Values)
    [PSCustomObject] @{
        Notified       = @($Results -eq 'Sent').Count
        # Everyone who was due a message and got none
        NotReached     = @($Results | Where-Object { $_ -in 'Failed', 'No email address' }).Count
        Failed         = @($Results -eq 'Failed').Count
        Uncertain      = @($Results -eq 'Uncertain').Count
        WithoutEmail   = @($Results -eq 'No email address').Count
        Test           = @($Results -eq 'Test').Count
        Managers       = $Count['Manager']
        Security       = $Count['Security']
        Administrators = $Count['Administrator']
        OtherFailed    = $Count['OtherFailed']
    }
}
