function Get-PasswordNotificationDay {
    <#
    .SYNOPSIS
    Summarizes the saved notification history per day. A retry on the same day replaces the failure it retried.

    .OUTPUTS
    One object per day, oldest first, with the row for the notification-days dataset and the time of the last message.
    #>
    [CmdletBinding()]
    param(
        [System.Collections.IDictionary] $SummarySearch,
        # Where test messages go. The history does not mark them, and they reached no user
        [string] $TestRecipient
    )
    $Days = @{}
    foreach ($Collection in @{ EmailSent = 'User'; EmailManagers = 'Manager'; EmailEscalations = 'Security' }.GetEnumerator()) {
        if ($SummarySearch.($Collection.Key) -isnot [System.Collections.IDictionary]) {
            continue
        }
        foreach ($Batch in $SummarySearch.($Collection.Key).Values) {
            foreach ($Record in $Batch) {
                if (-not $Record.StatusWhen) {
                    continue
                }
                $Row = ConvertTo-PasswordNotificationRow -Record $Record -RecipientType $Collection.Value -Delivery @{
                    TestRecipient = $Collection.Value -eq 'User' -and $TestRecipient -and $Record.SentTo -contains $TestRecipient
                }
                $Day = $Row['time'].ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)
                if (-not $Days[$Day]) {
                    $Days[$Day] = [System.Collections.Generic.List[object]]::new()
                }
                $Days[$Day].Add($Row)
            }
        }
    }
    foreach ($Day in $Days.Keys | Sort-Object) {
        $Count = Measure-PasswordNotification -Row $Days[$Day].ToArray()
        [PSCustomObject] @{
            Ended = $Days[$Day] | ForEach-Object { $_['time'] } | Sort-Object | Select-Object -Last 1
            Row   = [ordered] @{
                day              = [datetime]::SpecifyKind([datetime]::ParseExact($Day, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture), [System.DateTimeKind]::Utc)
                notified         = $Count.Notified
                failed           = $Count.Failed
                uncertain        = $Count.Uncertain
                withoutEmail     = $Count.WithoutEmail
                managersNotified = $Count.Managers
                securityNotified = $Count.Security
                otherFailed      = $Count.OtherFailed
            }
        }
    }
}
