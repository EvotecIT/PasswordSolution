function Send-PasswordUserNofifications {
    [CmdletBinding()]
    param(
        [System.Collections.IDictionary] $UserSection,
        [System.Collections.IDictionary] $Summary,
        [System.Collections.IDictionary] $Logging,
        [ScriptBlock] $TemplatePreExpiry,
        [string] $TemplatePreExpirySubject,
        [scriptBlock] $TemplatePostExpiry,
        [string] $TemplatePostExpirySubject,
        [System.Collections.IDictionary] $EmailParameters,
        [switch] $RetryFailedOnly
    )
    if ($UserSection.Enable) {
        Write-Color -Text "[i] Sending notifications to users " -Color White, Yellow, White, Yellow, White, Yellow, White
        $CountUsers = 0
        $BatchParameters = @{}
        foreach ($Key in $EmailParameters.Keys) {
            $BatchParameters[$Key] = $EmailParameters[$Key]
        }
        $OwnedDeliverySession = $null
        if ($BatchParameters.Server -and -not $BatchParameters.DeliverySession) {
            $SessionType = (Get-Command -Name 'Mailozaurr\Send-EmailMessage' -ErrorAction Stop).Parameters['DeliverySession'].ParameterType
            $OwnedDeliverySession = [Activator]::CreateInstance($SessionType)
            $BatchParameters.DeliverySession = $OwnedDeliverySession
        }
        try {
        [Array] $SummaryUsersEmails = foreach ($NotifyKey in $Summary['Notify'].Keys) {
            $CountUsers++
            $Notify = $Summary['Notify'][$NotifyKey]
            $User = $Notify.User
            $Rule = $Notify.Rule

            # This shouldn't happen, but just in case, to be removed later on, as ProcessManagerOnly is skipping earlier on
            if ($Notify.ProcessManagersOnly -eq $true) {
                if ($Logging.NotifyOnSkipUserManagerOnly) {
                    Write-Color -Text "[i]", " Skipping User (Manager Only - $($Rule.Name)) ", $User.DisplayName, " (", $User.UserPrincipalName, ")", " days to expire: ", $User.DaysToExpire -Color Yellow, White, Magenta, White, Magenta, White, White, Blue
                }
                continue
            }

            $EmailSplat = [ordered] @{}

            if ($Notify.User.DaysToExpire -ge 0) {
                if ($Notify.Rule.TemplatePreExpiry) {
                    # User uses template per rule
                    $EmailSplat.Template = $Notify.Rule.TemplatePreExpiry
                } elseif ($TemplatePreExpiry) {
                    # User uses global template
                    $EmailSplat.Template = $TemplatePreExpiry
                } else {
                    # User uses built-in template
                    $EmailSplat.Template = {

                    }
                }
                if ($Notify.Rule.TemplatePreExpirySubject) {
                    $EmailSplat.Subject = $Notify.Rule.TemplatePreExpirySubject
                } elseif ($TemplatePreExpirySubject) {
                    $EmailSplat.Subject = $TemplatePreExpirySubject
                } else {
                    $EmailSplat.Subject = '[Password] Your password will expire on $DateExpiry ($DaysToExpire days)'
                }
            } else {
                if ($Notify.Rule.TemplatePostExpiry) {
                    $EmailSplat.Template = $Notify.Rule.TemplatePostExpiry
                } elseif ($TemplatePostExpiry) {
                    $EmailSplat.Template = $TemplatePostExpiry
                } else {
                    $EmailSplat.Template = {

                    }
                }
                if ($Notify.Rule.TemplatePostExpirySubject) {
                    $EmailSplat.Subject = $Notify.Rule.TemplatePostExpirySubject
                } elseif ($TemplatePostExpirySubject) {
                    $EmailSplat.Subject = $TemplatePostExpirySubject
                } else {
                    $EmailSplat.Subject = '[Password] Your password expired on $DateExpiry ($DaysToExpire days ago)'
                }
            }
            $EmailSplat.User = $Notify.User
            $EmailSplat.EmailParameters = $BatchParameters

            $EmailSplat.EmailDateFormat = $Logging.EmailDateFormat
            $EmailSplat.EmailDateFormatUTCConversion = $Logging.EmailDateFormatUTCConversion

            if ($UserSection.SendToDefaultEmail -ne $true) {
                $EmailSplat.EmailParameters.To = $Notify.User.EmailAddress
            } else {
                $EmailSplat.EmailParameters.To = $UserSection.DefaultEmail
            }

            $Disabled = $null
            $DisabledError = $null
            if (-not $RetryFailedOnly -and $null -ne $Rule.DisableDays) {
                if ($User.DaysToExpire -in $Rule.DisableDays) {
                    Write-Color -Text "[i]", " Disabling User (DisableDays - $($Rule.Name)) ", $User.DisplayName, " (", $User.UserPrincipalName, ")", " days to expire: ", $User.DaysToExpire -Color Yellow, White, Magenta, White, Magenta, White, White, Blue
                    if ($Rule.DisableWhatIf) {
                        Write-Color -Text "[i]", " Disabling user ", $User.DisplayName, " (", $User.UserPrincipalName, ") would be disabled" -Color Yellow, White, Red
                        $Disabled = $false
                        $DisabledError = 'WhatIf'
                    } else {
                        if ($User.Enabled) {
                            try {
                                Disable-ADAccount -Identity $User.DistinguishedName -Confirm:$false -ErrorAction Stop
                                $Disabled = $true
                                $DisabledError = $null
                            } catch {
                                $Disabled = $false
                                $DisabledError = $_.Exception.Message
                                Write-Color -Text "[e]", " Disabling user ", $User.DisplayName, " (", $User.UserPrincipalName, ") failed because of error: ", $_.Exception.Message -Color Yellow, White, Red
                            }
                        } else {
                            $Disabled = $false
                            $DisabledError = 'Already disabled'
                            Write-Color -Text "[i]", " User ", $User.DisplayName, " (", $User.UserPrincipalName, ") is already disabled" -Color Yellow, White, Red
                        }
                    }
                }
            }

            if ($Notify.User.EmailAddress -like "*@*") {
                # Regardless if we send email to default email or to user, if user doesn't have email address we shouldn't send an email
                $EmailResult = Send-PasswordEmail @EmailSplat
                $DeliveryRecord = [PSCustomObject] @{
                    UserPrincipalName    = $EmailSplat.User.UserPrincipalName
                    SamAccountName       = $EmailSplat.User.SamAccountName
                    Domain               = $EmailSplat.User.Domain
                    Rule                 = $Notify.Rule.Name
                    Status               = $EmailResult.Status
                    StatusWhen           = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
                    StatusError          = $EmailResult.Error
                    SentTo               = $EmailResult.SentTo
                    Server               = $EmailResult.Server
                    Attempts             = @($EmailResult.Attempts)
                    DeliveryUnknown      = $EmailResult.DeliveryUnknown
                    DateExpiry           = $EmailSplat.User.DateExpiry
                    DaysToExpire         = $EmailSplat.User.DaysToExpire
                    PasswordExpired      = $EmailSplat.User.PasswordExpired
                    PasswordNeverExpires = $EmailSplat.User.PasswordNeverExpires
                    PasswordLastSet      = $EmailSplat.User.PasswordLastSet
                    EmailFrom            = $EmailSplat.User.EmailFrom
                    Disabled             = $Disabled
                    DisabledError        = $DisabledError
                }
            } else {
                # Email not sent
                $EmailResult = @{
                    Status = $false
                    Error  = 'No email address for user'
                    SentTo = ''
                }
                $DeliveryRecord = [PSCustomObject] @{
                    UserPrincipalName    = $EmailSplat.User.UserPrincipalName
                    SamAccountName       = $EmailSplat.User.SamAccountName
                    Domain               = $EmailSplat.User.Domain
                    Rule                 = $Notify.Rule.Name
                    Status               = $EmailResult.Status
                    StatusWhen           = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
                    StatusError          = $EmailResult.Error
                    SentTo               = $EmailResult.SentTo
                    DateExpiry           = $EmailSplat.User.DateExpiry
                    DaysToExpire         = $EmailSplat.User.DaysToExpire
                    PasswordExpired      = $EmailSplat.User.PasswordExpired
                    PasswordNeverExpires = $EmailSplat.User.PasswordNeverExpires
                    PasswordLastSet      = $EmailSplat.User.PasswordLastSet
                    EmailFrom            = $EmailSplat.User.EmailFrom
                    Disabled             = $Disabled
                    DisabledError        = $DisabledError
                }
            }
            $DeliveryRecord
            if ($null -ne $Summary['Deliveries']) {
                $Summary['Deliveries'].Add(@{
                        RecipientType    = 'User'
                        Record           = $DeliveryRecord
                        RecipientName    = $User.DisplayName
                        Template         = if ($User.DaysToExpire -ge 0) { 'Before expiry' } else { 'After expiry' }
                        TestRecipient    = $UserSection.SendToDefaultEmail -eq $true
                        UserKey          = $NotifyKey
                        DisabledAccounts = if ($Disabled) { "$($User.Domain)\$($User.SamAccountName)" }
                    })
            }
            if ($EmailResult.Status -ne $true) {
                $UserLabel = $Notify.User.UserPrincipalName
                if ($Notify.User.DisplayName) {
                    $UserLabel = "$($Notify.User.DisplayName) ($UserLabel)"
                }
                $Recipient = $EmailSplat.EmailParameters.To -join ', '
                if ($Recipient -and $Recipient -ne $Notify.User.UserPrincipalName) {
                    $UserLabel += " to $Recipient"
                }
                Write-Color -Text '[e] Notification failed for ', $UserLabel, ': ', $EmailResult.Error -Color Red, Yellow, White, Red
            } elseif ($Logging.NotifyOnUserSend) {
                if ($EmailResult.SentTo) {
                    if ($EmailResult.Error) {
                        Write-Color -Text "[i]", " Sending notifications to user ", $Notify.User.DisplayName, " (", $Notify.User.EmailAddress, ")", " status: ", $EmailResult.Status, " sent to: ", $EmailResult.SentTo, ", details: ", $EmailResult.Error -Color Yellow, White, Yellow, White, Yellow, White, White, Blue, White, Blue
                    } else {
                        Write-Color -Text "[i]", " Sending notifications to user ", $Notify.User.DisplayName, " (", $Notify.User.EmailAddress, ")", " status: ", $EmailResult.Status, " sent to: ", $EmailResult.SentTo -Color Yellow, White, Yellow, White, Yellow, White, White, Blue, White
                    }
                } else {
                    Write-Color -Text "[i]", " Skipping notifications to user ", $Notify.User.DisplayName, " (", $Notify.User.EmailAddress, ")", " status: ", $EmailResult.Status, " details: ", $EmailResult.Error -Color Yellow, White, Yellow, White, Yellow, White, White, Blue, White, Blue
                }
            }
            if ($UserSection.SendCountMaximum -gt 0) {
                if ($UserSection.SendCountMaximum -le $CountUsers) {
                    Write-Color -Text "[i]", " Send count maximum reached. There may be more accounts that match the rule." -Color Red, DarkRed
                    break
                }
            }
        }
        $SentCount = @($SummaryUsersEmails | Where-Object { $_.Status -eq $true }).Count
        $FailedCount = @($SummaryUsersEmails | Where-Object { $_.Status -ne $true }).Count
        Write-Color -Text '[i] User notifications: sent ', $SentCount, ', failed ', $FailedCount, ', selected ', $Summary['Notify'].Values.Count -Color White, Green, White, Red, White, Yellow
        if ($FailedCount -gt 0) {
            $UncertainCount = @($SummaryUsersEmails | Where-Object { $_.Status -ne $true -and $_.DeliveryUnknown }).Count
            $RetryCount = $FailedCount - $UncertainCount
            $RecoveryHints = @(
                if ($RetryCount -gt 0) {
                    "Failed deliveries to retry with -RetryFailedOnly: $RetryCount"
                }
                if ($UncertainCount -gt 0) {
                    "Uncertain deliveries to verify first (Find-PasswordNotification -FailedOnly): $UncertainCount"
                }
            )
            Write-Color -Text '[i] ', ($RecoveryHints -join '; ') -Color Yellow, White
        }
        $SummaryUsersEmails
        } finally {
            if ($OwnedDeliverySession) {
                $OwnedDeliverySession.Dispose()
            }
        }
    } else {
        Write-Color -Text "[i] Sending notifications to users is ", "disabled!" -Color White, Yellow, DarkRed
    }

}
