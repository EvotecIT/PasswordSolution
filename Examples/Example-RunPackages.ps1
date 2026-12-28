Import-Module PasswordSolution

# Run packages hold the data behind a run, so TestimoX Service can show it as tables, trends and user pages.
# They need a PSSharedGoods version that has Export-RunPackage.

# 1. Notifications. Add RunPackagePath to the options of an existing configuration
$Date = Get-Date
Start-PasswordSolution -ConfigurationDSL {
    $Options = @{
        SearchPath     = "$PSScriptRoot\Search\SearchLog_$($Date.ToString('yyyy-MM')).xml"
        RunPackagePath = 'C:\RunPackages\PasswordNotifications'
    }
    New-PasswordConfigurationOption @Options

    New-PasswordConfigurationEmail -From 'notifications@example.com' -Server 'relay.example.com'

    # While testing, all messages go to one mailbox. The package marks them as test messages
    New-PasswordConfigurationType -Type User -Enable -SendCountMaximum 10 -DefaultEmail 'admin@example.com'

    New-PasswordConfigurationRule -Name 'All users' -Enable -IncludeExpiring -ReminderDays 14, 7, 3, 1, 0, -1

    New-PasswordConfigurationTemplate -Type PreExpiry -Subject 'Your password will expire on $DateExpiry' -Template {
        EmailText -Text 'Hello ', $DisplayName, ', your password expires in ', $TimeToExpire, ' days.'
    }
    New-PasswordConfigurationTemplate -Type PostExpiry -Subject 'Your password expired on $DateExpiry' -Template {
        EmailText -Text 'Hello ', $DisplayName, ', your password has expired.'
    }
}

# The parameter works too, and replaces the folder from the configuration
# Start-PasswordSolution -ConfigurationDSL $Configuration -RunPackagePath 'C:\RunPackages\PasswordNotifications'

# A retry saves the complete result again, with the retried messages in place of the failed ones
# Start-PasswordSolution -ConfigurationDSL $Configuration -RetryFailedOnly

# 2. Password quality. The package never has passwords, hashes or paths to password lists
$ShowPasswordQualitySplat = @{
    FilePath                = "$PSScriptRoot\Reporting\PasswordQuality_$($Date.ToString('yyyy-MM-dd_HHmmss')).html"
    WeakPasswords           = 'Test1', 'Test2', 'Test3'
    SeparateDuplicateGroups = $true
    Online                  = $true
    RunPackagePath          = 'C:\RunPackages\PasswordQuality'
}
Show-PasswordQuality @ShowPasswordQualitySplat
