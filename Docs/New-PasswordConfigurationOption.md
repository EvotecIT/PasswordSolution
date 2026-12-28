---
external help file: PasswordSolution-help.xml
Module Name: PasswordSolution
online version: https://github.com/EvotecIT/PasswordSolution
schema: 2.0.0
---
# New-PasswordConfigurationOption
## SYNOPSIS
Provides a way to create a PasswordConfigurationOption object.

## SYNTAX
### __AllParameterSets
```powershell
New-PasswordConfigurationOption [[-LogFile] <string>] [[-TimeFormat] <string>] [[-LogMaximum] <int>] [[-SearchPath] <string>] [[-EmailDateFormat] <string>] [[-OverwriteEmailProperty] <string>] [[-OverwriteManagerProperty] <string>] [[-FilterOrganizationalUnit] <string[]>] [[-SearchBase] <string[]>] [[-RunPackagePath] <string>] [-ShowTime] [-NotifyOnSkipUserManagerOnly] [-NotifyOnSecuritySend] [-NotifyOnManagerSend] [-NotifyOnUserSend] [-NotifyOnUserMatchingRule] [-NotifyOnUserDaysToExpireNull] [-NotifyOnUserMatchingRuleForManager] [-NotifyOnUserMatchingRuleForManagerButNotCompliant] [-EmailDateFormatUTCConversion] [<CommonParameters>]
```

## DESCRIPTION
This function provides a way to create a PasswordConfigurationOption object.
The object is used to store configuration options for the Password Solution module.

## EXAMPLES

### EXAMPLE 1
```powershell
PS > $Options = @{
    # Logging to file and to screen
    ShowTime                     = $true
    LogFile                      = "$PSScriptRoot\Logs\PasswordSolution_$(($Date).ToString('yyyy-MM-dd_HH_mm_ss')).log"
    TimeFormat                   = "yyyy-MM-dd HH:mm:ss"
    LogMaximum                   = 365
    NotifyOnSkipUserManagerOnly  = $false
    NotifyOnSecuritySend         = $true
    NotifyOnManagerSend          = $true
    NotifyOnUserSend             = $true
    NotifyOnUserMatchingRule     = $false
    NotifyOnUserDaysToExpireNull = $false
    SearchPath                   = "$PSScriptRoot\Search\SearchLog_$((Get-Date).ToString('yyyy-MM')).xml"
    EmailDateFormat              = "yyyy-MM-dd"
    EmailDateFormatUTCConversion = $true
    FilterOrganizationalUnit     = @(
        "*OU=Accounts,OU=Administration,DC=ad,DC=evotec,DC=xyz"
        "*OU=Administration,DC=ad,DC=evotec,DC=xyz"
    )
}
New-PasswordConfigurationOption @Options
```


## PARAMETERS

### -EmailDateFormat
Parameter description

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 4
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -EmailDateFormatUTCConversion
Parameter description

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FilterOrganizationalUnit
Provides a way to filter users by Organizational Unit limiting the scope of the search.
The search is performed using 'like' operator, so you can use wildcards if needed.

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 7
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LogFile
File path to the log file. If not provided, there will be no logging to file

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LogMaximum
Maximum number of log files to keep. Default is 0 (unlimited).
Once the number of log files exceeds the limit, the oldest log files will be deleted.

```yaml
Type: Int32
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 2
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NotifyOnManagerSend
Provides a way to control output to screen for ManagerSend.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NotifyOnSecuritySend
Provides a way to control output to screen for SecuritySend.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NotifyOnSkipUserManagerOnly
Provides a way to control output to screen for SkipUserManagerOnly.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NotifyOnUserDaysToExpireNull
Provides a way to control output to screen for UserDaysToExpireNull.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NotifyOnUserMatchingRule
Provides a way to control output to screen for UserMatchingRule.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NotifyOnUserMatchingRuleForManager
Provides a way to control output to screen for UserMatchingRuleForManager.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NotifyOnUserMatchingRuleForManagerButNotCompliant
Provides a way to control output to screen for UserMatchingRuleForManagerButNotCompliant.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NotifyOnUserSend
Provides a way to control output to screen for UserSend.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OverwriteEmailProperty
Parameter description

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 5
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OverwriteManagerProperty
Parameter description

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 6
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -RunPackagePath
Folder for run packages. Each run saves its data there as one package that TestimoX Service can import: the users
in scope, every notification with its result, skipped users and managers that can not be notified. The body of
an email is never saved. Use a folder of its own for these packages.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 9
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SearchBase
Provides a way to filter users by Organizational Unit limiting the scope of the search.
The search is passed to Get-ADUser cmdlet. This command should only be used when not using manager functionality.
Otherwise you won't be able to find matching managers for your users. Use FilterOrganizationalUnit instead.

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 8
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SearchPath
Path to XML file that will be used for storing search results.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 3
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ShowTime
Show time in the console output. If not provided, time will not be shown.
Time in the log file is always shown.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TimeFormat
Time format used in the logging functionality.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `None`

## RELATED LINKS

- None
