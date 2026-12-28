---
external help file: PasswordSolution-help.xml
Module Name: PasswordSolution
online version: https://github.com/EvotecIT/PasswordSolution
schema: 2.0.0
---
# Show-PasswordQuality
## SYNOPSIS
Creates an HTML report showing password quality for all user objects in Active Directory.

## SYNTAX
### __AllParameterSets
```powershell
Show-PasswordQuality [[-Forest] <string>] [[-ExcludeDomains] <string[]>] [[-IncludeDomains] <string[]>] [[-ExtendedForestInformation] <IDictionary>] [[-FilePath] <string>] [[-WeakPasswords] <string[]>] [[-WeakPasswordsFilePath] <string>] [[-WeakPasswordsHashesFile] <string>] [[-WeakPasswordsHashesSortedFile] <string>] [[-LogPath] <string>] [[-LogMaximum] <int>] [[-LogTimeFormat] <string>] [[-Replacements] <IDictionary[]>] [[-GroupBy] <string[]>] [[-RunPackagePath] <string>] [-DontShow] [-Online] [-SeparateDuplicateGroups] [-PassThru] [-AddWorldMap] [-LogShowTime] [<CommonParameters>]
```

## DESCRIPTION
Creates an HTML report showing password quality for all user objects in Active Directory.
This comman utilizes DSInternals PowerShell module to get the data.
Then it uses PSWriteHTML to create nice looking report.

## EXAMPLES

### EXAMPLE 1
```powershell
PS > Show-PasswordQuality -FilePath $PSScriptRoot\Reporting\PasswordQuality.html -Online -WeakPasswords "Test1", "Test2", "Test3" -Verbose
```


### EXAMPLE 2
```powershell
PS > Show-PasswordQuality -FilePath "C:\Support\GitHub\TheDashboard\Ignore\Reports\CustomReports\PasswordQuality_$(Get-Date -f yyyy-MM-dd_HHmmss).html" -WeakPasswords "Test1", "Test2", "Test3" #-Verbose
```


## PARAMETERS

### -AddWorldMap
If specified, a world map will be added to the report.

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

### -DontShow
If specified, report will not be opened in a browser.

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

### -ExcludeDomains
Specifies one or more values for exclude domains.

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ExtendedForestInformation
Specifies one or more values for extended forest information.

```yaml
Type: IDictionary
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 3
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FilePath
Path to the file where report will be saved.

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

### -Forest
Specifies a value for forest.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: ForestName
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -GroupBy
List of properties to group by in the report.
This expands 'DuplicatePasswordGroups' to improve information about given group from existing properties

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 13
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeDomains
Specifies one or more values for include domains.

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: Domain, Domains
Possible values:

Required: False
Position: 2
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LogMaximum
Maximum number of files to keep in the log folder.

```yaml
Type: Int32
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 10
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LogPath
Specifies a value for log path.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: LogFile
Possible values:

Required: False
Position: 9
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LogShowTime
If specified, the log in console will show time on the left side.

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

### -LogTimeFormat
Format of the time in the log file.

Default is "yyyy-MM-dd HH:mm:ss".

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 11
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Online
If specified report will use CDN for JS and CSS files.
If not specified, it will merge all CSS and JS files into one HTML file.
This makes the file at least 3MB bigger, even if there is very small amount of data.
Keep in mind that this report can be created without internet access,
just that opening it in a browser with -Online switch will require internet access.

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

### -PassThru
If specified, the function will return PowerShell object with all relevant information.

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

### -Replacements
List of replacements to be used in the report.

```yaml
Type: IDictionary[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 12
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -RunPackagePath
Folder for run packages. The result is saved there as one package that TestimoX Service can import: accounts with
their password problems, and groups of accounts that share a password. Passwords, hashes, matched list entries
and paths to password lists are never saved. Use a folder of its own, not the one for notifications.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 14
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SeparateDuplicateGroups
If specified, report will show duplicate groups separately, one group per tab.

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

### -WeakPasswords
List of weak passwords that should be checked for.
Provide a list of common passwords that you want to check for, and that your users may have used.

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: KnownPasswords
Possible values:

Required: False
Position: 5
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WeakPasswordsFilePath
Path to a file that contains weak passwords, one password per line.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: KnownPasswordsFilePath
Possible values:

Required: False
Position: 6
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WeakPasswordsHashesFile
Path to a file that contains NT hashes of weak passwords, one hash in HEX format per line. For performance reasons, the -WeakPasswordHashesSortedFile parameter should be used instead.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: KnownPasswordsHashesFile
Possible values:

Required: False
Position: 7
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WeakPasswordsHashesSortedFile
Path to a file that contains NT hashes of weak passwords, one hash in HEX format per line. The hashes must be sorted alphabetically, because a binary search is performed. This parameter is typically used with a list of leaked password hashes from HaveIBeenPwned.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: KnownPasswordsHashesSortedFile
Possible values:

Required: False
Position: 8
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
