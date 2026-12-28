---
external help file: PasswordSolution-help.xml
Module Name: PasswordSolution
online version: https://github.com/EvotecIT/PasswordSolution
schema: 2.0.0
---
# Find-PasswordQuality
## SYNOPSIS
Scan Active Directory forest for asses password quality of users

## SYNTAX
### __AllParameterSets
```powershell
Find-PasswordQuality [[-WeakPasswords] <string[]>] [[-WeakPasswordsFilePath] <string>] [[-WeakPasswordsHashesFile] <string>] [[-WeakPasswordsHashesSortedFile] <string>] [[-Forest] <string>] [[-ExcludeDomains] <string[]>] [[-IncludeDomains] <string[]>] [[-ExtendedForestInformation] <IDictionary>] [[-Replacements] <IDictionary[]>] [[-RunPackagePath] <string>] [-IncludeStatistics] [<CommonParameters>]
```

## DESCRIPTION
Scan Active Directory forest for asses password quality of users including weak passwords, duplicate groups and more.

## EXAMPLES

### EXAMPLE 1
```powershell
PS > Find-PasswordQuality -WeakPasswords "Test1", "Test2", "Test3"
```


### EXAMPLE 2
```powershell
PS > Find-PasswordQuality -WeakPasswords "Test1", "Test2", "Test3" -IncludeStatistics
```


### EXAMPLE 3
```powershell
PS > $Replacements = @(
    New-PasswordConfigurationReplacement -PropertyName 'Country' -Type eq -PropertyReplacementHash @{
        'PL'      = 'Poland'
        'DE'      = 'Germany'
        'AT'      = 'Austria'
        'IT'      = 'Italy'
        'Unknown' = 'Poland'
    } -OverwritePropertyName 'CountryCode'
)
```

$Users = Find-PasswordQuality -Replacements $Replacements
$Users | Format-Table

### EXAMPLE 4
```powershell
PS > Find-PasswordQuality -WeakPasswordsHashesSortedFile 'C:\Passwords\Hashes.txt' -RunPackagePath 'C:\RunPackages\PasswordQuality' | Out-Null
```

Saves the result as a run package, without an HTML report.

## PARAMETERS

### -ExcludeDomains
Exclude domain from search, by default whole forest is scanned

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 5
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ExtendedForestInformation
Ability to provide Forest Information from another command to speed up processing

```yaml
Type: IDictionary
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 7
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Forest
Target different Forest, by default current forest is used

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: ForestName
Possible values:

Required: False
Position: 4
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeDomains
Include only specific domains, by default whole forest is scanned

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: Domain, Domains
Possible values:

Required: False
Position: 6
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeStatistics
Include statistics in output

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
Ability to provide replacements for properties to be used in the output

```yaml
Type: IDictionary[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 8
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
Position: 9
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WeakPasswords
List of weak passwords to check against

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WeakPasswordsFilePath
Path to a file that contains weak passwords, one password per line.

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

### -WeakPasswordsHashesFile
Path to a file that contains NT hashes of weak passwords, one hash in HEX format per line. For performance reasons, the -WeakPasswordHashesSortedFile parameter should be used instead.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 2
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WeakPasswordsHashesSortedFile
Path to a file that contains NT hashes of weak passwords, one hash in HEX format per line. The hashes must be sorted alphabetically, because a binary search is performed. This parameter is typically used with a list of leaked password hashes from HaveIBeenPwned.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `None`

## RELATED LINKS

- None
