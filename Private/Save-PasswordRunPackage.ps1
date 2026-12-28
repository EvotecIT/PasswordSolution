function Save-PasswordRunPackage {
    <#
    .SYNOPSIS
    Writes a run package. A failure is reported and never stops the caller, because the emails are already sent.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string] $Path,
        [Parameter(Mandatory)][ValidateSet('passwordsolution-notifications', 'passwordsolution-quality')][string] $ProviderId,
        # Returns the arguments for Export-RunPackage. It runs here, so its errors are reported here too.
        [Parameter(Mandatory)][scriptblock] $Package
    )
    try {
        if (-not (Get-Command -Name 'Export-RunPackage' -ErrorAction SilentlyContinue)) {
            throw 'The package writer is missing from PasswordSolution. Reinstall PasswordSolution before the next run.'
        }
        $Content = & $Package
        $Version = $MyInvocation.MyCommand.Module.Version
        if ($Version) {
            $Content['ProductVersion'] = "$Version"
        }
        if ($Content['State'] -ne 'Completed') {
            $Content['Figure'] = @()
            $Content['Finding'] = @()
            $Content['History'] = @()
            $Content['Dataset'] = @()
        }
        $Result = Export-RunPackage -Path $Path -ProviderId $ProviderId @Content -ErrorAction Stop
        Write-Color -Text '[i]', ' Run package saved to ', $Result.Path -Color Yellow, White, Green
    } catch {
        Write-Color -Text '[e]', ' Run package was not saved to ', $Path, '. Error: ', $_.Exception.Message -Color Yellow, White, Yellow, White, Red
        Write-Warning -Message "Run package was not saved to $Path. Notifications are not affected and must not be sent again. Error: $($_.Exception.Message)" -WarningAction Continue
    }
}
