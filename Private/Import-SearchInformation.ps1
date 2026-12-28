function Import-SearchInformation {
    [CmdletBinding()]
    param(
        [string] $SearchPath,
        [System.Collections.IDictionary] $RunData
    )
    if ($SearchPath) {
        if (Test-Path -LiteralPath $SearchPath) {
            try {
                Write-Color -Text "[i]", " Loading file ", $SearchPath -Color White, Yellow, White, Yellow, White, Yellow, White
                $SummarySearch = Import-Clixml -LiteralPath $SearchPath -ErrorAction Stop
            } catch {
                Write-Color -Text "[e]", " Couldn't load the file $SearchPath", ". Skipping...", $_.Exception.Message -Color White, Yellow, White, Yellow, White, Yellow, White
                # The run saves its results to the same path, so the unreadable file is kept under another name
                $UnreadablePath = "$SearchPath.unreadable-$(Get-Date -Format 'yyyyMMddHHmmss')"
                try {
                    Copy-Item -LiteralPath $SearchPath -Destination $UnreadablePath -ErrorAction Stop
                    Write-Color -Text "[w]", " The unreadable history is kept as ", $UnreadablePath -Color DarkYellow, White, Yellow
                } catch {
                    Write-Color -Text "[w]", " The unreadable history could not be copied to ", $UnreadablePath, ". Error: ", $_.Exception.Message -Color DarkYellow, White, Yellow, White, Red
                }
                if ($RunData) {
                    $RunData.Gaps.Add('The saved notification history could not be read, so older notifications are missing.')
                }
            }
        }
    }
    if (-not $SummarySearch) {
        $SummarySearch = [ordered] @{
            EmailSent        = [ordered] @{}
            EmailManagers    = [ordered] @{}
            EmailEscalations = [ordered] @{}
        }
    }
    $SummarySearch

}