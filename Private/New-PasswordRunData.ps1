function New-PasswordRunData {
    <#
    .SYNOPSIS
    Creates the collection for facts that only a run package needs, so the normal output stays the same.
    #>
    [CmdletBinding()]
    param()
    @{
        # Object GUID by distinguished name, or Entra object ID by user principal name
        Identifiers          = @{}
        # Entra object ID of the manager by the user's principal name
        ManagerIdentifiers   = @{}
        Scopes               = [System.Collections.Generic.List[string]]::new()
        Gaps                 = [System.Collections.Generic.List[string]]::new()
        # Notifications
        RulesProcessed       = $false
        # Password quality
        PasswordsRead        = $false
        WeakPasswordsChecked = $false
        UnreadDomains        = [System.Collections.Generic.List[string]]::new()
        GroupSizes           = @{}
    }
}
