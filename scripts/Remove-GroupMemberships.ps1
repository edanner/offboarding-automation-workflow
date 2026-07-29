<#
.SYNOPSIS
    Removes a user from all non-mandatory Entra ID groups.
.DESCRIPTION
    Demonstrates group membership cleanup using Microsoft Graph.
    This is a portfolio demonstration script — validate in a lab before production use.
.PARAMETER UserPrincipalName
    UPN of the user.
.PARAMETER ExcludedGroups
    Group names to skip (e.g., dynamic or mandatory groups).
.EXAMPLE
    .\Remove-GroupMemberships.ps1 -UserPrincipalName "leaver@contoso.com" -ExcludedGroups @("Domain Users")
#>
[CmdletBinding(SupportsShouldProcess=$true)]
param (
    [Parameter(Mandatory=$true)]
    [string]$UserPrincipalName,

    [string[]]$ExcludedGroups = @("Domain Users")
)

Import-Module Microsoft.Graph.Users
Import-Module Microsoft.Graph.Groups

Connect-MgGraph -Scopes "User.ReadWrite.All", "Group.ReadWrite.All"

$user = Get-MgUser -UserId $UserPrincipalName -ErrorAction SilentlyContinue
if (-not $user) {
    Write-Error "User not found: $UserPrincipalName"
    return
}

$memberships = Get-MgUserMemberOf -UserId $user.Id | Where-Object { $_.OdataType -eq "#microsoft.graph.group" }

foreach ($group in $memberships) {
    if ($group.DisplayName -in $ExcludedGroups) {
        Write-Host "Skipping excluded group: $($group.DisplayName)" -ForegroundColor Yellow
        continue
    }

    if ($PSCmdlet.ShouldProcess("$UserPrincipalName -> $($group.DisplayName)", "Remove group membership")) {
        Remove-MgGroupMemberByRef -GroupId $group.Id -DirectoryObjectId $user.Id
        Write-Host "Removed from $($group.DisplayName)" -ForegroundColor Green
    }
}
