<#
.SYNOPSIS
    Disables an Entra ID user account and revokes active sessions.
.DESCRIPTION
    Demonstrates account disablement and session revocation via Microsoft Graph.
    This is a portfolio demonstration script — validate in a lab before production use.
.PARAMETER UserPrincipalName
    UPN of the user to disable.
.EXAMPLE
    .\Disable-EntraUser.ps1 -UserPrincipalName "leaver@contoso.com"
#>
[CmdletBinding(SupportsShouldProcess=$true)]
param (
    [Parameter(Mandatory=$true)]
    [string]$UserPrincipalName
)

Import-Module Microsoft.Graph.Users

Connect-MgGraph -Scopes "User.ReadWrite.All"

$user = Get-MgUser -UserId $UserPrincipalName -ErrorAction SilentlyContinue
if (-not $user) {
    Write-Error "User not found: $UserPrincipalName"
    return
}

if ($PSCmdlet.ShouldProcess($UserPrincipalName, "Disable account and revoke sessions")) {
    Update-MgUser -UserId $user.Id -AccountEnabled:$false
    Revoke-MgUserSignInSession -UserId $user.Id
    Write-Host "Disabled and signed-out $UserPrincipalName" -ForegroundColor Green
}
