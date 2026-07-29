<#
.SYNOPSIS
    Removes all Microsoft 365 / Entra ID licenses from a user.
.DESCRIPTION
    Demonstrates license removal via Microsoft Graph PowerShell SDK.
    This is a portfolio demonstration script — validate in a lab before production use.
.PARAMETER UserPrincipalName
    UPN of the user.
.EXAMPLE
    .\Remove-UserLicenses.ps1 -UserPrincipalName "leaver@contoso.com"
#>
[CmdletBinding(SupportsShouldProcess=$true)]
param (
    [Parameter(Mandatory=$true)]
    [string]$UserPrincipalName
)

Import-Module Microsoft.Graph.Users

Connect-MgGraph -Scopes "User.ReadWrite.All", "Organization.Read.All"

$user = Get-MgUser -UserId $UserPrincipalName -ErrorAction SilentlyContinue
if (-not $user) {
    Write-Error "User not found: $UserPrincipalName"
    return
}

$licenses = Get-MgUserLicenseDetail -UserId $user.Id
if (-not $licenses) {
    Write-Host "No licenses assigned to $UserPrincipalName" -ForegroundColor Yellow
    return
}

$removeIds = $licenses | Select-Object -ExpandProperty SkuId

if ($PSCmdlet.ShouldProcess($UserPrincipalName, "Remove all licenses")) {
    Set-MgUserLicense -UserId $user.Id -AddLicenses @() -RemoveLicenses $removeIds
    Write-Host "Removed all licenses from $UserPrincipalName" -ForegroundColor Green
}
