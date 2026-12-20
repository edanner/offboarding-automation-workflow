<#
.SYNOPSIS
    Run a complete M365/Entra user offboarding with an audit trail.

.DESCRIPTION
    Executes the standard zero-trust offboarding sequence for one user:
      1. Revoke all sign-in sessions / refresh tokens
      2. Disable account sign-in
      3. Remove user from all groups and Teams
      4. Remove all directly-assigned licenses (reclaim)
      5. Convert mailbox to Shared (keeps mail accessible without a license)
      6. Grant manager full-access delegation + optional forwarding
      7. Move account to the "Disabled Accounts" OU (if on-prem synced)
      8. Write a timestamped audit log (JSON) of every action taken

    Every destructive step supports -WhatIf. A confirmation prompt gates
    execution unless -Force is supplied.

    Requires: Microsoft.Graph (users, groups, directory)
              ExchangeOnlineManagement module (mailbox steps)
    Scopes:   User.ReadWrite.All, Group.ReadWrite.All,
              Directory.ReadWrite.All, Mail.Send (optional notification)

.PARAMETER UserPrincipalName
    User to offboard, e.g. jsmith@contoso.example

.PARAMETER ManagerUPN
    Manager receiving mailbox delegation/forwarding.

.PARAMETER DisabledOU
    On-prem OU DN for moved accounts (skipped if -CloudOnly).

.PARAMETER ForwardMail
    Also set SMTP forwarding to the manager.

.EXAMPLE
    .\Invoke-M365UserOffboarding.ps1 -UserPrincipalName jsmith@contoso.example `
        -ManagerUPN mgr@contoso.example -WhatIf
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory)]
    [string]$UserPrincipalName,

    [string]$ManagerUPN,
    [string]$DisabledOU,
    [switch]$ForwardMail,
    [switch]$CloudOnly,
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$audit = [ordered]@{
    user        = $UserPrincipalName
    startedUtc  = (Get-Date).ToUniversalTime().ToString('o')
    steps       = @()
}
function Step($name, [scriptblock]$action) {
    try {
        if ($PSCmdlet.ShouldProcess($UserPrincipalName, $name)) { & $action }
        $audit.steps += @{ step = $name; ok = $true }
        Write-Host "[+] $name"
    } catch {
        $audit.steps += @{ step = $name; ok = $false; error = $_.Exception.Message }
        Write-Warning "    $name failed: $($_.Exception.Message)"
    }
}

if (-not $Force -and -not $WhatIfPreference) {
    $c = Read-Host "Offboard $UserPrincipalName — revoke sessions, disable, strip licenses? (y/N)"
    if ($c -notmatch '^y') { Write-Host "Aborted."; return }
}

Connect-MgGraph -Scopes "User.ReadWrite.All","Group.ReadWrite.All","Directory.ReadWrite.All" -NoWelcome
$user = Get-MgUser -UserId $UserPrincipalName -Property Id,UserPrincipalName,AccountEnabled,AssignedLicenses
if (-not $user) { throw "User not found: $UserPrincipalName" }

# 1-2. Sessions + disable
Step "Revoke all sign-in sessions" { Revoke-MgUserSignInSession -UserId $user.Id | Out-Null }
Step "Disable account sign-in"     { Update-MgUser -UserId $user.Id -AccountEnabled:$false }

# 3. Groups
Step "Remove from all groups/teams" {
    $groups = Get-MgUserMemberOf -UserId $user.Id -All |
        Where-Object { $_.AdditionalProperties.'@odata.type' -eq '#microsoft.graph.group' }
    foreach ($g in $groups) {
        Remove-MgGroupMemberByRef -GroupId $g.Id -DirectoryObjectId $user.Id -ErrorAction Continue
    }
}

# 4. Licenses
Step "Reclaim all licenses" {
    $skus = @($user.AssignedLicenses | ForEach-Object SkuId)
    if ($skus.Count) {
        Update-MgUser -UserId $user.Id -AssignedLicenses @() -RemoveLicenses $skus `
            -AddLicenses @() | Out-Null
    }
}

# 5-6. Mailbox (Exchange Online)
Step "Convert mailbox to Shared + delegate to manager" {
    Import-Module ExchangeOnlineManagement
    Connect-ExchangeOnline -ShowBanner:$false
    Set-Mailbox -Identity $UserPrincipalName -Type Shared
    if ($ManagerUPN) {
        Add-MailboxPermission -Identity $UserPrincipalName -User $ManagerUPN `
            -AccessRights FullAccess -AutoMapping:$true
        if ($ForwardMail) {
            Set-Mailbox -Identity $UserPrincipalName `
                -ForwardingSmtpAddress $ManagerUPN -DeliverToMailboxAndForward $true
        }
    }
}

# 7. On-prem OU move (hybrid only)
if (-not $CloudOnly -and $DisabledOU) {
    Step "Move account to Disabled Accounts OU" {
        Get-ADUser -Filter "UserPrincipalName -eq '$UserPrincipalName'" |
            Move-ADObject -TargetPath $DisabledOU
    }
}

$audit.finishedUtc = (Get-Date).ToUniversalTime().ToString('o')
$logDir = ".\audit"; New-Item -ItemType Directory -Force -Path $logDir | Out-Null
$log = Join-Path $logDir ("offboard-{0}-{1}.json" -f `
    ($UserPrincipalName -replace '[^\w]','_'), (Get-Date -Format 'yyyyMMdd-HHmmss'))
$audit | ConvertTo-Json -Depth 6 | Set-Content $log -Encoding UTF8
Write-Host "Audit log: $log"
