<#
.SYNOPSIS
    Standardize new-hire provisioning: groups, license, manager, verification.

.DESCRIPTION
    Applies a department-template provisioning pass to an existing Entra user:
      - Assigns the license SKU for their template (e.g. E3 vs F3)
      - Adds the template's group memberships (idempotent — skips existing)
      - Sets the manager attribute if provided
      - Prints a verification block the tech pastes into the ticket
        (UPN, license, groups applied, mailbox expected, manager)

    Template input is CSV:
        Template,SkuPartNumber,Groups
        StoreFTE,ENTERPRISEPACK,"Store-All;Store-POS;Retail-Hub"
        CorpFTE,ENTERPRISEPACK,"Corp-All;VPN-Users"

    Requires: Microsoft.Graph
    Scopes:   User.ReadWrite.All, Group.ReadWrite.All, Organization.Read.All

.PARAMETER UserPrincipalName
    User to provision.

.PARAMETER Template
    Row name in the template CSV.

.PARAMETER TemplateCsv
    Path to the template CSV.

.PARAMETER ManagerUPN
    Optional manager UPN to stamp on the account.

.EXAMPLE
    .\New-StandardUserProvisioning.ps1 -UserPrincipalName new.hire@contoso.example `
        -Template StoreFTE -TemplateCsv .\templates.csv -ManagerUPN boss@contoso.example
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$UserPrincipalName,
    [Parameter(Mandatory)][string]$Template,
    [Parameter(Mandatory)][string]$TemplateCsv,
    [string]$ManagerUPN
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Connect-MgGraph -Scopes "User.ReadWrite.All","Group.ReadWrite.All","Organization.Read.All" -NoWelcome

$tpl = Import-Csv $TemplateCsv | Where-Object Template -eq $Template | Select-Object -First 1
if (-not $tpl) { throw "Template '$Template' not found in $TemplateCsv" }

$user = Get-MgUser -UserId $UserPrincipalName -Property Id,AssignedLicenses,MemberOf
$sku = Get-MgSubscribedSku -All | Where-Object SkuPartNumber -eq $tpl.SkuPartNumber
if (-not $sku) { throw "SKU '$($tpl.SkuPartNumber)' not found on tenant" }

# --- License ------------------------------------------------------------------
$hasSku = $user.AssignedLicenses.SkuId -contains $sku.SkuId
if (-not $hasSku -and $PSCmdlet.ShouldProcess($UserPrincipalName, "Assign license $($tpl.SkuPartNumber)")) {
    Update-MgUser -UserId $user.Id -AddLicenses @(@{SkuId = $sku.SkuId}) `
        -RemoveLicenses @() | Out-Null
    Write-Host "[+] license $($tpl.SkuPartNumber) assigned"
} elseif ($hasSku) { Write-Host "[=] license already present" }

# --- Groups -------------------------------------------------------------------
$applied = @()
foreach ($gName in ($tpl.Groups -split ';' | Where-Object { $_ })) {
    $g = Get-MgGroup -Filter "displayName eq '$gName'" | Select-Object -First 1
    if (-not $g) { Write-Warning "group not found: $gName"; continue }
    $member = Get-MgGroupMember -GroupId $g.Id -All | Where-Object Id -eq $user.Id
    if ($member) { Write-Host "[=] already in $gName"; continue }
    if ($PSCmdlet.ShouldProcess($UserPrincipalName, "Add to group $gName")) {
        New-MgGroupMemberByRef -GroupId $g.Id `
            -BodyParameter @{ "@odata.id" = "https://graph.microsoft.com/v1.0/directoryObjects/$($user.Id)" } | Out-Null
        $applied += $gName
        Write-Host "[+] added to $gName"
    }
}

# --- Manager ------------------------------------------------------------------
if ($ManagerUPN -and $PSCmdlet.ShouldProcess($UserPrincipalName, "Set manager $ManagerUPN")) {
    $mgr = Get-MgUser -UserId $ManagerUPN -Property Id
    Set-MgUserManagerByRef -UserId $user.Id `
        -BodyParameter @{ "@odata.id" = "https://graph.microsoft.com/v1.0/users/$($mgr.Id)" }
    Write-Host "[+] manager set to $ManagerUPN"
}

# --- Verification block -------------------------------------------------------
@"
===== PROVISIONING VERIFICATION =====
User     : $UserPrincipalName
Template : $Template
License  : $($tpl.SkuPartNumber)
Groups   : $($applied -join ', ')
Manager  : $ManagerUPN
Verify   : mailbox provisions within ~15 min of license assignment
"@
