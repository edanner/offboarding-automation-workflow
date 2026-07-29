# Offboarding Automation Workflow

End-to-end user offboarding automation using PowerShell and Microsoft Graph.

## What this repo demonstrates

- A documented, step-by-step offboarding workflow
- Microsoft Graph PowerShell SDK usage for account disablement, license removal, and group cleanup
- Script modularity and safety checks
- A practical checklist for IT operations

## Repository structure

```
offboarding-automation-workflow/
├── README.md
└── scripts/
    ├── Disable-EntraUser.ps1
    ├── Remove-UserLicenses.ps1
    ├── Remove-GroupMemberships.ps1
    └── Set-MailboxForward.ps1
```

## Workflow

1. **Disable the user account** — block sign-in and revoke existing sessions.
2. **Remove licenses** — reclaim assigned Microsoft 365 / Entra ID licenses.
3. **Clean up group memberships** — remove the user from security and distribution groups.
4. **Configure mail handling** — set an auto-forward or auto-reply as directed by the manager.
5. **Document the action** — export an offboarding log for audit purposes.

## Prerequisites

- PowerShell 7.x or Windows PowerShell 5.1
- Microsoft.Graph modules
- Permissions: `User.ReadWrite.All`, `Group.ReadWrite.All`, `Organization.Read.All`, `Mail.Send` (for auto-reply / forward as applicable)

## Quick start

```powershell
Connect-MgGraph -Scopes "User.ReadWrite.All","Group.ReadWrite.All"
.\scripts\Disable-EntraUser.ps1 -UserPrincipalName leaver@contoso.com
.\scripts\Remove-UserLicenses.ps1 -UserPrincipalName leaver@contoso.com
.\scripts\Remove-GroupMemberships.ps1 -UserPrincipalName leaver@contoso.com
.\scripts\Set-MailboxForward.ps1 -UserPrincipalName leaver@contoso.com -ForwardTo manager@contoso.com
```

## Offboarding checklist

- [ ] Manager approval and termination date confirmed
- [ ] Shared mailbox / data ownership transfer identified
- [ ] Account disabled and sessions revoked
- [ ] Licenses reclaimed
- [ ] Security group and distribution list memberships removed
- [ ] Mail auto-reply or forward configured
- [ ] Archive / retention policy applied
- [ ] Offboarding log saved for audit

## Scripts

| Script | Purpose |
|--------|---------|
| `Disable-EntraUser.ps1` | Blocks sign-in and revokes active sessions. |
| `Remove-UserLicenses.ps1` | Removes all assigned license SKUs. |
| `Remove-GroupMemberships.ps1` | Removes the user from all non-mandatory groups. |
| `Set-MailboxForward.ps1` | Sets a mailbox forward or auto-reply message. |

## Notes

These scripts are demonstrations. Confirm your tenant's offboarding policy, legal hold requirements, and retention rules before automating user deprovisioning.

---

*Built for practical IT operations and project delivery demonstration.*
