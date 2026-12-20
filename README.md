# Offboarding Automation Workflow

Zero-trust user offboarding + standardized onboarding for M365/Entra
environments — the two workflows that burn the most service-desk time and cause
the most audit findings when they're done ad-hoc.

## Scripts

| Script | What it does |
|---|---|
| `Invoke-M365UserOffboarding.ps1` | Full offboarding runbook: revoke all sessions → disable sign-in → strip all groups/Teams → reclaim licenses → convert mailbox to Shared → delegate mailbox access to manager (+ optional forwarding) → move to Disabled OU (hybrid) → write a timestamped JSON audit trail. `-WhatIf` safe, confirmation-gated. |
| `New-StandardUserProvisioning.ps1` | Template-driven onboarding: assigns the right license SKU per role template, applies the template's group memberships idempotently, stamps the manager, and prints a ticket-ready verification block. |

## Why it matters

The offboarding sequence is ordered deliberately — **sessions are revoked
before anything else** so an active token can't outlive the disable, and the
mailbox converts to *Shared* so mail stays accessible **without burning a
license**. Every run produces an audit log for HR/security review.

## Requirements

- `Microsoft.Graph` PowerShell SDK (`User.ReadWrite.All`, `Group.ReadWrite.All`,
  `Directory.ReadWrite.All`, `Organization.Read.All`)
- `ExchangeOnlineManagement` module (mailbox steps only)
- On-prem AD module for the OU move (hybrid environments; skip with `-CloudOnly`)
- No stored credentials — interactive delegated sign-in throughout.
