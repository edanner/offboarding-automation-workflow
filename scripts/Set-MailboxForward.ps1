<#
.SYNOPSIS
    Configures a mailbox auto-reply and/or forward for an offboarded user.
.DESCRIPTION
    Demonstrates Exchange Online mailbox settings via Microsoft Graph.
    This is a portfolio demonstration script — validate in a lab before production use.
.PARAMETER UserPrincipalName
    UPN of the offboarded user.
.PARAMETER ForwardTo
    Address to forward messages to.
.PARAMETER AutoReplyMessage
    Out-of-office message.
.PARAMETER StartTime
    Start time for the auto-reply.
.PARAMETER EndTime
    End time for the auto-reply.
.EXAMPLE
    .\Set-MailboxForward.ps1 -UserPrincipalName "leaver@contoso.com" -ForwardTo "manager@contoso.com" -AutoReplyMessage "This mailbox is no longer monitored."
#>
[CmdletBinding(SupportsShouldProcess=$true)]
param (
    [Parameter(Mandatory=$true)]
    [string]$UserPrincipalName,

    [Parameter(Mandatory=$true)]
    [string]$ForwardTo,

    [string]$AutoReplyMessage = "This colleague is no longer with the company. Please contact $ForwardTo.",

    [datetime]$StartTime = (Get-Date),

    [datetime]$EndTime = (Get-Date).AddDays(30)
)

Import-Module Microsoft.Graph.Users
Import-Module Microsoft.Graph.Users.Actions

Connect-MgGraph -Scopes "MailboxSettings.ReadWrite"

$autoReplySettings = @{
    Status            = "Scheduled"
    ScheduledStartDateTime = @{
        DateTime = $StartTime.ToString("o")
        TimeZone = "UTC"
    }
    ScheduledEndDateTime = @{
        DateTime = $EndTime.ToString("o")
        TimeZone = "UTC"
    }
    ExternalAudience  = "All"
    InternalReplyMessage = $AutoReplyMessage
    ExternalReplyMessage = $AutoReplyMessage
}

if ($PSCmdlet.ShouldProcess($UserPrincipalName, "Set mailbox forward and auto-reply")) {
    Update-MgUserMailboxSetting -UserId $UserPrincipalName -AutomaticRepliesSetting $autoReplySettings
    Write-Host "Configured auto-reply for $UserPrincipalName" -ForegroundColor Green

    # Note: mailbox forwarding may require Exchange Online PowerShell in many tenants.
    Write-Warning "Mailbox forward to $ForwardTo must be applied via Exchange Online if the Graph API forwarding rule is not enabled."
}
