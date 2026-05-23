# M365 PowerShell Toolkit

A collection of production-grade PowerShell scripts for administering Microsoft 365 and Google Workspace environments.  
Built and maintained by a Unified Collaboration Engineer with 18 years of enterprise experience.

## Structure

| Folder | Scripts | Purpose |
|---|---|---|
| `Exchange/` | Get-MailboxDelegation, Enable-SmtpClientAuth | Mailbox permissions, SMTP auth management |
| `Security-Mail/` | Get-ETRWhitelist-ImpactAnalysis, Check-DMARC-NS | Mail security posture and ETR governance |
| `Teams/` | Get-TeamsAppsByUser | Teams app governance via Microsoft Graph |
| `Reporting/` | Get-MessageCenterUpdates | M365 Message Center digest with HTML report |

## Prerequisites

- PowerShell 5.1 or 7.x
- ExchangeOnlineManagement module: `Install-Module ExchangeOnlineManagement`
- Microsoft.Graph module: `Install-Module Microsoft.Graph`
- An active Exchange Online or M365 admin session where required

## Credential Handling

Scripts that require app-only Graph authentication read credentials from environment variables:

```powershell
$env:M365_TENANT_ID     = "<your-tenant-id>"
$env:M365_CLIENT_ID     = "<your-app-client-id>"
$env:M365_CLIENT_SECRET = "<your-app-client-secret>"
$env:SENDGRID_API_KEY   = "<your-sendgrid-key>"   # Reporting script only
```

**Never hardcode credentials in scripts.** Use Azure Key Vault, environment variables, or Managed Identity in production.

## Skills Demonstrated

- Exchange Online mailbox and permission management
- SMTP client authentication governance at scale
- ETR (Exchange Transport Rule) whitelist impact analysis
- Mail authentication (SPF/DKIM/DMARC) live DNS validation
- Microsoft Teams app governance via Graph API
- M365 Message Center monitoring with HTML reporting
- PowerShell + Microsoft Graph API automation
