<#
.SYNOPSIS
    Enables SMTP client authentication for all members of a mail-enabled security group.

.DESCRIPTION
    Iterates through all members of a specified distribution/security group and enables
    SmtpClientAuthenticationDisabled = $false on each CASMailbox where it is currently
    disabled or unset (inheriting tenant default).

    Use case: legacy applications or devices that require SMTP AUTH and are grouped
    for governance purposes. Pair with a Conditional Access policy to restrict SMTP AUTH
    to specific IPs or devices.

.PARAMETER GroupName
    Identity of the mail-enabled security group or distribution group.

.EXAMPLE
    Connect-ExchangeOnline -UserPrincipalName admin@contoso.com
    .\Enable-SmtpClientAuth.ps1 -GroupName "SMTP-Auth-Allowed-Devices"

.NOTES
    Requires: ExchangeOnlineManagement module, Exchange Admin role.
    Microsoft recommendation: Disable SMTP AUTH tenant-wide and enable only per-mailbox
    where strictly required. Reference: https://aka.ms/smtp-auth-exo
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory = $true)]
    [string]$GroupName
)

Write-Host "Fetching members of group: $GroupName" -ForegroundColor Cyan

$members = Get-DistributionGroupMember -Identity $GroupName

if (-not $members) {
    Write-Warning "No members found in group '$GroupName'. Verify the group exists and has members."
    exit
}

$updated = 0
$skipped = 0

foreach ($member in $members) {
    $upn = $member.PrimarySmtpAddress

    try {
        $casMailbox = Get-CASMailbox -Identity $upn -ErrorAction Stop

        if ($casMailbox.SmtpClientAuthenticationDisabled -ne $false) {
            if ($PSCmdlet.ShouldProcess($upn, "Enable SMTP Client Authentication")) {
                Set-CASMailbox -Identity $upn -SmtpClientAuthenticationDisabled:$false -ErrorAction Stop
                Write-Host "  ✅ Updated: $upn" -ForegroundColor Green
                $updated++
            }
        } else {
            Write-Host "  — No change needed: $upn" -ForegroundColor Gray
            $skipped++
        }
    }
    catch {
        Write-Warning "  ❌ Failed for $upn : $($_.Exception.Message)"
    }
}

Write-Host "`nDone. Updated: $updated | Already enabled / skipped: $skipped" -ForegroundColor Cyan
