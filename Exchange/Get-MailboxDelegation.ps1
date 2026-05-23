<#
.SYNOPSIS
    Retrieves all delegate permissions for a specified Exchange Online mailbox.

.DESCRIPTION
    Checks and reports Full Access, Send As, and Send on Behalf permissions
    for a given mailbox. Exports results to a timestamped CSV file.
    System accounts (NT AUTHORITY\SELF, SIDs) are automatically filtered out.

.PARAMETER UserPrincipalName
    UPN of the mailbox to inspect.

.EXAMPLE
    # Connect first, then run:
    Connect-ExchangeOnline -UserPrincipalName admin@contoso.com
    .\Get-MailboxDelegation.ps1 -UserPrincipalName user@contoso.com

.NOTES
    Requires: ExchangeOnlineManagement module, Exchange Admin or Recipient Management role.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$UserPrincipalName = "user@contoso.com"
)

$sanitizedUser = $UserPrincipalName -replace '[^a-zA-Z0-9-]', '_'
$outputCsvPath = "C:\Temp\DelegatePermissions_$($sanitizedUser)_$(Get-Date -Format 'yyyyMMdd-HHmmss').csv"

$allPermissions = @()

Write-Host "Checking delegate permissions for: $UserPrincipalName" -ForegroundColor Cyan
Write-Host "Ensure you are connected to Exchange Online before running this script."

function Get-DelegateInfo {
    param(
        [string]$DelegateIdentity,
        [string]$AccessRight
    )
    try {
        $delegateRecipient = Get-Recipient -Identity $DelegateIdentity -ErrorAction Stop
        return [PSCustomObject]@{
            Mailbox      = $UserPrincipalName
            Delegate     = $delegateRecipient.PrimarySmtpAddress
            DelegateType = $delegateRecipient.RecipientTypeDetails
            Permission   = $AccessRight
        }
    }
    catch {
        Write-Warning "Could not resolve delegate '$DelegateIdentity' for permission '$AccessRight'."
        return $null
    }
}

try {
    $mailbox = Get-Mailbox -Identity $UserPrincipalName -ErrorAction Stop

    # Full Access
    Write-Host "Checking Full Access permissions..."
    $fullAccessPermissions = Get-MailboxPermission -Identity $mailbox.Identity | Where-Object {
        $_.IsInherited -eq $false -and $_.User -notlike 'NT AUTHORITY\SELF'
    }
    foreach ($permission in $fullAccessPermissions) {
        $allPermissions += Get-DelegateInfo -DelegateIdentity $permission.User.ToString() -AccessRight "FullAccess"
    }

    # Send As
    Write-Host "Checking Send As permissions..."
    $sendAsPermissions = Get-RecipientPermission -Identity $mailbox.Identity | Where-Object {
        $_.Trustee -ne 'NT AUTHORITY\SELF' -and $_.Trustee -notlike 'S-1-5-21-*'
    }
    foreach ($permission in $sendAsPermissions) {
        $allPermissions += Get-DelegateInfo -DelegateIdentity $permission.Trustee -AccessRight "SendAs"
    }

    # Send on Behalf
    Write-Host "Checking Send on Behalf of permissions..."
    $sendOnBehalfPermissions = (Get-Mailbox -Identity $mailbox.Identity).GrantSendOnBehalfTo
    foreach ($delegate in $sendOnBehalfPermissions) {
        $allPermissions += Get-DelegateInfo -DelegateIdentity $delegate -AccessRight "SendOnBehalf"
    }

    if ($allPermissions.Count -gt 0) {
        Write-Host "`n✅ Found $($allPermissions.Count) delegate permission(s) for '$UserPrincipalName'." -ForegroundColor Green
        $allPermissions | Export-Csv -Path $outputCsvPath -NoTypeInformation -Encoding UTF8
        Write-Host "Results exported to: $outputCsvPath" -ForegroundColor Green
        $allPermissions | Format-Table -AutoSize
    } else {
        Write-Host "`nℹ️ No delegate permissions found for '$UserPrincipalName'." -ForegroundColor Yellow
    }
}
catch {
    Write-Error "❌ Error: $($_.Exception.Message)"
    Write-Error "Verify the user '$UserPrincipalName' exists and you have sufficient permissions."
}
