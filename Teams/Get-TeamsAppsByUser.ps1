<#
.SYNOPSIS
    Reports which specific Teams apps are installed across all enabled users in a tenant.

.DESCRIPTION
    Authenticates to Microsoft Graph using app-only (client credential) flow,
    retrieves all enabled users, and checks each user's installed Teams apps.
    Matches installed apps against a reference CSV of approved/monitored app IDs.
    Useful for third-party app governance, compliance auditing, and licence reviews.

.PARAMETER TenantId
    Azure AD Tenant ID. Defaults to $env:M365_TENANT_ID.

.PARAMETER ClientId
    App registration Client ID. Defaults to $env:M365_CLIENT_ID.
    Required Graph permissions: User.Read.All, TeamsAppInstallation.ReadForUser.All

.PARAMETER ClientSecret
    App registration Client Secret. Defaults to $env:M365_CLIENT_SECRET.

.PARAMETER AppListCsv
    Path to a CSV file containing approved/monitored App IDs to filter against.
    Must have a column named 'App ID'.

.PARAMETER OutputCsv
    Optional path to export results. If not specified, results are written to the console.

.EXAMPLE
    # Set env vars first, then run:
    $env:M365_TENANT_ID     = "your-tenant-id"
    $env:M365_CLIENT_ID     = "your-client-id"
    $env:M365_CLIENT_SECRET = "your-client-secret"
    .\Get-TeamsAppsByUser.ps1 -AppListCsv ".\ApprovedApps.csv" -OutputCsv ".\InstalledApps.csv"

.NOTES
    Requires: Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Teams modules.
    Install: Install-Module Microsoft.Graph -Scope CurrentUser
#>

[CmdletBinding()]
param(
    [string]$TenantId     = $env:M365_TENANT_ID,
    [string]$ClientId     = $env:M365_CLIENT_ID,
    [string]$ClientSecret = $env:M365_CLIENT_SECRET,

    [Parameter(Mandatory = $true)]
    [string]$AppListCsv,

    [string]$OutputCsv
)

# Validate required parameters
if (-not $TenantId -or -not $ClientId -or -not $ClientSecret) {
    throw "TenantId, ClientId, and ClientSecret are required. " +
          "Set `$env:M365_TENANT_ID, `$env:M365_CLIENT_ID, and `$env:M365_CLIENT_SECRET."
}

if (-not (Test-Path $AppListCsv)) {
    throw "AppListCsv not found: $AppListCsv"
}

Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
Import-Module Microsoft.Graph.Users         -ErrorAction Stop
Import-Module Microsoft.Graph.Teams         -ErrorAction Stop

# Authenticate using app-only (Client Credential) flow
$secureSecret = ConvertTo-SecureString -String $ClientSecret -AsPlainText -Force
Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -ClientSecret $secureSecret

# Load the reference app IDs from CSV
$targetAppIds = Import-Csv -Path $AppListCsv | Select-Object -ExpandProperty 'App ID'
Write-Host "Loaded $($targetAppIds.Count) app ID(s) from CSV to match against." -ForegroundColor Cyan

# Retrieve all enabled users (SDK handles pagination automatically)
Write-Host "Fetching all enabled users..." -ForegroundColor Cyan
$users = Get-MgUser -Filter "accountEnabled eq true" -Select "Id,UserPrincipalName" -All
Write-Host "Found $($users.Count) enabled user(s)." -ForegroundColor Cyan

$allResults = @()

foreach ($user in $users) {
    Write-Host "  Checking: $($user.UserPrincipalName)" -ForegroundColor Gray

    try {
        $apps = Get-MgUserTeamworkInstalledApp -UserId $user.Id -ExpandProperty "teamsApp" -All

        foreach ($app in $apps) {
            if ($targetAppIds -contains $app.TeamsApp.Id) {
                $allResults += [PSCustomObject]@{
                    UserPrincipalName = $user.UserPrincipalName
                    AppId             = $app.TeamsApp.Id
                    AppName           = $app.TeamsApp.DisplayName
                }
            }
        }
    }
    catch {
        Write-Warning "  Failed for $($user.UserPrincipalName): $_"
    }
}

Write-Host "`nDone. $($allResults.Count) match(es) found across $($users.Count) user(s)." -ForegroundColor Green

if ($allResults.Count -gt 0) {
    $allResults | Format-Table -AutoSize

    if ($OutputCsv) {
        $allResults | Export-Csv -Path $OutputCsv -NoTypeInformation -Encoding UTF8
        Write-Host "Results exported to: $OutputCsv" -ForegroundColor Green
    }
} else {
    Write-Host "No matching apps found for the provided app IDs." -ForegroundColor Yellow
}

Disconnect-MgGraph | Out-Null
