###############################################################################
# Script  : Get-MessageCenterUpdates.ps1
# Purpose : Retrieve Microsoft 365 Message Center posts for Exchange Online
#           and Microsoft Defender XDR, filtered by Admin Impact, User Impact,
#           and Retirement categories. Exports results to CSV and an interactive
#           HTML report, and optionally sends a summary email via SendGrid.
# Requires: Microsoft.Graph PowerShell module (or Managed Identity token)
#           App permissions: ServiceMessage.Read.All
#           SendGrid API key with Mail Send permission
###############################################################################

#region --- Parameters ---
param(
    # Credentials — read from environment variables by default (never hardcode in source control)
    [string]$TenantId      = $env:M365_TENANT_ID,
    [string]$ClientId      = $env:M365_CLIENT_ID,
    [string]$ClientSecret  = $env:M365_CLIENT_SECRET,

    [string]$OutputCsv     = "C:\Temp\MessageCenter-Updates.csv",
    [string]$OutputHtml    = "C:\Temp\MessageCenter-Report.html",

    [switch]$OpenReport,                           # Auto-open HTML report after generation

    [switch]$SendEmail,
    [string]$EmailSender    = "m365alerts@contoso.com",
    [string]$EmailRecipient = "admin@contoso.com",
    [string[]]$EmailCc,                            # Optional CC recipients

    # SendGrid API key — read from env var by default
    [string]$SendGridApiKey = $env:SENDGRID_API_KEY,

    [switch]$UseManagedIdentity                    # Use Managed Identity instead of client secret
)
#endregion

#region --- Services and Tags to Filter ---
$TargetServices = @(
    "Exchange Online",
    "Microsoft Defender XDR",
    "Microsoft Defender for Office 365"
)

$TargetTags = @(
    "Admin impact",
    "User impact",
    "Retirement"
)
#endregion

#region --- Authentication ---
function Get-GraphAccessToken {
    param(
        [string]$TenantId,
        [string]$ClientId,
        [string]$ClientSecret,
        [switch]$UseManagedIdentity
    )

    if ($UseManagedIdentity) {
        Write-Host "Authenticating via Managed Identity..." -ForegroundColor Cyan
        # Managed Identity token endpoint (Azure Automation / Azure VM)
        $tokenUri = "http://169.254.169.254/metadata/identity/oauth2/token?api-version=2018-02-01&resource=https://graph.microsoft.com"
        $response = Invoke-RestMethod -Uri $tokenUri -Headers @{ Metadata = "true" } -Method Get
        return $response.access_token
    }
    else {
        Write-Host "Authenticating via Client Credentials..." -ForegroundColor Cyan
        $body = @{
            grant_type    = "client_credentials"
            scope         = "https://graph.microsoft.com/.default"
            client_id     = $ClientId
            client_secret = $ClientSecret
        }
        $tokenResponse = Invoke-RestMethod `
            -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" `
            -Method POST `
            -Body $body `
            -ContentType "application/x-www-form-urlencoded"
        return $tokenResponse.access_token
    }
}
#endregion

#region --- Graph Call with Pagination ---
function Invoke-MSGraphCall {
    param(
        [string]$Uri,
        [string]$AccessToken
    )

    $headers = @{ Authorization = "Bearer $AccessToken" }
    $results = @()

    do {
        $response = Invoke-RestMethod -Uri $Uri -Headers $headers -Method GET
        $results += $response.value
        $Uri = $response.'@odata.nextLink'
    } while ($Uri)

    return $results
}
#endregion

#region --- Main Logic ---

# Validate required credentials (unless Managed Identity is used)
if (-not $UseManagedIdentity -and (-not $TenantId -or -not $ClientId -or -not $ClientSecret)) {
    throw "TenantId, ClientId, and ClientSecret are required. " +
          "Set `$env:M365_TENANT_ID, `$env:M365_CLIENT_ID, and `$env:M365_CLIENT_SECRET, " +
          "or use -UseManagedIdentity for Azure-hosted execution."
}

# Authenticate
$token = if ($UseManagedIdentity) {
    Get-GraphAccessToken -UseManagedIdentity
} else {
    Get-GraphAccessToken -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret
}

# Use server-side $filter so Graph returns ONLY Exchange Online + Microsoft Defender XDR
# posts across all pages — avoids missing posts beyond the first 100
Write-Host "Fetching Message Center posts from Microsoft Graph..." -ForegroundColor Cyan

$filterQuery = "services/any(s: s eq 'Exchange Online') or services/any(s: s eq 'Microsoft Defender XDR')"
$graphUri = "https://graph.microsoft.com/v1.0/admin/serviceAnnouncement/messages" +
            "?`$select=id,title,services,tags,startDateTime,endDateTime,actionRequiredByDateTime,body" +
            "&`$filter=" + [Uri]::EscapeDataString($filterQuery) +
            "&`$top=100"

$filtered = Invoke-MSGraphCall -Uri $graphUri -AccessToken $token

Write-Host "Total posts retrieved (Exchange Online + Defender XDR): $($filtered.Count)" -ForegroundColor Yellow

# Build output objects
$output = $filtered | ForEach-Object {
    $bodyText = $_.body.content -replace '<[^>]+>', '' -replace '&nbsp;', ' ' -replace '\s{2,}', ' '

    [PSCustomObject]@{
        ID                   = $_.id
        Title                = $_.title
        Services             = ($_.services -join '; ')
        RawTags              = [string[]]$_.tags          # full tag array for badge rendering
        Tags                 = ($_.tags -join '; ')       # semicolon string for CSV/filter
        StartDate            = $_.startDateTime
        EndDate              = $_.endDateTime
        ActionRequiredBy     = $_.actionRequiredByDateTime
        BodySummary          = $bodyText.Substring(0, [Math]::Min(500, $bodyText.Length))
        MessageCenterLink    = "https://admin.cloud.microsoft/#/MessageCenter/Messages/$($_.id)"
    }
}

# Sort: Retirements first, then by ActionRequiredBy date
$output = $output | Sort-Object -Property @(
    @{ Expression = { $_.Tags -match "Retirement" }; Descending = $true },
    @{ Expression = { $_.ActionRequiredBy }; Ascending = $true }
)

# Display summary to console
Write-Host "`n--- Exchange Online & Defender XDR: Admin/User Impact & Retirements ---" -ForegroundColor Magenta
$output | Format-Table ID, Title, Tags, ActionRequiredBy -AutoSize -Wrap

# Export to CSV
$output | Export-Csv -Path $OutputCsv -NoTypeInformation -Encoding UTF8
Write-Host "`nExported to: $OutputCsv" -ForegroundColor Green

#endregion

#region --- HTML Report Generation ---

function Get-TagBadge {
    param([string[]]$TagList)
    $badgeMap = @{
        'Retirement'      = 'badge-retirement'
        'Admin impact'    = 'badge-admin'
        'User impact'     = 'badge-user'
        'Updated message' = 'badge-updated'
        'New feature'     = 'badge-feature'
        'Feature update'  = 'badge-feature'
        'Breaking change' = 'badge-breaking'
        'Major change'    = 'badge-breaking'
        'Stay informed'   = 'badge-info'
        'Plan for change' = 'badge-plan'
    }
    $badges = foreach ($tag in $TagList) {
        $cls = if ($badgeMap.ContainsKey($tag)) { $badgeMap[$tag] } else { 'badge-neutral' }
        "<span class='badge $cls'>$tag</span>"
    }
    return $badges -join ' '
}

function Get-ServiceIcon {
    param([string]$Services)
    if ($Services -match "Defender") { return "🛡️" }
    if ($Services -match "Exchange") { return "📧" }
    return "☁️"
}

# Summary counters
$retirementCount  = ($output | Where-Object { $_.Tags -match "Retirement" }).Count
$adminImpactCount = ($output | Where-Object { $_.Tags -match "Admin impact" }).Count
$userImpactCount  = ($output | Where-Object { $_.Tags -match "User impact" }).Count
$exoCount         = ($output | Where-Object { $_.Services -like "*Exchange Online*" }).Count
$defenderCount    = ($output | Where-Object { $_.Services -like "*Defender*" }).Count

# Build table rows
$htmlRows = $output | ForEach-Object {
    $actionDate = if ($_.ActionRequiredBy) {
        $d = [datetime]$_.ActionRequiredBy
        $daysLeft = ($d - (Get-Date)).Days
        $color = if ($daysLeft -lt 30) { "color:#D13438;font-weight:bold;" } elseif ($daysLeft -lt 90) { "color:#FF8C00;" } else { "color:#107C10;" }
        "<span style='$color'>$($d.ToString('yyyy-MM-dd')) ($daysLeft days)</span>"
    } else { "<span style='color:#666;'>—</span>" }

    $badges = Get-TagBadge -TagList $_.RawTags
    $icon   = Get-ServiceIcon -Services $_.Services

    "<tr>
        <td style='font-size:11px;color:#555;'>$($_.ID)</td>
        <td><a href='$($_.MessageCenterLink)' target='_blank' style='color:#0078D4;text-decoration:none;font-weight:600;'>$icon $($_.Title)</a></td>
        <td style='font-size:12px;'>$($_.Services)</td>
        <td>$badges</td>
        <td style='font-size:12px;'>$actionDate</td>
        <td style='font-size:11px;color:#444;max-width:320px;'>$($_.BodySummary)</td>
    </tr>"
}

$reportDate = Get-Date -Format "dddd, MMMM dd yyyy — HH:mm UTC"

$htmlReport = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>M365 Message Center Report</title>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: #f3f2f1; color: #323130; }
  .header { background: linear-gradient(135deg, #0078D4 0%, #106EBE 100%); color: white; padding: 28px 36px; }
  .header h1 { font-size: 24px; font-weight: 600; }
  .header p  { font-size: 13px; opacity: 0.85; margin-top: 4px; }
  .container { padding: 24px 36px; }
  .summary-cards { display: flex; gap: 16px; flex-wrap: wrap; margin-bottom: 24px; }
  .card { background: white; border-radius: 8px; padding: 20px 24px; flex: 1; min-width: 140px;
          box-shadow: 0 2px 6px rgba(0,0,0,0.08); border-top: 4px solid #0078D4; }
  .card.retirement { border-top-color: #D13438; }
  .card.admin      { border-top-color: #FF8C00; }
  .card.user       { border-top-color: #107C10; }
  .card.exo        { border-top-color: #0078D4; }
  .card.defender   { border-top-color: #7719AA; }
  .card-number { font-size: 36px; font-weight: 700; }
  .card-label  { font-size: 12px; color: #605e5c; margin-top: 4px; text-transform: uppercase; letter-spacing: 0.5px; }
  .section-title { font-size: 16px; font-weight: 600; margin-bottom: 12px; color: #323130; }
  .filter-bar { background: white; padding: 12px 16px; border-radius: 8px; margin-bottom: 16px;
                box-shadow: 0 1px 4px rgba(0,0,0,0.06); display: flex; gap: 10px; align-items: center; flex-wrap: wrap; }
  .filter-bar input { padding: 6px 12px; border: 1px solid #d2d0ce; border-radius: 4px; font-size: 13px; width: 260px; }
  .filter-bar select { padding: 6px 10px; border: 1px solid #d2d0ce; border-radius: 4px; font-size: 13px; }
  table { width: 100%; border-collapse: collapse; background: white; border-radius: 8px;
          overflow: hidden; box-shadow: 0 2px 6px rgba(0,0,0,0.08); }
  thead tr { background: #0078D4; color: white; }
  thead th { padding: 12px 14px; text-align: left; font-size: 12px; font-weight: 600;
             text-transform: uppercase; letter-spacing: 0.4px; }
  tbody tr { border-bottom: 1px solid #edebe9; }
  tbody tr:hover { background: #f3f9ff; }
  tbody td { padding: 11px 14px; font-size: 13px; vertical-align: top; }
  .badge { display: inline-block; padding: 2px 9px; border-radius: 12px; font-size: 11px; font-weight: 600; margin: 1px; }
  .badge-retirement { background: #FDE7E9; color: #D13438; }
  .badge-admin      { background: #FFF4CE; color: #8A5700; }
  .badge-user       { background: #DFF6DD; color: #107C10; }
  .badge-updated    { background: #EFF6FC; color: #0078D4; }
  .badge-feature    { background: #F0F9FF; color: #005B70; }
  .badge-breaking   { background: #FDF2F8; color: #8A1538; }
  .badge-info       { background: #F5F5F5; color: #444; }
  .badge-plan       { background: #FFF9F0; color: #7A4B00; }
  .badge-neutral    { background: #F3F2F1; color: #605E5C; }
  .footer { text-align: center; padding: 20px; font-size: 12px; color: #888; }
</style>
<script>
  function filterTable() {
    var search    = document.getElementById('searchInput').value.toLowerCase();
    var tagFilter = document.getElementById('tagFilter').value.toLowerCase();
    var svcFilter = document.getElementById('svcFilter').value.toLowerCase();
    var rows = document.querySelectorAll('#msgTable tbody tr');
    rows.forEach(function(row) {
      var text = row.textContent.toLowerCase();
      var show = text.includes(search)
                 && (tagFilter === '' || text.includes(tagFilter))
                 && (svcFilter === '' || text.includes(svcFilter));
      row.style.display = show ? '' : 'none';
    });
  }
</script>
</head>
<body>
<div class="header">
  <h1>📋 Microsoft 365 Message Center Report</h1>
  <p>Exchange Online &nbsp;|&nbsp; Microsoft Defender XDR &nbsp;|&nbsp; Filter: Admin Impact · User Impact · Retirement &nbsp;&nbsp;—&nbsp;&nbsp; $reportDate</p>
</div>
<div class="container">
  <div class="summary-cards">
    <div class="card retirement"><div class="card-number">$retirementCount</div><div class="card-label">⚠️ Retirements</div></div>
    <div class="card admin"><div class="card-number">$adminImpactCount</div><div class="card-label">🔧 Admin Impact</div></div>
    <div class="card user"><div class="card-number">$userImpactCount</div><div class="card-label">👤 User Impact</div></div>
    <div class="card exo"><div class="card-number">$exoCount</div><div class="card-label">📧 Exchange Online</div></div>
    <div class="card defender"><div class="card-number">$defenderCount</div><div class="card-label">🛡️ Defender XDR</div></div>
    <div class="card"><div class="card-number">$($output.Count)</div><div class="card-label">Total Posts</div></div>
  </div>
  <div class="section-title">Message Center Updates</div>
  <div class="filter-bar">
    <input type="text" id="searchInput" placeholder="🔍 Search title or description..." onkeyup="filterTable()">
    <select id="tagFilter" onchange="filterTable()">
      <option value="">All Tags</option>
      <option value="retirement">Retirement</option>
      <option value="admin impact">Admin Impact</option>
      <option value="user impact">User Impact</option>
      <option value="updated message">Updated Message</option>
      <option value="new feature">New Feature</option>
      <option value="breaking change">Breaking Change</option>
      <option value="plan for change">Plan for Change</option>
    </select>
    <select id="svcFilter" onchange="filterTable()">
      <option value="">All Services</option>
      <option value="exchange online">Exchange Online</option>
      <option value="microsoft defender xdr">Microsoft Defender XDR</option>
    </select>
  </div>
  <table id="msgTable">
    <thead>
      <tr>
        <th>ID</th>
        <th>Title</th>
        <th>Service</th>
        <th>Tags</th>
        <th>Action Required By</th>
        <th>Summary</th>
      </tr>
    </thead>
    <tbody>
      $($htmlRows -join "`n      ")
    </tbody>
  </table>
</div>
<div class="footer">Generated by Get-MessageCenterUpdates.ps1 &nbsp;|&nbsp; $reportDate</div>
</body>
</html>
"@

$htmlFolder = Split-Path $OutputHtml -Parent
if (-not (Test-Path $htmlFolder)) { New-Item -ItemType Directory -Path $htmlFolder -Force | Out-Null }

$htmlReport | Out-File -FilePath $OutputHtml -Encoding UTF8
Write-Host "HTML Report saved: $OutputHtml" -ForegroundColor Green

if ($OpenReport) { Start-Process $OutputHtml }

#endregion

#region --- SendGrid Email ---
if ($SendEmail) {

    $apiKey = if ($SendGridApiKey) { $SendGridApiKey } else { $env:SENDGRID_API_KEY }
    if (-not $apiKey) {
        Write-Warning "SendGrid API key not provided. Use -SendGridApiKey or set `$env:SENDGRID_API_KEY. Skipping email."
    } else {

        [object[]]$toList = @($EmailRecipient) | ForEach-Object { @{ email = [string]$_ } }
        [object[]]$ccList = if ($EmailCc) { $EmailCc | ForEach-Object { @{ email = [string]$_ } } } else { @() }

        $emailRows = $output | ForEach-Object {
            $actionDate = if ($_.ActionRequiredBy) { ([datetime]$_.ActionRequiredBy).ToString('yyyy-MM-dd') } else { '—' }

            $emailTagBadges = foreach ($tag in $_.RawTags) {
                $style = switch -Regex ($tag) {
                    'Retirement'                   { 'background:#FDE7E9;color:#D13438;' }
                    'Admin impact'                 { 'background:#FFF4CE;color:#8A5700;' }
                    'User impact'                  { 'background:#DFF6DD;color:#107C10;' }
                    'Updated message'              { 'background:#EFF6FC;color:#0078D4;' }
                    'New feature|Feature update'   { 'background:#F0F9FF;color:#005B70;' }
                    'Breaking change|Major change' { 'background:#FDF2F8;color:#8A1538;' }
                    'Plan for change'              { 'background:#FFF9F0;color:#7A4B00;' }
                    default                        { 'background:#F3F2F1;color:#605E5C;' }
                }
                "<span style='padding:2px 8px;border-radius:10px;font-size:11px;font-weight:600;margin:1px;display:inline-block;$style'>$tag</span>"
            }

            "<tr style='border-bottom:1px solid #edebe9;'>
                <td style='padding:8px;font-size:11px;color:#555;'>$($_.ID)</td>
                <td style='padding:8px;'><a href='$($_.MessageCenterLink)' style='color:#0078D4;font-weight:600;'>$($_.Title)</a></td>
                <td style='padding:8px;font-size:12px;'>$($_.Services)</td>
                <td style='padding:8px;'>$($emailTagBadges -join ' ')</td>
                <td style='padding:8px;font-size:12px;'>$actionDate</td>
            </tr>"
        }

        $emailHtml = @"
<html><body style='font-family:Segoe UI,Calibri,sans-serif;background:#f3f2f1;margin:0;padding:0;'>
<div style='max-width:960px;margin:20px auto;background:white;border-radius:8px;overflow:hidden;box-shadow:0 2px 8px rgba(0,0,0,0.1);'>
  <div style='background:linear-gradient(135deg,#0078D4,#106EBE);color:white;padding:24px 32px;'>
    <h1 style='font-size:20px;margin:0;'>📋 M365 Message Center Report</h1>
    <p style='font-size:12px;margin:6px 0 0;opacity:0.85;'>Exchange Online &nbsp;|&nbsp; Microsoft Defender XDR &nbsp;|&nbsp; Admin Impact · User Impact · Retirement</p>
    <p style='font-size:11px;margin:4px 0 0;opacity:0.75;'>Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm') UTC</p>
  </div>
  <div style='padding:20px 32px;'>
    <table width='100%' cellpadding='0' cellspacing='0' style='border-collapse:collapse;font-size:13px;'>
      <thead>
        <tr style='background:#0078D4;color:white;'>
          <th style='padding:10px;text-align:left;font-size:11px;'>ID</th>
          <th style='padding:10px;text-align:left;font-size:11px;'>Title</th>
          <th style='padding:10px;text-align:left;font-size:11px;'>Service</th>
          <th style='padding:10px;text-align:left;font-size:11px;'>Tag</th>
          <th style='padding:10px;text-align:left;font-size:11px;'>Action Required By</th>
        </tr>
      </thead>
      <tbody>
        $($emailRows -join "`n        ")
      </tbody>
    </table>
  </div>
  <div style='padding:12px 32px;background:#f3f2f1;font-size:11px;color:#888;border-top:1px solid #edebe9;'>
    Sent via SendGrid &nbsp;|&nbsp; Get-MessageCenterUpdates.ps1 &nbsp;|&nbsp;
    <a href='https://admin.cloud.microsoft/#/MessageCenter' style='color:#0078D4;'>Open Message Center</a>
  </div>
</div>
</body></html>
"@

        $personalization = @{ to = $toList; subject = "M365 Message Center: EXO & Defender XDR Updates - $(Get-Date -Format 'yyyy-MM-dd')" }
        if ($ccList.Count -gt 0) { $personalization.cc = $ccList }

        $sgPayload = [ordered]@{
            personalizations = [object[]]@($personalization)
            from             = @{ email = $EmailSender; name = "M365 Automation" }
            content          = [object[]]@(@{ type = "text/html"; value = $emailHtml })
        } | ConvertTo-Json -Depth 10

        $sgHeaders = @{
            Authorization  = "Bearer $apiKey"
            "Content-Type" = "application/json"
        }

        try {
            Invoke-RestMethod -Uri "https://api.sendgrid.com/v3/mail/send" -Method POST -Headers $sgHeaders -Body $sgPayload | Out-Null
            Write-Host "Email sent via SendGrid to: $($toList.email -join ', ')" -ForegroundColor Green
        } catch {
            $errBody = $_.ErrorDetails.Message | ConvertFrom-Json -ErrorAction SilentlyContinue
            Write-Warning "SendGrid send failed: $($errBody.errors.message -join '; ')  HTTP $($_.Exception.Response.StatusCode.value__)"
        }
    }
}
#endregion
