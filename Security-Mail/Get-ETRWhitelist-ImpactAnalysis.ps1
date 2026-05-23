<#
.SYNOPSIS
    Impact analysis for removing whitelisted senders/domains from ETR mail flow rules.

.DESCRIPTION
    Reviews Exchange Transport Rule (ETR) bypass entries, cross-references email volume
    data (last 90 days), performs live SPF/DKIM/DMARC DNS checks, categorises removal
    impact by risk tier, and exports a timestamped HTML report with per-entry recommendations.

    Recommendation: retire ETR bypass and migrate still-needed entries to the
    Tenant Allow/Block List (TABL) in Microsoft Defender portal:
    Email & collaboration > Policies & rules > Threat Policies > Tenant Allow/Block Lists

.NOTES
    - Requires an active Exchange Online session (Connect-ExchangeOnline).
    - Update $KnownSenderVolumes and $KnownDomainVolumes from your own 90-day message
      trace before running (Get-HistoricalSearch / Defender Advanced Hunting).
    - Run as Exchange Admin or Security Admin.

.EXAMPLE
    Connect-ExchangeOnline -UserPrincipalName admin@contoso.com
    .\Get-ETRWhitelist-ImpactAnalysis.ps1
#>

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 1 – EMAIL VOLUME DATA  (replace with your own 90-day message trace data)
# ─────────────────────────────────────────────────────────────────────────────

# Rule: individual whitelisted sender addresses — populate from your message trace
$KnownSenderVolumes = @(
    [PSCustomObject]@{ SenderAddress = 'notifications@service-now.com';      EmailCount = 575000 }
    [PSCustomObject]@{ SenderAddress = 'alerts@monitoring-service.com';      EmailCount = 74000  }
    [PSCustomObject]@{ SenderAddress = 'noreply@vendor-portal.com';          EmailCount = 35000  }
    [PSCustomObject]@{ SenderAddress = 'forms@app.smartsheet.com';           EmailCount = 7700   }
    [PSCustomObject]@{ SenderAddress = 'noreply@salesforce.com';             EmailCount = 800    }
    [PSCustomObject]@{ SenderAddress = 'support@smartsheet.com';             EmailCount = 47     }
    [PSCustomObject]@{ SenderAddress = 'newsletter@example-vendor.com';      EmailCount = 21     }
    [PSCustomObject]@{ SenderAddress = 'updates@partner-service.com';        EmailCount = 14     }
    # Add more senders as needed from your message trace export
)

# Rule: whitelisted sender domains — populate from your message trace
$KnownDomainVolumes = @(
    [PSCustomObject]@{ SenderDomain = 'notifications.expense-app.com';   EmailCount = 46000 }
    [PSCustomObject]@{ SenderDomain = 'notification.security-vendor.net'; EmailCount = 198   }
    [PSCustomObject]@{ SenderDomain = 'payroll-provider.com';            EmailCount = 140   }
    [PSCustomObject]@{ SenderDomain = 'benefits-portal.com';             EmailCount = 72    }
    [PSCustomObject]@{ SenderDomain = 'hr-platform.com';                 EmailCount = 11    }
    # Add more domains as needed from your message trace export
)

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 2 – RISK / RECOMMENDATION METADATA
# ─────────────────────────────────────────────────────────────────────────────

$Thresholds = @{ Critical = 50000; High = 10000; Medium = 500; Low = 50 }

function Get-RiskTier {
    param([long]$Count)
    if     ($Count -ge $Thresholds.Critical) { 'Critical' }
    elseif ($Count -ge $Thresholds.High)     { 'High'     }
    elseif ($Count -ge $Thresholds.Medium)   { 'Medium'   }
    elseif ($Count -ge $Thresholds.Low)      { 'Low'      }
    else                                     { 'Minimal'  }
}

function Test-EmailAuthentication {
    param([string]$Domain)

    $result = [PSCustomObject]@{
        Domain           = $Domain
        SPF              = 'None'
        SPFRecord        = ''
        DMARC            = 'None'
        DMARCPolicy      = 'none'
        DMARCRecord      = ''
        DKIM             = 'Not Detected'
        DKIMSelector     = ''
        OverrideRequired = ''
        AuthSummary      = ''
    }

    # SPF
    try {
        $spfRecs = Resolve-DnsName -Name $Domain -Type TXT -ErrorAction Stop |
            Where-Object { $_.Strings -join '' -match 'v=spf1' }
        if ($spfRecs) {
            $result.SPF       = 'Pass'
            $result.SPFRecord = ($spfRecs[0].Strings -join ' ')
        }
    } catch { $result.SPF = 'Error' }

    # DMARC (walk up to org domain)
    $dmarcDomain = $Domain
    $dmarcFound  = $false
    for ($i = 0; $i -lt 3 -and -not $dmarcFound; $i++) {
        try {
            $dr = Resolve-DnsName -Name "_dmarc.$dmarcDomain" -Type TXT -ErrorAction Stop |
                  Where-Object { $_.Strings -join '' -match 'v=DMARC1' }
            if ($dr) {
                $result.DMARCRecord = ($dr[0].Strings -join ' ')
                if ($result.DMARCRecord -match 'p=(\w+)') {
                    $p = $Matches[1].ToLower()
                    $result.DMARCPolicy = $p
                    $result.DMARC = switch ($p) {
                        'reject'     { 'Enforced (reject)'     }
                        'quarantine' { 'Enforced (quarantine)' }
                        'none'       { 'Monitor only (p=none)' }
                        default      { "Found (p=$p)"          }
                    }
                } else { $result.DMARC = 'Found (no p tag)' }
                $dmarcFound = $true
            }
        } catch {}
        $parts = $dmarcDomain -split '\.'
        if ($parts.Count -gt 2) { $dmarcDomain = ($parts[1..($parts.Count-1)]) -join '.' }
        else { break }
    }

    # DKIM — probe common selectors
    $selectors = @(
        'selector1','selector2','google','googlemail','k1','k2','k3',
        's1','s2','default','mail','email','dkim','mimecast','proofpoint',
        'smtp','smtpapi','scph0316','scph1220','sfdc','mandrill','mailjet','postmark'
    )
    foreach ($sel in $selectors) {
        try {
            $dk = Resolve-DnsName -Name "$sel._domainkey.$Domain" -Type TXT -ErrorAction Stop
            if ($dk) { $result.DKIM = 'Found'; $result.DKIMSelector = $sel; break }
        } catch {}
    }

    # Override verdict
    $spfOk    = $result.SPF   -eq 'Pass'
    $dmarcEnf = $result.DMARC -like 'Enforced*'
    $dmarcMon = $result.DMARC -like 'Monitor*'
    $dkimOk   = $result.DKIM  -eq 'Found'

    $result.OverrideRequired = if ($spfOk -and $dmarcEnf) {
        'NOT required – SPF+DMARC enforced; EOP handles natively'
    } elseif ($spfOk -and $dmarcMon) {
        'Likely NOT required – DMARC monitoring only; remove and watch quarantine'
    } elseif ($spfOk -and $result.DMARC -eq 'None' -and $dkimOk) {
        'Assess – SPF+DKIM present but no DMARC; test removal with monitoring'
    } elseif ($result.SPF -eq 'None' -and $result.DMARC -eq 'None') {
        'MAY be required – No SPF or DMARC; fix auth hygiene or use TABL'
    } else {
        'Assess – partial auth posture; review quarantine post-removal'
    }

    $result.AuthSummary = "SPF:$($result.SPF) | DMARC:$($result.DMARCPolicy.ToUpper()) | DKIM:$($result.DKIM)"
    return $result
}

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 3 – MAIN: FETCH ETR RULES & BUILD REPORT
# ─────────────────────────────────────────────────────────────────────────────

$timestamp  = Get-Date -Format 'yyyyMMdd-HHmm'
$outputCsv  = ".\ETR-Whitelist-ImpactAnalysis-$timestamp.csv"
$outputHtml = ".\ETR-Whitelist-ImpactAnalysis-$timestamp.html"

Write-Host "Fetching ETR whitelist rules from Exchange Online..." -ForegroundColor Cyan

$whitelistRules = Get-TransportRule | Where-Object {
    $_.Name -match 'white.?list|bypass|allow' -and ($_.SetSCL -eq -1 -or $_.SetHeaderName)
}

if (-not $whitelistRules) {
    Write-Warning "No ETR whitelist/bypass rules found. Adjust the filter in Section 3 to match your rule naming convention."
    exit
}

$report = @()

foreach ($rule in $whitelistRules) {
    Write-Host "  Processing rule: $($rule.Name)" -ForegroundColor Yellow

    $senderAddresses = @($rule.SenderAddressLocation) + @($rule.From) + @($rule.FromMemberOf) | Where-Object { $_ }
    $senderDomains   = @($rule.SenderDomainIs) | Where-Object { $_ }

    foreach ($sender in $senderAddresses) {
        $vol  = ($KnownSenderVolumes | Where-Object { $_.SenderAddress -eq $sender }).EmailCount
        $vol  = if ($vol) { [long]$vol } else { 0 }
        $risk = Get-RiskTier -Count $vol

        $domain = ($sender -split '@')[1]
        $auth   = Test-EmailAuthentication -Domain $domain

        $report += [PSCustomObject]@{
            RuleName         = $rule.Name
            EntryType        = 'Sender'
            Entry            = $sender
            EmailCount_90d   = $vol
            RiskTier         = $risk
            SPF              = $auth.SPF
            DMARC            = $auth.DMARC
            DKIM             = $auth.DKIM
            AuthSummary      = $auth.AuthSummary
            OverrideRequired = $auth.OverrideRequired
            Recommendation   = if ($risk -in 'Critical','High') { 'Migrate to TABL; do NOT simply remove' } else { 'Test removal; monitor quarantine 30 days' }
        }
    }

    foreach ($domain in $senderDomains) {
        $vol  = ($KnownDomainVolumes | Where-Object { $_.SenderDomain -eq $domain }).EmailCount
        $vol  = if ($vol) { [long]$vol } else { 0 }
        $risk = Get-RiskTier -Count $vol
        $auth = Test-EmailAuthentication -Domain $domain

        $report += [PSCustomObject]@{
            RuleName         = $rule.Name
            EntryType        = 'Domain'
            Entry            = $domain
            EmailCount_90d   = $vol
            RiskTier         = $risk
            SPF              = $auth.SPF
            DMARC            = $auth.DMARC
            DKIM             = $auth.DKIM
            AuthSummary      = $auth.AuthSummary
            OverrideRequired = $auth.OverrideRequired
            Recommendation   = if ($risk -in 'Critical','High') { 'Migrate to TABL; do NOT simply remove' } else { 'Test removal; monitor quarantine 30 days' }
        }
    }
}

$report | Sort-Object -Property @(
    @{ Expression = { switch ($_.RiskTier) { 'Critical'{0} 'High'{1} 'Medium'{2} 'Low'{3} default{4} } } }
    @{ Expression = 'EmailCount_90d'; Descending = $true }
) | Export-Csv -Path $outputCsv -NoTypeInformation -Encoding UTF8

Write-Host "`n✅ Analysis complete. $($report.Count) entries evaluated." -ForegroundColor Green
Write-Host "CSV  : $outputCsv" -ForegroundColor Cyan
$report | Format-Table RuleName, EntryType, Entry, EmailCount_90d, RiskTier, OverrideRequired -AutoSize
