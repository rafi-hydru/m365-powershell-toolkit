<#
.SYNOPSIS
    Checks DMARC NS delegation for a list of domains.

.DESCRIPTION
    Reads a CSV of domain names and performs an NS lookup against the _dmarc subdomain
    for each, checking whether DMARC is delegated to a third-party provider.
    Results are exported to CSV including raw nslookup output for troubleshooting.

.PARAMETER InputCsv
    Path to the input CSV. Must have a column named 'domain_name'.

.PARAMETER OutputCsv
    Path for the output CSV results file.

.PARAMETER DnsServer
    Optional DNS server to use for lookups (default: 8.8.8.8).

.EXAMPLE
    .\Check-DMARC-NS.ps1 -InputCsv ".\domains.csv" -OutputCsv ".\dmarc_results.csv"

.NOTES
    Input CSV format:
        domain_name
        contoso.com
        fabrikam.com
#>

[CmdletBinding()]
param(
    [string]$InputCsv  = ".\domains.csv",
    [string]$OutputCsv = ".\dmarc_ns_results.csv",
    [string]$DnsServer = "8.8.8.8"
)

if (-not (Test-Path $InputCsv)) {
    Write-Error "Input CSV not found: $InputCsv"
    exit 1
}

if (Test-Path $OutputCsv) { Remove-Item $OutputCsv -Force }

$rows = @()

Import-Csv $InputCsv | ForEach-Object {
    $domain = $_.domain_name.Trim()
    if ([string]::IsNullOrWhiteSpace($domain)) { return }

    $name = "_dmarc.$domain"
    $args = @('-type=NS', $name)
    if ($DnsServer) { $args += $DnsServer }

    $output = & nslookup @args 2>&1
    $text   = $output -join "`n"

    $ns = [System.Collections.Generic.List[string]]::new()
    foreach ($line in $output) {
        if ($line -match 'nameserver\s*=\s*(\S+)') {
            $ns.Add($Matches[1])
        }
    }

    $rows += [PSCustomObject]@{
        Domain          = $domain
        Query           = $name
        Status          = if ($ns.Count -gt 0) { 'NS records found' } else { 'No NS records / lookup failed' }
        Nameservers     = if ($ns.Count -gt 0) { $ns -join '; ' } else { '' }
        Raw             = $text
    }

    Write-Host "$domain — $( if ($ns.Count -gt 0) { "NS: $($ns -join ', ')" } else { 'No NS records' } )"
}

$rows | Export-Csv $OutputCsv -NoTypeInformation -Encoding UTF8
Write-Host "`nDone. Results written to: $OutputCsv" -ForegroundColor Green
