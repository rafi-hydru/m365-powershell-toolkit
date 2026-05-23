###############################################################################
# Script  : Full-automation-snow-ownership.ps1
# Purpose : Poll ServiceNow for 'Owner Change' catalog tasks, detect the
#           target SharePoint site type, and update ownership accordingly:
#             - M365 Group-Connected Team Site  → update M365 Group ownership
#             - Standalone Team Site            → update SharePoint Owners group
#             - Communication Site             → update SharePoint Owners group
#           On success the ServiceNow task is closed via Logic App.
#           On failure  the task is reassigned to another team via Logic App.
#
# Requires: PnP.PowerShell
# Author  : Automation Team
#
# NOTE: Designed for Azure Automation with certificate-based app-only auth.
#       In Azure Automation, replace all $env: references below with
#       Get-AutomationVariable (for strings) and Get-AutomationPSCredential
#       (for credentials). See inline comments.
#
# ENVIRONMENT VARIABLES REQUIRED:
#   SNOW_BASE_URI          e.g. https://yourinstance.service-now.com
#   SNOW_USERNAME          ServiceNow automation account username
#   SNOW_PASSWORD          ServiceNow automation account password
#   LOGICAPP_CLOSE_URL     Full Logic App HTTP trigger URL for closing tasks
#   LOGICAPP_ASSIGN_URL    Full Logic App HTTP trigger URL for reassignment
#   M365_CLIENT_ID         App Registration Client ID (PnP certificate auth)
#   SPO_CERT_THUMBPRINT    Certificate thumbprint registered with the App
###############################################################################

# ============================================================================
# MODULE IMPORTS
# ============================================================================
Import-Module PnP.PowerShell -ErrorAction Stop

# ============================================================================
# CREDENTIALS & CONFIG — read from environment variables
# In Azure Automation: replace with Get-AutomationVariable / Get-AutomationPSCredential
# ============================================================================
$snow_user = $env:SNOW_USERNAME
$snow_pass = $env:SNOW_PASSWORD

$LogicApp_CloseTask_Url       = $env:LOGICAPP_CLOSE_URL
$LogicApp_AssignOtherTeam_Url = $env:LOGICAPP_ASSIGN_URL

$AppClientId = $env:M365_CLIENT_ID
$Thumbprint  = $env:SPO_CERT_THUMBPRINT

# Validate required config at startup
$missing = @('SNOW_USERNAME','SNOW_PASSWORD','LOGICAPP_CLOSE_URL','LOGICAPP_ASSIGN_URL',
             'M365_CLIENT_ID','SPO_CERT_THUMBPRINT','SNOW_BASE_URI') |
    Where-Object { -not (Get-Item "Env:\$_" -ErrorAction SilentlyContinue) }
if ($missing) {
    throw "Missing required environment variable(s): $($missing -join ', '). " +
          "Set these before running the script."
}

# ============================================================================
# SERVICENOW API ENDPOINTS
# ============================================================================
$snow_BaseUri       = $env:SNOW_BASE_URI   # e.g. https://yourinstance.service-now.com
$snow_TaskQuery     = "$snow_BaseUri/api/now/table/sc_task?sysparm_query=stateIN-5%2C1%2C2%5Eshort_description%3DChange%20Site%20Owner&sysparm_view="
$snow_UserLookupUri = "$snow_BaseUri/api/now/table/sys_user?sys_id="

# ============================================================================
# LOG FILE — auto-named per run
# NOTE FOR AZURE RUNBOOK: Remove $LogFile and the file-writing block in
# Write-Log. Azure Automation sandboxes have an ephemeral filesystem.
# Route all output to PowerShell job streams instead:
#   Write-Output  → Output stream   (always visible in portal)
#   Write-Warning → Warning stream  (always visible in portal)
#   Write-Error   → Error stream    (always visible in portal)
#   Write-Verbose → Verbose stream  (enable "Log verbose records" in Settings)
# For long-term retention: enable Diagnostic Settings → Log Analytics.
# ============================================================================
$LogFile = ".\OwnerChange_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"

# ============================================================================
# ENUMS  (PowerShell 5-compatible string constants)
# ============================================================================
$SiteType = @{
    GroupConnectedTeamSite = 'GroupConnectedTeamSite'
    StandaloneTeamSite     = 'StandaloneTeamSite'
    CommunicationSite      = 'CommunicationSite'
    Unknown                = 'Unknown'
}

# ============================================================================
# FUNCTION: Write-Log
# ============================================================================
function Write-Log {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [Parameter(Mandatory = $false)]
        [ValidateSet('Info', 'Warning', 'Error', 'Success')]
        [string]$Level = 'Info',
        [Parameter(Mandatory = $false)][string]$LogFile
    )

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $logEntry  = "[$timestamp] [$Level] $Message"

    switch ($Level) {
        'Error'   { Write-Host $logEntry -ForegroundColor Red    }
        'Warning' { Write-Host $logEntry -ForegroundColor Yellow }
        'Success' { Write-Host $logEntry -ForegroundColor Green  }
        default   { Write-Host $logEntry                         }
    }

    if ($LogFile) {
        try   { Add-Content -Path $LogFile -Value $logEntry -ErrorAction Stop }
        catch { Write-Warning "Could not write to log file: $_" }
    }
}

# ============================================================================
# FUNCTION: Invoke-SnowApi
# Purpose : Centralized ServiceNow REST wrapper with exponential-backoff retry.
# ============================================================================
function Invoke-SnowApi {
    [CmdletBinding()]
    [OutputType([object])]
    param(
        [Parameter(Mandatory = $true)][string]$Uri,
        [Parameter(Mandatory = $true)][hashtable]$Headers,
        [Parameter(Mandatory = $false)][string]$Method     = 'GET',
        [Parameter(Mandatory = $false)][int]$MaxRetries    = 3,
        [Parameter(Mandatory = $false)][string]$LogFile
    )

    $logParams = @{ LogFile = $LogFile }

    for ($attempt = 1; $attempt -le $MaxRetries; $attempt++) {
        try {
            return Invoke-RestMethod -Uri $Uri -Method $Method -Headers $Headers -ErrorAction Stop
        }
        catch {
            if ($attempt -eq $MaxRetries) {
                Write-Log "SNOW API call failed after $MaxRetries attempts. URI: $Uri | Error: $($_.Exception.Message)" @logParams -Level Error
                throw
            }
            $delay = [int][math]::Pow(2, $attempt)
            Write-Log "SNOW API attempt $attempt failed: $($_.Exception.Message). Retrying in ${delay}s..." @logParams -Level Warning
            Start-Sleep -Seconds $delay
        }
    }
}

# ============================================================================
# FUNCTION: Set-SnowTaskWorkNote
# Purpose : Adds a work note directly to a ServiceNow sc_task record via PATCH.
# ============================================================================
function Set-SnowTaskWorkNote {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$TaskSysId,
        [Parameter(Mandatory = $true)][string]$WorkNote,
        [Parameter(Mandatory = $true)][hashtable]$Headers,
        [Parameter(Mandatory = $false)][string]$LogFile
    )

    $uri  = "$snow_BaseUri/api/now/table/sc_task/$TaskSysId"
    $body = @{ work_notes = $WorkNote } | ConvertTo-Json -Depth 3 -Compress

    try {
        Invoke-RestMethod -Uri $uri -Method PATCH -Body $body -Headers $Headers `
            -ContentType 'application/json' -ErrorAction Stop | Out-Null
        Write-Log "Work note stamped on task '$TaskSysId'." -Level Info -LogFile $LogFile
    }
    catch {
        Write-Log "Could not stamp work note on task '$TaskSysId': $($_.Exception.Message)" -Level Warning -LogFile $LogFile
    }
}

# ============================================================================
# FUNCTION: Get-TenantFromUrl
# Purpose : Extract <tenant>.onmicrosoft.com from a SharePoint URL.
#           Handles team sites, OneDrive (-my), and Admin Centre (-admin).
# ============================================================================
function Get-TenantFromUrl {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$SiteUrl)

    if ($SiteUrl -match 'https?://([^.\-]+)(?:-my|-admin)?\.sharepoint\.com') {
        return "$($Matches[1]).onmicrosoft.com"
    }

    $fallback = "$($SiteUrl.Split('/')[2].Split('.')[0].Split('-')[0]).onmicrosoft.com"
    Write-Warning "Tenant regex did not match '$SiteUrl'; falling back to: $fallback"
    return $fallback
}

# ============================================================================
# FUNCTION: Get-SPSiteInfo
# Purpose : Single-call site type + Group ID detection (one API round-trip).
#           Returns @{ Type = <string>; GroupId = <string|$null>; HasError = <bool> }
# ============================================================================
function Get-SPSiteInfo {
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory = $false)][string]$LogFile
    )

    $logParams = @{ LogFile = $LogFile }

    $info = @{
        Type     = $SiteType.Unknown
        GroupId  = $null
        HasError = $false
    }

    try {
        Write-Log 'Detecting site type...' @logParams -Level Info

        $site = Get-PnPSite -Includes 'GroupId', 'RelatedGroupId' -ErrorAction Stop
        $web  = Get-PnPWeb  -Includes 'WebTemplate', 'Configuration' -ErrorAction Stop

        $groupId     = $site.GroupId
        $webTemplate = "$($web.WebTemplate)#$($web.Configuration)"

        Write-Log "  GroupId     : $groupId"    @logParams -Level Info
        Write-Log "  WebTemplate : $webTemplate" @logParams -Level Info

        if ($groupId -and $groupId -ne [Guid]::Empty) {
            $info.Type    = $SiteType.GroupConnectedTeamSite
            $info.GroupId = $groupId.ToString()
            Write-Log "Site type: $($info.Type) | GroupId: $($info.GroupId)" @logParams -Level Success
            return $info
        }

        if ($web.WebTemplate -eq 'SITEPAGEPUBLISHING') {
            $info.Type = $SiteType.CommunicationSite
            Write-Log "Site type: $($info.Type)" @logParams -Level Success
            return $info
        }

        if ($web.WebTemplate -in @('STS', 'GROUP', 'TEAMCHANNEL')) {
            $info.Type = $SiteType.StandaloneTeamSite
            Write-Log "Site type: $($info.Type)" @logParams -Level Success
            return $info
        }

        Write-Log "Site type could not be determined. WebTemplate='$webTemplate'" @logParams -Level Warning
        return $info
    }
    catch {
        Write-Log "Error detecting site type: $($_.Exception.Message)" @logParams -Level Error
        $info.HasError = $true
        return $info
    }
}

# ============================================================================
# FUNCTION: Test-UserIsSiteMember
# Purpose : Pre-change guard — returns $true when $UserUPN has membership via:
#             1. M365 Group member        (group-connected sites)
#             2. SP Associated Members group
#             3. Any SP group with Edit / Contribute or higher
#             4. Direct user permission   (Edit / Contribute / Full Control)
# ============================================================================
function Test-UserIsSiteMember {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory = $true)][string]$UserUPN,
        [Parameter(Mandatory = $true)][hashtable]$SiteInfo,
        [Parameter(Mandatory = $false)][string]$LogFile
    )

    $logParams     = @{ LogFile = $LogFile }
    $grantingRoles = @('Edit', 'Contribute', 'Full Control', 'Design', 'Manage Hierarchy')

    Write-Log "  [MemberCheck] Verifying '$UserUPN' is a site member..." @logParams -Level Info

    try {
        # Path 1: M365 Group membership
        if ($SiteInfo.Type -eq $SiteType.GroupConnectedTeamSite -and $SiteInfo.GroupId) {
            try {
                $m365Members = Get-PnPMicrosoft365GroupMember -Identity $SiteInfo.GroupId -ErrorAction Stop
                if ($m365Members | Where-Object { $_.UserPrincipalName -ieq $UserUPN }) {
                    Write-Log "  [MemberCheck] PASS — M365 Group member (GroupId: $($SiteInfo.GroupId))." @logParams -Level Success
                    return $true
                }
            }
            catch {
                Write-Log "  [MemberCheck] Warning: M365 Group query failed: $($_.Exception.Message)" @logParams -Level Warning
            }
        }

        # Path 2: SP Associated Members group
        try {
            $membersGroup = Get-PnPGroup -AssociatedMemberGroup -ErrorAction Stop
            if ($membersGroup) {
                $spMembers = Get-PnPGroupMember -Identity $membersGroup.Id -ErrorAction Stop
                if ($spMembers | Where-Object {
                        $_.LoginName -like "*$UserUPN" -or $_.Email -ieq $UserUPN
                    }) {
                    Write-Log "  [MemberCheck] PASS — SP Associated Members group '$($membersGroup.Title)'." @logParams -Level Success
                    return $true
                }
            }
        }
        catch {
            Write-Log "  [MemberCheck] Warning: SP Members group query failed: $($_.Exception.Message)" @logParams -Level Warning
        }

        # Paths 3 & 4: Web-level role assignments (single CSOM batch)
        try {
            $ctx = Get-PnPContext
            $web = Get-PnPWeb -Includes RoleAssignments -ErrorAction Stop
            foreach ($ra in $web.RoleAssignments) {
                $ctx.Load($ra.RoleDefinitionBindings)
                $ctx.Load($ra.Member)
            }
            Invoke-PnPQuery -ErrorAction Stop

            foreach ($ra in $web.RoleAssignments) {
                $matchingRole = $ra.RoleDefinitionBindings |
                    Where-Object { $grantingRoles -contains $_.Name } |
                    Select-Object -First 1
                if (-not $matchingRole) { continue }

                $principalType = "$($ra.Member.PrincipalType)"

                if ($principalType -eq 'User') {
                    if ($ra.Member.LoginName -like "*$UserUPN") {
                        Write-Log "  [MemberCheck] PASS — Direct '$($matchingRole.Name)' permission." @logParams -Level Success
                        return $true
                    }
                    continue
                }

                if ($principalType -eq 'SharePointGroup') {
                    $grpMembers = Get-PnPGroupMember -Identity $ra.Member.Id -ErrorAction SilentlyContinue
                    if ($grpMembers | Where-Object {
                            $_.LoginName -like "*$UserUPN" -or $_.Email -ieq $UserUPN
                        }) {
                        Write-Log "  [MemberCheck] PASS — Member of SP group '$($ra.Member.Title)' with '$($matchingRole.Name)' role." @logParams -Level Success
                        return $true
                    }
                }
            }
        }
        catch {
            Write-Log "  [MemberCheck] Warning: Role assignment check failed: $($_.Exception.Message)" @logParams -Level Warning
        }

        Write-Log "  [MemberCheck] FAIL — '$UserUPN' is not a recognised site member." @logParams -Level Info
        return $false
    }
    catch {
        Write-Log "  [MemberCheck] Unexpected error: $($_.Exception.Message). Treating as non-member." @logParams -Level Warning
        return $false
    }
}

# ============================================================================
# FUNCTION: Update-M365GroupOwner
# ============================================================================
function Update-M365GroupOwner {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory = $true)][string]$GroupId,
        [Parameter(Mandatory = $true)][string]$UserUPN,
        [Parameter(Mandatory = $true)][ValidateSet('Add', 'Remove')][string]$ActionType,
        [Parameter(Mandatory = $false)][string]$LogFile
    )

    $logParams = @{ LogFile = $LogFile }

    try {
        switch ($ActionType) {
            'Add' {
                Write-Log "Adding '$UserUPN' as M365 Group owner (GroupId: $GroupId)..." @logParams -Level Info
                Add-PnPMicrosoft365GroupOwner -Identity $GroupId -Users $UserUPN -ErrorAction Stop
                Write-Log "'$UserUPN' added as M365 Group owner." @logParams -Level Success
            }
            'Remove' {
                Write-Log "Removing '$UserUPN' from M365 Group owners (GroupId: $GroupId)..." @logParams -Level Info
                Remove-PnPMicrosoft365GroupOwner -Identity $GroupId -Users $UserUPN -ErrorAction Stop
                Write-Log "'$UserUPN' removed from M365 Group owners." @logParams -Level Success
            }
        }
        return $true
    }
    catch {
        Write-Log "Error updating M365 Group owner: $($_.Exception.Message)" @logParams -Level Error
        return $false
    }
}

# ============================================================================
# FUNCTION: Update-SPOwnersGroup
# ============================================================================
function Update-SPOwnersGroup {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory = $true)][string]$UserUPN,
        [Parameter(Mandatory = $true)][ValidateSet('Add', 'Remove')][string]$ActionType,
        [Parameter(Mandatory = $false)][string]$LogFile
    )

    $logParams = @{ LogFile = $LogFile }

    try {
        $ownerGroup = Get-PnPGroup -AssociatedOwnerGroup -ErrorAction Stop

        if (-not $ownerGroup) {
            Write-Log 'Associated Owners group not found on this site.' @logParams -Level Error
            return $false
        }

        Write-Log "Owners group: '$($ownerGroup.Title)' (Id: $($ownerGroup.Id))" @logParams -Level Info

        switch ($ActionType) {
            'Add' {
                Write-Log "Adding '$UserUPN' to SharePoint Owners group..." @logParams -Level Info
                Add-PnPGroupMember -Identity $ownerGroup.Id -LoginName $UserUPN -ErrorAction Stop
                Write-Log "'$UserUPN' added to SharePoint Owners group." @logParams -Level Success
            }
            'Remove' {
                Write-Log "Removing '$UserUPN' from SharePoint Owners group..." @logParams -Level Info
                Remove-PnPGroupMember -Identity $ownerGroup.Id -LoginName $UserUPN -ErrorAction Stop
                Write-Log "'$UserUPN' removed from SharePoint Owners group." @logParams -Level Success
            }
        }
        return $true
    }
    catch {
        Write-Log "Error updating SharePoint Owners group: $($_.Exception.Message)" @logParams -Level Error
        return $false
    }
}

# ============================================================================
# FUNCTION: Update-SharePointSiteOwner
# ============================================================================
function Update-SharePointSiteOwner {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$SiteUrl,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][string]$NewOwnerUPN,
        [Parameter(Mandatory = $true)][ValidateSet('Add', 'Remove')][string]$ActionType,
        [Parameter(Mandatory = $true)][string]$ClientId,
        [Parameter(Mandatory = $true)][string]$CertThumbprint,
        [Parameter(Mandatory = $false)][string]$CurrentOwnerUPN,
        [Parameter(Mandatory = $false)][string]$LogFile
    )

    $result = [ordered]@{
        Status    = 'Failed'
        SiteType  = $SiteType.Unknown
        Message   = ''
        Timestamp = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
    }

    $logParams = @{}
    if ($LogFile) { $logParams.LogFile = $LogFile }

    Write-Log '================================================' @logParams -Level Info
    Write-Log 'Update-SharePointSiteOwner invoked'              @logParams -Level Info
    Write-Log "  SiteUrl    : $SiteUrl"                          @logParams -Level Info
    Write-Log "  User UPN   : $NewOwnerUPN"                      @logParams -Level Info
    Write-Log "  Action     : $ActionType"                       @logParams -Level Info
    Write-Log '================================================' @logParams -Level Info

    try {
        # Step 1: Resolve tenant and connect
        $tenant = Get-TenantFromUrl -SiteUrl $SiteUrl
        Write-Log "Connecting to SharePoint: $SiteUrl (Tenant: $tenant)" @logParams -Level Info

        try {
            Connect-PnPOnline `
                -Url           $SiteUrl        `
                -ClientId      $ClientId       `
                -Tenant        $tenant         `
                -Thumbprint    $CertThumbprint `
                -WarningAction Ignore          `
                -ErrorAction   Stop
        }
        catch {
            $result.Status  = 'InvalidSite'
            $result.Message = "Unable to connect to '$SiteUrl'. The site may not exist, may be locked, or the app may lack access. Error: $($_.Exception.Message)"
            Write-Log $result.Message @logParams -Level Error
            return $result
        }

        Write-Log 'PnP connection established.' @logParams -Level Success

        # Step 2: Detect site type and GroupId (single API round-trip)
        $siteInfo        = Get-SPSiteInfo -LogFile $LogFile
        $result.SiteType = $siteInfo.Type

        if ($siteInfo.HasError) {
            $result.Status  = 'InvalidSite'
            $result.Message = "The SharePoint site '$SiteUrl' could not be found. Please verify the URL and that the site exists."
            Write-Log $result.Message @logParams -Level Error
            return $result
        }

        # Step 2.5: Pre-check — new owner must already be a site member
        Write-Log 'Pre-check: Verifying new owner is a site member before applying change...' @logParams -Level Info
        $isMember = Test-UserIsSiteMember -UserUPN $NewOwnerUPN -SiteInfo $siteInfo -LogFile $LogFile

        if (-not $isMember) {
            $result.Status  = 'ClosedIncomplete'
            $result.Message = ('Only SharePoint site members can request owner changes. ' +
                'If the current owner is unavailable or no longer active, a site member should submit the request.')
            Write-Log $result.Message @logParams -Level Warning
            return $result
        }

        Write-Log 'Pre-check passed — new owner is a recognised site member.' @logParams -Level Success

        # Step 3: Route to correct ownership model
        $updateSuccess = $false

        switch ($siteInfo.Type) {

            $SiteType.GroupConnectedTeamSite {
                Write-Log 'Routing: M365 Group Owner update path.' @logParams -Level Info
                if (-not $siteInfo.GroupId) {
                    throw 'Site reported as Group-connected but Group ID could not be retrieved.'
                }
                $updateSuccess = Update-M365GroupOwner `
                    -GroupId    $siteInfo.GroupId `
                    -UserUPN    $NewOwnerUPN      `
                    -ActionType $ActionType       `
                    -LogFile    $LogFile
            }

            { $_ -in $SiteType.StandaloneTeamSite, $SiteType.CommunicationSite } {
                Write-Log "Routing: SharePoint Owners group update path ($($siteInfo.Type))." @logParams -Level Info
                $updateSuccess = Update-SPOwnersGroup `
                    -UserUPN    $NewOwnerUPN `
                    -ActionType $ActionType  `
                    -LogFile    $LogFile
            }

            default {
                $result.Status  = 'Skipped'
                $result.Message = "Site type '$($siteInfo.Type)' is not supported. No changes were made."
                Write-Log $result.Message @logParams -Level Warning
                return $result
            }
        }

        # Step 4: Finalise
        if ($updateSuccess) {
            $result.Status  = 'Success'
            $result.Message = "[$ActionType] '$NewOwnerUPN' on '$($siteInfo.Type)' — completed successfully."
        }
        else {
            $result.Status  = 'Failed'
            $result.Message = "[$ActionType] '$NewOwnerUPN' on '$($siteInfo.Type)' — update returned false. Check logs."
        }

        Write-Log $result.Message @logParams -Level $(if ($updateSuccess) { 'Success' } else { 'Error' })
    }
    catch {
        $result.Status  = 'Failed'
        $result.Message = "Unhandled exception: $($_.Exception.Message)"
        Write-Log $result.Message @logParams -Level Error
    }
    finally {
        try { Disconnect-PnPOnline -ErrorAction SilentlyContinue } catch {}
        Write-Log '--- Update-SharePointSiteOwner completed ---' @logParams -Level Info
    }

    return $result
}

# ============================================================================
# FUNCTION: Invoke-LogicAppCallback
# Purpose : Unified Logic App notifier with exponential-backoff retry.
# ============================================================================
function Invoke-LogicAppCallback {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Url,
        [Parameter(Mandatory = $true)][hashtable]$Payload,
        [Parameter(Mandatory = $true)][string]$TicketNumber,
        [Parameter(Mandatory = $true)][string]$ActionLabel,
        [Parameter(Mandatory = $false)][int]$MaxRetries    = 3,
        [Parameter(Mandatory = $false)][string]$LogFile
    )

    if (-not $Url) {
        Write-Log "Logic App URL for '$ActionLabel' is not configured." -Level Warning -LogFile $LogFile
        return
    }

    $body = $Payload | ConvertTo-Json -Depth 5 -Compress

    for ($i = 1; $i -le $MaxRetries; $i++) {
        try {
            Invoke-RestMethod -Uri $Url -Method POST -Body $body -ContentType 'application/json' -ErrorAction Stop | Out-Null
            Write-Log "Logic App '$ActionLabel' succeeded for ticket '$TicketNumber' (attempt $i)." -Level Success -LogFile $LogFile
            return
        }
        catch {
            if ($i -eq $MaxRetries) {
                Write-Log "Logic App '$ActionLabel' failed for '$TicketNumber' after $MaxRetries attempts: $($_.Exception.Message)" -Level Error -LogFile $LogFile
                return
            }
            $delay = [int][math]::Pow(2, $i)
            Write-Log "Logic App '$ActionLabel' attempt $i failed: $($_.Exception.Message). Retrying in ${delay}s..." -Level Warning -LogFile $LogFile
            Start-Sleep -Seconds $delay
        }
    }
}

function Invoke-LogicAppClose {
    param(
        [Parameter(Mandatory=$true)][string]$TicketNumber,
        [Parameter(Mandatory=$true)][string]$CloseNotes,
        [Parameter(Mandatory=$true)][string]$WorkNotes,
        [string]$TicketAction = 'close',
        [string]$LogFile
    )
    Invoke-LogicAppCallback -Url $LogicApp_CloseTask_Url -TicketNumber $TicketNumber -ActionLabel 'Close' -LogFile $LogFile -Payload @{
        TicketAction = $TicketAction
        Ticketnumber = $TicketNumber
        CloseNotes   = $CloseNotes
        WorkNotes    = $WorkNotes
    }
}

function Invoke-LogicAppAssignOtherTeam {
    param(
        [Parameter(Mandatory=$true)][string]$TicketNumber,
        [Parameter(Mandatory=$true)][string]$WorkNotes,
        [string]$TicketAction = 'assign',
        [string]$LogFile
    )
    Invoke-LogicAppCallback -Url $LogicApp_AssignOtherTeam_Url -TicketNumber $TicketNumber -ActionLabel 'Assign' -LogFile $LogFile -Payload @{
        TicketAction = $TicketAction
        Ticketnumber = $TicketNumber
        WorkNotes    = $WorkNotes
    }
}

# ============================================================================
# MAIN — Poll ServiceNow and process each Owner Change task
# ============================================================================
Write-Log '=== SharePoint Owner Change Automation Started ===' -Level Info -LogFile $LogFile

$base64AuthInfo = [Convert]::ToBase64String(
    [Text.Encoding]::ASCII.GetBytes(("{0}:{1}" -f $snow_user, $snow_pass))
)
$snowHeaders = @{
    Authorization = "Basic $base64AuthInfo"
    Accept        = 'application/json'
}

Write-Log 'Fetching tasks from ServiceNow...' -Level Info -LogFile $LogFile

try {
    $response = Invoke-SnowApi -Uri $snow_TaskQuery -Headers $snowHeaders -LogFile $LogFile
}
catch {
    Write-Log "Fatal: Could not retrieve tasks from ServiceNow. Aborting. Error: $($_.Exception.Message)" -Level Error -LogFile $LogFile
    exit 1
}

$tasks = $response.result

if (-not $tasks -or $tasks.Count -eq 0) {
    Write-Log 'No open Owner Change tasks found. Exiting.' -Level Info -LogFile $LogFile
    exit 0
}

Write-Log "Tasks retrieved: $($tasks.Count)" -Level Info -LogFile $LogFile

foreach ($task in $tasks) {

    $taskNumber = $task.number
    Write-Log "--- Processing task: $taskNumber ---" -Level Info -LogFile $LogFile

    $requestItemLink = $task.request_item.link
    if (-not $requestItemLink) {
        Write-Log "Task $taskNumber has no request_item link. Skipping." -Level Warning -LogFile $LogFile
        continue
    }

    try {
        $requestItem = Invoke-SnowApi -Uri $requestItemLink -Headers $snowHeaders -LogFile $LogFile
        $varUri      = "$snow_BaseUri/api/now/table/sc_item_option_mtom?sysparm_query=request_item.number=$($requestItem.result.number)"
        $varMappings = Invoke-SnowApi -Uri $varUri -Headers $snowHeaders -LogFile $LogFile

        $catalogVars = [System.Collections.Generic.List[object]]::new()
        foreach ($mapping in $varMappings.result) {
            $varDetail = Invoke-SnowApi -Uri $mapping.sc_item_option.link -Headers $snowHeaders -LogFile $LogFile
            $catalogVars.Add($varDetail.result)
        }
    }
    catch {
        $skipMsg = "Task $taskNumber : Failed to retrieve catalog variables. Error: $($_.Exception.Message). Skipping."
        Write-Log $skipMsg -Level Error -LogFile $LogFile
        Invoke-LogicAppAssignOtherTeam -TicketNumber $taskNumber -WorkNotes $skipMsg -LogFile $LogFile
        continue
    }

    Write-Log "Catalog variables for $taskNumber :" -Level Info -LogFile $LogFile
    foreach ($v in ($catalogVars | Sort-Object order)) {
        Write-Log ("  order={0,-4} name={1,-40} value={2}" -f $v.order, $v.name, $v.value) -Level Info -LogFile $LogFile
    }

    # Extract field values — name-based with order-based fallback
    # Adjust name values to match your ServiceNow catalog item definition.
    $SiteName         = ($catalogVars | Where-Object { $_.name -eq 'site_name'     } | Select-Object -First 1 -ExpandProperty value)
    $SiteURL          = ($catalogVars | Where-Object { $_.name -eq 'site_url'      } | Select-Object -First 1 -ExpandProperty value)
    $CurrentOwnerGuid = ($catalogVars | Where-Object { $_.name -eq 'current_owner' } | Select-Object -First 1 -ExpandProperty value)
    $NewOwnerGuid     = ($catalogVars | Where-Object { $_.name -eq 'new_owner'     } | Select-Object -First 1 -ExpandProperty value)

    if (-not $SiteName)         { $SiteName         = ($catalogVars | Where-Object order -eq 1 | Select-Object -First 1 -ExpandProperty value) }
    if (-not $SiteURL)          { $SiteURL           = ($catalogVars | Where-Object order -eq 2 | Select-Object -First 1 -ExpandProperty value) }
    if (-not $CurrentOwnerGuid) { $CurrentOwnerGuid  = ($catalogVars | Where-Object order -eq 3 | Select-Object -First 1 -ExpandProperty value) }
    if (-not $NewOwnerGuid)     { $NewOwnerGuid      = ($catalogVars | Where-Object order -eq 4 | Select-Object -First 1 -ExpandProperty value) }

    $CurrentOwner = $null
    $NewOwner     = $null

    try {
        if ($CurrentOwnerGuid) {
            $CurrentOwner = (Invoke-SnowApi -Uri "$snow_UserLookupUri$CurrentOwnerGuid" -Headers $snowHeaders -LogFile $LogFile).result.email
        }
        if ($NewOwnerGuid) {
            $NewOwner = (Invoke-SnowApi -Uri "$snow_UserLookupUri$NewOwnerGuid" -Headers $snowHeaders -LogFile $LogFile).result.email
        }
    }
    catch {
        $skipMsg = "Task $taskNumber : Failed to resolve user GUIDs. Error: $($_.Exception.Message). Skipping."
        Write-Log $skipMsg -Level Error -LogFile $LogFile
        Invoke-LogicAppAssignOtherTeam -TicketNumber $taskNumber -WorkNotes $skipMsg -LogFile $LogFile
        continue
    }

    Write-Log "Task          : $taskNumber"   -Level Info -LogFile $LogFile
    Write-Log "Site Name     : $SiteName"     -Level Info -LogFile $LogFile
    Write-Log "Site URL      : $SiteURL"      -Level Info -LogFile $LogFile
    Write-Log "Current Owner : $CurrentOwner" -Level Info -LogFile $LogFile
    Write-Log "New Owner     : $NewOwner"     -Level Info -LogFile $LogFile

    if (-not $SiteURL -or -not $NewOwner) {
        $skipMsg = "Task $taskNumber : Missing SiteURL or NewOwner — skipping. Please verify the catalog variables in the request."
        Write-Log $skipMsg -Level Warning -LogFile $LogFile
        Invoke-LogicAppAssignOtherTeam -TicketNumber $taskNumber -WorkNotes $skipMsg -LogFile $LogFile
        continue
    }

    if ($NewOwner -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
        $skipMsg = "Task $taskNumber : NewOwner '$NewOwner' does not appear to be a valid UPN. Please verify the user account."
        Write-Log $skipMsg -Level Warning -LogFile $LogFile
        Invoke-LogicAppAssignOtherTeam -TicketNumber $taskNumber -WorkNotes $skipMsg -LogFile $LogFile
        continue
    }

    $outcome = Update-SharePointSiteOwner `
        -SiteUrl          $SiteURL       `
        -NewOwnerUPN      $NewOwner      `
        -ActionType       'Add'          `
        -ClientId         $AppClientId   `
        -CertThumbprint   $Thumbprint    `
        -CurrentOwnerUPN  $CurrentOwner  `
        -LogFile          $LogFile

    switch ($outcome.Status) {

        'Success' {
            $closeNotes = "Owner '$NewOwner' successfully added to site '$SiteName' ($SiteURL). Site type: $($outcome.SiteType)."
            $workNotes  = "Automated owner change completed. $($outcome.Message)"
            Write-Log "Task $taskNumber succeeded. Closing ticket." -Level Success -LogFile $LogFile
            Invoke-LogicAppClose -TicketNumber $taskNumber -CloseNotes $closeNotes -WorkNotes $workNotes -LogFile $LogFile
        }

        'Skipped' {
            $workNotes = "Owner change request could not be completed for site '$SiteName' ($SiteURL). Site type '$($outcome.SiteType)' is not supported. Manual review required."
            Write-Log "Task $taskNumber skipped — unsupported site type. Reassigning." -Level Warning -LogFile $LogFile
            Invoke-LogicAppAssignOtherTeam -TicketNumber $taskNumber -WorkNotes $workNotes -LogFile $LogFile
        }

        'InvalidSite' {
            $workNotes = "The SharePoint site '$SiteURL' could not be found. Please verify the URL and resubmit."
            Write-Log "Task $taskNumber — site could not be reached. Reassigning." -Level Warning -LogFile $LogFile
            Invoke-LogicAppAssignOtherTeam -TicketNumber $taskNumber -WorkNotes $workNotes -LogFile $LogFile
        }

        'ClosedIncomplete' {
            $directNote = ('Only SharePoint site members can request owner changes. ' +
                'If the current owner is unavailable, a site member should submit the request.')
            Set-SnowTaskWorkNote -TaskSysId $task.sys_id -WorkNote $directNote -Headers $snowHeaders -LogFile $LogFile

            $workNotes = @"
Owner change could not be completed for site '$SiteName' ($SiteURL).

Only SharePoint site members can request owner changes. If the current owner is unavailable or no longer active, a site member should submit the request.

Requested new owner : $NewOwner
Site URL            : $SiteURL
"@
            Write-Log "Task $taskNumber — new owner is not a recognised site member. Reassigning." -Level Warning -LogFile $LogFile
            Invoke-LogicAppAssignOtherTeam -TicketNumber $taskNumber -WorkNotes $workNotes -LogFile $LogFile
        }

        default {
            $workNotes = "Automated owner change FAILED for site '$SiteName' ($SiteURL). Error: $($outcome.Message)"
            Write-Log "Task $taskNumber failed. Reassigning." -Level Error -LogFile $LogFile
            Invoke-LogicAppAssignOtherTeam -TicketNumber $taskNumber -WorkNotes $workNotes -LogFile $LogFile
        }
    }
}

Write-Log '=== SharePoint Owner Change Automation Completed ===' -Level Info -LogFile $LogFile
