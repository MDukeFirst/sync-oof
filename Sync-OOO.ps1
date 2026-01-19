<#
Sync-OOO.ps1

Sync Out-Of-Office (OOF) events from all users into a shared mailbox calendar.

Usage:
  pwsh ./Sync-OOO.ps1                # reads values from environment variables
  pwsh ./Sync-OOO.ps1 -TenantId x -ClientId y -ClientSecret z -SharedMailbox a

Prereqs: App registration with Calendars.Read and Calendars.ReadWrite (application permissions), admin consent.
#>
[CmdletBinding()]
param(
    [string]$TenantId = $env:TENANT_ID,
    [string]$ClientId = $env:CLIENT_ID,
    [string]$ClientSecret = $env:CLIENT_SECRET,
    [string]$SharedMailbox = $env:SHARED_MAILBOX,
    [int]$DaysAhead = 30
)

if (-not $TenantId -or -not $ClientId -or -not $ClientSecret -or -not $SharedMailbox) {
    Write-Error "Missing required credentials. Provide via parameters or environment variables TENANT_ID, CLIENT_ID, CLIENT_SECRET, SHARED_MAILBOX."
    exit 1
}

function Get-GraphToken {
    param($TenantId, $ClientId, $ClientSecret)
    $Body = @{
        grant_type    = 'client_credentials'
        scope         = 'https://graph.microsoft.com/.default'
        client_id     = $ClientId
        client_secret = $ClientSecret
    }
    try {
        $resp = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" -Body $Body
        return $resp.access_token
    } catch {
        Write-Error "Failed to acquire token: $_"
        throw
    }
}

function Invoke-Graph {
    param($Method, $Uri, $Token, $Body = $null)
    $Headers = @{ Authorization = "Bearer $Token" }
    if ($Body) {
        $json = $Body | ConvertTo-Json -Depth 6
        return Invoke-RestMethod -Method $Method -Uri $Uri -Headers $Headers -Body $json -ContentType 'application/json'
    } else {
        return Invoke-RestMethod -Method $Method -Uri $Uri -Headers $Headers
    }
}

function Get-AllUsers {
    param($Token)
    $url = 'https://graph.microsoft.com/v1.0/users?$select=id,displayName,userPrincipalName&$top=999'
    $all = @()
    while ($url) {
        $resp = Invoke-Graph -Method Get -Uri $url -Token $Token
        $all += $resp.value
        $url = $resp.'@odata.nextLink'
    }
    return $all
}

function Get-UserEventsInRange {
    param($Token, $UserId, $Start, $End)
    $url = "https://graph.microsoft.com/v1.0/users/$UserId/calendar/calendarView?startDateTime=$Start&endDateTime=$End&$top=999"
    $all = @()
    while ($url) {
        $resp = Invoke-Graph -Method Get -Uri $url -Token $Token
        $all += $resp.value
        $url = $resp.'@odata.nextLink'
    }
    return $all
}

function Get-SharedEvents {
    param($Token, $SharedMailbox)
    $url = "https://graph.microsoft.com/v1.0/users/$SharedMailbox/calendar/events?$top=999"
    $all = @()
    while ($url) {
        $resp = Invoke-Graph -Method Get -Uri $url -Token $Token
        $all += $resp.value
        $url = $resp.'@odata.nextLink'
    }
    return $all
}

# Acquire token
$Token = Get-GraphToken -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret

# Date range
$StartDt = (Get-Date).ToUniversalTime()
$EndDt = (Get-Date).AddDays($DaysAhead).ToUniversalTime()
$Start = $StartDt.ToString("o")
$End = $EndDt.ToString("o")

Write-Output "Fetching users..."
$Users = Get-AllUsers -Token $Token

$SourceEvents = @()
foreach ($u in $Users) {
    Write-Output "Checking calendar for $($u.userPrincipalName)..."
    try {
        $events = Get-UserEventsInRange -Token $Token -UserId $u.id -Start $Start -End $End
    } catch {
        Write-Warning "Failed to get events for $($u.userPrincipalName): $_"
        continue
    }
    foreach ($e in $events) {
        if ($e.showAs -eq 'oof') {
            $SourceEvents += [PSCustomObject]@{
                SourceId = $e.id
                Subject  = "$($u.displayName) - $($e.subject)"
                Start    = (Get-Date $e.start.dateTime).ToUniversalTime().ToString("o")
                End      = (Get-Date $e.end.dateTime).ToUniversalTime().ToString("o")
                UserUPN  = $u.userPrincipalName
            }
        }
    }
}

Write-Output "Fetching shared mailbox events for $SharedMailbox..."
$SharedEvents = Get-SharedEvents -Token $Token -SharedMailbox $SharedMailbox

# Build a quick lookup by SourceId for shared events
$SharedBySource = @{}
foreach ($s in $SharedEvents) {
    if ($s.body -and $s.body.content) {
        $m = [regex]::Match($s.body.content, 'SourceId=([0-9A-Za-z\-]+)')
        if ($m.Success) { $SharedBySource[$m.Groups[1].Value] = $s }
    }
}

# Create or update
foreach ($src in $SourceEvents) {
    $exists = $null
    if ($SharedBySource.ContainsKey($src.SourceId)) { $exists = $SharedBySource[$src.SourceId] }
    if (-not $exists) {
        Write-Output "Creating new event: $($src.Subject)"
        $new = @{
            subject = $src.Subject
            start   = @{ dateTime = $src.Start; timeZone = 'UTC' }
            end     = @{ dateTime = $src.End; timeZone = 'UTC' }
            showAs  = 'oof'
            body    = @{ contentType = 'HTML'; content = "Copied from $($src.UserUPN) | SourceId=$($src.SourceId)" }
        }
        try { Invoke-Graph -Method Post -Uri "https://graph.microsoft.com/v1.0/users/$SharedMailbox/calendar/events" -Token $Token -Body $new } catch { Write-Warning "Failed to create event: $_" }
    } else {
        # Compare times
        $sStart = (Get-Date $exists.start.dateTime).ToUniversalTime().ToString("o")
        $sEnd = (Get-Date $exists.end.dateTime).ToUniversalTime().ToString("o")
        if ($sStart -ne $src.Start -or $sEnd -ne $src.End) {
            Write-Output "Updating event for SourceId $($src.SourceId): $($src.Subject)"
            $upd = @{ start = @{ dateTime = $src.Start; timeZone = 'UTC' }; end = @{ dateTime = $src.End; timeZone = 'UTC' } }
            try { Invoke-Graph -Method Patch -Uri "https://graph.microsoft.com/v1.0/users/$SharedMailbox/calendar/events/$($exists.id)" -Token $Token -Body $upd } catch { Write-Warning "Failed to update event: $_" }
        }
    }
}

# Delete stale ones
foreach ($s in $SharedEvents) {
    $srcId = $null
    if ($s.body -and $s.body.content) {
        $m = [regex]::Match($s.body.content, 'SourceId=([0-9A-Za-z\-]+)')
        if ($m.Success) { $srcId = $m.Groups[1].Value }
    }
    if ($srcId) {
        $found = $SourceEvents | Where-Object { $_.SourceId -eq $srcId }
        if (-not $found) {
            Write-Output "Deleting stale event: $($s.subject) (SourceId=$srcId)"
            try { Invoke-Graph -Method Delete -Uri "https://graph.microsoft.com/v1.0/users/$SharedMailbox/calendar/events/$($s.id)" -Token $Token } catch { Write-Warning "Failed to delete event: $_" }
        }
    }
}

Write-Output "Sync complete."