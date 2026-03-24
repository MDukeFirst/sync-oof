<#
Sync-OOO.ps1 (Exchange Online Cmdlet Version)

Sync Out-Of-Office (OOF) events from all users into a shared group calendar.
Uses Exchange Online cmdlets for group calendar, Graph API for reading user calendars.

Usage:
  pwsh ./Sync-OOO.ps1 -TenantId x -ClientId y -ClientSecret z -SharedMailbox company@ciridian.com

Prereqs: Exchange Online session, App registration with Calendars.Read (application permission)
#>
[CmdletBinding()]
param(
    [string]$TenantId = $env:TENANT_ID,
    [string]$ClientId = $env:CLIENT_ID,
    [string]$ClientSecret = $env:CLIENT_SECRET,
    [string]$SharedMailbox = $env:SHARED_MAILBOX,
    [int]$DaysAhead = 30,
    [switch]$DryRun
)

if (-not $TenantId -or -not $ClientId -or -not $ClientSecret -or -not $SharedMailbox) {
    Write-Error "Missing required credentials. Provide via parameters or environment variables."
    exit 1
}

# Get access token for Graph API
function Get-AccessToken {
    param($TenantId, $ClientId, $ClientSecret)
    $Body = @{ grant_type = 'client_credentials'; scope = 'https://graph.microsoft.com/.default'; client_id = $ClientId; client_secret = $ClientSecret }
    try {
        $resp = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" -Body $Body
        return $resp.access_token
    } catch {
        Write-Error "Failed to acquire access token`:"
        throw
    }
}

function Invoke-GraphRest {
    param($Method, $Uri, $Token, $Body = $null)
    $Headers = @{ Authorization = "Bearer $Token"; Accept = 'application/json' }
    try {
        if ($Body) {
            $json = $Body | ConvertTo-Json -Depth 6
            return Invoke-RestMethod -Method $Method -Uri $Uri -Headers $Headers -Body $json -ContentType 'application/json'
        } else {
            return Invoke-RestMethod -Method $Method -Uri $Uri -Headers $Headers
        }
    } catch {
        Write-Error "Graph REST call failed`:"
        throw
    }
}

function Get-AllUsersRest {
    param($Token)
    $url = 'https://graph.microsoft.com/v1.0/users?$select=id,displayName,userPrincipalName&$top=999'
    $all = @()
    while ($url) {
        $resp = Invoke-GraphRest -Method Get -Uri $url -Token $Token
        $all += $resp.value
        $url = $resp.'@odata.nextLink'
    }
    return $all
}

function Get-UserEventsInRangeRest {
    param($Token, $UserId, $Start, $End)
    $url = "https://graph.microsoft.com/v1.0/users/$UserId/calendar/calendarView?startDateTime=$Start&endDateTime=$End&`$top=999"
    $all = @()
    while ($url) {
        $resp = Invoke-GraphRest -Method Get -Uri $url -Token $Token
        $all += $resp.value
        $url = $resp.'@odata.nextLink'
    }
    return $all
}

# Main script
Write-Output "Connecting to Exchange Online..."
try {
    Connect-ExchangeOnline -ErrorAction Stop
} catch {
    Write-Error "Failed to connect to Exchange Online`:"
    exit 1
}

Write-Output "Acquiring Graph API token..."
$Token = Get-AccessToken -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret

# Date range
$StartDt = (Get-Date).ToUniversalTime()
$EndDt = (Get-Date).AddDays($DaysAhead).ToUniversalTime()
$Start = $StartDt.ToString('o')
$End = $EndDt.ToString('o')

Write-Output "Fetching users..."
$Users = Get-AllUsersRest -Token $Token

$SourceEvents = @()
foreach ($u in $Users) {
    $upn = $u.userPrincipalName
    Write-Output "Checking calendar for $upn..."
    try {
        $events = Get-UserEventsInRangeRest -Token $Token -UserId $u.id -Start $Start -End $End
    } catch {
        Write-Warning "Failed to get events for $upn`:"
        continue
    }
    foreach ($e in $events) {
        if ($e.showAs -eq 'oof') {
            $SourceEvents += [PSCustomObject]@{
                SourceId = $e.id
                Subject  = "$($u.displayName) - $($e.subject)"
                Start    = (Get-Date $e.start.dateTime).ToUniversalTime().ToString('o')
                End      = (Get-Date $e.end.dateTime).ToUniversalTime().ToString('o')
                UserUPN  = $upn
            }
        }
    }
}

Write-Output "Fetching shared calendar events for $SharedMailbox..."
try {
    $SharedEvents = @(Get-CalendarEvent -Identity $SharedMailbox -StartDate $StartDt -EndDate $EndDt -ErrorAction Stop)
} catch {
    Write-Output "Trying calendar folder access..."
    try {
        $calFolder = Get-MailboxCalendarFolder -Identity "$SharedMailbox`:\Calendar" -ErrorAction Stop
        $SharedEvents = @(Get-CalendarEvent -Identity $calFolder.Identity -StartDate $StartDt -EndDate $EndDt -ErrorAction Stop)
    } catch {
        Write-Error "Failed to get shared calendar events`:"
        Disconnect-ExchangeOnline -Confirm:$false
        exit 1
    }
}

Write-Output "Found $($SourceEvents.Count) OOF events from users"
Write-Output "Found $($SharedEvents.Count) events in shared calendar"

# Create/update events
foreach ($src in $SourceEvents) {
    $exists = $null
    if ($SharedEvents) {
        $exists = $SharedEvents | Where-Object { $_.Body -match "SourceId=$($src.SourceId)" }
    }
    
    if (-not $exists) {
        Write-Output "Creating new event: $($src.Subject)"
        if (-not $DryRun) {
            try {
                $startTime = Get-Date $src.Start
                $endTime = Get-Date $src.End
                New-CalendarEvent -Identity $SharedMailbox `
                    -Subject $src.Subject `
                    -Start $startTime `
                    -End $endTime `
                    -Body "Copied from $($src.UserUPN) | SourceId=$($src.SourceId)" `
                    -ShowAs OutOfOffice `
                    -ErrorAction Stop | Out-Null
                Write-Output "✓ Created event"
            } catch {
                Write-Warning "Failed to create event`:"
            }
        }
    } else {
        $sStart = [datetime]$exists.Start
        $sEnd = [datetime]$exists.End
        $srcStart = Get-Date $src.Start
        $srcEnd = Get-Date $src.End
        
        if ($sStart -ne $srcStart -or $sEnd -ne $srcEnd) {
            Write-Output "Updating event: $($src.Subject)"
            if (-not $DryRun) {
                try {
                    Set-CalendarEvent -Identity "$SharedMailbox\Calendar" `
                        -EventId $exists.EventId `
                        -Start $srcStart `
                        -End $srcEnd `
                        -ErrorAction Stop | Out-Null
                    Write-Output "✓ Updated event"
                } catch {
                    Write-Warning "Failed to update event`:"
                }
            }
        }
    }
}

# Delete stale events
foreach ($evt in $SharedEvents) {
    $body = $evt.Body
    $srcId = $null
    if ($body -match "SourceId=([0-9A-Za-z\-]+)") {
        $srcId = $matches[1]
    }
    
    if ($srcId) {
        $found = $SourceEvents | Where-Object { $_.SourceId -eq $srcId }
        if (-not $found) {
            Write-Output "Deleting stale event: $($evt.Subject) (SourceId=$srcId)"
            if (-not $DryRun) {
                try {
                    Remove-CalendarEvent -Identity "$SharedMailbox\Calendar" `
                        -EventId $evt.EventId `
                        -Confirm:$false `
                        -ErrorAction Stop | Out-Null
                    Write-Output "✓ Deleted event"
                } catch {
                    Write-Warning "Failed to delete event`:"
                }
            }
        }
    }
}

Write-Output "Sync complete."
Disconnect-ExchangeOnline -Confirm:$false
