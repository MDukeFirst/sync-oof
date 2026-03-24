<#
Sync-OOO.ps1 - Azure Automation Runbook Version (Managed Identity)

Syncs Out-Of-Office (OOF) events from all users into a shared calendar (M365 Group).
Uses Managed Identity for authentication (no credentials needed).
#>

param(
    [string]$SharedMailbox = "company@ciridian.com",
    [string]$FallbackMailbox = "info@ciridian.com",
    [int]$DaysAhead = 30,
    [string]$LocalTimeZone = "Central Standard Time"
)

Write-Output "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') - Starting OOO Sync..."

function Get-AccessToken {
    # Uses Get-AzAccessToken cmdlet with Managed Identity
    try {
        Connect-AzAccount -Identity | Out-Null
        Write-Host "Connected via Managed Identity"
        
        $tokenResult = Get-AzAccessToken -ResourceUrl "https://graph.microsoft.com"
        # Newer Az.Accounts returns SecureString; older returns plain string
        if ($tokenResult.Token -is [System.Security.SecureString]) {
            $token = [System.Net.NetworkCredential]::new('', $tokenResult.Token).Password
        } else {
            $token = $tokenResult.Token
        }
        Write-Host "Token acquired (length: $($token.Length))"

        # Decode JWT payload to show roles for diagnostics
        try {
            $parts = $token.Split('.')
            $payload = $parts[1]
            # Fix base64url padding
            switch ($payload.Length % 4) {
                2 { $payload += '==' }
                3 { $payload += '=' }
            }
            $decoded = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($payload))
            $jwt = $decoded | ConvertFrom-Json
            if ($jwt.roles) {
                Write-Host "Token roles: $($jwt.roles -join ', ')"
            } else {
                Write-Warning "Token has NO roles claim — permissions may not be granted"
            }
            Write-Host "Token app: $($jwt.app_displayname) | oid: $($jwt.oid)"
        } catch {
            Write-Warning "Could not decode token for diagnostics: $_"
        }

        return $token
    } catch {
        Write-Error "Failed to acquire access token via Managed Identity: $_"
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
        $errBody = $null
        try {
            $respStream = $_.Exception.Response.GetResponseStream()
            if ($respStream) { $errBody = [System.IO.StreamReader]::new($respStream).ReadToEnd() }
        } catch { }
        if (-not $errBody -and $_.ErrorDetails) { $errBody = $_.ErrorDetails.Message }
        Write-Error "Graph REST call failed: $_"
        if ($errBody) { Write-Error "Response body: $errBody" }
        throw
    }
}

function Resolve-SharedTarget {
    param($Token, $Address)
    # Try user first (silently — expected to fail for M365 Groups)
    try {
        $userUri = "https://graph.microsoft.com/v1.0/users/$Address`?`$select=id,mail"
        $u = Invoke-RestMethod -Method Get -Uri $userUri -Headers @{ Authorization = "Bearer $Token"; Accept = 'application/json' } -ErrorAction SilentlyContinue
        if ($u -and $u.id) { return @{ Type = 'User'; Id = $u.id } }
    } catch {
        Write-Host "$Address is not a user mailbox — checking groups..."
    }
    # Try group
    try {
        $uri = "https://graph.microsoft.com/v1.0/groups?`$filter=mail eq '$Address'"
        $g = Invoke-GraphRest -Method Get -Uri $uri -Token $Token
        if ($g.value -and $g.value.Count -gt 0) {
            Write-Output "Resolved as M365 Group: $($g.value[0].displayName) (id: $($g.value[0].id))"
            return @{ Type = 'Group'; Id = $g.value[0].id }
        }
    } catch { }
    throw "Shared target $Address not found as user or group"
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

function Get-SharedEventsRest {
    param($Token, $SharedTarget)
    if ($SharedTarget.Type -eq 'User') {
        $url = "https://graph.microsoft.com/v1.0/users/$($SharedTarget.Id)/calendar/events?`$top=999"
    } else {
        $url = "https://graph.microsoft.com/v1.0/groups/$($SharedTarget.Id)/calendar/events?`$top=999"
    }
    $all = @()
    while ($url) {
        $resp = Invoke-GraphRest -Method Get -Uri $url -Token $Token
        $all += $resp.value
        $url = $resp.'@odata.nextLink'
    }
    return $all
}

function Create-Event {
    param($Token, $SharedTarget, $BodyObj)
    if ($SharedTarget.Type -eq 'User') {
        Invoke-GraphRest -Method Post -Uri "https://graph.microsoft.com/v1.0/users/$($SharedTarget.Id)/calendar/events" -Token $Token -Body $BodyObj | Out-Null
    } else {
        Invoke-GraphRest -Method Post -Uri "https://graph.microsoft.com/v1.0/groups/$($SharedTarget.Id)/calendar/events" -Token $Token -Body $BodyObj | Out-Null
    }
}

function Update-Event {
    param($Token, $SharedTarget, $EventId, $BodyObj)
    if ($SharedTarget.Type -eq 'User') {
        Invoke-GraphRest -Method Patch -Uri "https://graph.microsoft.com/v1.0/users/$($SharedTarget.Id)/calendar/events/$EventId" -Token $Token -Body $BodyObj | Out-Null
    } else {
        Invoke-GraphRest -Method Patch -Uri "https://graph.microsoft.com/v1.0/groups/$($SharedTarget.Id)/calendar/events/$EventId" -Token $Token -Body $BodyObj | Out-Null
    }
}

function Delete-Event {
    param($Token, $SharedTarget, $EventId)
    if ($SharedTarget.Type -eq 'User') {
        Invoke-GraphRest -Method Delete -Uri "https://graph.microsoft.com/v1.0/users/$($SharedTarget.Id)/calendar/events/$EventId" -Token $Token
    } else {
        Invoke-GraphRest -Method Delete -Uri "https://graph.microsoft.com/v1.0/groups/$($SharedTarget.Id)/calendar/events/$EventId" -Token $Token
    }
}

# Main script
try {
    Write-Output "Acquiring access token via Managed Identity..."
    $Token = Get-AccessToken

    Write-Output "Resolving shared target: $SharedMailbox"
    $SharedTarget = Resolve-SharedTarget -Token $Token -Address $SharedMailbox

    # Pre-flight: verify we can access the group calendar before doing all the user enumeration
    if ($SharedTarget.Type -eq 'Group') {
        Write-Output "Pre-flight: testing group calendar access..."
        try {
            $testUri = "https://graph.microsoft.com/v1.0/groups/$($SharedTarget.Id)/calendar"
            $cal = Invoke-GraphRest -Method Get -Uri $testUri -Token $Token
            Write-Output "Pre-flight OK — calendar name: $($cal.name)"
        } catch {
            Write-Warning "Cannot access group calendar for $SharedMailbox — ErrorAccessDenied (Exchange blocks app-only access to M365 Group calendars)"
            if ($FallbackMailbox) {
                Write-Output "Falling back to: $FallbackMailbox"
                $SharedMailbox = $FallbackMailbox
                $SharedTarget = Resolve-SharedTarget -Token $Token -Address $FallbackMailbox
                # Verify fallback access
                if ($SharedTarget.Type -eq 'User') {
                    $testUri = "https://graph.microsoft.com/v1.0/users/$($SharedTarget.Id)/calendar"
                    $cal = Invoke-GraphRest -Method Get -Uri $testUri -Token $Token
                    Write-Output "Fallback OK — calendar name: $($cal.name)"
                }
            } else {
                Write-Error "Pre-flight FAILED and no fallback configured."
                throw
            }
        }
    }

    # Date range
    $StartDt = (Get-Date).ToUniversalTime()
    $EndDt = (Get-Date).AddDays($DaysAhead).ToUniversalTime()
    $Start = $StartDt.ToString('o')
    $End = $EndDt.ToString('o')

    Write-Output "Fetching users..."
    $Users = Get-AllUsersRest -Token $Token
    Write-Output "Found $($Users.Count) users"

    # Skip accounts with no active mailbox (external/guest/inactive)
    # Also skip the target shared mailbox to avoid feedback loop
    $SkipPatterns = @('#EXT#', 'chris.mcgehee', 'john.smith')
    $SkipExact = @($SharedMailbox.ToLower())

    $SourceEvents = @()
    foreach ($u in $Users) {
        $upn = $u.userPrincipalName
        $skip = $false
        foreach ($pat in $SkipPatterns) {
            if ($upn -like "*$pat*") { $skip = $true; break }
        }
        if ($skip) {
            Write-Host "Skipping inactive/external account: $upn"
            continue
        }
        if ($SkipExact -contains $upn.ToLower()) {
            Write-Host "Skipping target mailbox: $upn"
            continue
        }
        try {
            $events = Get-UserEventsInRangeRest -Token $Token -UserId $u.id -Start $Start -End $End
            foreach ($e in $events) {
                if ($e.showAs -eq 'oof') {
                    $isAllDay = [bool]$e.isAllDay
                    if ($isAllDay) {
                        # All-day events: use local timezone (calendarView normalizes to UTC)
                        $evtStart = $e.start.dateTime
                        $evtEnd   = $e.end.dateTime
                        $evtTZ    = $LocalTimeZone
                    } else {
                        # Timed events: convert to UTC
                        $evtStart = (Get-Date $e.start.dateTime).ToUniversalTime().ToString('o')
                        $evtEnd   = (Get-Date $e.end.dateTime).ToUniversalTime().ToString('o')
                        $evtTZ    = 'UTC'
                    }
                    Write-Output "  OOF: $($e.subject) | isAllDay=$($e.isAllDay) | raw start=$($e.start.dateTime) tz=$($e.start.timeZone) | raw end=$($e.end.dateTime) tz=$($e.end.timeZone)"
                    Write-Output "  Mapped: start=$evtStart end=$evtEnd tz=$evtTZ isAllDay=$isAllDay"
                    $SourceEvents += [PSCustomObject]@{
                        SourceId = $e.id
                        Subject  = "$($u.displayName) - $($e.subject)"
                        Start    = $evtStart
                        End      = $evtEnd
                        TimeZone = $evtTZ
                        IsAllDay = $isAllDay
                        UserUPN  = $upn
                    }
                }
            }
        } catch {
            Write-Warning "Failed to get events for $upn"
        }
    }

    Write-Output "Fetching shared calendar events for $SharedMailbox..."
    $SharedEvents = Get-SharedEventsRest -Token $Token -SharedTarget $SharedTarget

    Write-Output "Found $($SourceEvents.Count) OOF events from users"
    Write-Output "Found $($SharedEvents.Count) events in shared calendar"

    # Create or update
    foreach ($src in $SourceEvents) {
        $exists = $null
        if ($SharedEvents) {
            foreach ($s in $SharedEvents) {
                $body = $s.body.content
                if ($body -match "SourceId=$([regex]::Escape($src.SourceId))") {
                    $exists = $s
                    break
                }
            }
        }
        
        if (-not $exists) {
            Write-Output "Creating new event: $($src.Subject)"
            try {
                $new = @{
                    subject   = $src.Subject
                    start     = @{ dateTime = $src.Start; timeZone = $src.TimeZone }
                    end       = @{ dateTime = $src.End; timeZone = $src.TimeZone }
                    isAllDay  = $src.IsAllDay
                    showAs    = 'oof'
                    body      = @{ contentType = 'HTML'; content = "Copied from $($src.UserUPN) | SourceId=$($src.SourceId)" }
                }
                Create-Event -Token $Token -SharedTarget $SharedTarget -BodyObj $new
                Write-Output "✓ Created event"
            } catch {
                Write-Warning "Failed to create event: $_"
            }
        } else {
            $sStart = $exists.start.dateTime
            $sEnd = $exists.end.dateTime
            $sAllDay = [bool]$exists.isAllDay
            $sTZ = $exists.start.timeZone
            if ($sStart -ne $src.Start -or $sEnd -ne $src.End -or $sAllDay -ne $src.IsAllDay -or $sTZ -ne $src.TimeZone) {
                Write-Output "Updating event: $($src.Subject)"
                try {
                    $upd = @{ 
                        start    = @{ dateTime = $src.Start; timeZone = $src.TimeZone }
                        end      = @{ dateTime = $src.End; timeZone = $src.TimeZone }
                        isAllDay = $src.IsAllDay
                    }
                    Update-Event -Token $Token -SharedTarget $SharedTarget -EventId $exists.id -BodyObj $upd
                    Write-Output "✓ Updated event"
                } catch {
                    Write-Warning "Failed to update event: $_"
                }
            }
        }
    }

    # Delete stale ones
    foreach ($s in $SharedEvents) {
        $body = $s.body.content
        $srcId = $null
        if ($body -match 'SourceId=([0-9A-Za-z\-_/+=]+)') {
            $srcId = $matches[1]
        }
        
        if ($srcId) {
            $found = $SourceEvents | Where-Object { $_.SourceId -eq $srcId }
            if (-not $found) {
                Write-Output "Deleting stale event: $($s.subject) (SourceId=$srcId)"
                try {
                    Delete-Event -Token $Token -SharedTarget $SharedTarget -EventId $s.id
                    Write-Output "✓ Deleted event"
                } catch {
                    Write-Warning "Failed to delete event: $_"
                }
            }
        }
    }

    Write-Output "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') - Sync complete."
} catch {
    Write-Error "Script failed: $_"
    throw
}
