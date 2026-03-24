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
    [int]$DaysAhead = 30,
    [switch]$DryRun,
    [switch]$ForceRest
)
# Dry-run: when set, script will only print actions instead of performing them

if (-not $TenantId -or -not $ClientId -or -not $ClientSecret -or -not $SharedMailbox) {
    Write-Error "Missing required credentials. Provide via parameters or environment variables TENANT_ID, CLIENT_ID, CLIENT_SECRET, SHARED_MAILBOX."
    exit 1
}

function Get-GraphToken {
    param($TenantId, $ClientId, $ClientSecret, [switch]$ForceRest)

    if ($ForceRest) {
        Write-Verbose "ForceRest specified, skipping SDK check"
        return @{ Mode = 'Rest' }
    }

    Write-Verbose "Checking for Microsoft.Graph PowerShell SDK..."
    try {
        Import-Module Microsoft.Graph -ErrorAction Stop
    } catch {
        Write-Warning "Microsoft.Graph module not found. Falling back to REST token flow. To use SDK, install with: Install-Module Microsoft.Graph -Scope CurrentUser -Force"
        return @{ Mode = 'Rest' }
    }

    try {
        # Try SDK connect first (some environments support this)
        Connect-MgGraph -ClientId $ClientId -TenantId $TenantId -ClientSecret $ClientSecret -Scopes "https://graph.microsoft.com/.default" -ErrorAction Stop
        return @{ Mode = 'Sdk' }
    } catch {
        Write-Warning "Connect-MgGraph failed or not available: $_. Falling back to REST token flow."
        return @{ Mode = 'Rest' }
    }
}

function Get-AccessToken {
    param($TenantId, $ClientId, $ClientSecret)
    $Body = @{ grant_type = 'client_credentials'; scope = 'https://graph.microsoft.com/.default'; client_id = $ClientId; client_secret = $ClientSecret }
    try {
        $resp = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" -Body $Body
        $tokLen = 0
        if ($resp.access_token) { $tokLen = $resp.access_token.Length }
        $safeResp = $null
        try { $safeResp = $resp | Select-Object -Property * -ExcludeProperty access_token } catch { $safeResp = $resp }
        Write-Verbose "DEBUG: token response (no token shown): $($safeResp | ConvertTo-Json -Depth 2) | token length: $tokLen"
        return $resp.access_token
    } catch {
        Write-Error "Failed to acquire access token via REST: $_"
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
        try { $jb = if ($errBody) { $errBody | ConvertFrom-Json } else { $null } } catch { $jb = $null }
        if ($jb -and $jb.error -and $jb.error.code -eq 'Authorization_RequestDenied') {
            Write-Error "Graph API returned Authorization_RequestDenied. Ensure the app has Application permissions (Group.Read.All, Calendars.ReadWrite, User.Read.All) and admin consent."
        } else {
            Write-Error "Graph REST call failed: $_"
            if ($errBody) { Write-Error "Response body: $errBody" }
        }
        throw
    }
}

function Resolve-SharedTarget {
    param($Token, $Address)
    # Try user first
    try {
        $userUri = "https://graph.microsoft.com/v1.0/users/$Address`?`$select=id,mail"
        Write-Verbose "DEBUG: Resolving shared target as user via: $userUri"
        $u = Invoke-GraphRest -Method Get -Uri $userUri -Token $Token
        if ($u) { Write-Verbose "DEBUG: user query returned: $($u | ConvertTo-Json -Depth 2)" }
        if ($u -and $u.id) { return @{ Type = 'User'; Id = $u.id } }
    } catch { }
    # Try group
    try {
        $uri = "https://graph.microsoft.com/v1.0/groups?`$filter=mail eq '$Address'"
        Write-Verbose "DEBUG: Resolving shared target as group via: $uri"
        $g = Invoke-GraphRest -Method Get -Uri $uri -Token $Token
        if ($g) { Write-Verbose "DEBUG: groups query returned: $($g | ConvertTo-Json -Depth 3)" }
        if ($g.value -and $g.value.Count -gt 0) { return @{ Type = 'Group'; Id = $g.value[0].id } }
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
    $url = "https://graph.microsoft.com/v1.0/users/$UserId/calendar/calendarView?startDateTime=$Start&endDateTime=$End&$top=999"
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
        $url = "https://graph.microsoft.com/v1.0/users/$($SharedTarget.Id)/calendar/events?$top=999"
    } else {
        $url = "https://graph.microsoft.com/v1.0/groups/$($SharedTarget.Id)/calendar/events?$top=999"
    }
    $all = @()
    while ($url) {
        $resp = Invoke-GraphRest -Method Get -Uri $url -Token $Token
        $all += $resp.value
        $url = $resp.'@odata.nextLink'
    }
    return $all
}

function Get-AllUsers {
    # returns users (Id, DisplayName, UserPrincipalName)
    return Get-MgUser -All | Select-Object Id, DisplayName, UserPrincipalName
}

function Get-UserEventsInRange {
    param($UserId, $Start, $End)
    return Get-MgUserCalendarView -UserId $UserId -StartDateTime $Start -EndDateTime $End -All
}

function Get-SharedEvents {
    param($SharedMailbox)
    return Get-MgUserCalendarEvent -UserId $SharedMailbox -All
}

    # Connect (SDK preferred, fall back to REST token)
    $connect = Get-GraphToken -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret -ForceRest:$ForceRest
    $Mode = $connect.Mode
    if ($ForceRest) { Write-Output "INFO: -ForceRest specified, using REST mode."; $Mode = 'Rest' }
    if ($Mode -eq 'Rest') {
        $Token = Get-AccessToken -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret
        if ($Token) { Write-Output "DEBUG: Script acquired REST token (length: $($Token.Length))" }
    }

    # Resolve shared target (user or group)
    if ($Mode -eq 'Sdk') {
        try {
            # Try to resolve as user first
            $testUser = Get-MgUser -UserId $SharedMailbox -ErrorAction SilentlyContinue
            if ($testUser) { $SharedTarget = @{ Type = 'User'; Id = $testUser.Id } }
            else {
                $g = Get-MgGroup -Filter "mail eq '$SharedMailbox'" -ErrorAction SilentlyContinue
                if ($g -and $g.Count -gt 0) { $SharedTarget = @{ Type = 'Group'; Id = $g[0].Id } }
                else { throw "Shared target not found" }
            }
        } catch {
            Write-Error "Failed to resolve shared mailbox/group via SDK: $_"
            throw
        }
    } else {
        $SharedTarget = Resolve-SharedTarget -Token $Token -Address $SharedMailbox
    }

    # Date range
    $StartDt = (Get-Date).ToUniversalTime()
    $EndDt = (Get-Date).AddDays($DaysAhead).ToUniversalTime()
    $Start = $StartDt.ToString('o')
    $End = $EndDt.ToString('o')

    Write-Output "Fetching users..."
    if ($Mode -eq 'Sdk') { $Users = Get-AllUsers } else { $Users = Get-AllUsersRest -Token $Token }

    $SourceEvents = @()
    foreach ($u in $Users) {
        $upn = if ($Mode -eq 'Sdk') { $u.UserPrincipalName } else { $u.userPrincipalName }
        Write-Output "Checking calendar for $upn..."
        try {
            if ($Mode -eq 'Sdk') { $events = Get-UserEventsInRange -UserId $u.Id -Start $Start -End $End }
            else { $events = Get-UserEventsInRangeRest -Token $Token -UserId $u.id -Start $Start -End $End }
        } catch {
            Write-Warning "Failed to get events for $($upn): $_"
            continue
        }
        foreach ($e in $events) {
            $showAs = if ($Mode -eq 'Sdk') { $e.showAs } else { $e.showAs }
            if ($showAs -eq 'oof') {
                $srcId = if ($Mode -eq 'Sdk') { $e.Id } else { $e.id }
                $subj = if ($Mode -eq 'Sdk') { $e.Subject } else { $e.subject }
                $startdt = if ($Mode -eq 'Sdk') { $e.Start.DateTime } else { $e.start.dateTime }
                $enddt = if ($Mode -eq 'Sdk') { $e.End.DateTime } else { $e.end.dateTime }
                $SourceEvents += [PSCustomObject]@{
                    SourceId = $srcId
                    Subject  = "${($u.displayName -or $u.DisplayName)} - $subj"
                    Start    = (Get-Date $startdt).ToUniversalTime().ToString('o')
                    End      = (Get-Date $enddt).ToUniversalTime().ToString('o')
                    UserUPN  = $upn
                }
            }
        }
    }

    Write-Output "Fetching shared calendar events for $SharedMailbox..."
    if ($Mode -eq 'Sdk') {
        if ($SharedTarget.Type -eq 'User') { $SharedEvents = Get-SharedEvents -SharedMailbox $SharedMailbox }
        else { $SharedEvents = Invoke-MgGraphRequest -Method GET -Uri "/groups/$($SharedTarget.Id)/calendar/events" }
    } else {
        $SharedEvents = Get-SharedEventsRest -Token $Token -SharedTarget $SharedTarget
    }

    # Build lookup by SourceId
    $SharedBySource = @{}
    foreach ($s in $SharedEvents) {
        $body = if ($Mode -eq 'Sdk') { $s.Body.Content } else { $s.body.content }
        if ($body) {
            $m = [regex]::Match($body, 'SourceId=([0-9A-Za-z\-]+)')
            if ($m.Success) { $SharedBySource[$m.Groups[1].Value] = $s }
        }
    }

    # Helper wrappers for create/update/delete
    function Create-Event {
        param($Mode, $SharedTarget, $Token, $BodyObj, [bool]$DryRunFlag = $false)
        if ($DryRunFlag) {
            Write-Output "DRYRUN: Would create event with subject: $($BodyObj.subject) on $($SharedTarget.Type) $($SharedTarget.Id)"
            return
        }
        if ($Mode -eq 'Sdk') {
            if ($SharedTarget.Type -eq 'User') { New-MgUserCalendarEvent -UserId $SharedMailbox -BodyParameter $BodyObj }
            else { Invoke-MgGraphRequest -Method POST -Uri "/groups/$($SharedTarget.Id)/calendar/events" -Body $BodyObj }
        } else {
            if ($SharedTarget.Type -eq 'User') { Invoke-GraphRest -Method Post -Uri "https://graph.microsoft.com/v1.0/users/$($SharedTarget.Id)/calendar/events" -Token $Token -Body $BodyObj }
            else { Invoke-GraphRest -Method Post -Uri "https://graph.microsoft.com/v1.0/groups/$($SharedTarget.Id)/calendar/events" -Token $Token -Body $BodyObj }
        }
    }

    function Update-Event {
        param($Mode, $SharedTarget, $Token, $EventId, $BodyObj, [bool]$DryRunFlag = $false)
        if ($DryRunFlag) {
            Write-Output "DRYRUN: Would update event $EventId with start $($BodyObj.start.dateTime) / end $($BodyObj.end.dateTime)"
            return
        }
        if ($Mode -eq 'Sdk') {
            if ($SharedTarget.Type -eq 'User') { Update-MgUserCalendarEvent -UserId $SharedMailbox -EventId $EventId -BodyParameter $BodyObj }
            else { Invoke-MgGraphRequest -Method PATCH -Uri "/groups/$($SharedTarget.Id)/calendar/events/$EventId" -Body $BodyObj }
        } else {
            if ($SharedTarget.Type -eq 'User') { Invoke-GraphRest -Method Patch -Uri "https://graph.microsoft.com/v1.0/users/$($SharedTarget.Id)/calendar/events/$EventId" -Token $Token -Body $BodyObj }
            else { Invoke-GraphRest -Method Patch -Uri "https://graph.microsoft.com/v1.0/groups/$($SharedTarget.Id)/calendar/events/$EventId" -Token $Token -Body $BodyObj }
        }
    }

    function Delete-Event {
        param($Mode, $SharedTarget, $Token, $EventId, [bool]$DryRunFlag = $false)
        if ($DryRunFlag) {
            Write-Output "DRYRUN: Would delete event $EventId on $($SharedTarget.Type) $($SharedTarget.Id)"
            return
        }
        if ($Mode -eq 'Sdk') {
            if ($SharedTarget.Type -eq 'User') { Remove-MgUserCalendarEvent -UserId $SharedMailbox -EventId $EventId }
            else { Invoke-MgGraphRequest -Method DELETE -Uri "/groups/$($SharedTarget.Id)/calendar/events/$EventId" }
        } else {
            if ($SharedTarget.Type -eq 'User') { Invoke-GraphRest -Method Delete -Uri "https://graph.microsoft.com/v1.0/users/$($SharedTarget.Id)/calendar/events/$EventId" -Token $Token }
            else { Invoke-GraphRest -Method Delete -Uri "https://graph.microsoft.com/v1.0/groups/$($SharedTarget.Id)/calendar/events/$EventId" -Token $Token }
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
            try { Create-Event -Mode $Mode -SharedTarget $SharedTarget -Token $Token -BodyObj $new -DryRunFlag:$DryRun } catch { Write-Warning "Failed to create event: $_" }
        } else {
            # Compare times
            $sStart = if ($Mode -eq 'Sdk') { (Get-Date $exists.Start.DateTime).ToUniversalTime().ToString('o') } else { (Get-Date $exists.start.dateTime).ToUniversalTime().ToString('o') }
            $sEnd = if ($Mode -eq 'Sdk') { (Get-Date $exists.End.DateTime).ToUniversalTime().ToString('o') } else { (Get-Date $exists.end.dateTime).ToUniversalTime().ToString('o') }
            if ($sStart -ne $src.Start -or $sEnd -ne $src.End) {
                Write-Output "Updating event for SourceId $($src.SourceId): $($src.Subject)"
                $upd = @{ start = @{ dateTime = $src.Start; timeZone = 'UTC' }; end = @{ dateTime = $src.End; timeZone = 'UTC' } }
                try { Update-Event -Mode $Mode -SharedTarget $SharedTarget -Token $Token -EventId (if ($Mode -eq 'Sdk') { $exists.Id } else { $exists.id }) -BodyObj $upd -DryRunFlag:$DryRun } catch { Write-Warning "Failed to update event: $_" }
            }
        }
    }

    # Delete stale ones
    foreach ($s in $SharedEvents) {
        $body = if ($Mode -eq 'Sdk') { $s.Body.Content } else { $s.body.content }
        $srcId = $null
        if ($body) {
            $m = [regex]::Match($body, 'SourceId=([0-9A-Za-z\-]+)')
            if ($m.Success) { $srcId = $m.Groups[1].Value }
        }
        if ($srcId) {
            $found = $SourceEvents | Where-Object { $_.SourceId -eq $srcId }
            if (-not $found) {
                Write-Output "Deleting stale event: $($s.subject -or $s.Subject) (SourceId=$srcId)"
                try { Delete-Event -Mode $Mode -SharedTarget $SharedTarget -Token $Token -EventId (if ($Mode -eq 'Sdk') { $s.Id } else { $s.id }) -DryRunFlag:$DryRun } catch { Write-Warning "Failed to delete event: $_" }
            }
        }
    }

    Write-Output "Sync complete."