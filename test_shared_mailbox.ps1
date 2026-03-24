$TenantId = $env:TENANT_ID
$ClientId = $env:CLIENT_ID 
$ClientSecret = $env:CLIENT_SECRET
$SharedMailbox = $env:SHARED_MAILBOX

Write-Output "Testing shared mailbox: $SharedMailbox"

$Body = @{ grant_type = "client_credentials"; scope = "https://graph.microsoft.com/.default"; client_id = $ClientId; client_secret = $ClientSecret }
$resp = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" -Body $Body
$Token = $resp.access_token

# Check if it is a user
Write-Output "`nTesting as USER..."
try {
    $u = Invoke-RestMethod -Method Get -Uri "https://graph.microsoft.com/v1.0/users/$SharedMailbox" -Headers @{Authorization = "Bearer $Token"} -ErrorAction Stop
    Write-Output "✓ Found as User: $($u.userPrincipalName) (ID: $($u.id))"
    
    # Try to get calendar
    Write-Output "Testing calendar access..."
    $cal = Invoke-RestMethod -Method Get -Uri "https://graph.microsoft.com/v1.0/users/$SharedMailbox/calendar/events?`$top=1" -Headers @{Authorization = "Bearer $Token"} -ErrorAction Stop
    Write-Output "✓ Calendar accessible"
} catch { 
    Write-Output "✗ User access failed: $($_.Exception.Message)"
}

# Check if it is a group
Write-Output "`nTesting as GROUP..."
try {
    $g = Invoke-RestMethod -Method Get -Uri "https://graph.microsoft.com/v1.0/groups?`$filter=mail eq '$SharedMailbox'" -Headers @{Authorization = "Bearer $Token"} -ErrorAction Stop
    if ($g.value -and $g.value.Count -gt 0) { 
        Write-Output "✓ Found as Group: $($g.value[0].displayName) (ID: $($g.value[0].id))"
        
        # Try to get calendar
        Write-Output "Testing calendar access..."
        $cal = Invoke-RestMethod -Method Get -Uri "https://graph.microsoft.com/v1.0/groups/$($g.value[0].id)/calendar/events?`$top=1" -Headers @{Authorization = "Bearer $Token"} -ErrorAction Stop
        Write-Output "✓ Calendar accessible"
    } else {
        Write-Output "✗ Not found as group"
    }
} catch { 
    Write-Output "✗ Group access failed: $($_.Exception.Message)"
}
