$TenantId = $env:TENANT_ID
$ClientId = $env:CLIENT_ID 
$ClientSecret = $env:CLIENT_SECRET

$GroupId = "f569c3c0-4e4c-4585-8260-3974d5e579c5"  # Company group ID
$AppId = "319b2e00-9741-4e59-aa29-97ad702f9d6b"    # Out of Office app ID

Write-Output "Getting access token..."
$Body = @{ grant_type = "client_credentials"; scope = "https://graph.microsoft.com/.default"; client_id = $ClientId; client_secret = $ClientSecret }
$resp = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" -Body $Body
$Token = $resp.access_token

Write-Output "Getting service principal for app: $AppId"
$spUri = "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$AppId'"
$spResp = Invoke-RestMethod -Method Get -Uri $spUri -Headers @{Authorization = "Bearer $Token"}
if ($spResp.value -and $spResp.value.Count -gt 0) {
    $sp = $spResp.value[0]
    Write-Output "✓ Found service principal: $($sp.displayName) (Object ID: $($sp.id))"
    
    Write-Output "Adding service principal to group as member..."
    $memberBody = @{ "@odata.id" = "https://graph.microsoft.com/v1.0/directoryObjects/$($sp.id)" }
    try {
        Invoke-RestMethod -Method Post -Uri "https://graph.microsoft.com/v1.0/groups/$GroupId/members/`$ref" `
            -Headers @{Authorization = "Bearer $Token"} `
            -Body ($memberBody | ConvertTo-Json) `
            -ContentType "application/json" -ErrorAction Stop
        Write-Output "✓ Successfully added service principal as member"
    } catch {
        Write-Output "✗ Failed to add member: $($_.Exception.Message)"
    }
} else {
    Write-Output "✗ Service principal not found"
}
