$resp = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$env:TENANT_ID/oauth2/v2.0/token" -Body @{grant_type='client_credentials';client_id=$env:CLIENT_ID;client_secret=$env:CLIENT_SECRET;scope='https://graph.microsoft.com/.default'}
$token = $resp.access_token
if (-not $token) { Write-Error "No token"; exit 1 }
$id = 'f569c3c0-4e4c-4585-8260-3974d5e579c5'
$uri = "https://graph.microsoft.com/v1.0/groups/$id/calendar/events"
Write-Output "Calling $uri"
try {
    $r = Invoke-RestMethod -Method Get -Uri $uri -Headers @{ Authorization = "Bearer $token" }
    Write-Output ($r | ConvertTo-Json -Depth 4)
} catch {
    Write-Error "Request failed: $_"
    try {
        $rs = $_.Exception.Response.GetResponseStream()
        if ($rs) { $body = [System.IO.StreamReader]::new($rs).ReadToEnd(); Write-Error "Response body: $body" }
    } catch { }
}
