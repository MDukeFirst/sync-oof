$resp = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$env:TENANT_ID/oauth2/v2.0/token" -Body @{grant_type='client_credentials';client_id=$env:CLIENT_ID;client_secret=$env:CLIENT_SECRET;scope='https://graph.microsoft.com/.default'}
Write-Output "DEBUG: token length=$($resp.access_token.Length)"
$uri = "https://graph.microsoft.com/v1.0/groups?`$filter=mail eq '$env:SHARED_MAILBOX'"
Write-Output "DEBUG: calling $uri"
$g = Invoke-RestMethod -Method Get -Uri $uri -Headers @{Authorization = "Bearer $($resp.access_token)"}
Write-Output ("DEBUG: groups returned JSON:\n{0}" -f ($g | ConvertTo-Json -Depth 4))
Write-Output ("DEBUG: groups count = {0}" -f ($g.value.Count))
