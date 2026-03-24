$resp = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$env:TENANT_ID/oauth2/v2.0/token" -Body @{grant_type='client_credentials';client_id=$env:CLIENT_ID;client_secret=$env:CLIENT_SECRET;scope='https://graph.microsoft.com/.default'}
$tok = $resp.access_token
if (-not $tok) { Write-Error "No access token received"; exit 1 }
$payload = $tok.Split('.')[1]
$pad = (4 - ($payload.Length % 4)) % 4
if ($pad -gt 0) { $payload += '=' * $pad }
$json = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($payload))
$obj = $json | ConvertFrom-Json
Write-Output ($obj | ConvertTo-Json -Depth 5)
if ($obj.roles) { Write-Output "roles: $($obj.roles -join ', ')" } else { Write-Output "roles: (none)" }
