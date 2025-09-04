param(
    [Parameter(Mandatory)][ValidateSet('Source','Target')]$TenantType,
    [switch]$UseAppPermissions
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'Config.ps1')

$tokenFile = if ($TenantType -eq 'Source') { Join-Path $Global:Config.RuntimeDir 'Source_Token.json' } else { Join-Path $Global:Config.RuntimeDir 'Target_Token.json' }
$cfgPath   = if ($TenantType -eq 'Source') { Join-Path $Global:Config.RuntimeDir 'Source_Config.json' } else { Join-Path $Global:Config.RuntimeDir 'Target_Config.json' }

if (!(Test-Path $Global:Config.RuntimeDir)) {
    New-Item -ItemType Directory -Path $Global:Config.RuntimeDir -Force | Out-Null
}

$tenantId = $null; $clientId = $null
if (Test-Path $cfgPath) {
    try { $cfg = Get-Content $cfgPath -Raw | ConvertFrom-Json; $tenantId = $cfg.tenantId; $clientId = $cfg.clientId } catch {}
}
if (-not $tenantId) { $tenantId = Read-Host "Enter Azure AD Tenant ID for $TenantType" }
if (-not $clientId) { $clientId = Read-Host "Enter Azure AD App (Client) ID for $TenantType" }

@{ tenantId=$tenantId; clientId=$clientId } | ConvertTo-Json | Set-Content -Path $cfgPath -Encoding UTF8

if ($UseAppPermissions) {
    Write-Log "Using App Permissions for $TenantType..."
    if (-not $Global:Config.CertificateThumbprint -and -not (Test-Path $Global:Config.CertificatePath)) {
        throw "Certificate configuration missing in Config.ps1"
    }
    try {
        $token = Get-AppOnlyToken -TenantId $tenantId -ClientId $clientId
        $tokenData = @{
            access_token = $token
            token_type   = "app_only"
            expires_at   = (Get-Date).AddHours(1).ToFileTimeUtc()
            tenantId     = $tenantId
            clientId     = $clientId
            scope        = $Global:Config.Scope
        }
        $tokenData | ConvertTo-Json -Depth 6 | Set-Content -Path $tokenFile -Encoding UTF8
        Write-Log "$TenantType connected with App Permissions. Token saved: $tokenFile"
        Write-Host "✅ Success. App-only token saved for $TenantType"
    } catch {
        Write-Log "App-only authentication failed: $($_.Exception.Message)" 'ERROR'
        throw
    }
} else {
    Write-Log "Using Delegated Permissions for $TenantType..."
    $delegatedScope = 'offline_access https://outlook.office365.com/EWS.AccessAsUser.All'

    function Get-DeviceCode {
        param([string]$TenantId,[string]$ClientId,[string]$Scope)
        $uri = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/devicecode"
        $body = @{ client_id = $ClientId; scope = $Scope }
        Invoke-RestMethod -Method POST -Uri $uri -Body $body -ContentType 'application/x-www-form-urlencoded'
    }

    function Wait-ForToken {
        param([string]$TenantId,[string]$ClientId,[string]$DeviceCode,[int]$Interval,[int]$TimeoutSec=1200)
        $uri = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"
        $deadline = (Get-Date).AddSeconds($TimeoutSec)
        while ((Get-Date) -lt $deadline) {
            Start-Sleep -Seconds $Interval
            try {
                $body = @{ grant_type = 'urn:ietf:params:oauth:grant-type:device_code'; client_id = $ClientId; device_code = $DeviceCode }
                $tok = Invoke-RestMethod -Method POST -Uri $uri -Body $body -ContentType 'application/x-www-form-urlencoded'
                if ($tok.access_token) { return $tok }
            } catch { if ($_.ErrorDetails.Message -match 'authorization_pending') { continue } }
        }
        return $null
    }

    $dc = Get-DeviceCode -TenantId $tenantId -ClientId $clientId -Scope $delegatedScope
    Write-Host "Go to $($dc.verification_uri) and enter code $($dc.user_code)"
    try { Start-Process $dc.verification_uri | Out-Null } catch {}
    $tok = Wait-ForToken -TenantId $tenantId -ClientId $clientId -DeviceCode $dc.device_code -Interval $dc.interval
    if (-not $tok) { throw "Device code flow timed out." }

    $tok | Add-Member -NotePropertyName "token_type" -NotePropertyValue "delegated"
    $tok | Add-Member -NotePropertyName "tenantId" -NotePropertyValue $tenantId
    $tok | Add-Member -NotePropertyName "clientId" -NotePropertyValue $clientId
    $tok | ConvertTo-Json -Depth 6 | Set-Content -Path $tokenFile -Encoding UTF8
    Write-Log "$TenantType connected with Delegated Permissions. Token saved."
    Write-Host "✅ Success. Delegated token saved for $TenantType"
}
