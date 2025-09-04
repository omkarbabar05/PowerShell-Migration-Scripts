# ==============================
# Core/Config.ps1 (App-Only Certificate Authentication)
# ==============================

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# --------- Global config ---------
$Global:Config = @{
    # Path to EWS DLL
    EwsDllPath = (Join-Path $PSScriptRoot '..\Lib\Microsoft.Exchange.WebServices.dll')

    # OAuth scope for EWS (application permissions)
    Scope = 'https://outlook.office365.com/.default'

    # Certificate-based authentication
    # Using Thumbprint (since this matches your Azure App Registration)
    CertificateThumbprint = "EA327201E45B784E90CC618F475E86A32A1EDCBD"

    # If you want to use PFX file instead, set CertificateThumbprint = $null
    CertificatePath     = $null
    CertificatePassword = $null

    # Folders
    LogDir     = (Join-Path $PSScriptRoot '..\Logs')
    RuntimeDir = (Join-Path $PSScriptRoot '..\Runtime')

    # Token files
    SourceToken = (Join-Path $PSScriptRoot '..\Runtime\Source_Token.json')
    TargetToken = (Join-Path $PSScriptRoot '..\Runtime\Target_Token.json')
}

# ------------------- FUNCTIONS -------------------

function Ensure-EwsDll {
    $dll = $Global:Config.EwsDllPath
    if (-not (Test-Path $dll)) {
        throw "EWS DLL not found: $dll. Place Microsoft.Exchange.WebServices.dll in ..\Lib"
    }
    try { Add-Type -LiteralPath $dll -ErrorAction Stop; return } catch {}
    try { [void][Reflection.Assembly]::UnsafeLoadFrom((Resolve-Path $dll).Path); return }
    catch { throw "Failed to load EWS DLL from $dll. Error: $($_.Exception.Message)" }
}

function Write-Log {
    param([Parameter(Mandatory)][string]$Message,
          [ValidateSet('INFO','WARN','ERROR')][string]$Level = 'INFO')

    if (!(Test-Path $Global:Config.LogDir)) {
        New-Item -ItemType Directory -Path $Global:Config.LogDir | Out-Null
    }
    $log = Join-Path $Global:Config.LogDir ("ews-{0:yyyyMMdd}.log" -f (Get-Date))
    $line = "[{0:yyyy-MM-dd HH:mm:ss}][{1}] {2}" -f (Get-Date), $Level, $Message
    Add-Content -Path $log -Value $line -Encoding UTF8
    Write-Host $line
}

function Get-CertificateAuth {
    param([Parameter(Mandatory)][string]$TenantId,
          [Parameter(Mandatory)][string]$ClientId)

    $cert = $null

    if ($Global:Config.CertificateThumbprint) {
        $cert = Get-ChildItem -Path Cert:\CurrentUser\My |
            Where-Object { $_.Thumbprint -eq $Global:Config.CertificateThumbprint }
        if (-not $cert) {
            $cert = Get-ChildItem -Path Cert:\LocalMachine\My |
                Where-Object { $_.Thumbprint -eq $Global:Config.CertificateThumbprint }
        }
    }

    if (-not $cert -and (Test-Path $Global:Config.CertificatePath)) {
        if ($Global:Config.CertificatePassword) {
            $securePassword = ConvertTo-SecureString $Global:Config.CertificatePassword -AsPlainText -Force
            $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(
                $Global:Config.CertificatePath, $securePassword)
        } else {
            $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(
                $Global:Config.CertificatePath)
        }
    }

    if (-not $cert) { throw "Certificate not found. Configure CertificateThumbprint or CertificatePath." }
    return $cert
}

function Get-AppOnlyToken {
    param([Parameter(Mandatory)][string]$TenantId,
          [Parameter(Mandatory)][string]$ClientId)

    try {
        $cert = Get-CertificateAuth -TenantId $TenantId -ClientId $ClientId

        # Build JWT
        $header = @{ alg = "RS256"; typ = "JWT"; x5t = [Convert]::ToBase64String($cert.GetCertHash()) -replace '\+', '-' -replace '/', '_' -replace '=' } | ConvertTo-Json -Compress
        $payload = @{ aud = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"; iss = $ClientId; sub = $ClientId; jti = [Guid]::NewGuid().ToString(); nbf = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds(); exp = [DateTimeOffset]::UtcNow.AddMinutes(5).ToUnixTimeSeconds() } | ConvertTo-Json -Compress
        $headerBase64 = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($header)) -replace '\+', '-' -replace '/', '_' -replace '='
        $payloadBase64 = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($payload)) -replace '\+', '-' -replace '/', '_' -replace '='
        $dataToSign = "$headerBase64.$payloadBase64"
        $dataBytes = [System.Text.Encoding]::UTF8.GetBytes($dataToSign)

        $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
        $signature = $rsa.SignData($dataBytes, [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
        $signatureBase64 = [Convert]::ToBase64String($signature) -replace '\+', '-' -replace '/', '_' -replace '='

        $jwt = "$dataToSign.$signatureBase64"

        $tokenUri = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"
        $body = @{
            client_id             = $ClientId
            client_assertion_type = "urn:ietf:params:oauth:client-assertion-type:jwt-bearer"
            client_assertion      = $jwt
            scope                 = $Global:Config.Scope
            grant_type            = "client_credentials"
        }
        $response = Invoke-RestMethod -Method POST -Uri $tokenUri -Body $body -ContentType 'application/x-www-form-urlencoded'
        return $response.access_token
    }
    catch {
        Write-Log "Certificate authentication failed: $($_.Exception.Message)" 'ERROR'
        throw
    }
}

function Get-AccessToken {
    param([Parameter(Mandatory)][string]$TokenFile)

    if (!(Test-Path $TokenFile)) { throw "Token file not found: $TokenFile. Run Connect-Tenant.ps1." }
    $tok = Get-Content $TokenFile -Raw | ConvertFrom-Json

    if ($tok.access_token -and $tok.expires_at) {
        $expiryTime = [DateTime]::FromFileTimeUtc($tok.expires_at)
        if ($expiryTime -gt (Get-Date).AddMinutes(5)) { return $tok.access_token }
    }

    if ($Global:Config.CertificateThumbprint -or (Test-Path $Global:Config.CertificatePath)) {
        try {
            $newToken = Get-AppOnlyToken -TenantId $tok.tenantId -ClientId $tok.clientId
            $tok.access_token = $newToken
            $tok.expires_at   = (Get-Date).AddHours(1).ToFileTimeUtc()
            $tok | ConvertTo-Json -Depth 6 | Set-Content -Path $TokenFile -Encoding UTF8
            return $newToken
        } catch {
            Write-Log "App-only token acquisition failed: $($_.Exception.Message)" 'ERROR'
        }
    }

    if ($tok.access_token) { return $tok.access_token }
    throw "Invalid token JSON in $TokenFile (missing access_token)."
}

function New-EwsService {
    param([Parameter(Mandatory)][string]$TokenFile,
          [string]$ImpersonateUser = $null)

    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    Ensure-EwsDll

    $svc = New-Object Microsoft.Exchange.WebServices.Data.ExchangeService([Microsoft.Exchange.WebServices.Data.ExchangeVersion]::Exchange2013_SP1)
    $token = Get-AccessToken -TokenFile $TokenFile
    $svc.Credentials = New-Object Microsoft.Exchange.WebServices.Data.OAuthCredentials($token)
    $svc.Url = 'https://outlook.office365.com/EWS/Exchange.asmx'
    $svc.Timeout = 1000 * 180

    if ($ImpersonateUser) {
        $svc.ImpersonatedUserId = New-Object Microsoft.Exchange.WebServices.Data.ImpersonatedUserId(
            [Microsoft.Exchange.WebServices.Data.ConnectingIdType]::SmtpAddress, $ImpersonateUser)
        Write-Log "Impersonating user: $ImpersonateUser"
    }
    return $svc
}

function Ensure-Folder {
    param(
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Svc,
        [Microsoft.Exchange.WebServices.Data.FolderId]$Parent,
        [string]$DisplayName
    )

    # Look for an existing folder under the parent
    $view = New-Object Microsoft.Exchange.WebServices.Data.FolderView(1000)
    $find = $Svc.FindFolders($Parent, $view)
    $f = $find.Folders | Where-Object { $_.DisplayName -eq $DisplayName } | Select-Object -First 1

    if ($f) {
        return $f.Id
    }

    # Create folder if not found
    $nf = New-Object Microsoft.Exchange.WebServices.Data.Folder($Svc)
    $nf.DisplayName = $DisplayName
    $nf.Save($Parent)
    return $nf.Id
}

