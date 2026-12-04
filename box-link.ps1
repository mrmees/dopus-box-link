<#
.SYNOPSIS
    Box Shared Link helper for Directory Opus (and CLI use).

.DESCRIPTION
    Resolves local Box Drive file/folder paths to Box item IDs via the Box REST API
    (with a local folder-ID cache for speed) and returns/creates true Box Shared Links.
    Stores OAuth 2.0 credentials and rotating refresh tokens encrypted with Windows DPAPI.

.EXAMPLE
    .\box-link.ps1 -Login
    .\box-link.ps1 -Status
    .\box-link.ps1 -Paths "C:\Users\you\Box\Project\spec.pdf" -CopyToClipboard
#>
[CmdletBinding()]
param(
    [switch]$Login,
    [switch]$Reconfigure,
    [switch]$Status,
    [switch]$ClearCache,

    [string]$ClientId,
    [string]$ClientSecret,

    [string[]]$Paths,
    [string]$InputFile,
    [string]$BoxRoot,

    [ValidateSet("default", "company", "collaborators", "open")]
    [string]$Access = "default",

    [switch]$ForceAccess,
    [switch]$Direct,
    [switch]$CopyToClipboard,

    [string]$OutputFile,
    [string]$SimpleOutputFile
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# Windows PowerShell 5.1 defaults to TLS 1.0 unless TLS 1.2 is explicitly enabled.
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

Add-Type -AssemblyName System.Security
Add-Type -AssemblyName System.Web

$script:AppDir = Join-Path $env:LOCALAPPDATA "DOpusBoxLink"
$script:AuthPath = Join-Path $script:AppDir "auth.json"
$script:CachePath = Join-Path $script:AppDir "folder-cache.json"
$script:RedirectPort = 8765
$script:RedirectUri = "http://localhost:$($script:RedirectPort)/callback"
$script:Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

# ---------------------------------------------------------------------------
# Utility helpers
# ---------------------------------------------------------------------------

function Ensure-AppDir {
    if (-not (Test-Path -LiteralPath $script:AppDir)) {
        New-Item -ItemType Directory -Path $script:AppDir -Force | Out-Null
    }
}

function Write-Utf8File {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Content
    )
    $parent = Split-Path -Parent $Path
    if ($parent -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
    [System.IO.File]::WriteAllText($Path, $Content, $script:Utf8NoBom)
}

function Read-Utf8File {
    param([Parameter(Mandatory = $true)][string]$Path)
    return [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
}

function Protect-SecretString {
    param([string]$PlainText)
    if ([string]::IsNullOrEmpty($PlainText)) { return "" }
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($PlainText)
    $protected = [System.Security.Cryptography.ProtectedData]::Protect(
        $bytes,
        $null,
        [System.Security.Cryptography.DataProtectionScope]::CurrentUser
    )
    return [Convert]::ToBase64String($protected)
}

function Unprotect-SecretString {
    param([string]$CipherBase64)
    if ([string]::IsNullOrEmpty($CipherBase64)) { return "" }
    $protected = [Convert]::FromBase64String($CipherBase64)
    $bytes = [System.Security.Cryptography.ProtectedData]::Unprotect(
        $protected,
        $null,
        [System.Security.Cryptography.DataProtectionScope]::CurrentUser
    )
    return [System.Text.Encoding]::UTF8.GetString($bytes)
}

function Resolve-BoxRoot {
    param([string]$OverrideRoot)

    if (-not [string]::IsNullOrWhiteSpace($OverrideRoot)) {
        return ([System.IO.Path]::GetFullPath($OverrideRoot)).TrimEnd('\')
    }

    # Check Box Drive custom folder location in registry if present
    try {
        $regPath = "HKCU:\Software\Box\Box\preferences"
        if (Test-Path $regPath) {
            $props = Get-ItemProperty -Path $regPath -ErrorAction SilentlyContinue
            if ($props -and $props.PSObject.Properties["sync_directory_path"] -and -not [string]::IsNullOrWhiteSpace($props.sync_directory_path)) {
                return ([System.IO.Path]::GetFullPath($props.sync_directory_path)).TrimEnd('\')
            }
        }
    } catch {
        # Fall back to default
    }

    return ([System.IO.Path]::GetFullPath((Join-Path $env:USERPROFILE "Box"))).TrimEnd('\')
}

function Sanitize-Line {
    param([string]$Value)
    if ($null -eq $Value) { return "" }
    return ($Value -replace "[\r\n]+", " ").Trim()
}

function Write-ResultOutputs {
    param(
        [hashtable]$Payload
    )

    if (-not [string]::IsNullOrWhiteSpace($OutputFile)) {
        $json = $Payload | ConvertTo-Json -Depth 10
        Write-Utf8File -Path $OutputFile -Content $json
    }

    if (-not [string]::IsNullOrWhiteSpace($SimpleOutputFile)) {
        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add("OK=$(if ($Payload.ok) { '1' } else { '0' })")
        $lines.Add("NEEDS_LOGIN=$(if ($Payload.needs_login) { '1' } else { '0' })")
        $lines.Add("ERROR=$(Sanitize-Line $Payload.error)")

        $results = @($Payload.results)
        $lines.Add("COUNT=$($results.Count)")
        for ($i = 0; $i -lt $results.Count; $i++) {
            $r = $results[$i]
            $lines.Add("ITEM_${i}_PATH=$(Sanitize-Line $r.path)")
            $lines.Add("ITEM_${i}_NAME=$(Sanitize-Line $r.name)")
            $lines.Add("ITEM_${i}_TYPE=$(Sanitize-Line $r.type)")
            $lines.Add("ITEM_${i}_ID=$(Sanitize-Line $r.id)")
            $lines.Add("ITEM_${i}_URL=$(Sanitize-Line $r.url)")
            $lines.Add("ITEM_${i}_WEB_URL=$(Sanitize-Line $r.web_url)")
            $lines.Add("ITEM_${i}_CREATED=$(if ($r.created) { '1' } else { '0' })")
            $lines.Add("ITEM_${i}_ACCESS=$(Sanitize-Line $r.access)")
            $lines.Add("ITEM_${i}_ERROR=$(Sanitize-Line $r.error)")
        }

        Write-Utf8File -Path $SimpleOutputFile -Content ($lines -join "`r`n")
    }
}

# ---------------------------------------------------------------------------
# Auth persistence & OAuth 2.0
# ---------------------------------------------------------------------------

function Load-AuthState {
    if (-not (Test-Path -LiteralPath $script:AuthPath)) {
        return $null
    }
    $raw = Read-Utf8File -Path $script:AuthPath
    $obj = $raw | ConvertFrom-Json
    return @{
        client_id     = [string]$obj.client_id
        client_secret = Unprotect-SecretString ([string]$obj.client_secret_dpapi)
        access_token  = Unprotect-SecretString ([string]$obj.access_token_dpapi)
        refresh_token = Unprotect-SecretString ([string]$obj.refresh_token_dpapi)
        expires_at    = [string]$obj.expires_at
    }
}

function Save-AuthState {
    param([hashtable]$State)
    Ensure-AppDir
    $diskObj = [ordered]@{
        client_id           = [string]$State.client_id
        client_secret_dpapi = Protect-SecretString ([string]$State.client_secret)
        access_token_dpapi  = Protect-SecretString ([string]$State.access_token)
        refresh_token_dpapi = Protect-SecretString ([string]$State.refresh_token)
        expires_at          = [string]$State.expires_at
        updated_at          = [DateTimeOffset]::UtcNow.ToString("o")
    }
    Write-Utf8File -Path $script:AuthPath -Content ($diskObj | ConvertTo-Json -Depth 5)
}

function Get-HttpErrorDetails {
    param([System.Management.Automation.ErrorRecord]$ErrorRecord)

    $statusCode = 0
    $body = ""
    $ex = $ErrorRecord.Exception

    if ($ex -and $ex.PSObject.Properties["Response"] -and $null -ne $ex.Response) {
        try {
            $statusCode = [int]$ex.Response.StatusCode
        } catch {
            $statusCode = 0
        }
        try {
            $stream = $ex.Response.GetResponseStream()
            if ($null -ne $stream) {
                $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8)
                $body = $reader.ReadToEnd()
                $reader.Dispose()
            }
        } catch {
            $body = ""
        }
    }

    $boxCode = ""
    $boxMessage = ""
    if (-not [string]::IsNullOrWhiteSpace($body)) {
        try {
            $parsed = $body | ConvertFrom-Json
            if ($parsed.PSObject.Properties["code"]) { $boxCode = [string]$parsed.code }
            elseif ($parsed.PSObject.Properties["error"]) { $boxCode = [string]$parsed.error }

            if ($parsed.PSObject.Properties["message"]) { $boxMessage = [string]$parsed.message }
            elseif ($parsed.PSObject.Properties["error_description"]) { $boxMessage = [string]$parsed.error_description }
        } catch {
            $boxMessage = $body
        }
    }

    if ([string]::IsNullOrWhiteSpace($boxMessage)) {
        $boxMessage = $ex.Message
    }

    return @{
        status_code = $statusCode
        code        = $boxCode
        message     = $boxMessage
        raw_body    = $body
    }
}

function Invoke-BoxTokenRequest {
    param([hashtable]$FormFields)

    $pairs = New-Object System.Collections.Generic.List[string]
    foreach ($k in $FormFields.Keys) {
        $pairs.Add("$([Uri]::EscapeDataString($k))=$([Uri]::EscapeDataString([string]$FormFields[$k]))")
    }
    $body = $pairs -join "&"

    try {
        return Invoke-RestMethod `
            -Uri "https://api.box.com/oauth2/token" `
            -Method Post `
            -ContentType "application/x-www-form-urlencoded" `
            -Body $body
    } catch {
        $err = Get-HttpErrorDetails $_
        $msg = "Box OAuth error (HTTP $($err.status_code)"
        if ($err.code) { $msg += ", $($err.code)" }
        $msg += "): $($err.message)"
        $ex = New-Object System.Exception($msg)
        $ex.Data["BoxCode"] = $err.code
        $ex.Data["StatusCode"] = $err.status_code
        throw $ex
    }
}

function Refresh-BoxToken {
    param([hashtable]$AuthState)

    if ([string]::IsNullOrWhiteSpace($AuthState.refresh_token)) {
        $ex = New-Object System.Exception("No refresh token saved. Please log in to Box again.")
        $ex.Data["NeedsLogin"] = $true
        throw $ex
    }

    try {
        $resp = Invoke-BoxTokenRequest @{
            grant_type    = "refresh_token"
            refresh_token = $AuthState.refresh_token
            client_id     = $AuthState.client_id
            client_secret = $AuthState.client_secret
        }
    } catch {
        $code = $_.Exception.Data["BoxCode"]
        $status = $_.Exception.Data["StatusCode"]
        if ($code -eq "invalid_grant" -or $status -eq 400 -or $status -eq 401) {
            $ex = New-Object System.Exception("Box session expired or revoked ($($_.Exception.Message)). Please log in again.")
            $ex.Data["NeedsLogin"] = $true
            throw $ex
        }
        throw
    }

    $expiresIn = 3600
    if ($resp.PSObject.Properties["expires_in"] -and $resp.expires_in) {
        $expiresIn = [int]$resp.expires_in
    }

    $AuthState.access_token = [string]$resp.access_token
    if ($resp.PSObject.Properties["refresh_token"] -and -not [string]::IsNullOrWhiteSpace($resp.refresh_token)) {
        $AuthState.refresh_token = [string]$resp.refresh_token
    }
    $AuthState.expires_at = [DateTimeOffset]::UtcNow.AddSeconds($expiresIn).ToString("o")

    # Persist immediately because Box rotates refresh tokens on every refresh
    Save-AuthState -State $AuthState
    return $AuthState
}

function Get-ValidAuthState {
    $state = Load-AuthState
    if ($null -eq $state -or [string]::IsNullOrWhiteSpace($state.client_id) -or [string]::IsNullOrWhiteSpace($state.client_secret)) {
        $ex = New-Object System.Exception("Box is not configured yet. Run 'box-link.ps1 -Login' (or BoxLinkLogin in Directory Opus).")
        $ex.Data["NeedsLogin"] = $true
        throw $ex
    }

    if ([string]::IsNullOrWhiteSpace($state.access_token)) {
        return Refresh-BoxToken -AuthState $state
    }

    $needsRefresh = $true
    if (-not [string]::IsNullOrWhiteSpace($state.expires_at)) {
        $parsed = [DateTimeOffset]::MinValue
        if ([DateTimeOffset]::TryParse($state.expires_at, [ref]$parsed)) {
            if ($parsed -gt [DateTimeOffset]::UtcNow.AddMinutes(2)) {
                $needsRefresh = $false
            }
        }
    }

    if ($needsRefresh) {
        return Refresh-BoxToken -AuthState $state
    }

    return $state
}

function Invoke-BoxApi {
    param(
        [Parameter(Mandatory = $true)][hashtable]$AuthState,
        [Parameter(Mandatory = $true)][string]$Method,
        [Parameter(Mandatory = $true)][string]$Uri,
        [object]$BodyObject = $null,
        [switch]$AllowNotFound
    )

    for ($attempt = 0; $attempt -lt 2; $attempt++) {
        $headers = @{
            "Authorization" = "Bearer $($AuthState.access_token)"
        }

        $params = @{
            Uri     = $Uri
            Method  = $Method
            Headers = $headers
        }

        if ($null -ne $BodyObject) {
            $jsonBody = $BodyObject | ConvertTo-Json -Depth 10 -Compress
            $params["ContentType"] = "application/json; charset=utf-8"
            $params["Body"] = [System.Text.Encoding]::UTF8.GetBytes($jsonBody)
        }

        try {
            return Invoke-RestMethod @params
        } catch {
            $err = Get-HttpErrorDetails $_
            if ($err.status_code -eq 401 -and $attempt -eq 0) {
                $null = Refresh-BoxToken -AuthState $AuthState
                continue
            }
            if ($AllowNotFound -and $err.status_code -eq 404) {
                return $null
            }
            $msg = "Box API error (HTTP $($err.status_code)"
            if ($err.code) { $msg += ", $($err.code)" }
            $msg += "): $($err.message)"
            throw (New-Object System.Exception($msg))
        }
    }
}

function Start-LocalCallbackCapture {
    param(
        [int]$Port,
        [string]$ExpectedState,
        [int]$TimeoutSeconds = 180
    )

    $listeners = New-Object System.Collections.Generic.List[System.Net.Sockets.TcpListener]

    $v4 = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $Port)
    $v4.Start()
    $listeners.Add($v4)

    try {
        $v6 = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::IPv6Loopback, $Port)
        $v6.Start()
        $listeners.Add($v6)
    } catch {
        # IPv6 loopback optional
    }

    try {
        $deadline = [DateTime]::UtcNow.AddSeconds($TimeoutSeconds)

        while ([DateTime]::UtcNow -lt $deadline) {
            $client = $null
            foreach ($listener in $listeners) {
                if ($listener.Pending()) {
                    $client = $listener.AcceptTcpClient()
                    break
                }
            }

            if ($null -eq $client) {
                Start-Sleep -Milliseconds 100
                continue
            }

            try {
                $client.ReceiveTimeout = 5000
                $stream = $client.GetStream()
                $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::ASCII, $false, 4096, $true)
                $requestLine = $reader.ReadLine()

                # Drain headers
                while ($true) {
                    $hdr = $reader.ReadLine()
                    if ([string]::IsNullOrEmpty($hdr)) { break }
                }

                if ([string]::IsNullOrWhiteSpace($requestLine)) {
                    continue
                }

                $parts = $requestLine.Split(' ')
                if ($parts.Length -lt 2) { continue }
                $target = $parts[1]

                if (-not $target.StartsWith("/callback", [System.StringComparison]::OrdinalIgnoreCase)) {
                    $resp404 = "HTTP/1.1 404 Not Found`r`nContent-Length: 0`r`nConnection: close`r`n`r`n"
                    $b404 = [System.Text.Encoding]::ASCII.GetBytes($resp404)
                    $stream.Write($b404, 0, $b404.Length)
                    continue
                }

                $fullUri = New-Object System.Uri("http://localhost:$Port$target")
                $qs = [System.Web.HttpUtility]::ParseQueryString($fullUri.Query)
                $code = $qs["code"]
                $state = $qs["state"]
                $oauthErr = $qs["error"]
                $oauthErrDesc = $qs["error_description"]

                if (-not [string]::IsNullOrWhiteSpace($oauthErr)) {
                    $html = "<html><body style='font-family:Segoe UI,sans-serif;padding:24px'><h2>Box login failed</h2><p>$([System.Web.HttpUtility]::HtmlEncode($oauthErr)): $([System.Web.HttpUtility]::HtmlEncode($oauthErrDesc))</p></body></html>"
                    $htmlBytes = [System.Text.Encoding]::UTF8.GetBytes($html)
                    $hdrBytes = [System.Text.Encoding]::ASCII.GetBytes("HTTP/1.1 400 Bad Request`r`nContent-Type: text/html; charset=utf-8`r`nContent-Length: $($htmlBytes.Length)`r`nConnection: close`r`n`r`n")
                    $stream.Write($hdrBytes, 0, $hdrBytes.Length)
                    $stream.Write($htmlBytes, 0, $htmlBytes.Length)
                    throw "Box authorization denied: $oauthErr ($oauthErrDesc)"
                }

                if ($state -ne $ExpectedState) {
                    $html = "<html><body style='font-family:Segoe UI,sans-serif;padding:24px'><h2>Invalid OAuth state</h2><p>Please retry login.</p></body></html>"
                    $htmlBytes = [System.Text.Encoding]::UTF8.GetBytes($html)
                    $hdrBytes = [System.Text.Encoding]::ASCII.GetBytes("HTTP/1.1 400 Bad Request`r`nContent-Type: text/html; charset=utf-8`r`nContent-Length: $($htmlBytes.Length)`r`nConnection: close`r`n`r`n")
                    $stream.Write($hdrBytes, 0, $hdrBytes.Length)
                    $stream.Write($htmlBytes, 0, $htmlBytes.Length)
                    throw "OAuth state mismatch."
                }

                if ([string]::IsNullOrWhiteSpace($code)) {
                    throw "Box callback did not include an authorization code."
                }

                $okHtml = "<html><body style='font-family:Segoe UI,sans-serif;padding:24px'><h2>Box connected!</h2><p>Directory Opus Box Link is authorized. You can close this tab.</p></body></html>"
                $okBytes = [System.Text.Encoding]::UTF8.GetBytes($okHtml)
                $okHdr = [System.Text.Encoding]::ASCII.GetBytes("HTTP/1.1 200 OK`r`nContent-Type: text/html; charset=utf-8`r`nContent-Length: $($okBytes.Length)`r`nConnection: close`r`n`r`n")
                $stream.Write($okHdr, 0, $okHdr.Length)
                $stream.Write($okBytes, 0, $okBytes.Length)
                $stream.Flush()

                return $code
            } finally {
                $client.Close()
            }
        }

        throw "Timed out waiting for Box OAuth callback after $TimeoutSeconds seconds."
    } finally {
        foreach ($listener in $listeners) {
            try { $listener.Stop() } catch {}
        }
    }
}

function Invoke-BoxLogin {
    $existing = $null
    try { $existing = Load-AuthState } catch {}

    $cid = $ClientId
    $csec = $ClientSecret

    if (-not $Reconfigure -and $null -ne $existing) {
        if ([string]::IsNullOrWhiteSpace($cid)) { $cid = $existing.client_id }
        if ([string]::IsNullOrWhiteSpace($csec)) { $csec = $existing.client_secret }
    }

    if ([string]::IsNullOrWhiteSpace($cid)) {
        $cid = (Read-Host "Enter your Box App Client ID").Trim()
    }
    if ([string]::IsNullOrWhiteSpace($cid)) {
        throw "Client ID is required."
    }

    if ([string]::IsNullOrWhiteSpace($csec)) {
        $secInput = Read-Host "Enter your Box App Client Secret" -AsSecureString
        $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($secInput)
        try {
            $csec = ([System.Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr)).Trim()
        } finally {
            [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
        }
    }
    if ([string]::IsNullOrWhiteSpace($csec)) {
        throw "Client Secret is required."
    }

    $stateToken = [Guid]::NewGuid().ToString("N")
    $authUrl = "https://account.box.com/api/oauth2/authorize" +
        "?response_type=code" +
        "&client_id=$([Uri]::EscapeDataString($cid))" +
        "&redirect_uri=$([Uri]::EscapeDataString($script:RedirectUri))" +
        "&state=$([Uri]::EscapeDataString($stateToken))"

    Write-Host ""
    Write-Host "Opening your browser to authorize Box..." -ForegroundColor Cyan
    Write-Host "If it does not open automatically, visit:"
    Write-Host "  $authUrl"
    Write-Host ""
    Write-Host "Waiting for callback on $($script:RedirectUri) ..."

    Start-Process $authUrl | Out-Null

    $code = Start-LocalCallbackCapture -Port $script:RedirectPort -ExpectedState $stateToken -TimeoutSeconds 180

    Write-Host "Exchanging authorization code for tokens..." -ForegroundColor Cyan
    $resp = Invoke-BoxTokenRequest @{
        grant_type    = "authorization_code"
        code          = $code
        client_id     = $cid
        client_secret = $csec
        redirect_uri  = $script:RedirectUri
    }

    $expiresIn = 3600
    if ($resp.PSObject.Properties["expires_in"] -and $resp.expires_in) {
        $expiresIn = [int]$resp.expires_in
    }

    $authState = @{
        client_id     = $cid
        client_secret = $csec
        access_token  = [string]$resp.access_token
        refresh_token = [string]$resp.refresh_token
        expires_at    = [DateTimeOffset]::UtcNow.AddSeconds($expiresIn).ToString("o")
    }
    Save-AuthState -State $authState

    $me = Invoke-BoxApi -AuthState $authState -Method Get -Uri "https://api.box.com/2.0/users/me?fields=id,name,login"
    Write-Host ""
    Write-Host "Logged in as $($me.name) ($($me.login))." -ForegroundColor Green
    Write-Host "Encrypted credentials saved to: $($script:AuthPath)"
}

# ---------------------------------------------------------------------------
# Folder-ID cache & Box path resolution
# ---------------------------------------------------------------------------

function Load-FolderCache {
    $cache = @{}
    if (-not (Test-Path -LiteralPath $script:CachePath)) {
        return $cache
    }
    try {
        $raw = Read-Utf8File -Path $script:CachePath
        $obj = $raw | ConvertFrom-Json
        if ($null -ne $obj) {
            foreach ($prop in $obj.PSObject.Properties) {
                $cache[$prop.Name] = [string]$prop.Value
            }
        }
    } catch {
        # Ignore corrupted cache
    }
    return $cache
}

function Save-FolderCache {
    param([hashtable]$Cache)
    try {
        Ensure-AppDir
        Write-Utf8File -Path $script:CachePath -Content ($Cache | ConvertTo-Json -Depth 3)
    } catch {
        # Cache write failure is non-fatal
    }
}

function Find-ChildInBoxFolder {
    param(
        [hashtable]$AuthState,
        [string]$ParentFolderId,
        [string]$ChildName,
        [string]$ExpectedType = ""
    )

    $marker = ""
    while ($true) {
        $uri = "https://api.box.com/2.0/folders/$ParentFolderId/items?fields=id,name,type,shared_link&usemarker=true&limit=1000"
        if (-not [string]::IsNullOrEmpty($marker)) {
            $uri += "&marker=$([Uri]::EscapeDataString($marker))"
        }

        $page = Invoke-BoxApi -AuthState $AuthState -Method Get -Uri $uri -AllowNotFound
        if ($null -eq $page) {
            return @{ folder_missing = $true; item = $null }
        }

        foreach ($entry in @($page.entries)) {
            if ([string]::Equals([string]$entry.name, $ChildName, [System.StringComparison]::OrdinalIgnoreCase)) {
                if ([string]::IsNullOrEmpty($ExpectedType) -or [string]::Equals([string]$entry.type, $ExpectedType, [System.StringComparison]::OrdinalIgnoreCase)) {
                    return @{ folder_missing = $false; item = $entry }
                }
            }
        }

        if ($page.PSObject.Properties["next_marker"] -and -not [string]::IsNullOrWhiteSpace([string]$page.next_marker)) {
            $marker = [string]$page.next_marker
        } else {
            break
        }
    }

    return @{ folder_missing = $false; item = $null }
}

function Resolve-BoxItemFromRelativePath {
    param(
        [hashtable]$AuthState,
        [hashtable]$FolderCache,
        [string[]]$Segments,
        [bool]$IsLocalDir
    )

    $expectedLeafType = if ($IsLocalDir) { "folder" } else { "file" }

    # Fast path 1: If target is a folder and already cached, verify directly with 1 GET call
    if ($IsLocalDir) {
        $fullKey = ($Segments -join "/").ToLowerInvariant()
        if ($FolderCache.ContainsKey($fullKey)) {
            $cachedId = $FolderCache[$fullKey]
            $folderObj = Invoke-BoxApi -AuthState $AuthState -Method Get -Uri "https://api.box.com/2.0/folders/${cachedId}?fields=id,name,type,shared_link" -AllowNotFound
            if ($null -ne $folderObj -and [string]::Equals([string]$folderObj.name, $Segments[-1], [System.StringComparison]::OrdinalIgnoreCase)) {
                return $folderObj
            }
            $FolderCache.Remove($fullKey)
        }
    }

    # Fast path 2: Walk down from the deepest cached ancestor folder
    $startIndex = 0
    $currentFolderId = "0"

    if ($Segments.Length -gt 1) {
        for ($depth = $Segments.Length - 1; $depth -ge 1; $depth--) {
            $ancestorKey = (($Segments[0..($depth - 1)]) -join "/").ToLowerInvariant()
            if ($FolderCache.ContainsKey($ancestorKey)) {
                $currentFolderId = $FolderCache[$ancestorKey]
                $startIndex = $depth
                break
            }
        }
    }

    $usedCache = ($startIndex -gt 0)

    for ($pass = 0; $pass -lt 2; $pass++) {
        $failedOnCache = $false

        for ($i = $startIndex; $i -lt $Segments.Length; $i++) {
            $seg = $Segments[$i]
            $isLast = ($i -eq ($Segments.Length - 1))
            $wantType = if ($isLast) { $expectedLeafType } else { "folder" }

            $lookup = Find-ChildInBoxFolder `
                -AuthState $AuthState `
                -ParentFolderId $currentFolderId `
                -ChildName $seg `
                -ExpectedType $wantType

            if ($null -ne $lookup.item) {
                $item = $lookup.item
                if ($item.type -eq "folder") {
                    $key = (($Segments[0..$i]) -join "/").ToLowerInvariant()
                    $FolderCache[$key] = [string]$item.id
                }
                if ($isLast) {
                    return $item
                }
                $currentFolderId = [string]$item.id
            } else {
                # If we started from a cached folder ID, invalidate stale cache and retry cleanly from root "0"
                if ($usedCache -and $pass -eq 0) {
                    for ($d = $startIndex; $d -ge 1; $d--) {
                        $staleKey = (($Segments[0..($d - 1)]) -join "/").ToLowerInvariant()
                        $FolderCache.Remove($staleKey)
                    }
                    $currentFolderId = "0"
                    $startIndex = 0
                    $usedCache = $false
                    $failedOnCache = $true
                    break
                }

                $partialPath = ($Segments[0..$i]) -join "\"
                throw "Item not found in Box cloud: '$partialPath'. If it was just created, wait a moment for Box Drive to finish syncing."
            }
        }

        if (-not $failedOnCache) {
            break
        }
    }

    throw "Could not resolve Box item for path '$($Segments -join '\')'."
}

function Get-OrCreate-BoxSharedLink {
    param(
        [hashtable]$AuthState,
        [object]$BoxItem,
        [string]$RequestedAccess,
        [switch]$ForceAccessLevel,
        [switch]$DirectUrlOnly
    )

    $itemType = [string]$BoxItem.type
    $itemId = [string]$BoxItem.id
    $webUrl = if ($itemType -eq "folder") { "https://app.box.com/folder/$itemId" } else { "https://app.box.com/file/$itemId" }

    if ($DirectUrlOnly) {
        return @{
            url     = $webUrl
            web_url = $webUrl
            created = $false
            access  = "direct"
        }
    }

    $existingLink = $null
    if ($BoxItem.PSObject.Properties["shared_link"] -and $null -ne $BoxItem.shared_link) {
        if ($BoxItem.shared_link.PSObject.Properties["url"] -and -not [string]::IsNullOrWhiteSpace([string]$BoxItem.shared_link.url)) {
            $existingLink = $BoxItem.shared_link
        }
    }

    # Reuse existing shared link unless the caller explicitly forced a different access level
    if ($null -ne $existingLink -and -not $ForceAccessLevel) {
        $existingAccess = ""
        if ($existingLink.PSObject.Properties["access"]) {
            $existingAccess = [string]$existingLink.access
        }
        return @{
            url     = [string]$existingLink.url
            web_url = $webUrl
            created = $false
            access  = $existingAccess
        }
    }

    $endpointType = if ($itemType -eq "folder") { "folders" } else { "files" }
    $uri = "https://api.box.com/2.0/$endpointType/${itemId}?fields=id,name,type,shared_link"

    $sharedLinkPayload = @{}
    if ($RequestedAccess -ne "default") {
        $sharedLinkPayload["access"] = $RequestedAccess
    }

    $updated = Invoke-BoxApi -AuthState $AuthState -Method Put -Uri $uri -BodyObject @{ shared_link = $sharedLinkPayload }

    if ($null -eq $updated -or -not $updated.PSObject.Properties["shared_link"] -or $null -eq $updated.shared_link -or [string]::IsNullOrWhiteSpace([string]$updated.shared_link.url)) {
        throw "Box API did not return a shared link for '$($BoxItem.name)'."
    }

    $effectiveAccess = ""
    if ($updated.shared_link.PSObject.Properties["access"]) {
        $effectiveAccess = [string]$updated.shared_link.access
    }

    return @{
        url     = [string]$updated.shared_link.url
        web_url = $webUrl
        created = ($null -eq $existingLink)
        access  = $effectiveAccess
    }
}

# ---------------------------------------------------------------------------
# Main entrypoint
# ---------------------------------------------------------------------------

try {
    if ($ClearCache) {
        if (Test-Path -LiteralPath $script:CachePath) {
            Remove-Item -LiteralPath $script:CachePath -Force
        }
        $msg = "Cleared Box folder cache."
        Write-ResultOutputs @{ ok = $true; needs_login = $false; error = ""; results = @() }
        if (-not $OutputFile -and -not $SimpleOutputFile) {
            Write-Host $msg -ForegroundColor Green
        }
        exit 0
    }

    if ($Login) {
        Invoke-BoxLogin
        exit 0
    }

    if ($Status) {
        $auth = Get-ValidAuthState
        $me = Invoke-BoxApi -AuthState $auth -Method Get -Uri "https://api.box.com/2.0/users/me?fields=id,name,login"
        $root = Resolve-BoxRoot -OverrideRoot $BoxRoot
        Write-Host "Authenticated as: $($me.name) ($($me.login))" -ForegroundColor Green
        Write-Host "Detected Box root: $root"
        Write-Host "Auth file: $($script:AuthPath)"
        Write-Host "Cache file: $($script:CachePath)"
        exit 0
    }

    # Gather input paths
    $allPaths = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrWhiteSpace($InputFile)) {
        if (-not (Test-Path -LiteralPath $InputFile)) {
            throw "Input file not found: $InputFile"
        }
        $rawLines = (Read-Utf8File -Path $InputFile) -split "`r?`n"
        foreach ($line in $rawLines) {
            $trimmed = $line.Trim()
            if (-not [string]::IsNullOrEmpty($trimmed)) {
                $allPaths.Add($trimmed)
            }
        }
    }
    if ($null -ne $Paths) {
        foreach ($p in $Paths) {
            if (-not [string]::IsNullOrWhiteSpace($p)) {
                $allPaths.Add($p.Trim())
            }
        }
    }

    if ($allPaths.Count -eq 0) {
        throw "No file or folder paths provided. Use -Paths, -InputFile, -Login, or -Status."
    }

    $resolvedRoot = Resolve-BoxRoot -OverrideRoot $BoxRoot
    $rootPrefix = $resolvedRoot + "\"

    $authState = Get-ValidAuthState
    $folderCache = Load-FolderCache
    $results = New-Object System.Collections.Generic.List[hashtable]
    $hasError = $false
    $firstError = ""

    foreach ($rawPath in $allPaths) {
        $fullPath = ([System.IO.Path]::GetFullPath($rawPath)).TrimEnd('\')

        if ([string]::Equals($fullPath, $resolvedRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
            $errMsg = "Cannot create a shared link for the top-level Box root folder itself."
            $hasError = $true
            if (-not $firstError) { $firstError = $errMsg }
            $results.Add(@{
                path = $fullPath; name = "Box"; type = "folder"; id = "0"
                url = ""; web_url = "https://app.box.com/folder/0"; created = $false; access = ""; error = $errMsg
            })
            continue
        }

        if (-not $fullPath.StartsWith($rootPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
            $errMsg = "Path is not inside Box folder '$resolvedRoot': $fullPath"
            $hasError = $true
            if (-not $firstError) { $firstError = $errMsg }
            $results.Add(@{
                path = $fullPath; name = (Split-Path -Leaf $fullPath); type = ""; id = ""
                url = ""; web_url = ""; created = $false; access = ""; error = $errMsg
            })
            continue
        }

        $rel = $fullPath.Substring($rootPrefix.Length)
        $segments = @($rel.Split('\') | Where-Object { -not [string]::IsNullOrEmpty($_) })
        $isDir = Test-Path -LiteralPath $fullPath -PathType Container

        try {
            $boxItem = Resolve-BoxItemFromRelativePath `
                -AuthState $authState `
                -FolderCache $folderCache `
                -Segments $segments `
                -IsLocalDir $isDir

            $linkInfo = Get-OrCreate-BoxSharedLink `
                -AuthState $authState `
                -BoxItem $boxItem `
                -RequestedAccess $Access `
                -ForceAccessLevel:$ForceAccess `
                -DirectUrlOnly:$Direct

            $results.Add(@{
                path    = $fullPath
                name    = [string]$boxItem.name
                type    = [string]$boxItem.type
                id      = [string]$boxItem.id
                url     = [string]$linkInfo.url
                web_url = [string]$linkInfo.web_url
                created = [bool]$linkInfo.created
                access  = [string]$linkInfo.access
                error   = ""
            })
        } catch {
            $errMsg = $_.Exception.Message
            $hasError = $true
            if (-not $firstError) { $firstError = $errMsg }
            $results.Add(@{
                path = $fullPath; name = (Split-Path -Leaf $fullPath); type = $(if ($isDir) { "folder" } else { "file" }); id = ""
                url = ""; web_url = ""; created = $false; access = ""; error = $errMsg
            })
        }
    }

    Save-FolderCache -Cache $folderCache

    $successUrls = @($results | Where-Object { -not [string]::IsNullOrWhiteSpace($_.url) } | ForEach-Object { $_.url })
    $overallOk = ($successUrls.Count -gt 0 -and -not $hasError)

    $payload = @{
        ok          = $overallOk
        needs_login = $false
        error       = $firstError
        results     = $results.ToArray()
    }

    Write-ResultOutputs -Payload $payload

    if ($CopyToClipboard -and $successUrls.Count -gt 0) {
        ($successUrls -join "`r`n") | Set-Clipboard
    }

    if (-not $OutputFile -and -not $SimpleOutputFile) {
        foreach ($r in $results) {
            if ($r.error) {
                Write-Error "$($r.path): $($r.error)"
            } else {
                Write-Output $r.url
            }
        }
    }

    if ($overallOk) { exit 0 } else { exit 1 }
} catch {
    $needsLogin = $false
    if ($_.Exception -and $_.Exception.Data -and $_.Exception.Data["NeedsLogin"]) {
        $needsLogin = $true
    }
    $errMsg = $_.Exception.Message

    Write-ResultOutputs @{
        ok          = $false
        needs_login = $needsLogin
        error       = $errMsg
        results     = @()
    }

    if (-not $OutputFile -and -not $SimpleOutputFile) {
        Write-Error $errMsg
    }

    if ($needsLogin) { exit 2 } else { exit 1 }
}
