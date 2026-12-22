#requires -Version 5.1
<#
  DriveApi.ps1 - Client mínim de Google Drive (REST API) per al PC, SENSE
  Google Drive d'escriptori. S'autentica amb un "refresh token" (OAuth
  d'aplicació d'escriptori), de manera que tot són crides HTTPS normals.

  L'autorització única es fa amb Authorize-Drive.ps1, que desa les credencials
  a:  %LOCALAPPDATA%\InformesCornella\drive-credencials.json
  (fora del repositori; el secret i el refresh token XIFRATS amb DPAPI per a
  aquest usuari del Windows, Xifrat.ps1; NO s'ha de pujar mai a GitHub).

  Aquest fitxer NOMÉS defineix funcions; es pot carregar (dot-source) sense
  efectes secundaris. Les rutes/IDs de carpetes les posa config.ps1
  ($DriveEntradaId, $DriveProcessatsId, $DriveDadesId).
#>

# Google rebutja TLS antic; forcem TLS 1.2 (PowerShell 5.1 sovint per defecte
# encara fa servir 1.0). No passa res si ja hi és.
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }

$Script:DriveScope    = 'https://www.googleapis.com/auth/drive'
$Script:_driveToken   = $null
$Script:_driveTokenExp = [datetime]::MinValue

function Get-DriveCredPath {
    $dir = Join-Path $env:LOCALAPPDATA 'InformesCornella'
    return (Join-Path $dir 'drive-credencials.json')
}

# Les credencials van XIFRADES per a aquest usuari del Windows (Xifrat.ps1;
# repas de seguretat, desembre 2026): el client_secret i sobretot el
# refresh_token obren el Drive sencer del compte, i fins llavors eren en clar.
# Un fitxer vell en clar es xifra sol la primera vegada que es llegeix.
function Test-DriveApiConfigured {
    $c = Read-JsonFile (Get-DriveCredPath)
    if ($null -eq $c) { return $false }
    return [bool]($c.client_id -and ($c.client_secret -or $c.client_secret_xifrat) -and ($c.refresh_token -or $c.refresh_token_xifrat))
}

function Get-DriveCredentials {
    $c = Read-JsonFile (Get-DriveCredPath)
    if ($null -eq $c) { throw "No hi ha credencials de Drive. Executa Authorize-Drive.ps1 primer." }
    if ($c.client_secret -or $c.refresh_token) {
        $pla = [pscustomobject]@{ client_id = [string]$c.client_id; client_secret = [string]$c.client_secret; refresh_token = [string]$c.refresh_token }
        try { Save-DriveCredentials $pla } catch { }
        return $pla
    }
    try {
        return [pscustomobject]@{
            client_id     = [string]$c.client_id
            client_secret = (Unprotect-TextUsuari ([string]$c.client_secret_xifrat) 'Drive')
            refresh_token = (Unprotect-TextUsuari ([string]$c.refresh_token_xifrat) 'Drive')
        }
    } catch {
        throw "Les credencials de Drive no es poden desxifrar (es d'un altre usuari del Windows o d'un altre PC). Torna a executar Authorize-Drive.ps1."
    }
}

function Save-DriveCredentials($cred) {
    Write-JsonFile (Get-DriveCredPath) ([pscustomobject]@{
        client_id            = [string]$cred.client_id
        client_secret_xifrat = (Protect-TextUsuari ([string]$cred.client_secret) 'Drive')
        refresh_token_xifrat = (Protect-TextUsuari ([string]$cred.refresh_token) 'Drive')
    }) 5
}

# Torna un access token vàlid, renovant-lo amb el refresh token si cal.
function Get-DriveAccessToken {
    if ($Script:_driveToken -and (Get-Date) -lt $Script:_driveTokenExp) {
        return $Script:_driveToken
    }
    $c = Get-DriveCredentials
    $body = @{
        client_id     = $c.client_id
        client_secret = $c.client_secret
        refresh_token = $c.refresh_token
        grant_type    = 'refresh_token'
    }
    $r = Invoke-RestMethod -Method Post -Uri 'https://oauth2.googleapis.com/token' -Body $body
    if (-not $r.access_token) { throw "No s'ha pogut obtenir l'access token de Drive." }
    $Script:_driveToken    = $r.access_token
    $expiresIn = if ($r.expires_in) { [int]$r.expires_in } else { 3600 }
    $Script:_driveTokenExp = (Get-Date).AddSeconds($expiresIn - 60)  # marge de 60s
    return $Script:_driveToken
}

function _DriveAuthHeader {
    return @{ Authorization = ("Bearer " + (Get-DriveAccessToken)) }
}

# Cerca un fitxer per nom dins d'una carpeta. Torna l'id o $null.
function Find-DriveFileId($name, $parentId) {
    $safe = $name -replace "'", "\'"
    $q = "name = '$safe' and '$parentId' in parents and trashed = false"
    $uri = "https://www.googleapis.com/drive/v3/files?fields=files(id,name)&pageSize=1&q=" + [uri]::EscapeDataString($q)
    $r = Invoke-RestMethod -Uri $uri -Headers (_DriveAuthHeader)
    if ($r.files -and $r.files.Count -gt 0) { return $r.files[0].id }
    return $null
}

# Crea o actualitza un fitxer JSON dins d'una carpeta amb el contingut donat.
function Save-DriveJson($name, $parentId, $jsonString) {
    return (Save-DriveText $name $parentId $jsonString 'application/json; charset=UTF-8')
}

# El mateix per a qualsevol TEXT (el Planol activitats puja un .html, octubre
# 2026): nomes canvia el tipus de contingut.
function Save-DriveText($name, $parentId, [string]$text, [string]$contentType = 'text/plain; charset=UTF-8') {
    if (-not $parentId) { throw "Falta l'ID de la carpeta de Drive (revisa config.ps1)." }
    $jsonString = $text
    $existing = Find-DriveFileId $name $parentId
    $headers = _DriveAuthHeader
    # Enviem SEMPRE el cos com a bytes UTF-8 explicits. (PowerShell 5.1, amb un
    # -Body de tipus string, l'envia com a ISO-8859-1 i corromp els accents:
    # 'CORNELLÀ' sortia 'CORNELL?'.)
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    if ($existing) {
        # Actualitza el contingut (mèdia) del fitxer existent.
        $uri = "https://www.googleapis.com/upload/drive/v3/files/" + [uri]::EscapeDataString([string]$existing) + "?uploadType=media"
        $bodyBytes = $utf8.GetBytes($jsonString)
        Invoke-RestMethod -Method Patch -Uri $uri -Headers $headers -ContentType $contentType -Body $bodyBytes | Out-Null
        return $existing
    } else {
        # Crea un fitxer nou (multipart: metadades + contingut).
        $boundary = [guid]::NewGuid().ToString()
        $meta = @{ name = $name; parents = @($parentId) } | ConvertTo-Json -Compress
        $body = "--$boundary`r`nContent-Type: application/json; charset=UTF-8`r`n`r`n$meta`r`n--$boundary`r`nContent-Type: $contentType`r`n`r`n$jsonString`r`n--$boundary--"
        $bodyBytes = $utf8.GetBytes($body)
        $uri = "https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id"
        $r = Invoke-RestMethod -Method Post -Uri $uri -Headers $headers -ContentType "multipart/related; boundary=$boundary" -Body $bodyBytes
        return $r.id
    }
}

# Llista els fitxers (no carpetes) d'una carpeta. Torna objectes {Id, Name}.
function Get-DriveChildren($parentId, [string]$extension = $null) {
    if (-not $parentId) { throw "Falta l'ID de la carpeta de Drive (revisa config.ps1)." }
    $q = "'$parentId' in parents and trashed = false and mimeType != 'application/vnd.google-apps.folder'"
    $uri = "https://www.googleapis.com/drive/v3/files?orderBy=createdTime&pageSize=100&fields=nextPageToken,files(id,name)&q=" + [uri]::EscapeDataString($q)
    # PER PAGINES: amb mes de 100 fitxers, els altres no es veien.
    $out = @(); $pag = ''
    do {
        $u = $uri
        if ($pag) { $u += '&pageToken=' + [uri]::EscapeDataString($pag) }
        $r = Invoke-RestMethod -Uri $u -Headers (_DriveAuthHeader)
        foreach ($f in $r.files) {
            if ($extension -and -not ($f.name.ToLower().EndsWith($extension.ToLower()))) { continue }
            $out += [pscustomobject]@{ Id = $f.id; Name = $f.name }
        }
        $pag = [string]$r.nextPageToken
    } while ($pag)
    return $out
}

# Les propietats d'un fitxer (parelles nom-valor que el Drive hi guarda).
function Get-DriveFileProps($id) {
    $uri = "https://www.googleapis.com/drive/v3/files/" + [uri]::EscapeDataString([string]$id) + "?fields=properties"
    return (Invoke-RestMethod -Uri $uri -Headers (_DriveAuthHeader)).properties
}
function Set-DriveFileProps($id, $props) {
    $uri = "https://www.googleapis.com/drive/v3/files/" + [uri]::EscapeDataString([string]$id) + "?fields=id"
    $cos = [System.Text.Encoding]::UTF8.GetBytes((@{ properties = $props } | ConvertTo-Json -Compress))
    Invoke-RestMethod -Method Patch -Uri $uri -Headers (_DriveAuthHeader) -ContentType 'application/json; charset=UTF-8' -Body $cos | Out-Null
}

# Descarrega el contingut (text) d'un fitxer pel seu id. Construim la URL per
# concatenacio (no per interpolacio) perque el separador '?' no s'enganxi mai a
# l'id.
function Get-DriveFileText($id) {
    $encId = [uri]::EscapeDataString([string]$id)
    $uri = "https://www.googleapis.com/drive/v3/files/" + $encId + "?alt=media"
    try {
        $resp = Invoke-WebRequest -Uri $uri -Headers (_DriveAuthHeader) -UseBasicParsing
        # Descodifiquem SEMPRE com a UTF-8 a partir dels bytes crus. (PowerShell
        # 5.1, si la resposta no porta charset, descodifica .Content com a
        # ISO-8859-1 i corromp els accents: les claus amb ç/ò/·/... no casaven
        # amb el cataleg i els items es perdien.)
        $bytes = $resp.RawContentStream.ToArray()
        return [System.Text.Encoding]::UTF8.GetString($bytes)
    } catch {
        throw "Baixant (URL: $uri): $(Get-DriveHttpErrorBody $_)"
    }
}

# Mou un fitxer d'una carpeta a una altra (canvia el pare).
function Move-DriveFile($id, $newParentId, $oldParentId) {
    $encId = [uri]::EscapeDataString([string]$id)
    $uri = "https://www.googleapis.com/drive/v3/files/" + $encId + "?fields=id,parents&addParents=" + $newParentId
    if ($oldParentId) { $uri += "&removeParents=" + $oldParentId }
    try {
        Invoke-RestMethod -Method Patch -Uri $uri -Headers (_DriveAuthHeader) | Out-Null
    } catch {
        throw "Movent (URL: $uri): $(Get-DriveHttpErrorBody $_)"
    }
}

# Extreu el cos de la resposta d'un error HTTP (Drive hi posa el motiu real,
# p. ex. 'File not found' o 'insufficientPermissions'). Si no es pot, torna el
# missatge generic.
function Get-DriveHttpErrorBody($err) {
    $msg = $err.Exception.Message
    try {
        $resp = $err.Exception.Response
        if ($resp) {
            $reader = New-Object System.IO.StreamReader($resp.GetResponseStream())
            $body = $reader.ReadToEnd()
            if ($body) { $msg = "$msg | $body" }
        }
    } catch { }
    return $msg
}
