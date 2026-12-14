#requires -Version 5.1
<#
.SYNOPSIS
  Governar un Edge SENSE FINESTRA pel protocol DevTools (CDP): obrir pagines,
  executar-hi JavaScript, clicar pel text que es veu i deixar que baixi fitxers.

.DESCRIPTION
  Per que (desembre 2026): l'usuari baixava a ma cada pocs dies l'Excel del GIA
  ("Exportar XLS" a Activitats i a Establiments) i, si se n'oblidava, Seguiment i
  Excel Errors treballaven amb dades velles. El GIA es ICEfaces 1.x: tot va per
  AJAX i els noms dels controls son generats (FormulariMenu:j_id16), o sigui que
  reproduir-lo amb Invoke-WebRequest seria fragil. Un navegador de debo, governat
  des d'aqui, fa el mateix que l'usuari: entra, clica pel TEXT i baixa.

  L'eina Normativa ja fa servir l'Edge sense finestra, pero d'un sol tret
  (--print-to-pdf, --dump-dom): aqui cal parlar-hi mentre corre, i aixo es el
  protocol DevTools per un WebSocket (System.Net.WebSockets.ClientWebSocket, que
  hi es al Windows PowerShell 5.1).

  UNA SOLA CONNEXIO, la del NAVEGADOR (el que escriu l'Edge a DevToolsActivePort
  quan se li dona --remote-debugging-port=0): les pestanyes es governen amb
  Target.attachToTarget en mode 'flatten' (sessionId a cada ordre). Aixi no cal
  demanar res per HTTP al port (que podria passar pel proxy del sistema) i les
  finestres que s'obren soles (un target=_blank) es troben igual.

  EL PERFIL es nou a cada vegada i s'esborra en acabar: un Edge penjat no pot
  deixar bloquejat el perfil del seguent (el que ja va passar a Normativa).

  NOMES DEFINEIX FUNCIONS (el comparteix qualsevol proces).
#>

# Arguments de mes per al navegador: les proves (al Linux, Chromium com a root)
# hi posen --no-sandbox. Al PC de l'usuari, buit.
$Script:DevToolsArgsExtra = @()

# L'Edge (o el Chrome) d'aquest PC: el mateix que fa servir Normativa.
function Get-NavegadorDevToolsExe {
    if (-not [string]::IsNullOrWhiteSpace($env:INFORMES_NAVEGADOR) -and (Test-Path -LiteralPath $env:INFORMES_NAVEGADOR)) { return [string]$env:INFORMES_NAVEGADOR }
    return (_NormativaEdgeExe)
}

# ----------------------------------------------------------------------------
# EL WEBSOCKET
# ----------------------------------------------------------------------------
function _DtObreWs([string]$url) {
    $ws = New-Object System.Net.WebSockets.ClientWebSocket
    # Es el 127.0.0.1: mai pel proxy del sistema.
    try { $ws.Options.Proxy = $null } catch { }
    $t = $ws.ConnectAsync((New-Object System.Uri($url)), [System.Threading.CancellationToken]::None)
    if (-not $t.Wait(15000)) { throw "El navegador no accepta la connexio DevTools." }
    return $ws
}

function _DtEnvia($s, [string]$txt) {
    $b = [System.Text.Encoding]::UTF8.GetBytes($txt)
    $seg = New-Object 'System.ArraySegment[byte]' -ArgumentList @(, $b)
    $t = $s.Ws.SendAsync($seg, [System.Net.WebSockets.WebSocketMessageType]::Text, $true, [System.Threading.CancellationToken]::None)
    if (-not $t.Wait(15000)) { throw "No s'ha pogut parlar amb el navegador." }
}

# Un missatge sencer, o $null si en $ms no n'arriba cap. La lectura que queda a
# mitges es guarda ($s.Pendent) i la seguent crida la continua: cancel.lar un
# ReceiveAsync tanca el WebSocket.
function _DtRebre($s, [int]$ms) {
    $fi = [DateTime]::UtcNow.AddMilliseconds([math]::Max(0, $ms))
    while ($true) {
        if ($null -eq $s.Pendent) {
            $seg = New-Object 'System.ArraySegment[byte]' -ArgumentList @(, $s.Buf)
            $s.Pendent = $s.Ws.ReceiveAsync($seg, [System.Threading.CancellationToken]::None)
        }
        $rest = [int][math]::Max(0, ($fi - [DateTime]::UtcNow).TotalMilliseconds)
        if (-not $s.Pendent.Wait($rest)) { return $null }
        $r = $s.Pendent.Result
        $s.Pendent = $null
        if ($r.MessageType -eq [System.Net.WebSockets.WebSocketMessageType]::Close) { throw "El navegador ha tancat la connexio." }
        $s.Acum.Write($s.Buf, 0, $r.Count)
        if ($r.EndOfMessage) {
            $txt = [System.Text.Encoding]::UTF8.GetString($s.Acum.ToArray())
            $s.Acum.SetLength(0)
            return $txt
        }
    }
}

# UNA ORDRE i la seva resposta (els events que arriben pel mig es descarten).
# $sessio: la pestanya ('' = el navegador). Llanca si el navegador diu error.
function Invoke-DevTools($s, [string]$metode, $params = $null, [string]$sessio = '', [int]$segons = 30) {
    if ($null -eq $params) { $params = @{} }
    $s.Id = [int]$s.Id + 1
    $id = [int]$s.Id
    $msg = [ordered]@{ id = $id; method = $metode; params = $params }
    if ($sessio -ne '') { $msg['sessionId'] = $sessio }
    _DtEnvia $s (ConvertTo-Json $msg -Depth 10 -Compress)
    $fi = (Get-Date).AddSeconds($segons)
    while ($true) {
        $rest = [int]($fi - (Get-Date)).TotalMilliseconds
        if ($rest -le 0) { throw ("El navegador no ha respost a tot temps (" + $metode + ").") }
        $t = _DtRebre $s $rest
        if ($null -eq $t) { continue }
        $o = ConvertFrom-Json $t
        if ($null -eq $o.PSObject.Properties['id'] -or [int]$o.id -ne $id) { continue }
        if ($null -ne $o.PSObject.Properties['error'] -and $null -ne $o.error) { throw ("DevTools " + $metode + ": " + [string]$o.error.message) }
        return $o.result
    }
}

# ----------------------------------------------------------------------------
# ENGEGAR I ATURAR
# ----------------------------------------------------------------------------
# El port que ha triat el navegador i el cami del WebSocket, del fitxer
# DevToolsActivePort (dues linies: '53211' i '/devtools/browser/...'). '' si
# encara no hi es o no es complet. PURA (amb el text).
function _DtUrlDelFitxerPort([string]$text) {
    $l = @(([string]$text) -split "`r?`n" | Where-Object { $_.Trim() -ne '' })
    if ($l.Count -lt 2) { return '' }
    $port = 0
    if (-not [int]::TryParse($l[0].Trim(), [ref]$port) -or $port -le 0) { return '' }
    if (-not $l[1].Trim().StartsWith('/devtools/browser/')) { return '' }
    return ('ws://127.0.0.1:' + $port + $l[1].Trim())
}

# Torna la sessio: @{ Proc; Ws; Perfil; Pagina; Id; ... }. $perfil: una carpeta
# NOVA (s'esborra en aturar). $descarregues: on deixa els fitxers ('' = enlloc).
function Start-NavegadorDevTools([string]$perfil, [string]$descarregues = '', [string]$exe = '') {
    if ($exe -eq '') { $exe = Get-NavegadorDevToolsExe }
    if ([string]::IsNullOrWhiteSpace($exe)) { throw "No trobo l'Edge ni el Chrome en aquest ordinador." }
    if (-not (Test-Path -LiteralPath $perfil)) { New-Item -ItemType Directory -Path $perfil -Force | Out-Null }
    $argv = @('--headless=new', '--disable-gpu', '--no-first-run', '--no-default-browser-check', '--disable-extensions',
              '--disable-popup-blocking', '--remote-debugging-port=0', ('--user-data-dir="' + $perfil + '"')) + @($Script:DevToolsArgsExtra) + @('about:blank')
    # El que escriu el navegador (el Chromium de les proves n'escriu molt) va
    # a dos fitxers del perfil, que s'esborra.
    $sp = @{ FilePath = $exe; ArgumentList = $argv; PassThru = $true; RedirectStandardOutput = (Join-Path $perfil 'sortida.txt'); RedirectStandardError = (Join-Path $perfil 'errors.txt') }
    # -WindowStyle no existeix fora del Windows (les proves).
    if (-not $IsLinux -and -not $IsMacOS) { $sp['WindowStyle'] = 'Hidden' }
    $p = Start-Process @sp
    $s = @{ Proc = $p; Ws = $null; Perfil = $perfil; Pagina = ''; Target = ''; Id = 0; Buf = (New-Object byte[] 65536); Acum = (New-Object System.IO.MemoryStream); Pendent = $null }
    try {
        $fitxer = Join-Path $perfil 'DevToolsActivePort'
        $url = ''
        $fi = (Get-Date).AddSeconds(30)
        while ($url -eq '' -and (Get-Date) -lt $fi) {
            Start-Sleep -Milliseconds 250
            if ($p.HasExited) { throw "El navegador s'ha tancat en engegar-lo." }
            if (Test-Path -LiteralPath $fitxer) { try { $url = _DtUrlDelFitxerPort ([System.IO.File]::ReadAllText($fitxer)) } catch { $url = '' } }
        }
        # Un Windows de la feina pot tenir prohibit governar l'Edge
        # (la directiva RemoteDebuggingAllowed): llavors no escriu mai el fitxer.
        if ($url -eq '') { throw "El navegador no s'ha engegat a temps (o el Windows no deixa governar-lo)." }
        $s.Ws = _DtObreWs $url
        if ($descarregues -ne '') {
            if (-not (Test-Path -LiteralPath $descarregues)) { New-Item -ItemType Directory -Path $descarregues -Force | Out-Null }
            [void](Invoke-DevTools $s 'Browser.setDownloadBehavior' @{ behavior = 'allow'; downloadPath = [string]$descarregues })
        }
        $pag = @(Get-PaginesDevTools $s)
        if ($pag.Count -eq 0) {
            $nou = Invoke-DevTools $s 'Target.createTarget' @{ url = 'about:blank' }
            $pag = @([string]$nou.targetId)
        }
        Select-PaginaDevTools $s ([string]$pag[0])
        return $s
    } catch {
        Stop-NavegadorDevTools $s
        throw
    }
}

# Els targetId de les pestanyes obertes.
function Get-PaginesDevTools($s) {
    $r = Invoke-DevTools $s 'Target.getTargets'
    return @(@($r.targetInfos) | Where-Object { [string]$_.type -eq 'page' } | ForEach-Object { [string]$_.targetId })
}

# Passa a governar aquesta pestanya (s'hi enganxa el primer cop).
function Select-PaginaDevTools($s, [string]$targetId) {
    if ($null -eq $s.Sessions) { $s.Sessions = @{} }
    if (-not $s.Sessions.ContainsKey($targetId)) {
        $r = Invoke-DevTools $s 'Target.attachToTarget' @{ targetId = $targetId; flatten = $true }
        $s.Sessions[$targetId] = [string]$r.sessionId
    }
    $s.Target = $targetId
    $s.Pagina = [string]$s.Sessions[$targetId]
}

# Mai llanca: es el que es crida als finally.
function Stop-NavegadorDevTools($s) {
    if ($null -eq $s) { return }
    try { if ($null -ne $s.Ws -and $s.Ws.State -eq [System.Net.WebSockets.WebSocketState]::Open) { _DtEnvia $s '{"id":999999,"method":"Browser.close","params":{}}' } } catch { }
    try { if ($null -ne $s.Ws) { $s.Ws.Dispose() } } catch { }
    try {
        if ($null -ne $s.Proc -and -not $s.Proc.WaitForExit(5000)) {
            if (-not $IsLinux -and -not $IsMacOS) {
                Start-Process -FilePath 'taskkill.exe' -ArgumentList @('/T', '/F', '/PID', [string]$s.Proc.Id) -WindowStyle Hidden -Wait | Out-Null
            } else { Stop-Process -Id $s.Proc.Id -Force -ErrorAction SilentlyContinue }
        }
    } catch { }
    Start-Sleep -Milliseconds 300
    for ($i = 0; $i -lt 5; $i++) {
        try { if (Test-Path -LiteralPath $s.Perfil) { Remove-Item -LiteralPath $s.Perfil -Recurse -Force -ErrorAction Stop }; break } catch { Start-Sleep -Milliseconds 500 }
    }
}

# ----------------------------------------------------------------------------
# A LA PAGINA
# ----------------------------------------------------------------------------
# Executa JavaScript a la pestanya i en torna el VALOR (un objecte JSON). Com si
# l'usuari hagues clicat (userGesture): sense, el navegador bloqueja les
# finestres que obre un clic. Llanca si el JavaScript peta.
function Invoke-DevToolsJs($s, [string]$js, [int]$segons = 30) {
    $r = Invoke-DevTools $s 'Runtime.evaluate' @{ expression = $js; returnByValue = $true; awaitPromise = $true; userGesture = $true } $s.Pagina $segons
    if ($null -ne $r.PSObject.Properties['exceptionDetails'] -and $null -ne $r.exceptionDetails) {
        $m = [string]$r.exceptionDetails.text
        try { if ($r.exceptionDetails.exception.description) { $m = [string]$r.exceptionDetails.exception.description } } catch { }
        throw ("JavaScript: " + $m)
    }
    if ($null -eq $r.result -or $null -eq $r.result.PSObject.Properties['value']) { return $null }
    return $r.result.value
}

# Com Invoke-DevToolsJs, pero si la pagina esta canviant (el context s'ha
# destruit a mig cami) torna $null en lloc de llancar.
function _DtJsTolerant($s, [string]$js) {
    try { return (Invoke-DevToolsJs $s $js 20) } catch { return $null }
}

function Open-UrlDevTools($s, [string]$url, [int]$segons = 60) {
    $r = Invoke-DevTools $s 'Page.navigate' @{ url = $url } $s.Pagina $segons
    if ($null -ne $r.PSObject.Properties['errorText'] -and -not [string]::IsNullOrWhiteSpace([string]$r.errorText)) {
        throw ("No s'ha pogut obrir " + $url + " (" + [string]$r.errorText + ").")
    }
    Wait-PaginaCarregada $s $segons
}

# Espera que la pestanya hagi acabat de carregar (readyState 'complete').
function Wait-PaginaCarregada($s, [int]$segons = 60) {
    $fi = (Get-Date).AddSeconds($segons)
    Start-Sleep -Milliseconds 300
    while ((Get-Date) -lt $fi) {
        if ([string](_DtJsTolerant $s 'document.readyState') -eq 'complete') { return }
        Start-Sleep -Milliseconds 400
    }
    throw "La pagina no ha acabat de carregar a temps."
}

# ----------------------------------------------------------------------------
# CLICAR PEL TEXT QUE ES VEU
# ----------------------------------------------------------------------------
# Els controls del GIA no tenen noms fixos: es busquen pel text que veu l'usuari
# ("Exportar XLS", "Descarregar"), com ell. Primer entre el que es clicable
# (enllacos, botons, inputs, elements amb onclick); si no, l'element MES
# INTERIOR que el porta, sigui quin sigui (un <span> de menu, el titol <h2>
# d'una pagina) i el seu clicable mes proper. Abans era una llista d'etiquetes
# i el titol "Activitats: Llistat", en un <h2>, no sortia mai. Mai un element
# amagat (un menu plegat, un dialeg tancat). Tambe dins dels iframes de la
# mateixa web. 'exacte' compara el text sencer (sense majuscules ni espais de
# mes, i amb els apostrofs tipografics com el recte); 'comenca', el principi.
# Torna { trobat; tag; href; target } i, amb accio 'clic', ja l'ha clicat.
$Script:DevToolsJsCerca = @'
(function (want, mode, accio) {
  function norm(x) { return String(x || '').replace(/[\u2018\u2019\u00b4`]/g, "'").replace(/\s+/g, ' ').trim().toLowerCase(); }
  function vis(e) { var r = e.getClientRects(); if (!r || !r.length) return false; var st = e.ownerDocument.defaultView.getComputedStyle(e); return st.visibility !== 'hidden' && st.display !== 'none'; }
  function txt(e) { if (e.tagName === 'INPUT') return e.value || e.getAttribute('alt') || ''; return e.innerText || e.textContent || ''; }
  var w = norm(want);
  function ok(e) { var t = norm(txt(e)); return mode === 'comenca' ? (t.indexOf(w) === 0) : (t === w); }
  var docs = [document];
  (function afegeix(win) { for (var i = 0; i < win.frames.length; i++) { try { var d = win.frames[i].document; if (d) { docs.push(d); afegeix(win.frames[i]); } } catch (x) { } } })(window);
  var clicable = 'a,button,input[type=submit],input[type=button],input[type=image],[onclick],[role=button],[role=menuitem]';
  function fillQueHiE(c) { for (var i = 0; i < c.children.length; i++) { if (ok(c.children[i])) return true; } return false; }
  var e = null, k, j, l;
  for (k = 0; k < docs.length && !e; k++) { l = docs[k].querySelectorAll(clicable); for (j = 0; j < l.length; j++) { if (vis(l[j]) && ok(l[j])) { e = l[j]; break; } } }
  for (k = 0; k < docs.length && !e; k++) { l = docs[k].body ? docs[k].body.querySelectorAll('*') : []; for (j = 0; j < l.length; j++) { var c = l[j]; if (c.tagName === 'SCRIPT' || c.tagName === 'STYLE') continue; if (vis(c) && ok(c) && !fillQueHiE(c)) { e = c.closest(clicable) || c; break; } } }
  if (!e) return { trobat: false };
  var info = { trobat: true, tag: e.tagName, href: String(e.getAttribute('href') || ''), target: String(e.getAttribute('target') || '') };
  if (accio === 'clic') {
    try { e.scrollIntoView({ block: 'center' }); } catch (x) { }
    try { e.dispatchEvent(new MouseEvent('mouseover', { bubbles: true, cancelable: true, view: e.ownerDocument.defaultView })); } catch (x) { }
    e.click();
  }
  return info;
})
'@

# L'expressio que busca (i potser clica) $text. PURA.
function _DtJsCercaExpr([string]$text, [string]$mode = 'exacte', [string]$accio = '') {
    $q = { param($v) ConvertTo-Json ([string]$v) -Compress }
    return ($Script:DevToolsJsCerca.Trim() + '(' + (& $q $text) + ',' + (& $q $mode) + ',' + (& $q $accio) + ')')
}

# Hi ha $text a la pestanya actual? Si no hi es i n'hi ha d'altres (una
# finestra que s'ha obert sola), s'hi busca i, si hi es, s'hi passa.
function Find-TextDevTools($s, [string]$text, [string]$mode = 'exacte') {
    $r = _DtJsTolerant $s (_DtJsCercaExpr $text $mode '')
    if ($null -ne $r -and [bool]$r.trobat) { return $true }
    $actual = $s.Target
    foreach ($t in @(Get-PaginesDevTools $s)) {
        if ($t -eq $actual) { continue }
        try { Select-PaginaDevTools $s $t } catch { continue }
        $r = _DtJsTolerant $s (_DtJsCercaExpr $text $mode '')
        if ($null -ne $r -and [bool]$r.trobat) { return $true }
    }
    try { Select-PaginaDevTools $s $actual } catch { }
    return $false
}

# Espera que surti $text (fins a $segons). $true / $false.
function Wait-TextDevTools($s, [string]$text, [int]$segons, [string]$mode = 'exacte') {
    $fi = (Get-Date).AddSeconds($segons)
    do {
        if (Find-TextDevTools $s $text $mode) { return $true }
        Start-Sleep -Milliseconds 700
    } while ((Get-Date) -lt $fi)
    return $false
}

# Espera $text i el clica. Un ENLLAC que s'obriria en una finestra nova
# (target=_blank amb una adreca de debo) s'obre a la mateixa pestanya: es el que
# faria l'usuari i no cal anar a buscar la finestra. Llanca si no surt.
function Invoke-ClicTextDevTools($s, [string]$text, [int]$segons = 30, [string]$mode = 'exacte') {
    if (-not (Wait-TextDevTools $s $text $segons $mode)) { throw ("No surt " + [char]0x00AB + $text + [char]0x00BB + " a la p" + [char]0x00E0 + "gina.") }
    $info = Invoke-DevToolsJs $s (_DtJsCercaExpr $text $mode 'info')
    $href = [string]$info.href; $target = ([string]$info.target).ToLowerInvariant()
    if ([string]$info.tag -eq 'A' -and $target -ne '' -and $target -ne '_self' -and $href -ne '' -and -not $href.StartsWith('#') -and -not $href.ToLowerInvariant().StartsWith('javascript:')) {
        $abs = [string](Invoke-DevToolsJs $s ('new URL(' + (ConvertTo-Json $href -Compress) + ', document.baseURI).href'))
        $r = Invoke-DevTools $s 'Page.navigate' @{ url = $abs } $s.Pagina 60
        # Si l'adreca es una descarrega, la pagina no canvia (i errorText ho diu).
        try { Wait-PaginaCarregada $s 60 } catch { }
        return
    }
    [void](Invoke-DevToolsJs $s (_DtJsCercaExpr $text $mode 'clic'))
}
