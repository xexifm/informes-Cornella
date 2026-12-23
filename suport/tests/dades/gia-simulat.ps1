#requires -Version 7
<#
  UN GIA DE MENTIDA per provar la baixada (GiaBaixada.ps1) amb un navegador de
  debo, sense la web de la Diputacio. Fa el mateix cami que les captures de
  l'usuari (desembre 2026):
    /vus/login.asp      Usuari, Contrasenya, "Inicia la sessió" (USR / CLAU)
    /vus/menu.asp       "GIA - Gestor d'Informació d'Activitats" (target=_blank)
    /gia/portal/portada.asp  "GIA" (window.open: una finestra nova)
    /gia/jsp/pInici.iface    menu "Activitats" / "Establiments" (td amb
                        onclick), "X: Llistat", "Exportar XLS", el dialeg amb
                        "Exportar", uns segons, "Descarregar" i "Tornar"
    /gia/baixa?t=act|est     l'Excel (una capcalera OLE i prou)
  Amb -Caigut, la pagina d'entrada torna 503 (la web caiguda).
  Amb -Lent, els camps de l'entrada surten al cap de 2 segons i dins d'un marc.
  Amb -Rara, l'entrada es una pagina sense camps (un avis).
  Amb -Barrat, el tallafoc: la pagina de bloqueig del FortiWeb.
  S'atura sol quan $Fi (un fitxer) existeix o al cap de 5 minuts.
#>
param([int]$Port, [string]$Fi, [switch]$Caigut, [switch]$Lent, [switch]$Rara, [switch]$Barrat)

$l = [System.Net.HttpListener]::new()
$l.Prefixes.Add("http://127.0.0.1:$Port/")
$l.Start()

$estil = '<meta charset="utf-8"><style>.ok{display:none}</style>'
$login = $estil + @'
<form method="post" action="/vus/login.asp">
 <div>Usuari <input type="text" name="uid"></div>
 <div>Contrasenya <input type="password" name="pwd"></div>
 <input type="submit" value="Inicia la sessió">
 <a href="#">Has oblidat la contrasenya?</a>
 __ERROR__
</form>
'@
$menu = $estil + '<h3>Aplicacions</h3><ul><li><a href="/gia/portal/portada.asp" target="_blank">GIA - Gestor d''Informació d''Activitats</a></li><li><a href="#">SITMUN - Sistema</a></li></ul><a href="#">Desconnectar</a>'
$portada = $estil + '<h3>Aplicacions</h3><ul><li><a href="#" onclick="window.open(''/gia/jsp/pInici.iface'');return false;">GIA</a></li></ul><h3>NOVETATS</h3><p>Llei 3/2023 ... GIA establiments</p>'
$gia = $estil + @'
<table><tr><td onclick="vista('')">Inici</td><td id="mAct" onclick="vista('Activitats')">Activitats</td><td onclick="vista('Establiments')">Establiments</td><td>Controls i Revisions</td></tr></table>
<h2 id="titol">Pàgina d'Inici</h2>
<div id="llista" style="display:none"><input type="button" value="Exportar XLS" onclick="obre()"> <input type="button" value="Nou"></div>
<div id="dlg" style="display:none;position:fixed;top:50px;left:50px;background:#ddd">
 <div id="dlgTitol"></div>
 <div id="pas1"><input type="button" value="Marcar Totes"> <label><input type="checkbox" checked> Estès</label> <input type="button" value="Exportar" onclick="exporta()"></div>
 <div id="pas2" style="display:none">Fitxer generat correctament: <a id="desc" href="#">Descarregar</a></div>
 <input type="button" value="Tornar" onclick="tanca()">
</div>
<script>
var actual = '';
function vista(t) { document.getElementById('llista').style.display = 'none'; setTimeout(function () { actual = t; document.getElementById('titol').textContent = t ? (t + ': Llistat') : "Pàgina d'Inici"; document.getElementById('llista').style.display = t ? '' : 'none'; }, 400); }
function obre() { document.getElementById('dlgTitol').textContent = actual === 'Activitats' ? 'Exportar XLS' : 'Exportar Establiments'; document.getElementById('pas1').style.display = ''; document.getElementById('pas2').style.display = 'none'; document.getElementById('dlg').style.display = ''; }
function exporta() { document.getElementById('pas1').style.display = 'none'; setTimeout(function () { document.getElementById('desc').href = '/gia/baixa?t=' + (actual === 'Activitats' ? 'act' : 'est'); document.getElementById('pas2').style.display = ''; }, 2000); }
function tanca() { document.getElementById('dlg').style.display = 'none'; }
</script>
'@

function Respon($ctx, [int]$codi, [string]$html, [hashtable]$cap = @{}) {
    $r = $ctx.Response
    $r.StatusCode = $codi
    foreach ($k in $cap.Keys) { $r.Headers[$k] = $cap[$k] }
    $b = [System.Text.Encoding]::UTF8.GetBytes($html)
    if ($html -ne '') { $r.ContentType = 'text/html; charset=utf-8' }
    $r.OutputStream.Write($b, 0, $b.Length)
    $r.Close()
}

$fiTemps = (Get-Date).AddMinutes(5)
while ((Get-Date) -lt $fiTemps -and -not (Test-Path -LiteralPath $Fi)) {
    $t = $l.GetContextAsync()
    while (-not $t.Wait(300)) { if ((Test-Path -LiteralPath $Fi) -or (Get-Date) -gt $fiTemps) { break } }
    if (-not $t.IsCompleted) { break }
    $ctx = $t.Result
    $cami = $ctx.Request.Url.AbsolutePath
    $sessio = [bool]($ctx.Request.Headers['Cookie'] -match 'sessio=1')
    try {
        if ($cami -eq '/vus/login.asp' -and $Caigut) { Respon $ctx 503 'Servei no disponible'; continue }
        if ($cami -eq '/vus/login.asp' -and $ctx.Request.HttpMethod -eq 'POST') {
            $cos = [System.IO.StreamReader]::new($ctx.Request.InputStream).ReadToEnd()
            $q = [System.Web.HttpUtility]::ParseQueryString($cos)
            if ($q['uid'] -eq 'USR' -and $q['pwd'] -eq 'CLAU') { Respon $ctx 302 '' @{ 'Location' = '/vus/menu.asp'; 'Set-Cookie' = 'sessio=1; Path=/' } }
            else { Respon $ctx 200 ($login -replace '__ERROR__', '<p>Usuari o contrasenya incorrectes.</p>') }
            continue
        }
        if ($Barrat) { Respon $ctx 200 '<title>The URL you requested has been blocked</title><h1>Web Page Blocked!</h1><p>The page cannot be displayed.</p><p>Client IP: 192.0.2.1 Attack ID: 20000051 Message ID: 1</p>'; continue }
        if ($cami -eq '/vus/login.asp' -and $Rara) { Respon $ctx 200 '<title>Avís</title><p>Accepta les condicions per continuar</p>'; continue }
        if ($cami -eq '/vus/login.asp' -and $Lent -and -not $ctx.Request.Url.Query) { Respon $ctx 200 '<div id="x">Un moment...</div><script>setTimeout(function(){document.getElementById("x").innerHTML="<iframe src=\"/vus/login.asp?marc=1\" width=600 height=400></iframe>";},2000)</script>'; continue }
        if ($cami -eq '/vus/login.asp') { Respon $ctx 200 ($login -replace '__ERROR__', ''); continue }
        if (-not $sessio) { Respon $ctx 302 '' @{ 'Location' = '/vus/login.asp' }; continue }
        switch ($cami) {
            '/vus/menu.asp' { Respon $ctx 200 $menu }
            '/gia/portal/portada.asp' { Respon $ctx 200 $portada }
            '/gia/jsp/pInici.iface' { Respon $ctx 200 $gia }
            '/gia/baixa' {
                $tipus = $ctx.Request.QueryString['t']
                # El de les activitats ja amb el nom del GIA; el dels establiments, amb un
                # nom que el programa no reconeix (l'ha de tornar a anomenar).
                $nom = if ($tipus -eq 'act') { 'ExportacioActivitats_20261214.xls' } else { 'llistat.xls' }
                $b = [byte[]]::new(5000); $b[0] = 0xD0; $b[1] = 0xCF; $b[2] = 0x11; $b[3] = 0xE0; $b[10] = [byte][char]$tipus[0]
                $r = $ctx.Response
                $r.ContentType = 'application/vnd.ms-excel'
                $r.Headers['Content-Disposition'] = 'attachment; filename="' + $nom + '"'
                $r.OutputStream.Write($b, 0, $b.Length)
                $r.Close()
            }
            default { Respon $ctx 404 'no' }
        }
    } catch { try { $ctx.Response.Close() } catch { } }
}
$l.Stop()
