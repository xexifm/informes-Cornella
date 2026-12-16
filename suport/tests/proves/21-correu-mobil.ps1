# Area: ELS CORREUS DEL MOBIL ELS ENVIA EL PC (CorreuMobilCua.ps1; repas de seguretat, desembre 2026).
# Dot-sourcejat des de run-tests.ps1: comparteix ambit i comptador d'asserts.
# Les operacions de fora (Drive, EmailJS) es passen com a scriptblocks de mentida.

$cmOrigLad = $env:LOCALAPPDATA
$cmDir = Join-Path ([System.IO.Path]::GetTempPath()) ('cm-proves-' + [guid]::NewGuid().ToString('N'))
try {
    New-Item -ItemType Directory -Path $cmDir -Force | Out-Null
    $env:LOCALAPPDATA = $cmDir

    Write-Host "`n--- Correu del mobil: el nom i el contingut ---"
    Assert (Test-CorreuCuaNom 'correu_GIA1447_2026-12-16T10-00-00-000Z.json') 'cua: un correu_ es de la cua'
    Assert (Test-CorreuCuaNom 'CORREU_x.JSON') 'cua: sense distingir majuscules'
    Assert (-not (Test-CorreuCuaNom 'paquet_GIA1447.json')) 'cua: un paquet d informe NO'
    Assert (-not (Test-CorreuCuaNom 'correu_x.txt')) 'cua: nomes .json'

    $cmBo = '{ "Tipus": "correu", "Versio": 1, "Gia": "1447", "To": "a@exemple.cat; b@exemple.cat", "Bcc": "c@exemple.cat", "Assumpte": "GIA 1447", "Html": "<p>Hola</p>" }'
    $cmC = ConvertFrom-CorreuCua $cmBo
    AssertEq $cmC.To 'a@exemple.cat,b@exemple.cat' 'cua: els destinataris, separats per comes'
    AssertEq $cmC.Bcc 'c@exemple.cat' 'cua: la copia oculta'
    AssertEq $cmC.Assumpte 'GIA 1447' 'cua: l assumpte'
    AssertEq $cmC.Html '<p>Hola</p>' 'cua: el cos'
    AssertEq $cmC.Gia '1447' 'cua: el GIA'
    AssertEq (ConvertFrom-CorreuCua '{ "Tipus": "correu", "To": "a@exemple.cat", "Assumpte": "x", "Html": "y" }').Bcc '' 'cua: sense copia oculta'
    foreach ($cmDolent in @(
            @('no json', 'no es un JSON'),
            @('{ "Tipus": "paquet", "To": "a@exemple.cat", "Assumpte": "x", "Html": "y" }', 'Tipus'),
            @('{ "Tipus": "correu", "To": "", "Assumpte": "x", "Html": "y" }', 'destinatari'),
            @('{ "Tipus": "correu", "To": "a@exemple.cat\r\nBcc: tothom@x.com", "Assumpte": "x", "Html": "y" }', 'no valida'),
            @('{ "Tipus": "correu", "To": "a@exemple.cat", "Bcc": "nopas", "Assumpte": "x", "Html": "y" }', 'oculta'),
            @('{ "Tipus": "correu", "To": "a@exemple.cat", "Assumpte": " ", "Html": "y" }', 'assumpte'),
            @('{ "Tipus": "correu", "To": "a@exemple.cat", "Assumpte": "x", "Html": "" }', 'cos'))) {
        $cmErr = ''; try { [void](ConvertFrom-CorreuCua $cmDolent[0]) } catch { $cmErr = $_.Exception.Message }
        Assert ($cmErr.Contains($cmDolent[1])) ("cua: es refusa (" + $cmDolent[1] + "): " + $cmErr)
    }

    # Un Drive i un EmailJS de mentida, que apunten el que se'ls fa.
    function _CmFns($fitxers, $cfg, [scriptblock]$envia) {
        $st = @{ Mous = New-Object System.Collections.ArrayList; Enviats = New-Object System.Collections.ArrayList }
        $st.Fns = @{
            Llista = { $fitxers }.GetNewClosure()
            Llegeix = { param($id) ($fitxers | Where-Object { $_.Id -eq $id }).Text }.GetNewClosure()
            Mou = { param($id) [void]$st.Mous.Add($id) }.GetNewClosure()
            Config = { $cfg }.GetNewClosure()
            Envia = { param($c, $m) & $envia $m; [void]$st.Enviats.Add($m.To) }.GetNewClosure()
        }
        return $st
    }
    $cmCfg = @{ PublicKey = 'p'; ServiceId = 's'; TemplateId = 't'; PrivateKey = 'k' }
    $cmCorreu = { param($to) '{ "Tipus": "correu", "To": "' + $to + '", "Assumpte": "x", "Html": "y" }' }
    $cmFitxers = @(
        [pscustomobject]@{ Id = '1'; Name = 'paquet_GIA1.json'; Text = '{}' },
        [pscustomobject]@{ Id = '2'; Name = 'correu_GIA1_a.json'; Text = (& $cmCorreu 'u@exemple.cat') },
        [pscustomobject]@{ Id = '3'; Name = 'correu_GIA2_b.json'; Text = 'trencat' },
        [pscustomobject]@{ Id = '4'; Name = 'correu_GIA3_c.json'; Text = (& $cmCorreu 'v@exemple.cat') })

    Write-Host "`n--- Correu del mobil: la passada ---"
    $cmSt = _CmFns $cmFitxers $cmCfg { }
    $cmR = Invoke-CorreuCuaPassada $cmSt.Fns
    AssertEq $cmR.Pendents 3 'passada: nomes compta els correu_ (el paquet es del Vigilant)'
    AssertEq $cmR.Enviats 2 'passada: envia els dos bons'
    AssertEq $cmR.Errors 1 'passada: el trencat compta com a error'
    AssertEq (@($cmSt.Enviats) -join ' ') 'u@exemple.cat v@exemple.cat' 'passada: a qui toca'
    AssertEq (@($cmSt.Mous) -join ' ') '2 3 4' 'passada: els enviats i el trencat van a Processats (el trencat no es reintenta en bucle); el paquet no es toca'
    AssertEq $cmR.Avis '' 'passada: tot be, cap avis'
    AssertEq ([string](Get-CorreuCuaEstat)['avis']) '' 'passada: l estat queda sense avis'

    $cmSt = _CmFns $cmFitxers @{ PublicKey = 'p'; ServiceId = 's'; TemplateId = 't'; PrivateKey = '' } { }
    $cmR = Invoke-CorreuCuaPassada $cmSt.Fns
    AssertEq $cmR.Avis 'clau' 'sense Private key: avis clau'
    AssertEq $cmSt.Enviats.Count 0 'sense Private key: no envia res'
    AssertEq $cmSt.Mous.Count 0 'sense Private key: no mou res (els correus esperen)'
    $cmE = Get-CorreuCuaEstat
    AssertEq ([string]$cmE['avis']) 'clau' 'sense Private key: el programa ho sabra'
    Assert ((_CorreuCuaAvisText $cmE) -like '*Private key*') 'avis: demana la Private key'

    $cmSt = _CmFns $cmFitxers $cmCfg { param($m) throw 'EmailJS 403' }
    $cmR = Invoke-CorreuCuaPassada $cmSt.Fns
    AssertEq $cmR.Avis 'enviament' 'EmailJS falla: avis enviament'
    AssertEq $cmSt.Enviats.Count 0 'EmailJS falla: res enviat'
    AssertEq (@($cmSt.Mous) -join ' ') '' 'EmailJS falla: el correu bo es QUEDA a la cua (i para la volta)'
    $cmE = Get-CorreuCuaEstat
    Assert ((_CorreuCuaAvisText $cmE) -like '*EmailJS 403*') 'avis: diu el motiu'
    $cmE['avisat'] = 'enviament|' + [string]$cmE['error']
    AssertEq (_CorreuCuaAvisText $cmE) '' 'avis: el mateix avis no es repeteix'
    AssertEq (_CorreuCuaAvisText @{}) '' 'avis: sense estat, res'
    Assert (-not ((_CorreuCuaAvisText @{ avis = 'enviament'; error = 'sense xarxa' }) -like '*Private key nova*')) 'avis: un error de xarxa no demana clau nova'
    Assert ((_CorreuCuaAvisText @{ avis = 'enviament'; error = "No s'ha pogut enviar (EmailJS, HTTP 403).`nResposta del servei: The Private Key is invalid" }) -like '*Private key nova*') 'avis: un 403 ofereix posar una Private key nova (despres de regenerar-la)'
    Assert (Test-CorreuCuaErrorDeClau 'Error en el servidor remoto: (403) Prohibido.') 'clau: el 403 de .NET'
    Assert (-not (Test-CorreuCuaErrorDeClau 'HTTP 400 template')) 'clau: un altre error, no'
    $Script:CorreuCua.UltimaVolta = Get-Date
    _CorreuCuaDesaEstat @{ avis = 'enviament'; error = 'HTTP 403'; avisat = 'enviament|HTTP 403' }
    Reset-CorreuCuaAvis
    AssertEq ([string](Get-CorreuCuaEstat)['avis']) '' 'clau nova: l avis vell fora'
    Assert ($Script:CorreuCua.UltimaVolta -eq [datetime]::MinValue) 'clau nova: la cua ho torna a provar a la volta seguent'

    $cmSt = _CmFns @() $cmCfg { }
    $cmR = Invoke-CorreuCuaPassada $cmSt.Fns
    AssertEq @($cmR.Enviats, $cmR.Errors, $cmR.Pendents) @(0, 0, 0) 'cua buida: res'
    AssertEq ([string](Get-CorreuCuaEstat)['avis']) '' 'cua buida: treu l avis que hi hagues'

    $cmSt = _CmFns $cmFitxers $cmCfg { }
    $cmSt.Fns.Llista = { throw 'sense xarxa' }
    $cmR = Invoke-CorreuCuaPassada $cmSt.Fns
    AssertEq $cmR.Pendents 0 'sense xarxa: no peta'
    Assert ((Get-Content -LiteralPath (Get-AutoLogPath 'correu-mobil-log.txt') -Raw) -like '*sense xarxa*') 'sense xarxa: queda al registre'

    Write-Host "`n--- Correu del mobil: guards ---"
    $cmSup = Split-Path -Parent $TestsDir
    $cmVig = _SenseComentaris (Join-Path (Join-Path $cmSup 'mobil') 'Vigilant.ps1')
    Assert (([regex]::Matches($cmVig, 'Test-CorreuCuaNom')).Count -ge 2) 'el Vigilant se salta els correu_ (als dos modes)'
    $cmMa = _SenseComentaris (Join-Path $cmSup 'ModeAutomatic.ps1')
    Assert ($cmMa.Contains("'CorreuMobilAuto.ps1'")) 'CorreuMobilAuto.ps1 es a la llista de scripts en segon pla'
    $cmJs = [System.IO.File]::ReadAllText((Join-Path (Join-Path (Split-Path -Parent $cmSup) 'docs') 'email.js'))
    Assert (-not ($cmJs -match 'emailjs\.com|EMAILJS_')) 'el mobil (email.js) ja no fa servir EmailJS ni les seves claus'
    $cmCe = _SenseComentaris (Join-Path $cmSup 'CorreuEinesPantalla.ps1')
    Assert ($cmCe -match "Nom = 'Clau'[^}]*Invoke-CanviaClauEmailJs") 'Configuracio correu electronic te el boto per CANVIAR la Private key'
} catch {
    Assert $false ("correu del mobil: excepcio " + $_.Exception.Message)
} finally {
    $env:LOCALAPPDATA = $cmOrigLad
    Remove-Item -LiteralPath $cmDir -Recurse -Force -ErrorAction SilentlyContinue
}
