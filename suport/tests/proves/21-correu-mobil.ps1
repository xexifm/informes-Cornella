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
    AssertEq $cmR.Avis 'dolent' 'passada: un correu que no es tornara a provar -> avis'
    Assert ((_CorreuCuaAvisText (Get-CorreuCuaEstat)) -match 'NO s.ha enviat') 'passada: ...i el programa ho dira'
    Reset-CorreuCuaAvis
    $cmSt = _CmFns @($cmFitxers | Where-Object { $_.Id -ne '3' }) $cmCfg { }
    AssertEq (Invoke-CorreuCuaPassada $cmSt.Fns).Avis '' 'passada: tot be, cap avis'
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
    $Script:MobilAuto.UltimaVolta = Get-Date
    _CorreuCuaDesaEstat @{ avis = 'enviament'; error = 'HTTP 403'; avisat = 'enviament|HTTP 403' }
    Reset-CorreuCuaAvis; Reset-MobilAutoVolta
    AssertEq ([string](Get-CorreuCuaEstat)['avis']) '' 'clau nova: l avis vell fora'
    $cmMa2 = _SenseComentaris (Join-Path (Split-Path -Parent $TestsDir) 'MobilAutomatic.ps1')
    Assert ($cmMa2 -match '(?s)function Invoke-CanviaClauEmailJs \{.*?Reset-CorreuCuaAvis.*?Reset-MobilAutoVolta') 'clau nova: es treu l avis I es torna a provar de seguida'
    Assert ($Script:MobilAuto.UltimaVolta -eq [datetime]::MinValue) 'clau nova: Revisar mobil ho torna a provar a la volta seguent'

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
    Assert ($cmMa.Contains("'MobilAuto.ps1'")) 'MobilAuto.ps1 es a la llista de scripts en segon pla (el boto Aturar)'
    $cmMo = _SenseComentaris (Join-Path $cmSup 'MobilAutomatic.ps1')
    Assert ($cmMo -match '(?s)function Invoke-RevisarMobil \{.*?MobilAuto\.ps1.*?-Manual') 'la rajola fa la MATEIXA passada que l automatic (MobilAuto.ps1 -Manual)'
    $cmAu = _SenseComentaris (Join-Path $cmSup 'MobilAuto.ps1')
    Assert ($cmAu.Contains('Invoke-CorreuCuaPassada') -and $cmAu.Contains('Vigilant.ps1')) 'la passada fa els informes I els correus'
    Assert ($cmAu.Contains("Global\InformesCornella.MobilAuto")) 'la passada te mutex (la rajola i l automatic no fan el mateix paquet dues vegades)'

    Write-Host "`n--- Revisar mobil: l'interruptor A/M ---"
    Assert ($Script:ModesAuto.Contains('revisarmobil')) 'Revisar mobil es al registre dels automatismes'
    Assert (Test-MobilAutoToca $true ([datetime]'2026-12-16T10:05:00') ([datetime]'2026-12-16T10:00:00')) 'A: als 5 minuts toca'
    Assert (-not (Test-MobilAutoToca $true ([datetime]'2026-12-16T10:04:59') ([datetime]'2026-12-16T10:00:00'))) 'A: abans, no'
    Assert (-not (Test-MobilAutoToca $false ([datetime]'2026-12-16T10:05:00') ([datetime]::MinValue))) 'M: mai'
    Assert (Test-MobilAutoToca $true (Get-Date) ([datetime]::MinValue)) 'A: en obrir el programa, de seguida'
    Assert (-not (Get-AvisAbansAuto 'revisarmobil')) 'no porta l avis abans (no llegeix la base del GIA)'
    AssertEq (_MobilRequisitText $true $true $false) '' 'requisit: amb el Drive autoritzat, es pot engegar'
    Assert ((_MobilRequisitText $true $false $false) -like '*autoritzat*') 'requisit: sense autoritzar, no (es quedaria esperant el navegador)'
    AssertEq (_MobilRequisitText $false $false $true) '' 'requisit: amb la carpeta del Drive d escriptori, es pot engegar'
    Assert ((_MobilRequisitText $false $false $false) -ne '') 'requisit: sense res configurat, no'
    $cmLad = $LocalActivitatsDir; $LocalActivitatsDir = $cmDir
    try {
        Assert (_MobilAutoActiu) 'per defecte en A (la cua de correus ja anava sola)'
        [void](_MobilAutoDesaActiu $false)
        Assert (-not (_MobilAutoActiu)) 'l interruptor es desa'
        [void](Save-MobilEstat @{ avis_informes = 'x' })
        Assert (-not (_MobilAutoActiu)) 'desar una altra cosa no toca l interruptor'
    } finally { $LocalActivitatsDir = $cmLad }
    AssertEq (_MobilResumText @{ pending = 0; correusPend = 0 }) "No hi havia res pendent del m$([char]0x00F2)bil." 'resum: res'
    AssertEq (_MobilResumText @{ pending = 2; ok = 2; err = 0; correusPend = 1; correus = 1; correusErr = 0 }) "Informes generats: 2`nCorreus enviats: 1" 'resum: informes i correus'
    Assert ((_MobilResumText @{ pending = 0; correusPend = 3; correus = 0; correusErr = 0; avisCorreu = 'clau' }) -like '*Private key*') 'resum: sense clau, ho diu'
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
