#requires -Version 5.1
<#
.SYNOPSIS
  «Revisar mobil» amb interruptor A/M: tot el que ve del mobil (desembre 2026).

.DESCRIPTION
  L'usuari: "inclou la revisio cada 5 minuts dins el Revisar mobil i posa un
  boto per activar-ho i desactivar-ho. Que Revisar mobil serveixi per revisar
  tots els aspectes que provinguin del mobil."

  Del mobil arriben dues coses a la carpeta Entrada del Drive:
    - els PAQUETS d'informe (paquet_*.json): els genera mobil/Vigilant.ps1;
    - els CORREUS (correu_*.json): els envia la cua (CorreuMobilCua.ps1).

  Una sola passada fa les dues coses: MobilAuto.ps1, en un proces a part. La
  rajola (manual) la llanca i n'espera el resum; l'interruptor en A la llanca
  cada $Script:MobilAutoMinuts minuts mentre el programa es obert. No va per
  la programacio de Configuracio (hores / dies / setmanes): 5 minuts no hi cap,
  i un correu del mobil no pot esperar a l'endema.

  Per defecte esta en A: fins ara la cua de correus anava sempre, i apagar-la
  sense dir-ho deixaria els correus del mobil sense sortir.
#>

$Script:MobilAutoMinuts = 5
$Script:MobilAuto = @{ UltimaVolta = [datetime]::MinValue }
$Script:MobilEstatPlantilla = [ordered]@{ auto = $true; mode = ''; revisat_el = ''; avis_informes = '' }

function _MobilStatePath {
    if ([string]::IsNullOrWhiteSpace($LocalActivitatsDir)) { return '' }
    return [string](Join-Path $LocalActivitatsDir 'mobil-state.json')
}
function Get-MobilEstat { return (Read-EstatAuto (_MobilStatePath) $Script:MobilEstatPlantilla) }
function Save-MobilEstat($canvis) { return (Save-EstatAuto (_MobilStatePath) $canvis $Script:MobilEstatPlantilla) }

function _MobilAutoActiu { return [bool](Get-MobilEstat)['auto'] }
function _MobilAutoDesaActiu([bool]$on) {
    if ($on) { $Script:MobilAuto.UltimaVolta = [datetime]::MinValue }
    return (Save-MobilEstat @{ auto = $on })
}
function _MobilUltimMode { return [string](Get-MobilEstat)['mode'] }

# '' si el Drive del mobil esta a punt; si no, el que l'usuari ha de fer. Sense
# autoritzar, la passada en segon pla es quedaria esperant el navegador.
function _MobilRequisitText([bool]$hiHaIds, [bool]$apiLlesta, [bool]$hiHaCarpeta) {
    if ($hiHaIds -and -not $apiLlesta) {
        return ("Aquest PC encara no est" + [char]0x00E0 + " autoritzat al Google Drive del m" + [char]0x00F2 + "bil.`n`nClica una vegada la rajola 'Revisar m" + [char]0x00F2 + "bil' (en manual): et demanar" + [char]0x00E0 + " l'autoritzaci" + [char]0x00F3 + ". Despr" + [char]0x00E9 + "s ja es pot posar en autom" + [char]0x00E0 + "tic.")
    }
    if (-not $hiHaIds -and -not $hiHaCarpeta) {
        return ("No hi ha cap carpeta del m" + [char]0x00F2 + "bil configurada (DESPLEGAMENT-MOBIL.md).")
    }
    return ''
}
function _MobilRequisit {
    $ids = [bool]($DriveEntradaId -and $DriveProcessatsId)
    $api = $false; try { $api = [bool](Test-DriveApiConfigured) } catch { }
    $dir = $false; try { $dir = (-not [string]::IsNullOrWhiteSpace($DriveEntradaDir)) -and (Test-Path -LiteralPath $DriveEntradaDir) } catch { }
    return (_MobilRequisitText $ids $api $dir)
}

# Toca? Nomes en A, cada $Script:MobilAutoMinuts minuts. PURA (amb l'estat donat).
function Test-MobilAutoToca([bool]$actiu, [datetime]$ara, [datetime]$ultima) {
    return ($actiu -and ($ara - $ultima).TotalMinutes -ge $Script:MobilAutoMinuts)
}

function _MobilTipA { return ("Mode AUTOMATIC: cada " + $Script:MobilAutoMinuts + " minuts, mentre el programa es obert, es fan els informes i s'envien els correus que arriben del mobil. Clica per passar-ho a manual.") }

# Una clau d'EmailJS nova: la volta seguent no espera els 5 minuts.
function Reset-MobilAutoVolta { $Script:MobilAuto.UltimaVolta = [datetime]::MinValue }

function Start-MobilAuto { return (Start-ProcesAutoUnic 'revisarmobil' 'MobilAuto.ps1') }

function Invoke-MobilAutoSiToca {
    $ara = Get-Date
    if (-not (Test-MobilAutoToca (_MobilAutoActiu) $ara $Script:MobilAuto.UltimaVolta)) { return $false }
    $Script:MobilAuto.UltimaVolta = $ara
    if ((_MobilRequisit) -ne '') { return $false }
    return (Invoke-AutoConfirmat 'revisarmobil' { Start-MobilAuto })
}

# El resum d'una passada, per a l'usuari. $r: @{ ok; err; pending; correus;
# correusErr; correusPend; avisCorreu }. PURA.
function _MobilResumText($r) {
    $l = New-Object System.Collections.ArrayList
    $pend = [int]$r.pending; $cp = [int]$r.correusPend
    if ($pend -eq 0 -and $cp -eq 0) { return ("No hi havia res pendent del m" + [char]0x00F2 + "bil.") }
    if ($pend -gt 0) { [void]$l.Add("Informes generats: " + [int]$r.ok + $(if ([int]$r.err -gt 0) { " (errors: " + [int]$r.err + ")" } else { '' })) }
    if ($cp -gt 0) {
        [void]$l.Add("Correus enviats: " + [int]$r.correus + $(if ([int]$r.correusErr -gt 0) { " (errors: " + [int]$r.correusErr + ")" } else { '' }))
        if ([string]$r.avisCorreu -eq 'clau') { [void]$l.Add("Els correus esperen: falta la Private key d'EmailJS en aquest PC.") }
        elseif ([string]$r.avisCorreu -eq 'enviament') { [void]$l.Add("Algun correu no ha sortit: es tornar" + [char]0x00E0 + " a provar sol.") }
    }
    return ($l -join "`n")
}

# En A, els informes que s'han fet sols: el programa ho diu una vegada.
function Show-MobilAvisSiCal {
    $t = [string](Get-MobilEstat)['avis_informes']
    if ([string]::IsNullOrWhiteSpace($t)) { return }
    [void](Save-MobilEstat @{ avis_informes = '' })
    [void][System.Windows.Forms.MessageBox]::Show(("Han arribat informes del m" + [char]0x00F2 + "bil i ja s'han fet:`n`n" + $t), ('Revisar m' + [char]0x00F2 + 'bil'), 'OK', 'Information')
}

# ----------------------------------------------------------------------------
# LA RAJOLA (manual) i els avisos al programa
# ----------------------------------------------------------------------------
# Revisa UNA vegada tot el que ha arribat del mobil: els informes (els genera)
# i els correus (els envia). Llanca MobilAuto.ps1 -Manual (la mateixa passada
# que l'interruptor en A, MobilAutomatic.ps1), n'espera el resum i el mostra.
# Normalment SENSE finestra de consola; nomes visible el primer cop, si cal
# autoritzar Google Drive (mode API), perque l'usuari pugui completar-ho.
function Invoke-RevisarMobil {
    $titol = 'Revisar m' + [char]0x00F2 + 'bil'
    $scr = Join-Path $ScriptRoot 'MobilAuto.ps1'
    if (-not (Test-Path -LiteralPath $scr)) {
        [System.Windows.Forms.MessageBox]::Show("No s'ha trobat MobilAuto.ps1.", $titol, 'OK', 'Error') | Out-Null
        return
    }
    # Cal autoritzar Drive (primer cop, mode API)? Aleshores ho fem visible.
    $needsAuth = $false
    try { $needsAuth = ($DriveEntradaId -and -not (Test-DriveApiConfigured)) } catch { $needsAuth = $false }

    $resFile = Join-Path $env:TEMP ("revisarmobil_" + [guid]::NewGuid().ToString() + ".json")
    $psArgs = "-NoProfile -ExecutionPolicy Bypass -File `"$scr`" -Manual -ResultFile `"$resFile`""
    try {
        if ($needsAuth) {
            Start-Process -FilePath 'powershell.exe' -ArgumentList $psArgs -Wait | Out-Null
        } else {
            Start-Process -FilePath 'powershell.exe' -ArgumentList $psArgs -WindowStyle Hidden -Wait | Out-Null
        }
    } catch {
        [System.Windows.Forms.MessageBox]::Show("No s'ha pogut revisar el mobil:`n$($_.Exception.Message)", $titol, 'OK', 'Error') | Out-Null
        return
    }

    $r = $null
    try { if (Test-Path -LiteralPath $resFile) { $r = Read-JsonFile $resFile; Remove-Item -LiteralPath $resFile -Force -ErrorAction SilentlyContinue } } catch { }
    if ($null -eq $r) { $r = [pscustomobject]@{ ok = 0; err = 0; pending = 0; correus = 0; correusErr = 0; correusPend = 0; avisCorreu = '' } }
    $txt = _MobilResumText $r
    $icon = if ([int]$r.err -gt 0 -or [int]$r.correusErr -gt 0 -or [string]$r.avisCorreu -ne '') { 'Warning' } else { 'Information' }
    if ([string]$r.avisCorreu -eq 'clau') {
        $q = [System.Windows.Forms.MessageBox]::Show($txt + "`n`nVols posar la Private key ara?", $titol, 'YesNo', 'Warning')
        if ($q -eq 'Yes') { [void](Invoke-CanviaClauEmailJs) }
        return
    }
    [System.Windows.Forms.MessageBox]::Show($txt, $titol, 'OK', $icon) | Out-Null
}

# Canviar la clau (Configuracio correu electronic i l'avis de la cua del mobil):
# la desa i fa que la cua dels correus del mobil ho torni a provar de seguida.
function Invoke-CanviaClauEmailJs {
    if (-not (Show-EmailJsClauDialeg)) { return $false }
    Reset-CorreuCuaAvis
    Reset-MobilAutoVolta
    [void][System.Windows.Forms.MessageBox]::Show(("Private key desada en aquest PC (xifrada). Els correus del m" + [char]0x00F2 + "bil que esperaven es tornen a provar ara."), "Private key d'EmailJS", 'OK', 'Information')
    return $true
}

# Els correus que no surten (falta la clau, EmailJS els refusa): una vegada.
function Show-CorreuCuaAvisSiCal {
    $est = Get-CorreuCuaEstat
    $t = _CorreuCuaAvisText $est
    if ($t -eq '') { return }
    _CorreuCuaDesaEstat @{ avisat = ([string]$est['avis'] + '|' + [string]$est['error']) }
    if ([string]$est['avis'] -eq 'clau' -or (Test-CorreuCuaErrorDeClau ([string]$est['error']))) {
        $r = [System.Windows.Forms.MessageBox]::Show($t, 'Correus del m' + [char]0x00F2 + 'bil', 'YesNo', 'Warning')
        if ($r -eq 'Yes') { [void](Invoke-CanviaClauEmailJs) }
        return
    }
    [void][System.Windows.Forms.MessageBox]::Show($t, 'Correus del m' + [char]0x00F2 + 'bil', 'OK', 'Warning')
}


# L'interruptor A/M de la rajola (el registre de ModeAutomatic.ps1). No porta
# l'avis abans (no llegeix la base del GIA) ni programacio de Configuracio.
[void]$Script:AvisAbansNoAplica.Add('revisarmobil')
$Script:ModesAuto['revisarmobil'] = @{
    Titol     = ('Revisar m' + [char]0x00F2 + 'bil')
    Actiu     = { _MobilAutoActiu }
    DesaActiu = { param($on) _MobilAutoDesaActiu $on }
    UltimMode = { _MobilUltimMode }
    SiToca    = { Invoke-MobilAutoSiToca }
    Requisit  = { _MobilRequisit }
    TipA      = { _MobilTipA }
    TipM      = "Mode MANUAL: nomes es revisa quan cliques la rajola (els correus del mobil esperen fins llavors). Clica per posar-ho en automatic."
}
[void]$Script:RellotgeGanxos.Despres.Add({ Show-CorreuCuaAvisSiCal })
[void]$Script:RellotgeGanxos.Despres.Add({ Show-MobilAvisSiCal })
