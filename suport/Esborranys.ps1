#requires -Version 5.1
<#
.SYNOPSIS
  Els informes que queden A MITGES, per continuar-los.

.DESCRIPTION
  L'usuari (desembre 2026): «Enrere no ha de fer perdre res, nomes anar a la
  pantalla anterior.» Dins d'un assistent, cada pas recorda el que s'hi ha posat.
  Pero l'Enrere del PRIMER pas torna al menu, i alli s'acabava l'assistent i tot
  el que se sabia de l'informe. El mateix amb la X d'una finestra o amb un error
  en generar.

  Ara, si se surt d'un assistent sense haver fet l'informe, l'estat es guarda
  aqui, i en tornar a entrar al MATEIX assistent es pregunta si es vol continuar.
  ES PREGUNTA i no es recupera sol: qui tornava al menu per fer un informe d'una
  ALTRA activitat hi trobaria marcats els punts de la primera.

  Nomes en memoria: dura mentre el programa es obert (tambe a la safata). Els
  informes ja fets tenen el seu cami ("Recuperar dades ultim informe" i la base
  de dades de llicencies).

  CONVENCIO ASCII: el codi no porta accents.
#>

$Script:Esborranys = @{}

# $header: la capcalera (nomes per dir de quina activitat es). Sense ID GIA no
# hi ha res que valgui la pena guardar.
function Save-Esborrany([string]$clau, $header, $dades) {
    $gia = ''; $tit = ''
    if ($null -ne $header) { $m = ConvertTo-Mapa $header; $gia = ([string]$m['ID_GIA']).Trim(); $tit = ([string]$m['TITULAR']).Trim() }
    if ($gia -eq '') { return }
    $Script:Esborranys[$clau] = @{ Gia = $gia; Titular = $tit; Dades = $dades }
}

# De quina activitat es el que hi ha a mitges ('' si no n'hi ha).
function Get-EsborranyGia([string]$clau) {
    if ($null -eq $Script:Esborranys[$clau]) { return '' }
    return [string]$Script:Esborranys[$clau].Gia
}

function Remove-Esborrany([string]$clau) { $Script:Esborranys.Remove($clau) }

# El que hi havia a mitges, si l'usuari el vol continuar; si no, $null.
function Get-Esborrany([string]$clau) {
    $e = $Script:Esborranys[$clau]
    if ($null -eq $e) { return $null }
    if (-not (Test-ContinuarEsborrany ([string]$e.Gia) ([string]$e.Titular))) { $Script:Esborranys.Remove($clau); return $null }
    return $e.Dades
}

# Les dues preguntes, en funcions a part: les proves de navegacio les responen.
function Test-ContinuarEsborrany([string]$gia, [string]$titular) {
    $qui = if ($titular) { $gia + ' (' + $titular + ')' } else { $gia }
    return ([string][System.Windows.Forms.MessageBox]::Show(
        ("Tens un informe a mitges: " + $qui + ".`n`nVols continuar-lo on el vas deixar?`n`n" +
         "S" + [char]0x00ED + " = continuar amb tot el que hi havies posat`nNo = comen" + [char]0x00E7 + "ar-ne un de nou"),
        'Informe a mitges', 'YesNo', 'Question') -eq 'Yes')
}

function Test-ConservarEnCanviarGia([string]$abans, [string]$ara) {
    return ([string][System.Windows.Forms.MessageBox]::Show(
        ("Has canviat l'ID GIA de " + $abans + " a " + $ara + ".`n`nVols conservar el que ja hi havies marcat i omplert?`n`n" +
         "S" + [char]0x00ED + " = nom" + [char]0x00E9 + "s corregia l'ID`nNo = " + [char]0x00E9 + "s una altra activitat, comen" + [char]0x00E7 + "ar de nou"),
        "Canvi d'ID GIA", 'YesNo', 'Question') -eq 'Yes')
}
