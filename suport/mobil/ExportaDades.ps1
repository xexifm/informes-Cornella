#requires -Version 5.1
<#
.SYNOPSIS
  Exporta les dades del programa a JSON perque el formulari web del mobil les
  llegeixi sense cap gestio manual.

.DESCRIPTION
  Genera dos tipus de sortida, separades per sensibilitat:

  1. PLANTILLES (NO contenen dades personals) -> docs/dades/*.json
       - cataleg-<BaseName>.json  (un per cada cataleg amb deficiencies a triar;
                                   els informes de cos fix com TERMINI s'ometen)
       - conclusions.json         (nomes les dels tipus exportats al mobil)
       - capcalera.json           (placeholders <<...>> detectats i les linies
                                   de la capcalera del correu)
       - correu-format.json       (les mides del correu, de Format.ps1)
       - manifest.json            (llista de catalegs + data de generacio)
     Aquests fitxers SI es pugen al GitHub public (GitHub Pages els serveix al
     mobil des de la carpeta /docs). Els refresca i puja Actualitzar.bat.

  2. ACTIVITATS (dades personals: noms i adreces) -> $DriveDadesDir\activitats.json
     NOMES els camps de capcalera per ID GIA. Van a la carpeta PRIVADA de Google
     Drive. NO es pugen MAI al GitHub public.

.PARAMETER Plantilles
  Exporta nomes les plantilles (REQ/conclusions/capcalera) a docs/dades.

.PARAMETER Activitats
  Exporta nomes la base de dades d'activitats a Drive.

  Si no s'indica cap dels dos, s'exporten totes dues coses.

.NOTES
  Reutilitza les funcions de GenerarInforme.ps1 (Get-ParsedCataleg, Read-Conclusions,
  Initialize-ActivitatsCache...) carregant-lo en mode headless. Necessita Word
  instal·lat (i Excel per a -Activitats).
#>
param(
    [switch]$Plantilles,
    [switch]$Activitats
)

$ErrorActionPreference = 'Stop'

$ScriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
# Aquest script viu a suport/mobil/. El motor compartit (GenerarInforme.ps1)
# viu a suport/, que es el directori pare.
$SuportDir  = Split-Path -Parent $ScriptRoot

# Carreguem el MOTOR (nomes definicions): defineix les funcions i les rutes
# ($EstructuralsDir, $ConclusionsPath, $HeaderPath, $DriveDadesDir...) sense
# obrir cap finestra. Som un script de consola, aixi que tampoc volem WinForms.
# $RepoRoot el defineix Motor.ps1 (arrel del clone), aixi que $WebDadesDir
# surt correcte.
$MotorSenseGui = $true
. (Join-Path $SuportDir 'Motor.ps1')

# Si no s'especifica res, fem totes dues exportacions.
if (-not $Plantilles -and -not $Activitats) {
    $Plantilles = $true
    $Activitats = $true
}

# Les dades del mobil viuen a docs/dades (GitHub Pages les serveix des de
# /docs). $RepoRoot el defineix GenerarInforme.ps1 (arrel del clone).
$WebDadesDir = Join-Path $RepoRoot (Join-Path 'docs' 'dades')

# Converteix un element del cataleg (de Get-ParsedCataleg) en un objecte
# JSON-friendly (arrays plans en lloc d'ArrayList), preservant
# Kind/Short/BodyLines/Children. Les BodyLines es deixen TAL QUAL (amb els
# marcadors [[URL]] i els placeholders [CAMP:]/[OPCIO:]): el formulari web les
# interpreta igual que el motor del PC.
function _ItemToJson($el, [bool]$grisPare = $false) {
    $children = @()
    $gris = ((_ColorMarca $el $grisPare) -eq 'nousat')
    if ($el.Children) {
        foreach ($ch in $el.Children) {
            $children += (_AmbFavorit ([pscustomobject]@{
                Kind      = $ch.Kind
                Short     = $ch.Short
                BodyLines = @($ch.BodyLines)
            }) $ch $gris)
        }
    }
    return (_AmbFavorit ([pscustomobject]@{
        Kind      = $el.Kind
        Short     = $el.Short
        BodyLines = @($el.BodyLines)
        Children  = $children
    }) $el $grisPare)
}

# ELS FAVORITS (CatalegFavorits.ps1) tambe al mobil, que els pinta en vermell
# com el PC. Abans no hi arribaven perque aquesta exportacio tria els camps UN A
# UN i la marca no hi era. Nomes s'escriu quan es certa: un "Favorit": false a
# cada punt engreixaria el fitxer i el diff de cada Actualitzar.bat.
# Els que no s'usen mai (en gris) hi van com "NoUsat", ja amb l'HERENCIA de la
# seccio resolta (_ColorMarca, la mateixa regla que l'arbre del PC): el mobil
# nomes ha de pintar.
function _AmbFavorit($o, $el, [bool]$grisPare = $false) {
    switch (_ColorMarca $el $grisPare) {
        'favorit' { $o | Add-Member -NotePropertyName Favorit -NotePropertyValue $true }
        'nousat'  { $o | Add-Member -NotePropertyName NoUsat -NotePropertyValue $true }
    }
    return $o
}

# Els placeholders que ja hi ha publicats a docs/dades/capcalera.json. Es el
# fallback quan no hi ha Word: val mes deixar-los com estaven que publicar-ne
# una llista BUIDA, que al mobil es veuria com "aquesta capcalera no te camps".
function _CapcaleraPlaceholdersPublicats {
    $o = Read-JsonFile (Join-Path $WebDadesDir 'capcalera.json')
    if ($null -eq $o) { return ,[string[]]@() }
    return ,[string[]]@($o.Placeholders)
}

# capcalera.json: els placeholders del Pas 2 i, per al CORREU, les linies amb
# etiqueta de '0 CAPCALERA' (ID GIA ... Objecte) i les plantilles de l'Objecte.
# El PC munta la capcalera del correu amb les MATEIXES dues coses
# (_CorreuCapcaleraLinies, $Script:OrigenPlantilles): aixi els dos correus
# porten les mateixes linies i en el mateix ordre.
function _CapcaleraMobil($placeholders) {
    return [pscustomobject]@{
        Placeholders = @($placeholders)
        Correu       = @(_CorreuCapcaleraLinies (Read-JsonFile (Get-CapcaleraJsonPath)))
        Titol        = [string](_CorreuCapcaleraTitol (Read-JsonFile (Get-CapcaleraJsonPath)))
        Origen       = [pscustomobject]$Script:OrigenPlantilles
    }
}

function Export-Plantilles {
    if (-not (Test-Path -LiteralPath $WebDadesDir)) {
        New-Item -ItemType Directory -Path $WebDadesDir -Force | Out-Null
    }
    # WORD S'OBRE TARD I NOMES SI CAL.
    #
    # Abans aquesta linia era "$word = New-WordApp" i, en un PC sense Word, la
    # funcio moria aqui mateix: NO es regenerava RES -ni cataleg-*.json ni
    # conclusions.json ni manifest.json-, que son JSON -> JSON purs i no toquen
    # el Word per res. Aixo va ser una de les dues causes que docs/dades es
    # quedes 6 commits enrere del cataleg de debo sense que ho digues ningu.
    # L'unic tros que necessita Word es llegir els <<...>> de 0 CAPCALERA.docx.
    $word = $null
    try {
        $catalegs = @(Get-Catalegs)
        if ($catalegs.Count -eq 0) {
            Write-Host "  (cap cataleg .json trobat a $EstructuralsDir)"
        }
        $catNames = @()
        foreach ($cat in $catalegs) {
            $parsed = Get-ParsedCataleg -path $cat.FullName
            # El mobil NOMES gestiona informes amb deficiencies a triar (REQ1).
            # Els informes de cos fix (p.ex. TERMINI) NO van al formulari web.
            if ($parsed.IsFixedBody) {
                Write-Host "  (ometo $($cat.BaseName): informe de cos fix, no va al mobil)"
                continue
            }
            $sectionsJson = @()
            foreach ($sec in $parsed.Sections) {
                $itemsJson = @()
                # El gris de la seccio arriba a tot; el d'una subseccio, als
                # punts que la segueixen (la llista es plana).
                $grisSec = ((_ColorMarca $sec) -eq 'nousat')
                $gris = $grisSec
                foreach ($el in $sec.Items) {
                    if ([string]$el.Kind -eq 'subsection') {
                        $itemsJson += (_ItemToJson $el $grisSec)
                        $gris = ((_ColorMarca $el $grisSec) -eq 'nousat')
                    } else { $itemsJson += (_ItemToJson $el $gris) }
                }
                $sectionsJson += (_AmbFavorit ([pscustomobject]@{ Title = $sec.Title; Items = $itemsJson }) $sec)
            }
            $obj = [pscustomobject]@{
                BaseName  = $cat.BaseName
                IntroText = $parsed.IntroText
                Sections  = $sectionsJson
            }
            Write-JsonFile (Join-Path $WebDadesDir ("cataleg-$($cat.BaseName).json")) $obj 12
            $catNames += $cat.BaseName
            Write-Host "  cataleg-$($cat.BaseName).json"
        }

        # Conclusions: NOMES les dels tipus d'informe exportats al mobil. Cada
        # tipus te la seva seccio a 0 CONCLUSIONS.json; ajuntem les seccions dels
        # catalegs exportats (dedup per titol). Aixi el mobil no veu mai les
        # conclusions d'un tipus que no ofereix (p.ex. TERMINI). Les frases
        # ::SEMPRE:: son globals (iguals per a tots els tipus).
        $conclHeader = ''
        $conclSel    = @()
        $conclAlways = @()
        $seenTitles  = @{}
        foreach ($t in $catNames) {
            $c = Read-Conclusions -path $ConclusionsPath -reportType $t
            if ([string]::IsNullOrEmpty($conclHeader)) { $conclHeader = $c.HeaderText }
            if ($conclAlways.Count -eq 0)              { $conclAlways = @($c.Always) }
            foreach ($s in $c.Selectable) {
                if (-not $seenTitles.ContainsKey($s.Title)) {
                    $seenTitles[$s.Title] = $true
                    $conclSel += [pscustomobject]@{ Title=$s.Title; Body=$s.Body }
                }
            }
        }
        $conclObj = [pscustomobject]@{
            HeaderText = $conclHeader
            Selectable = @($conclSel)
            Always     = @($conclAlways)
        }
        Write-JsonFile (Join-Path $WebDadesDir 'conclusions.json') $conclObj 8
        Write-Host "  conclusions.json"

        # Capcalera: placeholders <<...>> presents al 0 CAPCALERA.docx. UNIC
        # tros que necessita Word; si no hi es, conservem els ja publicats.
        $headerFields = $null
        if (Test-Path -LiteralPath $HeaderPath) {
            $word = New-WordApp -Opcional
            if ($null -ne $word) {
                $doc = $word.Documents.Open($HeaderPath, $false, $true)
                try {
                    $txt = [string]$doc.Content.Text
                    $seen = @{}
                    $headerFields = @()
                    foreach ($m in ([regex]'<<\s*([A-Za-z0-9_]+)\s*>>').Matches($txt)) {
                        $name = $m.Groups[1].Value
                        if (-not $seen.ContainsKey($name)) { $seen[$name] = $true; $headerFields += $name }
                    }
                } finally { $doc.Close($false) }
            }
        }
        if ($null -eq $headerFields) {
            # SENSE @() al voltant: la funcio ja torna un [string[]] amb el
            # 'return ,' que evita que PowerShell el desemboliqui. Embolcallar-lo
            # una segona vegada el niava dins d'un altre array i capcalera.json
            # sortia amb els 8 placeholders dins d'una llista d'un sol element.
            $headerFields = _CapcaleraPlaceholdersPublicats
            Write-Host "  (sense Word: conservo els $($headerFields.Count) placeholders ja publicats)"
        }
        Write-JsonFile (Join-Path $WebDadesDir 'capcalera.json') (_CapcaleraMobil $headerFields) 4
        Write-Host "  capcalera.json"

        # El FORMAT del correu (el de l'informe de REQ1): les mides surten de
        # $ReportFormatConfig i el mobil les llegeix d'aqui (docs\correu.js).
        Write-JsonFile (Join-Path $WebDadesDir 'correu-format.json') (_CorreuFormat) 5
        Write-Host "  correu-format.json"

        # Manifest
        Write-JsonFile (Join-Path $WebDadesDir 'manifest.json') ([pscustomobject]@{
            GeneratedAt  = (Get-Date).ToString('o')
            Catalegs     = @($catNames)
            HeaderFields = @($headerFields)
        }) 4
        Write-Host "  manifest.json"
    } finally {
        Close-WordApp $word
    }
}

function Export-ActivitatsCmd {
    $latest = Find-LatestActivitatsExcel
    if ($null -eq $latest) {
        Write-Host "  (cap Excel d'activitats trobat; ometo l'exportacio d'activitats)"
        return
    }

    # PRIMER, la base llegida al disc per als informes (Get-ActivitatsCacheFitxer,
    # Activitats.ps1): -Activitats el llanca la baixada del GIA amb cada Excel
    # nou, i aixi el primer informe del dia ja no ha d'obrir l'Excel (l'usuari,
    # desembre 2026: "triga molt en obrir la pestanya on es tria l'activitat").
    # Si ja hi era, no obre res.
    $cache = Get-ActivitatsCacheFitxer $latest.File

    # I ELS DEURES FETS de les eines que llegeixen l'Excel (MemoriaCau.ps1).
    # La lectura de dalt ja ha deixat feta la COPIA de l'Excel (Get-LlibreExcel);
    # aqui es calculen i es desen els resultats de l'Excel Errors i de
    # l'Inf -> GIA Comprovar, de Controls periodics i del Pla de verificacio,
    # perque el primer que les obri ja els trobi. Si ja hi eren (res no ha
    # canviat), no es fa res. Mai no atura la pujada.
    foreach ($pre in @('Get-ExcelErrorsResultat', 'Get-CxResultat', 'Get-ControlsPeriodicsResultat', 'Get-PvResultat')) {
        try { [void](& $pre) } catch { Write-Host ("  (no s'ha pogut deixar calculat " + $pre + ': ' + $_.Exception.Message + ')') }
    }

    # Comprovacio RAPIDA abans de pujar res: si el
    # Drive ja te una base d'activitats amb la mateixa data (o mes nova), no
    # cal exportar res. Aixi Actualitzar.bat no triga obrint l'Excel ni pujant
    # un fitxer identic cada vegada. Nomes exportem si la base local es MES NOVA.
    $localDate = if ($latest.Date) { $latest.Date } else { [datetime]::MinValue }
    $driveDate = Get-DriveActivitatsDate
    if (-not (Test-ShouldExportActivitats $localDate $driveDate)) {
        Write-Host ("  El Drive ja esta al dia ({0}); ometo l'exportacio (la base local es {1})." -f $driveDate.ToString('yyyy-MM-dd'), $localDate.ToString('yyyy-MM-dd'))
        return
    }

    Write-Host ("  La base local ({0}) es mes nova que la del Drive ({1}); exporto..." -f $localDate.ToString('yyyy-MM-dd'), $(if ($driveDate -le [datetime]::MinValue) { 'cap' } else { $driveDate.ToString('yyyy-MM-dd') }))
    $ok = Export-ActivitatsToDrive $cache $latest
    if ($ok) {
        Write-Host "  activitats.json -> $DriveDadesDir ($($cache.ById.Count) activitats, font $($latest.File.Name))"
    }
}

if ($Plantilles) {
    Write-Host "Exportant plantilles a $WebDadesDir ..."
    Export-Plantilles
}
if ($Activitats) {
    Write-Host "Exportant base de dades d'activitats a Drive ..."
    Export-ActivitatsCmd
    # I la CCO del mobil (CorreuMobil.ps1): no va al GitHub, va al Drive privat.
    Write-Host ("  " + (Publish-CorreuMobilCco).Text)
}
Write-Host "Fet."
