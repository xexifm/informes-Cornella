#requires -Version 5.1
<#
.SYNOPSIS
  Llegir i escriure JSON. Una sola manera, per a tot el programa.

.DESCRIPTION
  Abans, cada modul s'ho feia pel seu compte i aixo tenia tres consequencies
  que es veien al disc:

  1. DOS ENCODINGS INCOMPATIBLES. 17 llocs escrivien amb
     '| Set-Content -Encoding UTF8', que al Windows PowerShell 5.1 posa BOM, i 7
     amb '[IO.File]::WriteAllText(..., UTF8Encoding($false))', que no en posa.
     Dins de la MATEIXA carpeta hi havia les dues coses: ESTRUCTURALS\0
     CAPCALERA.json amb BOM i ESTRUCTURALS\REQ1.json sense. Tres moduls fins i
     tot documentaven "UTF-8 sense BOM" mentre els altres feien el contrari
     sense dir-ho.

  2. CAP ESCRIPTURA ERA ATOMICA. Un desat interromput a mitges (l'usuari tanca
     la sessio, es queda sense bateria, el Drive sincronitza) deixava el fitxer
     TRUNCAT. I com que TOTS els lectors tracten un JSON corrupte igual que un
     fitxer que no hi es -tornen el valor per defecte dins d'un catch buit-, la
     base de llicencies o la de recordatoris es podia perdre SENSE CAP AVIS.
     Aqui s'escriu a un temporal i es MOU a sobre, que es el mateix patro que ja
     feia el .docx (MotorInforme.ps1) i el PDF signat (PdfSignar.ps1).

  3. EL MATEIX ESQUELET COPIAT QUATRE COPS. Load-AppSettings, Load-LastReport,
     Load-ActExtrRegistry i Load-LlicenciaDb feien exactament la mateixa
     seqüencia (Test-Path -> Get-Content -Raw -> IsNullOrWhiteSpace ->
     ConvertFrom-Json -> catch) i nomes es diferenciaven en QUE tornen quan
     falla. Per aixo Read-JsonFile torna $null i prou: el valor per defecte el
     posa el crider, que es l'unic que sap quin ha de ser.

.NOTES
  Es carrega dels PRIMERS a Motor.ps1: Settings.ps1 el fa servir mentre es
  carrega (Load-AppSettings es crida durant el bloc de configuracio), i
  rutes\Ruta.ps1, que corre en un proces a part, tambe l'ha de carregar.
#>

# Llegeix un JSON i el torna com a objecte.
#
# Torna $null en els quatre casos en que no hi ha res utilitzable: el fitxer no
# hi es, es buit, nomes te espais, o no es un JSON valid. NO decideix cap valor
# per defecte: aixo es del crider (uns volen un objecte buit, altres un
# [pscustomobject] amb Version i una llista, i altres $null de debo).
function Read-JsonFile([string]$Path) {
    if ([string]::IsNullOrWhiteSpace($Path)) { return $null }
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    $llegit = $false
    try {
        $raw = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 -ErrorAction Stop
        $llegit = $true
        $obj = $null
        if (-not [string]::IsNullOrWhiteSpace($raw)) { $obj = $raw | ConvertFrom-Json -ErrorAction Stop }
        $Script:JsonNoLlegits.Remove($Path)
        return $obj
    } catch {
        $Script:JsonNoLlegits[$Path] = $(if ($llegit) { 'malmes' } else { 'lectura' })
        return $null
    }
}

# UNA LECTURA QUE HA FALLAT NO POT ACABAR EN UN FITXER BUIDAT (desembre 2026).
# Molts magatzems petits es llegeixen amb Read-JsonFile ("sense fitxer, buit"),
# hi afegeixen una cosa i ho desen tot: si la lectura havia fallat, el que es
# desava era NOMES la cosa nova i la resta es perdia sense cap avis. Read-JsonFile
# apunta aqui el que no ha pogut llegir i Write-JsonText ho mira abans d'escriure:
#   'lectura'  no s'hi ha pogut accedir (la unitat de xarxa, un fitxer obert):
#              NO s'escriu, es diu. Es torna a poder quan una lectura va be.
#   'malmes'   s'ha llegit pero no es un JSON: es guarda a part com a
#              <nom>.malmes-AAAAMMDD-HHMMSS i despres s'escriu.
$Script:JsonNoLlegits = @{}
function _JsonAbansDeDesar([string]$Path) {
    if (-not $Script:JsonNoLlegits.ContainsKey($Path)) { return }
    if (Test-Path -LiteralPath $Path) {
        if ($Script:JsonNoLlegits[$Path] -eq 'lectura') {
            throw ("Abans no s'ha pogut llegir " + $Path + ": no s'hi desa res, per no perdre el que hi ha. Torna a obrir la pantalla i prova-ho un altre cop.")
        }
        Copy-Item -LiteralPath $Path -Destination ($Path + '.malmes-' + (Get-Date).ToString('yyyyMMdd-HHmmss')) -Force -ErrorAction Stop
    }
    $Script:JsonNoLlegits.Remove($Path)
}

# LES BASES (informes-db.json, contactes-db.json): llegir-les O PARAR.
# Read-JsonFile torna $null tant si el fitxer no hi es com si no s'ha pogut
# llegir, i "Actualitzar base" ho prenia per "no hi ha base": en feia una de
# nova i hi perdia les correccions a ma SENSE CAP AVIS (l'usuari, octubre 2026:
# la base de la feina generada de zero, 170 correccions perdudes; el clone viu
# en una unitat de xarxa, on una lectura pot fallar un moment). Aqui: $null
# NOMES si el fitxer no existeix; si hi es i no es pot llegir (tres intents),
# LLANCA, i qui crida no escriu res.
function Read-JsonFileStrict([string]$Path) {
    if ([string]::IsNullOrWhiteSpace($Path)) { return $null }
    if (-not (Test-Path -LiteralPath $Path)) {
        # Amb la unitat de xarxa caiguda TAMPOC existeix: no es "encara no n'hi ha".
        $arrel = [System.IO.Path]::GetPathRoot($Path)
        if ($arrel -and -not (Test-Path -LiteralPath $arrel)) { throw ("No s'ha pogut accedir a " + $arrel + " (" + $Path + ')') }
        return $null
    }
    $err = ''
    for ($i = 0; $i -lt 3; $i++) {
        try {
            $raw = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 -ErrorAction Stop
            if ([string]::IsNullOrWhiteSpace($raw)) { $err = 'el fitxer es buit' }
            else { return ($raw | ConvertFrom-Json -ErrorAction Stop) }
        } catch { $err = [string]$_.Exception.Message }
        if ($i -lt 2) { Start-Sleep -Milliseconds 500 }
    }
    throw ("No s'ha pogut llegir " + $Path + ': ' + $err)
}

# Una COPIA abans de sobreescriure una base: <nom>_AAAAMMDD-HHMM.bak a la mateixa
# carpeta, i nomes les $Max mes recents (l'usuari). Torna la ruta de la copia o
# '' si no hi havia res a copiar.
function Backup-JsonFile([string]$Path, [int]$Max = 5) {
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) { return '' }
    $dir = Split-Path -Parent $Path
    $base = [System.IO.Path]::GetFileNameWithoutExtension($Path)
    $desti = Join-Path $dir ($base + '_' + (Get-Date).ToString('yyyyMMdd-HHmm') + '.bak')
    Copy-Item -LiteralPath $Path -Destination $desti -Force
    $copies = @(Get-ChildItem -LiteralPath $dir -Filter ($base + '_*.bak') -File -ErrorAction SilentlyContinue | Sort-Object Name -Descending)
    for ($i = $Max; $i -lt $copies.Count; $i++) { Remove-Item -LiteralPath $copies[$i].FullName -Force -ErrorAction SilentlyContinue }
    return [string]$desti
}

# Normalitza a text ISO una marca de temps que ve d'un JSON.
#
# PER QUE: el ConvertFrom-Json del Windows PowerShell 5.1 (produccio) deixa la
# marca com a CADENA, i el del pwsh 7 (la suite) la converteix a [datetime]. Un
# [datetime] passat a [string] surt en el format de la CULTURA de la maquina
# (p.ex. 07/28/2026), que despres ja no es pot tornar a parsejar en una cultura
# d/M/y: el segell del menu queia a '(mai)'. Amb el round-trip ('o') els dos
# motors donen el mateix text i qualsevol parsejador el sap llegir.
#
# Ho necessita tothom qui llegeix una data d'un estat (el segell del menu i
# l'estat de "Copiar informes"), per aixo viu aqui i no a cap d'ells. PURA.
function Read-JsonIso($val) {
    if ($null -eq $val) { return '' }
    if ($val -is [datetime]) { return $val.ToString('o') }
    return [string]$val
}

# Un mapa qualsevol (hashtable o PSCustomObject sortit del JSON) a hashtable, UN
# nivell. ConvertFrom-Json torna PSCustomObjects i qui llegeix vol hashtables
# (.ContainsKey, .Keys, indexar per GIA): sense aixo, la base de llicencies no es
# podia llegir i l'historial de recordatoris es perdia en silenci. Les claus
# surten SEMPRE en text, perque les d'un hashtable numeric no sobreviuen el pas
# per JSON. Abans n'hi havia tres copies (ConvertTo-Mapa, ConvertTo-Mapa i dues
# d'inline a la llicencia) amb diferencies que no volien dir res. PURA.
function ConvertTo-Mapa($o) {
    $h = @{}
    if ($null -eq $o) { return $h }
    if ($o -is [System.Collections.IDictionary]) {
        foreach ($k in @($o.Keys)) { $h[[string]$k] = $o[$k] }
        return $h
    }
    try {
        foreach ($p in @($o.PSObject.Properties)) { $h[[string]$p.Name] = $p.Value }
    } catch { }
    return $h
}

# Escriu un objecte com a JSON: UTF-8 SENSE BOM i de manera ATOMICA.
#
# -Depth es el mateix del ConvertTo-Json i cada crider hi posa el seu (les bases
# de dades en volen molta; un settings.json, poca). No te valor per defecte a
# posta: el de ConvertTo-Json es 2, que trunca en silenci qualsevol cosa una
# mica imbricada, i val mes haver-hi pensat.
#
# Crea la carpeta de desti si cal, que abans repetia cada _Save* pel seu compte.
# Sense $Depth, 5. Abans quedava a 0, i a PowerShell 5.1 ConvertTo-Json -Depth 0
# PETA ("el argumento (0) es menor que el intervalo minimo permitido de 1"): la
# Private key d'EmailJS no es podia desar (desembre 2026). A pwsh 7, el de les
# proves, -Depth 0 si que s'accepta: per aixo el guard mira la font.
function Write-JsonFile([string]$Path, $Object, [int]$Depth = 5) {
    if ($Depth -lt 1) { $Depth = 5 }
    Write-JsonText $Path ($Object | ConvertTo-Json -Depth $Depth)
}

# El mateix, pero amb el JSON JA SERIALITZAT. Hi ha dos llocs que el tenen fet
# molt abans d'escriure'l -l'editor de catalegs, que primer el valida tornant-lo
# a llegir, i l'exportacio d'activitats, que el mateix text va tambe a Drive- i
# passar-lo per ConvertTo-Json una segona vegada l'escaparia sencer dins d'una
# cadena. Aquesta es la funcio que fa la feina; Write-JsonFile nomes serialitza
# i delega, de manera que l'encoding i l'atomicitat son els mateixos per a tots.
function Write-JsonText([string]$Path, [string]$Json) {
    _JsonAbansDeDesar $Path
    $dir = Split-Path -Parent $Path
    if (-not [string]::IsNullOrWhiteSpace($dir) -and -not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }

    # ATOMIC: primer el temporal sencer, despres el moviment. Si el proces mor a
    # mig escriure, el que es fa malbe es el .tmp i el fitxer bo continua intacte.
    # El temporal va a LA MATEIXA CARPETA perque Move-Item entre volums no es
    # atomic (i %TEMP% sol ser en un altre volum que una unitat de xarxa).
    # Amb SALT DE LINIA final. Set-Content n'hi posava un i WriteAllText no, o
    # sigui que en migrar-ho tot aqui els fitxers el perdien i el git els marcava
    # amb "\ No newline at end of file" a cada diff. Un fitxer de text acaba amb
    # un salt de linia.
    # Amb el numero de proces: el programa i un automatic poden desar alhora.
    $tmp = $Path + '.' + $PID + '.tmp'
    try {
        [System.IO.File]::WriteAllText($tmp, ($Json + [Environment]::NewLine), (New-Object System.Text.UTF8Encoding($false)))
        Move-Item -LiteralPath $tmp -Destination $Path -Force -ErrorAction Stop
    } catch {
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
        throw
    }
}
