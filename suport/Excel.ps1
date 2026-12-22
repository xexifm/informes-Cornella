#requires -Version 5.1
<#
.SYNOPSIS
  Llegir la fulla "Estes" de l'Excel d'activitats. Una sola manera, per a tot.

.DESCRIPTION
  Hi havia SET funcions que feien exactament la mateixa seqüencia -obrir l'Excel
  per COM, buscar la fulla "Estes", llegir UsedRange.Value2, treure'n files i
  columnes i la capcalera, i tancar-ho tot- i nomes es diferenciaven en QUE en
  treien. Set copies de vint linies:

    Activitats.ps1        Initialize-ActivitatsCache
    Informes.ps1          _ReadExcelCampInfoPerGia
    ControlsPeriodics.ps1 _ReadControlsPeriodics
    SeguimentGia.ps1      la lectura de la base (nomes la meitat de lectura)
    rutes/Ruta.ps1        Read-ActivitatsForRoute
    rutes/Precintades.ps1 Read-PrecintadesFromExcel
    rutes/Coordenades.ps1 Read-CoordenadesFromExcel

  Aixo NO era nomes lletgesa: les copies s'havien anat separant, i les
  diferencies eren DEFECTES.

  1. LES TRES DE 'rutes' DEIXAVEN UN EXCEL.EXE ORFE. El seu finally feia
     '$wb.Close($false)' i '$excel.Quit()' SENSE try. Si el Close peta -i un
     llibre obert des d'una unitat de xarxa ho pot fer-, el Quit no s'executa
     mai: l'Excel es queda corrent, invisible, amb el fitxer agafat. Les copies
     de suport/ si que els emboliquen. Aqui cada pas del tancament va dins del
     seu propi try.

  2. LES MATEIXES TRES NO COMPROVAVEN EL $null. New-Object -ComObject pot tornar
     $null SENSE llancar (Excel no instal-lat, primera execucio pendent, COM
     trencat). Llavors la primera linia que hi toca peta amb un "metode sobre
     NULL" quaranta linies mes avall, que no diu res. Aqui es comprova de
     seguida i es llanca un missatge que si que ho diu.

  3. LA FULLA ES BUSCAVA DE DUES MANERES (_FindEstesSheet a Activitats.ps1 i
     _RutaFindEstesSheet a Ruta.ps1) i el missatge d'error de no trobar-la
     nomes deia els noms de les fulles a UNA de les set. Ara el diu sempre: si
     algu reanomena la pestanya, el missatge ja diu com es diu ara.

.NOTES
  NOMES DEFINEIX FUNCIONS. Es el que permet que el carreguin els DOS processos:
  rutes/Ruta.ps1 corre a part i no pot carregar UiComuns.ps1, que si que executa
  coses en carregar-se (AppUserModelID, icona). Mateix motiu i mateix patro que
  UiFinestra.ps1 i Json.ps1.
#>

# Normalitza un text per COMPARAR: sense diacritics, sense espais als extrems i
# en minuscules.
#
# Abans n'hi havia dues, una a cada proces: la d'Activitats.ps1 (45 usos) i la
# de Ruta.ps1 (6). Feien el mateix; l'unica diferencia real era ToLower() contra
# ToLowerInvariant() -el Normalize(FormC) que feia la segona es un no-op un cop
# tretes les marques-.
#
# ES QUEDA ToLowerInvariant. Un normalitzador que serveix per comparar NO POT
# dependre de l'idioma del Windows: amb la cultura turca, ToLower() de 'I' dona
# 'i' sense punt i la comparacio deixa de coincidir. Aqui es fan servir per
# trobar la fulla "Estes", les capcaleres de columna i les sigles de via del
# Cadastre: tot aixo ha de donar el mateix en qualsevol equip.
function _NormalitzaText($s) {
    if ($null -eq $s) { return '' }
    $t = ([string]$s).Normalize([System.Text.NormalizationForm]::FormD)
    return (($t -replace '\p{Mn}', '').Trim().ToLowerInvariant())
}

# La fila 1 de la matriu com a array 0-BASED de noms de columna, ja retallats.
#
# El bucle estava copiat a quatre llocs. Es consumeix TAL QUAL, SENSE @():
# el 'return ,[string[]]' hi es a posta perque un Excel d'UNA sola columna no
# torni una cadena pelada -llavors $headers[0] donaria el primer CARACTER, no la
# capcalera-. Hi ha prova d'aquest cas.
function _HeadersDeFila1($data, [int]$cols) {
    if ($null -eq $data -or $cols -lt 1) { return ,([string[]]@()) }
    $out = New-Object 'string[]' $cols
    for ($c = 1; $c -le $cols; $c++) {
        $v = $data[1, $c]
        $out[$c - 1] = if ($null -eq $v) { '' } else { ([string]$v).Trim() }
    }
    return ,$out
}

# EL NOM d'una fulla entre els d'un llibre: l'index (0-based) o -1. Es compara
# normalitzat ("Estes" = "Estès"). PURA.
function _IndexFulla([string[]]$noms, [string]$fulla = 'estes') {
    $cerca = _NormalitzaText $fulla
    for ($i = 0; $i -lt @($noms).Count; $i++) { if ((_NormalitzaText $noms[$i]) -eq $cerca) { return $i } }
    return -1
}

# La fulla "Estes" d'un llibre ja obert, o $null. Torna tambe els noms de totes
# les fulles, que es el que fa util el missatge quan no la troba.
function _TrobaFullaEstesa($wb, [string]$fulla = 'estes') {
    $fulles = @($wb.Sheets)
    $i = _IndexFulla ([string[]]@($fulles | ForEach-Object { [string]$_.Name })) $fulla
    $noms = @($fulles | ForEach-Object { [string]$_.Name })
    if ($i -ge 0) { return @{ Sheet = $fulles[$i]; Noms = $noms } }
    return @{ Sheet = $null; Noms = $noms }
}

# ----------------------------------------------------------------------------
# OBRIR I TANCAR L'EXCEL, en UN sol lloc (hi ha guard). $fes rep el llibre
# obert. Nomes lectura, tret de -Escriure (i llavors es desa si $fes acaba be:
# un llibre a mig escriure no es desa mai).
# ----------------------------------------------------------------------------
function _AmbLlibreExcel($excelFile, [scriptblock]$fes, [switch]$Escriure) {
    $excel = $null
    try { $excel = New-Object -ComObject Excel.Application } catch { $excel = $null }
    if ($null -eq $excel) {
        throw "No s'ha pogut iniciar Microsoft Excel. Comprova que estigui instal-lat i que l'hagis obert almenys un cop."
    }
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $wb = $null
    try {
        $wb = $excel.Workbooks.Open($excelFile.FullName, 0, (-not $Escriure))   # ReadOnly, tret de -Escriure
        $resultat = & $fes $wb
        if ($Escriure) { $wb.Save() }
        return $resultat
    } finally {
        # CADA PAS DINS DEL SEU try. Si el Close peta i s'endu el Quit, l'Excel
        # es queda corrent invisible amb el fitxer agafat: es el defecte que
        # tenien les tres copies de rutes/.
        if ($null -ne $wb)    { try { $wb.Close($false) } catch { } }
        # I SURT DE DEBO (Close-AppOffice, OfficeProces.ps1): abans l'EXCEL.EXE
        # es quedava mig tancat, amagat, fins que es tancava el programa, i
        # penjava l'explorador en obrir un document.
        $wb = $null
        if ($null -ne $excel) { [void](Close-AppOffice $excel 'Excel') }
    }
}

# Una matriu de cel·les tal com la dona UsedRange.Value2: una 2D 1-based, o
# $null si la fulla es buida. Una fulla d'UNA sola cel·la dona el valor PELAT
# (no una matriu): es posa en una 1x1, que es el que esperen tots els cossos.
function _MatriuDeValue2($v) {
    if ($null -eq $v) { return $null }
    if ($v -is [array] -and $v.Rank -eq 2) { return ,$v }
    $m = [Array]::CreateInstance([object], [int[]]@(1, 1), [int[]]@(1, 1))
    $m.SetValue($v, 1, 1)
    return ,$m
}

# ----------------------------------------------------------------------------
# LA COPIA DE L'EXCEL (desembre 2026)
# ----------------------------------------------------------------------------
# L'usuari: "hi ha moltes eines [...] que cada vegada que s'obren tarden molt en
# carregar". El que costa es OBRIR L'EXCEL (arrencar-lo, obrir un .xls de 4.000
# files x 130 columnes des de la xarxa i portar-ne les cel·les per COM): uns
# quants segons cada vegada, i ho feien totes les eines.
#
# Ara el llibre es llegeix de l'Excel UN SOL COP per fitxer: TOTES les fulles,
# tal com les dona UsedRange.Value2 (cap transformacio: els mateixos numeros,
# textos i buits que veuen els cossos), i es desa a la memoria cau
# (MemoriaCau.ps1) amb l'EMPREMTA del fitxer. Mentre l'Excel no canvia, totes
# les eines llegeixen la copia (mesurat: 0,16 s per 4.200 x 135) i l'Excel no
# s'obre. La fa la baixada diaria del GIA (ExportaDades -Activitats, en un
# proces a part): el primer que obre una eina ja la troba feta.
#
# EL FORMAT es binari i comprimit, escrit en C#: un JSON de mig milio de
# cel·les es llegeix molt a poc a poc al PowerShell 5.1, i un bucle de
# PowerShell per cel·la tambe (segons). Guarda els tipus que dona Value2
# (null, text, double, bool, i l'Int32 dels errors de cel·la), o sigui que la
# matriu que en surt es IDENTICA a la de l'Excel. Si el fitxer no es pot
# llegir (malmes, d'una altra versio, d'un altre Excel), es llegeix l'Excel.
$Script:CopiaExcelCs = @'
using System; using System.IO; using System.IO.Compression; using System.Text;
namespace CornellaApp {
public static class CopiaExcel {
  const int Versio = 1;
  public static void Desa(string path, string clau, string[] noms, object[] fulles) {
    string tmp = path + ".tmp";
    using (var fs = File.Create(tmp))
    using (var gz = new GZipStream(fs, CompressionLevel.Fastest))
    using (var w = new BinaryWriter(gz, Encoding.UTF8)) {
      w.Write(Versio); w.Write(clau); w.Write(noms.Length);
      for (int i = 0; i < noms.Length; i++) {
        w.Write(noms[i] ?? "");
        Array a = fulles[i] as Array;
        if (a == null || a.Rank != 2) { w.Write(0); w.Write(0); continue; }
        int r = a.GetLength(0), c = a.GetLength(1), lr = a.GetLowerBound(0), lc = a.GetLowerBound(1);
        w.Write(r); w.Write(c);
        for (int y = 0; y < r; y++) for (int x = 0; x < c; x++) {
          object v = a.GetValue(lr + y, lc + x);
          if (v == null) w.Write((byte)0);
          else if (v is string) { w.Write((byte)1); w.Write((string)v); }
          else if (v is double) { w.Write((byte)2); w.Write((double)v); }
          else if (v is bool) { w.Write((byte)3); w.Write((bool)v); }
          else if (v is int) { w.Write((byte)4); w.Write((int)v); }
          else { w.Write((byte)1); w.Write(Convert.ToString(v, System.Globalization.CultureInfo.InvariantCulture)); }
        }
      }
    }
    if (File.Exists(path)) File.Delete(path);
    File.Move(tmp, path);
  }
  // La clau (l'empremta de l'Excel) amb que es va desar, o null.
  public static string Clau(string path) {
    using (var fs = File.OpenRead(path))
    using (var gz = new GZipStream(fs, CompressionMode.Decompress))
    using (var r = new BinaryReader(gz, Encoding.UTF8)) { return r.ReadInt32() == Versio ? r.ReadString() : null; }
  }
  // null si no es d'aquesta versio o d'aquesta clau.
  public static object[] Llegeix(string path, string clau) {
    using (var fs = File.OpenRead(path))
    using (var gz = new GZipStream(fs, CompressionMode.Decompress))
    using (var r = new BinaryReader(gz, Encoding.UTF8)) {
      if (r.ReadInt32() != Versio) return null;
      if (r.ReadString() != clau) return null;
      int n = r.ReadInt32(); var noms = new string[n]; var fulles = new object[n];
      for (int i = 0; i < n; i++) {
        noms[i] = r.ReadString(); int rr = r.ReadInt32(), cc = r.ReadInt32();
        if (rr == 0 || cc == 0) { fulles[i] = null; continue; }
        Array a = Array.CreateInstance(typeof(object), new int[] { rr, cc }, new int[] { 1, 1 });
        for (int y = 1; y <= rr; y++) for (int x = 1; x <= cc; x++) {
          object v = null;
          switch (r.ReadByte()) {
            case 1: v = r.ReadString(); break;
            case 2: v = r.ReadDouble(); break;
            case 3: v = r.ReadBoolean(); break;
            case 4: v = r.ReadInt32(); break;
          }
          if (v != null) a.SetValue(v, y, x);
        }
        fulles[i] = a;
      }
      return new object[] { noms, fulles };
    }
  }
}}
'@

# El tipus de C#, compilat el primer cop que es fa servir en aquest proces.
# $false si no es pot (llavors tot va com abans: Excel cada vegada).
function _CopiaExcelTipus {
    if ($null -ne ('CornellaApp.CopiaExcel' -as [type])) { return $true }
    try { Add-Type -TypeDefinition $Script:CopiaExcelCs -Language CSharp -ErrorAction Stop; return $true } catch { return $false }
}

# El fitxer de la copia d'un Excel: un per TIPUS d'Excel (el nom sense la data:
# ExportacioActivitats_20261209.xls -> llibre-exportacioactivitats.bin), aixi
# l'Excel d'un dia nou trepitja el del dia d'abans i no se n'acumulen.
function _CopiaExcelFitxer($excelFile) {
    $base = [System.IO.Path]::GetFileNameWithoutExtension([string]$excelFile.FullName)
    $tipus = ([regex]::Replace($base, '[^A-Za-z]', '')).ToLowerInvariant()
    if ($tipus -eq '') { $tipus = 'excel' }
    return (_MemoriaCauFitxer ('llibre-' + $tipus + '.bin'))
}

# EL LLIBRE: @{ Noms = [string[]]; Fulles = [object[]] (una matriu per fulla,
# o $null si es buida) }. De la copia si es d'aquest mateix fitxer; si no, de
# l'Excel (totes les fulles) i es desa la copia per a la propera. Llanca si
# l'Excel no s'obre (com abans).
function Get-LlibreExcel($excelFile) {
    $clau = Get-EmpremtaExcel $excelFile
    $path = if ($clau -ne '') { _CopiaExcelFitxer $excelFile } else { '' }
    $tipus = ($path -ne '') -and (_CopiaExcelTipus)
    if ($tipus -and (Test-Path -LiteralPath $path)) {
        try {
            $o = [CornellaApp.CopiaExcel]::Llegeix($path, $clau)
            if ($null -ne $o) { return @{ Noms = [string[]]$o[0]; Fulles = [object[]]$o[1] } }
        } catch { }
    }
    $llibre = Read-LlibreExcelDirecte $excelFile
    if ($tipus) {
        try {
            $dir = Split-Path -Parent $path
            if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
            [CornellaApp.CopiaExcel]::Desa($path, $clau, [string[]]$llibre.Noms, [object[]]$llibre.Fulles)
        } catch { }
    }
    return $llibre
}

# El llibre, SEMPRE de l'Excel i sense desar-ne la copia: per a una base VELLA
# (la copia es una per tipus i trepitjaria la d'avui, que fan servir les eines).
function Read-LlibreExcelDirecte($excelFile) {
    return (_AmbLlibreExcel $excelFile {
        param($wb)
        $noms = New-Object System.Collections.Generic.List[string]
        $fulles = New-Object System.Collections.Generic.List[object]
        foreach ($s in @($wb.Sheets)) {
            $noms.Add([string]$s.Name)
            # Una fulla de grafic no te UsedRange: buida, i les altres segueixen.
            $m = $null
            try { $m = _MatriuDeValue2 $s.UsedRange.Value2 } catch { $m = $null }
            $fulles.Add($m)
        }
        return @{ Noms = $noms.ToArray(); Fulles = $fulles.ToArray() }
    })
}

# Una fulla de l'ULTIMA COPIA que hi hagi d'un Excel de la base, sigui del dia que
# sigui i sense obrir mai l'Excel, o $null. Per a qui nomes en vol els noms
# (PublicacioFiltre.ps1); una eina ha de fer servir Read-FullaEstesa.
function Get-UltimaCopiaFulla([string]$tipus, [string]$fulla) {
    $dir = Split-Path -Parent (_MemoriaCauFitxer 'x.bin')
    $f = @(Get-ChildItem -LiteralPath $dir -Filter ('llibre-*' + $tipus + '.bin') -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending)
    if ($f.Count -eq 0 -or -not (_CopiaExcelTipus)) { return $null }
    $o = [CornellaApp.CopiaExcel]::Llegeix($f[0].FullName, [CornellaApp.CopiaExcel]::Clau($f[0].FullName))
    if ($null -eq $o) { return $null }
    $m = Get-FullaLlibre @{ Noms = [string[]]$o[0]; Fulles = [object[]]$o[1] } $fulla
    return ,$m
}

# La matriu d'una fulla del llibre (pel nom, normalitzat), o $null. PURA.
function Get-FullaLlibre($llibre, [string]$fulla) {
    if ($null -eq $llibre) { return $null }
    $i = _IndexFulla ([string[]]@($llibre.Noms)) $fulla
    if ($i -lt 0) { return $null }
    $m = $llibre.Fulles[$i]
    if ($null -eq $m) { return $null }
    return ,$m
}

# El context que reben els cossos, a partir d'una matriu. $cel es el lector
# de cel·la (vegeu mes avall). PURA.
function _ContextFulla($data, $sheet, $noms, $llibre) {
    $rows = 0; $cols = 0
    if ($null -ne $data) { $rows = $data.GetLength(0); $cols = $data.GetLength(1) }
    # Cel: llegeix UNA cel·la ja retallada, o '' si la fila/columna no hi
    # es. Aquest bloc estava copiat als CINC cossos -Activitats,
    # ControlsPeriodics, Ruta, Precintades i Coordenades-, identic fins a
    # l'espaiat: es va unificar la carcassa i es va deixar el helper a dins
    # de cada cos. Ara ve amb el context.
    #
    # EL .GetNewClosure() ES OBLIGATORI, i esta MESURAT: sense ell, el bloc
    # resol $data i $cols quan es crida, i els cossos es declaren els SEUS
    # ($data = $x.Data). Amb un cos que faci aixo -i en fan tots- el lector
    # acabaria indexant la variable del cos: a la prova, treure la closure
    # fa que '$get 2 1' torni 'O' en lloc del valor de la cel·la.
    #
    # Compte que aixo va AL REVES que els blocs -Desa/-Restaurar de
    # Show-EditorAssumpteCos, que NO en porten: alla el bloc s'escriu al
    # crider i s'executa a la funcio compartida (i per tant ja veu els
    # locals de qui el va escriure); aqui s'escriu a la funcio compartida i
    # s'executa al crider. La direccio decideix la resposta, i per aixo cada
    # cas te la seva prova.
    $cel = {
        param($r, $c)
        if ($c -lt 1 -or $c -gt $cols) { return '' }
        $v = $data[$r, $c]
        if ($null -eq $v) { return '' }
        return ([string]$v).Trim()
    }.GetNewClosure()
    return @{
        Data    = $data
        Rows    = $rows
        Cols    = $cols
        Headers = (_HeadersDeFila1 $data $cols)
        Cel     = $cel
        Sheet   = $sheet
        Noms    = @($noms)
        Llibre  = $llibre
    }
}

# LA SEQÜENCIA COMPARTIDA: agafa el llibre (de la COPIA si l'Excel no ha
# canviat; si no, l'obre en NOMES LECTURA, en llegeix totes les fulles i el
# tanca passi el que passi: Get-LlibreExcel), busca la fulla "Estes" i li
# passa la matriu al cos.
#
# El cos arriba com a SCRIPTBLOCK i rep un context:
#
#   @{ Data; Rows; Cols; Headers; Cel; Sheet; Noms; Llibre }
#
# Sheet (la fulla per COM) nomes hi es amb -Desa; per llegir una ALTRA fulla
# del mateix llibre, Get-FullaLlibre $x.Llibre 'nom' (com Get-AforamentsLlibre).
#
# Es el mateix patro que Write-InformeDocx (MotorInforme.ps1), i com alla el
# scriptblock va SENSE .GetNewClosure(): ha de veure els locals del cridador en
# temps d'execucio, i una closure en copiaria els valors del moment de crear-la.
#
# QUE DECIDEIX AQUESTA FUNCIO i que no:
#   - Si l'Excel no arrenca o la fulla no hi es, LLANCA. Els criders que volen
#     un @{ Ok=$false; Error=... } en lloc d'una excepcio s'ho emboliquen amb un
#     try/catch, que es una linia i deixa el missatge a mans de qui el mostra.
#   - Un Excel BUIT (Value2 = $null) NO es un error: el cos es crida igualment
#     amb Data=$null, Rows=0, Cols=0 i Headers buit. Cada eina en torna una cosa
#     diferent (un mapa buit, una llista buida, un objecte amb comptadors) i
#     aquesta funcio no en pot decidir cap.
#
# COM ES CONSUMEIX QUAN EL COS TORNA UNA LLISTA. El crider ASSIGNA primer i
# despres torna amb COMA:
#
#     function Read-XFromExcel($f) {
#         $out = Read-FullaEstesa $f { param($x) ...; return ,@($registres) }
#         return ,@($out)
#     }
#
# NO 'return (Read-FullaEstesa ...)' directament. Aixo es MESURAT, no deduit:
# aixi hi ha DOS 'return' seguits, el pipeline desenrotlla una capa a cada un, i
# una llista d'UN SOL registre arriba al crider com l'objecte PELAT (sortia un
# PSCustomObject alla on toca un Object[]). Amb l'assignacio pel mig no passa,
# perque assignar NO desenrotlla. Els tres criders de rutes/ ho fan aixi.
#
# Aqui dins NO hi ha cap coma al 'return $resultat', i tambe esta comprovat:
# amb la forma d'us de dalt, posar-n'hi una no canvia res (0, 1, 2 i 5
# registres donen el mateix), i una coma que no fa res nomes despista.
#
# -Desa: obre el llibre per ESCRIURE (el cos hi escriu amb $x.Sheet) i el desa
# en acabar. Nomes si el cos acaba be: un llibre a mig escriure no es desa mai.
# El fa servir l'"Excel per importar" de Coordenades, que escriu sobre una COPIA
# de la base (mai sobre l'original). Es aqui i no en una funcio a part perque
# obrir i tancar l'Excel es fa en UN sol lloc (hi ha guard).
#
# -Fulla: una altra fulla que no sigui "Estes" (l'Excel d'ESTABLIMENTS porta la
# fulla "Establiments"). Es compara normalitzada, com "Estes".
function Read-FullaEstesa($excelFile, [scriptblock]$cos, [switch]$Desa, [string]$Fulla = '') {
    $nomFulla = if ($Fulla -ne '') { $Fulla } else { 'Est' + [char]0x00E8 + 's' }
    # -Desa escriu a l'Excel de debo: res de copia.
    if ($Desa) {
        return (_AmbLlibreExcel $excelFile {
            param($wb)
            $trobada = _TrobaFullaEstesa $wb $nomFulla
            $sh = $trobada.Sheet
            if ($null -eq $sh) {
                throw ("No s'ha trobat la fulla '" + $nomFulla + "' al fitxer Excel. Fulles disponibles: " + (@($trobada.Noms) -join ', '))
            }
            $resultat = & $cos (_ContextFulla (_MatriuDeValue2 $sh.UsedRange.Value2) $sh $trobada.Noms $null)
            return $resultat
        } -Escriure)
    }
    # La lectura, de la copia (o de l'Excel, el primer cop). El cos s'executa
    # amb l'Excel JA TANCAT: un cos que peta no pot deixar cap EXCEL.EXE.
    $llibre = Get-LlibreExcel $excelFile
    $i = _IndexFulla ([string[]]@($llibre.Noms)) $nomFulla
    if ($i -lt 0) {
        throw ("No s'ha trobat la fulla '" + $nomFulla + "' al fitxer Excel. Fulles disponibles: " + (@($llibre.Noms) -join ', '))
    }
    $resultat = & $cos (_ContextFulla $llibre.Fulles[$i] $null $llibre.Noms $llibre)
    return $resultat
}

# ----------------------------------------------------------------------------
# Els "Camp Info" de l'Excel d'activitats (parelles Nom/Valor). El fan servir
# "Inf → GIA Comprovar" i "Seguiment"; vivia a Informes.ps1 i una eina depenia de
# l'altra per una cosa que no es de cap de les dues.
# ----------------------------------------------------------------------------
# PURA i testejable. A partir de la fila de capcaleres (array 0-based de textos),
# localitza els parells de columnes "Camp Info N - Nom" / "Camp Info N - Valor"
# i retorna una llista de @{ NomCol; ValorCol } (indexs 1-based, com Excel).
function _FindCampInfoPairs($headers) {
    $h = @($headers)
    $pairs = @()
    for ($i = 0; $i -lt $h.Count; $i++) {
        $n = _NormalitzaText $h[$i]
        if ($n -match '^camp info\s+(\d+)\s*-\s*nom$') {
            $num = $Matches[1]
            $target = _NormalitzaText ("camp info $num - valor")
            $valorCol = 0
            for ($j = 0; $j -lt $h.Count; $j++) {
                if ((_NormalitzaText $h[$j]) -eq $target) { $valorCol = $j + 1; break }
            }
            if ($valorCol -gt 0) { $pairs += @{ NomCol = ($i + 1); ValorCol = $valorCol } }
        }
    }
    return ,@($pairs)
}

# ----------------------------------------------------------------------------
# PRECINTADA? Vivia a rutes/Precintades.ps1; ara la fan servir tambe el
# "Planol activitats" i qui la necessiti, i aquest es el fitxer de l'Excel
# d'activitats que carreguen tots dos processos.
# ----------------------------------------------------------------------------
# Nom EXACTE (normalitzat) del camp lliure que marca una activitat precintada.
$Script:PrecCampNom = 'precinte activitat?'

# Cert si un camp lliure (Nom/Valor) indica una activitat PRECINTADA: el Nom es
# "PRECINTE ACTIVITAT?" i el Valor comenca per "SI" (com a paraula: "SI",
# "SI, ...", "SI ..."; NO "SITUACIO..."). Insensible a accents i majuscules.
function Test-IsPrecintada([string]$nom, [string]$valor) {
    if ((_NormalitzaText $nom) -ne $Script:PrecCampNom) { return $false }
    $v = _NormalitzaText $valor
    if ($v -eq '') { return $false }
    return [bool]($v -match '^si\b')
}

# L'ID Activitat d'una cel.la, com a text: un numero de l'Excel (101.0) -> '101',
# sense decimals, com a Ruta. PURA. La fan servir Coordenades (lectura de la
# base i l'Excel per importar, que ha de casar el repas amb la base pel mateix
# ID) i el Planol activitats.
function Get-IdDeCella($cell) {
    if ($null -eq $cell) { return '' }
    if ($cell -is [double]) {
        if ([math]::Floor($cell) -eq $cell) { return [string][long]$cell }
        return [string]$cell
    }
    return ([string]$cell).Trim()
}

# L'AFORAMENT de cada activitat: @{ 'ID' = 'aforament' }. Es a la fulla
# "Recreatives" del MATEIX llibre (a Estes no hi es); $llibre es el que porta
# el context de Read-FullaEstesa ($x.Llibre). Columnes pel nom ('ID Activitat'
# i la que comenca per 'Aforament'). Si la fulla o la columna no hi son, torna
# buit (i tot va com abans). No llanca mai.
function Get-AforamentsLlibre($llibre) {
    $out = @{}
    try {
        $d = Get-FullaLlibre $llibre 'recreatives'
        if ($null -eq $d) { return $out }
        $nr = $d.GetLength(0); $nc = $d.GetLength(1)
        $cId = 0; $cAf = 0
        for ($c = 1; $c -le $nc; $c++) {
            $h = _NormalitzaText ([string]$d[1, $c])
            if ($cId -eq 0 -and $h -eq 'id activitat') { $cId = $c }
            if ($cAf -eq 0 -and $h.StartsWith('aforament')) { $cAf = $c }
        }
        if ($cId -eq 0 -or $cAf -eq 0) { return $out }
        for ($r = 2; $r -le $nr; $r++) {
            $id = Get-IdDeCella $d[$r, $cId]
            if ($id -eq '') { continue }
            $v = $d[$r, $cAf]
            $out[$id] = if ($null -eq $v) { '' } else { ([string]$v).Trim() }
        }
    } catch { }
    return $out
}

# LA DATA d'una cel.la de data, com a [datetime] (o $null). L'Excel
# ExportacioActivitats_*.xls (octubre 2026) porta les dates com a TEXT
# "2025-07-25 00:00:00.0", no com a data d'Excel: un lector que nomes entengui
# el numero o el dd/MM/aaaa no en veu cap. Accepta el numero (data d'Excel),
# un [datetime], l'ISO (aaaa-mm-dd, amb hora o sense) i dd/mm/aaaa. PURA.
function _DataDeCella($v) {
    if ($null -eq $v) { return $null }
    if ($v -is [datetime]) { return ([datetime]$v).Date }
    if ($v -is [double]) { try { return [datetime]::FromOADate([double]$v).Date } catch { return $null } }
    $s = ([string]$v).Trim()
    $d = [datetime]::MinValue
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    if ($s -match '^(\d{4})-(\d{1,2})-(\d{1,2})(?!\d)') {
        $t = ('{0:D4}-{1:D2}-{2:D2}' -f [int]$Matches[1], [int]$Matches[2], [int]$Matches[3])
        if ([datetime]::TryParseExact($t, 'yyyy-MM-dd', $inv, [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
        return $null
    }
    if ($s -match '^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})(?!\d)') {
        $t = ('{0:D2}/{1:D2}/{2:D4}' -f [int]$Matches[1], [int]$Matches[2], [int]$Matches[3])
        if ([datetime]::TryParseExact($t, 'dd/MM/yyyy', $inv, [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
    }
    return $null
}

# ----------------------------------------------------------------------------
# QUIN FITXER ES LA BASE: els noms de l'Excel d'activitats i d'establiments
# ----------------------------------------------------------------------------
# L'usuari (octubre 2026): "a partir d'ara, els arxius que s'han de llegir com a
# base de dades d'activitats i d'establiments es diran
# ExportacioEstabliments_20261014.xls / ExportacioActivitats_20261014.xls". Fins
# llavors eren 'AAAA-MM-DD ACTIVITATS.xls' (i '..._ESTABLIMENTS.xls'), i la
# carpeta encara en pot tenir d'aquells: s'accepten tots dos noms i mana la data.
# Abans hi havia DUES cerques (Activitats.ps1 i rutes/Ruta.ps1, una per proces)
# i ja no acceptaven el mateix: la de rutes admetia '_' entre la data i el nom i
# la de suport no. Ara son aqui, que carreguen els dos processos.
#
# El tipus: 'ACTIVITATS' o 'ESTABLIMENTS'.
$Script:ExcelBaseNoms = @{ ACTIVITATS = 'Activitats'; ESTABLIMENTS = 'Establiments' }

# La data que porta el NOM d'un fitxer de la base, o $null si no ho es. Nom nou
# 'Exportacio<Tipus>_AAAAMMDD.xls(x)' (amb o sense accent, i amb el ' (1)' que
# hi posa el navegador si es baixa dues vegades) o l'antic 'AAAA-MM-DD TIPUS'.
# PURA.
function _ExcelBaseDataDelNom([string]$nom, [string]$tipus = 'ACTIVITATS') {
    $t = [string]$Script:ExcelBaseNoms[$tipus.ToUpperInvariant()]
    if (-not $t) { return $null }
    $d = [datetime]::MinValue
    $nou = '(?i)^Exportaci[o' + [char]0x00F3 + ']' + $t + '_(\d{8})(\s*\(\d+\))?\.(xls|xlsx)$'
    if ($nom -match $nou -and [datetime]::TryParseExact($Matches[1], 'yyyyMMdd', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
    $vell = '(?i)^(\d{4}-\d{2}-\d{2})[\s_]+' + $t + '\.(xls|xlsx)$'
    if ($nom -match $vell -and [datetime]::TryParseExact($Matches[1], 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
    return $null
}

# La data (AAAA-MM-DD) que porta un text que diu de quin Excel surt una cosa
# (el 'Source' d'activitats.json, el 'Font' de precintades.json): '' si no en
# porta. Amb tots dos noms. PURA.
function _ExcelBaseDataDeText([string]$text) {
    $d = [datetime]::MinValue
    if ([string]$text -match '(?i)Exportaci\S*?_(\d{8})' -and [datetime]::TryParseExact($Matches[1], 'yyyyMMdd', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return $d.ToString('yyyy-MM-dd') }
    if ([string]$text -match '(\d{4}-\d{2}-\d{2})') { return $Matches[1] }
    return ''
}

# El mes recent d'una carpeta: @{ File; Date } o $null. A la mateixa data, el
# que s'ha desat mes tard (un ' (1)' baixat despres).
function Find-LatestBaseExcelIn($dir, [string]$tipus = 'ACTIVITATS') {
    if ([string]::IsNullOrWhiteSpace($dir) -or -not (Test-Path -LiteralPath $dir)) { return $null }
    $cands = @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue | ForEach-Object {
        if ($_.Name.StartsWith('~$')) { return }
        $dt = _ExcelBaseDataDelNom $_.Name $tipus
        if ($null -ne $dt) { [pscustomobject]@{ File = $_; Date = $dt } }
    } | Sort-Object -Property @{ Expression = { $_.Date }; Descending = $true }, @{ Expression = { $_.File.LastWriteTime }; Descending = $true })
    if ($cands.Count -eq 0) { return $null }
    return $cands[0]
}

# LA BASE DE FA UN TEMPS: la mes nova que no passi de $objectiu; si totes son
# mes noves, la mes vella anterior a $abansDe. @{ File; Date } o $null.
function Find-BaseExcelDeData($dirs, [datetime]$objectiu, [datetime]$abansDe, [string]$tipus = 'ACTIVITATS') {
    $c = @(foreach ($d in @($dirs)) {
        if ([string]::IsNullOrWhiteSpace($d) -or -not (Test-Path -LiteralPath $d)) { continue }
        foreach ($f in @(Get-ChildItem -LiteralPath $d -File -ErrorAction SilentlyContinue)) {
            if ($f.Name.StartsWith('~$')) { continue }
            $dt = _ExcelBaseDataDelNom $f.Name $tipus
            if ($null -ne $dt -and $dt -lt $abansDe.Date) { [pscustomobject]@{ File = $f; Date = $dt } }
        }
    })
    $c = @($c | Sort-Object Date)
    if ($c.Count -eq 0) { return $null }
    $be = @($c | Where-Object { $_.Date -le $objectiu.Date })
    if ($be.Count -gt 0) { return $be[-1] }
    return $c[0]
}

# EL MES RECENT DE DIVERSES CARPETES, en ordre: la primera es la de la xarxa
# ($ActivitatsDir) i la segona la local del programa ($LocalActivitatsDir).
# Fins al desembre de 2026 manava la primera si hi havia res, i la local era
# nomes el respatller de fora de la feina. Pero ara el programa BAIXA SOL l'Excel
# del GIA a la local (GiaBaixada.ps1, l'usuari: "que es descarregui a una
# carpeta de local del programa i es llegeixi des d'alla"): si la xarxa en te
# un de fa una setmana, el d'avui de la local ha de guanyar. Ara mana la DATA;
# a la mateixa data, la primera carpeta. Source:
#   'primary'   es de la primera carpeta
#   'local'     es d'una altra, mes nou que el de la primera (no es cap avis)
#   'fallback'  la primera no en te cap (o no s'hi arriba): el respatller de
#               sempre, amb el seu avis
# Abans hi havia aquesta logica DUES vegades (Activitats.ps1 i rutes/Ruta.ps1).
function Find-LatestBaseExcel($dirs, [string]$tipus = 'ACTIVITATS') {
    $millor = $null; $idx = -1; $primer = $false; $i = 0
    foreach ($d in @($dirs)) {
        $r = Find-LatestBaseExcelIn $d $tipus
        if ($null -ne $r) {
            if ($i -eq 0) { $primer = $true }
            if ($null -eq $millor -or $r.Date -gt $millor.Date) { $millor = $r; $idx = $i }
        }
        $i++
    }
    if ($null -eq $millor) { return $null }
    $font = if ($idx -eq 0) { 'primary' } elseif ($primer) { 'local' } else { 'fallback' }
    Add-Member -InputObject $millor -NotePropertyName Source -NotePropertyValue $font -Force
    return $millor
}

# Com es diu el fitxer que es busca, per als missatges ("no s'ha trobat..."). PURA.
function _ExcelBaseNomText([string]$tipus = 'ACTIVITATS') {
    $t = [string]$Script:ExcelBaseNoms[$tipus.ToUpperInvariant()]
    return ("'Exportacio" + $t + "_AAAAMMDD.xls' (o l'antic 'AAAA-MM-DD " + $tipus.ToUpperInvariant() + ".xls')")
}

# ----------------------------------------------------------------------------
# LES COLUMNES PER TERMES I LES DE CONTACTE (octubre 2026)
# ----------------------------------------------------------------------------
# La columna (1-based) de la capcalera que conte TOTS els termes de $amb i CAP
# dels de $sense (normalitzat: minuscules, sense accents). 0 si no n'hi ha. Abans
# vivia nomes a Activitats.ps1 (_FindColIndex, que ara hi delega) i el proces de
# rutes no la podia fer servir; el Planol activitats necessita les mateixes
# columnes de contacte (l'usuari: "a la fitxa vull el nom de la rao social, el
# del representant legal i els mobils, i des del mobil poder trucar"). PURA.
function _ColumnaAmbTermes($headers, [string[]]$amb, [string[]]$sense) {
    $arr = @($headers)
    for ($i = 0; $i -lt $arr.Count; $i++) {
        $h = _NormalitzaText ([string]$arr[$i])
        if ([string]::IsNullOrWhiteSpace($h)) { continue }
        $ok = $true
        foreach ($m in @($amb)) { if (-not $h.Contains((_NormalitzaText $m))) { $ok = $false; break } }
        if ($ok -and $null -ne $sense) { foreach ($m in @($sense)) { if ($h.Contains((_NormalitzaText $m))) { $ok = $false; break } } }
        if ($ok) { return $i + 1 }
    }
    return 0
}

# Cerca la columna (index 1-based) que te EXACTAMENT aquest nom de capcalera
# (comparacio insensible a accents/majuscules/espais). 0 si no la troba.
# $headers es un array 0-based de cadenes (l'index i correspon a la columna i+1).
#
# Buscar per NOM en lloc de per index es el que fa que els programes no es
# trenquin quan el GIA afegeix una columna al mig. Viu aqui perque la fan
# servir els dos processos (vivia a rutes/Ruta.ps1).
#
# Si no hi ha cap coincidencia EXACTA, es torna a buscar comparant nomes les
# lletres i els numeros: l'Excel d'ESTABLIMENTS escriu 'Emp._Numero_' i
# 'Emp. N<o> Local' (amb el signe d'ordinal), que normalitzats no son
# 'emp. numero' ni 'emp. n local'. Primer l'exacta, perque una capcalera que
# coincideix tal qual ha de guanyar sempre.
function Find-HeaderColumn($headers, [string]$name) {
    $target = _NormalitzaText $name
    $arr = @($headers)
    for ($i = 0; $i -lt $arr.Count; $i++) {
        if ((_NormalitzaText $arr[$i]) -eq $target) { return $i + 1 }
    }
    $solt = $target -replace '[^a-z0-9]', ''
    if ($solt -eq '') { return 0 }
    for ($i = 0; $i -lt $arr.Count; $i++) {
        if (((_NormalitzaText $arr[$i]) -replace '[^a-z0-9]', '') -eq $solt) { return $i + 1 }
    }
    return 0
}

# EL NOM EXACTE MANA; els termes, nomes si no hi es. Buscar "la primera que
# conte..." depen de l'ORDRE de les columnes: a la fulla hi ha 'Data control
# inicial/funcionament/verificaci...' i 'Data control inicial/verificacio', i
# segons l'eina se'n llegia una o l'altra (l'usuari, desembre 2026: "res ha
# d'agafar posicio de columnes, sino per nom de capcalera"). PURA.
function _ColumnaPelNom($headers, [string]$nom, [string[]]$amb, [string[]]$sense = $null) {
    $c = Find-HeaderColumn $headers $nom
    if ($c -gt 0) { return $c }
    return (_ColumnaAmbTermes $headers $amb $sense)
}

# Les altres columnes de la fulla Estes que fan servir unes quantes eines: el
# nom de la capcalera (sense accents) i els termes. En UN sol lloc.
$Script:ColumnesEstes = @{
    EXP      = @{ Nom = 'Num. expedient';                    Amb = @('expedient') }
    REG_NUM  = @{ Nom = 'Num. registre entrada';             Amb = @('registre', 'entrada'); Sense = @('data') }
    REG_DATA = @{ Nom = 'Data registre entrada';             Amb = @('data', 'registre', 'entrada') }
    ANNEX    = @{ Nom = 'Classificacio general annex';       Amb = @('classificacio', 'annex') }
    APARTAT  = @{ Nom = 'Classificacio general Apartat';     Amb = @('classificacio', 'apartat') }
    LLIC     = @{ Nom = 'Data llicencia/comunicacio';        Amb = @('data', 'llicencia') }
    CONTROL  = @{ Nom = 'Data control inicial/verificacio';  Amb = @('data control inicial') }
    CP_DATA  = @{ Nom = 'Data control periodic';             Amb = @('control', 'periodic') }
    CP_ANYS  = @{ Nom = 'Periodicitat CP';                   Amb = @('periodicitat') }
    CP_PROPER = @{ Nom = 'Proper CP previst';                Amb = @('proper', 'previst') }
}
function Get-ColumnaEstes($headers, [string]$clau) {
    $d = $Script:ColumnesEstes[$clau]
    if ($null -eq $d) { throw "Columna desconeguda: $clau" }
    return (_ColumnaPelNom $headers $d.Nom $d.Amb $d['Sense'])
}

# Sense una columna imprescindible, l'eina s'atura i diu quina falta: ni una
# altra columna al seu lloc ni un resultat buit que sembli bo. $cols: nom ->
# index (0 = no hi es).
function Assert-ColumnesExcel($cols) {
    $falten = @(@($cols.Keys) | Where-Object { [int]$cols[$_] -le 0 } | ForEach-Object { "'" + $_ + "'" })
    if ($falten.Count -gt 0) {
        throw ("A la fulla Est" + [char]0x00E8 + "s no hi ha la columna " + ($falten -join ', ') + ". Comprova si el GIA li ha canviat el nom.")
    }
}

# LES COLUMNES DE L'ACTIVITAT de la fulla Estes, SEMPRE PEL NOM de la capcalera
# i mai pel numero (l'usuari, desembre 2026: "Lliga-ho tot sempre al nom de les
# columnes, no al numero"). L'exportacio del 02/12/2026 hi va afegir tres
# columnes a la 66 ('ID GenCat altres establiment', 'ID establiment principal
# GIA/GenCat') i tot el que hi havia darrere va correr tres llocs: la capcalera
# del Pas 2 llegia l''Activitat principal' a la 94, i alli ara hi ha 'Sector'
# ("Activitat industrial"). Torna @{ ID; TITULAR; TIPUS_VIA; CARRER; NUMERO;
# LLETRA; PIS; PORTA; ACTIVITAT } (0 = no hi es: es diu a l'usuari i la dada
# surt buida, que es millor que omplir-la amb la d'una altra columna). PURA.
$Script:ColumnesActivitatNoms = [ordered]@{
    ID = 'ID Activitat'; TITULAR = ('Ra' + [char]0x00F3 + ' social'); TIPUS_VIA = 'Emp. Tipus via'; CARRER = 'Emp. Carrer'
    NUMERO = ('Emp. N' + [char]0x00FA + 'mero'); LLETRA = 'Emp. Lletra'; PIS = 'Emp. Pis'; PORTA = 'Emp. Porta'; ACTIVITAT = 'Activitat principal'
}
function Get-ColumnesActivitat($headers) {
    return [ordered]@{
        ID        = (_ColumnaPelNom $headers $Script:ColumnesActivitatNoms.ID @('id activitat'))
        TITULAR   = (_ColumnaPelNom $headers $Script:ColumnesActivitatNoms.TITULAR @('rao social'))
        TIPUS_VIA = (_ColumnaPelNom $headers $Script:ColumnesActivitatNoms.TIPUS_VIA @('emp', 'tipus via'))
        CARRER    = (_ColumnaPelNom $headers $Script:ColumnesActivitatNoms.CARRER @('emp', 'carrer'))
        NUMERO    = (_ColumnaPelNom $headers $Script:ColumnesActivitatNoms.NUMERO @('emp', 'numero'))
        LLETRA    = (_ColumnaPelNom $headers $Script:ColumnesActivitatNoms.LLETRA @('emp', 'lletra'))
        PIS       = (_ColumnaPelNom $headers $Script:ColumnesActivitatNoms.PIS @('emp', 'pis'))
        PORTA     = (_ColumnaPelNom $headers $Script:ColumnesActivitatNoms.PORTA @('emp', 'porta'))
        ACTIVITAT = (_ColumnaPelNom $headers $Script:ColumnesActivitatNoms.ACTIVITAT @('activitat principal'))
    }
}

# LES COLUMNES DE CONTACTE de la fulla Estes, en UN sol lloc: les fa servir el
# repas de contactes i el correu (Activitats.ps1) i la fitxa del Planol
# activitats (rutes/PlanolDades.ps1). Torna @{ NIF; TELEFON; MOBIL; EMAIL;
# REP_NOM; REP_NIF; REP_TELEFON; REP_MOBIL; REP_EMAIL } (0 = no hi es). NOMES
# PEL NOM: el mobil i el correu tenien un index historic (23 i 25) de
# respatller, i amb una columna nova al davant haurien llegit la del costat. PURA.
function Get-ColumnesContacte($headers) {
    $mail = _ColumnaPelNom $headers 'Rao soc. E-mail' @('rao soc', 'mail')
    $mob = _ColumnaPelNom $headers 'Rao soc. Mobil' @('rao soc', 'mobil')
    $c = @{
        NIF         = (_ColumnaPelNom $headers 'Rao soc. NIF' @('rao soc', 'nif'))
        TELEFON     = (_ColumnaPelNom $headers 'Rao soc. Telefon' @('rao soc', 'telefon') @('mobil'))
        MOBIL       = $mob
        EMAIL       = $mail
        REP_NOM     = (_ColumnaPelNom $headers 'Representant legal' @('representant legal') @('nif', 'mobil', 'telefon', 'mail'))
        REP_NIF     = (_ColumnaPelNom $headers 'Rep. Leg. NIF' @('rep', 'leg', 'nif'))
        REP_TELEFON = (_ColumnaPelNom $headers 'Rep. Leg. Telefon' @('rep', 'leg', 'telefon') @('mobil'))
        REP_MOBIL   = (_ColumnaPelNom $headers 'Rep. Leg. Mobil' @('rep', 'leg', 'mobil'))
        REP_EMAIL   = (_ColumnaPelNom $headers 'Rep. Leg. E-mail' @('rep', 'leg', 'mail'))
    }
    # Si el GIA les anomena sense "Rao soc.", la primera que no sigui del
    # representant ni de l'emplacament.
    if ($c.NIF -eq 0)     { $c.NIF = _ColumnaAmbTermes $headers @('nif') @('rep', 'emp') }
    if ($c.TELEFON -eq 0) { $c.TELEFON = _ColumnaAmbTermes $headers @('telefon') @('rep', 'mobil', 'emp', 'establ') }
    return $c
}
