# ============================================================================
# POKAZ KOSTKI SSAS BEZ SSMS (SSMS 22 nie ma Obszaru Analysis Services)
# Plik: _obrona\Pokaz_kostke.txt  -> uruchom jako .ps1:
#   powershell -ExecutionPolicy Bypass -File Pokaz_kostke.ps1
# Pokazuje: wymiary + atrybuty + hierarchie, grupy miar + miary, miary
# kalkulowane MDX, role i uprawnienia, oraz wykonuje 4 zapytania MDX.
# ============================================================================
$ErrorActionPreference = 'Stop'
$amoDir = 'C:\Program Files\Microsoft SQL Server Management Studio 22\Release\Common7\IDE\'
try { Add-Type -Path ($amoDir + 'Microsoft.AnalysisServices.Core.dll') -ErrorAction SilentlyContinue } catch { }
Add-Type -Path ($amoDir + 'Microsoft.AnalysisServices.dll')
$null = [System.Reflection.Assembly]::LoadFrom($amoDir + 'Microsoft.AnalysisServices.AdomdClient.dll')

$inst = 'DESKTOP-VJ1NI3A\SQL2025SETAB'
$srv = New-Object Microsoft.AnalysisServices.Server
$srv.Connect($inst)
$db = $srv.Databases['KostkaPaliwa']
$cube = $db.Cubes['KostkaPaliwa']

Write-Host ''
Write-Host '=================================================================='
Write-Host '  BAZA SSAS: KostkaPaliwa   (instancja ' $inst ')'
Write-Host ('  stan: ' + $db.State + ' | wymiary: ' + $db.Dimensions.Count + ' | grupy miar: ' + $cube.MeasureGroups.Count + ' | role: ' + $db.Roles.Count)
Write-Host '=================================================================='

Write-Host ''
Write-Host '--- WYMIARY (atrybuty + hierarchie) -------------------------------'
foreach ($w in $db.Dimensions) {
    $atrybuty = ($w.Attributes | ForEach-Object { $_.Name }) -join ', '
    Write-Host ''
    Write-Host ('  [' + $w.Name + ']  atrybutow: ' + $w.Attributes.Count + ', hierarchii: ' + $w.Hierarchies.Count)
    Write-Host ('     atrybuty: ' + $atrybuty)
    foreach ($h in $w.Hierarchies) {
        Write-Host ('     hierarchia ' + $h.Name + ': ' + (($h.Levels | ForEach-Object { $_.Name }) -join ' > '))
    }
}

Write-Host ''
Write-Host '--- GRUPY MIAR (miary bazowe + wymiary powiazane) -----------------'
$sumaMiar = 0
foreach ($mg in $cube.MeasureGroups) {
    $sumaMiar += $mg.Measures.Count
    $Wymiary = ($mg.Dimensions | ForEach-Object { $_.CubeDimensionID }) -join ', '
    Write-Host ''
    Write-Host ('  [' + $mg.Name + ']  miar: ' + $mg.Measures.Count + ' | wymiary: ' + $Wymiary)
    foreach ($m in $mg.Measures) {
        Write-Host ('     - ' + $m.Name.PadRight(32) + ' ' + [string]$m.AggregateFunction + '  ' + [string]$m.FormatString)
    }
}
Write-Host ''
Write-Host ('  RAZEM miar bazowych: ' + $sumaMiar)

Write-Host ''
Write-Host '--- MIARY KALKULOWANE MDX (skrypt kostki) --------------------------'
$tekstMdx = ($cube.MdxScripts | ForEach-Object { $_.Commands } | ForEach-Object { $_.Text }) -join "`n"
$wzorzec = [regex]'(?s)CREATE MEMBER CURRENTCUBE\.\[Measures\]\.\[(?<nazwa>[^\]]+)\]\s+AS\s+(?<wyrazenie>.*?),\s*FORMAT_STRING'
$dop = $wzorzec.Matches($tekstMdx)
Write-Host ('  liczba miar kalkulowanych: ' + $dop.Count)
$i = 0
foreach ($m in $dop) {
    $i++
    $wyrazenie = ($m.Groups['wyrazenie'].Value -replace '\s+', ' ').Trim()
    if ($wyrazenie.Length -gt 95) { $wyrazenie = $wyrazenie.Substring(0, 92) + '...' }
    Write-Host ('  ' + ([string]$i).PadLeft(2) + '. ' + $m.Groups['nazwa'].Value.PadRight(34) + ' = ' + $wyrazenie)
}

Write-Host ''
Write-Host '--- ROLE I UPRAWNIENIA --------------------------------------------'
foreach ($cp in $cube.CubePermissions) {
    $rola = $cp.RoleID
    $czlonkowie = ''
    $r = $db.Roles[$rola]
    if ($r) { $czlonkowie = ($r.Members | ForEach-Object { $_.Name }) -join ', ' }
    Write-Host ''
    Write-Host ('  [' + $rola + ']  Read=' + $cp.Read + ' Process=' + $cp.Process + ' czlonkowie=[' + $czlonkowie + ']')
    foreach ($dp in $cp.DimensionPermissions) {
        $ograniczenia = ($dp.AttributePermissions | ForEach-Object { $_.AttributeID + ' AllowedSet=' + $_.AllowedSet }) -join ' ; '
        Write-Host ('     ograniczenie wymiaru ' + $dp.CubeDimensionID + ': ' + $ograniczenia)
    }
    if ($cp.CellPermissions.Count -gt 0) {
        $expr = (($cp.CellPermissions | ForEach-Object { $_.Expression }) -join ' ')
        $expr = ($expr -replace '\s+', ' ').Trim()
        Write-Host ('     ograniczenie komorek (cell permission, ' + $cp.CellPermissions.Count + ' szt.): ' + $expr.Substring(0, [Math]::Min(200, $expr.Length)) + ' ...')
    }
    if ($cp.DimensionPermissions.Count -eq 0 -and $cp.CellPermissions.Count -eq 0) {
        Write-Host '     pelny odczyt wszystkich danych kostki'
    }
}
$srv.Disconnect()

Write-Host ''
Write-Host '--- ZAPYTANIA MDX (wyniki) ----------------------------------------'
$conn = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection ('Data Source=' + $inst + ';Initial Catalog=KostkaPaliwa;')
$conn.Open()
function Zapytanie([string]$tytul, [string]$mdx) {
    Write-Host ''
    Write-Host ('  >> ' + $tytul)
    $cmd = $conn.CreateCommand(); $cmd.CommandText = $mdx
    $rdr = $cmd.ExecuteReader()
    $kol = @(); for ($i = 0; $i -lt $rdr.FieldCount; $i++) { $n = $rdr.GetName($i); $n = ($n -replace '.*\.\[([^\]]+)\]\.\[MEMBER_CAPTION\]', '$1') -replace '\[Measures\]\.', ''; $kol += $n }
    Write-Host ('     ' + ($kol -join ' | '))
    while ($rdr.Read()) {
        $w = @()
        for ($i = 0; $i -lt $rdr.FieldCount; $i++) {
            $v = $rdr.GetValue($i)
            if ($v -is [double]) { if ([math]::Abs($v) -lt 2 -and $v -ne 0) { $v = [math]::Round($v, 4) } else { $v = [math]::Round($v, 0) } }
            $w += [string]$v
        }
        Write-Host ('     ' + ($w -join ' | '))
    }
    $rdr.Close()
}

Zapytanie 'Sprzedaz i marza calej sieci wg lat (miary kalkulowane)' @'
SELECT { [Measures].[Sprzedaz Netto Ogolem], [Measures].[Marza Ogolem %], [Measures].[Dynamika Sprzedazy R/R %], [Measures].[Paliwa Ilosc Litrow] } ON COLUMNS,
       [Data].[Kalendarz].[Rok].Members ON ROWS
FROM [KostkaPaliwa]
'@

Zapytanie 'Kwartaly 2025 - hierarchia Kalendarz (drilldown)' @'
SELECT { [Measures].[Paliwa Wartosc Netto], [Measures].[Paliwa Marza %], [Measures].[Paliwa Srednia Cena za Litr] } ON COLUMNS,
       [Data].[Kalendarz].[Rok].&[2025].Children ON ROWS
FROM [KostkaPaliwa]
'@

Zapytanie 'Marze paliw wg typu paliwa - 2025' @'
SELECT { [Measures].[Paliwa Wartosc Netto], [Measures].[Paliwa Marza], [Measures].[Paliwa Marza %], [Measures].[Paliwa Marza na Litr] } ON COLUMNS,
       [Produkt].[Typ paliwa].[TypPaliwa].Members ON ROWS
FROM [KostkaPaliwa] WHERE [Data].[Kalendarz].[Rok].&[2025]
'@

Zapytanie 'TOP 5 stacji 2025 wg sprzedazy netto ogolem' @'
SELECT { [Measures].[Sprzedaz Netto Ogolem], [Measures].[Marza Ogolem %] } ON COLUMNS,
       TOPCOUNT([Stacja].[Geograficzna].[Stacja].Members, 5, [Measures].[Sprzedaz Netto Ogolem]) ON ROWS
FROM [KostkaPaliwa] WHERE [Data].[Kalendarz].[Rok].&[2025]
'@

$conn.Close()
Write-Host ''
Write-Host 'Koniec prezentacji kostki.'
