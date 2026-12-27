# ============================================================================
# URUCHOM_MDX - prosty "edytor MDX" bez SSMS (SSMS 20 Object Explorer nie laczy
# sie z SSAS z SQL 2025, SSMS 22 nie ma Analysis Services)
#
# Uzycie:
#   powershell -File Uruchom_MDX.ps1 -Mdx "SELECT {[Measures].[Sprzedaz Netto Ogolem]} ON COLUMNS FROM [KostkaPaliwa]"
#   powershell -File Uruchom_MDX.ps1 -Plik zapytanie.mdx      (zapytanie z pliku txt)
#   powershell -File Uruchom_MDX.ps1 -Lista                   (lista miar kalkulowanych)
#   powershell -File Uruchom_MDX.ps1                          (pyta o zapytanie z klawiatury)
# ============================================================================
param(
    [string]$Mdx,
    [string]$Plik,
    [switch]$Lista
)

$ErrorActionPreference = 'Stop'
$amoDir = 'C:\Program Files\Microsoft SQL Server Management Studio 22\Release\Common7\IDE\'
$null = [System.Reflection.Assembly]::LoadFrom($amoDir + 'Microsoft.AnalysisServices.AdomdClient.dll')
$inst = 'DESKTOP-VJ1NI3A\SQL2025SETAB'

function Wykonaj([string]$zapytanie) {
    $c = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection ("Data Source=$inst;Initial Catalog=KostkaPaliwa;")
    $c.Open()
    try {
        $cmd = $c.CreateCommand(); $cmd.CommandText = $zapytanie
        $rdr = $cmd.ExecuteReader()
        $kol = @()
        for ($i = 0; $i -lt $rdr.FieldCount; $i++) {
            $n = $rdr.GetName($i)
            $n = ($n -replace '.*\.\[([^\]]+)\]\.\[MEMBER_CAPTION\]', '$1') -replace '\[Measures\]\.', ''
            $kol += $n
        }
        $szer = @(); for ($i = 0; $i -lt $kol.Count; $i++) { $szer += $kol[$i].Length }
        $wiersze = @()
        while ($rdr.Read()) {
            $w = @()
            for ($i = 0; $i -lt $rdr.FieldCount; $i++) {
                $v = $rdr.GetValue($i)
                if ($v -is [double]) {
                    if ([math]::Abs($v) -lt 2 -and $v -ne 0) { $s = [string][math]::Round($v, 4) } else { $s = [string][math]::Round($v, 2) }
                } else { $s = [string]$v }
                $w += $s
                if ($s.Length -gt $szer[$i]) { $szer[$i] = $s.Length }
            }
            $wiersze += ,$w
        }
        $rdr.Close()
        $linia = ''; for ($i = 0; $i -lt $kol.Count; $i++) { $linia += $kol[$i].PadRight($szer[$i] + 2) }
        Write-Host $linia.TrimEnd()
        $linia = ''; for ($i = 0; $i -lt $kol.Count; $i++) { $linia += ('-' * $szer[$i]).PadRight($szer[$i] + 2) }
        Write-Host $linia.TrimEnd()
        foreach ($w in $wiersze) {
            $linia = ''
            for ($i = 0; $i -lt $w.Count; $i++) { $linia += ([string]$w[$i]).PadRight($szer[$i] + 2) }
            Write-Host $linia.TrimEnd()
        }
        Write-Host ('(wierszy: ' + $wiersze.Count + ')')
    } finally { $c.Close() }
}

if ($Lista) {
    $srvDir = 'C:\Program Files\Microsoft SQL Server Management Studio 22\Release\Common7\IDE\'
    try { Add-Type -Path ($srvDir + 'Microsoft.AnalysisServices.Core.dll') -ErrorAction SilentlyContinue } catch { }
    Add-Type -Path ($srvDir + 'Microsoft.AnalysisServices.dll')
    $srv = New-Object Microsoft.AnalysisServices.Server; $srv.Connect($inst)
    $cube = $srv.Databases['KostkaPaliwa'].Cubes['KostkaPaliwa']
    $txt = ($cube.MdxScripts | ForEach-Object { $_.Commands } | ForEach-Object { $_.Text }) -join "`n"
    $dop = [regex]::Matches($txt, 'CREATE MEMBER CURRENTCUBE\.\[Measures\]\.\[([^\]]+)\]')
    Write-Host ('Miary kalkulowane (' + $dop.Count + '):')
    foreach ($m in $dop) { Write-Host ('  [Measures].' + $m.Groups[1].Value) }
    Write-Host ''
    Write-Host 'Miary bazowe (grupy miar):'
    foreach ($mg in $cube.MeasureGroups) {
        Write-Host ('  ' + $mg.Name + ': ' + (($mg.Measures | ForEach-Object { $_.Name }) -join '; '))
    }
    $srv.Disconnect()
    return
}

if (-not $Mdx -and -not $Plik) {
    Write-Host 'Wpisz zapytanie MDX (moze byc w jednej linii), zakoncz Enter:'
    $Mdx = Read-Host
}
if ($Plik) {
    if (-not (Test-Path $Plik)) { Write-Host ('Nie ma pliku: ' + $Plik); exit 1 }
    $Mdx = (Get-Content $Plik -Raw)
}
if (-not $Mdx) { Write-Host 'Brak zapytania.'; exit 1 }

Wykonaj $Mdx
