$amoDir = 'C:\Program Files\Microsoft SQL Server Management Studio 22\Release\Common7\IDE\'
$null = [System.Reflection.Assembly]::LoadFrom($amoDir + 'Microsoft.AnalysisServices.AdomdClient.dll')
$nazwy = @('DESKTOP-VJ1NI3A\SQL2025SETAB','localhost\SQL2025SETAB','.\SQL2025SETAB','(local)\SQL2025SETAB','tcp:DESKTOP-VJ1NI3A\SQL2025SETAB')
foreach ($n in $nazwy) {
    try {
        $c = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection ("Data Source=$n;Initial Catalog=KostkaPaliwa;")
        $c.Open()
        $cmd = $c.CreateCommand(); $cmd.CommandText = 'SELECT { [Measures].[Sprzedaz Netto Ogolem] } ON COLUMNS FROM [KostkaPaliwa]'
        $r = $cmd.ExecuteReader(); $ok = $r.Read(); $v = if ($ok) { [math]::Round([double]$r.GetValue(0), 0) } else { 0 }; $r.Close(); $c.Close()
        Write-Host ("OK   : $n  -> sprzedaz netto ogolem = $v")
    } catch {
        Write-Host ("BLAD : $n  -> " + $_.Exception.Message.Split("`n")[0])
    }
}
