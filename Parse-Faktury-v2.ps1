# Parse-Faktury-v2.ps1
# Jeden wiersz CSV = jedna faktura.
# Pozycje (FaWiersz) sa rozwijane w kolumny: Fa.FaWiersz.1.P_7, Fa.FaWiersz.2.P_7 itd.
# Uzycie: .\Parse-Faktury-v2.ps1 [-InputFolder "C:\faktury"] [-OutputFile "faktury_v2.csv"]

param(
    [string]$InputFolder = $PSScriptRoot,
    [string]$OutputFile  = "faktury_output_v2.csv"
)

# -----------------------------------------------------------------------
# Funkcja: rekurencyjnie zbiera liscie XML jako sciezka => wartosc.
# SkipLocalNames - lista nazw elementow do pominiecia (np. FaWiersz).
# -----------------------------------------------------------------------
function Get-XmlLeaves {
    param(
        [System.Xml.XmlNode]$Node,
        [string]$Path = "",
        [string[]]$SkipLocalNames = @()
    )

    $results = [System.Collections.Generic.List[PSCustomObject]]::new()

    foreach ($child in $Node.ChildNodes) {
        if ($child.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
        if ($child.LocalName -in $SkipLocalNames)                  { continue }

        $currentPath = if ($Path) { "$Path.$($child.LocalName)" } else { $child.LocalName }

        if ($child.Attributes -and $child.Attributes.Count -gt 0) {
            foreach ($attr in $child.Attributes) {
                if ($attr.Prefix -notin @("xmlns", "xsi")) {
                    $results.Add([PSCustomObject]@{
                        Sciezka = "$currentPath[@$($attr.LocalName)]"
                        Wartosc = $attr.Value
                    })
                }
            }
        }

        $childElements = $child.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element }

        if ($childElements.Count -eq 0) {
            $results.Add([PSCustomObject]@{
                Sciezka = $currentPath
                Wartosc = $child.InnerText.Trim()
            })
        } else {
            $nested = Get-XmlLeaves -Node $child -Path $currentPath -SkipLocalNames $SkipLocalNames
            foreach ($item in $nested) { $results.Add($item) }
        }
    }

    return $results
}

# -----------------------------------------------------------------------
# Glowna logika
# -----------------------------------------------------------------------

$xmlFiles = Get-ChildItem -Path $InputFolder -Filter "*.xml" -File

if ($xmlFiles.Count -eq 0) {
    Write-Warning "Nie znaleziono plikow XML w folderze: $InputFolder"
    exit 1
}

Write-Host "Znaleziono $($xmlFiles.Count) plik(ow) XML:" -ForegroundColor Cyan
$xmlFiles | ForEach-Object { Write-Host "  - $($_.Name)" }

$allColumns = [System.Collections.Generic.HashSet[string]]::new()
$rowData    = [System.Collections.Generic.List[hashtable]]::new()

foreach ($file in $xmlFiles) {
    Write-Host "`nParsowanie: $($file.Name)" -ForegroundColor Yellow

    [xml]$xml = Get-Content -Path $file.FullName -Encoding UTF8
    $root = $xml.DocumentElement

    # Naglowek, Podmiot1, Podmiot2
    $row = @{ PlikZrodlowy = $file.Name }
    foreach ($section in $root.ChildNodes) {
        if ($section.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
        if ($section.LocalName -eq "Fa") { continue }
        $leaves = Get-XmlLeaves -Node $section -Path $section.LocalName
        foreach ($l in $leaves) { $row[$l.Sciezka] = $l.Wartosc }
    }

    # Sekcja Fa - wszystko poza FaWiersz
    $faNode = $root.ChildNodes | Where-Object { $_.LocalName -eq "Fa" -and $_.NodeType -eq [System.Xml.XmlNodeType]::Element }
    $faLeaves = Get-XmlLeaves -Node $faNode -Path "Fa" -SkipLocalNames @("FaWiersz")
    foreach ($l in $faLeaves) { $row[$l.Sciezka] = $l.Wartosc }

    # FaWiersz - kazdy otrzymuje numer pozycji w sciezce kolumny
    $faWiersze = @($faNode.ChildNodes | Where-Object { $_.LocalName -eq "FaWiersz" -and $_.NodeType -eq [System.Xml.XmlNodeType]::Element })
    $wierszeCount = 0

    foreach ($fw in $faWiersze) {
        $wierszeCount++

        # Odczytaj NrWierszaFa z elementu jesli istnieje, inaczej uzyj indeksu
        $nrNode = $fw.ChildNodes | Where-Object { $_.LocalName -eq "NrWierszaFa" -and $_.NodeType -eq [System.Xml.XmlNodeType]::Element }
        $nrWiersza = if ($nrNode) { $nrNode.InnerText.Trim() } else { "$wierszeCount" }

        # Dla faktur KOR: wiersze StanPrzed maja suffix ".StanPrzed"
        $stanPrzedNode = $fw.ChildNodes | Where-Object { $_.LocalName -eq "StanPrzed" -and $_.NodeType -eq [System.Xml.XmlNodeType]::Element }
        $colPrefix = if ($stanPrzedNode) { "Fa.FaWiersz.$nrWiersza.StanPrzed" } else { "Fa.FaWiersz.$nrWiersza" }

        $fwLeaves = Get-XmlLeaves -Node $fw -Path $colPrefix
        foreach ($l in $fwLeaves) { $row[$l.Sciezka] = $l.Wartosc }
    }

    Write-Host "  Pozycji (FaWiersz): $wierszeCount" -ForegroundColor Green

    foreach ($col in $row.Keys) { [void]$allColumns.Add($col) }
    $rowData.Add($row)
}

# Sortuj kolumny: naglowek/podmiot -> Fa.* -> Fa.FaWiersz.* (numerycznie po nr wiersza)
$sortedColumns = $allColumns | Where-Object { $_ -ne "PlikZrodlowy" } | Sort-Object -Property @(
    {
        if ($_ -match "^Fa\.FaWiersz\.(\d+)") { 2 }
        elseif ($_ -like "Fa.*")               { 1 }
        else                                    { 0 }
    },
    {
        # Dla kolumn FaWiersz: sortuj numerycznie po nr wiersza, potem alfabetycznie
        if ($_ -match "^Fa\.FaWiersz\.(\d+)(.*)") {
            "{0:D4}{1}" -f [int]$Matches[1], $Matches[2]
        } else { $_ }
    }
)

Write-Host "`nLaczna liczba wierszy (faktur): $($rowData.Count)" -ForegroundColor Cyan
Write-Host "Laczna liczba kolumn:           $($sortedColumns.Count + 1)" -ForegroundColor Cyan

# Buduj finalne obiekty
$csvRows = [System.Collections.Generic.List[PSCustomObject]]::new()
foreach ($row in $rowData) {
    $ordered = [ordered]@{ PlikZrodlowy = $row["PlikZrodlowy"] }
    foreach ($col in $sortedColumns) {
        $ordered[$col] = if ($row.ContainsKey($col)) { $row[$col] } else { "" }
    }
    $csvRows.Add([PSCustomObject]$ordered)
}

$outputPath = if ([System.IO.Path]::IsPathRooted($OutputFile)) { $OutputFile } else { Join-Path $PSScriptRoot $OutputFile }
$csvRows | Export-Csv -Path $outputPath -NoTypeInformation -Encoding UTF8

Write-Host "`nZapisano CSV: $outputPath" -ForegroundColor Green
