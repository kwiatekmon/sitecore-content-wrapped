<#
.SYNOPSIS
    Turns the exports of content-wrapped.ps1 into the figures for a year-in-review.

.DESCRIPTION
    Reads one or more exports of the Sitecore report (one row per page, one row per editor,
    one row per approval) and writes:
      - key-figures.csv     the headline numbers
      - top-pages.csv       pages ranked by approved changes
      - top-editors.csv     editors ranked by approved changes
      - per-month.csv, per-weekday.csv, per-hour.csv   when the work happened (needs the approval log)
      - wrapped-summary.md  everything above in one readable file, ready to paste into slides
      - wrapped.xlsx        all tables as sheets, only if the ImportExcel module is installed

    Runs on your own machine in Windows PowerShell 5.1 or PowerShell 7, not in Sitecore.
    Reads .xlsx and .csv files without Excel or extra modules, also while the file is open in Excel.
    Started without parameters, it asks for the files in a dialog and works out which export is which.

.PARAMETER PagesFile
    Export of the "One row per page" report (.csv or .xlsx).

.PARAMETER EditorsFile
    Export of the "One row per editor" report (.csv or .xlsx).

.PARAMETER LogFile
    Export of the "One row per approval" report (.csv or .xlsx). Needed for totals and timing.

.PARAMETER OutputFolder
    Where to write the results. Created if it doesn't exist.

.PARAMETER Top
    How many pages to list. Default 10.

.PARAMETER TopEditors
    How many editors to list. Default 5.

.PARAMETER PerLanguage
    Rank each language version of a page separately. By default the languages of one page
    are added up, so "Home" appears once.

.PARAMETER Anonymize
    Replace editor names with "Editor A", "Editor B" and so on, ranked by approvals.

.EXAMPLE
    .\New-WrappedSummary.ps1
    Without parameters, a file dialog asks for the exports. Pick one, two or all three at once.

.EXAMPLE
    .\New-WrappedSummary.ps1 -PagesFile pages.csv -EditorsFile editors.csv -LogFile log.csv -Anonymize
#>
[CmdletBinding()]
param(
    [string]$PagesFile,
    [string]$EditorsFile,
    [string]$LogFile,
    [string]$OutputFolder = ".\wrapped-output",
    [int]$Top = 10,
    [int]$TopEditors = 5,
    [switch]$PerLanguage,
    [switch]$Anonymize
)

$ErrorActionPreference = "Stop"

# --- Reading the exports ---------------------------------------------------------

function Read-ZipEntryText {
    param($zip, [string]$name)
    $entry = $zip.GetEntry($name)
    if (-not $entry) { return $null }
    $reader = New-Object System.IO.StreamReader($entry.Open())
    try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Get-ColumnIndex {
    # "C12" -> 2 (zero-based)
    param([string]$cellReference)
    $index = 0
    foreach ($char in $cellReference.ToCharArray()) {
        if ($char -lt 'A' -or $char -gt 'Z') { break }
        $index = $index * 26 + ([int]$char - [int][char]'A' + 1)
    }
    return $index - 1
}

function Read-XlsxSheet {
    # Returns the cells of one sheet as a list of string arrays, one per row.
    param($zip, [string]$sheetPath, [string[]]$sharedStrings)
    $entry = $zip.GetEntry($sheetPath)
    if (-not $entry) { return ,@() }
    $rows = New-Object System.Collections.Generic.List[object]
    $xml = [System.Xml.XmlReader]::Create($entry.Open())
    try {
        $cells = $null; $column = 0; $type = ""; $value = $null; $inValue = $false
        while ($xml.Read()) {
            if ($xml.NodeType -eq [System.Xml.XmlNodeType]::Element) {
                switch ($xml.LocalName) {
                    "row" { $cells = New-Object System.Collections.Generic.List[string]; $column = 0 }
                    "c" {
                        $reference = $xml.GetAttribute("r")
                        if ($reference) { $column = Get-ColumnIndex $reference }
                        $type = $xml.GetAttribute("t"); $value = $null
                        if ($xml.IsEmptyElement) { $column++ }
                    }
                    "v" { $inValue = $true }
                    "t" { $inValue = $true }
                }
            }
            elseif ($xml.NodeType -eq [System.Xml.XmlNodeType]::Text -or $xml.NodeType -eq [System.Xml.XmlNodeType]::CDATA) {
                if ($inValue) { $value = "$value" + $xml.Value }
            }
            elseif ($xml.NodeType -eq [System.Xml.XmlNodeType]::EndElement) {
                switch ($xml.LocalName) {
                    "v" { $inValue = $false }
                    "t" { $inValue = $false }
                    "c" {
                        if ($type -eq "s" -and $null -ne $value) { $value = $sharedStrings[[int]$value] }
                        while ($cells.Count -le $column) { $cells.Add("") }
                        $cells[$column] = "$value"
                        $column++
                    }
                    "row" { $rows.Add($cells.ToArray()) }
                }
            }
        }
    }
    finally { $xml.Dispose() }
    return ,$rows
}

function Read-XlsxFile {
    # Reads every sheet of an .xlsx file without Excel or extra modules.
    # Returns one entry per sheet: @{ Name = ...; Rows = <objects with the header row as property names> }
    param([string]$path)
    Add-Type -AssemblyName System.IO.Compression
    # Share access, so a file that is still open in Excel can be read too.
    $stream = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Read)
    try {
        $sharedStrings = @()
        $sharedXml = Read-ZipEntryText $zip "xl/sharedStrings.xml"
        if ($sharedXml) {
            $doc = New-Object System.Xml.XmlDocument
            $doc.LoadXml($sharedXml)
            $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
            $ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
            $sharedStrings = @($doc.SelectNodes("//x:si", $ns) | ForEach-Object {
                # Plain and formatted text, without the phonetic hints (rPh).
                ($_.SelectNodes("x:t | x:r/x:t", $ns) | ForEach-Object { $_.InnerText }) -join ""
            })
        }

        $workbook = New-Object System.Xml.XmlDocument
        $workbook.LoadXml((Read-ZipEntryText $zip "xl/workbook.xml"))
        $relations = New-Object System.Xml.XmlDocument
        $relations.LoadXml((Read-ZipEntryText $zip "xl/_rels/workbook.xml.rels"))
        $targets = @{}
        foreach ($relation in $relations.DocumentElement.ChildNodes) { $targets[$relation.GetAttribute("Id")] = $relation.GetAttribute("Target") }

        $sheets = @()
        foreach ($sheet in $workbook.GetElementsByTagName("sheet")) {
            $relationId = $sheet.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
            $target = $targets[$relationId]
            if (-not $target) { continue }
            $sheetPath = if ($target.StartsWith("/")) { $target.TrimStart("/") } else { "xl/" + $target }

            $cells = Read-XlsxSheet $zip $sheetPath $sharedStrings
            if ($cells.Count -lt 2) { continue }
            $header = @($cells[0] | ForEach-Object { $_.Trim() })
            for ($i = 0; $i -lt $header.Count; $i++) { if (-not $header[$i]) { $header[$i] = "Column $($i + 1)" } }

            $rows = New-Object System.Collections.Generic.List[object]
            for ($r = 1; $r -lt $cells.Count; $r++) {
                $line = $cells[$r]
                if (-not ($line | Where-Object { $_ -ne "" })) { continue }
                $record = [ordered]@{}
                for ($i = 0; $i -lt $header.Count; $i++) {
                    if ($record.Contains($header[$i])) { continue }
                    $record[$header[$i]] = if ($i -lt $line.Count) { $line[$i] } else { "" }
                }
                $rows.Add([pscustomobject]$record)
            }
            $sheets += @{ Name = $sheet.GetAttribute("name"); Rows = $rows.ToArray() }
        }
        return $sheets
    }
    finally { $zip.Dispose(); $stream.Dispose() }
}

function Read-CsvFile {
    param([string]$path)
    # Detect the delimiter from the header line: comma, semicolon or tab.
    $header = Get-Content -LiteralPath $path -TotalCount 1
    $delimiter = ","
    $bestCount = ($header.ToCharArray() | Where-Object { $_ -eq "," }).Count
    foreach ($candidate in ";", "`t") {
        $count = ($header.ToCharArray() | Where-Object { $_ -eq $candidate }).Count
        if ($count -gt $bestCount) { $delimiter = $candidate; $bestCount = $count }
    }
    return @{ Name = Split-Path $path -Leaf; Rows = @(Import-Csv -LiteralPath $path -Delimiter $delimiter) }
}

function Read-ReportFile {
    # Returns the tables in a file: one for CSV, one per sheet for Excel.
    param([string]$path)
    if (-not (Test-Path -LiteralPath $path)) { throw "File not found: $path" }
    $extension = [System.IO.Path]::GetExtension($path).ToLowerInvariant()
    if ($extension -eq ".xlsx") { return Read-XlsxFile $path }
    if ($extension -eq ".xls") { throw "$path is an old .xls file. Save it as .xlsx or .csv in Excel." }
    return Read-CsvFile $path
}

$requiredColumns = @{
    Pages   = @("Page", "Language", "Status", "Approved changes", "Page edits", "Component edits", "Path")
    Editors = @("Editor", "Approved changes", "Page edits", "Component edits", "Pages touched")
    Log     = @("Date", "Language", "Change", "Page", "Editor")
}
$viewNames = @{ Pages = "One row per page"; Editors = "One row per editor"; Log = "One row per approval" }

function Get-ReportKind {
    # Works out which view of the Sitecore report a table comes from, by its columns.
    param([object[]]$rows)
    if ($rows.Count -eq 0) { return $null }
    $names = @($rows[0].PSObject.Properties.Name)
    foreach ($kind in "Editors", "Log", "Pages") {
        if (-not ($requiredColumns[$kind] | Where-Object { $names -notcontains $_ })) { return $kind }
    }
    return $null
}

function Import-ReportFile {
    # Reads a file given as a parameter. Picks the sheet that matches the expected view.
    param([string]$path, [string]$kind)
    $tables = @(Read-ReportFile $path)
    $match = $tables | Where-Object { (Get-ReportKind $_.Rows) -eq $kind } | Select-Object -First 1
    if ($match) { return $match.Rows }
    $columns = if ($tables.Count -gt 0) { @($tables[0].Rows | Select-Object -First 1 | ForEach-Object { $_.PSObject.Properties.Name }) } else { @() }
    $missing = @($requiredColumns[$kind] | Where-Object { $columns -notcontains $_ })
    throw "$(Split-Path $path -Leaf) is not an export of '$($viewNames[$kind])'. Missing columns: $($missing -join ', ')."
}

# --- Asking for the files when none were given -----------------------------------

function Select-ReportFiles {
    try {
        Add-Type -AssemblyName System.Windows.Forms
        $dialog = New-Object System.Windows.Forms.OpenFileDialog
        $dialog.Title = "Pick the exports of the Content wrapped report (Ctrl+click to pick several)"
        $dialog.Filter = "Excel or CSV (*.xlsx;*.csv)|*.xlsx;*.csv|All files (*.*)|*.*"
        $dialog.Multiselect = $true
        $dialog.InitialDirectory = Join-Path ([Environment]::GetFolderPath("UserProfile")) "Downloads"
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $dialog.FileNames }
        return @()
    }
    catch {
        # No file dialog available (for example PowerShell on Linux or macOS): ask in the console.
        $paths = @()
        while ($true) {
            $answer = (Read-Host "Path to an export (Enter when done)").Trim('"', "'", " ")
            if (-not $answer) { break }
            $paths += $answer
        }
        return $paths
    }
}

$pages = @(); $editors = @(); $log = @()
$interactive = -not $PagesFile -and -not $EditorsFile -and -not $LogFile

if ($interactive) {
    Write-Host ""
    Write-Host "This script needs the exports of the Content wrapped report from Sitecore."
    Write-Host "In Sitecore, run the report once per view and export each result to Excel or CSV:"
    Write-Host "  - One row per page       (top pages, new pages)"
    Write-Host "  - One row per editor     (top editors)"
    Write-Host "  - One row per approval   (totals, busiest month, weekday and hour)"
    Write-Host "One export is enough to start. More exports give more figures."
    Write-Host "In the next window, pick all of them at once (Ctrl+click). The script works out which file is which."
    Write-Host ""

    foreach ($path in @(Select-ReportFiles)) {
        $found = $false
        foreach ($table in @(Read-ReportFile $path)) {
            $kind = Get-ReportKind $table.Rows
            if (-not $kind) { continue }
            $found = $true
            if ((Get-Variable "${kind}File" -ValueOnly)) {
                Write-Warning "$(Split-Path $path -Leaf), sheet '$($table.Name)': another '$($viewNames[$kind])' table. Using the first one."
                continue
            }
            Set-Variable "${kind}File" $path
            switch ($kind) { "Pages" { $pages = $table.Rows } "Editors" { $editors = $table.Rows } "Log" { $log = $table.Rows } }
            Write-Host "  $(Split-Path $path -Leaf): $($viewNames[$kind]), $($table.Rows.Count) rows"
        }
        if (-not $found) { Write-Warning "$(Split-Path $path -Leaf) doesn't look like an export of the Content wrapped report. Skipped." }
    }

    if (-not $PagesFile -and -not $EditorsFile -and -not $LogFile) {
        Write-Host "No export picked, nothing to do."
        Read-Host "Press Enter to close" | Out-Null
        return
    }
    if (-not $PSBoundParameters.ContainsKey("Anonymize")) {
        $Anonymize = (Read-Host "Replace editor names with Editor A, Editor B and so on? (y/n)") -match '^(y|j)'
    }
    if (-not $PSBoundParameters.ContainsKey("OutputFolder")) {
        $firstFile = @($PagesFile, $EditorsFile, $LogFile) | Where-Object { $_ } | Select-Object -First 1
        $OutputFolder = Join-Path (Split-Path $firstFile -Parent) "wrapped-output"
    }
}
else {
    if ($PagesFile)   { $pages   = @(Import-ReportFile $PagesFile "Pages") }
    if ($EditorsFile) { $editors = @(Import-ReportFile $EditorsFile "Editors") }
    if ($LogFile)     { $log     = @(Import-ReportFile $LogFile "Log") }
}

$hasImportExcel = [bool](Get-Module -ListAvailable -Name ImportExcel)

function Get-Number {
    param($value)
    if ($null -eq $value -or "$value" -eq "") { return 0 }
    return [int]("$value" -replace "[^\d-]", "")
}

function Get-Sum {
    param([object[]]$rows, [string]$column)
    $total = 0
    foreach ($row in $rows) { $total += Get-Number $row.$column }
    return $total
}

function ConvertTo-DateValue {
    param($value)
    if ($value -is [datetime]) { return $value }
    $text = "$value".Trim()
    $formats = [string[]]@("yyyy-MM-dd HH:mm", "yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd", "dd.MM.yyyy HH:mm", "dd.MM.yyyy", "M/d/yyyy H:mm", "M/d/yyyy h:mm tt", "M/d/yyyy")
    $parsed = [datetime]::MinValue
    if ([datetime]::TryParseExact($text, $formats, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)) { return $parsed }
    # Excel serial number, as in a file saved again from Excel
    $serial = 0.0
    if ([double]::TryParse($text, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$serial) -and $serial -gt 1 -and $serial -lt 2958465) { return [datetime]::FromOADate($serial) }
    if ([datetime]::TryParse($text, [ref]$parsed)) { return $parsed }
    return $null
}

# --- Editor names (optionally anonymised) ----------------------------------------

$aliases = @{}
function Get-EditorLabel {
    param([string]$name)
    if (-not $Anonymize) { return $name }
    if (-not $aliases.ContainsKey($name)) {
        $n = $aliases.Count
        $letters = ""
        do { $letters = [char](65 + ($n % 26)) + $letters; $n = [math]::Floor($n / 26) - 1 } while ($n -ge 0)
        $aliases[$name] = "Editor $letters"
    }
    return $aliases[$name]
}

# Rank editors once so the aliases follow the ranking (A is the most active).
$editorRanking = @()
if ($EditorsFile) {
    $editorRanking = @($editors | ForEach-Object {
        [PSCustomObject]@{
            Name      = "$($_.Editor)"
            Approved  = Get-Number $_."Approved changes"
            PageEdits = Get-Number $_."Page edits"
            CompEdits = Get-Number $_."Component edits"
            Touched   = Get-Number $_."Pages touched"
            Busiest   = if ($_.PSObject.Properties.Name -contains "Busiest month") { "$($_."Busiest month")" } else { "" }
            Days      = if ($_.PSObject.Properties.Name -contains "Active days") { Get-Number $_."Active days" } else { 0 }
        }
    } | Sort-Object Approved -Descending)
}
elseif ($LogFile) {
    $editorRanking = @($log | Group-Object Editor | ForEach-Object {
        $rows = $_.Group
        [PSCustomObject]@{
            Name      = $_.Name
            Approved  = $_.Count
            PageEdits = @($rows | Where-Object { $_.Change -eq "Page" }).Count
            CompEdits = @($rows | Where-Object { $_.Change -eq "Component" }).Count
            Touched   = 0
            Busiest   = ($rows | Group-Object { (ConvertTo-DateValue $_.Date).ToString("yyyy-MM") } | Sort-Object Count -Descending | Select-Object -First 1).Name
            Days      = @($rows | ForEach-Object { (ConvertTo-DateValue $_.Date).Date } | Sort-Object -Unique).Count
        }
    } | Sort-Object Approved -Descending)
}
foreach ($editor in $editorRanking) { [void](Get-EditorLabel $editor.Name) }

# --- Key figures -----------------------------------------------------------------

$figures = [System.Collections.Generic.List[object]]::new()
function Add-Figure {
    param([string]$name, $value, [string]$note = "")
    $figures.Add([PSCustomObject]@{ Figure = $name; Value = $value; Note = $note })
}

$pageRows = @($pages | Where-Object { $_.Status -in "New", "Updated" })
$dated = @()

if ($LogFile) {
    $dated = @($log | ForEach-Object {
        $date = ConvertTo-DateValue $_.Date
        if ($date) { [PSCustomObject]@{ Row = $_; Date = $date } }
    })
    Add-Figure "Approved changes" $log.Count "Every approval once, also when a component is on many pages."
    Add-Figure "Page edits" @($log | Where-Object { $_.Change -eq "Page" }).Count "Approved versions of page items."
    Add-Figure "Component edits" @($log | Where-Object { $_.Change -eq "Component" }).Count "Approved versions of datasources used on pages."
    Add-Figure "Shared content and media changes" @($log | Where-Object { $_.Change -in "Shared content", "Media" }).Count ""
    Add-Figure "Deleted items" @($log | Where-Object { $_.Change -eq "Deleted" }).Count ""
    Add-Figure "Editors" @($log | ForEach-Object { $_.Editor } | Sort-Object -Unique).Count ""

    if ($dated.Count -gt 0) {
        $invariant = [System.Globalization.CultureInfo]::InvariantCulture
        $workingDays = @($dated | ForEach-Object { $_.Date.Date } | Sort-Object -Unique).Count
        $busiestMonth = $dated | Group-Object { $_.Date.ToString("MMMM yyyy", $invariant) } | Sort-Object Count -Descending | Select-Object -First 1
        $busiestDay = $dated | Group-Object { $_.Date.ToString("yyyy-MM-dd") } | Sort-Object Count -Descending | Select-Object -First 1
        $busiestWeekday = $dated | Group-Object { "$($_.Date.DayOfWeek)" } | Sort-Object Count -Descending | Select-Object -First 1
        $latest = $dated | Sort-Object { $_.Date.TimeOfDay } -Descending | Select-Object -First 1
        $earliest = $dated | Sort-Object { $_.Date.TimeOfDay } | Select-Object -First 1
        $weekend = @($dated | Where-Object { $_.Date.DayOfWeek -in [DayOfWeek]::Saturday, [DayOfWeek]::Sunday }).Count

        Add-Figure "Days with changes" $workingDays ""
        Add-Figure "Changes per day with changes" ([math]::Round($log.Count / $workingDays, 1)) ""
        Add-Figure "Busiest month" $busiestMonth.Name "$($busiestMonth.Count) changes"
        Add-Figure "Busiest day" $busiestDay.Name "$($busiestDay.Count) changes"
        Add-Figure "Busiest weekday" $busiestWeekday.Name "$($busiestWeekday.Count) changes"
        Add-Figure "Latest approval in the day" $latest.Date.ToString("HH:mm") "$($latest.Date.ToString('dddd yyyy-MM-dd', $invariant)), $(Get-EditorLabel $latest.Row.Editor)"
        Add-Figure "Earliest approval in the day" $earliest.Date.ToString("HH:mm") "$($earliest.Date.ToString('dddd yyyy-MM-dd', $invariant)), $(Get-EditorLabel $earliest.Row.Editor)"
        Add-Figure "Weekend approvals" $weekend ""
    }
}

if ($PagesFile) {
    $distinctPages = @($pageRows | ForEach-Object { $_.Path } | Sort-Object -Unique).Count
    $newPageRows = @($pageRows | Where-Object { $_.Status -eq "New" })
    Add-Figure "Pages changed" $distinctPages "Distinct pages, all languages together."
    Add-Figure "Page language versions changed" $pageRows.Count ""
    Add-Figure "New pages" @($newPageRows | ForEach-Object { $_.Path } | Sort-Object -Unique).Count "First version created in the period."
    Add-Figure "New page language versions" $newPageRows.Count ""
    foreach ($language in ($pageRows | Group-Object Language | Sort-Object Count -Descending)) {
        Add-Figure "Pages changed ($($language.Name))" $language.Count ""
    }
}

if ($editorRanking.Count -gt 0) {
    $mostActive = $editorRanking[0]
    Add-Figure "Most active editor" (Get-EditorLabel $mostActive.Name) "$($mostActive.Approved) approved changes"
}

# --- Top pages -------------------------------------------------------------------

$topPages = @()
if ($PagesFile) {
    $pageGroups = if ($PerLanguage) { $pageRows | Group-Object { "$($_.Path)|$($_.Language)" } } else { $pageRows | Group-Object Path }
    $ranked = @($pageGroups | ForEach-Object {
        $rows = @($_.Group)
        [PSCustomObject]@{
            Page               = "$($rows[0].Page)"
            Languages          = (($rows | ForEach-Object { $_.Language } | Sort-Object -Unique) -join ", ")
            "Approved changes" = Get-Sum $rows "Approved changes"
            "Page edits"       = Get-Sum $rows "Page edits"
            "Component edits"  = Get-Sum $rows "Component edits"
            Status             = if (@($rows | Where-Object { $_.Status -eq "New" }).Count -gt 0) { "New" } else { "Updated" }
            Path               = "$($rows[0].Path)"
        }
    } | Sort-Object @{ Expression = "Approved changes"; Descending = $true }, Page)

    $rank = 0
    $topPages = @($ranked | Select-Object -First $Top | ForEach-Object {
        $rank++
        [PSCustomObject]@{
            Rank               = $rank
            Page               = $_.Page
            Languages          = $_.Languages
            "Approved changes" = $_."Approved changes"
            "Page edits"       = $_."Page edits"
            "Component edits"  = $_."Component edits"
            Status             = $_.Status
            Path               = $_.Path
        }
    })

    $mostPageEdits = $ranked | Sort-Object "Page edits" -Descending | Select-Object -First 1
    if ($mostPageEdits) { Add-Figure "Page with most page edits" $mostPageEdits.Page "$($mostPageEdits.'Page edits') edits of the page item itself" }
}

# --- Top editors -----------------------------------------------------------------

$rank = 0
$topEditorRows = @($editorRanking | Select-Object -First $TopEditors | ForEach-Object {
    $rank++
    [PSCustomObject]@{
        Rank               = $rank
        Editor             = Get-EditorLabel $_.Name
        "Approved changes" = $_.Approved
        "Page edits"       = $_.PageEdits
        "Component edits"  = $_.CompEdits
        "Pages touched"    = $_.Touched
        "Busiest month"    = $_.Busiest
        "Active days"      = $_.Days
    }
})

# --- Timing ----------------------------------------------------------------------

$perMonth = @(); $perWeekday = @(); $perHour = @()
if ($dated.Count -gt 0) {
    $perMonth = @($dated | Group-Object { $_.Date.ToString("yyyy-MM") } | Sort-Object Name | ForEach-Object {
        [PSCustomObject]@{ Month = $_.Name; Changes = $_.Count }
    })
    $weekdayOrder = @("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
    $perWeekday = @($dated | Group-Object { "$($_.Date.DayOfWeek)" } | Sort-Object { $weekdayOrder.IndexOf($_.Name) } | ForEach-Object {
        [PSCustomObject]@{ Weekday = $_.Name; Changes = $_.Count }
    })
    $perHour = @($dated | Group-Object { $_.Date.Hour } | Sort-Object { [int]$_.Name } | ForEach-Object {
        [PSCustomObject]@{ Hour = "{0:00}:00" -f [int]$_.Name; Changes = $_.Count }
    })
}

# --- Write the results -----------------------------------------------------------

New-Item -ItemType Directory -Force -Path $OutputFolder | Out-Null
$outputPath = (Resolve-Path -LiteralPath $OutputFolder).Path

$tables = [ordered]@{
    "key-figures" = @($figures)
    "top-pages"   = $topPages
    "top-editors" = $topEditorRows
    "per-month"   = $perMonth
    "per-weekday" = $perWeekday
    "per-hour"    = $perHour
}
foreach ($tableName in $tables.Keys) {
    $tableRows = $tables[$tableName]
    if ($tableRows.Count -gt 0) {
        $tableRows | Export-Csv -LiteralPath (Join-Path $outputPath "$tableName.csv") -NoTypeInformation -Encoding UTF8
    }
}

if ($hasImportExcel) {
    $xlsx = Join-Path $outputPath "wrapped.xlsx"
    if (Test-Path -LiteralPath $xlsx) { Remove-Item -LiteralPath $xlsx }
    foreach ($tableName in $tables.Keys) {
        $tableRows = $tables[$tableName]
        if ($tableRows.Count -gt 0) { $tableRows | Export-Excel -Path $xlsx -WorksheetName $tableName -AutoSize -BoldTopRow -FreezeTopRow }
    }
}

# Markdown summary
function ConvertTo-MarkdownTable {
    param([object[]]$rows)
    if ($rows.Count -eq 0) { return "" }
    $columns = @($rows[0].PSObject.Properties.Name)
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add("| " + ($columns -join " | ") + " |")
    $lines.Add("|" + (($columns | ForEach-Object { "---" }) -join "|") + "|")
    foreach ($row in $rows) {
        $lines.Add("| " + (($columns | ForEach-Object { ("$($row.$_)" -replace "\|", "/") }) -join " | ") + " |")
    }
    return ($lines -join "`n")
}

$sources = (@($PagesFile, $EditorsFile, $LogFile) | Where-Object { $_ } | ForEach-Object { Split-Path $_ -Leaf }) -join ", "
$markdown = [System.Collections.Generic.List[string]]::new()
$markdown.Add("# Content wrapped")
$markdown.Add("")
$markdown.Add("Generated $(Get-Date -Format 'yyyy-MM-dd HH:mm') from: $sources.")
if ($Anonymize) { $markdown.Add("Editor names are anonymised.") }
$markdown.Add("")
$markdown.Add("## Key figures")
$markdown.Add("")
$markdown.Add((ConvertTo-MarkdownTable @($figures)))
$sections = @(
    @{ Title = "Top $Top pages"; Rows = $topPages },
    @{ Title = "Top $TopEditors editors"; Rows = $topEditorRows },
    @{ Title = "Changes per month"; Rows = $perMonth },
    @{ Title = "Changes per weekday"; Rows = $perWeekday },
    @{ Title = "Changes per hour"; Rows = $perHour }
)
foreach ($section in $sections) {
    if ($section.Rows.Count -eq 0) { continue }
    $markdown.Add("")
    $markdown.Add("## $($section.Title)")
    $markdown.Add("")
    $markdown.Add((ConvertTo-MarkdownTable $section.Rows))
}
$markdown.Add("")
[System.IO.File]::WriteAllText((Join-Path $outputPath "wrapped-summary.md"), ($markdown -join "`n"), [System.Text.UTF8Encoding]::new($false))

# Console output
""
"Key figures"
$figures | Format-Table -AutoSize | Out-String -Width 200
if ($topPages.Count -gt 0) {
    "Top $Top pages"
    $topPages | Select-Object Rank, Page, Languages, "Approved changes", "Page edits", "Component edits" | Format-Table -AutoSize | Out-String -Width 200
}
if ($topEditorRows.Count -gt 0) {
    "Top $TopEditors editors"
    $topEditorRows | Format-Table -AutoSize | Out-String -Width 200
}
"Results written to $outputPath"
if (-not $LogFile) { "Tip: add the 'One row per approval' export (-LogFile) for totals and timing." }

if ($interactive) {
    if ($IsWindows -or $PSVersionTable.PSVersion.Major -le 5) { Invoke-Item -LiteralPath $outputPath }
    Read-Host "Press Enter to close"
}
