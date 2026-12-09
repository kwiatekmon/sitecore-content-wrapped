## Sitecore content wrapped
## Lists the editorial changes approved in workflow during a date range, the pages they belong to,
## and the editors who made them.
## Source: the WorkflowHistory table of the master database.
## A change to a component datasource counts for every page whose layout uses that datasource.
## Runs in Sitecore PowerShell Extensions on Sitecore XP, XM and XM Cloud.
## https://github.com/kwiatekmon/sitecore-content-wrapped (MIT license)

# --- Settings you may want to change -------------------------------------------

# Default values for the dialog.
$rootPathInput = "/sitecore/content"
$excludeUsers  = ""
$excludePaths  = ""

# Optional: public URLs in the report. Set the path of the site's home item and the base URL
# per language. Leave $homePath empty to skip the URL column.
# Example:
#   $homePath = "/sitecore/content/MySite/Home"
#   $urlBases = @{ en = "https://www.example.com/en/"; de = "https://www.example.com/de/" }
$homePath = ""
$urlBases = @{}

# Optional: IDs of workflow states that delete the item (for example the approved state of a
# deletion workflow). Approvals into these states count as deletions.
# Items deleted without workflow are found through the recycle bin (Archive table) instead.
$deletionStateIds = @()

# --- Dialog --------------------------------------------------------------------

$database = Get-Database -Name "master"

$today      = [datetime]::Today
$fromDate   = New-Object DateTime ($today.Year, 1, 1)
$toDate     = $today
$reportType = "pages"

$dialogResult = Read-Variable `
    -Parameters `
        @{ Name = "fromDate"; Title = "From"; Editor = "date" },
        @{ Name = "toDate"; Title = "To (inclusive)"; Editor = "date" },
        @{ Name = "rootPathInput"; Title = "Items under (path)"; Tooltip = "For example /sitecore/content/MySite or /sitecore/media library/MySite" },
        @{ Name = "reportType"; Title = "Report"; Editor = "radio"; Options = [ordered]@{ "One row per page" = "pages"; "One row per editor" = "editors"; "One row per approval" = "log" } },
        @{ Name = "excludeUsers"; Title = "Exclude users"; Tooltip = "Comma-separated account names, for example sitecore\admin" },
        @{ Name = "excludePaths"; Title = "Exclude paths"; Lines = 4; Tooltip = "One path per line. Changes to these items and everything below them are not counted. Use it for content that scheduled tasks or imports maintain." } `
    -Description "Counts the versions approved in workflow in the chosen period. Changes to components count for the pages that use them." `
    -Title "Content wrapped" `
    -OkButtonName "Run" `
    -CancelButtonName "Cancel" `
    -Width 560 -Height 700

if ($dialogResult -ne "ok") { return }

$fromDate = $fromDate.Date
$toDateExclusive = $toDate.Date.AddDays(1)
$rootItem = Get-Item -Path ("master:" + $rootPathInput.Trim().TrimEnd("/")) -ErrorAction SilentlyContinue
if ($rootItem -eq $null) {
    Show-Alert "No item found at '$rootPathInput'. Check the path and run the report again."
    return
}
$rootPath = $rootItem.Paths.FullPath
$excludedUsers = @($excludeUsers -split "," | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$excludedPaths = @($excludePaths -split "\r?\n" | ForEach-Object { $_.Trim().TrimEnd("/") } | Where-Object { $_ })
$deletionStates = @($deletionStateIds | ForEach-Object { [Sitecore.Data.ID]::Parse($_).ToString() })

$layoutFieldIds = @([Sitecore.FieldIDs]::LayoutField.ToString(), [Sitecore.FieldIDs]::FinalLayoutField.ToString())

# --- Read workflow history -----------------------------------------------------

$sql = "SELECT h.ItemID, h.Language, h.Version, h.NewState, h.[User], h.[Date], a.OriginalLocation " +
       "FROM WorkflowHistory h " +
       "OUTER APPLY (SELECT TOP 1 ar.OriginalLocation FROM Archive ar WHERE ar.ItemId = h.ItemID ORDER BY ar.ArchiveDate DESC) a " +
       "WHERE h.[Date] >= @from AND h.[Date] < @to AND h.OldState <> h.NewState " +
       "ORDER BY h.[Date]"

$events = [System.Collections.Generic.List[object]]::new()
$connection = New-Object System.Data.SqlClient.SqlConnection ([System.Configuration.ConfigurationManager]::ConnectionStrings["master"].ConnectionString)
try {
    $connection.Open()
    $command = $connection.CreateCommand()
    $command.CommandText = $sql
    $command.CommandTimeout = 300
    [void]$command.Parameters.AddWithValue("@from", $fromDate)
    [void]$command.Parameters.AddWithValue("@to", $toDateExclusive)
    $reader = $command.ExecuteReader()
    while ($reader.Read()) {
        $events.Add([PSCustomObject]@{
            ItemId           = [Sitecore.Data.ID]::new($reader.GetGuid(0))
            Language         = $reader.GetString(1)
            Version          = $reader.GetInt32(2)
            NewState         = $reader.GetString(3)
            User             = $reader.GetString(4)
            Date             = $reader.GetDateTime(5)
            OriginalLocation = if ($reader.IsDBNull(6)) { "" } else { $reader.GetString(6) }
        })
    }
    $reader.Close()
}
finally {
    $connection.Close()
}

# --- Helpers -------------------------------------------------------------------

# "approved" for a final workflow state, "deleted" for a configured deletion state, "" otherwise.
$stateKinds = @{}
function Get-StateKind {
    param([string]$stateId)
    if ($stateKinds.ContainsKey($stateId)) { return $stateKinds[$stateId] }

    $kind = ""
    $parsedId = [Sitecore.Data.ID]::Null
    if ([Sitecore.Data.ID]::TryParse($stateId, [ref]$parsedId)) {
        if ($deletionStates -contains $parsedId.ToString()) { $kind = "deleted" }
        else {
            $state = $database.GetItem($parsedId)
            if ($state -ne $null -and $state["Final"] -eq "1") { $kind = "approved" }
        }
    }
    $stateKinds[$stateId] = $kind
    return $kind
}

# A page is an item with a layout (shared or final), including one inherited from standard values.
function Test-IsPage {
    param([Sitecore.Data.Items.Item]$item)
    foreach ($fieldId in $layoutFieldIds) {
        $field = $item.Fields[[Sitecore.Data.ID]::Parse($fieldId)]
        if ($field -ne $null -and -not [string]::IsNullOrWhiteSpace($field.Value)) { return $true }
    }
    return $false
}

function Test-IsUnderPath {
    param([string]$path, [string]$parentPath)
    return $path -eq $parentPath -or $path.StartsWith($parentPath + "/", [System.StringComparison]::OrdinalIgnoreCase)
}

function Test-IsUnderRoot {
    param([string]$path)
    return Test-IsUnderPath $path $rootPath
}

function Test-IsExcluded {
    param([string]$path)
    foreach ($excluded in $excludedPaths) {
        if (Test-IsUnderPath $path $excluded) { return $true }
    }
    return $false
}

# Returns the IDs of the pages under the root that show the item: the item itself if it is a page,
# otherwise the pages whose layout references it, otherwise its nearest page ancestor (local datasources).
$pageCache = @{}
function Get-PageIds {
    param([Sitecore.Data.Items.Item]$item)
    $key = $item.ID.ToString()
    $language = $item.Language.Name
    $cacheKey = "$key|$language"
    if ($pageCache.ContainsKey($cacheKey)) { return ,$pageCache[$cacheKey] }

    $pageIds = [System.Collections.Generic.List[string]]::new()
    if (Test-IsPage $item) {
        if (Test-IsUnderRoot $item.Paths.FullPath) { $pageIds.Add($key) }
    }
    else {
        foreach ($link in [Sitecore.Globals]::LinkDatabase.GetReferrers($item)) {
            if ($link.SourceDatabaseName -ne "master") { continue }
            if ($layoutFieldIds -notcontains $link.SourceFieldID.ToString()) { continue }
            if ($link.SourceItemLanguage -ne $null -and $link.SourceItemLanguage.Name -and $link.SourceItemLanguage.Name -ne $language) { continue }
            $source = $database.GetItem($link.SourceItemID)
            if ($source -eq $null -or -not (Test-IsUnderRoot $source.Paths.FullPath)) { continue }
            $sourceKey = $source.ID.ToString()
            if (-not $pageIds.Contains($sourceKey)) { $pageIds.Add($sourceKey) }
        }
        if ($pageIds.Count -eq 0) {
            $parent = $item.Parent
            while ($parent -ne $null -and (Test-IsUnderRoot $parent.Paths.FullPath)) {
                if (Test-IsPage $parent) { $pageIds.Add($parent.ID.ToString()); break }
                $parent = $parent.Parent
            }
        }
    }
    $pageCache[$cacheKey] = $pageIds
    return ,$pageIds
}

$editorNames = @{}
function Get-EditorName {
    param([string]$userName)
    if ($editorNames.ContainsKey($userName)) { return $editorNames[$userName] }
    $name = $userName
    try {
        $user = [Sitecore.Security.Accounts.User]::FromName($userName, $false)
        if ($user -ne $null -and $user.Profile -ne $null -and $user.Profile.FullName) { $name = $user.Profile.FullName }
    }
    catch { }
    $editorNames[$userName] = $name
    return $name
}

# Builds a public URL from display names below $homePath. Returns "" when no base URL is set.
function Get-PageUrl {
    param([Sitecore.Data.Items.Item]$page, [string]$language)
    if (-not $homePath) { return "" }
    $base = $urlBases[$language]
    if (-not $base) { return "" }
    if ($page.Paths.FullPath -eq $homePath) { return $base }
    if (-not $page.Paths.FullPath.StartsWith($homePath + "/", [System.StringComparison]::OrdinalIgnoreCase)) { return "" }

    $segments = [System.Collections.Generic.List[string]]::new()
    $current = $page
    while ($current -ne $null -and $current.Paths.FullPath.Length -gt $homePath.Length) {
        $name = if ([string]::IsNullOrEmpty($current.DisplayName)) { $current.Name } else { $current.DisplayName }
        $segments.Insert(0, ($name -replace ' ', '-'))
        $current = $current.Parent
    }
    return $base + ($segments -join "/") + "/"
}

function Get-PageInfo {
    param([string]$pageId, [string]$language)
    $page = $database.GetItem([Sitecore.Data.ID]::Parse($pageId), [Sitecore.Globalization.Language]::Parse($language))
    $firstVersion = $database.GetItem($page.ID, $page.Language, [Sitecore.Data.Version]::Parse(1))
    $created = if ($firstVersion -ne $null) { $firstVersion.Statistics.Created } else { [datetime]::MinValue }
    return [PSCustomObject]@{
        Name  = if ([string]::IsNullOrEmpty($page.DisplayName)) { $page.Name } else { $page.DisplayName }
        Path  = $page.Paths.FullPath
        Url   = Get-PageUrl $page $language
        IsNew = $created -ge $fromDate -and $created -lt $toDateExclusive
    }
}

# --- Classify each approval ----------------------------------------------------

$changes = [System.Collections.Generic.List[object]]::new()
$index = 0
foreach ($entry in $events) {
    $index++
    if ($index % 200 -eq 0) {
        Write-Progress -Activity "Checking workflow history (all items, filtered by path afterwards)" -Status "Entry $index of $($events.Count)" -PercentComplete ($index * 100 / $events.Count)
    }
    if ($excludedUsers -contains $entry.User) { continue }
    $kind = Get-StateKind $entry.NewState
    if (-not $kind) { continue }

    $item = $database.GetItem($entry.ItemId, [Sitecore.Globalization.Language]::Parse($entry.Language))
    if ($kind -eq "deleted" -or $item -eq $null) {
        if (-not $entry.OriginalLocation -or -not (Test-IsUnderRoot $entry.OriginalLocation) -or (Test-IsExcluded $entry.OriginalLocation)) { continue }
        $changes.Add([PSCustomObject]@{ Entry = $entry; Kind = "Deleted"; ItemPath = $entry.OriginalLocation; PageIds = @() })
        continue
    }
    if (Test-IsExcluded $item.Paths.FullPath) { continue }

    $pageIds = Get-PageIds $item
    if ($pageIds.Count -gt 0) {
        $kindName = if ($pageIds.Count -eq 1 -and $pageIds[0] -eq $item.ID.ToString()) { "Page" } else { "Component" }
        $changes.Add([PSCustomObject]@{ Entry = $entry; Kind = $kindName; ItemPath = $item.Paths.FullPath; PageIds = $pageIds })
    }
    elseif (Test-IsUnderRoot $item.Paths.FullPath) {
        $itemKind = if ($item.Paths.IsMediaItem) { "Media" } else { "Shared content" }
        $changes.Add([PSCustomObject]@{ Entry = $entry; Kind = $itemKind; ItemPath = $item.Paths.FullPath; PageIds = @() })
    }
}
Write-Progress -Activity "Checking workflow history (all items, filtered by path afterwards)" -Completed

if ($changes.Count -eq 0) {
    Show-Alert "No approved changes found under $rootPath between $($fromDate.ToString('dd.MM.yyyy')) and $($toDate.ToString('dd.MM.yyyy'))."
    return
}

# --- Summary -------------------------------------------------------------------

$pageInfoCache = @{}
function Get-CachedPageInfo {
    param([string]$pageId, [string]$language)
    $key = "$pageId|$language"
    if (-not $pageInfoCache.ContainsKey($key)) { $pageInfoCache[$key] = Get-PageInfo $pageId $language }
    return $pageInfoCache[$key]
}

$pageKeys = @{}
foreach ($change in $changes) {
    foreach ($pageId in $change.PageIds) { $pageKeys["$pageId|$($change.Entry.Language)"] = $true }
}
$newPages = @($pageKeys.Keys | Where-Object { $parts = $_ -split "\|"; (Get-CachedPageInfo $parts[0] $parts[1]).IsNew }).Count
$deleted  = @($changes | Where-Object { $_.Kind -eq "Deleted" }).Count
$shared   = @($changes | Where-Object { $_.Kind -in "Shared content", "Media" }).Count
$editors  = @($changes | ForEach-Object { $_.Entry.User } | Sort-Object -Unique).Count
$months   = @($changes | Group-Object { $_.Entry.Date.ToString("yyyy-MM") } | Sort-Object Name)
$perMonth = ($months | ForEach-Object { "$($_.Name): $($_.Count)" }) -join ", "
$busiest  = $months | Sort-Object Count -Descending | Select-Object -First 1

$summary = "$($fromDate.ToString('dd.MM.yyyy')) to $($toDate.ToString('dd.MM.yyyy')), items under $rootPath. " +
    "$($changes.Count) approved changes by $editors editors. " +
    "$($pageKeys.Count) pages changed (counted per language), $newPages of them new. " +
    "$deleted items deleted, $shared changes to content that is on no page. " +
    "Busiest month: $($busiest.Name) with $($busiest.Count) changes. " +
    "Per month: $perMonth." +
    $(if ($excludedPaths.Count -gt 0) { " Not counted: $($excludedPaths -join ', ')." } else { "" })

# --- Output: one row per approval ----------------------------------------------

if ($reportType -eq "log") {
    $rows = foreach ($change in $changes) {
        $pages = @($change.PageIds | ForEach-Object { Get-CachedPageInfo $_ $change.Entry.Language })
        [PSCustomObject]@{
            "Date"         = $change.Entry.Date.ToString("yyyy-MM-dd HH:mm")
            "Language"     = $change.Entry.Language
            "Change"       = $change.Kind
            "Page"         = ($pages | ForEach-Object { $_.Name }) -join "; "
            "URL"          = ($pages | ForEach-Object { $_.Url } | Where-Object { $_ }) -join "; "
            "Changed item" = $change.ItemPath
            "Version"      = $change.Entry.Version
            "Editor"       = Get-EditorName $change.Entry.User
        }
    }
    $rows | Show-ListView `
        -Title "Content changes (one row per approval)" `
        -InfoTitle "Content wrapped" `
        -InfoDescription $summary `
        -PageSize 100 `
        -Property "Date", "Language", "Change", "Page", "URL", "Changed item", "Version", "Editor"
    return
}

# --- Output: one row per editor ------------------------------------------------

if ($reportType -eq "editors") {
    $rows = foreach ($group in ($changes | Group-Object { $_.Entry.User })) {
        $editorPages = @{}
        foreach ($change in $group.Group) {
            foreach ($pageId in $change.PageIds) { $editorPages["$pageId|$($change.Entry.Language)"] = $true }
        }
        $topMonth = $group.Group | Group-Object { $_.Entry.Date.ToString("yyyy-MM") } | Sort-Object Count -Descending | Select-Object -First 1
        $dates = @($group.Group | ForEach-Object { $_.Entry.Date } | Sort-Object)
        [PSCustomObject]@{
            "Editor"           = Get-EditorName $group.Name
            "Account"          = $group.Name
            "Approved changes" = $group.Count
            "Page edits"       = @($group.Group | Where-Object { $_.Kind -eq "Page" }).Count
            "Component edits"  = @($group.Group | Where-Object { $_.Kind -eq "Component" }).Count
            "Other"            = @($group.Group | Where-Object { $_.Kind -notin "Page", "Component" }).Count
            "Pages touched"    = $editorPages.Count
            "Busiest month"    = "$($topMonth.Name) ($($topMonth.Count))"
            "Active days"      = @($dates | ForEach-Object { $_.Date } | Sort-Object -Unique).Count
            "First change"     = $dates[0].ToString("yyyy-MM-dd")
            "Last change"      = $dates[-1].ToString("yyyy-MM-dd")
        }
    }
    $rows | Sort-Object @{ Expression = "Approved changes"; Descending = $true } | Show-ListView `
        -Title "Content changes (one row per editor)" `
        -InfoTitle "Content wrapped" `
        -InfoDescription $summary `
        -PageSize 100 `
        -Property "Editor", "Account", "Approved changes", "Page edits", "Component edits", "Other", "Pages touched", "Busiest month", "Active days", "First change", "Last change"
    return
}

# --- Output: one row per page --------------------------------------------------

$groups = @{}
foreach ($change in $changes) {
    $keys = if ($change.PageIds.Count -gt 0) {
        @($change.PageIds | ForEach-Object { "page|$_|$($change.Entry.Language)" })
    } else {
        @("item|$($change.ItemPath)|$($change.Entry.Language)")
    }
    foreach ($key in $keys) {
        if (-not $groups.ContainsKey($key)) { $groups[$key] = [System.Collections.Generic.List[object]]::new() }
        $groups[$key].Add($change)
    }
}

$rows = foreach ($key in $groups.Keys) {
    $parts = $key -split "\|"
    $group = $groups[$key]
    $language = $parts[2]
    $dates = @($group | ForEach-Object { $_.Entry.Date } | Sort-Object)

    if ($parts[0] -eq "page") {
        $info = Get-CachedPageInfo $parts[1] $language
        $status = if ($info.IsNew) { "New" } else { "Updated" }
        $name = $info.Name; $url = $info.Url; $path = $info.Path
    }
    else {
        $status = $group[0].Kind
        $name = ($parts[1] -split "/")[-1]; $url = ""; $path = $parts[1]
    }

    [PSCustomObject]@{
        "Page"              = $name
        "Language"          = $language
        "Status"            = $status
        "Approved changes"  = $group.Count
        "Page edits"        = @($group | Where-Object { $_.Kind -eq "Page" }).Count
        "Component edits"   = @($group | Where-Object { $_.Kind -eq "Component" }).Count
        "First change"      = $dates[0].ToString("yyyy-MM-dd")
        "Last change"       = $dates[-1].ToString("yyyy-MM-dd")
        "Editors"           = (($group | ForEach-Object { Get-EditorName $_.Entry.User } | Sort-Object -Unique) -join ", ")
        "URL"               = $url
        "Path"              = $path
    }
}

$rows | Sort-Object @{ Expression = "Approved changes"; Descending = $true }, "Page" | Show-ListView `
    -Title "Content changes (one row per page)" `
    -InfoTitle "Content wrapped" `
    -InfoDescription $summary `
    -PageSize 100 `
    -Property "Page", "Language", "Status", "Approved changes", "Page edits", "Component edits", "First change", "Last change", "Editors", "URL", "Path"
