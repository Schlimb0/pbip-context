@echo off
rem ==========================================================================
rem  PBIP_Context.cmd
rem  Drop this file into a Power BI Project (.pbip) folder and run it.
rem  It writes PBIP_Context.txt: a file list plus the full text of every
rem  readable project file (PBIR report, TMDL/BIM semantic model, etc.) so an
rem  AI assistant can read the whole project as one document.
rem
rem  It starts with a DATA SOURCES section describing where every table's
rem  data comes from: connector (SQL, Excel, SharePoint, web...), server /
rem  file path / URL, navigation, parameters, storage mode (Import,
rem  DirectQuery, Direct Lake...), calculated tables and incremental refresh.
rem
rem  Everything except the data itself is included. Embedded "Enter Data"
rem  rows are replaced by their row count and column names. Report visuals,
rem  pages and bookmarks are reduced to their logic (fields, sorts, filters);
rem  layout, positions, formatting and themes are left out.
rem ==========================================================================
setlocal

powershell -NoProfile -ExecutionPolicy Bypass -Command "& { $s=[IO.File]::ReadAllText('%~f0'); $i=$s.IndexOf('#PS'+'START'); & ([scriptblock]::Create($s.Substring($i))) -Root '%~dp0' -Self '%~nx0' }"

echo.
if /i not "%~1"=="/nopause" pause
endlocal
exit /b 0

#PSSTART
param([string]$Root, [string]$Self)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Web.Extensions

$Root     = $Root.TrimEnd('\')
$outName  = 'PBIP_Context.txt'
$outPath  = Join-Path $Root $outName
$exts     = '.pbip','.pbir','.pbism','.pbidataset','.pbivis','.json','.tmdl','.bim','.platform','.dax','.m','.pq','.md','.txt','.xml','.yaml','.yml'
$skipDirs = '.pbi','.git','node_modules'

function Test-InSkippedDir([string]$rel) {
    $segs = $rel.Split('\')
    for ($i = 0; $i -lt $segs.Length - 1; $i++) {
        if ($skipDirs -contains $segs[$i].ToLower()) { return $true }
    }
    return $false
}

# Decode an Enter Data blob (base64 + deflate + JSON rows) and describe its
# shape only: row count and column names. The values themselves are left out.
function Get-DataSummary([string]$b64, [string]$after) {
    $bytes = [Convert]::FromBase64String($b64)
    $ms = New-Object IO.MemoryStream (,$bytes)
    $ds = New-Object IO.Compression.DeflateStream($ms, [IO.Compression.CompressionMode]::Decompress)
    $sr = New-Object IO.StreamReader($ds, [Text.Encoding]::UTF8)
    $json = $sr.ReadToEnd()
    $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
    $ser.MaxJsonLength = [int]::MaxValue
    $rows = @($ser.DeserializeObject($json))

    $names = @()
    if ($after -match '(?s)type\s+table\s*\[(.*?)\]') {
        foreach ($p in $Matches[1].Split(',')) {
            $names += (($p -split '=')[0] -replace '[#"\\]', '').Trim()
        }
    }
    $ncol = $names.Count
    foreach ($r in $rows) { $n = @($r).Count; if ($n -gt $ncol) { $ncol = $n } }
    $txt = "EMBEDDED DATA OMITTED (Enter Data table): $($rows.Count) rows, $ncol columns"
    if ($names.Count -gt 0) { $txt += ': ' + ($names -join ', ') }
    return $txt
}

# ---------------------------------------------------------------------------
# REPORT FILE SUMMARIES: visuals, pages, bookmarks and report settings are
# reduced to their logic (fields, sorts, filters, bindings). Layout, position
# and formatting are dropped.
# ---------------------------------------------------------------------------

# Path getter for parsed JSON: G $obj 'visual' 'query' 0 'field'
function G($o) {
    foreach ($k in $args) {
        if ($null -eq $o) { return $null }
        if ($k -is [int]) { $a = @($o); if ($k -lt $a.Count) { $o = $a[$k] } else { return $null } }
        else { $o = Get-JsonValue $o $k }
    }
    return $o
}

function ConvertFrom-JsonText([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return $null }
    try { return $script:Ser.DeserializeObject($s) } catch { return $null }
}

function Format-TableName([string]$n) {
    if ($n -match '^[A-Za-z_][A-Za-z0-9_]*$') { return $n }
    return "'" + $n.Replace("'", "''") + "'"
}

function Format-Literal([string]$v) {
    if ($v -match '^(-?[\d.]+)[LDM]$') { return $Matches[1] }
    return $v
}

function Format-Ent($x, [hashtable]$alias) {
    $sr = Get-JsonValue $x 'SourceRef'
    if ($null -ne $sr) {
        $en = [string](Get-JsonValue $sr 'Entity')
        if ($en) { return Format-TableName $en }
        $s = [string](Get-JsonValue $sr 'Source')
        if ($alias -and $alias.ContainsKey($s) -and $alias[$s]) { return Format-TableName $alias[$s] }
        return $s
    }
    $pv = Get-JsonValue $x 'PropertyVariationSource'
    if ($null -ne $pv) { return (Format-Ent (Get-JsonValue $pv 'Expression') $alias) + '[' + [string](Get-JsonValue $pv 'Property') + ']' }
    return '?'
}

# Turn a Power BI query expression (field reference, aggregation...) into DAX-like text
function Format-Expr($e, [hashtable]$alias) {
    if ($null -eq $e) { return '?' }
    if ($e -is [string]) { return $e }
    foreach ($k in 'Column', 'Measure') {
        $x = Get-JsonValue $e $k
        if ($null -ne $x) { return (Format-Ent (Get-JsonValue $x 'Expression') $alias) + '[' + [string](Get-JsonValue $x 'Property') + ']' }
    }
    $x = Get-JsonValue $e 'Aggregation'
    if ($null -ne $x) {
        $fns = 'Sum', 'Average', 'Count', 'Min', 'Max', 'CountDistinct', 'Median', 'StdDev', 'Variance'
        $f = [int](Get-JsonValue $x 'Function')
        $fn = if ($f -ge 0 -and $f -lt $fns.Count) { $fns[$f] } else { "Agg$f" }
        return "$fn(" + (Format-Expr (Get-JsonValue $x 'Expression') $alias) + ')'
    }
    $x = Get-JsonValue $e 'HierarchyLevel'
    if ($null -ne $x) {
        $h = G $x 'Expression' 'Hierarchy'
        $he = Get-JsonValue $h 'Expression'
        $lvl = [string](Get-JsonValue $x 'Level')
        if ($null -ne (Get-JsonValue $he 'PropertyVariationSource')) { return (Format-Ent $he $alias) + '.' + $lvl }
        return (Format-Ent $he $alias) + '[' + [string](Get-JsonValue $h 'Hierarchy') + '].' + $lvl
    }
    $x = Get-JsonValue $e 'Literal'
    if ($null -ne $x) { return Format-Literal ([string](Get-JsonValue $x 'Value')) }
    $x = Get-JsonValue $e 'Arithmetic'
    if ($null -ne $x) {
        $ops = '+', '-', '*', '/'
        $op = $ops[[int](Get-JsonValue $x 'Operator') % 4]
        return '(' + (Format-Expr (Get-JsonValue $x 'Left') $alias) + " $op " + (Format-Expr (Get-JsonValue $x 'Right') $alias) + ')'
    }
    return Short ($script:Ser.Serialize($e)) 200
}

function Format-Cond($c, [hashtable]$alias) {
    if ($null -eq $c) { return '' }
    foreach ($k in 'And', 'Or') {
        $x = Get-JsonValue $c $k
        if ($null -ne $x) { return '(' + (Format-Cond (Get-JsonValue $x 'Left') $alias) + " $($k.ToUpper()) " + (Format-Cond (Get-JsonValue $x 'Right') $alias) + ')' }
    }
    $x = Get-JsonValue $c 'Not'
    if ($null -ne $x) { return 'NOT ' + (Format-Cond (Get-JsonValue $x 'Expression') $alias) }
    $x = Get-JsonValue $c 'In'
    if ($null -ne $x) {
        $fs = (@(Get-JsonValue $x 'Expressions') | ForEach-Object { Format-Expr $_ $alias }) -join ', '
        $rows = @(Get-JsonValue $x 'Values')
        if ($rows.Count -eq 0 -or $null -eq $rows[0]) { return "$fs IN (top N / table filter)" }
        $vals = foreach ($row in $rows) {
            $r = (@($row) | ForEach-Object { Format-Expr $_ $alias }) -join ', '
            if (@($row).Count -gt 1) { "($r)" } else { $r }
        }
        return "$fs IN (" + (@($vals) -join ', ') + ')'
    }
    $x = Get-JsonValue $c 'Comparison'
    if ($null -ne $x) {
        $ops = '=', '>', '>=', '<', '<='
        $k = [int](Get-JsonValue $x 'ComparisonKind')
        $op = if ($k -ge 0 -and $k -lt $ops.Count) { $ops[$k] } else { "op$k" }
        return (Format-Expr (Get-JsonValue $x 'Left') $alias) + " $op " + (Format-Expr (Get-JsonValue $x 'Right') $alias)
    }
    foreach ($k in 'Contains', 'StartsWith', 'EndsWith') {
        $x = Get-JsonValue $c $k
        if ($null -ne $x) { return (Format-Expr (Get-JsonValue $x 'Left') $alias) + " $k " + (Format-Expr (Get-JsonValue $x 'Right') $alias) }
    }
    $x = Get-JsonValue $c 'Between'
    if ($null -ne $x) { return (Format-Expr (Get-JsonValue $x 'Expression') $alias) + ' BETWEEN ' + (Format-Expr (Get-JsonValue $x 'LowerBound') $alias) + ' AND ' + (Format-Expr (Get-JsonValue $x 'UpperBound') $alias) }
    return Short ($script:Ser.Serialize($c)) 300
}

function Get-AliasMap($q) {
    $alias = @{}
    foreach ($fr in @(Get-JsonValue $q 'From')) {
        if ($null -ne $fr) { $alias[[string](Get-JsonValue $fr 'Name')] = [string](Get-JsonValue $fr 'Entity') }
    }
    return $alias
}

# One filter (filterConfig.filters[] in PBIR, or a legacy filters entry) -> text
function Format-Filter($f) {
    $field = Get-JsonValue $f 'field'; if ($null -eq $field) { $field = Get-JsonValue $f 'expression' }
    $txt = (Format-Expr $field @{})
    $type = [string](Get-JsonValue $f 'type')
    if ($type) { $txt += " ($type)" }
    $flt = Get-JsonValue $f 'filter'
    $alias = Get-AliasMap $flt
    $conds = @(foreach ($w in @(Get-JsonValue $flt 'Where')) { if ($null -ne $w) { Format-Cond (Get-JsonValue $w 'Condition') $alias } })
    if ($conds.Count -gt 0) { $txt += ': ' + ($conds -join ' AND ') } else { $txt += ': no condition set' }
    $flags = @()
    if (Get-JsonValue $f 'isHiddenInViewMode') { $flags += 'hidden from viewers' }
    if (Get-JsonValue $f 'isLockedInViewMode') { $flags += 'locked' }
    if ($flags.Count -gt 0) { $txt += ' [' + ($flags -join ', ') + ']' }
    return $txt
}

function Get-FilterLines($filters, [string]$pad, [string]$label) {
    foreach ($f in @($filters)) { if ($null -ne $f) { "$pad${label}: " + (Format-Filter $f) } }
}

# Collect field references used anywhere inside a formatting object (conditional formatting etc.)
function Get-FieldRefs($o, $acc) {
    if ($null -eq $o -or $o -is [string]) { return }
    if ($o -is [System.Collections.Generic.Dictionary[string, object]]) {
        foreach ($k in 'Column', 'Measure', 'Aggregation', 'HierarchyLevel') {
            if ($o.ContainsKey($k)) { $t = Format-Expr $o @{}; if (-not $acc.Contains($t)) { [void]$acc.Add($t) }; return }
        }
        foreach ($val in $o.Values) { Get-FieldRefs $val $acc }
    } elseif ($o -is [System.Collections.IEnumerable]) {
        foreach ($val in $o) { Get-FieldRefs $val $acc }
    }
}

function Get-TitleText($vco) {
    $t = [string](G $vco 'title' 0 'properties' 'text' 'expr' 'Literal' 'Value')
    if ($t.Length -ge 2 -and $t.StartsWith("'") -and $t.EndsWith("'")) { $t = $t.Substring(1, $t.Length - 2).Replace("''", "'") }
    return $t
}

# PBIR visual.json -> summary lines
function Get-VisualSummary($v) {
    $name = [string](Get-JsonValue $v 'name')
    $vis = Get-JsonValue $v 'visual'
    $grp = [string](Get-JsonValue $v 'parentGroupName')
    $where = ''; if ($grp) { $where = "; inside group $grp" }
    if ($null -eq $vis) {
        $vg = Get-JsonValue $v 'visualGroup'
        if ($null -ne $vg) { "Visual group: ""$(Get-JsonValue $vg 'displayName')"" (id $name$where)" } else { "Visual $name (no visual definition)" }
        return
    }
    $head = "Visual: $(Get-JsonValue $vis 'visualType')"
    $title = Get-TitleText (Get-JsonValue $vis 'visualContainerObjects')
    if ($title) { $head += " ""$title""" }
    $head += " (id $name$where)"
    if (Get-JsonValue $v 'isHidden') { $head += ' [hidden]' }
    $head
    $qs = G $vis 'query' 'queryState'
    if ($null -ne $qs) {
        foreach ($role in $qs.Keys) {
            $items = foreach ($p in @(G $qs $role 'projections')) {
                if ($null -eq $p) { continue }
                $t = Format-Expr (Get-JsonValue $p 'field') @{}
                $dn = [string](Get-JsonValue $p 'displayName')
                if ($dn) { $t += " as ""$dn""" }
                if ((Get-JsonValue $p 'active') -eq $false) { $t += ' (inactive)' }
                $t
            }
            if (@($items).Count -gt 0) { "  ${role}: " + (@($items) -join ', ') }
        }
    }
    $sorts = foreach ($s in @(G $vis 'query' 'sortDefinition' 'sort')) {
        if ($null -ne $s) { (Format-Expr (Get-JsonValue $s 'field') @{}) + ' ' + [string](Get-JsonValue $s 'direction') }
    }
    if (@($sorts).Count -gt 0) { '  Sort: ' + (@($sorts) -join ', ') }
    Get-FilterLines (G $v 'filterConfig' 'filters') '  ' 'Visual filter'
    $refs = New-Object System.Collections.ArrayList
    Get-FieldRefs (Get-JsonValue $vis 'objects') $refs
    Get-FieldRefs (Get-JsonValue $vis 'visualContainerObjects') $refs
    if ($refs.Count -gt 0) { '  Formatting driven by fields: ' + ($refs -join ', ') }
    if ((Get-JsonValue $vis 'drillFilterOtherVisuals') -eq $false) { '  Drill does not filter other visuals' }
}

# PBIR page.json -> summary lines
function Get-PageSummary($p) {
    $head = "Page: ""$(Get-JsonValue $p 'displayName')"" (id $(Get-JsonValue $p 'name'))"
    if ([string](Get-JsonValue $p 'visibility') -eq 'HiddenInViewMode') { $head += ' [hidden]' }
    $head
    $pb = Get-JsonValue $p 'pageBinding'
    if ($null -ne $pb) {
        $fields = foreach ($pp in @(Get-JsonValue $pb 'parameters')) { if ($null -ne $pp) { Format-Expr (Get-JsonValue $pp 'fieldExpr') @{} } }
        $txt = "  Page type: $(Get-JsonValue $pb 'type')"
        $sc = [string](Get-JsonValue $pb 'referenceScope'); if ($sc) { $txt += " (scope: $sc)" }
        if (@($fields).Count -gt 0) { $txt += '; fields: ' + (@($fields) -join ', ') }
        $txt
    }
    Get-FilterLines (G $p 'filterConfig' 'filters') '  ' 'Page filter'
}

# PBIR definition\report.json -> summary lines
function Get-ReportSummary($r) {
    'Report-level settings (formatting omitted):'
    $tc = Get-JsonValue $r 'themeCollection'
    foreach ($k in 'baseTheme', 'customTheme') {
        $t = Get-JsonValue $tc $k
        if ($null -ne $t) { "  ${k}: $(Get-JsonValue $t 'name')" }
    }
    Get-FilterLines (G $r 'filterConfig' 'filters') '  ' 'Report filter (all pages)'
    $set = Get-JsonValue $r 'settings'
    if ($null -ne $set) {
        $pairs = foreach ($k in $set.Keys) { if ($set[$k] -is [string] -or $set[$k] -is [bool] -or $set[$k] -is [int]) { "$k=$($set[$k])" } }
        if (@($pairs).Count -gt 0) { '  Settings: ' + (@($pairs) -join '; ') }
    }
}

# PBIR *.bookmark.json -> summary lines
function Get-BookmarkSummary($b) {
    "Bookmark: ""$(Get-JsonValue $b 'displayName')"" (id $(Get-JsonValue $b 'name'))"
    $es = Get-JsonValue $b 'explorationState'
    $pg = [string](Get-JsonValue $es 'activeSection'); if ($pg) { "  Opens page: $pg" }
    $o = Get-JsonValue $b 'options'
    if ($null -ne $o) {
        $flags = @()
        if (Get-JsonValue $o 'suppressData') { $flags += 'does not capture data/filters' }
        if (Get-JsonValue $o 'suppressDisplay') { $flags += 'does not capture display state' }
        if (Get-JsonValue $o 'suppressActiveSection') { $flags += 'does not change page' }
        if (Get-JsonValue $o 'applyOnlyToTargetVisuals') { $flags += 'applies only to selected visuals: ' + (@(Get-JsonValue $o 'targetVisualNames') -join ', ') }
        if ($flags.Count -gt 0) { '  Options: ' + ($flags -join '; ') }
    }
    $sec = Get-JsonValue $es 'sections'
    if ($null -ne $sec) {
        foreach ($k in $sec.Keys) {
            $vc = Get-JsonValue $sec[$k] 'visualContainers'
            $hidden = @()
            if ($null -ne $vc) { foreach ($vn in $vc.Keys) { if ([string](G $vc[$vn] 'singleVisual' 'display' 'mode') -eq 'hidden') { $hidden += $vn } } }
            if ($hidden.Count -gt 0) { "  Hides visuals on page ${k}: " + ($hidden -join ', ') }
        }
    }
}

# Legacy single-file report.json (has "sections") -> summary lines
function Get-LegacyReportSummary($r) {
    'Legacy report.json (layout and formatting omitted):'
    Get-FilterLines (ConvertFrom-JsonText ([string](Get-JsonValue $r 'filters'))) '  ' 'Report filter (all pages)'
    foreach ($sec in @(Get-JsonValue $r 'sections')) {
        if ($null -eq $sec) { continue }
        ''
        $head = "Page: ""$(Get-JsonValue $sec 'displayName')"" (id $(Get-JsonValue $sec 'name'))"
        $sc = ConvertFrom-JsonText ([string](Get-JsonValue $sec 'config'))
        if ([string](Get-JsonValue $sc 'visibility') -eq '1') { $head += ' [hidden]' }
        $head
        Get-FilterLines (ConvertFrom-JsonText ([string](Get-JsonValue $sec 'filters'))) '  ' 'Page filter'
        foreach ($vc in @(Get-JsonValue $sec 'visualContainers')) {
            if ($null -eq $vc) { continue }
            $c = ConvertFrom-JsonText ([string](Get-JsonValue $vc 'config'))
            $sv = Get-JsonValue $c 'singleVisual'
            if ($null -eq $sv) {
                $g = G $c 'singleVisualGroup' 'displayName'
                if ($g) { "  Visual group: ""$g""" }
                continue
            }
            $head = "  Visual: $(Get-JsonValue $sv 'visualType')"
            $title = Get-TitleText (Get-JsonValue $sv 'vcObjects')
            if ($title) { $head += " ""$title""" }
            $head += " (id $(Get-JsonValue $c 'name'))"
            $head
            $pj = Get-JsonValue $sv 'projections'
            if ($null -ne $pj) {
                foreach ($role in $pj.Keys) {
                    $refs = foreach ($p in @($pj[$role])) { if ($null -ne $p) { [string](Get-JsonValue $p 'queryRef') } }
                    if (@($refs).Count -gt 0) { "    ${role}: " + (@($refs) -join ', ') }
                }
            }
            $pq = Get-JsonValue $sv 'prototypeQuery'
            $alias = Get-AliasMap $pq
            $sorts = foreach ($o in @(Get-JsonValue $pq 'OrderBy')) {
                if ($null -ne $o) { (Format-Expr (Get-JsonValue $o 'Expression') $alias) + ' ' + $(if ((Get-JsonValue $o 'Direction') -eq 2) { 'Descending' } else { 'Ascending' }) }
            }
            if (@($sorts).Count -gt 0) { '    Sort: ' + (@($sorts) -join ', ') }
            Get-FilterLines (ConvertFrom-JsonText ([string](Get-JsonValue $vc 'filters'))) '    ' 'Visual filter'
            $fr = New-Object System.Collections.ArrayList
            Get-FieldRefs (Get-JsonValue $sv 'objects') $fr
            Get-FieldRefs (Get-JsonValue $sv 'vcObjects') $fr
            if ($fr.Count -gt 0) { '    Formatting driven by fields: ' + ($fr -join ', ') }
        }
    }
}

# Decide how a file is written to the context file.
# Returns $null to include the full text, otherwise @{ Note; Text }.
function Get-FileSummary($item) {
    $low = $item.Rel.ToLower()
    $name = $item.File.Name.ToLower()
    $ext = $item.File.Extension.ToLower()
    if ($ext -ne '.json') { return $null }
    if ($name -eq 'diagramlayout.json') { return @{ Note = 'model diagram layout - omitted'; Text = '' } }
    if ($low -match '(^|\\)staticresources\\') { return @{ Note = 'theme / static resource (formatting only) - omitted'; Text = '' } }
    if ($name -eq 'mobile.json') { return @{ Note = 'mobile layout - omitted'; Text = '' } }
    $kind = $null
    if ($name -eq 'visual.json') { $kind = 'visual' }
    elseif ($name -eq 'page.json' -and $low.Contains('\pages\')) { $kind = 'page' }
    elseif ($name.EndsWith('.bookmark.json')) { $kind = 'bookmark' }
    elseif ($name -eq 'report.json') { $kind = 'report' }
    if ($null -eq $kind) { return $null }
    $o = ConvertFrom-JsonText ([IO.File]::ReadAllText($item.File.FullName))
    if ($null -eq $o) { return $null }
    try {
        switch ($kind) {
            'visual'   { $lines = @(Get-VisualSummary $o); $note = 'visual summarised: fields, sorts, filters; layout and formatting omitted' }
            'page'     { $lines = @(Get-PageSummary $o); $note = 'page summarised; layout and formatting omitted' }
            'bookmark' { $lines = @(Get-BookmarkSummary $o); $note = 'bookmark summarised' }
            'report'   {
                if ($null -ne (Get-JsonValue $o 'sections')) { $lines = @(Get-LegacyReportSummary $o); $note = 'legacy report summarised: pages, visuals, filters; layout and formatting omitted' }
                else { $lines = @(Get-ReportSummary $o); $note = 'report settings summarised; formatting omitted' }
            }
        }
    } catch { return $null }
    return @{ Note = $note; Text = ($lines -join "`r`n") }
}

# ---------------------------------------------------------------------------
# DATA SOURCE ANALYSIS: works out where every table's data comes from
# (connector, server/file/URL, navigation, parameters, storage mode, etc.)
# ---------------------------------------------------------------------------
$script:Ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$script:Ser.MaxJsonLength = [int]::MaxValue

# Friendly names for common Power Query source functions
$script:Labels = @{
    'Sql.Database'='SQL Server / Azure SQL database'; 'Sql.Databases'='SQL Server / Azure SQL server'
    'Excel.Workbook'='Excel workbook'; 'Excel.CurrentWorkbook'='Excel (current workbook)'
    'Csv.Document'='CSV / text file'; 'File.Contents'='Local or network file'
    'Folder.Files'='Folder of files'; 'Folder.Contents'='Folder of files'
    'SharePoint.Files'='SharePoint / OneDrive files'; 'SharePoint.Contents'='SharePoint / OneDrive folder'; 'SharePoint.Tables'='SharePoint list'
    'Web.Contents'='Web / REST API'; 'Web.Page'='Web page'; 'Web.BrowserContents'='Web page'
    'OData.Feed'='OData feed'; 'Odbc.DataSource'='ODBC data source'; 'Odbc.Query'='ODBC query'; 'OleDb.DataSource'='OLE DB data source'
    'Oracle.Database'='Oracle database'; 'PostgreSQL.Database'='PostgreSQL database'; 'MySQL.Database'='MySQL database'
    'Teradata.Database'='Teradata database'; 'DB2.Database'='IBM Db2 database'; 'Sybase.Database'='Sybase database'
    'Snowflake.Databases'='Snowflake'; 'GoogleBigQuery.Database'='Google BigQuery'; 'AmazonRedshift.Database'='Amazon Redshift'
    'Databricks.Catalogs'='Databricks'; 'Databricks.Query'='Databricks'; 'DatabricksMultiCloud.Catalogs'='Databricks'
    'AzureStorage.Blobs'='Azure Blob Storage'; 'AzureStorage.DataLake'='Azure Data Lake Storage'; 'AzureStorage.Tables'='Azure Table Storage'
    'AzureDataExplorer.Contents'='Azure Data Explorer (Kusto)'; 'Kusto.Contents'='Azure Data Explorer (Kusto)'
    'AnalysisServices.Database'='Analysis Services / Power BI semantic model'; 'AnalysisServices.Databases'='Analysis Services / Power BI semantic model'
    'PowerPlatform.Dataflows'='Power Platform dataflow'; 'PowerBI.Dataflows'='Power BI dataflow'
    'Lakehouse.Contents'='Fabric Lakehouse'; 'Fabric.Warehouse'='Fabric Warehouse'
    'CommonDataService.Database'='Dataverse'; 'Dataverse.Contents'='Dataverse'; 'Cds.Entities'='Dataverse (legacy connector)'
    'Salesforce.Data'='Salesforce objects'; 'Salesforce.Reports'='Salesforce reports'
    'Access.Database'='Microsoft Access database'; 'Exchange.Contents'='Microsoft Exchange'; 'ActiveDirectory.Domains'='Active Directory'
    'SapHana.Database'='SAP HANA'; 'SapBusinessWarehouse.Cubes'='SAP Business Warehouse'
    'Json.Document'='JSON'; 'Xml.Tables'='XML'; 'Xml.Document'='XML'; 'Parquet.Document'='Parquet file'; 'Pdf.Tables'='PDF file'
    'Value.NativeQuery'='Native query (hand-written query sent to the source)'
}
# Namespaces of Power Query transformation functions (not data sources)
$script:SkipNs = 'Table','List','Text','Number','Date','DateTime','DateTimeZone','Time','Duration','Record','Value','Splitter','Combiner',
    'Replacer','Comparer','Expression','Binary','Lines','Character','Byte','Int8','Int16','Int32','Int64','Single','Double','Decimal',
    'Currency','Percentage','Logical','Type','Function','Uri','Diagnostics','Cube','Error','Culture','Order','JoinKind','JoinAlgorithm',
    'JoinSide','MissingField','Occurrence','RelativePosition','QuoteStyle','ExtraValues','GroupKind','RoundingMode','Precision',
    'Compression','BinaryEncoding','BinaryOccurrence','TextEncoding','Variable','Action','Guid','Geography','Geometry','WebMethod',
    'LimitClauseKind','SqlExpression','RowExpression','ItemExpression','DirectQueryCapabilities','Access','Graph','Embedded','AccessControlKind'

function Unquote([string]$s) {
    $s = $s.Trim()
    if ($s.Length -ge 2 -and $s.StartsWith("'") -and $s.EndsWith("'")) { $s = $s.Substring(1, $s.Length - 2).Replace("''", "'") }
    elseif ($s.Length -ge 2 -and $s.StartsWith('"') -and $s.EndsWith('"')) { $s = $s.Substring(1, $s.Length - 2) }
    return $s
}

function Short([string]$s, [int]$n) {
    if ($null -eq $s) { return '' }
    $s = ($s -replace '\s+', ' ').Trim()
    $s = $s -replace '(?i)\b(password|pwd)\s*=\s*[^;"]*', '$1=***'
    if ($s.Length -gt $n) { $s = $s.Substring(0, $n) + '...' }
    return $s
}

function Get-Indent([string]$line) {
    $n = 0
    foreach ($ch in $line.ToCharArray()) {
        if ($ch -eq "`t") { $n += 4 } elseif ($ch -eq ' ') { $n += 1 } else { break }
    }
    return [int][Math]::Floor($n / 4)
}

function Get-JsonValue($d, [string]$k) {
    if ($null -ne $d -and $d -is [System.Collections.Generic.Dictionary[string, object]] -and $d.ContainsKey($k)) { return $d[$k] }
    return $null
}

function Join-Expr($v) {
    if ($null -eq $v) { return '' }
    if ($v -is [string]) { return $v }
    return ((@($v) | ForEach-Object { [string]$_ }) -join "`n")
}

# Read a multi-line TMDL expression starting at line $i (the line after "x =")
function Read-ExprBlock([string[]]$lines, [int]$i, [bool]$fenced) {
    $buf = New-Object System.Collections.ArrayList
    $j = $i
    if (-not $fenced) {
        while ($j -lt $lines.Count -and $lines[$j].Trim() -eq '') { $j++ }
        if ($j -lt $lines.Count -and $lines[$j].Trim() -eq '```') { $fenced = $true; $j++ }
    }
    if ($fenced) {
        while ($j -lt $lines.Count -and $lines[$j].Trim() -ne '```') { [void]$buf.Add($lines[$j]); $j++ }
        return @{ Text = ($buf -join "`n"); Next = ($j + 1) }
    }
    if ($j -ge $lines.Count) { return @{ Text = ''; Next = $j } }
    $ci = Get-Indent $lines[$j]
    while ($j -lt $lines.Count) {
        $l = $lines[$j]
        if ($l.Trim() -ne '' -and (Get-Indent $l) -lt $ci) { break }
        [void]$buf.Add($l); $j++
    }
    return @{ Text = ($buf -join "`n"); Next = $j }
}

function New-ExprInfo([string]$name, [string]$expr, [string]$group, [string]$kind) {
    $isParam = $expr -match 'IsParameterQuery\s*=\s*true'
    $val = ''
    if ($isParam) { $val = Short (($expr -split '\s+meta\s*\[')[0]) 150 }
    return @{ Name = $name; Expr = $expr; Group = $group; Kind = $kind; IsParam = $isParam; Value = $val }
}

function New-Table([string]$name, [string]$file) {
    return @{ Name = $name; File = $file; IsCalcGroup = $false; Partitions = (New-Object System.Collections.ArrayList); Refresh = $null }
}

# Parse one TMDL table file (tables\X.tmdl)
function Read-TmdlTable([string]$text, [string]$file) {
    $lines = $text -split "\r?\n"
    $t = New-Table $null $file
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $l = $lines[$i]; $ind = Get-Indent $l; $tr = $l.Trim()
        if (-not $t.Name -and $ind -eq 0 -and $tr -match '^table\s+(.+)$') { $t.Name = Unquote $Matches[1]; continue }
        if ($ind -ne 1) { continue }
        if ($tr -match '^calculationGroup\b') { $t.IsCalcGroup = $true; continue }
        if ($tr -match '^partition\s+(.+?)\s*=\s*(\w+)\s*$') {
            $p = @{ Name = (Unquote $Matches[1]); Type = $Matches[2]; Mode = ''; Group = ''; Source = ''; Props = @{} }
            $j = $i + 1
            while ($j -lt $lines.Count) {
                $pl = $lines[$j]; $ptr = $pl.Trim()
                if ($ptr -eq '') { $j++; continue }
                if ((Get-Indent $pl) -le $ind) { break }
                if ($ptr -match '^mode\s*:\s*(.+)$') { $p.Mode = $Matches[1].Trim() }
                elseif ($ptr -match '^queryGroup\s*:\s*(.+)$') { $p.Group = Unquote $Matches[1] }
                elseif ($ptr -match '^source\s*=\s*(.*)$') {
                    $rest = $Matches[1].Trim()
                    if ($rest -ne '' -and $rest -ne '```') { $p.Source = $rest; $j++; continue }
                    $b = Read-ExprBlock $lines ($j + 1) ($rest -eq '```')
                    $p.Source = $b.Text; $j = $b.Next; continue
                }
                elseif ($ptr -match '^(entityName|schemaName|expressionSource|dataSource|query)\s*[:=]\s*(.+)$') { $p.Props[$Matches[1]] = Unquote $Matches[2] }
                $j++
            }
            [void]$t.Partitions.Add($p); $i = $j - 1; continue
        }
        if ($tr -match '^refreshPolicy\b') {
            $rp = @{ Props = @{}; Source = '' }
            $j = $i + 1
            while ($j -lt $lines.Count) {
                $rl = $lines[$j]; $rtr = $rl.Trim()
                if ($rtr -eq '') { $j++; continue }
                if ((Get-Indent $rl) -le $ind) { break }
                if ($rtr -match '^sourceExpression\s*=\s*(.*)$') {
                    $rest = $Matches[1].Trim()
                    if ($rest -ne '' -and $rest -ne '```') { $rp.Source = $rest; $j++; continue }
                    $b = Read-ExprBlock $lines ($j + 1) ($rest -eq '```')
                    $rp.Source = $b.Text; $j = $b.Next; continue
                }
                if ($rtr -match '^(\w+)\s*:\s*(.+)$') { $rp.Props[$Matches[1]] = Unquote $Matches[2] }
                $j++
            }
            $t.Refresh = $rp; $i = $j - 1; continue
        }
    }
    if (-not $t.Name) { $t.Name = [IO.Path]::GetFileNameWithoutExtension($file) }
    return $t
}

# Parse expressions.tmdl (shared queries and parameters) into $dict
function Read-TmdlExpressions([string]$text, [hashtable]$dict) {
    $lines = $text -split "\r?\n"
    $i = 0
    while ($i -lt $lines.Count) {
        $tr = $lines[$i].Trim()
        if ((Get-Indent $lines[$i]) -eq 0 -and $tr -match '^expression\s+(.+?)\s*=\s*(.*)$') {
            $name = Unquote $Matches[1]; $rest = $Matches[2].Trim()
            if ($rest -ne '' -and $rest -ne '```') { $expr = $rest; $j = $i + 1 }
            else { $b = Read-ExprBlock $lines ($i + 1) ($rest -eq '```'); $expr = $b.Text; $j = $b.Next }
            $group = ''; $kind = ''
            while ($j -lt $lines.Count -and ($lines[$j].Trim() -eq '' -or (Get-Indent $lines[$j]) -gt 0)) {
                $x = $lines[$j].Trim()
                if ($x -match '^queryGroup\s*:\s*(.+)$') { $group = Unquote $Matches[1] }
                elseif ($x -match '^kind\s*:\s*(.+)$') { $kind = $Matches[1].Trim() }
                $j++
            }
            $dict[$name] = New-ExprInfo $name $expr $group $kind
            $i = $j; continue
        }
        $i++
    }
}

# Parse a legacy model.bim (JSON) into the same shapes as the TMDL parser
function Read-BimModel([string]$text, [string]$file, [hashtable]$dict, $tables, $legacy) {
    $o = $script:Ser.DeserializeObject($text)
    $model = Get-JsonValue $o 'model'
    foreach ($e in @(Get-JsonValue $model 'expressions')) {
        if ($null -eq $e) { continue }
        $n = [string](Get-JsonValue $e 'name')
        $dict[$n] = New-ExprInfo $n (Join-Expr (Get-JsonValue $e 'expression')) ([string](Get-JsonValue $e 'queryGroup')) ([string](Get-JsonValue $e 'kind'))
    }
    foreach ($ds in @(Get-JsonValue $model 'dataSources')) {
        if ($null -eq $ds) { continue }
        $cs = [string](Get-JsonValue $ds 'connectionString')
        if (-not $cs) {
            $cd = Get-JsonValue $ds 'connectionDetails'
            if ($null -ne $cd) { $cs = $script:Ser.Serialize((Get-JsonValue $cd 'address')); $cs = "$(Get-JsonValue $cd 'protocol') $cs" }
        }
        [void]$legacy.Add("$(Get-JsonValue $ds 'name') ($(Get-JsonValue $ds 'type')): " + (Short $cs 300))
    }
    foreach ($tb in @(Get-JsonValue $model 'tables')) {
        if ($null -eq $tb) { continue }
        $t = New-Table ([string](Get-JsonValue $tb 'name')) $file
        if ($null -ne (Get-JsonValue $tb 'calculationGroup')) { $t.IsCalcGroup = $true }
        foreach ($pt in @(Get-JsonValue $tb 'partitions')) {
            if ($null -eq $pt) { continue }
            $src = Get-JsonValue $pt 'source'
            $p = @{ Name = [string](Get-JsonValue $pt 'name'); Type = [string](Get-JsonValue $src 'type'); Mode = [string](Get-JsonValue $pt 'mode')
                    Group = [string](Get-JsonValue $pt 'queryGroup'); Source = (Join-Expr (Get-JsonValue $src 'expression')); Props = @{} }
            if (-not $p.Type) { $p.Type = 'query' }
            foreach ($k in 'entityName', 'schemaName', 'expressionSource', 'dataSource', 'query') {
                $v = Get-JsonValue $src $k
                if ($null -ne $v) { $p.Props[$k] = Join-Expr $v }
            }
            [void]$t.Partitions.Add($p)
        }
        $rp = Get-JsonValue $tb 'refreshPolicy'
        if ($null -ne $rp) {
            $t.Refresh = @{ Props = @{}; Source = (Join-Expr (Get-JsonValue $rp 'sourceExpression')) }
            foreach ($k in $rp.Keys) { if ($rp[$k] -is [string] -or $rp[$k] -is [int]) { $t.Refresh.Props[$k] = [string]$rp[$k] } }
        }
        [void]$tables.Add($t)
    }
}

# Marks which characters of an M expression are inside "string literals"
function Get-StringMask([string]$s) {
    $mask = New-Object bool[] $s.Length
    $in = $false
    for ($k = 0; $k -lt $s.Length; $k++) {
        if ($s[$k] -eq '"') {
            if ($in -and $k + 1 -lt $s.Length -and $s[$k + 1] -eq '"') { $mask[$k] = $true; $mask[$k + 1] = $true; $k++; continue }
            $mask[$k] = $true; $in = -not $in; continue
        }
        $mask[$k] = $in
    }
    return , $mask
}

function Get-CallArgs([string]$s, [bool[]]$mask, [int]$open) {
    $depth = 0
    for ($k = $open; $k -lt $s.Length; $k++) {
        if ($mask[$k]) { continue }
        $c = $s[$k]
        if ($c -eq '(') { $depth++ }
        elseif ($c -eq ')') { $depth--; if ($depth -eq 0) { return $s.Substring($open + 1, $k - $open - 1) } }
    }
    return $s.Substring($open + 1)
}

# Does M expression $m reference query/table $name?
function Test-MRef([string]$m, [bool[]]$mask, [string]$name) {
    $q = [regex]::Escape('#"' + $name.Replace('"', '""') + '"')
    $pat = $q
    if ($name -match '^[A-Za-z_][A-Za-z0-9_]*$') { $pat = '(?:' + $q + '|(?<![\w.#"\[])' + [regex]::Escape($name) + '(?![\w".]))' }
    $used = $false
    foreach ($mm in [regex]::Matches($m, $pat)) {
        if (-not $mm.Value.StartsWith('#') -and $mask[$mm.Index]) { continue }
        # a step with the same name shadows the query, so it is not a reference
        if ($m.Substring($mm.Index + $mm.Length) -match '^\s*=(?![=>])') { return $false }
        $used = $true
    }
    return $used
}

# Describe where an M (Power Query) expression gets its data. Emits text lines.
function Get-MSourceLines([string]$m, [string]$self, [string]$pad, [int]$depth, [hashtable]$seen) {
    if ([string]::IsNullOrWhiteSpace($m)) { "${pad}Source: (no query text found)"; return }
    if ($m -match 'Binary\.FromText' -and $m -match 'Binary\.Decompress') {
        "${pad}Source: Enter Data - rows typed or pasted into Power BI and stored inside the model file itself (rows omitted; row count and column names are shown with the file contents)"
        return
    }
    $m2 = (($m -split "\r?\n") | Where-Object { $_.Trim() -notmatch '^//' }) -join "`n"
    $mask = Get-StringMask $m2
    $found = 0

    # Connector / source function calls (nested calls are folded into the outer one)
    $entries = New-Object System.Collections.ArrayList
    $coveredEnd = -1
    $callRx = [regex]'(?<![\w.#"])([A-Z][A-Za-z0-9_]*(?:\.[A-Z][A-Za-z0-9_]*)+)\s*\('
    foreach ($cm in $callRx.Matches($m2)) {
        if ($mask[$cm.Index]) { continue }
        $fn = $cm.Groups[1].Value
        $label = $script:Labels[$fn]
        if (-not $label) {
            if ($script:SkipNs -contains $fn.Split('.')[0]) { continue }
            $label = 'Other connector or custom function'
        }
        $open = $cm.Index + $cm.Length - 1
        if ($cm.Index -lt $coveredEnd -and $entries.Count -gt 0) {
            $last = $entries[$entries.Count - 1]
            if (-not $last.Label.Contains($label)) { $last.Label = $last.Label + " via $label" }
            continue
        }
        $argText = Get-CallArgs $m2 $mask $open
        $coveredEnd = $open + $argText.Length + 1
        [void]$entries.Add(@{ Label = $label; Text = ("$fn(" + (Short $argText 300) + ")") })
    }
    foreach ($e in $entries) { "${pad}Source: $($e.Label) -> $($e.Text)"; $found++ }

    # Navigation steps such as Source{[Schema="dbo",Item="Sales"]}[Data]
    $navs = New-Object System.Collections.ArrayList
    foreach ($nm in ([regex]'\{\s*\[([^\[\]{}]*?=[^\[\]{}]*)\]\s*\}').Matches($m2)) {
        if ($mask[$nm.Index]) { continue }
        $v = Short $nm.Groups[1].Value 150
        if (-not $navs.Contains($v)) { [void]$navs.Add($v) }
    }
    if ($navs.Count -gt 0) { "${pad}Navigation (object picked inside the source): " + ($navs -join '  >  ') }

    # References to parameters, other queries and other tables
    $params = New-Object System.Collections.ArrayList
    foreach ($n in $script:QueryNames) {
        if ($n -ceq $self) { continue }
        if (-not (Test-MRef $m2 $mask $n)) { continue }
        if ($script:Exprs.ContainsKey($n)) {
            $e = $script:Exprs[$n]
            if ($e.IsParam) { [void]$params.Add("$n = $($e.Value)"); continue }
            "${pad}Based on query: $n"
            $found++
            if ($depth -lt 5 -and -not $seen.ContainsKey($n)) {
                $seen[$n] = 1
                Get-MSourceLines $e.Expr $n ($pad + '    ') ($depth + 1) $seen
            }
        } else {
            "${pad}Based on table: $n (see that table's entry)"
            $found++
        }
    }
    if ($params.Count -gt 0) { "${pad}Parameters used: " + ($params -join '; ') }
    if ($found -eq 0) { "${pad}Source: no external connector found - data is generated inside Power Query (e.g. #table, List.Dates)" }
}

function Get-ModeText([string]$mode) {
    switch ($mode.ToLower()) {
        ''            { 'Import (default) - data is copied into the model on refresh' }
        'import'      { 'Import - data is copied into the model on refresh' }
        'directquery' { 'DirectQuery - queried live from the source when visuals load' }
        'dual'        { 'Dual - acts as Import or DirectQuery depending on the query' }
        'directlake'  { 'Direct Lake - reads Delta tables in OneLake directly' }
        'push'        { 'Push - rows are pushed in through the API' }
        default       { $mode }
    }
}

function Get-DaxTableRefs([string]$dax, [string]$self) {
    $refs = New-Object System.Collections.ArrayList
    foreach ($n in $script:TableNames) {
        if ($n -eq $self) { continue }
        if ($dax.Contains("'" + $n.Replace("'", "''") + "'")) { [void]$refs.Add($n); continue }
        if ($n -match '^[A-Za-z_][A-Za-z0-9_]*$' -and $dax -match ('(?<![\w''\[])' + [regex]::Escape($n) + '(?=\s*\[|\s*[,)])')) { [void]$refs.Add($n) }
    }
    return ($refs -join ', ')
}

# Builds the DATA SOURCES section. Emits text lines.
function Get-DataSourceReport($include) {
    $models = [ordered]@{}
    $reports = New-Object System.Collections.ArrayList
    foreach ($i in $include) {
        $low = $i.Rel.ToLower(); $root = $null; $kind = $null
        $k = $low.IndexOf('definition\tables\')
        if ($k -ge 0 -and $low.EndsWith('.tmdl')) { $root = $i.Rel.Substring(0, $k); $kind = 'table' }
        elseif ($low -eq 'definition\expressions.tmdl' -or $low.EndsWith('\definition\expressions.tmdl')) { $root = $i.Rel.Substring(0, $low.Length - 'definition\expressions.tmdl'.Length); $kind = 'expr' }
        elseif ($i.File.Name -ieq 'model.bim') { $root = $i.Rel.Substring(0, $i.Rel.Length - $i.File.Name.Length); $kind = 'bim' }
        elseif ($i.File.Name -ieq 'definition.pbir') { [void]$reports.Add($i); continue }
        if ($null -eq $kind) { continue }
        $root = $root.TrimEnd('\'); if ($root -eq '') { $root = '.' }
        if (-not $models.Contains($root)) { $models[$root] = @{ Tables = (New-Object System.Collections.ArrayList); Expr = $null; Bim = $null } }
        if ($kind -eq 'table') { [void]$models[$root].Tables.Add($i) } elseif ($kind -eq 'expr') { $models[$root].Expr = $i } else { $models[$root].Bim = $i }
    }

    if ($models.Count -eq 0) { ''; 'No semantic model definition (TMDL or model.bim) was found in this folder.' }

    foreach ($root in $models.Keys) {
        $md = $models[$root]
        $script:Exprs = @{}
        $tables = New-Object System.Collections.ArrayList
        $legacy = New-Object System.Collections.ArrayList
        try {
            if ($md.Tables.Count -gt 0 -or $null -ne $md.Expr) {
                if ($null -ne $md.Expr) { Read-TmdlExpressions ([IO.File]::ReadAllText($md.Expr.File.FullName)) $script:Exprs }
                foreach ($tf in $md.Tables) { [void]$tables.Add((Read-TmdlTable ([IO.File]::ReadAllText($tf.File.FullName)) $tf.Rel)) }
            } elseif ($null -ne $md.Bim) {
                Read-BimModel ([IO.File]::ReadAllText($md.Bim.File.FullName)) $md.Bim.Rel $script:Exprs $tables $legacy
            }
        } catch {
            ''; "SEMANTIC MODEL: $root"; "  Could not analyse this model: $($_.Exception.Message)"; continue
        }
        $script:TableNames = @($tables | ForEach-Object { $_.Name })
        $script:QueryNames = @($script:Exprs.Keys) + $script:TableNames

        ''
        "SEMANTIC MODEL: $root  ($($tables.Count) tables)"
        $params = @($script:Exprs.Values | Where-Object { $_.IsParam } | Sort-Object { $_.Name })
        if ($params.Count -gt 0) {
            '  PARAMETERS (Power Query parameters, values as saved in the project):'
            foreach ($e in $params) { "    $($e.Name) = $($e.Value)" }
        }
        if ($legacy.Count -gt 0) {
            '  LEGACY DATA SOURCES (provider connections defined in the model):'
            foreach ($l in $legacy) { "    $l" }
        }

        $autoDate = 0
        foreach ($t in ($tables | Sort-Object { $_.Name })) {
            if ($t.Name -match '^(LocalDateTable|DateTableTemplate)_') { $autoDate++; continue }
            ''
            "  TABLE: $($t.Name)"
            "      Defined in: $($t.File)"
            if ($t.IsCalcGroup) { '      Type: Calculation group - no data source; holds DAX calculation items that modify measures'; continue }
            if ($t.Partitions.Count -eq 0) { '      Source: no partition defined (table has no data source)' }
            $seenSrc = @{}
            $hasM = $false
            foreach ($p in $t.Partitions) {
                $key = "$($p.Type)|$($p.Mode)|$($p.Source)|$($p.Props['entityName'])|$($p.Props['query'])"
                if ($seenSrc.ContainsKey($key)) { $seenSrc[$key]++; continue }
                $seenSrc[$key] = 1
                $pn = ''; if ($t.Partitions.Count -gt 1) { $pn = " (partition '$($p.Name)')" }
                $grp = ''; if ($p.Group) { $grp = "; query group: $($p.Group)" }
                $type = ([string]$p.Type).ToLower()
                if ($type -eq 'm') {
                    $hasM = $true
                    "      Loaded by: Power Query (M)$pn; storage mode: $(Get-ModeText $p.Mode)$grp"
                    Get-MSourceLines $p.Source $t.Name '        ' 0 @{}
                } elseif ($type -eq 'calculated') {
                    if ($p.Source -match 'NAMEOF\s*\(') { "      Type: Field parameter$pn - a DAX table listing fields/measures for a slicer; no external source" }
                    else { "      Type: Calculated table (DAX)$pn - built inside the model from other tables, recalculated on refresh" }
                    $refs = Get-DaxTableRefs $p.Source $t.Name
                    if ($refs) { "        Uses tables: $refs" }
                    "        DAX: " + (Short $p.Source 300)
                } elseif ($type -eq 'entity') {
                    "      Loaded by: entity partition$pn; storage mode: $(Get-ModeText $p.Mode)"
                    $ent = $p.Props['entityName']; if ($p.Props['schemaName']) { $ent = "$($p.Props['schemaName']).$ent" }
                    "        Source table: $ent"
                    $es = $p.Props['expressionSource']
                    if ($es) {
                        "        Connection comes from shared expression: $es"
                        if ($script:Exprs.ContainsKey($es)) { Get-MSourceLines $script:Exprs[$es].Expr $es '          ' 1 @{} }
                    }
                } elseif ($type -eq 'calculationgroup') {
                    '      Type: Calculation group - no data source; holds DAX calculation items that modify measures'
                } elseif ($type -eq 'query') {
                    "      Loaded by: legacy provider query$pn; storage mode: $(Get-ModeText $p.Mode)"
                    if ($p.Props['dataSource']) { "        Data source: $($p.Props['dataSource']) (see LEGACY DATA SOURCES)" }
                    $q = $p.Props['query']; if (-not $q) { $q = $p.Source }
                    if ($q) { "        Query: " + (Short $q 300) }
                } elseif ($type -eq 'policyrange') {
                    "      Partition$pn - incremental refresh range partition (created by the Power BI service)"
                } else {
                    "      Partition$pn type '$($p.Type)'; storage mode: $(Get-ModeText $p.Mode)"
                    if ($p.Source) { "        Source: " + (Short $p.Source 300) }
                }
            }
            $dups = 0; foreach ($v in $seenSrc.Values) { $dups += $v - 1 }
            if ($dups -gt 0) { "      (+$dups more partition(s) with the same source)" }
            if ($null -ne $t.Refresh) {
                $rp = $t.Refresh.Props
                $txt = "      Incremental refresh: keeps $($rp['rollingWindowPeriods']) $($rp['rollingWindowGranularity'])(s) of data, refreshes the last $($rp['incrementalPeriods']) $($rp['incrementalGranularity'])(s)"
                if ($rp['mode'] -eq 'hybrid') { $txt += '; newest data is queried live (hybrid DirectQuery partition)' }
                $txt
                if ($t.Refresh.Source -and -not $hasM) {
                    '        Refresh policy source query:'
                    Get-MSourceLines $t.Refresh.Source $t.Name '          ' 0 @{}
                }
            }
        }
        if ($autoDate -gt 0) { ''; "  ($autoDate hidden auto date/time table(s) - LocalDateTable_* / DateTableTemplate_* - generated by Power BI from date columns; no external source)" }

        $others = @($script:Exprs.Values | Where-Object { -not $_.IsParam } | Sort-Object { $_.Name })
        if ($others.Count -gt 0) {
            ''
            '  OTHER POWER QUERY QUERIES (shared expressions / staging queries not loaded as their own table):'
            foreach ($e in $others) {
                $note = ''
                if ($e.Expr -match '^\s*\(.*?\)\s*(as\s+\w+\s*)?=>') { $note = ' - custom function' }
                if ($e.Group) { $note += " (query group: $($e.Group))" }
                "    QUERY: $($e.Name)$note"
                Get-MSourceLines $e.Expr $e.Name '        ' 0 @{}
            }
        }
    }

    if ($reports.Count -gt 0) { ''; 'REPORTS (which semantic model each report reads from):' }
    foreach ($r in $reports) {
        $folder = $r.Rel.Substring(0, $r.Rel.Length - $r.File.Name.Length).TrimEnd('\')
        if ($folder -eq '') { $folder = '.' }
        try {
            $o = $script:Ser.DeserializeObject([IO.File]::ReadAllText($r.File.FullName))
            $ref = Get-JsonValue $o 'datasetReference'
            $bp = Get-JsonValue $ref 'byPath'
            $bc = Get-JsonValue $ref 'byConnection'
            if ($null -ne $bp) { "  $folder -> local semantic model in this project: $(Get-JsonValue $bp 'path')" }
            elseif ($null -ne $bc) {
                $cs = [string](Get-JsonValue $bc 'connectionString')
                $db = [string](Get-JsonValue $bc 'pbiModelDatabaseName')
                $txt = "  $folder -> live connection to a published semantic model"
                if ($cs) { $txt += ": " + (Short $cs 300) }
                if ($db) { $txt += " (model id $db)" }
                $txt
            } else { "  $folder -> no dataset reference found" }
        } catch { "  $folder -> could not read definition.pbir ($($_.Exception.Message))" }
    }
    ''
    'Note: credentials, gateways and privacy levels are not stored in project files, so they are not shown here.'
}

Write-Host "Scanning $Root ..."
$all = Get-ChildItem -LiteralPath $Root -Recurse -File -Force | ForEach-Object {
    [pscustomobject]@{ File = $_; Rel = $_.FullName.Substring($Root.Length + 1) }
} | Where-Object { $_.File.Name -ne $outName -and $_.File.Name -ne $Self }

$include = @($all | Where-Object { -not (Test-InSkippedDir $_.Rel) -and ($exts -contains $_.File.Extension.ToLower()) })
$skipped = $all.Count - $include.Count

$sb = New-Object System.Text.StringBuilder
$nl = "`r`n"
[void]$sb.Append("################################################################$nl")
[void]$sb.Append("# POWER BI PROJECT CONTEXT FILE$nl")
[void]$sb.Append("# Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')$nl")
[void]$sb.Append("# Source folder: $Root$nl#$nl")
[void]$sb.Append("# Section 1 describes where each table's data comes from. Section 2$nl")
[void]$sb.Append("# lists the included files. Section 3 contains the full text of each,$nl")
[void]$sb.Append("# starting with a ""FILE:"" header.$nl#$nl")
[void]$sb.Append("# Everything except the data itself is included. Embedded data rows$nl")
[void]$sb.Append("# are replaced by their row count and column names. Visuals, pages and$nl")
[void]$sb.Append("# bookmarks are summarised to their fields, sorts and filters; layout,$nl")
[void]$sb.Append("# formatting, themes and diagram layout are omitted.$nl")
[void]$sb.Append("# Skipped: .pbi cache, .git, binary files, and this script.$nl")
[void]$sb.Append("################################################################$nl$nl")
Write-Host "Analysing data sources ..."
try { $dsLines = @(Get-DataSourceReport $include) }
catch { $dsLines = @('', "Could not analyse data sources: $($_.Exception.Message)") }
[void]$sb.Append("======== SECTION 1: DATA SOURCES (where each table's data comes from) ========$nl")
foreach ($l in $dsLines) { [void]$sb.Append("$l$nl") }
[void]$sb.Append($nl)
[void]$sb.Append("======== SECTION 2: FILE LIST ========$nl")
foreach ($i in $include) { [void]$sb.Append($i.Rel + $nl) }
[void]$sb.Append("$nl======== SECTION 3: FILE CONTENTS ========$nl")

$pat = '(Binary\.FromText\(\s*\\?")([A-Za-z0-9+/=]{20,})(\\?")'
$blobs = 0
$nSummarised = 0
foreach ($i in $include) {
    $fs = $null
    try { $fs = Get-FileSummary $i } catch { $fs = $null }
    if ($null -ne $fs) {
        $nSummarised++
        [void]$sb.Append("$nl================================================================$nl")
        [void]$sb.Append("FILE: $($i.Rel)  [$($fs.Note)]$nl")
        [void]$sb.Append("================================================================$nl")
        if ($fs.Text) { [void]$sb.Append($fs.Text + $nl) }
        continue
    }
    $text = [IO.File]::ReadAllText($i.File.FullName)
    $script:summaries = New-Object System.Collections.ArrayList
    if ($text -match 'Binary\.FromText') {
        $script:curText = $text
        $text = [regex]::Replace($text, $pat, [System.Text.RegularExpressions.MatchEvaluator]{
            param($m)
            $start = $m.Index + $m.Length
            $after = $script:curText.Substring($start, [Math]::Min(3000, $script:curText.Length - $start))
            try { $s = Get-DataSummary $m.Groups[2].Value $after }
            catch { $s = "EMBEDDED TABLE DATA: could not decode ($($_.Exception.Message))" }
            [void]$script:summaries.Add($s)
            $m.Groups[1].Value + '<embedded data omitted>' + $m.Groups[3].Value
        })
    }
    [void]$sb.Append("$nl================================================================$nl")
    [void]$sb.Append("FILE: $($i.Rel)$nl")
    [void]$sb.Append("================================================================$nl")
    [void]$sb.Append($text)
    foreach ($s in $script:summaries) { [void]$sb.Append("$nl$nl[$s$nl]$nl"); $blobs++ }
    [void]$sb.Append($nl)
}
[void]$sb.Append("$nl======== END OF PROJECT CONTEXT ($($include.Count) files included) ========$nl")

[IO.File]::WriteAllText($outPath, $sb.ToString(), (New-Object Text.UTF8Encoding($false)))
Write-Host "Done. Included $($include.Count) files ($nSummarised report/visual files summarised), skipped $skipped, omitted data from $blobs embedded table(s)."
Write-Host "Output: $outPath"
