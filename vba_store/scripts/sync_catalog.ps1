# sync_catalog.ps1
# 統一掃描 VBA (store/) + Python (python/store/) + Suggest 建議箱
# 自動檢查每個模組做緊乜、生成/整合繁體中文 .md 說明書，並更新 data/catalog.js 同 INDEX.md
# 用法：powershell -ExecutionPolicy Bypass -File scripts/sync_catalog.ps1

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$VbaStoreDir = Join-Path $Root "store"
$VbaWorkspaceDir = Join-Path $Root "workspace"
$VbaSuggestFile = Join-Path $Root "suggest\suggestions.json"

$PyRoot = Join-Path $Root "python"
$PyStoreDir = Join-Path $PyRoot "store"
$PyRegistryFile = Join-Path $PyStoreDir "registry.json"
$PyDocsDir = Join-Path $PyStoreDir "docs"
$PyWorkspaceDir = Join-Path $PyRoot "workspace\drafts"
$PySuggestFile = Join-Path $PyRoot "suggest\ideas.json"

$DataDir = Join-Path $Root "data"
$DocsDir = Join-Path $Root "docs"
$CatalogJs = Join-Path $DataDir "catalog.js"
$IndexMd = Join-Path $Root "INDEX.md"

if (-not (Test-Path $DataDir)) { New-Item -ItemType Directory -Path $DataDir | Out-Null }
if (-not (Test-Path $DocsDir)) { New-Item -ItemType Directory -Path $DocsDir | Out-Null }

$CategoryLabels = @{
    "reconciliation" = "核對數 / 對賬"
    "closing"        = "月結 / 報表整理"
    "files"          = "合併 / 拆分檔案"
    "cleaning"       = "資料清理 / 格式轉換"
    "export"         = "PDF / 列印 / Email"
    "excel"          = "Excel / CSV 處理"
    "invoice_pdf"    = "發票 / PDF 分析"
    "tax_finance"    = "稅務 / 財務計算"
    "automation"     = "自動化 / 文件工具"
    "workspace"      = "草稿工作區"
}

function Get-VbaCodeOnly {
    param([string]$Raw)
    $cleanLines = New-Object System.Collections.Generic.List[string]
    foreach ($line in ($Raw -split "\r?\n")) {
        $trimmed = $line.TrimStart()
        if ($trimmed -eq "" -or $trimmed.StartsWith("'") -or $trimmed -match "^Rem\b") {
            continue
        }
        $noStrings = [regex]::Replace($line, '""|"(?:[^"]|"")*"', '""')
        $commentIdx = $noStrings.IndexOf("'")
        if ($commentIdx -ge 0) {
            $cleanLines.Add($noStrings.Substring(0, $commentIdx))
        } else {
            $cleanLines.Add($line)
        }
    }
    return ($cleanLines -join "`n")
}

function Analyze-VbaCode {
    param([string]$Raw)

    $codeOnly = Get-VbaCodeOnly -Raw $Raw
    $lines = @($Raw -split "\r?\n")
    $lineCount = $lines.Count

    $procedures = @()
    $procMatches = [regex]::Matches($Raw, "(?im)^\s*(?:(Public|Private|Friend)\s+)?(Sub|Function)\s+([A-Za-z_][A-Za-z0-9_]*)\s*\(([^)]*)\)")
    foreach ($m in $procMatches) {
        $scope = if ($m.Groups[1].Value) { $m.Groups[1].Value } else { "Public" }
        $procedures += [PSCustomObject]@{
            scope = [string]$scope
            kind  = [string]$m.Groups[2].Value
            name  = [string]$m.Groups[3].Value
            args  = [string]$m.Groups[4].Value.Trim()
        }
    }

    $behaviors = @()
    if ($codeOnly -match "Scripting\.Dictionary") { $behaviors += "使用 Dictionary 建立索引（適合高速核對、去重或分組）" }
    if ($codeOnly -match "FileDialog|msoFileDialog") { $behaviors += "彈出資料夾/檔案選擇視窗俾用戶揀路徑" }
    if ($codeOnly -match "Workbooks\.Open") { $behaviors += "開啟並讀取外部 Excel 檔案" }
    if ($codeOnly -match "\bDir\s*\(") { $behaviors += "掃描資料夾內符合條件嘅檔案" }
    if ($codeOnly -match "Worksheets\.Add|Sheets\.Add") { $behaviors += "自動新增工作表輸出結果" }
    if ($codeOnly -match "\.Delete\b") { $behaviors += "包含刪除動作（工作表或資料列），使用前請確認" }
    if ($codeOnly -match "\.AutoFilter\b") { $behaviors += "使用 AutoFilter 篩選資料" }
    if ($codeOnly -match "ExportAsFixedFormat|xlTypePDF") { $behaviors += "匯出工作表為 PDF 檔案" }
    if ($codeOnly -match "Outlook\.Application") { $behaviors += "連接 Microsoft Outlook 建立電郵草稿" }
    if ($codeOnly -match "\.Send\b") { $behaviors += "⚠️ 偵測到直接寄信 (.Send)，請特別留意覆核" }
    elseif ($codeOnly -match "\.Save\b" -and $codeOnly -match "Outlook\.Application") { $behaviors += "只儲存為 Outlook Drafts 草稿，唔會直接寄出（較安全）" }
    if ($codeOnly -match "\.PageSetup\b") { $behaviors += "調整列印版面設定（例如 A4 / 橫向 / 一頁闊）" }
    if ($codeOnly -match "\.NumberFormat\b") { $behaviors += "自動設定數字/會計格式" }
    if ($codeOnly -match "FreezePanes") { $behaviors += "自動凍結窗格（方便捲動查閱標題）" }
    if ($codeOnly -match "\bInputBox\s*\(") { $behaviors += "執行時會彈出輸入框詢問參數（例如日期或欄位）" }
    if ($codeOnly -match "\bMsgBox\s+") { $behaviors += "完成或出錯時彈出訊息提示" }
    if ($codeOnly -match "\bRound\s*\(|\bCCur\s*\(") { $behaviors += "使用 Round / CCur 避免財務浮點數誤差" }
    if ($codeOnly -match "ActiveSheet") { $behaviors += "操作對象為目前作用中工作表 (ActiveSheet)" }
    if ($codeOnly -match "ActiveWorkbook") { $behaviors += "操作對象為目前作用中活頁簿 (ActiveWorkbook)" }
    if ($codeOnly -match "Selection\b") { $behaviors += "操作對象為用戶當前選取範圍 (Selection)" }
    if ($behaviors.Count -eq 0) { $behaviors += "一般工作表資料處理邏輯" }

    $sheetRefs = @()
    $wsMatches = [regex]::Matches($codeOnly, "(?i)Worksheets\(\s*""([^""]+)""\s*\)")
    foreach ($wm in $wsMatches) {
        $sName = $wm.Groups[1].Value
        if ($sheetRefs -notcontains $sName) { $sheetRefs += [string]$sName }
    }

    $hasOptionExplicit = ($codeOnly -match "(?im)^\s*Option\s+Explicit\b")
    $hasVbName = ($Raw -match "(?im)^Attribute\s+VB_Name\s*=")
    $hasErrorHandler = ($codeOnly -match "(?i)On\s+Error\s+GoTo\s+\w+")
    $disablesScreen = ($codeOnly -match "(?i)ScreenUpdating\s*=\s*False")
    $restoresScreen = ($codeOnly -match "(?i)ScreenUpdating\s*=\s*(True|prevScreen|oldScreen)")
    $screenOk = (-not $disablesScreen) -or $restoresScreen
    $usesSelect = ($codeOnly -match "(?i)\.(Select|Activate)\b")
    $hasDirectSend = ($codeOnly -match "(?i)\.Send\b")

    $score = 100
    if (-not $hasOptionExplicit) { $score -= 20 }
    if (-not $hasErrorHandler)   { $score -= 20 }
    if (-not $screenOk)          { $score -= 20 }
    if ($usesSelect)             { $score -= 10 }
    if ($hasDirectSend)          { $score -= 15 }
    if ($score -lt 0)            { $score = 0 }

    return [PSCustomObject]@{
        lineCount  = $lineCount
        procedures = @($procedures)
        behaviors  = [string[]]@($behaviors)
        sheetRefs  = [string[]]@($sheetRefs)
        quality    = [PSCustomObject]@{
            score             = $score
            hasOptionExplicit = [bool]$hasOptionExplicit
            hasVbName         = [bool]$hasVbName
            hasErrorHandler   = [bool]$hasErrorHandler
            disablesScreen    = [bool]$disablesScreen
            restoresScreen    = [bool]$screenOk
            usesSelect        = [bool]$usesSelect
            hasDirectSend     = [bool]$hasDirectSend
        }
    }
}

function Analyze-PythonCode {
    param([string]$Raw)

    $lines = @($Raw -split "\r?\n")
    $lineCount = $lines.Count

    $procedures = @()
    $defMatches = [regex]::Matches($Raw, "(?m)^def\s+([A-Za-z_][A-Za-z0-9_]*)\s*\(([^)]*)\)")
    foreach ($m in $defMatches) {
        $procedures += [PSCustomObject]@{
            scope = "def"
            kind  = "Function"
            name  = [string]$m.Groups[1].Value
            args  = [string]$m.Groups[2].Value.Trim()
        }
    }

    $behaviors = @()
    if ($Raw -match "\bimport\s+pandas\b|\bfrom\s+pandas\b") { $behaviors += "使用 pandas 進行表格/財務資料處理與匯總" }
    if ($Raw -match "\bopenpyxl\b|to_excel|read_excel") { $behaviors += "讀寫 Excel (.xlsx) 檔案" }
    if ($Raw -match "read_csv|to_csv|\bimport\s+csv\b") { $behaviors += "讀寫 CSV 檔案" }
    if ($Raw -match "pdfplumber|pypdf|PyPDF2|fitz") { $behaviors += "解析 PDF 檔案內容" }
    if ($Raw -match "\bargparse\b") { $behaviors += "支援命令列參數 (--flag) 靈活調用" }
    if ($Raw -match "\bshutil\b|os\.rename|Path\.rename") { $behaviors += "涉及檔案搬移、複製或整理操作" }
    if ($Raw -match "\bast\.parse\b") { $behaviors += "使用 Python AST 靜態分析程式碼結構" }
    if ($Raw -match "\bmerge\s*\(") { $behaviors += "進行雙表比對 / 合併 (Merge)" }
    if ($Raw -match "\bgroupby\s*\(") { $behaviors += "按欄位分組匯總 (GroupBy)" }
    if ($behaviors.Count -eq 0) { $behaviors += "一般 Python 自動化/計算腳本" }

    $hasMainGuard = ($Raw -match '__name__\s*==\s*["'']__main__["'']')
    $hasTryExcept = ($Raw -match "(?m)^\s*try\s*:")
    $hasDocstring = ($Raw -match '^\s*"""')
    $hasDelete = ($Raw -match "os\.remove|\.unlink\(|shutil\.rmtree")

    $score = 100
    if (-not $hasMainGuard) { $score -= 10 }
    if (-not $hasDocstring) { $score -= 10 }
    if ($hasDelete)         { $score -= 10 }
    if ($score -lt 0)       { $score = 0 }

    return [PSCustomObject]@{
        lineCount  = $lineCount
        procedures = @($procedures)
        behaviors  = [string[]]@($behaviors)
        quality    = [PSCustomObject]@{
            score        = $score
            hasMainGuard = [bool]$hasMainGuard
            hasTryExcept = [bool]$hasTryExcept
            hasDocstring = [bool]$hasDocstring
            hasDelete    = [bool]$hasDelete
        }
    }
}

function Build-VbaDocMd {
    param(
        [string]$Id, [string]$Title, [string]$Category, [string]$Summary,
        [string]$RelPath, [string]$Updated, [string]$Status, [string[]]$Tags, [object]$Analysis
    )
    $catLabel = if ($CategoryLabels.ContainsKey($Category)) { $CategoryLabels[$Category] } else { $Category }
    $md = New-Object System.Collections.Generic.List[string]
    $md.Add("# $Title")
    $md.Add("")
    $md.Add("> VBA 自動分析報告（由 ``scripts/sync_catalog.ps1`` 生成，更新日期：$Updated）")
    $md.Add("")
    $md.Add("| 項目 | 內容 |")
    $md.Add("| --- | --- |")
    $md.Add("| 語言 | **Excel VBA (.bas)** |")
    $md.Add("| 模組 ID | ``$Id`` |")
    $md.Add("| 檔案路徑 | ``$RelPath`` |")
    $md.Add("| 分類 | $catLabel (``$Category``) |")
    $md.Add("| 狀態 | ``$Status`` |")
    $md.Add("| 行數 | $($Analysis.lineCount) 行 |")
    $md.Add("| 品質評分 | **$($Analysis.quality.score) / 100** |")
    if ($Tags.Count -gt 0) { $md.Add("| 標籤 | $($Tags -join ', ') |") }
    $md.Add("")
    $md.Add("## 功能簡介")
    $md.Add($(if ($Summary) { $Summary } else { "（尚未填寫 ``@Summary``）" }))
    $md.Add("")
    $md.Add("## 自動偵測：呢個 VBA 做緊乜")
    foreach ($b in $Analysis.behaviors) { $md.Add("- $b") }
    if ($Analysis.sheetRefs.Count -gt 0) {
        $md.Add("- 偵測到直接引用工作表名稱：``$($Analysis.sheetRefs -join '``, ``')``")
    }
    $md.Add("")
    $md.Add("## 包含嘅程序 (Sub / Function)")
    if ($Analysis.procedures.Count -eq 0) {
        $md.Add("- （未能偵測到 Sub / Function）")
    } else {
        $md.Add("| 範圍 | 類型 | 名稱 | 參數 |")
        $md.Add("| --- | --- | --- | --- |")
        foreach ($p in $Analysis.procedures) {
            $argText = if ($p.args) { "``$($p.args)``" } else { "（無）" }
            $md.Add("| $($p.scope) | $($p.kind) | ``$($p.name)`` | $argText |")
        }
    }
    $md.Add("")
    $md.Add("## 品質與安全檢查")
    $q = $Analysis.quality
    $md.Add("- $(if ($q.hasOptionExplicit) { '✅' } else { '❌' }) **Option Explicit**")
    $md.Add("- $(if ($q.hasVbName) { '✅' } else { '⚠️' }) **Attribute VB_Name**")
    $md.Add("- $(if ($q.hasErrorHandler) { '✅' } else { '❌' }) **Error Handling (On Error GoTo)**")
    if ($q.disablesScreen) {
        $md.Add("- $(if ($q.restoresScreen) { '✅' } else { '❌' }) **ScreenUpdating 還原**")
    }
    $md.Add("- $(if (-not $q.usesSelect) { '✅' } else { '⚠️' }) **避免 .Select / .Activate**")
    if ($q.hasDirectSend) { $md.Add("- ⚠️ **偵測到 .Send（會直接寄出 Email）**") }
    $md.Add("")
    $md.Add("## 使用步驟（匯入 Excel）")
    $md.Add("1. 開啟 Excel，按 ``Alt + F11`` 進入 VBA 編輯器。")
    $md.Add("2. 右鍵左側專案 → ``Import File...`` → 揀選 ``$RelPath``。")
    $md.Add("3. 按 ``Alt + F8`` 揀選對應嘅 ``Public Sub`` 即可執行。")
    return ($md -join "`r`n")
}

function Parse-VbaFile {
    param([System.IO.FileInfo]$File, [string]$DefaultGroup, [bool]$WriteDoc)
    [string]$raw = [System.IO.File]::ReadAllText($File.FullName, [System.Text.Encoding]::UTF8)
    $relPath = $File.FullName.Substring($Root.Length + 1).Replace("\", "/")

    $title = $File.BaseName
    $category = $DefaultGroup
    $summary = ""
    [string[]]$tags = @()
    $status = "ready"
    $updated = $File.LastWriteTime.ToString("yyyy-MM-dd")

    if ($raw -match "(?m)^'\s*@Title:\s*(.+)$")    { $title = $matches[1].Trim() }
    if ($raw -match "(?m)^'\s*@Category:\s*(.+)$") { $category = $matches[1].Trim().ToLower() }
    if ($raw -match "(?m)^'\s*@Summary:\s*(.+)$")  { $summary = $matches[1].Trim() }
    if ($raw -match "(?m)^'\s*@Tags:\s*(.+)$")     { [string[]]$tags = @($matches[1].Split(",") | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" }) }
    if ($raw -match "(?m)^'\s*@Status:\s*(.+)$")   { $status = $matches[1].Trim().ToLower() }
    if ($raw -match "(?m)^'\s*@Updated:\s*(.+)$")  { $updated = $matches[1].Trim() }

    $analysis = Analyze-VbaCode -Raw $raw
    $docMd = Build-VbaDocMd -Id $File.BaseName -Title $title -Category $category -Summary $summary `
                            -RelPath $relPath -Updated $updated -Status $status -Tags $tags -Analysis $analysis
    $docPath = ""
    if ($WriteDoc) {
        $docRel = "docs/$($File.BaseName).md"
        [System.IO.File]::WriteAllText((Join-Path $Root $docRel), $docMd, [System.Text.UTF8Encoding]::new($false))
        $docPath = $docRel
    }

    return [PSCustomObject]@{
        id         = [string]$File.BaseName
        lang       = "vba"
        fileName   = [string]$File.Name
        path       = [string]$relPath
        docPath    = [string]$docPath
        title      = [string]$title
        category   = [string]$category
        summary    = [string]$summary
        tags       = [string[]]$tags
        deps       = [string[]]@("Excel VBA")
        status     = [string]$status
        updated    = [string]$updated
        lineCount  = $analysis.lineCount
        procedures = @($analysis.procedures)
        behaviors  = [string[]]@($analysis.behaviors)
        quality    = $analysis.quality
        docMd      = [string]$docMd
        code       = [string]$raw
    }
}

$modules = @()

# 1. 掃描 VBA Store
if (Test-Path $VbaStoreDir) {
    Get-ChildItem -Path $VbaStoreDir -Filter "*.bas" -Recurse | Sort-Object FullName | ForEach-Object {
        $modules += Parse-VbaFile -File $_ -DefaultGroup $_.Directory.Name -WriteDoc $true
    }
}

# 2. 掃描 Python Store（整合 registry.json + existing docs/*.md）
$pyRegMap = @{}
if (Test-Path $PyRegistryFile) {
    [string]$regRaw = [System.IO.File]::ReadAllText($PyRegistryFile, [System.Text.Encoding]::UTF8)
    $regArr = $regRaw | ConvertFrom-Json
    foreach ($item in $regArr) {
        $pyRegMap[[string]$item.id] = $item
    }
}

if (Test-Path $PyStoreDir) {
    Get-ChildItem -Path $PyStoreDir -Filter "*.py" -Recurse | Sort-Object FullName | ForEach-Object {
        $f = $_
        [string]$raw = [System.IO.File]::ReadAllText($f.FullName, [System.Text.Encoding]::UTF8)
        $relPath = $f.FullName.Substring($Root.Length + 1).Replace("\", "/")
        $group = $f.Directory.Name
        $id = $f.BaseName
        $reg = $pyRegMap[$id]

        $title = if ($reg -and $reg.title) { [string]$reg.title } else { [string]$id }
        $category = if ($reg -and $reg.category) { [string]$reg.category } else { [string]$group }
        $summary = if ($reg -and $reg.description) { [string]$reg.description } else { "" }
        [string[]]$tags = if ($reg -and $reg.tags) { [string[]]@($reg.tags | ForEach-Object { [string]$_ }) } else { [string[]]@("Python") }
        [string[]]$deps = if ($reg -and $reg.dependencies) { [string[]]@($reg.dependencies | ForEach-Object { [string]$_ }) } else { [string[]]@("標準庫") }
        $updated = if ($reg -and $reg.updated_at) { [string]$reg.updated_at } else { $f.LastWriteTime.ToString("yyyy-MM-dd") }

        $analysis = Analyze-PythonCode -Raw $raw

        # 優先讀取 PY Store 原本已經用 AST 生成好嘅中文 .md
        $existingDoc = Join-Path $PyDocsDir "${group}__${id}.md"
        $docRel = "python/store/docs/${group}__${id}.md"
        if (Test-Path $existingDoc) {
            [string]$docMd = [System.IO.File]::ReadAllText($existingDoc, [System.Text.Encoding]::UTF8)
        } else {
            $docMd = "# $title`r`n`r`n> Python 自動分析報告（$updated）`r`n`r`n- 檔案：``$relPath```r`n- 簡介：$summary`r`n- 依賴套件：$($deps -join ', ')`r`n`r`n## 自動偵測行為`r`n" + (($analysis.behaviors | ForEach-Object { "- $_" }) -join "`r`n")
            $docRel = "docs/py_${id}.md"
            [System.IO.File]::WriteAllText((Join-Path $Root $docRel), $docMd, [System.Text.UTF8Encoding]::new($false))
        }

        $modules += [PSCustomObject]@{
            id         = [string]("py_" + $id)
            lang       = "python"
            fileName   = [string]$f.Name
            path       = [string]$relPath
            docPath    = [string]$docRel
            title      = [string]$title
            category   = [string]$category
            summary    = [string]$summary
            tags       = [string[]]$tags
            deps       = [string[]]$deps
            status     = "ready"
            updated    = [string]$updated
            lineCount  = $analysis.lineCount
            procedures = @($analysis.procedures)
            behaviors  = [string[]]@($analysis.behaviors)
            quality    = $analysis.quality
            docMd      = [string]$docMd
            code       = [string]$raw
        }
    }
}

# 3. 掃描草稿（VBA + Python）
$drafts = @()
if (Test-Path $VbaWorkspaceDir) {
    Get-ChildItem -Path $VbaWorkspaceDir -Filter "*.bas" -Recurse | Sort-Object Name | ForEach-Object {
        $drafts += Parse-VbaFile -File $_ -DefaultGroup "workspace" -WriteDoc $false
    }
}
if (Test-Path $PyWorkspaceDir) {
    Get-ChildItem -Path $PyWorkspaceDir -Filter "*.py" -Recurse | Sort-Object Name | ForEach-Object {
        [string]$raw = [System.IO.File]::ReadAllText($_.FullName, [System.Text.Encoding]::UTF8)
        $drafts += [PSCustomObject]@{
            id       = [string]("py_" + $_.BaseName)
            lang     = "python"
            fileName = [string]$_.Name
            path     = [string]($_.FullName.Substring($Root.Length + 1).Replace("\", "/"))
            title    = [string]("Python 草稿: " + $_.BaseName)
            category = "automation"
            summary  = "Python 草稿範本"
            code     = [string]$raw
        }
    }
}

# 4. 合併建議箱（VBA + Python）
$suggestions = @()
if (Test-Path $VbaSuggestFile) {
    [string]$sugRaw = [System.IO.File]::ReadAllText($VbaSuggestFile, [System.Text.Encoding]::UTF8)
    foreach ($s in ($sugRaw | ConvertFrom-Json)) {
        $suggestions += [PSCustomObject]@{
            id         = [string]$s.id
            lang       = "vba"
            title      = [string]$s.title
            category   = [string]$s.category
            priority   = [string]$s.priority
            difficulty = [string]$s.difficulty
            timeSaved  = [string]$s.timeSaved
            deps       = "Excel VBA"
            summary    = [string]$s.summary
            prompt     = [string]$s.prompt
        }
    }
}
if (Test-Path $PySuggestFile) {
    [string]$pySugRaw = [System.IO.File]::ReadAllText($PySuggestFile, [System.Text.Encoding]::UTF8)
    foreach ($s in ($pySugRaw | ConvertFrom-Json)) {
        $prio = if ($s.difficulty -eq "低") { "high" } else { "medium" }
        $depStr = if ($s.dependencies) { [string]$s.dependencies } else { "標準庫" }
        $suggestions += [PSCustomObject]@{
            id         = [string]$s.id
            lang       = "python"
            title      = [string]$s.title
            category   = [string]$s.category
            priority   = $prio
            difficulty = [string]$s.difficulty
            timeSaved  = [string]$s.time_saved
            deps       = $depStr
            summary    = [string]$s.description
            prompt     = "寫一個會計師用 Python 腳本：$($s.title)。需求：$($s.description)。可用套件：$depStr。請加 docstring、argparse 參數同中文註解，用 zh-hk 回覆。"
        }
    }
}

$PyPromptsFile = Join-Path $PyRoot "suggest\prompts.json"
$prompts = @()
if (Test-Path $PyPromptsFile) {
    [string]$prRaw = [System.IO.File]::ReadAllText($PyPromptsFile, [System.Text.Encoding]::UTF8)
    $prompts = @($prRaw | ConvertFrom-Json)
}

$payload = [PSCustomObject]@{
    generatedAt = (Get-Date -Format "yyyy-MM-dd HH:mm")
    modules     = $modules
    drafts      = $drafts
    suggestions = $suggestions
    prompts     = $prompts
}

$json = $payload | ConvertTo-Json -Depth 8
$jsContent = "// Auto-generated by scripts/sync_catalog.ps1 - do not edit manually`r`nwindow.VBA_STORE_DATA = $json;`r`n"
[System.IO.File]::WriteAllText($CatalogJs, $jsContent, [System.Text.UTF8Encoding]::new($false))

# 更新 docs/README.md
$docIndexLines = @(
    "# VBA + Python 模組中文自動說明書目錄",
    "",
    "> 自動生成於 $($payload.generatedAt)。執行 ``scripts/sync_catalog.ps1`` 即可一鍵更新全部 ``.bas`` 同 ``.py`` 說明書。",
    "",
    "| 語言 | 模組 | 分類 | 評分 | 中文說明檔 |",
    "| --- | --- | --- | --- | --- |"
)
foreach ($m in $modules) {
    $linkTarget = if ($m.docPath.StartsWith("docs/")) { "./" + $m.docPath.Substring(5) } else { "../" + $m.docPath }
    $docIndexLines += "| **$($m.lang.ToUpper())** | **$($m.title)** | $($m.category) | $($m.quality.score)/100 | [說明書]($linkTarget) |"
}
[System.IO.File]::WriteAllText((Join-Path $DocsDir "README.md"), ($docIndexLines -join "`r`n"), [System.Text.UTF8Encoding]::new($false))

# 更新統一 INDEX.md（極簡慳 Token）
$lines = @(
    "# INDEX.md — Accountant Automation Store (VBA + Python)",
    "",
    "> 自動生成於 $($payload.generatedAt)。AI 只需要讀呢個表，按需先打開單一檔案。",
    "",
    "| 語言 | ID | 分類 | 標題 | 評分 | 路徑 | 簡介 |",
    "| --- | --- | --- | --- | --- | --- | --- |"
)
foreach ($m in $modules) {
    $cleanSummary = ($m.summary -replace "\|", "/")
    $lines += "| $($m.lang.ToUpper()) | $($m.id) | $($m.category) | $($m.title) | $($m.quality.score) | ``$($m.path)`` | $cleanSummary |"
}
$lines += ""
$lines += "## Suggest 建議箱 ($($suggestions.Count) 項)"
foreach ($s in $suggestions) {
    $lines += "- [$($s.lang.ToUpper())] **$($s.id)** [$($s.category)] $($s.title)"
}
[System.IO.File]::WriteAllText($IndexMd, ($lines -join "`r`n"), [System.Text.UTF8Encoding]::new($false))

$vbaCount = @($modules | Where-Object { $_.lang -eq "vba" }).Count
$pyCount = @($modules | Where-Object { $_.lang -eq "python" }).Count
Write-Host "已成功同步統一模組庫 (VBA + Python)！" -ForegroundColor Green
Write-Host "  VBA 模組: $vbaCount 個"
Write-Host "  Python 腳本: $pyCount 個"
Write-Host "  總計模組: $($modules.Count) 個"
Write-Host "  統一建議: $($suggestions.Count) 項"
Write-Host "  已更新: data/catalog.js、docs/README.md 及 INDEX.md"
