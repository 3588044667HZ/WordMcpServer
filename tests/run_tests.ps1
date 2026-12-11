# ============================================================================
# WordMcpServer 端到端回归测试
#
# 前置条件：
#   1. Word 已启动且 WordMcpServer 插件已加载（http://127.0.0.1:5101/health 返回 ok）
#   2. 测试会新建/修改文档，请勿在测试期间编辑其他文档
#
# 用法：
#   powershell -ExecutionPolicy Bypass -File tests\run_tests.ps1
#   powershell -ExecutionPolicy Bypass -File tests\run_tests.ps1 -BaseUrl http://127.0.0.1:5101/mcp
# ============================================================================
param(
    [string]$BaseUrl = "http://127.0.0.1:5101/mcp",
    [switch]$KeepDocument
)

$ErrorActionPreference = "Stop"
$script:RequestId = 0
$script:PassCount = 0
$script:FailCount = 0
$script:WorkDir = Join-Path $env:TEMP "word_mcp_e2e"
$script:TestDocPath = Join-Path $script:WorkDir "e2e_test.docx"
$script:TestPdfPath = Join-Path $script:WorkDir "e2e_test.pdf"
$script:TestImagePath = Join-Path $script:WorkDir "e2e_test.png"
$script:BackupPath = Join-Path $script:WorkDir "e2e_backup.docx"

function Mcp-Call([string]$Method, [hashtable]$Params) {
    $script:RequestId++
    $payload = @{ jsonrpc = "2.0"; id = $script:RequestId; method = $Method; params = $Params }
    $body = $payload | ConvertTo-Json -Depth 30 -Compress
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($body)
    $raw = (Invoke-WebRequest -Uri $BaseUrl -Method Post -Body $bytes `
            -ContentType "application/json; charset=utf-8" -TimeoutSec 300 -UseBasicParsing).Content
    return $raw | ConvertFrom-Json
}

function Invoke-Tool([string]$Name, [hashtable]$Arguments) {
    $resp = Mcp-Call "tools/call" @{ name = $Name; arguments = $Arguments }
    $text = $resp.result.content[0].text
    $data = $null
    try { $data = $text | ConvertFrom-Json } catch { }
    return [pscustomobject]@{
        IsError = [bool]$resp.result.isError
        Data    = $data
        Raw     = $text
    }
}

function Assert-True([string]$Label, [bool]$Condition, [string]$Detail = "") {
    if ($Condition) {
        $script:PassCount++
        Write-Host "  [PASS] $Label" -ForegroundColor Green
    }
    else {
        $script:FailCount++
        Write-Host "  [FAIL] $Label  $Detail" -ForegroundColor Red
    }
}

function Assert-ErrorCode([string]$Label, $Result, [string]$ExpectedCode) {
    $code = $null
    if ($Result.IsError -and $Result.Data -and $Result.Data.error) { $code = $Result.Data.error.code }
    Assert-True $Label ($code -eq $ExpectedCode) "expected=$ExpectedCode actual=$code raw=$($Result.Raw)"
}

function Assert-Success([string]$Label, $Result) {
    Assert-True $Label (-not $Result.IsError) "isError=true raw=$($Result.Raw)"
}

function New-TestImage([string]$Path) {
    Add-Type -AssemblyName System.Drawing
    $bitmap = New-Object System.Drawing.Bitmap(160, 90)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $graphics.Clear([System.Drawing.Color]::CornflowerBlue)
    $graphics.Dispose()
    $bitmap.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png)
    $bitmap.Dispose()
}

Write-Host "=== WordMcpServer E2E tests ===" -ForegroundColor Cyan
Write-Host "Endpoint: $BaseUrl"

# ---------------------------------------------------------------------------
Write-Host "`n[1] 协议握手与工具清单" -ForegroundColor Yellow
$init = Mcp-Call "initialize" @{
    protocolVersion = "2025-06-18"
    capabilities    = @{}
    clientInfo      = @{ name = "e2e-test"; version = "1.0" }
}
Assert-True "initialize 返回协议版本" ($init.result.protocolVersion -eq "2025-06-18")
Assert-True "initialize 返回服务器名" ($init.result.serverInfo.name -eq "word-mcp-server")

$tools = Mcp-Call "tools/list" @{}
$toolNames = @($tools.result.tools | ForEach-Object { $_.name })

# 读取插件配置判断当前是 core 还是 all 模式（旧配置没有该字段时按 all 处理）
$repoRoot = Split-Path $PSScriptRoot -Parent
$configPath = Join-Path $repoRoot "WordMcpServer\bin\Debug\mcp.config.json"
if (-not (Test-Path $configPath)) {
    $configPath = Join-Path $repoRoot "WordMcpServer\bin\Release\mcp.config.json"
}
$groups = @()
if (Test-Path $configPath) {
    try {
        $config = Get-Content $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
        $groups = @($config.EnabledToolGroups | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    }
    catch {
        $groups = @()
    }
}
$expectedFull = (($groups.Count -eq 0) -or ($groups -contains "all"))
$progressive = ($groups -contains "progressive")
if ($progressive) {
    Assert-True 'tools/list >= 18 (progressive mode, actual $($toolNames.Count))' ($toolNames.Count -ge 18)
}
elseif ($expectedFull) {
    Assert-True 'tools/list >= 134 (all mode, actual $($toolNames.Count))' ($toolNames.Count -ge 134)
}
else {
    Assert-True 'tools/list >= 54 (core mode, actual $($toolNames.Count))' ($toolNames.Count -ge 54)
}
$expectedToolNames = if ($progressive) {
    @(
        "get_active_document_info", "get_document_text", "get_document_outline",
        "add_paragraph", "set_paragraph_format", "format_range", "replace_range",
        "find_text", "find_replace_text", "insert_table", "insert_image",
        "get_active_context", "preview_edits", "select_range", "undo_last",
        "tools_search", "tools_describe", "tools_call"
    )
}
else {
    @(
        "get_active_document_info", "add_paragraph", "add_paragraph_runs", "insert_table",
        "find_replace_text", "export_to_pdf", "get_paragraph", "insert_image",
        "insert_caption", "insert_figure", "format_range", "get_document_map",
        "get_paragraphs", "apply_batch", "undo_last", "get_page_layout",
        "detect_blanks", "compact_layout", "move_range", "batch_resize_images",
        "anchor_paragraph", "find_highlighted_text", "get_active_context", "select_range",
        "preview_edits", "list_reference_targets", "insert_reference_link", "goto_reference"
    )
}
foreach ($expected in $expectedToolNames) {
    Assert-True "tool exposed: $expected" ($toolNames -contains $expected)
}
$readOnly = @($tools.result.tools | Where-Object { $_.annotations.readOnlyHint } | ForEach-Object { $_.name })
if ($progressive) {
    Assert-True 'readOnly tools in progressive mode >= 6, actual $($readOnly.Count)' ($readOnly.Count -ge 6)
}
elseif ($expectedFull) {
    Assert-True 'readOnly tools in all mode >= 18, actual $($readOnly.Count)' ($readOnly.Count -ge 18)
}
else {
    Assert-True 'readOnly tools in core mode >= 8, actual $($readOnly.Count)' ($readOnly.Count -ge 8)
}

# ---------------------------------------------------------------------------
Write-Host "`n[2] document basics" -ForegroundColor Yellow
if (-not (Test-Path $script:WorkDir)) { New-Item -ItemType Directory -Path $script:WorkDir -Force | Out-Null }

$newDoc = Invoke-Tool "new_document" @{}
Assert-Success "new_document" $newDoc
Assert-True "new document paragraph_count >= 1" ($newDoc.Data.paragraph_count -ge 1)

$info = Invoke-Tool "get_active_document_info" @{}
Assert-Success "get_active_document_info" $info
Assert-True "document section_count >= 1" ($info.Data.section_count -ge 1)

$h1 = Invoke-Tool "add_heading" @{ text = "E2E 文档基础操作"; level = 1 }
Assert-Success "add_heading level=1" $h1
Assert-True "heading style is set" (-not [string]::IsNullOrEmpty($h1.Data.style))

$discoverySearch = Invoke-Tool "tools_search" @{ query = "page_layout"; limit = 5 }
Assert-Success "tools_search" $discoverySearch
Assert-True "tools_search finds get_page_layout" (@($discoverySearch.Data.tools | Where-Object { $_.name -eq "get_page_layout" }).Count -ge 1)
$discoveryDescribe = Invoke-Tool "tools_describe" @{ name = "get_page_layout" }
Assert-Success "tools_describe" $discoveryDescribe
Assert-True "tools_describe returns schema" ($null -ne $discoveryDescribe.Data.inputSchema)
$discoveryCall = Invoke-Tool "tools_call" @{ name = "add_paragraph"; arguments = @{ text = "DISCOVERY_CALL_OK" } }
Assert-Success "tools_call" $discoveryCall
Assert-True "tools_call executes hidden tool" ($discoveryCall.Data.paragraph_index -ge 1)

$p1 = Invoke-Tool "add_paragraph" @{ text = "第一段：这是测试内容。" }
Assert-Success "add_paragraph 追加" $p1
$p2 = Invoke-Tool "add_paragraph" @{ text = "第二段：包含关键字 ALPHA。" }
Assert-Success "add_paragraph 第二段" $p2
$p3 = Invoke-Tool "add_paragraph" @{ text = "插入的段落"; position = 2 }
Assert-Success "add_paragraph position=2" $p3
Assert-True "插入后段落索引为 2" ($p3.Data.paragraph_index -eq 2)

$pStyled = Invoke-Tool "add_paragraph" @{ text = "带样式的段落"; style = "quote" }
Assert-Success "add_paragraph style=quote" $pStyled
Assert-True "段落样式已套用" (-not [string]::IsNullOrEmpty($pStyled.Data.style))

$text = Invoke-Tool "get_document_text" @{ max_chars = 5000 }
Assert-Success "get_document_text" $text
Assert-True "text contains heading E2E" ($text.Data.text -like "*E2E*")
Assert-True "文本包含插入段落" ($text.Data.text -like "*插入的段落*")

$outline = Invoke-Tool "get_document_outline" @{}
Assert-Success "get_document_outline" $outline
Assert-True "大纲至少 1 个标题" ($outline.Data.heading_count -ge 1)

# ---------------------------------------------------------------------------
Write-Host "`n[3] 段落与文本格式" -ForegroundColor Yellow
$style = Invoke-Tool "set_text_style" @{
    paragraph_index = 2; bold = $true; italic = $true
    font_size = 16; color = "#FF0000"; font_name = "Arial"
}
Assert-Success "set_text_style（段落）" $style
Assert-True "样式作用段落数=1" ($style.Data.styled_count -eq 1)

$fmt = Invoke-Tool "set_paragraph_format" @{
    paragraph_index = 2; alignment = "center"
    space_after = 12; line_spacing = "1.5"; keep_with_next = $true
}
Assert-Success "set_paragraph_format" $fmt
Assert-True "对齐已生效（$($fmt.Data.alignment)）" ($fmt.Data.alignment -eq "center")

$styleByText = Invoke-Tool "set_text_style" @{ find_text = "ALPHA"; italic = $true; color = "blue" }
Assert-Success "set_text_style（find_text）" $styleByText
Assert-True "按文本匹配到 >= 1 处" ($styleByText.Data.styled_count -ge 1)

$applyStyle = Invoke-Tool "apply_style" @{ paragraph_index = 4; style = "quote" }
Assert-Success "apply_style quote" $applyStyle

$styles = Invoke-Tool "list_styles" @{}
Assert-Success "list_styles" $styles
Assert-True "样式列表非空" ($styles.Data.count -gt 0)

# ---------------------------------------------------------------------------
Write-Host "`n[4] 表格" -ForegroundColor Yellow
$table = Invoke-Tool "insert_table" @{
    rows = 3; columns = 3
    data = @(
        @("姓名", "数量", "备注"),
        @("苹果", "10", "红富士"),
        @("香蕉", "20", "进口")
    )
}
Assert-Success "insert_table 3x3" $table
Assert-True "表格索引=1" ($table.Data.table_index -eq 1)
Assert-True "表格行数=3" ($table.Data.rows -eq 3)

$tableData = Invoke-Tool "get_table_data" @{ table_index = 1 }
Assert-Success "get_table_data" $tableData
Assert-True "单元格(1,1)=姓名" ($tableData.Data.data[0][0] -eq "姓名")
Assert-True "单元格(3,2)=20" ($tableData.Data.data[2][1] -eq "20")

$updated = Invoke-Tool "update_table_data" @{ table_index = 1; data = ,@("苹果", "15", "更新后") }
Assert-Success "update_table_data 部分更新" $updated
if ($updated.Data -and $updated.Data.data) {
    Assert-True "更新后(1,2)=15" ($updated.Data.data[0][1] -eq "15")
    Assert-True "未提供行保持不变(2,2)=10" ($updated.Data.data[1][1] -eq "10")
}

$rowsAdded = Invoke-Tool "insert_table_rows" @{ table_index = 1; count = 1; before_row = 2; data = ,@("橙子", "5", "新增行") }
Assert-Success "insert_table_rows before_row=2" $rowsAdded
Assert-True "插入后行数=4" ($rowsAdded.Data.rows -eq 4)

$cellStyle = Invoke-Tool "set_table_cell_style" @{ table_index = 1; row = 1; bold = $true; shading = "#D9E2F3"; alignment = "center" }
Assert-Success "set_table_cell_style" $cellStyle

$layout = Invoke-Tool "set_table_layout" @{ table_index = 1; alignment = "center"; auto_fit = "window"; column_widths = @(120, 80, 160) }
Assert-Success "set_table_layout" $layout

$merged = Invoke-Tool "merge_table_cells" @{ table_index = 1; start_row = 1; start_column = 1; end_row = 1; end_column = 2 }
Assert-Success "merge_table_cells" $merged

$rowDeleted = Invoke-Tool "delete_table_row" @{ table_index = 1; row_index = 4 }
Assert-Success "delete_table_row" $rowDeleted
Assert-True "删除后行数=3" ($rowDeleted.Data.rows -eq 3)

$tableAtPos = Invoke-Tool "insert_table" @{ rows = 2; columns = 2; position = 1 }
Assert-Success "insert_table position=1" $tableAtPos
Assert-True "新表格索引=1（原有表格后移）" ($tableAtPos.Data.table_index -eq 1)
Assert-True "表格总数=2" ($tableAtPos.Data.table_count -eq 2)

# ---------------------------------------------------------------------------
Write-Host "`n[5] 查找替换与书签" -ForegroundColor Yellow
$replace = Invoke-Tool "find_replace_text" @{ find_text = "ALPHA"; replace_text = "BETA"; replace_all = $true }
Assert-Success "find_replace_text" $replace
Assert-True "替换次数 >= 1" ($replace.Data.replacement_count -ge 1)

$found = Invoke-Tool "find_text" @{ text = "BETA"; max_results = 10 }
Assert-Success "find_text" $found
Assert-True "找到 BETA" ($found.Data.match_count -ge 1)

$bookmark = Invoke-Tool "insert_bookmark" @{ name = "e2e_bm"; text = "书签内容" }
Assert-Success "insert_bookmark" $bookmark
$bmRead = Invoke-Tool "get_bookmark_text" @{ name = "e2e_bm" }
Assert-Success "get_bookmark_text" $bmRead
Assert-True "书签文本匹配" ($bmRead.Data.text -eq "书签内容")
$bmDelete = Invoke-Tool "delete_bookmark" @{ name = "e2e_bm" }
Assert-Success "delete_bookmark" $bmDelete
$bmMissing = Invoke-Tool "get_bookmark_text" @{ name = "e2e_bm" }
Assert-ErrorCode "删除后书签不存在" $bmMissing "BOOKMARK_NOT_FOUND"

$link = Invoke-Tool "insert_hyperlink" @{ text = "示例链接"; address = "https://example.com"; screen_tip = "提示" }
Assert-Success "insert_hyperlink" $link
Assert-True "超链接计数 >= 1" ($link.Data.hyperlink_count -ge 1)

# ---------------------------------------------------------------------------
Write-Host "`n[6] 图片 / 目录 / 页眉页脚 / 批注" -ForegroundColor Yellow
New-TestImage $script:TestImagePath
$image = Invoke-Tool "insert_image" @{ path = $script:TestImagePath; width = 160; alignment = "center" }
Assert-Success "insert_image" $image
Assert-True "图片高度等比缩放 > 0" ($image.Data.height -gt 0)

$toc = Invoke-Tool "insert_toc" @{ levels = 3; title = "目录" }
Assert-Success "insert_toc" $toc
Assert-True "目录数量 >= 1" ($toc.Data.toc_count -ge 1)
$tocUpdate = Invoke-Tool "update_toc" @{}
Assert-Success "update_toc" $tocUpdate

$hf = Invoke-Tool "set_header_footer" @{ section_index = 1; header_text = "测试页眉"; footer_text = "测试页脚"; include_page_number = $true }
Assert-Success "set_header_footer" $hf
$hfRead = Invoke-Tool "get_header_footer" @{ section_index = 1 }
Assert-Success "get_header_footer" $hfRead
Assert-True "页眉文本匹配" ($hfRead.Data.header_text -eq "测试页眉")
Assert-True "页脚文本包含" ($hfRead.Data.footer_text -like "*测试页脚*")

$comment = Invoke-Tool "insert_comment" @{ text = "这是一条批注"; anchor_text = "BETA" }
Assert-Success "insert_comment" $comment
$comments = Invoke-Tool "list_comments" @{}
Assert-Success "list_comments" $comments
Assert-True "批注数 >= 1" ($comments.Data.count -ge 1)
$commentDelete = Invoke-Tool "delete_comment" @{ index = 1 }
Assert-Success "delete_comment" $commentDelete

# ---------------------------------------------------------------------------
Write-Host "`n[7] 页面设置 / 分页 / 光标 / 撤销" -ForegroundColor Yellow
$pageSetup = Invoke-Tool "set_page_setup" @{
    section_index = 1; orientation = "landscape"; paper_size = "A4"
    top_margin = 72; bottom_margin = 72; left_margin = 90; right_margin = 90
}
Assert-Success "set_page_setup" $pageSetup
$pageSetupRead = Invoke-Tool "get_page_setup" @{ section_index = 1 }
Assert-Success "get_page_setup" $pageSetupRead
Assert-True "方向=landscape" ($pageSetupRead.Data.orientation -eq "landscape")
Assert-True "纸张=A4" ($pageSetupRead.Data.paper_size -eq "A4")
Assert-True "上边距=72" ([math]::Abs($pageSetupRead.Data.top_margin - 72) -lt 0.5)

$pageBreak = Invoke-Tool "insert_page_break" @{ text = "分页后的内容" }
Assert-Success "insert_page_break" $pageBreak

$sectionBreak = Invoke-Tool "insert_section_break" @{ text = "新节内容" }
Assert-Success "insert_section_break" $sectionBreak
$sectionSetup = Invoke-Tool "get_page_setup" @{ section_index = 2 }
Assert-Success "读取第 2 节页面设置" $sectionSetup
Assert-True "分节后节数 >= 2" ($sectionSetup.Data.section_count -ge 2)

# 排版布局 / 空白检测 / 稳定锚点 / 移动范围 / 批量缩放
$layoutPage = Invoke-Tool "get_page_layout" @{ page = 1; include_paragraphs = $true; max_paragraphs = 300; max_text_chars = 40 }
Assert-Success "get_page_layout(page=1)" $layoutPage
Assert-True "layout page_count >= 1" ($layoutPage.Data.page_count -ge 1)
Assert-True "layout page=1 只返回 1 页" (@($layoutPage.Data.pages).Count -eq 1)
Assert-True "layout paragraphs 非空" (@($layoutPage.Data.paragraphs).Count -ge 1)

$layoutAll = Invoke-Tool "get_page_layout" @{ include_paragraphs = $false; max_paragraphs = 300 }
Assert-Success "get_page_layout(pages only)" $layoutAll
Assert-True "layout pages 非空" (@($layoutAll.Data.pages).Count -ge 1)

$blanks = Invoke-Tool "detect_blanks" @{ threshold = 100 }
Assert-Success "detect_blanks" $blanks
Assert-True "detect_blanks page_count >= 1" ($blanks.Data.page_count -ge 1)
Assert-True "detect_blanks 返回空白页数组" ($null -ne $blanks.Data.blank_pages)

$compactPlan = Invoke-Tool "compact_layout" @{ apply = $false; threshold = 100 }
Assert-Success "compact_layout dry run" $compactPlan
Assert-True "compact_layout planned_count >= 0" ($compactPlan.Data.planned_count -ge 0)

$layoutAnchor = Invoke-Tool "anchor_paragraph" @{ paragraph_index = 1; name = "layout_anchor" }
Assert-Success "anchor_paragraph" $layoutAnchor
Assert-True "anchor bookmark 名称" ($layoutAnchor.Data.bookmark -eq "layout_anchor")
$anchorRead = Invoke-Tool "get_paragraph" @{ bookmark = "layout_anchor" }
Assert-Success "get_paragraph(anchor bookmark)" $anchorRead
Assert-True "anchor 可定位段落" ($anchorRead.Data.paragraph_index -eq 1)

$moveA = Invoke-Tool "add_paragraph" @{ text = "MOVE_RANGE_A" }
$moveB = Invoke-Tool "add_paragraph" @{ text = "MOVE_RANGE_B" }
Assert-Success "add_paragraph(move A)" $moveA
Assert-Success "add_paragraph(move B)" $moveB
$movedRange = Invoke-Tool "move_range" @{
    source_start_paragraph = $moveA.Data.paragraph_index
    target_paragraph = $moveB.Data.paragraph_index
    position = "after"
}
Assert-Success "move_range" $movedRange
Assert-True "move_range moved=true" ($movedRange.Data.moved -eq $true)
$moveText = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
Assert-True "move_range 改变顺序" ($moveText.Data.text.IndexOf("MOVE_RANGE_B") -lt $moveText.Data.text.IndexOf("MOVE_RANGE_A"))

$resizeDry = Invoke-Tool "batch_resize_images" @{ indexes = @(1); width = 100; dry_run = $true }
Assert-Success "batch_resize_images dry run" $resizeDry
Assert-True "batch_resize_images 匹配图片" ($resizeDry.Data.matched -ge 1)
Assert-True "batch_resize_images dry_run=true" ($resizeDry.Data.dry_run -eq $true)
# 交互工具：高亮查找 / 当前上下文 / 选区 / 修改预览
$hlText = "HIGHLIGHT_YELLOW_TARGET"
$hlPara = Invoke-Tool "add_paragraph" @{ text = $hlText }
Assert-Success "add_paragraph(highlight target)" $hlPara
$hlFmt = Invoke-Tool "format_range" @{
    paragraph_index = $hlPara.Data.paragraph_index
    start = 0
    end = $hlText.Length
    highlight = "yellow"
}
Assert-Success "format_range(highlight yellow)" $hlFmt
$hlFind = Invoke-Tool "find_highlighted_text" @{ color = "yellow"; kind = "highlight"; context_chars = 10 }
Assert-Success "find_highlighted_text" $hlFind
Assert-True "find_highlighted_text match_count >= 1" ($hlFind.Data.match_count -ge 1)
$hlMatch = @($hlFind.Data.matches | Where-Object { $_.paragraph_index -eq $hlPara.Data.paragraph_index }) | Select-Object -First 1
Assert-True "find_highlighted_text 命中目标段落" ($null -ne $hlMatch)
Assert-True "find_highlighted_text 文本正确" ($hlMatch.text -eq $hlText)
Assert-True "find_highlighted_text start=0" ($hlMatch.start -eq 0)

$hlRuns = Invoke-Tool "get_paragraph" @{ paragraph_index = $hlPara.Data.paragraph_index; include_runs = $true }
Assert-Success "get_paragraph(highlight runs)" $hlRuns
$hlRun = @($hlRuns.Data.runs | Where-Object { $_.highlight -eq "yellow" }) | Select-Object -First 1
Assert-True "ParagraphRun.highlight=yellow" ($null -ne $hlRun)

$hlSelect = Invoke-Tool "select_range" @{ paragraph_index = $hlPara.Data.paragraph_index; start = 0; end = $hlText.Length; scroll = $false }
Assert-Success "select_range" $hlSelect
Assert-True "select_range 选中目标文字" ($hlSelect.Data.text -eq $hlText)

$hlCtx = Invoke-Tool "get_active_context" @{ before = 1; after = 1; include_runs = $true; include_highlights = $true }
Assert-Success "get_active_context" $hlCtx
Assert-True "get_active_context 当前段落正确" ($hlCtx.Data.paragraph_index -eq $hlPara.Data.paragraph_index)
Assert-True "get_active_context 包含高亮" (@($hlCtx.Data.highlights).Count -ge 1)

$hlPreview = Invoke-Tool "preview_edits" @{ edits = @(
    @{ paragraph_index = $hlPara.Data.paragraph_index; start = 0; end = $hlText.Length; text = "REWRITTEN_YELLOW_TARGET" }
) }
Assert-Success "preview_edits" $hlPreview
Assert-True "preview_edits before 正确" ($hlPreview.Data.changes[0].before -eq $hlText)
Assert-True "preview_edits after 正确" ($hlPreview.Data.changes[0].after -eq "REWRITTEN_YELLOW_TARGET")
$hlTextAfterPreview = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
Assert-True "preview_edits 未修改文档" ($hlTextAfterPreview.Data.text.Contains($hlText))
# 可跳转引用：目标清单 / 内部链接 / REF 域 / 跳转
$refHeading = Invoke-Tool "add_heading" @{ text = "REFERENCE_HEADING_TARGET"; level = 2 }
Assert-Success "add_heading(reference target)" $refHeading
$refHost = Invoke-Tool "add_paragraph" @{ text = "REFERENCE_LINK_HOST" }
Assert-Success "add_paragraph(reference link host)" $refHost
$refTargets = Invoke-Tool "list_reference_targets" @{ include_bookmarks = $true; include_headings = $true; include_captions = $true; max_items = 200 }
Assert-Success "list_reference_targets" $refTargets
Assert-True "reference targets 包含标题" (@($refTargets.Data.targets | Where-Object { $_.target_type -eq "heading" -and $_.text -like "*REFERENCE_HEADING_TARGET*" }).Count -ge 1)
Assert-True "reference targets 包含书签" (@($refTargets.Data.targets | Where-Object { $_.target_type -eq "bookmark" }).Count -ge 1)

$refLink = Invoke-Tool "insert_reference_link" @{
    target_type = "heading"
    target = "REFERENCE_HEADING_TARGET"
    display_text = "见引用标题"
    link_kind = "hyperlink"
    paragraph_index = $refHost.Data.paragraph_index
    position = "end"
}
Assert-Success "insert_reference_link(hyperlink)" $refLink
Assert-True "reference link 已插入" ($refLink.Data.inserted -eq $true)
Assert-True "reference link 自动创建书签" (-not [string]::IsNullOrWhiteSpace($refLink.Data.bookmark))
$refLinks = Invoke-Tool "list_hyperlinks" @{}
Assert-Success "list_hyperlinks(reference)" $refLinks
$refInternal = @($refLinks.Data.hyperlinks | Where-Object { $_.text -eq "见引用标题" -and $_.sub_address -eq $refLink.Data.bookmark })
Assert-True "内部引用超链接存在" ($refInternal.Count -ge 1)

$refGoto = Invoke-Tool "goto_reference" @{ target_type = "heading"; target = "REFERENCE_HEADING_TARGET"; scroll = $false }
Assert-Success "goto_reference(heading)" $refGoto
Assert-True "goto_reference 选中标题" ($refGoto.Data.selection.text -like "*REFERENCE_HEADING_TARGET*")

$refField = Invoke-Tool "insert_reference_link" @{
    target_type = "paragraph"
    target_paragraph = $refHost.Data.paragraph_index
    display_text = "回链"
    link_kind = "ref"
    paragraph_index = $refHost.Data.paragraph_index
    position = "end"
}
Assert-Success "insert_reference_link(ref field)" $refField
Assert-True "REF 引用已插入" ($refField.Data.inserted -eq $true -and $refField.Data.link_kind -eq "ref")
$cursor = Invoke-Tool "insert_text_at_cursor" @{ text = "光标插入内容" }
Assert-Success "insert_text_at_cursor" $cursor

$undo = Invoke-Tool "undo_last" @{ count = 1 }
Assert-Success "undo_last" $undo

$stats = Invoke-Tool "get_document_statistics" @{}
Assert-Success "get_document_statistics" $stats
Assert-True "页数 >= 1" ($stats.Data.pages -ge 1)
Assert-True "字数 >= 1" ($stats.Data.words -ge 1)

# ---------------------------------------------------------------------------
Write-Host "`n[8] P0 新增工具（段落回读/富文本/列表/表格闭环/域/属性/样式/水印/修订/脚注）" -ForegroundColor Yellow

# 段落回读
$readPara = Invoke-Tool "add_paragraph" @{ text = "段落回读测试内容" }
Assert-Success "add_paragraph（回读用）" $readPara
$pd = Invoke-Tool "get_paragraph" @{ paragraph_index = $readPara.Data.paragraph_index }
Assert-Success "get_paragraph" $pd
Assert-True "段落详情含文本" ($pd.Data.text -eq "段落回读测试内容")
Assert-True "段落详情含字号" ($pd.Data.font_size -gt 0)

# 富文本 runs
$runs = Invoke-Tool "add_paragraph_runs" @{ runs = @(
    @{ text = "加粗片段"; bold = $true },
    @{ text = "斜体片段"; italic = $true; color = "#C00000" },
    @{ text = "普通片段" }
) }
Assert-Success "add_paragraph_runs" $runs
$runsIndex = $runs.Data.paragraph_index
$textAfterRuns = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
Assert-True "富文本内容写入" ($textAfterRuns.Data.text -like "*加粗片段斜体片段普通片段*")

# 列表格式
$list = Invoke-Tool "set_list_format" @{ type = "number"; paragraph_index = $runsIndex }
Assert-Success "set_list_format number" $list
$listRead = Invoke-Tool "get_paragraph" @{ paragraph_index = $runsIndex }
Assert-True "列表类型=number" ($listRead.Data.list_type -eq "number")
$listNone = Invoke-Tool "set_list_format" @{ type = "none"; paragraph_index = $runsIndex }
Assert-Success "set_list_format none" $listNone
$listRead2 = Invoke-Tool "get_paragraph" @{ paragraph_index = $runsIndex }
Assert-True "列表已取消" ($listRead2.Data.list_type -eq "none")

# 段落底纹 + 边框
$shade = Invoke-Tool "set_paragraph_shading" @{ paragraph_index = $runsIndex; shading = "#FFF2CC"; border_color = "#BFBFBF"; border_style = "single"; border_width = "thin" }
Assert-Success "set_paragraph_shading" $shade

# 高亮
$highlight = Invoke-Tool "set_text_style" @{ find_text = "BETA"; highlight = "yellow" }
Assert-Success "set_text_style highlight" $highlight
Assert-True "高亮命中 >= 1" ($highlight.Data.styled_count -ge 1)

# 删除文本（指定第 1 处）
$delText = Invoke-Tool "delete_text" @{ text = "普通片段"; occurrence = 1 }
Assert-Success "delete_text" $delText
Assert-True "删除 1 处" ($delText.Data.deleted_count -eq 1)

# 删除段落
$delPara = Invoke-Tool "delete_paragraph" @{ paragraph_index = $runsIndex }
Assert-Success "delete_paragraph" $delPara
Assert-True "删除后段落数减少" ($delPara.Data.paragraph_count -lt $textAfterRuns.Data.paragraph_count)

# 表格闭环
$newTable = Invoke-Tool "insert_table" @{ rows = 2; columns = 2; data = @(@("A", "B"), @("C", "D")) }
Assert-Success "insert_table（闭环测试）" $newTable
$tIndex = $newTable.Data.table_index
$addCol = Invoke-Tool "insert_table_columns" @{ table_index = $tIndex; count = 1; data = @(@("X"), @("Y")) }
Assert-Success "insert_table_columns" $addCol
Assert-True "插入列后 3 列" ($addCol.Data.columns -eq 3)
$delCol = Invoke-Tool "delete_table_column" @{ table_index = $tIndex; column_index = 3 }
Assert-Success "delete_table_column" $delCol
Assert-True "删除列后 2 列" ($delCol.Data.columns -eq 2)
$splitCell = Invoke-Tool "split_table_cell" @{ table_index = $tIndex; row = 1; column = 1; rows = 1; columns = 2 }
Assert-Success "split_table_cell" $splitCell
$rowHeight = Invoke-Tool "set_row_height" @{ table_index = $tIndex; row = 1; height = 40; rule = "exactly" }
Assert-Success "set_row_height" $rowHeight
$tableStyle = Invoke-Tool "set_table_style" @{ table_index = $tIndex; style = "网格表 1 浅色 - 着色 1" }
Assert-Success "set_table_style" $tableStyle
$tablesBefore = (Invoke-Tool "get_active_document_info" @{}).Data.table_count
$delTable = Invoke-Tool "delete_table" @{ table_index = $tIndex }
Assert-Success "delete_table" $delTable
Assert-True "删除后表格数减少" ($delTable.Data.table_count -lt $tablesBefore)

# 域更新
$fields = Invoke-Tool "update_fields" @{}
Assert-Success "update_fields" $fields
Assert-True "fields_updated=true" ($fields.Data.fields_updated -eq $true)

# 文档属性
$setProps = Invoke-Tool "set_document_properties" @{
    title = "E2E 测试文档"; author = "WordMcpServer"; subject = "端到端测试"; keywords = "mcp,test"
    custom = @{ project = "e2e"; stage = "p0" }
}
Assert-Success "set_document_properties" $setProps
Assert-True "标题已写入" ($setProps.Data.title -eq "E2E 测试文档")
$getProps = Invoke-Tool "get_document_properties" @{}
Assert-Success "get_document_properties" $getProps
Assert-True "作者已写入" ($getProps.Data.author -eq "WordMcpServer")
Assert-True "自定义属性已写入" ($getProps.Data.custom.project -eq "e2e")

# 样式管理
$createStyle = Invoke-Tool "create_style" @{ name = "E2E 样式"; type = "paragraph"; font_name = "微软雅黑"; font_size = 14; bold = $true; alignment = "center" }
Assert-Success "create_style" $createStyle
Assert-True "新样式名匹配" ($createStyle.Data.name -eq "E2E 样式")
$modifyStyle = Invoke-Tool "modify_style" @{ name = "E2E 样式"; color = "#C00000"; space_after = 8 }
Assert-Success "modify_style" $modifyStyle
$deleteStyle = Invoke-Tool "delete_style" @{ name = "E2E 样式" }
Assert-Success "delete_style" $deleteStyle

# 水印
$watermark = Invoke-Tool "add_watermark" @{ text = "内部资料"; layout = "diagonal"; transparency = 0.6 }
Assert-Success "add_watermark" $watermark
Assert-True "水印 applied=true" ($watermark.Data.applied -eq $true)
$watermarkRemove = Invoke-Tool "remove_watermark" @{}
Assert-Success "remove_watermark" $watermarkRemove
Assert-True "水印已移除 >= 1" ($watermarkRemove.Data.removed_count -ge 1)

# 修订跟踪
$track = Invoke-Tool "set_track_changes" @{ enabled = $true }
Assert-Success "set_track_changes on" $track
Assert-True "track_changes=true" ($track.Data.track_changes -eq $true)
Invoke-Tool "add_paragraph" @{ text = "修订测试段落" } | Out-Null
$accept = Invoke-Tool "accept_revisions" @{}
Assert-Success "accept_revisions" $accept
Invoke-Tool "set_track_changes" @{ enabled = $false } | Out-Null
$trackOff = Invoke-Tool "set_track_changes" @{ enabled = $false }
Assert-True "track_changes 已关闭" ($trackOff.Data.track_changes -eq $false)

# 脚注
$footnote = Invoke-Tool "insert_footnote" @{ text = "脚注内容测试" }
Assert-Success "insert_footnote" $footnote
Assert-True "脚注数 >= 1" ($footnote.Data.note_count -ge 1)

# ---------------------------------------------------------------------------
Write-Host "`n[9] 论文增强（脚注/尾注管理、内部链接、交叉引用、题注、域）" -ForegroundColor Yellow

# 脚注（锚点文本 + 管理）
$anchorPara = Invoke-Tool "add_paragraph" @{ text = "角标锚点测试文本：数据来源见注。" }
Assert-Success "add_paragraph（锚点）" $anchorPara
$fn2 = Invoke-Tool "insert_footnote" @{ text = "脚注管理测试"; anchor_text = "角标锚点测试文本" }
Assert-Success "insert_footnote（anchor_text）" $fn2
Assert-True "脚注引用段落匹配" ($fn2.Data.reference_paragraph_index -eq $anchorPara.Data.paragraph_index)
$notes = Invoke-Tool "list_notes" @{ note_type = "footnote" }
Assert-Success "list_notes footnote" $notes
Assert-True "脚注数 >= 2" ($notes.Data.count -ge 2)
$note = Invoke-Tool "get_note" @{ note_type = "footnote"; index = $fn2.Data.index }
Assert-Success "get_note" $note
Assert-True "脚注内容匹配" ($note.Data.text -eq "脚注管理测试")
$noteOpts = Invoke-Tool "set_note_options" @{ note_type = "footnote"; number_style = "lower-roman"; numbering_rule = "restart-section"; starting_number = 1 }
Assert-Success "set_note_options" $noteOpts
Assert-True "编号样式=lower-roman" ($noteOpts.Data.number_style -eq "lower-roman")

# 交叉引用（脚注编号）
$xrefNote = Invoke-Tool "insert_cross_reference" @{ reference_type = "footnote"; reference_item = [string]$fn2.Data.index; paragraph_index = $anchorPara.Data.paragraph_index }
Assert-Success "insert_cross_reference footnote" $xrefNote

# 尾注
$en = Invoke-Tool "insert_endnote" @{ text = "尾注管理测试"; paragraph_index = $anchorPara.Data.paragraph_index }
Assert-Success "insert_endnote" $en
$endnotes = Invoke-Tool "list_notes" @{ note_type = "endnote" }
Assert-Success "list_notes endnote" $endnotes
Assert-True "尾注数 >= 1" ($endnotes.Data.count -ge 1)
$delEndnote = Invoke-Tool "delete_note" @{ note_type = "endnote"; index = $en.Data.index }
Assert-Success "delete_note endnote" $delEndnote

# 书签内部链接 + 超链接管理
$bm2 = Invoke-Tool "insert_bookmark" @{ name = "xref_bm"; text = "内部链接目标" }
Assert-Success "insert_bookmark（内部链接）" $bm2
$internalLink = Invoke-Tool "insert_hyperlink" @{ text = "跳转到书签"; bookmark = "xref_bm" }
Assert-Success "insert_hyperlink（bookmark）" $internalLink
$links = Invoke-Tool "list_hyperlinks" @{}
Assert-Success "list_hyperlinks" $links
$internalIndex = $internalLink.Data.index
$internal = @($links.Data.hyperlinks | Where-Object { $_.index -eq $internalIndex })
Assert-True "内部链接已列出" ($internal.Count -eq 1)
if ($internal.Count -eq 1) {
    Assert-True "内部链接 sub_address=xref_bm" ($internal[0].sub_address -eq "xref_bm")
}
$updatedLink = Invoke-Tool "update_hyperlink" @{ index = $internalIndex; text = "跳转到书签（已改）" }
Assert-Success "update_hyperlink" $updatedLink
Assert-True "超链接文本已更新" ($updatedLink.Data.text -eq "跳转到书签（已改）")
$delLink = Invoke-Tool "delete_hyperlinks" @{ index = $internalIndex }
Assert-Success "delete_hyperlinks index" $delLink
Assert-True "删除 1 个超链接" ($delLink.Data.deleted_count -eq 1)

# 交叉引用（书签）
$xrefBm = Invoke-Tool "insert_cross_reference" @{ reference_type = "bookmark"; reference_item = "xref_bm"; paragraph_index = $anchorPara.Data.paragraph_index }
Assert-Success "insert_cross_reference bookmark" $xrefBm

# 富文本上标/下标
$supSub = Invoke-Tool "add_paragraph_runs" @{ runs = @(
    @{ text = "引用标记"; superscript = $true },
    @{ text = "[1]" },
    @{ text = "；化学式 H" },
    @{ text = "2"; subscript = $true },
    @{ text = "O" }
) }
Assert-Success "add_paragraph_runs（上标/下标）" $supSub
$supText = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
Assert-True "上标/下标内容写入" ($supText.Data.text.Contains("引用标记[1]"))

# 题注 + 交叉引用 + 通用域
$caption = Invoke-Tool "insert_caption" @{ label = "图"; title = "测试示意图"; position = "below"; paragraph_index = $supSub.Data.paragraph_index }
Assert-Success "insert_caption" $caption
Assert-True "题注标签已解析" (-not [string]::IsNullOrEmpty($caption.Data.label))
$xrefCap = Invoke-Tool "insert_cross_reference" @{ reference_type = "caption"; caption_label = "图"; reference_item = "1"; reference_kind = "label-and-number"; paragraph_index = $caption.Data.paragraph_index }
Assert-Success "insert_cross_reference caption" $xrefCap
$field = Invoke-Tool "insert_field" @{ field_code = "SEQ 图 \* ARABIC"; paragraph_index = $caption.Data.paragraph_index }
Assert-Success "insert_field SEQ" $field
Assert-True "域已插入" ($field.Data.field_count -ge 1)
$fields2 = Invoke-Tool "update_fields" @{}
Assert-Success "update_fields（论文增强）" $fields2

# 删除脚注
$delNote = Invoke-Tool "delete_note" @{ note_type = "footnote"; index = $fn2.Data.index }
Assert-Success "delete_note footnote" $delNote
$notesAfter = Invoke-Tool "list_notes" @{ note_type = "footnote" }
Assert-True "删除后脚注数减少" ($notesAfter.Data.count -lt $notes.Data.count)

# ---------------------------------------------------------------------------
Write-Host "`n[10] P0 增强（选区/移动/图片/页码/修订/批注/表格/保护/封面）" -ForegroundColor Yellow

# 选区
$sel = Invoke-Tool "get_selection" @{}
Assert-Success "get_selection" $sel
Assert-True "选区类型非空" (-not [string]::IsNullOrEmpty($sel.Data.selection_type))
$goto = Invoke-Tool "goto_page" @{ page = 1 }
Assert-Success "goto_page" $goto
Assert-True "跳转后页码=1" ($goto.Data.page_number -eq 1)
$replaceSel = Invoke-Tool "replace_selection" @{ text = "选区替换测试" }
Assert-Success "replace_selection" $replaceSel
$textAfterReplace = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
Assert-True "选区替换内容写入" ($textAfterReplace.Data.text.Contains("选区替换测试"))

# 段落移动与复制
$moveA = Invoke-Tool "add_paragraph" @{ text = "MOVE-A" }
$moveB = Invoke-Tool "add_paragraph" @{ text = "MOVE-B" }
$moved = Invoke-Tool "move_paragraph" @{ paragraph_index = $moveA.Data.paragraph_index; offset = 1 }
Assert-Success "move_paragraph" $moved
Assert-True "移动后段落在新位置" ($moved.Data.text -eq "MOVE-A")
$movedUp = Invoke-Tool "get_paragraph" @{ paragraph_index = $moveA.Data.paragraph_index }
Assert-True "相邻段落交换正确" ($movedUp.Data.text -eq "MOVE-B")
$paragraphsBeforeCopy = (Invoke-Tool "get_active_document_info" @{}).Data.paragraph_count
$copied = Invoke-Tool "copy_range" @{ source_start_paragraph = $moved.Data.paragraph_index }
Assert-Success "copy_range" $copied
$textAfterCopy = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
$moveACount = ([regex]::Matches($textAfterCopy.Data.text, "MOVE-A")).Count
Assert-True "复制后 MOVE-A 出现 >= 2 次" ($moveACount -ge 2)
$paragraphsAfterCopy = (Invoke-Tool "get_active_document_info" @{}).Data.paragraph_count
Assert-True "复制单段后段落数 +1" ($paragraphsAfterCopy -eq $paragraphsBeforeCopy + 1) "before=$paragraphsBeforeCopy after=$paragraphsAfterCopy"

# 给已有文本加书签
$bmSel = Invoke-Tool "insert_bookmark" @{ name = "bm_sel"; find_text = "MOVE-B" }
Assert-Success "insert_bookmark（find_text）" $bmSel
Assert-True "书签文本匹配" ($bmSel.Data.text -eq "MOVE-B")
$bmSelRead = Invoke-Tool "get_bookmark_text" @{ name = "bm_sel" }
Assert-True "书签可读取" ($bmSelRead.Data.text -eq "MOVE-B")
Invoke-Tool "delete_bookmark" @{ name = "bm_sel" } | Out-Null

# 图片管理
$images = Invoke-Tool "list_images" @{}
Assert-Success "list_images" $images
Assert-True "文档中存在图片" ($images.Data.count -ge 1)
$updatedImage = Invoke-Tool "update_image" @{ kind = "inline"; index = 1; width = 120; alt_text = "e2e 图片" }
Assert-Success "update_image" $updatedImage
Assert-True "图片宽度已更新" ([math]::Abs($updatedImage.Data.width - 120) -lt 1)
$imagesAfter = Invoke-Tool "list_images" @{}
$deletedImage = Invoke-Tool "delete_image" @{ kind = "inline"; index = 1 }
Assert-Success "delete_image" $deletedImage
$imagesDeleted = Invoke-Tool "list_images" @{}
Assert-True "删除后图片数减少" ($imagesDeleted.Data.count -lt $imagesAfter.Data.count)

# 页码与首页页眉
$pageNumbers = Invoke-Tool "set_page_numbers" @{ section_index = 1; number_style = "lower-roman"; starting_number = 5; restart_at_section = $true }
Assert-Success "set_page_numbers" $pageNumbers
Assert-True "页码样式=lower-roman" ($pageNumbers.Data.number_style -eq "lower-roman")
Assert-True "起始编号=5" ($pageNumbers.Data.starting_number -eq 5)
$firstHeader = Invoke-Tool "set_header_footer" @{ section_index = 1; header_type = "first-page"; header_text = "E2E 首页页眉"; different_first_page = $true }
Assert-Success "set_header_footer（first-page）" $firstHeader
$firstHeaderRead = Invoke-Tool "get_header_footer" @{ section_index = 1; header_type = "first-page" }
Assert-True "首页页眉文本匹配" ($firstHeaderRead.Data.header_text -eq "E2E 首页页眉")
Assert-True "首页不同已启用" ($firstHeaderRead.Data.different_first_page -eq $true)

# 修订精细管理
Invoke-Tool "set_track_changes" @{ enabled = $true } | Out-Null
Invoke-Tool "add_paragraph" @{ text = "REVISION-P0" } | Out-Null
$revisions = Invoke-Tool "list_revisions" @{}
Assert-Success "list_revisions" $revisions
Assert-True "存在修订记录" ($revisions.Data.count -ge 1)
$acceptedOne = Invoke-Tool "accept_revision" @{ index = 1 }
Assert-Success "accept_revision" $acceptedOne
Assert-True "接受后修订数减少" ($acceptedOne.Data.revision_count -lt $revisions.Data.count)
Invoke-Tool "set_track_changes" @{ enabled = $false } | Out-Null

# 批注回复与解决
$parentComment = Invoke-Tool "insert_comment" @{ text = "父批注"; anchor_text = "MOVE-A" }
Assert-Success "insert_comment（父批注）" $parentComment
$reply = Invoke-Tool "reply_comment" @{ index = $parentComment.Data.index; text = "回复内容" }
Assert-Success "reply_comment" $reply
$parentRead = Invoke-Tool "get_comment" @{ index = $parentComment.Data.index }
Assert-True "批注回复数=1" ($parentRead.Data.reply_count -eq 1)
$resolved = Invoke-Tool "resolve_comment" @{ index = $parentComment.Data.index; done = $true }
Assert-Success "resolve_comment" $resolved
Assert-True "批注已标记解决" ($resolved.Data.done -eq $true)

# 表格增强
$p0Table = Invoke-Tool "insert_table" @{ rows = 4; columns = 2; data = @(
    @("Name", "Score"),
    @("C", "30"),
    @("A", "10"),
    @("B", "20")
) }
Assert-Success "insert_table（P0 增强）" $p0Table
$p0TableIndex = $p0Table.Data.table_index
$borders = Invoke-Tool "set_table_borders" @{ table_index = $p0TableIndex; style = "single"; width = "thin"; color = "#808080" }
Assert-Success "set_table_borders" $borders
$padding = Invoke-Tool "set_cell_padding" @{ table_index = $p0TableIndex; top = 4; bottom = 4; left = 6; right = 6 }
Assert-Success "set_cell_padding" $padding
$sorted = Invoke-Tool "sort_table" @{ table_index = $p0TableIndex; key_column = 2; ascending = $true; has_header = $true; field_type = "numeric" }
Assert-Success "sort_table" $sorted
$sortedData = Invoke-Tool "get_table_data" @{ table_index = $p0TableIndex }
Assert-True "排序后第一行=A" ($sortedData.Data.data[1][0] -eq "A")
Assert-True "排序后第二行=B" ($sortedData.Data.data[2][0] -eq "B")
$tableToText = Invoke-Tool "convert_table_to_text" @{ table_index = $p0TableIndex; separator = "|" }
Assert-Success "convert_table_to_text" $tableToText
Assert-True "表格已转文本" ($tableToText.Data.table_count -lt $p0Table.Data.table_count)
$tableText = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
Assert-True "转换后的文本包含 A|10" ($tableText.Data.text.Contains("A|10"))
$textFirst = Invoke-Tool "find_text" @{ text = "Name|Score"; max_results = 5 }
$textLast = Invoke-Tool "find_text" @{ text = "C|30"; max_results = 5 }
$textToTable = Invoke-Tool "convert_text_to_table" @{ start_paragraph = $textFirst.Data.matches[0].paragraph_index; end_paragraph = $textLast.Data.matches[0].paragraph_index; columns = 2; separator = "|" }
Assert-Success "convert_text_to_table" $textToTable

# 文档保护与最终状态
$protected = Invoke-Tool "protect_document" @{ type = "read-only" }
Assert-Success "protect_document" $protected
Assert-True "文档已保护" ($protected.Data.protected -eq $true)
$unprotected = Invoke-Tool "unprotect_document" @{}
Assert-Success "unprotect_document" $unprotected
Assert-True "文档已取消保护" ($unprotected.Data.protected -eq $false)
# mark_as_final 在未保存文档上会触发“另存为”对话框并阻塞，先保存文档
$preFinalPath = Join-Path $script:WorkDir "e2e_prefinal.docx"
$preFinalSave = Invoke-Tool "save_document" @{ save_as_path = $preFinalPath; format = "docx" }
Assert-Success "保存文档（标记最终前）" $preFinalSave
$final = Invoke-Tool "mark_as_final" @{ final = $true }
Assert-Success "mark_as_final true" $final
Assert-True "已标记最终状态" ($final.Data.is_final -eq $true)
$notFinal = Invoke-Tool "mark_as_final" @{ final = $false }
Assert-True "已取消最终状态" ($notFinal.Data.is_final -eq $false)

# 封面页
$cover = Invoke-Tool "insert_cover_page" @{ title = "E2E 封面"; subtitle = "副标题"; author = "测试作者"; institution = "测试单位"; date = "2026-10-21" }
Assert-Success "insert_cover_page" $cover
Assert-True "封面段落数=5" ($cover.Data.cover_paragraphs -eq 5)
$coverText = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
Assert-True "封面标题在文档开头" ($coverText.Data.text.StartsWith("E2E 封面"))

# PDF 范围导出与 HTML 另存
$rangePdf = Join-Path $script:WorkDir "e2e_range.pdf"
if (Test-Path $rangePdf) { Remove-Item $rangePdf -Force }
$rangeExport = Invoke-Tool "export_to_pdf" @{ output_path = $rangePdf; range = "from-to"; from_page = 1; to_page = 1 }
Assert-Success "export_to_pdf（from-to）" $rangeExport
Assert-True "范围 PDF 已生成" (Test-Path $rangePdf)
$htmlPath = Join-Path $script:WorkDir "e2e_page.html"
if (Test-Path $htmlPath) { Remove-Item $htmlPath -Force }
$saveHtml = Invoke-Tool "save_document" @{ save_as_path = $htmlPath; format = "html" }
Assert-Success "save_document（html）" $saveHtml
Assert-True "HTML 文件已生成" (Test-Path $htmlPath)

# ---------------------------------------------------------------------------
Write-Host "`n[10.1] 复合工具（空段落 / 图文题注 / 范围格式 / 文档地图 / 代码块）" -ForegroundColor Yellow

$emptyPara = Invoke-Tool "add_paragraph" @{}
Assert-Success "add_paragraph 创建空段落" $emptyPara
$emptyRead = Invoke-Tool "get_paragraph" @{ paragraph_index = $emptyPara.Data.paragraph_index }
Assert-Success "get_paragraph（空段落）" $emptyRead
Assert-True "空段落文本为空" ($emptyRead.Data.text -eq "")

$figAnchor = Invoke-Tool "add_paragraph" @{ text = "图片锚点段落" }
Assert-Success "add_paragraph（图片锚点）" $figAnchor
$figure = Invoke-Tool "insert_figure" @{
    path = $script:TestImagePath
    after_paragraph = $figAnchor.Data.paragraph_index
    width = 120
    alignment = "center"
    caption = "E2E 插图"
    caption_style = "caption"
}
Assert-Success "insert_figure" $figure
Assert-True "insert_figure 返回题注段" ($null -ne $figure.Data.caption_paragraph_index)
$figureText = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
Assert-True "题注文字已写入" ($figureText.Data.text -like "*E2E 插图*")

$fmtPara = Invoke-Tool "add_paragraph" @{ text = "FORMAT_RANGE_TOKEN" }
Assert-Success "add_paragraph（范围格式化）" $fmtPara
$fmt = Invoke-Tool "format_range" @{
    paragraph_index = $fmtPara.Data.paragraph_index
    start = 0
    end = 6
    bold = $true
    color = "#C00000"
}
Assert-Success "format_range" $fmt
Assert-True "format_range applied_count=1" ($fmt.Data.applied_count -eq 1)
$fmtRead = Invoke-Tool "get_paragraph" @{ paragraph_index = $fmtPara.Data.paragraph_index }
Assert-True "format_range 不改变文本" ($fmtRead.Data.text -eq "FORMAT_RANGE_TOKEN")

$code1 = Invoke-Tool "add_paragraph" @{ text = "function y = f(x)" }
$code2 = Invoke-Tool "add_paragraph" @{ text = "y = x.^2; % square" }
$code = Invoke-Tool "format_code_block" @{
    start_paragraph = $code1.Data.paragraph_index
    end_paragraph = $code2.Data.paragraph_index
    language = "matlab"
    theme = "vs-light"
}
Assert-Success "format_code_block" $code
Assert-True "format_code_block 格式化 2 段" ($code.Data.paragraphs_formatted -eq 2)
Assert-True "format_code_block 有 token 着色" ($code.Data.tokens_colored -ge 1)

$map = Invoke-Tool "get_document_map" @{ start_paragraph = 1; max_items = 20; max_text_chars = 40 }
Assert-Success "get_document_map" $map
Assert-True "文档地图返回条目" ($map.Data.returned_count -ge 1)
Assert-True "文档地图含段落索引" ($map.Data.items[0].paragraph_index -ge 1)

$batch = Invoke-Tool "get_paragraphs" @{ start_paragraph = 1; end_paragraph = 3 }
Assert-Success "get_paragraphs" $batch
Assert-True "批量段落返回条目" ($batch.Data.returned_count -ge 1)

# 公式：插入 / 列表 / OMML / 段落标记
$eq = Invoke-Tool "insert_equation" @{ linear = "x^2 + y^2 = z^2"; display = $true; justification = "center" }
Assert-Success "insert_equation" $eq
$eqList = Invoke-Tool "list_equations" @{ include_omml = $false }
Assert-Success "list_equations" $eqList
Assert-True "公式数量 >= 1" ($eqList.Data.count -ge 1)
$eqGet = Invoke-Tool "get_equation" @{ index = 1; include_omml = $true }
Assert-Success "get_equation" $eqGet
Assert-True "公式返回 OMML" ($eqGet.Data.omml -like "*oMath*")
$eqPara = Invoke-Tool "get_paragraph" @{ paragraph_index = $eq.Data.paragraph_index; include_runs = $true }
Assert-Success "get_paragraph（公式段）" $eqPara
Assert-True "公式段 has_equation" ($eqPara.Data.has_equation -eq $true)
Assert-True "公式段 math_justification=center-group" ($eqPara.Data.math_justification -eq "center-group")
$eqConv = Invoke-Tool "convert_equation" @{ index = 1; mode = "linear" }
Assert-Success "convert_equation linear" $eqConv

# 字符区间替换 + 书签定位 + run 摘要
$rrPara = Invoke-Tool "add_paragraph" @{ text = "alpha beta gamma" }
Assert-Success "add_paragraph（区间替换）" $rrPara
$rr = Invoke-Tool "replace_range" @{ paragraph_index = $rrPara.Data.paragraph_index; start = 6; end = 10; text = "BETA" }
Assert-Success "replace_range" $rr
Assert-True "replace_range applied_count=1" ($rr.Data.applied_count -eq 1)
$rrRead = Invoke-Tool "get_paragraph" @{ paragraph_index = $rrPara.Data.paragraph_index }
Assert-True "replace_range 文本正确" ($rrRead.Data.text -eq "alpha BETA gamma")
$rrMany = Invoke-Tool "replace_range" @{ ranges = @(
    @{ paragraph_index = $rrPara.Data.paragraph_index; start = 0; end = 5; text = "ALPHA" },
    @{ paragraph_index = $rrPara.Data.paragraph_index; start = 11; end = 16; text = "GAMMA" }
) }
Assert-Success "replace_range ranges" $rrMany
Assert-True "replace_range ranges applied_count=2" ($rrMany.Data.applied_count -eq 2)
$rrManyRead = Invoke-Tool "get_paragraph" @{ paragraph_index = $rrPara.Data.paragraph_index; include_runs = $true }
Assert-True "多区间替换文本正确" ($rrManyRead.Data.text -eq "ALPHA BETA GAMMA")
Assert-True "get_paragraph runs 非空" (@($rrManyRead.Data.runs).Count -ge 1)

$rrBm = Invoke-Tool "insert_bookmark" @{ name = "e2e_para_bm"; paragraph_index = $rrPara.Data.paragraph_index }
Assert-Success "insert_bookmark（段落锚点）" $rrBm
$rrByBm = Invoke-Tool "get_paragraph" @{ bookmark = "e2e_para_bm" }
Assert-Success "get_paragraph（bookmark）" $rrByBm
Assert-True "bookmark 定位文本正确" ($rrByBm.Data.text -eq "ALPHA BETA GAMMA")
$rrFmtBm = Invoke-Tool "format_range" @{ bookmark = "e2e_para_bm"; bold = $true }
Assert-Success "format_range（bookmark）" $rrFmtBm
Assert-True "bookmark 格式化 applied_count=1" ($rrFmtBm.Data.applied_count -eq 1)

# insert_xml：Word 2003 WordML
$wordml = '<?xml version="1.0"?><w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml"><w:body><w:p><w:r><w:t>WORDML_E2E</w:t></w:r></w:p></w:body></w:wordDocument>'
$insXml = Invoke-Tool "insert_xml" @{ paragraph_index = $rrPara.Data.paragraph_index; start = 0; end = 0; xml = $wordml }
Assert-Success "insert_xml（WordML）" $insXml
$textAfterXml = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
Assert-True "WordML 内容已写入" ($textAfterXml.Data.text -like "*WORDML_E2E*")

# document map 分页
$mapPage = Invoke-Tool "get_document_map" @{ start_paragraph = 1; max_items = 2; max_text_chars = 10 }
Assert-Success "get_document_map（分页）" $mapPage
Assert-True "map 分页 truncated=true" ($mapPage.Data.truncated -eq $true)
Assert-True "map 分页 next_start=3" ($mapPage.Data.next_start -eq 3)

# 页面内容截图（EnhMetaFileBits）
$pageShotPath = Join-Path $script:WorkDir "e2e_page.png"
if (Test-Path $pageShotPath) { Remove-Item $pageShotPath -Force }
$pageShot = Invoke-Tool "capture_page_image" @{ page = 1; output_path = $pageShotPath; format = "png"; scale = 0.5 }
Assert-Success "capture_page_image" $pageShot
Assert-True "页面截图文件已生成" (Test-Path $pageShotPath)
Assert-True "页面截图大小 > 0" ((Get-Item $pageShotPath).Length -gt 0)

# apply_batch：dry_run / 原子执行 / 失败回滚
$batchDry = Invoke-Tool "apply_batch" @{
    dry_run = $true
    ops = @(
        @{ tool = "add_paragraph"; arguments = @{ text = "BATCH_DRY_RUN_SHOULD_NOT_EXIST" } },
        @{ tool = "format_range"; arguments = @{ paragraph_index = 1; font_size = 10 } }
    )
}
Assert-Success "apply_batch dry_run" $batchDry
Assert-True "dry_run applied_count=0" ($batchDry.Data.applied_count -eq 0)
$textAfterDry = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
Assert-True "dry_run 不写入文档" (-not $textAfterDry.Data.text.Contains("BATCH_DRY_RUN_SHOULD_NOT_EXIST"))

$batchOk = Invoke-Tool "apply_batch" @{
    atomic = $true
    ops = @(
        @{ tool = "add_paragraph"; arguments = @{ text = "BATCH_ONE" } },
        @{ tool = "add_paragraph"; arguments = @{ text = "BATCH_TWO" } }
    )
}
Assert-Success "apply_batch atomic" $batchOk
Assert-True "apply_batch applied_count=2" ($batchOk.Data.applied_count -eq 2)
$textBatch = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
Assert-True "批量内容已写入" ($textBatch.Data.text -like "*BATCH_ONE*BATCH_TWO*")

$batchFail = Invoke-Tool "apply_batch" @{
    atomic = $true
    ops = @(
        @{ tool = "add_paragraph"; arguments = @{ text = "BATCH_ROLLBACK" } },
        @{ tool = "insert_image"; arguments = @{ path = "C:\not_exists_batch_9f8e7d.png" } }
    )
}
Assert-ErrorCode "apply_batch 失败" $batchFail "FILE_NOT_FOUND"
$textAfterRollback = Invoke-Tool "get_document_text" @{ max_chars = 50000 }
Assert-True "失败批次已回滚" (-not $textAfterRollback.Data.text.Contains("BATCH_ROLLBACK"))

# ---------------------------------------------------------------------------
Write-Host "`n[11] 错误路径" -ForegroundColor Yellow

$badTable = Invoke-Tool "get_table_data" @{ table_index = 99 }
Assert-ErrorCode "get_table_data 越界" $badTable "TABLE_NOT_FOUND"

$badParagraph = Invoke-Tool "set_paragraph_format" @{ paragraph_index = 9999; alignment = "center" }
Assert-ErrorCode "set_paragraph_format 段落越界" $badParagraph "PARAGRAPH_OUT_OF_RANGE"

$badImage = Invoke-Tool "insert_image" @{ path = "C:\not_exists_9f8e7d.png" }
Assert-ErrorCode "insert_image 文件不存在" $badImage "FILE_NOT_FOUND"

$noTarget = Invoke-Tool "set_text_style" @{ bold = $true }
Assert-ErrorCode "set_text_style 缺目标" $noTarget "INVALID_PARAMS"

# ---------------------------------------------------------------------------
Write-Host "`n[12] 保存 / 备份 / 导出 / 打开 / 关闭" -ForegroundColor Yellow
if (Test-Path $script:TestDocPath) { Remove-Item $script:TestDocPath -Force }
if (Test-Path $script:TestPdfPath) { Remove-Item $script:TestPdfPath -Force }
if (Test-Path $script:BackupPath) { Remove-Item $script:BackupPath -Force }

$save = Invoke-Tool "save_document" @{ save_as_path = $script:TestDocPath; format = "docx" }
Assert-Success "save_document 另存为 docx" $save
Assert-True "docx 文件已生成" (Test-Path $script:TestDocPath)
Assert-True "文档 saved=true" ($save.Data.saved -eq $true)
Assert-True "save path 是完整文件路径" ($save.Data.path -eq $save.Data.full_name)
Assert-True "save directory 与完整路径不同" ($save.Data.directory -ne $save.Data.full_name)

$backup = Invoke-Tool "backup_document" @{ backup_path = $script:BackupPath }
Assert-Success "backup_document" $backup
Assert-True "备份文件已生成" (Test-Path $script:BackupPath)

$pdf = Invoke-Tool "export_to_pdf" @{ output_path = $script:TestPdfPath }
Assert-Success "export_to_pdf" $pdf
Assert-True "PDF 文件已生成" (Test-Path $script:TestPdfPath)
Assert-True "PDF 大小 > 0" ($pdf.Data.size_bytes -gt 0)

$close = Invoke-Tool "close_document" @{ save_changes = $false }
Assert-Success "close_document" $close

$docsAfterClose = Invoke-Tool "list_documents" @{}
if ($docsAfterClose.Data.count -eq 0) {
    $noDoc = Invoke-Tool "get_active_document_info" @{}
    Assert-ErrorCode "关闭后无活动文档" $noDoc "DOC_NOT_OPEN"
}

$open = Invoke-Tool "open_document" @{ path = $script:TestDocPath }
Assert-Success "open_document" $open
Assert-True "打开文档名匹配" ($open.Data.name -like "*e2e_test*")
Assert-True "open path 是完整文件路径" ($open.Data.path -eq $open.Data.full_name)

$docs = Invoke-Tool "list_documents" @{}
Assert-Success "list_documents" $docs
Assert-True "至少 1 个打开文档" ($docs.Data.count -ge 1)
Assert-True "list_documents path 是完整文件路径" ($docs.Data.documents[0].path -eq $docs.Data.documents[0].full_name)

# activate_document 与 apply_style all=true 在独立文档上验证
$newDoc2 = Invoke-Tool "new_document" @{}
Assert-Success "new_document（第二文档）" $newDoc2

# 正文样式 + 手工编号标题的 outline 降级识别
Invoke-Tool "add_paragraph" @{ text = "1 Manual Heading" } | Out-Null
Invoke-Tool "add_paragraph" @{ text = "1.1 Sub Heading" } | Out-Null
$manualOutline = Invoke-Tool "get_document_outline" @{}
Assert-Success "get_document_outline（手工标题）" $manualOutline
Assert-True "outline fallback_used=true" ($manualOutline.Data.fallback_used -eq $true)
Assert-True "outline 识别手工标题 >= 2" ($manualOutline.Data.heading_count -ge 2)
Assert-True "outline source=manual" ($manualOutline.Data.items[0].source -eq "manual")

$finalUnsaved = Invoke-Tool "mark_as_final" @{ final = $true }
Assert-ErrorCode "mark_as_final 未保存文档报错" $finalUnsaved "OPERATION_FAILED"
Invoke-Tool "add_paragraph" @{ text = "AllOne" } | Out-Null
Invoke-Tool "add_paragraph" @{ text = "AllTwo" } | Out-Null
$allStyle = Invoke-Tool "apply_style" @{ all = $true; style = "normal" }
Assert-Success "apply_style all=true" $allStyle
Assert-True "应用到全部段落（>=2）" ($allStyle.Data.applied_count -ge 2)
$activate = Invoke-Tool "activate_document" @{ index = 1 }
Assert-Success "activate_document index=1" $activate
$docsNow = Invoke-Tool "list_documents" @{}
Assert-True "activate 后第一个文档为活动" ($docsNow.Data.documents[0].active -eq $true)
Invoke-Tool "close_document" @{ name = $newDoc2.Data.name; save_changes = $false } | Out-Null

if (-not $KeepDocument) {
    Invoke-Tool "close_document" @{ save_changes = $false } | Out-Null
    Invoke-Tool "new_document" @{} | Out-Null
}

# ---------------------------------------------------------------------------
Write-Host ""
Write-Host "=== 结果：$script:PassCount 通过，$script:FailCount 失败 ===" -ForegroundColor $(if ($script:FailCount -eq 0) { "Green" } else { "Red" })
if ($script:FailCount -gt 0) { exit 1 }
exit 0
