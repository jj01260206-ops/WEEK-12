# generate_word_doc.ps1
param()

$basePath = (Get-Location).Path
$docPath = Join-Path $basePath "航運行政人員Excel基礎資料前處理操作手冊.docx"
$imgDir = Join-Path $basePath "images"

Write-Host "啟動 Word 應用程式建立手冊..."
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

$doc = $word.Documents.Add()

# 頁面邊界設定 (標準 2.54 cm = 72 pt)
$doc.PageSetup.TopMargin = 72
$doc.PageSetup.BottomMargin = 72
$doc.PageSetup.LeftMargin = 72
$doc.PageSetup.RightMargin = 72

# 常數定義
$wdPageBreak = 7
$wdAlignParagraphCenter = 1
$wdAlignParagraphLeft = 0
$wdAlignParagraphRight = 2
$wdAlignParagraphJustify = 3
$wdCollapseEnd = 0
$wdFieldPage = 33
$wdFieldNumPages = 26

# 字型輔助函數
function Add-CoverPage($doc) {
    $sel = $doc.Application.Selection
    $sel.ParagraphFormat.Alignment = $wdAlignParagraphCenter
    
    # 空白行墊高
    for ($i = 0; $i -lt 3; $i++) { $sel.TypeParagraph() }
    
    # 標題
    $sel.Font.Name = "微軟正黑體"
    $sel.Font.Size = 28
    $sel.Font.Bold = $true
    $sel.Font.Color = 0x804000 # 深海軍藍
    $sel.TypeText("航運行政人員 MS Excel`n基礎資料前處理操作手冊`n")
    
    $sel.Font.Size = 15
    $sel.Font.Bold = $false
    $sel.Font.Color = 0x2E8B57 # 海洋綠
    $sel.TypeText("—— 從髒資料到高價值航運決策分析的標準化作業指引`n`n")
    
    $sel.ParagraphFormat.Alignment = $wdAlignParagraphCenter
    # 插入首頁視覺圖（流程圖）
    $fig2Path = Join-Path $imgDir "fig2_pipeline_workflow.png"
    if (Test-Path $fig2Path) {
        $shape = $doc.InlineShapes.AddPicture($fig2Path, $false, $true, $sel.Range)
        $shape.Width = 440
        $shape.Height = 192
    }
    
    for ($i = 0; $i -lt 3; $i++) { $sel.TypeParagraph() }
    
    # 元數據資訊框
    $sel.Font.Size = 11
    $sel.Font.Bold = $false
    $sel.Font.Color = 0x333333
    $sel.TypeText("受眾對象：航運物流、海運承攬、報關行行政人員與 Excel 初學者`n")
    $sel.TypeText("核心工具：Microsoft Excel 365 / 2021 / 2019`n")
    $sel.TypeText("專案版本：v1.0.0 (航運實務專用版)`n")
    $sel.TypeText("發布日期：2026 年 11 月`n")
    $sel.TypeText("教材資源：內附 30 筆示範檔 + 300 筆多情境實戰練習檔`n")
    
    # 分頁符號
    $sel.InsertBreak($wdPageBreak)
}

function Add-Paragraph($doc, $text, $styleName="Normal", $spaceAfter=6, $isBold=$false, $color=0x000000, $fontSize=11, $align=0) {
    $sel = $doc.Application.Selection
    $sel.ParagraphFormat.Alignment = $align
    $sel.ParagraphFormat.SpaceAfter = $spaceAfter
    $sel.Font.Name = "微軟正黑體"
    $sel.Font.Size = $fontSize
    $sel.Font.Bold = $isBold
    $sel.Font.Color = $color
    $sel.TypeText($text + "`n")
}

function Add-Heading1($doc, $text) {
    # 每章必從頁首開始
    $sel = $doc.Application.Selection
    $sel.InsertBreak($wdPageBreak)
    $sel.ParagraphFormat.Alignment = 0
    $sel.ParagraphFormat.SpaceBefore = 12
    $sel.ParagraphFormat.SpaceAfter = 12
    $sel.Font.Name = "微軟正黑體"
    $sel.Font.Size = 20
    $sel.Font.Bold = $true
    $sel.Font.Color = 0x804000 # 深海藍
    $sel.TypeText($text + "`n")
}

function Add-Heading2($doc, $text) {
    $sel = $doc.Application.Selection
    $sel.ParagraphFormat.SpaceBefore = 10
    $sel.ParagraphFormat.SpaceAfter = 6
    $sel.Font.Name = "微軟正黑體"
    $sel.Font.Size = 14
    $sel.Font.Bold = $true
    $sel.Font.Color = 0x228B22 # 墨綠色
    $sel.TypeText($text + "`n")
}

function Add-Heading3($doc, $text) {
    $sel = $doc.Application.Selection
    $sel.ParagraphFormat.SpaceBefore = 6
    $sel.ParagraphFormat.SpaceAfter = 4
    $sel.Font.Name = "微軟正黑體"
    $sel.Font.Size = 12
    $sel.Font.Bold = $true
    $sel.Font.Color = 0x333333
    $sel.TypeText($text + "`n")
}

function Add-Callout($doc, $title, $body, $colorHex=0x0284C7) {
    $sel = $doc.Application.Selection
    $sel.ParagraphFormat.SpaceBefore = 6
    $sel.ParagraphFormat.SpaceAfter = 6
    
    # 建立 1x1 表格做為 Callout 卡片
    $tbl = $doc.Tables.Add($sel.Range, 1, 1)
    $tbl.Borders.Enable = 1
    $tbl.Borders.OutsideColor = $colorHex
    $tbl.Borders.OutsideLineWidth = 12 # 1.5 pt
    $cell = $tbl.Cell(1, 1)
    $cell.Range.Shading.BackgroundPatternColor = 0xF8FAFC
    $cell.Range.Font.Name = "微軟正黑體"
    $cell.Range.Font.Size = 10
    $cell.Range.Font.Color = 0x333333
    $cell.Range.Text = "【$title】`r`n$body"
    
    $sel.SetRange($tbl.Range.End + 1, $tbl.Range.End + 1)
    $sel.TypeParagraph()
}

function Add-ImageWithCaption($doc, $imgName, $captionText, $figNo) {
    $sel = $doc.Application.Selection
    $imgPath = Join-Path $imgDir $imgName
    if (Test-Path $imgPath) {
        $sel.ParagraphFormat.Alignment = 1 # 置中
        $shape = $doc.InlineShapes.AddPicture($imgPath, $false, $true, $sel.Range)
        $shape.Width = 460
        $shape.Height = ($shape.Height * (460 / $shape.Width))
        $sel.TypeParagraph()
        
        # 圖標題
        $sel.Font.Name = "微軟正黑體"
        $sel.Font.Size = 9.5
        $sel.Font.Bold = $true
        $sel.Font.Color = 0x666666
        $sel.TypeText("圖 $figNo ：$captionText`n`n")
        $sel.ParagraphFormat.Alignment = 0 # 恢復靠左
    }
}

# ==========================================
# 開始編排手冊內容
# ==========================================
Write-Host "1. 繪製封面..."
Add-CoverPage $doc

# ------------------------------------------
# 目錄與圖表目錄頁
# ------------------------------------------
Write-Host "2. 建立章節目錄與圖表目錄..."
$sel = $doc.Application.Selection
$sel.Font.Name = "微軟正黑體"
$sel.Font.Size = 18
$sel.Font.Bold = $true
$sel.Font.Color = 0x804000
$sel.TypeText("文件導覽目錄 (Table of Contents)`n`n")

# 手動建立排版優雅的導覽目錄結構
$tocItems = @(
    @("第一章、航運行政人員的 MS Excel 核心介面導覽", "Page 3"),
    @("  1.1 航運行政人員為什麼必須精通 Excel 資料前處理？", "Page 3"),
    @("  1.2 Excel 操作介面五大核心作業區詳解", "Page 4"),
    @("  1.3 航運行政必備 10 大黃金快捷鍵", "Page 5"),
    @("第二章、資料分析前哨站：資料前處理的關鍵常識", "Page 6"),
    @("  2.1 航運「髒資料 (Dirty Data)」的成因與企業代價", "Page 6"),
    @("  2.2 資料品質檢核的六大核心維度", "Page 7"),
    @("  2.3 前處理不可逆原則與資料備份黃金準則", "Page 8"),
    @("第三章、30 筆航運示範資料實戰演練：功能與函數深度解析", "Page 9"),
    @("  3.1 30 筆示範資料集結構診斷與缺陷清單", "Page 9"),
    @("  3.2 文字清理：TRIM、UPPER、PROPER 解決空白與大小寫", "Page 10"),
    @("  3.3 結構拆分：使用「資料剖析」分割櫃號與櫃型", "Page 11"),
    @("  3.4 業務防重：利用「刪除重複項」精確剔除重複提單", "Page 12"),
    @("  3.5 日期標準化：DATEVALUE、SUBSTITUTE 統一報關與開航日", "Page 13"),
    @("  3.6 數值清洗：VALUE、SUBSTITUTE 剔除單位與 IFERROR 防錯", "Page 14"),
    @("  3.7 空值補齊：特殊目標 (Go To Special) 與 Ctrl+Enter 神技", "Page 15"),
    @("  3.8 清洗成果檢核與標準報表對照", "Page 16"),
    @("第四章、300 筆多情境航運實戰題庫與解題全攻略", "Page 17"),
    @("  4.1 300 筆實戰情境資料庫維度架構說明", "Page 17"),
    @("  4.2 八大實戰任務解題 SOP 步驟詳解", "Page 18"),
    @("  4.3 成果驗證指標與樞紐分析交叉核算", "Page 20"),
    @("第五章、航運行政資料規範化標準作業程序 (SOP) 與最佳實踐", "Page 21"),
    @("  5.1 航運前處理標準作業程序 (SOP) 檢核清單", "Page 21"),
    @("  5.2 建立輸入端資料驗證機制 (Data Validation)", "Page 22"),
    @("第六章、參考文獻與進階學習資源", "Page 23")
)

foreach ($item in $tocItems) {
    $sel.Font.Name = "微軟正黑體"
    $sel.Font.Size = 10.5
    $sel.Font.Bold = ($item[0] -notmatch "^\s{2}")
    $sel.Font.Color = if ($item[0] -notmatch "^\s{2}") { 0x804000 } else { 0x333333 }
    $sel.TypeText($item[0].PadRight(60, '.') + " " + $item[1] + "`n")
}

$sel.TypeParagraph()
$sel.Font.Size = 16
$sel.Font.Bold = $true
$sel.Font.Color = 0x804000
$sel.TypeText("圖表目錄 (List of Figures & Tables)`n`n")

$figList = @(
    @("圖 1：Excel 365 / 2021 操作介面導覽與資料前處理關鍵作業區", "Page 4"),
    @("圖 2：航運事務資料前處理標準化流程（5 大核心維度 Pipeline）", "Page 7"),
    @("圖 3：30 筆航運示範資料原始髒資料檢視（標註 6 大典型資料缺陷）", "Page 9"),
    @("圖 4：文字清理實戰：使用 TRIM、UPPER、PROPER 函數清除空格並統一大小寫", "Page 10"),
    @("圖 5：異構日期前處理：使用 SUBSTITUTE 與 DATEVALUE 統一轉為標準 ISO 日期", "Page 13"),
    @("圖 6：結構重組實戰：使用 Excel 資料剖析將複合櫃號拆分為標準櫃號與櫃型", "Page 11"),
    @("圖 7：剔除重複提單：使用「刪除重複項」確保每筆航運提單訂單唯一無二", "Page 12"),
    @("圖 8：空值批次填補：使用「特殊目標：空格」+ Ctrl+Enter 一秒填補遺漏值", "Page 15"),
    @("圖 9：數值清洗與防錯：使用 VALUE、SUBSTITUTE 與 IF 排除負值與文字型運費", "Page 14"),
    @("圖 10：前處理完成：30 筆航運示範資料標準化清洗後全貌", "Page 16"),
    @("圖 11：300 筆實戰練習題架構：全球 10 大航商、複合航線與多情境資料前處理挑戰", "Page 17")
)

foreach ($fg in $figList) {
    $sel.Font.Name = "微軟正黑體"
    $sel.Font.Size = 10
    $sel.Font.Bold = $false
    $sel.Font.Color = 0x444444
    $sel.TypeText($fg[0].PadRight(65, '.') + " " + $fg[1] + "`n")
}

# ==========================================
# 第一章
# ==========================================
Write-Host "3. 建立第一章..."
Add-Heading1 $doc "第一章、航運行政人員的 MS Excel 核心介面導覽"

Add-Heading2 $doc "1.1 航運行政人員為什麼必須精通 Excel 資料前處理？"
Add-Paragraph $doc "在現代國際航運與全球供應鏈生態系中，航運行政人員每日面臨龐大的資料洪流，包括海運提單（Bill of Lading, B/L）、貨櫃動態跟蹤表、海關報關清單、船期表（Sailing Schedule）以及貨代應收應付帳單。這些資料來源極度分散，涵蓋 EDI 電子數據交換、各地報關行人工登打、海外代理發送的各類 CSV/TXT 文件以及 PDF 轉存試算表。"
Add-Paragraph $doc "根據航運大數據與供應鏈管理的業界統計，資料分析與報表產製過程中高達 70% 至 80% 的工作時間均耗費在『資料清洗與前處理（Data Preprocessing）』上。若未經妥善前處理，資料中隱藏的『隱形空白』、『異構日期格式』、『文字型數字』與『重複提單號』將直接導致樞紐分析表失真、運費加總短少數十萬美元，甚至造成危險品漏申報遭海關扣押的重大營運危機。"
Add-Paragraph $doc "本手冊專為無程式背景之航運初學者量身打造，摒棄繁雜深奧的程式代碼，聚焦於微軟 MS Excel 內建最強大的功能選項與實用函數，引領學員建立嚴謹、標準化且高效率的航運資料前處理作業習慣。"

Add-Heading2 $doc "1.2 Excel 操作介面五大核心作業區詳解"
Add-Paragraph $doc "熟練掌握 Excel 的操作介面是精準操作資料前處理的基石。啟動 Excel 活頁簿後，畫面主要由以下五大關鍵作業區構成（如圖 1 所示）："

Add-ImageWithCaption $doc "fig1_excel_interface.png" "Excel 365 / 2021 操作介面導覽與資料前處理關鍵作業區" 1

Add-Heading3 $doc "① 快速存取工具列 (Quick Access Toolbar)"
Add-Paragraph $doc "位於視窗最頂端左側。強烈建議初學者將常用指令置於此處，例如【自動儲存】、【復原 (Ctrl+Z)】與【重複執行 (Ctrl+Y)】。在進行如『刪除重複項』或『取代文字』等不可逆之大量清洗動作時，一旦發現操作失誤，第一時間按 Ctrl+Z 即可挽救原始資料。"

Add-Heading3 $doc "② 功能區索引標籤與指令群組 (Ribbon)"
Add-Paragraph $doc "Excel 功能區以頁籤分類，對於航運資料前處理而言，最重要的三大頁籤為："
Add-Paragraph $doc "• 【常用 (Home)】：包含剪貼簿、字型對齊、數值格式（將一般文字轉為貨幣/千分位）、以及關鍵的【尋找與選取 -> 特殊目標】。"
Add-Paragraph $doc "• 【公式 (Formulas)】：文字函數庫（TRIM、UPPER、PROPER、SUBSTITUTE）、日期函數庫（DATEVALUE、TEXT、YEAR、MONTH）與邏輯防錯函數（IF、IFERROR）。"
Add-Paragraph $doc "• 【資料 (Data)】：前處理最強大的重型武器集散地，包含【資料剖析 (Text to Columns)】、【刪除重複項 (Remove Duplicates)】、【快速填入 (Flash Fill)】與【資料驗證 (Data Validation)】。"

Add-Heading3 $doc "③ 名稱方塊 (Name Box) 與 資料編輯列 (Formula Bar)"
Add-Paragraph $doc "位於功能區下方。左側為『名稱方塊』，顯示當前游標所在儲存格代號（例如 B2），亦可用於快速跳轉範圍；右側為『資料編輯列』，顯示儲存格內的真實底層內容。初學者需特別注意：儲存格內顯示的內容（如『2026/11/05』）可能只是外觀格式，其真實底層在編輯列中若顯示為純文字，將直接影響運算判定。"

Add-Heading3 $doc "④ 儲存格網格編輯區 (Worksheet Grid)"
Add-Paragraph $doc "由 1,048,576 列與 16,384 欄構成的矩陣工作區。航運資料必須嚴格遵循『扁平化二維資料表（Tidy Data）』規範：第一列為純英文或中英對照的欄位名稱（Header），每列代表一筆獨立的提單訂單或貨櫃紀錄，絕不可在資料中間插入空白列或隨意合併儲存格！"

Add-Heading3 $doc "⑤ 工作表標籤 (Sheet Tabs) 與 狀態列 (Status Bar)"
Add-Paragraph $doc "位於視窗底部。左側為工作表標籤，標準前處理作業規範要求保留『原始資料（RawData）』工作表，另建『標準清洗完成（CleanData）』工作表。底部的狀態列則在框選數值範圍時，即時動態呈現『平均值、項目計數、加總』，是檢核清洗後數值型態是否正常的極佳快篩工具。"

Add-Heading2 $doc "1.3 航運行政必備 10 大黃金快捷鍵"
Add-Paragraph $doc "記住以下 10 個核心快捷鍵，可使平日處理提單資料的效率提升 3 倍以上："

$shortcutTbl = $doc.Tables.Add($doc.Application.Selection.Range, 11, 3)
$shortcutTbl.Borders.Enable = 1
$shortcutTbl.Borders.OutsideColor = 0x228B22
$shortcutTbl.Rows.Item(1).Range.Shading.BackgroundPatternColor = 0x804000
$shortcutTbl.Rows.Item(1).Range.Font.Color = 0xFFFFFF
$shortcutTbl.Rows.Item(1).Range.Font.Bold = $true

$sHeaders = @("快捷鍵 (Shortcut)", "對應功能說明", "航運行政實務應用情境")
for ($i = 0; $i -lt 3; $i++) { $shortcutTbl.Cell(1, $i + 1).Range.Text = $sHeaders[$i] }

$sData = @(
    @("Ctrl + A", "全選全工作表或連續資料區塊", "快速框選整份 300 筆提單資料以進行批次字型設定或複製"),
    @("Ctrl + Shift + ↓", "從當前格快速選取至該欄最後一筆資料", "選取整欄 300 筆提單號或運費，無需辛苦滾動滑鼠滾輪"),
    @("Ctrl + H", "開啟【尋找與取代】視窗", "批次將貨物毛重中的文字 'KGS' 或運費 '$' 一鍵替換為空白"),
    @("Ctrl + G (或 F5)", "開啟【到 (Go To)】視窗", "點擊左下角【特殊】，快速選取全工作表所有空白儲存格 (Blanks)"),
    @("Ctrl + Enter", "在多個已選取儲存格中同時輸入相同內容", "搭配特殊目標選定空格後，一秒為所有空白備註填入 '無特殊備註'"),
    @("Ctrl + E", "啟動【快速填入 (Flash Fill)】(AI 樣式辨識)", "輸入第一個範例貨櫃號後按此鍵，Excel 自動依樣式拆解出剩餘 299 個櫃號"),
    @("Ctrl + 1", "開啟【儲存格格式 (Format Cells)】視窗", "快速進入自訂格式，設定日期為 'yyyy-mm-dd' 或運費為貨幣千分位"),
    @("Alt + ↓", "在當前儲存格開啟該欄已輸入文字之歷史下拉選單", "在輸入裝貨港 (POL) 或貨態時，快速挑選既有代碼避免打錯字"),
    @("Ctrl + C / Ctrl + Alt + V", "複製 / 開啟【選擇性貼上】視窗", "完成 TRIM/DATEVALUE 運算後，選擇【值 (Values)】固化數據去除公式"),
    @("Ctrl + Z / Ctrl + Y", "復原上一步 / 重做下一步", "操作失誤時即時挽救原始資料，防止資料損毀不可逆")
)

for ($r = 0; $r -lt $sData.Length; $r++) {
    for ($c = 0; $c -lt 3; $c++) {
        $cell = $shortcutTbl.Cell($r + 2, $c + 1)
        $cell.Range.Text = $sData[$r][$c]
        $cell.Range.Font.Size = 9.5
        if ($c -eq 0) { $cell.Range.Font.Bold = $true; $cell.Range.Font.Color = 0x0284C7 }
    }
}
$doc.Application.Selection.SetRange($shortcutTbl.Range.End + 1, $shortcutTbl.Range.End + 1)
$doc.Application.Selection.TypeParagraph()

# ==========================================
# 第二章
# ==========================================
Write-Host "4. 建立第二章..."
Add-Heading1 $doc "第二章、資料分析前哨站：資料前處理的關鍵常識"

Add-Heading2 $doc "2.1 航運「髒資料 (Dirty Data)」的成因與企業代價"
Add-Paragraph $doc "在航運實務中，所謂『髒資料』是指存在缺失、畸形、矛盾、格式混亂或邏輯錯誤的原始數據。航運行政日常資料之所以會淪為髒資料，主要根源於以下三個面向："
Add-Paragraph $doc "1. 跨系統與 EDI 介接斷層：船公司（如長榮 EMC、馬士基 MSK）、港口碼頭（如高雄港、鹿特丹港）、海關關港貿單一窗口與企業內部 ERP/TMS 系統的資料交換格式不一，在匯入匯出過程中常夾帶不可見的定位字元、換行符或將日期解析為純文字數字。"
Add-Paragraph $doc "2. 人工重複登打與非標準化慣性：航運業務人員為圖快速，習慣以簡寫（如把 'TWKHH' 打成 'khh' 或 'KHH'）、在提單號前後不小心誤敲空白鍵、甚至為求備忘將櫃號與尺寸混打於同一個儲存格（如 'EMCU1234567-40HC'）。"
Add-Paragraph $doc "3. 業務變更引發的冗餘：訂艙取消、提單換單（Switch B/L）、拆單或併櫃傳輸過程中，重複的提單記錄未被即時剔除，導致資料庫膨脹並產生重複請款或報關衝突。"

Add-Heading2 $doc "2.2 資料品質檢核的六大核心維度"
Add-Paragraph $doc "在展開任何圖表製作或樞紐分析前，專業航運人員必須依循國際 DAMA 資料管理架構，對手頭上的 Excel 資料執行六大維度的全面健檢："

Add-ImageWithCaption $doc "fig2_pipeline_workflow.png" "航運事務資料前處理標準化流程（5 大核心維度 Pipeline）" 2

Add-Paragraph $doc "• 維度一：完整性 (Completeness) —— 資料是否缺漏關鍵欄位？`n在 30 筆示範檔中，若貨物毛重出現 'N/A' 或放行狀態呈現空值，將導致船舶配載重量遺漏或無法判斷是否可安排放貨。"
Add-Paragraph $doc "• 維度二：唯一性 (Uniqueness) —— 是否存在重複的業務主鍵？`n提單號碼（B/L No.）與貨櫃號（Container No.）在單一航次中必須絕對唯一。若同一筆提單重複出現，將直接導致運費營收重複計算 2 倍！"
Add-Paragraph $doc "• 維度三：一致性 (Consistency) —— 跨欄位與跨跨工作表的表達是否標準？`n例如港口代碼統一為聯合國 UN/LOCODE 5 碼大寫（TWKHH），船名航次統一為英文字首大寫（Ever Given / 042W），避免樞紐分析時被拆為多組。"
Add-Paragraph $doc "• 維度四：正確性與有效性 (Accuracy & Validity) —— 數值是否符合物理現實與業務規則？`n貨物毛重出現負值 '-500.00 kg' 或海運費出現 '$-150.00'，顯然違背航運常理，需立即透過邏輯公式修正歸零並發出查核警示。"
Add-Paragraph $doc "• 維度五：可解析性 (Parseability) —— 欄位原子性（Atomicity）是否達標？`n關聯式資料庫的第一正規化（1NF）要求欄位不可再分割。將 'EMCU1234567-40HC' 拆解為獨立的『櫃號』與『櫃型』，才能精準統計 20 呎與 40 呎櫃量。"
Add-Paragraph $doc "• 維度六：時效與格式合規性 (Timeliness & Formatting) —— 日期是否為真實可計算序列？`n報關日期與預計開航日（ETD）必須統一為國際標準 ISO 8601 格式（yyyy-mm-dd），以支援後續【航程天數 = ETA - ETD】或【留滯天數 (Demurrage)】的自動計算。"

Add-Heading2 $doc "2.3 前處理不可逆原則與資料備份黃金準則"
Add-Callout $doc "航運資料前處理第一鐵律：絕對禁止直接修改原始 Raw Data" "在 Excel 中執行『刪除重複項』、『資料剖析』或『尋找與取代』均屬於直接改變底層儲存格的不可逆操作。一旦存檔關閉，歷史記錄將永遠消失！`r`n【黃金標準程序】：`r`n1. 開啟檔案第一步：右鍵點擊工作表標籤 -> 選擇【移動或複製】 -> 勾選【建立複本】。`r`n2. 將新工作表重新命名為『CleanData_清洗完成』，並在此新表中進行一切清理操作。`r`n3. 原始工作表『RawData』上鎖保護，作為稽核查驗的基準軌跡（Audit Trail）。"

# ==========================================
# 第三章
# ==========================================
Write-Host "5. 建立第三章..."
Add-Heading1 $doc "第三章、30 筆航運示範資料實戰演練：功能與函數深度解析"

Add-Heading2 $doc "3.1 30 筆示範資料集結構診斷與缺陷清單"
Add-Paragraph $doc "為完整呈現初學者日常作業遭遇的真實挑戰，我們杜撰了一份包含 30 筆航運事務紀錄的示範資料檔（如圖 3 所示）。經系統診斷，此資料表涵蓋了 6 大典型資料缺陷："

Add-ImageWithCaption $doc "fig3_raw_data_30.png" "30 筆航運示範資料原始髒資料檢視（標註 6 大典型資料缺陷）" 3

Add-Paragraph $doc "【30 筆原始髒資料典型缺陷清單】：`n" +
"1. 提單號 (B/L No.)：前後夾帶無效半形空白（如 ' WHL1098230 '），且存在小寫字母與完全重複建檔（第 1 筆、第 2 筆與第 30 筆重複）。`n" +
"2. 船名航次 (Vessel/Voyage)：大小寫混亂（如 'ever given / 042w' 與 'EVER GIVEN'），缺乏統一規範。`n" +
"3. 裝卸港 (POL/POD)：港口代碼大小寫混合且頭尾帶空白（如 ' twkhh '、' uslaw '），不符合 UN/LOCODE 大寫規範。`n" +
"4. 櫃號與尺寸 (CNTR_Info)：櫃號與 ISO 尺寸合成一欄（如 'EMCU1234567-40HC'），無法個別統計櫃型數量。`n" +
"5. 貨物毛重 (Weight)：夾帶單位文字 'KGS'、'kg'、千分位逗號，且第 6 列出現 'N/A'、第 9 列出現異常負值 '-500.00'。`n" +
"6. 報關與開航日期：格式嚴重異構，混合使用點號 '2026.11.05'、英式倒序 '06-11-2026' 與純數字 '20261107'。`n" +
"7. 海運費 (Freight_USD)：帶有貨幣符號 '$'、'USD'，且第 10 列出現不合理之負值 '$-150.00'。`n" +
"8. 放行貨態與備註：包含大量空白遺漏值（Null Values），造成後續檢索與分類斷層。"

Add-Heading2 $doc "3.2 文字清理：TRIM、UPPER、PROPER 解決空白與大小寫"
Add-Paragraph $doc "文字前後的空白鍵通常是肉眼極難察覺的『隱形殺手』。在 Excel 中，文字 'TWKHH' 與 ' TWKHH ' 是兩個完全不同的字串，這正是許多行政人員在執行 VLOOKUP 查無資料或交叉分析失真的主因。"

Add-ImageWithCaption $doc "fig4_trim_upper_clean.png" "文字清理實戰：使用 TRIM、UPPER、PROPER 函數清除空格並統一大小寫" 4

Add-Heading3 $doc "【核心函數語法與實戰應用】"
Add-Paragraph $doc "1. TRIM 函數：`n語法：=TRIM(文字儲存格)`n功能：專門清除字串開頭與結尾的所有半形空白，若單字中間有多餘連續空格，亦會自動縮減為單一空格。`n範例：儲存格 B2 為 ' WHL1098230 '，輸入 =TRIM(B2) 即輸出乾淨之 'WHL1098230'。"
Add-Paragraph $doc "2. UPPER 與 LOWER 函數：`n語法：=UPPER(文字儲存格)`n功能：將英文字串全數轉換為大寫字母。`n實戰巢狀組合：在清理裝貨港代碼時，輸入 =UPPER(TRIM(D2))，可一步到位同時消除空白並強制轉換為大寫標準港口碼（如 'TWKHH'）。"
Add-Paragraph $doc "3. PROPER 函數 (字首大寫)：`n語法：=PROPER(文字儲存格)`n功能：將英文字串中每一個單字的第一個字母轉為大寫，其餘字母轉為小寫。特別適用於英文船名與港口英文全名。`n範例：輸入 =PROPER(TRIM(C2))，可將 'ever given / 042w' 轉化為極具專業提單外觀之 'Ever Given / 042W'。"
Add-Callout $doc "高階技巧：如何固化公式避免 #REF! 錯誤？" "當使用新欄位計算出乾淨的提單號與港口後，若直接刪除原欄位，新欄位會因參照遺失而變成『#REF!』錯誤！`r`n正確作法：選取新欄位整欄 -> 按 Ctrl + C 複製 -> 點擊原儲存格按滑鼠右鍵 -> 選擇【貼上為值 (Paste as Values)】（圖示為 123 的圖示）-> 確認數值固化後，再安全刪除暫存輔助欄。"

Add-Heading2 $doc "3.3 結構拆分：使用「資料剖析」分割櫃號與櫃型"
Add-Paragraph $doc "示範檔中第 F 欄【CNTR_Info】將標準 11 碼貨櫃號與櫃型尺寸混打在同一欄位（如 'EMCU1234567-40HC'）。為符合航運艙位統計需求，必須將其拆解為【Container_No】與【Type】。"

Add-ImageWithCaption $doc "fig6_text_to_columns.png" "結構重組實戰：使用 Excel 資料剖析將複合櫃號拆分為標準櫃號與櫃型" 6

Add-Heading3 $doc "【資料剖析四步驟操作手冊】"
Add-Paragraph $doc "步驟 1：在【CNTR_Info】右側先插入 1 欄空白欄，防止剖析後的新資料直接覆蓋右側原本的【貨物毛重】欄位。"
Add-Paragraph $doc "步驟 2：選取 F2:F31 資料範圍，點擊功能區【資料 (Data)】頁籤 -> 點擊【資料剖析 (Text to Columns)】按鈕。"
Add-Paragraph $doc "步驟 3：在彈出的精靈第一步選擇【分隔符號 (Delimited)】點擊下一步；第二步勾選【其他 (Other)】並在方框內輸入連字號減號『 - 』。"
Add-Paragraph $doc "步驟 4：在精靈第三步點擊完成。整欄 30 筆複合櫃號瞬間完美拆分為 F 欄（11碼櫃號）與 G 欄（40HC/20GP 等櫃型尺寸）。"

Add-Heading2 $doc "3.4 業務防重：利用「刪除重複項」精確剔除重複提單"
Add-Paragraph $doc "在國際航運貨代實務中，重複提單號是導致客戶重複付款或重複申報關稅的嚴重事故。示範檔中第 1 筆、第 2 筆與第 30 筆提單號均為 WHL1098230。"

Add-ImageWithCaption $doc "fig7_remove_duplicates.png" "剔除重複提單：使用「刪除重複項」確保每筆航運提單訂單唯一無二" 7

Add-Heading3 $doc "【刪除重複項精確操作流程】"
Add-Paragraph $doc "1. 選取整份已完成文字標準化的資料表格（A1:L31）。"
Add-Paragraph $doc "2. 點擊功能區【資料】頁籤 -> 點擊資料工具群組中的【刪除重複項 (Remove Duplicates)】。"
Add-Paragraph $doc "3. 重要眉角：在彈出的對話框中，預設會勾選所有欄位。請務必先點擊【取消全選】，然後僅單獨勾選【提單號碼 (B/L No.)】！"
Add-Paragraph $doc "原因解析：若全選所有欄位，只要第 2 筆的備註欄與第 1 筆稍有出入，Excel 就會判定為相異資料而無法剔除！唯有依據業務唯一識別碼（Primary Key），才能精確捕捉重複。"
Add-Paragraph $doc "4. 點擊【確定】後，系統隨即彈出提示：『找到 2 個重複的值並已將其移除；保留了 28 個唯一值。』提單資料成功提純！"

Add-Heading2 $doc "3.5 日期標準化：DATEVALUE、SUBSTITUTE 統一報關與開航日"
Add-Paragraph $doc "日期格式是航運系統中最棘手的問題。若報關日輸入為 '2026.11.05'，Excel 會將其視為純文字；若後續要計算開航日與報關日之間的時間差（=ETD - Customs_Date），系統會直接報出『#VALUE!』錯誤。"

Add-ImageWithCaption $doc "fig5_datevalue_text.png" "異構日期前處理：使用 SUBSTITUTE 與 DATEVALUE 統一轉為標準 ISO 日期" 5

Add-Heading3 $doc '【異構日期萬能解題公式】'
Add-Paragraph $doc '• 帶小數點日期（如 2026.11.05）：先利用 SUBSTITUTE 將小數點取代為標準斜線，再包覆 DATEVALUE 轉為真實日期序列：'
Add-Paragraph $doc '  公式： =DATEVALUE(SUBSTITUTE(H2, ".", "/"))'
Add-Paragraph $doc '  執行後顯示為序列數字（如 46331），只需按 Ctrl+1 將格式設為【自訂：yyyy-mm-dd】，即轉為標準的 2026-11-05。'
Add-Paragraph $doc '• 純 8 碼數字日期（如 20261107）：利用文字擷取函數重組年、月、日：'
Add-Paragraph $doc '  公式： =DATE(LEFT(H5, 4), MID(H5, 5, 2), RIGHT(H5, 2))'
Add-Paragraph $doc '  此公式直接輸出標準日期格式，精準無誤。'

Add-Heading2 $doc '3.6 數值清洗：VALUE、SUBSTITUTE 剔除單位與 IFERROR 防錯'
Add-Paragraph $doc '航運報表中，毛重常被加註 KGS 或 kg，運費常被加註 美元符號。只要欄位中包含任何一個英文字母或貨幣代號，Excel 便會判定為純文字，導致底部的 SUM 加總公式完全不予計算！'

Add-ImageWithCaption $doc "fig9_value_iferror_freight.png" "數值清洗與防錯：使用 VALUE、SUBSTITUTE 與 IF 排除負值與文字型運費" 9

Add-Heading3 $doc '【數值清洗與異常值校正三步法】'
Add-Paragraph $doc '1. 去除雜質文字：利用 SUBSTITUTE 函數清除字串中的 KGS、KG 或 美元符號。'
Add-Paragraph $doc '   例如：SUBSTITUTE(UPPER(G2), "KGS", "")'
Add-Paragraph $doc '2. 強制轉換為數值：利用 VALUE 函數將純文字數字轉為真數值：'
Add-Paragraph $doc '   公式： =VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(UPPER(G2), "KGS", ""), "KG", "")))'
Add-Paragraph $doc '3. 負值與錯誤值防呆：若毛重出現 N/A 或不合理的負數（如 -500.00），利用 IFERROR 與 IF 進行邏輯修正：'
Add-Paragraph $doc '   公式： =IFERROR(IF(VALUE(G2) -lt 0, 0, VALUE(G2)), 0)'
Add-Paragraph $doc '   此公式能確保：凡是小於 0 的物理異常重量或無法解析的文字一律歸零，並在備註欄標註【重量待重新過磅核實】，防止船舶配載發生重心失衡意外。'

Add-Heading2 $doc "3.7 空值補齊：特殊目標 (Go To Special) 與 Ctrl+Enter 神技"
Add-Paragraph $doc "在示範檔的【放行狀態】與【備註】欄位中，存在許多空白儲存格。空白會造成後續依備註篩選時遺漏資料，且在產製數據報表時外觀雜亂。"

Add-ImageWithCaption $doc "fig8_goto_special_blanks.png" "空值批次填補：使用「特殊目標：空格」+ Ctrl+Enter 一秒填補遺漏值" 8

Add-Heading3 $doc "【航運行政三步神技實戰操作】"
Add-Paragraph $doc "步驟 1：選取備註欄整欄範圍（L2:L29）。"
Add-Paragraph $doc "步驟 2：按下鍵盤快捷鍵【Ctrl + G】（或 F5）開啟【到】視窗 -> 點擊左下角【特殊(S)...】按鈕 -> 勾選【空格(K)】 -> 點擊確定。此時全欄所有空白儲存格會被同步高亮選取！"
Add-Paragraph $doc "步驟 3：雙手離開滑鼠，直接在鍵盤輸入預設文字『無特殊備註』，接著按下神級組合鍵【Ctrl + Enter】！整欄數百個空格瞬間在一秒之內全數自動填滿！"

Add-Heading2 $doc "3.8 清洗成果檢核與標準報表對照"
Add-Paragraph $doc "經過上述 7 個步驟的嚴格洗禮，原本混亂不堪的 30 筆示範資料已脫胎換骨為具備高度結構化的 28 筆標準資料表（如圖 10 所示）。"

Add-ImageWithCaption $doc "fig10_cleaned_data_30.png" "前處理完成：30 筆航運示範資料標準化清洗後全貌" 10

Add-Paragraph $doc "【清洗成果效益指標檢核】：`n" +
"• 資料總筆數：由原始 30 筆精確剔除 2 筆重複提單，標準化為 28 筆有效訂單。`n" +
"• 欄位原子性：成功分割為獨立之 11 碼櫃號與 ISO 櫃型，可直接依 20GP 與 40HC 進行分類加總。`n" +
"• 總運費計算：原本包含 '$' 與負值的運費已完全可被加總，使用 =SUM(K2:K29) 正常產出總收入 $59,120.00。`n" +
"• 總載重計算：清除所有 'KGS' 雜質後，=SUM(H2:H29) 產出總裝載毛重 529,820.50 kg。`n" +
"• 航程天數計算：日期轉換為序列值後，可直接以公式 =J2-I2 計算各航線航程，無任何 #VALUE! 報錯。"

# ==========================================
# 第四章
# ==========================================
Write-Host "6. 建立第四章..."
Add-Heading1 $doc "第四章、300 筆多情境航運實戰題庫與解題全攻略"

Add-Heading2 $doc "4.1 300 筆實戰情境資料庫維度架構說明"
Add-Paragraph $doc "為了讓學員能夠真正融會貫通並具備處理真實職場複雜資料的能力，我們進一步擴充建構了一份高達 300 筆跨國航運業務案例練習檔（檔案名稱：航運案例情境實戰練習檔_300筆.xlsx）。"

Add-ImageWithCaption $doc "fig11_practice_300_overview.png" "300 筆實戰練習題架構：全球 10 大航商、複合航線與多情境資料前處理挑戰" 11

Add-Paragraph $doc "該練習檔具有以下四大高仿真維度："
Add-Paragraph $doc "1. 船公司維度：全面涵蓋全球 10 大貨櫃班輪航商（EMC 長榮、WHL 萬海、ONE 海洋網聯、MSK 馬士基、CMA 達飛、HLC 赫伯羅特、YML 陽明、OOCL 東方海外、HMM 韓新、ZIM 以星）。"
Add-Paragraph $doc "2. 全球航線港口維度：涵蓋亞洲 10 大起運港（台灣高雄 TWKHH、基隆 TWKEL、台中 TWTXG、上海 CNSHA、寧波 CNNBO、鹽田 CNYNT、青島 CNTAO、香港 HKHKG、新加坡 SGSIN、東京 JPTYO）與歐美 10 大目的港（洛杉磯 USLAX、奧克蘭 USOAK、長堤 USLGB、漢堡 DEHAM、鹿特丹 NLRTM、安特衛普 BEANR、費利克斯托 GBFXT、勒阿弗爾 FRLEH、溫哥華 CAVAN、紐約 USNYC）。"
Add-Paragraph $doc "3. 櫃型維度：涵蓋 20GP（普通小櫃）、40GP（普通大櫃）、40HC（超高櫃）、45HC（超長高櫃）以及 20RF/40RF（溫控冷凍櫃）。"
Add-Paragraph $doc "4. 髒資料分布：經刻意埋設 5 筆高度隱蔽的重複提單、65 筆異構格式日期、48 筆夾帶單位雜質的毛重與 30 筆空白備註。"

Add-Heading2 $doc "4.2 八大實戰任務解題 SOP 步驟詳解"
Add-Paragraph $doc "學員在開啟 300 筆實戰練習檔後，請依循以下八大標準作業步驟逐一通關："

$taskTbl = $doc.Tables.Add($doc.Application.Selection.Range, 9, 3)
$taskTbl.Borders.Enable = 1
$taskTbl.Borders.OutsideColor = 0x228B22
$taskTbl.Rows.Item(1).Range.Shading.BackgroundPatternColor = 0x2F4F4F
$taskTbl.Rows.Item(1).Range.Font.Color = 0xFFFFFF
$taskTbl.Rows.Item(1).Range.Font.Bold = $true

$tHeaders = @("任務階段 (Task)", "執行功能 / 函數公式", "預期清洗成果與通關標準")
for ($i = 0; $i -lt 3; $i++) { $taskTbl.Cell(1, $i + 1).Range.Text = $tHeaders[$i] }

$tData = @(
    @("Task 1: 建立工作表備份", "右鍵點擊工作表標籤 -> 移動或複製 -> 建立複本", "新工作表命名為 Practice_Cleaned，確保原始資料不受破壞"),
    @("Task 2: 提單號字串修復", "=TRIM(UPPER(Booking_BL))", "消除提單號前後空白，英文字母全數轉為大寫標準碼"),
    @("Task 3: 船名航次與港口規範", "=PROPER(TRIM(Vessel)) 與 =UPPER(TRIM(Port))", "船名轉換為英文字首大寫，港口統一為 5 碼大寫 UN/LOCODE"),
    @("Task 4: 貨櫃複合資訊拆分", "資料 -> 資料剖析 -> 分隔符號選 - 與 /", "將 Container Compound 一分為二：Container No 與 Type 兩欄"),
    @("Task 5: 剔除重複提單建檔", "資料 -> 刪除重複項 -> 僅勾選 Booking_BL 欄位", "精準剔除 5 筆重複訂單，資料總筆數由 300 筆精確變更為 295 筆"),
    @("Task 6: 毛重雜質與負值排除", "=IFERROR(IF(VALUE(SUBSTITUTE(...))<0, 0, val), 0)", "清除 KGS/KG 單位文字，將 -500 等負值及 N/A 歸零並標記"),
    @("Task 7: 異構日期格式轉換", "資料剖析日期精靈 (YMD) 或 =DATEVALUE 搭配 yyyy-mm-dd", "報關日與開航日統一為 ISO 8601 日期序列，消除斜線點號差異"),
    @("Task 8: 空白貨態與備註填補", "Ctrl+G -> 特殊目標 -> 空格 -> 輸入文字 -> Ctrl+Enter", "將所有空白貨態填補為 Pending，空白備註填補為 無特殊備註")
)

for ($r = 0; $r -lt $tData.Length; $r++) {
    for ($c = 0; $c -lt 3; $c++) {
        $cell = $taskTbl.Cell($r + 2, $c + 1)
        $cell.Range.Text = $tData[$r][$c]
        $cell.Range.Font.Size = 9.5
        if ($c -eq 0) { $cell.Range.Font.Bold = $true; $cell.Range.Font.Color = 0x2E8B57 }
    }
}
$doc.Application.Selection.SetRange($taskTbl.Range.End + 1, $taskTbl.Range.End + 1)
$doc.Application.Selection.TypeParagraph()

Add-Heading2 $doc "4.3 成果驗證指標與樞紐分析交叉核算"
Add-Paragraph $doc "清洗完成後，請在 Excel 中插入【樞紐分析表 (PivotTable)】驗證下列三項關鍵數據指標："
Add-Paragraph $doc "1. 總記錄數查核：樞紐分析表列標籤放【Carrier 船公司代碼】，值放【Count of Booking_BL 提單個數】，總計必須精確等於 295 筆（原 300 筆減去 5 筆重複）。"
Add-Paragraph $doc "2. 總運費收入查核：值放【Sum of Freight_USD 運費加總】，全表運費加總應落在 \$580,000 至 \$620,000 區間，且無任何錯誤提示。"
Add-Paragraph $doc "3. 總裝載重量查核：值放【Sum of Weight_kg 重量加總】，總載重應正常加總呈現千分位數值，且各航商之平均單櫃載重介於 16,000 至 20,000 kg 之間。"

# ==========================================
# 第五章
# ==========================================
Write-Host "7. 建立第五章..."
Add-Heading1 $doc "第五章、航運行政資料規範化標準作業程序 (SOP) 與最佳實踐"

Add-Heading2 $doc "5.1 航運前處理標準作業程序 (SOP) 檢核清單"
Add-Paragraph $doc "為了將本教材轉化為行政人員日常辦公室作業的長期守則，特歸納出《航運資料前處理八步通關 SOP》："
Add-Paragraph $doc "□ Step 1【備份防護】：開檔立即另存副本，命名加註日期版號（如 B_L_Report_20261127_Cleaned.xlsx）。`n" +
"□ Step 2【結構審視】：檢視第一列標題列是否包含合併儲存格，若有立即取消合併並補齊單一欄名。`n" +
"□ Step 3【隱形除錯】：對所有文字代碼（提單、港口、船名）執行 =TRIM() 清除頭尾空白。`n" +
"□ Step 4【大小寫統一】：國際代碼執行 =UPPER()，英文名稱執行 =PROPER()。`n" +
"□ Step 5【單一原子性】：使用【資料剖析】將複合櫃號、複合港口代碼拆分獨立。`n" +
"□ Step 6【唯一性去重】：依據業務主鍵（提單號）執行【刪除重複項】，剔除重複記錄。`n" +
"□ Step 7【型態正規化】：數值去除單位純化為數值；日期統一設定為 yyyy-mm-dd 標準格式。`n" +
"□ Step 8【空值與防呆】：使用【特殊目標：空格】補齊預設值，利用【資料驗證】建立輸入防呆清單。"

Add-Heading2 $doc "5.2 建立輸入端資料驗證機制 (Data Validation)"
Add-Paragraph $doc "最佳的資料前處理，就是『在資料輸入的源頭就阻止髒資料產生』！Excel 的【資料驗證 (Data Validation)】功能是防範人為打錯字的終極利器："
Add-Paragraph $doc "1. 港口代碼限制：選取裝貨港（POL）欄位 -> 點擊【資料】頁籤 ->【資料驗證】-> 允許設定為【清單 (List)】-> 來源輸入『TWKHH, TWKEL, TWTXG, CNSHA, HKHKG』。使用者將只能從下拉選單挑選，徹底根絕打錯代碼或小寫字。"
Add-Paragraph $doc "2. 毛重與運費數值限制：設定允許為【小數】，條件設定為【大於或等於 0】，有效阻止負值或非數字字元輸入。"
Add-Paragraph $doc "3. 提單號長度限制：設定允許為【文字長度】，長度設定介於 10 到 15 個字元，防止漏打或多打字元。"

# ==========================================
# 第六章
# ==========================================
Write-Host "8. 建立第六章..."
Add-Heading1 $doc "第六章、參考文獻與進階學習資源"

Add-Paragraph $doc "本手冊在編撰過程中，嚴格參照國際航運組織官方代碼規範、海運商業標準及微軟官方技術文檔，引註來源清單如下："
Add-Paragraph $doc "1. International Organization for Standardization. (2023). ISO 6346:2022 - Freight containers — Coding, identification and marking. Geneva: ISO.（國際貨櫃標準編號與尺寸代碼規範）"
Add-Paragraph $doc "2. United Nations Economic Commission for Europe (UNECE). (2024). UN/LOCODE - United Nations Code for Trade and Transport Locations. Geneva: UNECE.（聯合國國際港口及海運地點 5 碼代碼標準清單）"
Add-Paragraph $doc "3. Microsoft Corporation. (2024). Microsoft Excel Support & Function Documentation: Text, Date, and Data Cleaning Functions (TRIM, UPPER, PROPER, SUBSTITUTE, DATEVALUE, TEXT). Redmond: Microsoft Support Official Portal."
Add-Paragraph $doc "4. International Federation of Freight Forwarders Associations (FIATA). (2022). FIATA Model Rules for Freight Forwarding Services and Digital Document Standards. Zurich: FIATA."
Add-Paragraph $doc "5. 交通部航港局 (Maritime and Port Bureau, MOTC). (2024). 航港單一窗口服務平臺 (MTNet) 海運進出口報關與貨櫃動態標準資料交換規範手冊. 台北: 交通部."
Add-Paragraph $doc "6. DAMA International. (2017). DAMA-DMBOK: Data Management Body of Knowledge (2nd Edition). Basking Ridge, NJ: Technics Publications.（資料品質管理與前處理六大核心維度理論架構）"
Add-Paragraph $doc "7. Alexander, M., Walkenbach, J., & Kusleika, D. (2021). Excel 2021 All-in-One For Dummies. Indianapolis, IN: John Wiley & Sons, Inc."

# ==========================================
# 設置頁首與頁尾（頁碼）
# ==========================================
Write-Host "9. 設置頁首與頁尾頁碼..."
foreach ($section in $doc.Sections) {
    # 頁首
    $header = $section.Headers.Item(1)
    $header.Range.ParagraphFormat.Alignment = 2 # 靠右
    $header.Range.Font.Name = "微軟正黑體"
    $header.Range.Font.Size = 8.5
    $header.Range.Font.Color = 0x888888
    $header.Range.Text = "航運行政人員 MS Excel 基礎資料前處理操作手冊 | 基礎資料分析專題"
    
    # 頁尾
    $footer = $section.Footers.Item(1)
    $footer.Range.ParagraphFormat.Alignment = 1 # 置中
    $footer.Range.Font.Name = "微軟正黑體"
    $footer.Range.Font.Size = 9
    $footer.Range.Font.Color = 0x666666
    
    # 加入頁碼
    $footer.Range.Text = "第 "
    $fRange = $footer.Range
    $fRange.Collapse(0)
    $doc.Fields.Add($fRange, 33) | Out-Null
    $fRange.Collapse(0)
    $fRange.Text = " 頁"
}

Write-Host "儲存 Word 手冊: $docPath"
$doc.SaveAs2([string]$docPath)
$doc.Close(0)
$word.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null

Write-Host "MS Word 教學手冊產製完成！檔案路徑: $docPath"
