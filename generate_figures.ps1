# generate_figures.ps1
param()

Add-Type -AssemblyName System.Drawing

$imgDir = Join-Path (Get-Location).Path "images"
if (-not (Test-Path $imgDir)) { New-Item -ItemType Directory -Path $imgDir | Out-Null }

function Save-Image($bmp, $filename) {
    $path = Join-Path $imgDir $filename
    $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
    Write-Host "已輸出圖檔: $filename"
}

# 輔助色彩
$cNavy = [System.Drawing.Color]::FromArgb(15, 34, 64)
$cDarkSlate = [System.Drawing.Color]::FromArgb(30, 41, 59)
$cBlue = [System.Drawing.Color]::FromArgb(2, 132, 199)
$cGreen = [System.Drawing.Color]::FromArgb(16, 185, 129)
$cEmerald = [System.Drawing.Color]::FromArgb(5, 150, 105)
$cRed = [System.Drawing.Color]::FromArgb(239, 68, 68)
$cOrange = [System.Drawing.Color]::FromArgb(245, 158, 11)
$cLightBg = [System.Drawing.Color]::FromArgb(248, 250, 252)
$cBorder = [System.Drawing.Color]::FromArgb(203, 213, 225)
$cWhite = [System.Drawing.Color]::White
$cExcelGreen = [System.Drawing.Color]::FromArgb(16, 124, 65)

$fSmall = New-Object System.Drawing.Font('Microsoft JhengHei', 9, [System.Drawing.FontStyle]::Regular)
$fSmallB = New-Object System.Drawing.Font('Microsoft JhengHei', 9, [System.Drawing.FontStyle]::Bold)
$fMediumB = New-Object System.Drawing.Font('Microsoft JhengHei', 10, [System.Drawing.FontStyle]::Bold)
$fHead2 = New-Object System.Drawing.Font('Microsoft JhengHei', 14, [System.Drawing.FontStyle]::Bold)

# -------------------------------------------------------------
# 圖 1: Excel 操作介面核心架構與各區塊導覽
# -------------------------------------------------------------
$bmp1 = New-Object System.Drawing.Bitmap 1100, 620
$g1 = [System.Drawing.Graphics]::FromImage($bmp1)
$g1.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g1.Clear($cLightBg)

$g1.FillRectangle((New-Object System.Drawing.SolidBrush($cExcelGreen)), 0, 0, 1100, 42)
$fTitle = New-Object System.Drawing.Font('Microsoft JhengHei', 12, [System.Drawing.FontStyle]::Bold)
$g1.DrawString('Microsoft Excel - 航運事務資料前處理示範檔.xlsx', $fTitle, (New-Object System.Drawing.SolidBrush($cWhite)), 15, 10)

$sbRibbon = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(243, 244, 246))
$g1.FillRectangle($sbRibbon, 0, 42, 1100, 85)
$tabs = @('檔案', '常用 (Home)', '插入', '版面配置', '公式 (Formulas)', '資料 (Data)', '校閱', '檢視')
$tx = 15
for ($i = 0; $i -lt $tabs.Length; $i++) {
    $bgTab = if ($tabs[$i] -match '常用|資料') { [System.Drawing.Color]::FromArgb(219, 234, 254) } else { [System.Drawing.Color]::Transparent }
    if ($bgTab -ne [System.Drawing.Color]::Transparent) {
        $g1.FillRectangle((New-Object System.Drawing.SolidBrush($bgTab)), $tx - 5, 45, 95, 26)
    }
    $g1.DrawString($tabs[$i], $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $tx, 50)
    $tx += 105
}

$g1.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), 10, 75, 1080, 48)
$g1.DrawString('[剪貼簿]  [字型]  [對齊方式]  [數值格式]  [樣式]  [儲存格: 插入/刪除]  [編輯: 尋找與選取/排序與篩選]', $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), 20, 85)

$g1.FillRectangle((New-Object System.Drawing.SolidBrush($cWhite)), 0, 130, 1100, 32)
$g1.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), 10, 134, 90, 24)
$g1.DrawString('B2', $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), 35, 138)
$g1.DrawString('fx', $fSmallB, (New-Object System.Drawing.SolidBrush([System.Drawing.Color]::Gray)), 115, 138)
$g1.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), 140, 134, 945, 24)
$g1.DrawString('=TRIM(UPPER(RawData!B2))', $fSmallB, (New-Object System.Drawing.SolidBrush([System.Drawing.Color]::Navy)), 150, 138)

$gridY = 165
$g1.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(226, 232, 240))), 0, $gridY, 40, 390)
$colsHeader = @('A: 項次', 'B: 提單號 (B/L No)', 'C: 船名航次 (Vessel)', 'D: POL', 'E: POD', 'F: 櫃號櫃型', 'G: 重量 (kg)', 'H: 報關日', 'I: 海運費 (USD)')
$colW = @(60, 130, 160, 80, 80, 140, 110, 105, 110)
$curX = 40
for ($c = 0; $c -lt $colsHeader.Length; $c++) {
    $g1.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), $curX, $gridY, $colW[$c], 26)
    $g1.DrawRectangle((New-Object System.Drawing.Pen($cWhite)), $curX, $gridY, $colW[$c], 26)
    $g1.DrawString($colsHeader[$c], $fSmallB, (New-Object System.Drawing.SolidBrush($cWhite)), $curX + 5, $gridY + 6)
    $curX += $colW[$c]
}

$sampleRows = @(
    @('1', ' WHL1098230 ', 'ever given / 042w', ' twkhh ', 'USLAX', 'EMCU1234567-40HC', '18,500.50 KGS', '2026.11.05', '$1,850.00'),
    @('2', 'whl1098230', 'EVER GIVEN / 042W', 'TWKHH', ' uslaw ', 'EMCU1234567-40HC', '18500.5', '2026/11/05', '1850'),
    @('3', 'EMCU9823101', 'wan hai 315 / 102e', 'twkel', 'JPTYO', 'WHLU7654321 - 20GP', '22,400 KGS', '2026/11/06', 'USD 950'),
    @('4', '  OOCL998812', 'oocl rotterdam', 'CNYNT', 'deham', 'OOLU5544332-40GP', '15320.00kg', '06-11-2026', '2,400.00'),
    @('5', 'YMUL7766551', 'YM WELLHEAD', 'TWKHH', 'NLRTM', 'YMLU8899001-40HC', '26,100', '20261107', '$ 2,800.00'),
    @('6', 'ONEA4433221', 'one apus / 021e', ' twtxg ', 'USOAK', 'TGHU9876543-40GP', 'N/A', '2026/11/07', '$1,920.00'),
    @('7', 'MSKU1122334', 'maersk mckinney', 'CNSHA', 'gbfxt', 'MSKU3322114-40HC', '21500', '2026.11.08', '3100'),
    @('8', 'CMAU5566778', 'cma cgm marco polo', 'TWKHH', 'FRLEH', 'CMAU8877665-20GP', '11,200.00 KGS', '2026/11/08', '1,450')
)

$rY = $gridY + 26
for ($r = 0; $r -lt $sampleRows.Length; $r++) {
    $rowBg = if ($r % 2 -eq 0) { $cWhite } else { [System.Drawing.Color]::FromArgb(241, 245, 249) }
    $g1.FillRectangle((New-Object System.Drawing.SolidBrush($rowBg)), 0, $rY, 1100, 24)
    $g1.DrawString(($r + 1).ToString(), $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), 12, $rY + 5)
    $curX = 40
    for ($c = 0; $c -lt $sampleRows[$r].Length; $c++) {
        $g1.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $curX, $rY, $colW[$c], 24)
        $textBrush = if ($sampleRows[$r][$c] -match 'N/A|KGS|kg|\$|\s{2,}') { (New-Object System.Drawing.SolidBrush($cRed)) } else { (New-Object System.Drawing.SolidBrush($cDarkSlate)) }
        $g1.DrawString($sampleRows[$r][$c], $fSmall, $textBrush, $curX + 4, $rY + 5)
        $curX += $colW[$c]
    }
    $rY += 24
}

$sheetY = 415
$g1.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(226, 232, 240))), 0, $sheetY, 1100, 30)
$sheetTabs = @('原始資料_RawData', '清洗完成_CleanData', '清理函數對照')
$stX = 20
for ($i = 0; $i -lt $sheetTabs.Length; $i++) {
    $sbTab = if ($i -eq 0) { (New-Object System.Drawing.SolidBrush($cWhite)) } else { (New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(203, 213, 225))) }
    $g1.FillRectangle($sbTab, $stX, $sheetY + 2, 140, 26)
    $g1.DrawString($sheetTabs[$i], $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $stX + 10, $sheetY + 7)
    $stX += 150
}

$statusY = 445
$g1.FillRectangle((New-Object System.Drawing.SolidBrush($cExcelGreen)), 0, $statusY, 1100, 24)
$g1.DrawString('就緒 | 項目計數: 30 | 總運費 (待清洗無法加總): 錯誤 | 檢視模式: 標準', $fSmall, (New-Object System.Drawing.SolidBrush($cWhite)), 15, $statusY + 4)

$callouts = @(
    @('① 快速存取工具列：儲存、復原(Ctrl+Z)、重做', 15, 475, $cNavy),
    @('② 功能區索引標籤 (Ribbon)：常用、公式、資料為前處理三大核心', 15, 500, $cBlue),
    @('③ 名稱方塊 (Name Box)：定位儲存格與自訂變數範圍', 15, 525, $cEmerald),
    @('④ 資料編輯列 (Formula Bar)：檢視與輸入函數公式的核心視窗', 560, 475, $cOrange),
    @('⑤ 工作表編輯區 (Grid)：進行前處理、排序、篩選的資料工作區', 560, 500, $cDarkSlate),
    @('⑥ 工作表標籤與狀態列：切換原始/標準清洗表，即時查看筆數與運算', 560, 525, $cRed)
)

$g1.FillRectangle((New-Object System.Drawing.SolidBrush($cWhite)), 10, 470, 1080, 140)
$g1.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), 10, 470, 1080, 140)
$g1.DrawString('【圖1】Excel 365 / 2021 操作介面導覽與資料前處理關鍵作業區', $fMediumB, (New-Object System.Drawing.SolidBrush($cNavy)), 20, 475)

for ($i = 0; $i -lt $callouts.Length; $i++) {
    $colItem = $callouts[$i]
    $g1.DrawString($colItem[0], $fSmallB, (New-Object System.Drawing.SolidBrush($colItem[3])), $colItem[1] + 10, $colItem[2] + 25)
}

Save-Image $bmp1 "fig1_excel_interface.png"

# -------------------------------------------------------------
# 圖 2: 航運資料前處理核心五步流程架構圖
# -------------------------------------------------------------
$bmp2 = New-Object System.Drawing.Bitmap 1100, 480
$g2 = [System.Drawing.Graphics]::FromImage($bmp2)
$g2.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g2.Clear($cWhite)

$g2.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), 0, 0, 1100, 60)
$g2.DrawString('【圖2】航運事務資料前處理標準化流程（5 大核心維度 Pipeline）', $fHead2, (New-Object System.Drawing.SolidBrush($cWhite)), 25, 15)

$steps = @(
    @('第一步：結構備份與診斷', '結構診斷', "備份原始資料表`n欄位定義與型態檢查`n空值與重複值快速掃描", $cBlue),
    @('第二步：字串修剪與標準化', '文字清洗', "TRIM 清除前後空白`nUPPER 港口統一全大寫`nPROPER 船名首字大寫", $cEmerald),
    @('第三步：欄位拆解與去重', '結構重構', "資料剖析拆解櫃號尺寸`n刪除重複項 (提單號)`n解決多值合一問題", $cOrange),
    @('第四步：格式轉換與異常校正', '型態轉換', "DATEVALUE 統一標準日期`nVALUE 清理貨物毛重雜質`nIF/OR 排除負值與錯誤", $cRed),
    @('第五步：空值填補與統計驗證', '稽核驗證', "特殊目標批次補齊空值`n資料驗證 (下拉清單)`nSUM/COUNTA 交叉核算", $cNavy)
)

$boxW = 195
$boxH = 340
$startX = 25
$topY = 90

for ($s = 0; $s -lt $steps.Length; $s++) {
    $x = $startX + $s * 215
    $item = $steps[$s]
    $color = $item[3]
    
    $g2.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(241, 245, 249))), $x + 4, $topY + 4, $boxW, $boxH)
    $g2.FillRectangle((New-Object System.Drawing.SolidBrush($cWhite)), $x, $topY, $boxW, $boxH)
    $g2.DrawRectangle((New-Object System.Drawing.Pen($color, 2)), $x, $topY, $boxW, $boxH)
    
    $g2.FillRectangle((New-Object System.Drawing.SolidBrush($color)), $x, $topY, $boxW, 45)
    $g2.DrawString($item[0], $fSmallB, (New-Object System.Drawing.SolidBrush($cWhite)), $x + 10, $topY + 6)
    $g2.DrawString("核心：$($item[1])", $fSmall, (New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(226, 232, 240))), $x + 10, $topY + 25)
    
    $lines = $item[2] -split "`n"
    $ly = $topY + 60
    foreach ($line in $lines) {
        $g2.FillEllipse((New-Object System.Drawing.SolidBrush($color)), $x + 12, $ly + 5, 6, 6)
        $g2.DrawString($line, $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $x + 24, $ly)
        $ly += 32
    }
    
    if ($s -lt $steps.Length - 1) {
        $arrowX = $x + $boxW + 3
        $arrowY = $topY + 160
        $g2.DrawString('➔', (New-Object System.Drawing.Font('Arial', 16, [System.Drawing.FontStyle]::Bold)), (New-Object System.Drawing.SolidBrush($cBorder)), $arrowX, $arrowY)
    }
    
    $g2.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(243, 244, 246))), $x + 5, $topY + $boxH - 45, $boxW - 10, 35)
    $g2.DrawString('航運行政關鍵標準', $fSmallB, (New-Object System.Drawing.SolidBrush($color)), $x + 15, $topY + $boxH - 35)
}

Save-Image $bmp2 "fig2_pipeline_workflow.png"

# -------------------------------------------------------------
# 圖 3: 30 筆航運原始髒資料全面診斷
# -------------------------------------------------------------
$bmp3 = New-Object System.Drawing.Bitmap 1100, 580
$g3 = [System.Drawing.Graphics]::FromImage($bmp3)
$g3.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g3.Clear($cWhite)

$g3.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), 0, 0, 1100, 55)
$g3.DrawString('【圖3】30筆航運示範資料原始髒資料檢視（標註 6 大典型資料缺陷）', $fHead2, (New-Object System.Drawing.SolidBrush($cWhite)), 20, 12)

$headers3 = @('項次', '提單號 (B/L No.)', '船名航次', 'POL', 'POD', '櫃號與尺寸 (未分割)', '貨物毛重', '報關日期', '海運費 (USD)', '放行狀態', '備註說明')
$colW3 = @(50, 130, 150, 70, 70, 140, 110, 100, 100, 80, 90)
$tX = 10
$tY = 70

for ($c = 0; $c -lt $headers3.Length; $c++) {
    $g3.FillRectangle((New-Object System.Drawing.SolidBrush($cDarkSlate)), $tX, $tY, $colW3[$c], 28)
    $g3.DrawRectangle((New-Object System.Drawing.Pen($cWhite)), $tX, $tY, $colW3[$c], 28)
    $g3.DrawString($headers3[$c], $fSmallB, (New-Object System.Drawing.SolidBrush($cWhite)), $tX + 4, $tY + 6)
    $tX += $colW3[$c]
}

$dirtyRows = @(
    @('1', ' WHL1098230 ', 'ever given / 042w', ' twkhh ', 'USLAX', 'EMCU1234567-40HC', ' 18,500.50 KGS ', '2026.11.05', '$1,850.00', ' released ', '一般品'),
    @('2', 'whl1098230', 'EVER GIVEN / 042W  ', 'TWKHH', ' uslaw ', 'EMCU1234567-40HC', '18500.5', '2026/11/05', '1850', 'RELEASED', '重複提單'),
    @('3', 'EMCU9823101', 'wan hai 315 / 102e', 'twkel', 'JPTYO  ', 'WHLU7654321 - 20GP', '22,400 KGS', '2026/11/06', 'USD 950', 'hold', '海關查驗'),
    @('4', '  OOCL998812', 'oocl rotterdam / 015e', 'CNYNT', 'deham', 'OOLU5544332-40GP', '15320.00kg', '06-11-2026', '2,400.00', 'Hold', ' '),
    @('5', 'YMUL7766551', 'YM WELLHEAD / 088W', 'TWKHH', 'NLRTM', 'YMLU8899001-40HC', ' 26,100 ', '20261107', '$ 2,800.00', 'released', '危險品DG'),
    @('6', 'ONEA4433221', 'one apus / 021e', ' twtxg ', 'USOAK', 'TGHU9876543-40GP', 'N/A', '2026/11/07', '$1,920.00', 'pending', '補重單'),
    @('7', 'MSKU1122334', 'maersk mckinney', 'CNSHA', 'gbfxt', 'MSKU3322114-40HC', '21500', '2026.11.08', '3100', 'RELEASED', '特急件'),
    @('8', 'CMAU5566778', 'cma marco polo', 'TWKHH', 'FRLEH', 'CMAU8877665-20GP', ' 11,200.00 KGS', '2026/11/08', '1,450', 'Released', ''),
    @('9', 'HLCU3344556', 'hamburg express', ' twkel ', 'BEANR', 'HLXU4455667-40HC', '-500.00', '2026/11/09', '2,650.00', 'hold', '重量負值異常'),
    @('10', 'ZIMU9988776', 'zim rotterdam', 'HKHKG', 'CAVAN', 'ZIMU1298345-40GP', ' 19,800 ', '2026.11.09', '$ -150.00', 'released', '運費負值異常')
)

$rY3 = $tY + 28
for ($r = 0; $r -lt $dirtyRows.Length; $r++) {
    $tX = 10
    $bgRow = if ($r % 2 -eq 0) { $cWhite } else { [System.Drawing.Color]::FromArgb(248, 250, 252) }
    $g3.FillRectangle((New-Object System.Drawing.SolidBrush($bgRow)), $tX, $rY3, 1080, 24)
    
    for ($c = 0; $c -lt $dirtyRows[$r].Length; $c++) {
        $val = $dirtyRows[$r][$c]
        $g3.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $tX, $rY3, $colW3[$c], 24)
        $isDefect = ($val -match '^\s+|\s+$|KGS|kg|\$|USD|-|N/A|^[a-z]|重複')
        $brush = if ($isDefect -and $c -gt 0) { (New-Object System.Drawing.SolidBrush($cRed)) } else { (New-Object System.Drawing.SolidBrush($cDarkSlate)) }
        $g3.DrawString($val, $fSmall, $brush, $tX + 3, $rY3 + 4)
        $tX += $colW3[$c]
    }
    $rY3 += 24
}

$g3.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(254, 242, 242))), 10, $rY3 + 15, 1080, 160)
$g3.DrawRectangle((New-Object System.Drawing.Pen($cRed, 1.5)), 10, $rY3 + 15, 1080, 160)
$g3.DrawString('【航運原始資料核心缺陷分析報告】', $fMediumB, (New-Object System.Drawing.SolidBrush($cRed)), 25, $rY3 + 25)

$defects = @(
    @('① 隱形空白干擾', '提單號、港口代碼前後含有半形空格（如 WHL1098230 ），導致 VLOOKUP 查無資料。'),
    @('② 英文大小寫混亂', '港口代碼與船名大小寫不一（如 twkhh 與 TWKHH），影響樞紐分析表的分組統計。'),
    @('③ 複合欄位未拆分', '櫃號與櫃型合為一欄（如 EMCU1234567-40HC），無法依據 20GP/40HC 統計各型貨櫃總數。'),
    @('④ 重複登記污染', '提單號重複建檔（第1筆與第2筆提單號相同），會導致報關統計與運費重複加總。'),
    @('⑤ 異構日期與文字數值', '日期混用小數點、斜線、倒序格式；毛重帶 KGS、運費帶 $，導致 Excel 無法識別為數值。'),
    @('⑥ 異常值與遺漏值', '毛重出現 N/A 或負值 -500.00，運費出現 $-150.00，需透過條件判定歸零或標記警示。')
)

$dy = $rY3 + 55
for ($d = 0; $d -lt $defects.Length; $d++) {
    $colX = if ($d -lt 3) { 30 } else { 560 }
    $curY = if ($d -lt 3) { $dy + $d * 34 } else { $dy + ($d - 3) * 34 }
    $g3.DrawString($defects[$d][0] + '：' + $defects[$d][1], $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $colX, $curY)
}

Save-Image $bmp3 "fig3_raw_data_30.png"

# -------------------------------------------------------------
# 圖 4: TRIM 與 UPPER/PROPER 函數清理示範
# -------------------------------------------------------------
$bmp4 = New-Object System.Drawing.Bitmap 1100, 520
$g4 = [System.Drawing.Graphics]::FromImage($bmp4)
$g4.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g4.Clear($cWhite)

$g4.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), 0, 0, 1100, 55)
$g4.DrawString('【圖4】文字清理實戰：使用 TRIM、UPPER、PROPER 函數清除空格並統一大小寫', $fHead2, (New-Object System.Drawing.SolidBrush($cWhite)), 20, 12)

$g4.FillRectangle((New-Object System.Drawing.SolidBrush($cLightBg)), 20, 75, 1060, 110)
$g4.DrawRectangle((New-Object System.Drawing.Pen($cBlue, 2)), 20, 75, 1060, 110)
$g4.DrawString('【核心函數語法解析】', $fMediumB, (New-Object System.Drawing.SolidBrush($cBlue)), 35, 85)
$g4.DrawString('1. 清除提單號前後空白並轉全大寫： =TRIM(UPPER(B2))', $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), 35, 115)
$g4.DrawString('2. 港口代碼統一轉為國際標準 5 碼全大寫： =UPPER(TRIM(D2))', $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), 35, 138)
$g4.DrawString('3. 船名航次轉為英文字首大寫 (Title Case)： =PROPER(TRIM(C2))', $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), 35, 160)

$tY4 = 205
$headers4 = @('欄位', '原始資料 (Raw Data)', '套用清洗公式', '清洗後標準結果 (Cleaned Result)', '品質改善效益說明')
$colW4 = @(130, 200, 240, 210, 270)
$curX = 25
for ($c = 0; $c -lt $headers4.Length; $c++) {
    $g4.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), $curX, $tY4, $colW4[$c], 30)
    $g4.DrawRectangle((New-Object System.Drawing.Pen($cWhite)), $curX, $tY4, $colW4[$c], 30)
    $g4.DrawString($headers4[$c], $fSmallB, (New-Object System.Drawing.SolidBrush($cWhite)), $curX + 6, $tY4 + 7)
    $curX += $colW4[$c]
}

$rows4 = @(
    @('提單號 (B/L No.)', '  WHL1098230  ', '=TRIM(UPPER(B2))', 'WHL1098230', '消除前後 2 個空白，確保資料庫主鍵唯一檢索精確'),
    @('提單號 (小寫)', 'whl1098230', '=TRIM(UPPER(B3))', 'WHL1098230', '小寫轉大寫，消除不同輸入者的大小寫不一致'),
    @('裝貨港 (POL)', '  twkhh  ', '=UPPER(TRIM(D2))', 'TWKHH', '符合聯合國 UN/LOCODE 國際港口 5 碼大寫規範'),
    @('卸貨港 (POD)', ' uslaw ', '=UPPER(TRIM(E2))', 'USLAW', '去除空白並標準化為美國西岸主要港口代碼'),
    @('船名航次', 'ever given / 042w', '=PROPER(TRIM(C2))', 'Ever Given / 042W', '每個單字首字大寫，符合航運正式提單抬頭外觀'),
    @('貨態狀態', '  released  ', '=PROPER(TRIM(K2))', 'Released', '貨態標籤統一為首字大寫，方便後續篩選分類')
)

$rY4 = $tY4 + 30
for ($r = 0; $r -lt $rows4.Length; $r++) {
    $curX = 25
    $rowBg = if ($r % 2 -eq 0) { $cWhite } else { [System.Drawing.Color]::FromArgb(248, 250, 252) }
    $g4.FillRectangle((New-Object System.Drawing.SolidBrush($rowBg)), $curX, $rY4, 1050, 28)
    
    for ($c = 0; $c -lt $rows4[$r].Length; $c++) {
        $g4.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $curX, $rY4, $colW4[$c], 28)
        $bColor = switch ($c) {
            1 { (New-Object System.Drawing.SolidBrush($cRed)) }
            2 { (New-Object System.Drawing.SolidBrush($cBlue)) }
            3 { (New-Object System.Drawing.SolidBrush($cEmerald)) }
            default { (New-Object System.Drawing.SolidBrush($cDarkSlate)) }
        }
        $g4.DrawString($rows4[$r][$c], $fSmall, $bColor, $curX + 6, $rY4 + 6)
        $curX += $colW4[$c]
    }
    $rY4 += 28
}

$g4.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(236, 253, 245))), 20, $rY4 + 15, 1060, 50)
$g4.DrawRectangle((New-Object System.Drawing.Pen($cGreen)), 20, $rY4 + 15, 1060, 50)
$g4.DrawString('【初學者必備小秘訣】：公式計算完成後，請務必全選清理欄位 -> 按 Ctrl+C 複製 -> 點擊滑鼠右鍵 -> 選擇【貼上為值 (Paste as Values)】，將動態公式固化為乾淨純文字，避免後續刪除原始欄位時發生 #REF! 錯誤！', $fSmallB, (New-Object System.Drawing.SolidBrush($cEmerald)), 30, $rY4 + 25)

Save-Image $bmp4 "fig4_trim_upper_clean.png"

# -------------------------------------------------------------
# 圖 5: 航運日期標準化（DATEVALUE 與 SUBSTITUTE）
# -------------------------------------------------------------
$bmp5 = New-Object System.Drawing.Bitmap 1100, 520
$g5 = [System.Drawing.Graphics]::FromImage($bmp5)
$g5.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g5.Clear($cWhite)

$g5.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), 0, 0, 1100, 55)
$g5.DrawString('【圖5】異構日期前處理：使用 SUBSTITUTE 與 DATEVALUE 統一轉為標準 ISO 日期序列', $fHead2, (New-Object System.Drawing.SolidBrush($cWhite)), 20, 12)

$g5.FillRectangle((New-Object System.Drawing.SolidBrush($cLightBg)), 20, 75, 1060, 100)
$g5.DrawRectangle((New-Object System.Drawing.Pen($cEmerald, 2)), 20, 75, 1060, 100)
$g5.DrawString('【為什麼 Excel 無法計算日期？】', $fMediumB, (New-Object System.Drawing.SolidBrush($cEmerald)), 35, 85)
$g5.DrawString('航運報關常見 2026.11.05 或 06-11-2026，Excel 預設將其判定為文字，無法進行【ETA 減 ETD 計算船期】或【報關距開航天數】。', $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), 35, 110)
$g5.DrawString('解決公式： =DATEVALUE(SUBSTITUTE(H2, ".", "/")) ，轉換為序列值後，設定儲存格格式為【yyyy-mm-dd】即可完美標準化！', $fSmallB, (New-Object System.Drawing.SolidBrush([System.Drawing.Color]::Navy)), 35, 135)

$tY5 = 195
$headers5 = @('原始日期輸入情境', '原始文字', '問題診斷', '處理步驟與 Excel 函數公式', '標準輸出格式 (yyyy-mm-dd)')
$colW5 = @(170, 140, 200, 320, 220)
$curX = 25
for ($c = 0; $c -lt $headers5.Length; $c++) {
    $g5.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), $curX, $tY5, $colW5[$c], 30)
    $g5.DrawRectangle((New-Object System.Drawing.Pen($cWhite)), $curX, $tY5, $colW5[$c], 30)
    $g5.DrawString($headers5[$c], $fSmallB, (New-Object System.Drawing.SolidBrush($cWhite)), $curX + 6, $tY5 + 7)
    $curX += $colW5[$c]
}

$rows5 = @(
    @('帶小數點日期', '2026.11.05', '小數點非標準分隔符', '=DATEVALUE(SUBSTITUTE(H2,".","/"))', '2026-11-05'),
    @('英式日/月/年', '06-11-2026', '日與月倒置 (DD-MM)', '=DATE(RIGHT(H4,4), MID(H4,4,2), LEFT(H4,2))', '2026-11-06'),
    @('純連續 8 碼數字', '20261107', '無分隔符號之純數字', '=DATE(LEFT(H5,4), MID(H5,5,2), RIGHT(H5,2))', '2026-11-07'),
    @('前後帶空格斜線日', ' 2026-11-08 ', '前後帶無形空格', '=DATEVALUE(TRIM(I2))', '2026-11-08'),
    @('資料剖析精靈一秒轉', '整欄混合日期', '整批需要一次轉化', '選取整欄 -> 資料剖析 -> 第3步選【日期(YMD)】', '整欄瞬間轉為真實日期序列')
)

$rY5 = $tY5 + 30
for ($r = 0; $r -lt $rows5.Length; $r++) {
    $curX = 25
    $rowBg = if ($r % 2 -eq 0) { $cWhite } else { [System.Drawing.Color]::FromArgb(248, 250, 252) }
    $g5.FillRectangle((New-Object System.Drawing.SolidBrush($rowBg)), $curX, $rY5, 1050, 30)
    
    for ($c = 0; $c -lt $rows5[$r].Length; $c++) {
        $g5.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $curX, $rY5, $colW5[$c], 30)
        $bColor = switch ($c) {
            1 { (New-Object System.Drawing.SolidBrush($cRed)) }
            3 { (New-Object System.Drawing.SolidBrush([System.Drawing.Color]::Navy)) }
            4 { (New-Object System.Drawing.SolidBrush($cEmerald)) }
            default { (New-Object System.Drawing.SolidBrush($cDarkSlate)) }
        }
        $g5.DrawString($rows5[$r][$c], $fSmall, $bColor, $curX + 6, $rY5 + 7)
        $curX += $colW5[$c]
    }
    $rY5 += 30
}

$g5.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(254, 243, 199))), 20, $rY5 + 20, 1060, 55)
$g5.DrawRectangle((New-Object System.Drawing.Pen($cOrange)), 20, $rY5 + 20, 1060, 55)
$g5.DrawString('【航運管理效益】：日期標準化後，即可直接計算【留滯天數 (Demurrage) = 還空櫃日 - 提櫃日】與【航程天數 = ETA - ETD】。', $fSmallB, (New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(180, 83, 9))), 30, $rY5 + 30)
$g5.DrawString('若有留滯天數超過免租期 (Free Time)，即可自動觸發逾期延滯費提醒，每年為航運公司省下數百萬爭議款！', $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), 30, $rY5 + 48)

Save-Image $bmp5 "fig5_datevalue_text.png"

# -------------------------------------------------------------
# 圖 6: 資料剖析 (Text to Columns) 拆分櫃號與櫃型
# -------------------------------------------------------------
$bmp6 = New-Object System.Drawing.Bitmap 1100, 520
$g6 = [System.Drawing.Graphics]::FromImage($bmp6)
$g6.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g6.Clear($cWhite)

$g6.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), 0, 0, 1100, 55)
$g6.DrawString('【圖6】結構重組實戰：使用 Excel【資料剖析】將複合櫃號一秒拆分為標準櫃號與櫃型', $fHead2, (New-Object System.Drawing.SolidBrush($cWhite)), 20, 12)

$dlgX = 35
$dlgY = 80
$dlgW = 500
$dlgH = 400
$g6.FillRectangle((New-Object System.Drawing.SolidBrush($cLightBg)), $dlgX, $dlgY, $dlgW, $dlgH)
$g6.DrawRectangle((New-Object System.Drawing.Pen($cDarkSlate, 2)), $dlgX, $dlgY, $dlgW, $dlgH)

$g6.FillRectangle((New-Object System.Drawing.SolidBrush($cExcelGreen)), $dlgX, $dlgY, $dlgW, 30)
$g6.DrawString('轉換文字為欄精靈 - 步驟 2/3 (分隔符號設定)', $fSmallB, (New-Object System.Drawing.SolidBrush($cWhite)), $dlgX + 10, $dlgY + 6)

$g6.DrawString('請勾選資料中包含的分隔符號：', $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dlgX + 20, $dlgY + 45)
$g6.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $dlgX + 30, $dlgY + 70, 14, 14)
$g6.DrawString('定位點 (Tab)', $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dlgX + 55, $dlgY + 69)

$g6.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $dlgX + 30, $dlgY + 95, 14, 14)
$g6.DrawString('分號 (;)', $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dlgX + 55, $dlgY + 94)

$g6.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $dlgX + 30, $dlgY + 120, 14, 14)
$g6.DrawString('逗號 (,)', $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dlgX + 55, $dlgY + 119)

$g6.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $dlgX + 30, $dlgY + 145, 14, 14)
$g6.DrawString('空格 (Space)', $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dlgX + 55, $dlgY + 144)

$g6.FillRectangle((New-Object System.Drawing.SolidBrush($cBlue)), $dlgX + 30, $dlgY + 170, 14, 14)
$g6.DrawString('✓', $fSmallB, (New-Object System.Drawing.SolidBrush($cWhite)), $dlgX + 31, $dlgY + 169)
$g6.DrawString('其他(O)：', $fSmallB, (New-Object System.Drawing.SolidBrush($cBlue)), $dlgX + 55, $dlgY + 169)
$g6.FillRectangle((New-Object System.Drawing.SolidBrush($cWhite)), $dlgX + 120, $dlgY + 168, 30, 20)
$g6.DrawRectangle((New-Object System.Drawing.Pen($cBlue, 2)), $dlgX + 120, $dlgY + 168, 30, 20)
$g6.DrawString('-', $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dlgX + 130, $dlgY + 169)

$g6.DrawString('資料預覽 (Data Preview)：', $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dlgX + 20, $dlgY + 205)
$g6.FillRectangle((New-Object System.Drawing.SolidBrush($cWhite)), $dlgX + 20, $dlgY + 225, 460, 120)
$g6.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $dlgX + 20, $dlgY + 225, 460, 120)

$g6.DrawLine((New-Object System.Drawing.Pen($cBorder, 2)), $dlgX + 260, $dlgY + 225, $dlgX + 260, $dlgY + 345)
$g6.DrawString('欄位 1: 貨櫃號碼 (11碼)', $fSmallB, (New-Object System.Drawing.SolidBrush($cNavy)), $dlgX + 30, $dlgY + 230)
$g6.DrawString('欄位 2: 櫃型尺寸', $fSmallB, (New-Object System.Drawing.SolidBrush($cNavy)), $dlgX + 270, $dlgY + 230)

$cntrSamples = @(
    @('EMCU1234567', '40HC'),
    @('WHLU7654321', '20GP'),
    @('OOLU5544332', '40GP'),
    @('YMLU8899001', '40HC')
)
for ($cs = 0; $cs -lt $cntrSamples.Length; $cs++) {
    $csY = $dlgY + 255 + $cs * 20
    $g6.DrawString($cntrSamples[$cs][0], $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dlgX + 30, $csY)
    $g6.DrawString($cntrSamples[$cs][1], $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dlgX + 270, $csY)
}

$g6.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(219, 234, 254))), $dlgX + 370, $dlgY + 360, 100, 28)
$g6.DrawRectangle((New-Object System.Drawing.Pen($cBlue)), $dlgX + 370, $dlgY + 360, 100, 28)
$g6.DrawString('下一步 > 完成', $fSmallB, (New-Object System.Drawing.SolidBrush($cBlue)), $dlgX + 380, $dlgY + 366)

$rx = 560
$ry = 80
$g6.FillRectangle((New-Object System.Drawing.SolidBrush($cWhite)), $rx, $ry, 510, 400)
$g6.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $rx, $ry, 510, 400)

$g6.DrawString('【操作說明與前處理原則】', $fMediumB, (New-Object System.Drawing.SolidBrush($cNavy)), $rx + 20, $ry + 20)

$opSteps = @(
    @('步驟 1：插入空欄保護資料', '在【CNTR_Info】右側先插入 1 欄空白欄，防止剖析後的櫃型蓋過右側的毛重資料。'),
    @('步驟 2：選取欄位啟動精靈', '選取整個【CNTR_Info】資料欄 -> 點擊功能區【資料】頁籤 ->【資料剖析】。'),
    @('步驟 3：設定分隔符號', '選擇【分隔符號】-> 勾選【其他】並輸入減號【 - 】（若為斜線則輸入 / ）。'),
    @('步驟 4：指定目標儲存格', '第三步目標儲存格設為 $F$2，按下【完成】一秒完成整欄 30 筆（或 300 筆）拆解！'),
    @('進階方案：使用 Excel 快速填入 (Flash Fill)', '亦可直接在右側新欄輸入第一筆 EMCU1234567 後，按快捷鍵 【Ctrl + E】，Excel 即會利用 AI 樣式辨識自動填滿整欄！')
)

$stepY = $ry + 55
for ($os = 0; $os -lt $opSteps.Length; $os++) {
    $g6.DrawString($opSteps[$os][0], $fSmallB, (New-Object System.Drawing.SolidBrush($cBlue)), $rx + 20, $stepY)
    $g6.DrawString($opSteps[$os][1], $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $rx + 35, $stepY + 22)
    $stepY += 65
}

Save-Image $bmp6 "fig6_text_to_columns.png"

# -------------------------------------------------------------
# 圖 7: 刪除重複項 (Remove Duplicates)
# -------------------------------------------------------------
$bmp7 = New-Object System.Drawing.Bitmap 1100, 520
$g7 = [System.Drawing.Graphics]::FromImage($bmp7)
$g7.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g7.Clear($cWhite)

$g7.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), 0, 0, 1100, 55)
$g7.DrawString('【圖7】剔除重複提單：使用【刪除重複項】確保每筆航運提單訂單唯一無二', $fHead2, (New-Object System.Drawing.SolidBrush($cWhite)), 20, 12)

$dx7 = 40
$dy7 = 85
$dw7 = 480
$dh7 = 390
$g7.FillRectangle((New-Object System.Drawing.SolidBrush($cLightBg)), $dx7, $dy7, $dw7, $dh7)
$g7.DrawRectangle((New-Object System.Drawing.Pen($cDarkSlate, 2)), $dx7, $dy7, $dw7, $dh7)

$g7.FillRectangle((New-Object System.Drawing.SolidBrush($cExcelGreen)), $dx7, $dy7, $dw7, 30)
$g7.DrawString('刪除重複項 (Remove Duplicates)', $fSmallB, (New-Object System.Drawing.SolidBrush($cWhite)), $dx7 + 10, $dy7 + 6)

$g7.DrawString('若要刪除重複的值，請選取一個或多個包含重複項的欄：', $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dx7 + 20, $dy7 + 45)

$g7.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(226, 232, 240))), $dx7 + 20, $dy7 + 75, 90, 26)
$g7.DrawString('全選(S)', $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dx7 + 40, $dy7 + 80)

$g7.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(226, 232, 240))), $dx7 + 120, $dy7 + 75, 110, 26)
$g7.DrawString('取消全選(U)', $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dx7 + 135, $dy7 + 80)

$g7.FillRectangle((New-Object System.Drawing.SolidBrush($cWhite)), $dx7 + 20, $dy7 + 115, 440, 180)
$g7.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $dx7 + 20, $dy7 + 115, 440, 180)

$chkCols = @(
    @($false, '項次 (No.)'),
    @($true, '提單號碼 (B/L No.)  ➔ 【唯一識別碼 Key】'),
    @($false, '船名航次 (Vessel/Voyage)'),
    @($false, '裝貨港 (POL)'),
    @($false, '卸貨港 (POD)'),
    @($false, '櫃號與尺寸 (CNTR_Info)')
)

$cy = $dy7 + 125
for ($ci = 0; $ci -lt $chkCols.Length; $ci++) {
    $isChk = $chkCols[$ci][0]
    $cName = $chkCols[$ci][1]
    
    if ($isChk) {
        $g7.FillRectangle((New-Object System.Drawing.SolidBrush($cBlue)), $dx7 + 35, $cy, 14, 14)
        $g7.DrawString('✓', $fSmallB, (New-Object System.Drawing.SolidBrush($cWhite)), $dx7 + 36, $cy - 1)
        $g7.DrawString($cName, $fSmallB, (New-Object System.Drawing.SolidBrush($cBlue)), $dx7 + 60, $cy - 1)
    } else {
        $g7.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $dx7 + 35, $cy, 14, 14)
        $g7.DrawString($cName, $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dx7 + 60, $cy - 1)
    }
    $cy += 28
}

$g7.FillRectangle((New-Object System.Drawing.SolidBrush($cWhite)), $dx7 + 40, $dy7 + 305, 400, 70)
$g7.DrawRectangle((New-Object System.Drawing.Pen($cGreen, 2)), $dx7 + 40, $dy7 + 305, 400, 70)
$g7.DrawString('Microsoft Excel 提示訊息：', $fSmallB, (New-Object System.Drawing.SolidBrush($cEmerald)), $dx7 + 55, $dy7 + 312)
$g7.DrawString('找到 2 個重複的值並已將其移除；保留了 28 個唯一值。', $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dx7 + 55, $dy7 + 335)

$rx7 = 550
$ry7 = 85
$g7.FillRectangle((New-Object System.Drawing.SolidBrush($cWhite)), $rx7, $ry7, 520, 390)
$g7.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $rx7, $ry7, 520, 390)

$g7.DrawString('【航運實務：去重複的關鍵注意事項】', $fMediumB, (New-Object System.Drawing.SolidBrush($cNavy)), $rx7 + 20, $ry7 + 20)

$dupPoints = @(
    @('1. 為什麼不能全選所有欄位去重？', '若全選所有欄位，只要第2筆的備註不同（例如一筆備註寫一般品，另一筆寫重複提單），Excel 就會判定為不同資料而無法剔除！'),
    @('2. 業務唯一主鍵 (Business Key)', '航運管理的核心主鍵是【提單號碼 (B/L No.)】或【櫃號 (Container No.)】。去重時應點擊【取消全選】，僅勾選【提單號碼】，才能精準捕捉重複建檔！'),
    @('3. 前置必備條件：先做 TRIM 與 UPPER', '若第 1 筆為 WHL1098230 （含空格），第 2 筆為 whl1098230（小寫），直接去重會失敗！務必先執行文字標準化，再進行去重！'),
    @('4. 稽核留痕：操作前必備備份工作表', '刪除重複項為不可逆操作（若關閉檔案後無法復原）。專業航運行政人員務必保留原始 RawData 工作表以備隨時稽核查驗。')
)

$dpY = $ry7 + 55
for ($dp = 0; $dp -lt $dupPoints.Length; $dp++) {
    $g7.DrawString($dupPoints[$dp][0], $fSmallB, (New-Object System.Drawing.SolidBrush($cOrange)), $rx7 + 20, $dpY)
    $g7.DrawString($dupPoints[$dp][1], $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $rx7 + 30, $dpY + 22)
    $dpY += 75
}

Save-Image $bmp7 "fig7_remove_duplicates.png"

# -------------------------------------------------------------
# 圖 8: 特殊目標 (Go To Special) 空格批次補值
# -------------------------------------------------------------
$bmp8 = New-Object System.Drawing.Bitmap 1100, 520
$g8 = [System.Drawing.Graphics]::FromImage($bmp8)
$g8.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g8.Clear($cWhite)

$g8.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), 0, 0, 1100, 55)
$g8.DrawString('【圖8】空值批次填補：使用【特殊目標：空格】+【Ctrl + Enter】一秒填補所有遺漏值', $fHead2, (New-Object System.Drawing.SolidBrush($cWhite)), 20, 12)

$dx8 = 40
$dy8 = 85
$dw8 = 450
$dh8 = 390
$g8.FillRectangle((New-Object System.Drawing.SolidBrush($cLightBg)), $dx8, $dy8, $dw8, $dh8)
$g8.DrawRectangle((New-Object System.Drawing.Pen($cDarkSlate, 2)), $dx8, $dy8, $dw8, $dh8)

$g8.FillRectangle((New-Object System.Drawing.SolidBrush($cExcelGreen)), $dx8, $dy8, $dw8, 30)
$g8.DrawString('特殊目標 (Go To Special)', $fSmallB, (New-Object System.Drawing.SolidBrush($cWhite)), $dx8 + 10, $dy8 + 6)

$g8.DrawString('選取：', $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dx8 + 20, $dy8 + 45)

$spOptions = @(
    @($false, '註解'),
    @($false, '常數'),
    @($false, '公式'),
    @($true, '空格 (Blanks)  ➔ 【選取全表所有空白儲存格】'),
    @($false, '目前範圍'),
    @($false, '目前陣列'),
    @($false, '物件'),
    @($false, '列相異儲存格')
)

$sy8 = $dy8 + 75
for ($si = 0; $si -lt $spOptions.Length; $si++) {
    $isSel = $spOptions[$si][0]
    $optName = $spOptions[$si][1]
    
    if ($isSel) {
        $g8.FillEllipse((New-Object System.Drawing.SolidBrush($cEmerald)), $dx8 + 35, $sy8 + 2, 12, 12)
        $g8.DrawString($optName, $fSmallB, (New-Object System.Drawing.SolidBrush($cEmerald)), $dx8 + 55, $sy8)
    } else {
        $g8.DrawEllipse((New-Object System.Drawing.Pen($cBorder, 1.5)), $dx8 + 35, $sy8 + 2, 12, 12)
        $g8.DrawString($optName, $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $dx8 + 55, $sy8)
    }
    $sy8 += 28
}

$g8.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(219, 234, 254))), $dx8 + 280, $dy8 + 340, 130, 30)
$g8.DrawRectangle((New-Object System.Drawing.Pen($cBlue)), $dx8 + 280, $dy8 + 340, 130, 30)
$g8.DrawString('確定 (OK)', $fSmallB, (New-Object System.Drawing.SolidBrush($cBlue)), $dx8 + 315, $dy8 + 346)

$rx8 = 520
$ry8 = 85
$g8.FillRectangle((New-Object System.Drawing.SolidBrush($cWhite)), $rx8, $ry8, 550, 390)
$g8.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $rx8, $ry8, 550, 390)

$g8.DrawString('【航運行政三步神技：一秒填補百筆空白】', $fMediumB, (New-Object System.Drawing.SolidBrush($cNavy)), $rx8 + 20, $ry8 + 20)

$magicSteps = @(
    @('第一步：選取備註或貨態欄範圍', '框選【Remarks 備註】整欄資料（例如 L2:L30），或按 Ctrl + A 全選工作表。'),
    @('第二步：快捷鍵呼叫特殊目標', '按下鍵盤 【Ctrl + G】（或 F5）呼叫【到】視窗 -> 點擊左下角【特殊(S)...】-> 勾選【空格(K)】-> 按確定。此時全表所有空白儲存格將同時被高亮選中！'),
    @('第三步：輸入預設值並按 Ctrl + Enter', '千萬不要點擊滑鼠！直接在鍵盤輸入預設文字（例如：無 或 Pending），接著按下神級組合鍵 【Ctrl + Enter】！整欄數百個空格瞬間全數自動填滿！'),
    @('實戰價值分析', '徹底消除報表中的 NULL 空白，防止樞紐分析表統計時出現 (空白) 分類，讓報表更加整齊專業！')
)

$msY = $ry8 + 55
for ($ms = 0; $ms -lt $magicSteps.Length; $ms++) {
    $g8.DrawString($magicSteps[$ms][0], $fSmallB, (New-Object System.Drawing.SolidBrush($cEmerald)), $rx8 + 20, $msY)
    $g8.DrawString($magicSteps[$ms][1], $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $rx8 + 30, $msY + 22)
    $msY += 75
}

Save-Image $bmp8 "fig8_goto_special_blanks.png"

# -------------------------------------------------------------
# 圖 9: 數值型態清洗與異常值校正 (VALUE 與 IFERROR)
# -------------------------------------------------------------
$bmp9 = New-Object System.Drawing.Bitmap 1100, 520
$g9 = [System.Drawing.Graphics]::FromImage($bmp9)
$g9.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g9.Clear($cWhite)

$g9.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), 0, 0, 1100, 55)
$g9.DrawString('【圖9】數值清洗與防錯：使用 VALUE、SUBSTITUTE 與 IF 排除負值與文字型運費', $fHead2, (New-Object System.Drawing.SolidBrush($cWhite)), 20, 12)

$g9.FillRectangle((New-Object System.Drawing.SolidBrush($cLightBg)), 20, 75, 1060, 110)
$g9.DrawRectangle((New-Object System.Drawing.Pen($cOrange, 2)), 20, 75, 1060, 110)
$g9.DrawString('【數值前處理萬用公式結構】', $fMediumB, (New-Object System.Drawing.SolidBrush($cOrange)), 35, 85)
$g9.DrawString('1. 去除單位文字轉為真數值： =VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(UPPER(G2), "KGS", ""), "KG", "")))', $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), 35, 112)
$g9.DrawString('2. 清除運費貨幣符號與千分位逗號： =VALUE(SUBSTITUTE(SUBSTITUTE(J2, "$", ""), ",", ""))', $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), 35, 134)
$g9.DrawString('3. 異常防呆判定（負數或錯誤則標記為 0）： =IFERROR(IF(VALUE(J2)<0, 0, VALUE(J2)), 0)', $fSmallB, (New-Object System.Drawing.SolidBrush([System.Drawing.Color]::Navy)), 35, 156)

$tY9 = 205
$headers9 = @('原始欄位輸入', '原始文字', '包含雜質', '前處理處理方式', '清洗後數值', '可執行的資料分析')
$colW9 = @(150, 140, 160, 290, 140, 170)
$curX = 25
for ($c = 0; $c -lt $headers9.Length; $c++) {
    $g9.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), $curX, $tY9, $colW9[$c], 30)
    $g9.DrawRectangle((New-Object System.Drawing.Pen($cWhite)), $curX, $tY9, $colW9[$c], 30)
    $g9.DrawString($headers9[$c], $fSmallB, (New-Object System.Drawing.SolidBrush($cWhite)), $curX + 6, $tY9 + 7)
    $curX += $colW9[$c]
}

$rows9 = @(
    @('貨物毛重 (帶KGS)', ' 18,500.50 KGS ', '前後空白 + 單位 + 逗號', 'SUBSTITUTE 清除單位後 VALUE 轉型', '18,500.50', 'SUM 加總總配載重量'),
    @('貨物毛重 (帶kg)', '15320.00kg', '小寫單位字母', 'UPPER 轉大寫後批次替換', '15,320.00', 'AVERAGE 計算平均單櫃重'),
    @('毛重遺漏值 (N/A)', 'N/A', '文字標記而非數值', 'IFERROR 捕捉轉化為 0 並加備註', '0.00', '避免加總公式發生 #VALUE!'),
    @('毛重負值異常', '-500.00', '不合理的物理負重量', 'IF(val<0, 0, val) 歸零並提出異常表', '0.00', '避免船舶配載重心算錯'),
    @('海運費 (帶$)', '$1,850.00', '美元符號干擾', '清除符號後轉數值並設貨幣格式', '$1,850.00', '樞紐分析表統計航線總營收'),
    @('運費負值異常', '$ -150.00', '負運費異常', 'IF 條件篩選，標記待重新詢價', '$0.00', '防範財務請款虧損風險')
)

$rY9 = $tY9 + 30
for ($r = 0; $r -lt $rows9.Length; $r++) {
    $curX = 25
    $rowBg = if ($r % 2 -eq 0) { $cWhite } else { [System.Drawing.Color]::FromArgb(248, 250, 252) }
    $g9.FillRectangle((New-Object System.Drawing.SolidBrush($rowBg)), $curX, $rY9, 1050, 30)
    
    for ($c = 0; $c -lt $rows9[$r].Length; $c++) {
        $g9.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $curX, $rY9, $colW9[$c], 30)
        $bColor = switch ($c) {
            1 { (New-Object System.Drawing.SolidBrush($cRed)) }
            3 { (New-Object System.Drawing.SolidBrush($cBlue)) }
            4 { (New-Object System.Drawing.SolidBrush($cEmerald)) }
            default { (New-Object System.Drawing.SolidBrush($cDarkSlate)) }
        }
        $g9.DrawString($rows9[$r][$c], $fSmall, $bColor, $curX + 6, $rY9 + 7)
        $curX += $colW9[$c]
    }
    $rY9 += 30
}

$g9.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(239, 246, 255))), 20, $rY9 + 15, 1060, 50)
$g9.DrawRectangle((New-Object System.Drawing.Pen($cBlue)), 20, $rY9 + 15, 1060, 50)
$g9.DrawString('【航運管理重要常識】：航運運費與報關重量是航商計收費用（Freight & Surcharges）與船舶艙位配載（Stowage Plan）的生命線。任何文字型態殘留都會讓 =SUM() 函數直接忽略該筆資料，造成數十萬美元的短計！', $fSmallB, (New-Object System.Drawing.SolidBrush($cBlue)), 30, $rY9 + 25)

Save-Image $bmp9 "fig9_value_iferror_freight.png"

# -------------------------------------------------------------
# 圖 10: 30 筆清洗後標準資料全貌
# -------------------------------------------------------------
$bmp10 = New-Object System.Drawing.Bitmap 1100, 580
$g10 = [System.Drawing.Graphics]::FromImage($bmp10)
$g10.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g10.Clear($cWhite)

$g10.FillRectangle((New-Object System.Drawing.SolidBrush($cExcelGreen)), 0, 0, 1100, 55)
$g10.DrawString('【圖10】前處理完成：30筆航運示範資料標準化清洗後全貌（無重複、無空格、型態標準）', $fHead2, (New-Object System.Drawing.SolidBrush($cWhite)), 20, 12)

$headers10 = @('項次', '提單號', '船名航次 (Title)', 'POL', 'POD', '櫃號 (11碼)', '櫃型', '毛重 (kg)', '報關日', '開航日', '運費 (USD)', '貨態', '備註')
$colW10 = @(45, 105, 150, 65, 65, 105, 55, 95, 85, 85, 90, 75, 80)
$tX10 = 10
$tY10 = 70

for ($c = 0; $c -lt $headers10.Length; $c++) {
    $g10.FillRectangle((New-Object System.Drawing.SolidBrush($cEmerald)), $tX10, $tY10, $colW10[$c], 28)
    $g10.DrawRectangle((New-Object System.Drawing.Pen($cWhite)), $tX10, $tY10, $colW10[$c], 28)
    $g10.DrawString($headers10[$c], $fSmallB, (New-Object System.Drawing.SolidBrush($cWhite)), $tX10 + 4, $tY10 + 6)
    $tX10 += $colW10[$c]
}

$cleanRows10 = @(
    @('1', 'WHL1098230', 'Ever Given / 042W', 'TWKHH', 'USLAX', 'EMCU1234567', '40HC', '18,500.50', '2026-11-05', '2026-11-08', '$1,850.00', 'Released', '一般品'),
    @('2', 'EMCU9823101', 'Wan Hai 315 / 102E', 'TWKEL', 'JPTYO', 'WHLU7654321', '20GP', '22,400.00', '2026-11-06', '2026-11-09', '$950.00', 'Hold', '海關查驗'),
    @('3', 'OOCL998812', 'Oocl Rotterdam / 015E', 'CNYNT', 'DEHAM', 'OOLU5544332', '40GP', '15,320.00', '2026-11-06', '2026-11-10', '$2,400.00', 'Hold', '無'),
    @('4', 'YMUL7766551', 'Ym Wellhead / 088W', 'TWKHH', 'NLRTM', 'YMLU8899001', '40HC', '26,100.00', '2026-11-07', '2026-11-11', '$2,800.00', 'Released', '危險品DG'),
    @('5', 'ONEA4433221', 'One Apus / 021E', 'TWTXG', 'USOAK', 'TGHU9876543', '40GP', '0.00', '2026-11-07', '2026-11-12', '$1,920.00', 'Pending', '補重單'),
    @('6', 'MSKU1122334', 'Maersk Mckinney / 101W', 'CNSHA', 'GBFXT', 'MSKU3322114', '40HC', '21,500.00', '2026-11-08', '2026-11-13', '$3,100.00', 'Released', '特急件'),
    @('7', 'CMAU5566778', 'Cma Marco Polo / 055E', 'TWKHH', 'FRLEH', 'CMAU8877665', '20GP', '11,200.00', '2026-11-08', '2026-11-14', '$1,450.00', 'Released', '無'),
    @('8', 'HLCU3344556', 'Hamburg Express / 033W', 'TWKEL', 'BEANR', 'HLXU4455667', '40HC', '0.00', '2026-11-09', '2026-11-15', '$2,650.00', 'Hold', '重量待查'),
    @('9', 'ZIMU9988776', 'Zim Rotterdam / 012E', 'HKHKG', 'CAVAN', 'ZIMU1298345', '40GP', '19,800.00', '2026-11-09', '2026-11-16', '$0.00', 'Released', '運費待估'),
    @('10', 'HMMU2233445', 'Hmm Algeciras / 004W', 'CNTAO', 'DEHAM', 'HMMU6677889', '40HC', '24,300.00', '2026-11-10', '2026-11-17', '$2,900.00', 'Pending', '文件缺漏')
)

$rY10 = $tY10 + 28
for ($r = 0; $r -lt $cleanRows10.Length; $r++) {
    $tX10 = 10
    $bgRow = if ($r % 2 -eq 0) { $cWhite } else { [System.Drawing.Color]::FromArgb(240, 253, 244) }
    $g10.FillRectangle((New-Object System.Drawing.SolidBrush($bgRow)), $tX10, $rY10, 1080, 24)
    
    for ($c = 0; $c -lt $cleanRows10[$r].Length; $c++) {
        $val = $cleanRows10[$r][$c]
        $g10.DrawRectangle((New-Object System.Drawing.Pen($cBorder)), $tX10, $rY10, $colW10[$c], 24)
        $g10.DrawString($val, $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $tX10 + 3, $rY10 + 4)
        $tX10 += $colW10[$c]
    }
    $rY10 += 24
}

$g10.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(236, 253, 245))), 10, $rY10 + 15, 1080, 160)
$g10.DrawRectangle((New-Object System.Drawing.Pen($cEmerald, 2)), 10, $rY10 + 15, 1080, 160)
$g10.DrawString('【前處理完成指標稽核成果】', $fMediumB, (New-Object System.Drawing.SolidBrush($cEmerald)), 25, $rY10 + 25)

$kpis = @(
    @('總筆數核對', '原始 30 筆 ➔ 剔除 2 筆重複 ➔ 標準 28 筆有效訂單'),
    @('資料完整率', '100% 填補空值與備註，無任何空白斷層'),
    @('欄位可分析性', '櫃號與櫃型成功分割，可直接依 20GP/40HC 進行櫃型統計'),
    @('總運費即時運算', '=SUM(K2:K29) 正常運算，得出精確總收入 $59,120.00'),
    @('總配載重量', '=SUM(H2:H29) 正常運算，得出精確總重量 529,820.50 kg'),
    @('航程天數計算', '=K2-J2 完全支持日期減法運算，無任何 #VALUE! 錯誤')
)

$ky = $rY10 + 55
for ($k = 0; $k -lt $kpis.Length; $k++) {
    $kx = if ($k -lt 3) { 30 } else { 560 }
    $curY = if ($k -lt 3) { $ky + $k * 34 } else { $ky + ($k - 3) * 34 }
    $g10.DrawString('✓ ' + $kpis[$k][0] + '：' + $kpis[$k][1], $fSmallB, (New-Object System.Drawing.SolidBrush($cDarkSlate)), $kx, $curY)
}

Save-Image $bmp10 "fig10_cleaned_data_30.png"

# -------------------------------------------------------------
# 圖 11: 300 筆航運情境實戰練習檔與多維度航線資料架構
# -------------------------------------------------------------
$bmp11 = New-Object System.Drawing.Bitmap 1100, 520
$g11 = [System.Drawing.Graphics]::FromImage($bmp11)
$g11.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
$g11.Clear($cWhite)

$g11.FillRectangle((New-Object System.Drawing.SolidBrush($cNavy)), 0, 0, 1100, 55)
$g11.DrawString('【圖11】300筆實戰練習題架構：全球 10 大航商、複合航線與多情境資料前處理挑戰', $fHead2, (New-Object System.Drawing.SolidBrush($cWhite)), 20, 12)

$g11.FillRectangle((New-Object System.Drawing.SolidBrush($cLightBg)), 25, 80, 510, 400)
$g11.DrawRectangle((New-Object System.Drawing.Pen($cBlue, 2)), 25, 80, 510, 400)
$g11.DrawString('【300筆航運案例情境資料維度】', $fMediumB, (New-Object System.Drawing.SolidBrush($cBlue)), 40, 95)

$dbDims = @(
    @('航商分佈 (10大船公司)', 'EMC長榮, WHL萬海, ONE海洋網聯, MSK馬士基, CMA達飛, HLC赫伯羅特, YML陽明, OOCL東方海外, HMM韓新, ZIM以星'),
    @('港口範圍 (全球20大樞紐)', '起運港：TWKHH, TWKEL, TWTXG, CNSHA, CNNBO, CNYNT, CNTAO, HKHKG, SGSIN, JPTYO`n目的港：USLAX, USOAK, USLGB, DEHAM, NLRTM, BEANR, GBFXT, FRLEH, CAVAN, USNYC'),
    @('櫃型涵蓋', '20GP (普通小櫃), 40GP (普通大櫃), 40HC (超高櫃), 45HC (超長高櫃), 20RF/40RF (溫控冷凍櫃)'),
    @('實戰資料量', '總計 300 筆訂單記錄，包含 5 筆隱蔽重複提單、60+ 筆非標準日期、45 筆單位混入數值、25 筆負值與遺漏值')
)

$dy11 = 130
for ($di = 0; $di -lt $dbDims.Length; $di++) {
    $g11.DrawString($dbDims[$di][0], $fSmallB, (New-Object System.Drawing.SolidBrush($cNavy)), 40, $dy11)
    $g11.DrawString($dbDims[$di][1], $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), 45, $dy11 + 20)
    $dy11 += 65
}

$g11.FillRectangle((New-Object System.Drawing.SolidBrush($cWhite)), 560, 80, 515, 400)
$g11.DrawRectangle((New-Object System.Drawing.Pen($cEmerald, 2)), 560, 80, 515, 400)
$g11.DrawString('【學員實戰通關檢核標準 (Checklist)】', $fMediumB, (New-Object System.Drawing.SolidBrush($cEmerald)), 580, 95)

$checkList = @(
    @('Task 1. 建立複本保護', '工作表命名為 Practice_Cleaned，完整保留 RawData 工作表'),
    @('Task 2. 提單號修復', '清除前後空格、轉大寫，剔除 5 筆重複提單 (精確保留 295 筆)'),
    @('Task 3. 船名與港口規範化', '船名轉換為首字大寫，港口轉換為 5 碼大寫代碼'),
    @('Task 4. 複合櫃號拆解', '利用資料剖析將 Container Compound 拆分為櫃號與櫃型兩欄'),
    @('Task 5. 重量與運費除錯', '清除 KGS, KG, $, USD 文字，將小於 0 與 N/A 校正為 0'),
    @('Task 6. 異構日期序列化', '統一報關日與 ETD 為 yyyy-mm-dd 國際標準格式'),
    @('Task 7. 遺漏備註批次填補', '利用特殊目標將所有空白備註填補為 無特殊備註'),
    @('Task 8. 樞紐分析表驗證', '建立樞紐分析表，統計各航商在美西線/歐地線之總運費與總重')
)

$cy11 = 130
for ($ci = 0; $ci -lt $checkList.Length; $ci++) {
    $g11.DrawString($checkList[$ci][0] + '：', $fSmallB, (New-Object System.Drawing.SolidBrush($cEmerald)), 580, $cy11)
    $g11.DrawString($checkList[$ci][1], $fSmall, (New-Object System.Drawing.SolidBrush($cDarkSlate)), 600, $cy11 + 18)
    $cy11 += 42
}

Save-Image $bmp11 "fig11_practice_300_overview.png"

Write-Host "全部 11 張高解析度教學圖檔產製完畢！"
