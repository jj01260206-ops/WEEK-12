# generate_pptx.ps1
param()

$basePath = (Get-Location).Path
$pptxPath = [string](Join-Path $basePath "航運行政人員Excel基礎資料前處理教學.pptx")
$imgDir = Join-Path $basePath "images"

# 移除測試檔
Remove-Item -Force -ErrorAction SilentlyContinue (Join-Path $basePath "test_ppt.pptx")

Write-Host "啟動 PowerPoint 建立 16:9 專業簡報..."
$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = 1 # 在背景時建議設為可視或以最小化運行
$pres = $ppt.Presentations.Add([Microsoft.Office.Core.MsoTriState]::msoFalse)

# 設定 16:9 寬螢幕尺寸 (960 x 540 pt)
$pres.PageSetup.SlideWidth = 960
$pres.PageSetup.SlideHeight = 540

$msoFalse = [Microsoft.Office.Core.MsoTriState]::msoFalse
$msoTrue = [Microsoft.Office.Core.MsoTriState]::msoTrue
$ppLayoutBlank = 12

# 輔助顏色 (BGR 格式用於 COM: 0xBBGGRR)
$cRGBNavy = 0x40220F       # Navy #0f2240 -> BGR 0x40220f
$cRGBEmerald = 0x578B2E    # Emerald #059669 -> BGR 0x699605
$cRGBBlue = 0xC78402       # Blue #0284c7 -> BGR 0xc78402
$cRGBDarkSlate = 0x3B291E   # #1e293b
$cRGBWhite = 0xFFFFFF
$cRGBBorder = 0xF0E8E2
$cRGBCardBg = 0xFCFAF8

function Add-SlideHeader($slide, $category, $title) {
    # 頂部小標籤
    $catBox = $slide.Shapes.AddTextbox(1, 40, 20, 300, 24)
    $catBox.TextFrame.TextRange.Text = $category.ToUpper()
    $catBox.TextFrame.TextRange.Font.Name = "微軟正黑體"
    $catBox.TextFrame.TextRange.Font.Size = 10
    $catBox.TextFrame.TextRange.Font.Bold = $msoTrue
    $catBox.TextFrame.TextRange.Font.Color.RGB = 0xC78402 # 藍色
    
    # 大標題
    $titleBox = $slide.Shapes.AddTextbox(1, 40, 42, 800, 36)
    $titleBox.TextFrame.TextRange.Text = $title
    $titleBox.TextFrame.TextRange.Font.Name = "微軟正黑體"
    $titleBox.TextFrame.TextRange.Font.Size = 20
    $titleBox.TextFrame.TextRange.Font.Bold = $msoTrue
    $titleBox.TextFrame.TextRange.Font.Color.RGB = 0x2A170F # 深藍灰
    
    # 分隔線
    $line = $slide.Shapes.AddLine(40, 85, 920, 85)
    $line.Line.ForeColor.RGB = 0xE2E8F0
    $line.Line.Weight = 1.5
    
    # 底部頁尾
    $foot = $slide.Shapes.AddTextbox(1, 40, 510, 880, 20)
    $foot.TextFrame.TextRange.Text = "航運行政人員 MS Excel 基礎資料前處理操作手冊 | 基礎資料分析專題"
    $foot.TextFrame.TextRange.Font.Name = "微軟正黑體"
    $foot.TextFrame.TextRange.Font.Size = 9
    $foot.TextFrame.TextRange.Font.Color.RGB = 0x888888
}

function Add-CardBox($slide, $x, $y, $w, $h, $title, $body, $borderColorHex=0xC78402) {
    $rect = $slide.Shapes.AddShape(1, $x, $y, $w, $h) # 1 = msoShapeRectangle
    $rect.Fill.ForeColor.RGB = 0xFCFAF8
    $rect.Line.ForeColor.RGB = $borderColorHex
    $rect.Line.Weight = 1.5
    
    $tf = $rect.TextFrame
    $tf.MarginLeft = 14
    $tf.MarginTop = 12
    $tf.MarginRight = 14
    $tf.MarginBottom = 12
    
    $text = "【" + $title + "】`r`n" + $body
    $tf.TextRange.Text = $text
    $tf.TextRange.Font.Name = "微軟正黑體"
    $tf.TextRange.Font.Size = 11
    $tf.TextRange.Font.Color.RGB = 0x334155
    $tf.TextRange.ParagraphFormat.Alignment = 1 # 靠左
    
    # 針對第一行標題加粗
    $p1 = $tf.TextRange.Paragraphs(1)
    $p1.Font.Bold = $msoTrue
    $p1.Font.Size = 12
    $p1.Font.Color.RGB = $borderColorHex
}

function Add-SlideImage($slide, $x, $y, $w, $h, $imgName, $caption) {
    $imgPath = Join-Path $imgDir $imgName
    if (Test-Path $imgPath) {
        $pic = $slide.Shapes.AddPicture($imgPath, $msoFalse, $msoTrue, $x, $y, $w, $h)
        $pic.Line.ForeColor.RGB = 0xCBD5E1
        $pic.Line.Weight = 1
        
        $capBox = $slide.Shapes.AddTextbox(1, $x, $y + $h + 2, $w, 20)
        $capBox.TextFrame.TextRange.Text = $caption
        $capBox.TextFrame.TextRange.Font.Name = "微軟正黑體"
        $capBox.TextFrame.TextRange.Font.Size = 9
        $capBox.TextFrame.TextRange.Font.Bold = $msoTrue
        $capBox.TextFrame.TextRange.Font.Color.RGB = 0x64748B
        $capBox.TextFrame.TextRange.ParagraphFormat.Alignment = 2 # 置中
    }
}

# ==========================================
# Slide 1: 封面投影片
# ==========================================
Write-Host "建立投影片 1: 封面..."
$s1 = $pres.Slides.Add(1, $ppLayoutBlank)
# 背景深藍色漸層
$s1Bg = $s1.Background
$s1Bg.Fill.Solid()
$s1Bg.Fill.ForeColor.RGB = 0x2A170F # 深夜藍

$s1Badge = $s1.Shapes.AddTextbox(1, 100, 80, 760, 30)
$s1Badge.TextFrame.TextRange.Text = "MS EXCEL 365 / 2021 · 航運行政人員核心實務"
$s1Badge.TextFrame.TextRange.Font.Name = "微軟正黑體"
$s1Badge.TextFrame.TextRange.Font.Size = 12
$s1Badge.TextFrame.TextRange.Font.Bold = $msoTrue
$s1Badge.TextFrame.TextRange.Font.Color.RGB = 0x38BDF8
$s1Badge.TextFrame.TextRange.ParagraphFormat.Alignment = 2

$s1Title = $s1.Shapes.AddTextbox(1, 100, 120, 760, 110)
$s1Title.TextFrame.TextRange.Text = "航運行政人員 MS Excel`n基礎資料前處理操作手冊"
$s1Title.TextFrame.TextRange.Font.Name = "微軟正黑體"
$s1Title.TextFrame.TextRange.Font.Size = 34
$s1Title.TextFrame.TextRange.Font.Bold = $msoTrue
$s1Title.TextFrame.TextRange.Font.Color.RGB = 0xFFFFFF
$s1Title.TextFrame.TextRange.ParagraphFormat.Alignment = 2

$s1Sub = $s1.Shapes.AddTextbox(1, 100, 245, 760, 40)
$s1Sub.TextFrame.TextRange.Text = "—— 從髒資料到高價值航運決策分析的標準化作業指引"
$s1Sub.TextFrame.TextRange.Font.Name = "微軟正黑體"
$s1Sub.TextFrame.TextRange.Font.Size = 16
$s1Sub.TextFrame.TextRange.Font.Color.RGB = 0x34D399
$s1Sub.TextFrame.TextRange.ParagraphFormat.Alignment = 2

# 封面特色方塊
$s1Meta = $s1.Shapes.AddTextbox(1, 120, 320, 720, 120)
$metaText = "✦ 培訓受眾：航運物流、海運承攬、報關行行政人員與 Excel 初學者`r`n" +
            "✦ 核心重點：提單去重、港口文字修剪、櫃號剖析拆解、異構日期轉換、運費負值防呆`r`n" +
            "✦ 實戰題庫：內建 30 筆示範檔 + 300 筆多情境航運實戰題庫與解題全攻略`r`n" +
            "✦ 專案版本：v1.0.0 (2026 年 11 月正式發布)"
$s1Meta.TextFrame.TextRange.Text = $metaText
$s1Meta.TextFrame.TextRange.Font.Name = "微軟正黑體"
$s1Meta.TextFrame.TextRange.Font.Size = 12
$s1Meta.TextFrame.TextRange.Font.Color.RGB = 0xE2E8F0
$s1Meta.TextFrame.TextRange.ParagraphFormat.Alignment = 2

# ==========================================
# Slide 2: 目錄索引
# ==========================================
Write-Host "建立投影片 2: 目錄..."
$s2 = $pres.Slides.Add(2, $ppLayoutBlank)
Add-SlideHeader $s2 "Course Agenda" "課程章節目錄與學習地圖"
Add-CardBox $s2 40 105 270 180 "第 1 章 · 核心介面導覽" "• 認識 Excel 五大核心作業區`r`n• 快速存取/功能區/編輯列`r`n• 航運行政必背 10 大快捷鍵" 0xC78402
Add-CardBox $s2 345 105 270 180 "第 2 章 · 前處理關鍵常識" "• 航運髒資料成因與企業代價`r`n• 資料品質檢核六大維度`r`n• 前處理不可逆與備份鐵律" 0x578B2E
Add-CardBox $s2 650 105 270 180 "第 3 章 · 30 筆示範實戰" "• 30 筆原始髒資料全面診斷`r`n• TRIM/UPPER/PROPER 清理`r`n• 資料剖析拆解櫃號與尺寸`r`n• 刪除重複提單與日期轉換" 0x0284C7
Add-CardBox $s2 40 310 270 180 "第 4 章 · 300 筆題庫攻略" "• 全球 10 大航商與 20 大港口`r`n• 8 大實戰任務解題 SOP 詳解`r`n• 成果指標與樞紐交叉核算" 0x228B22
Add-CardBox $s2 345 310 270 180 "第 5 章 · 標準作業程序" "• 航運前處理八步通關檢核`r`n• 輸入端建立資料驗證防呆`r`n• 下拉清單與數值長度限制" 0xC78402
Add-CardBox $s2 650 310 270 180 "第 6 章 · 國際標準規範" "• ISO 6346 貨櫃編號規範`r`n• UN/LOCODE 國際港口碼`r`n• 教材電子檔下載指南" 0x578B2E

# ==========================================
# Slide 3: Excel 操作介面
# ==========================================
Write-Host "建立投影片 3: 介面導覽..."
$s3 = $pres.Slides.Add(3, $ppLayoutBlank)
Add-SlideHeader $s3 "Chapter 1: Interface" "Excel 操作介面五大核心作業區導覽"
Add-SlideImage $s3 40 100 480 370 "fig1_excel_interface.png" "【圖 1】Excel 操作介面導覽與資料前處理關鍵作業區"
Add-CardBox $s3 540 100 380 390 "航運行政必備五大核心作業區" "① 快速存取工具列：`r`n務必常駐【復原 Ctrl+Z】，在進行去重或取代時提供後悔藥。`r`n`r`n② 功能區 Ribbon：`r`n常用（字型/格式）、公式（文字與日期函數）與資料（剖析/去重/驗證）為前處理三大核心。`r`n`r`n③ 名稱方塊與編輯列：`r`n檢查儲存格底層真實資料（辨識是否為文字型數字或帶空格）。`r`n`r`n④ 試算表網格：`r`n嚴格遵循二維扁平化規範，首列為標題，嚴禁合併儲存格！`r`n`r`n⑤ 狀態列：`r`n選取數值即時顯示【計數、加總、平均】，快速初篩型態。" 0xC78402

# ==========================================
# Slide 4: 快捷鍵
# ==========================================
Write-Host "建立投影片 4: 快捷鍵..."
$s4 = $pres.Slides.Add(4, $ppLayoutBlank)
Add-SlideHeader $s4 "Chapter 1: Productivity" "航運行政人員必備 10 大黃金快捷鍵"
Add-CardBox $s4 40 100 420 380 "基礎導航與選取快捷鍵" "• Ctrl + A：全選工作表或連續資料區塊。`r`n`r`n• Ctrl + Shift + ↓：快速選定整欄 300 筆提單號或運費，無需辛苦滾動滑鼠。`r`n`r`n• Ctrl + G (或 F5)：開啟【到】視窗，點擊特殊即可一秒選取全表所有空格 (Blanks)。`r`n`r`n• Ctrl + 1：開啟【儲存格格式】，快速設定日期 yyyy-mm-dd 或數值千分位。`r`n`r`n• Ctrl + Z / Y：復原與重做，操作失誤時的救命稻草。" 0x578B2E
Add-CardBox $s4 490 100 430 380 "高階批次清洗快捷鍵" "• Ctrl + H：開啟【尋找與取代】，批次清除毛重中的 KGS 或運費 $。`r`n`r`n• Ctrl + Enter：神級組合鍵！選定數百個空格後，輸入文字按此鍵一秒全數填滿！`r`n`r`n• Ctrl + E (快速填入 Flash Fill)：AI 樣式辨識，從複合櫃號中瞬間萃取出 11 碼櫃號！`r`n`r`n• Ctrl + Alt + V：開啟選擇性貼上，運算完畢後選【值】固化公式，防止 #REF! 錯誤。`r`n`r`n• Alt + ↓：在儲存格開啟歷史下拉選單，避免重打港口代碼出錯。" 0xC78402

# ==========================================
# Slide 5: 髒資料成因與代價
# ==========================================
Write-Host "建立投影片 5: 髒資料常識..."
$s5 = $pres.Slides.Add(5, $ppLayoutBlank)
Add-SlideHeader $s5 "Chapter 2: Concepts" "航運「髒資料 (Dirty Data)」成因與企業代價"
Add-CardBox $s5 40 100 420 380 "航運髒資料三大成因" "1. 跨系統與 EDI 介接斷層：`r`n船公司、港口、報關行與內部 ERP 格式不一，常夾帶不可見定位字元、換行符或文字型數字。`r`n`r`n2. 人工重複登打慣性：`r`n為求快速使用簡寫（如把 TWKHH 打成 khh）、誤敲前後空白、將櫃號與尺寸混打於同格。`r`n`r`n3. 業務變更引發冗餘：`r`n換單（Switch B/L）、併櫃或取消訂艙，未被即時剔除之重複提單。" 0x0284C7
Add-CardBox $s5 490 100 430 380 "忽視前處理的企業致命代價" "1. 重複請款與虛增營收：`r`n重複提單導致運費加總重複計算 2 倍，造成客戶投訴與帳務混亂。`r`n`r`n2. VLOOKUP 查無資料：`r`n隱形空白導致報關系統查驗失敗，產生 #N/A 錯誤延誤放行。`r`n`r`n3. 船舶配載重心失衡：`r`n毛重帶 KGS 導致加總漏計數百噸，引發海上航行安全事故。`r`n`r`n4. 留滯天數 (Demurrage) 爭議：`r`n文字日期無法相減，逾期費漏算導致數十萬美元損失！" 0x228B22

# ==========================================
# Slide 6: 資料前處理流程
# ==========================================
Write-Host "建立投影片 6: 前處理流程..."
$s6 = $pres.Slides.Add(6, $ppLayoutBlank)
Add-SlideHeader $s6 "Chapter 2: Workflow Pipeline" "航運事務資料前處理標準化流程"
Add-SlideImage $s6 40 100 880 370 "fig2_pipeline_workflow.png" "【圖 2】航運事務資料前處理標準化流程（5 大核心維度 Pipeline）"

# ==========================================
# Slide 7: 備份鐵律
# ==========================================
Write-Host "建立投影片 7: 備份鐵律..."
$s7 = $pres.Slides.Add(7, $ppLayoutBlank)
Add-SlideHeader $s7 "Chapter 2: Security" "前處理第一鐵律：不可逆操作與原始備份原則"
Add-CardBox $s7 40 100 880 120 "⚠️ 航運資料前處理第一鐵律：絕對禁止直接修改原始 RawData" "在 Excel 中執行【刪除重複項】、【資料剖析】或【尋找與取代】均屬於不可逆操作。一旦存檔退出，歷史紀錄將永遠消失！務必落實副本備份制度！" 0x0284C7
Add-CardBox $s7 40 240 270 230 "步驟 1：建立複本" "開檔第一步：`r`n右鍵點擊工作表標籤 -> 選擇【移動或複製】 -> 務必勾選【建立複本】。" 0x578B2E
Add-CardBox $s7 345 240 270 230 "步驟 2：規範命名" "將新工作表命名為：`r`nCleanData_清洗完成。`r`n所有前處理與分析操作均在新表執行。" 0xC78402
Add-CardBox $s7 650 240 270 230 "步驟 3：稽核留痕" "原始 RawData 工作表：`r`n鎖定或設為唯讀保護，作為隨時稽核查驗與重構的基準軌跡 (Audit Trail)。" 0x228B22

# ==========================================
# Slide 8: 30筆原始資料診斷
# ==========================================
Write-Host "建立投影片 8: 30筆診斷..."
$s8 = $pres.Slides.Add(8, $ppLayoutBlank)
Add-SlideHeader $s8 "Chapter 3: 30 Records Demo" "30 筆航運示範資料：原始髒資料全面診斷"
Add-SlideImage $s8 40 100 480 370 "fig3_raw_data_30.png" "【圖 3】30筆航運示範資料原始髒資料檢視（標註 6 大典型資料缺陷）"
Add-CardBox $s8 540 100 380 390 "30 筆示範資料 6 大典型缺陷清單" "① 提單號 (B/L No.)：`r`n前後含半形空格（' WHL1098230 '）、小寫字、第 1/2/30 筆完全重複。`r`n`r`n② 港口代碼 (POL/POD)：`r`n大小寫混亂（'twkhh' 與 'TWKHH'）且帶多餘空格。`r`n`r`n③ 船名航次：`r`n英文全小寫（'ever given / 042w'），外觀不專業。`r`n`r`n④ 櫃號與尺寸未分割：`r`n'EMCU1234567-40HC' 混在同一欄位。`r`n`r`n⑤ 毛重雜質與異常：`r`n帶 'KGS' 與 'kg'，出現 'N/A' 與負值 '-500.00'。`r`n`r`n⑥ 異構日期與負運費：`r`n點號/斜線/純數字混雜；運費出現 '$-150.00'。" 0x0284C7

# ==========================================
# Slide 9: TRIM & UPPER
# ==========================================
Write-Host "建立投影片 9: TRIM 與 UPPER..."
$s9 = $pres.Slides.Add(9, $ppLayoutBlank)
Add-SlideHeader $s9 "Chapter 3: Step 1" "文字清理實戰：TRIM、UPPER、PROPER 函數"
Add-SlideImage $s9 40 100 480 370 "fig4_trim_upper_clean.png" "【圖 4】文字清理實戰：清除空格並統一大小寫"
Add-CardBox $s9 540 100 380 390 "核心函數語法與實戰應用" "1. 清除提單號前後空白轉大寫：`r`n=TRIM(UPPER(B2))`r`n徹底消除提單前後 2 個空白，確保資料庫主鍵檢索 100% 精確。`r`n`r`n2. 港口代碼轉國際 5 碼大寫：`r`n=UPPER(TRIM(D2))`r`n消除大小寫差異，符合 UN/LOCODE 規範。`r`n`r`n3. 船名航次轉英文字首大寫：`r`n=PROPER(TRIM(C2))`r`n將 'ever given' 轉換為提單標準抬頭 'Ever Given'。`r`n`r`n⭐ 貼上為值重要步驟：`r`n全選新欄位按 Ctrl+C，在原格右鍵選擇【貼上為值 (123 圖示)】，固化為純文字，再刪除暫存輔助欄。" 0x578B2E

# ==========================================
# Slide 10: 資料剖析
# ==========================================
Write-Host "建立投影片 10: 資料剖析..."
$s10 = $pres.Slides.Add(10, $ppLayoutBlank)
Add-SlideHeader $s10 "Chapter 3: Step 2" "結構重組實戰：資料剖析 (Text to Columns) 拆解櫃號"
Add-SlideImage $s10 40 100 480 370 "fig6_text_to_columns.png" "【圖 6】資料剖析將複合櫃號拆分為標準櫃號與櫃型"
Add-CardBox $s10 540 100 380 390 "資料剖析 4 步驟操作精要" "步驟 1：插入空欄保護資料`r`n在【CNTR_Info】右側先插入 1 欄空白欄，防止剖析後覆蓋毛重資料。`r`n`r`n步驟 2：選取欄位啟動精靈`r`n選取整欄資料 -> 點擊功能區【資料】頁籤 ->【資料剖析】。`r`n`r`n步驟 3：設定分隔符號`r`n第一步選【分隔符號】；第二步勾選【其他】並輸入連字號減號【 - 】。`r`n`r`n步驟 4：指定目標儲存格`r`n點擊完成！整欄 30 筆複合資訊瞬間拆解為標準 11 碼櫃號與 4 碼 ISO 櫃型（40HC/20GP）。`r`n`r`n💡 替代方案：輸入第一個範例後按 Ctrl+E (快速填入)！" 0xC78402

# ==========================================
# Slide 11: 刪除重複項
# ==========================================
Write-Host "建立投影片 11: 刪除重複項..."
$s11 = $pres.Slides.Add(11, $ppLayoutBlank)
Add-SlideHeader $s11 "Chapter 3: Step 3" "剔除重複提單：刪除重複項 (Remove Duplicates)"
Add-SlideImage $s11 40 100 480 370 "fig7_remove_duplicates.png" "【圖 7】使用「刪除重複項」確保每筆提單唯一無二"
Add-CardBox $s11 540 100 380 390 "去重複操作關鍵與業務主鍵技巧" "示範檔中第 1 筆、第 2 筆與第 30 筆提單號皆為 WHL1098230。`r`n`r`n【操作步驟】：`r`n1. 選取完成文字標準化後的整份表格（A1:L31）。`r`n2. 點擊功能區【資料】頁籤 ->【刪除重複項】。`r`n`r`n【關鍵避坑秘訣】：`r`n對話框預設勾選全欄位，務必先點擊【取消全選】，然後僅單獨勾選【提單號碼 (B/L No.)】！`r`n`r`n【為什麼不能全選？】：`r`n若全選所有欄位，只要第 2 筆的備註稍有不同，Excel 就會判定為不同資料而無法剔除！唯有勾選業務主鍵才能精準捕捉重複建檔。`r`n`r`n執行結果：成功移除 2 筆重複，保留 28 筆唯一有效提單！" 0x0284C7

# ==========================================
# Slide 12: 日期標準化
# ==========================================
Write-Host "建立投影片 12: 日期轉換..."
$s12 = $pres.Slides.Add(12, $ppLayoutBlank)
Add-SlideHeader $s12 "Chapter 3: Step 4" "異構日期前處理：SUBSTITUTE 與 DATEVALUE 轉換"
Add-SlideImage $s12 40 100 480 370 "fig5_datevalue_text.png" "【圖 5】異構日期統一轉為標準 ISO 日期"
Add-CardBox $s12 540 100 380 390 '異構日期萬能解題公式' ('1. 帶小數點日期（2026.11.05）：' + "`r`n" + '=DATEVALUE(SUBSTITUTE(H2, ".", "/"))' + "`r`n" + '先將點號替換為斜線，轉為真實日期序列，格式設為 yyyy-mm-dd。' + "`r`n`r`n" + '2. 純 8 碼數字日期（20261107）：' + "`r`n" + '=DATE(LEFT(H5,4), MID(H5,5,2), RIGHT(H5,2))' + "`r`n`r`n" + '3. 批次精靈轉換法：' + "`r`n" + '選取整欄 -> 資料剖析 -> 第 3 步選【日期(YMD)】直接整欄轉換。' + "`r`n`r`n" + '🚀 航運效益：' + "`r`n" + '日期標準化後，即可直接計算【航程天數 = ETA - ETD】或【留滯天數 (Demurrage)】，有效預防逾期爭議！') 0x578B2E

# ==========================================
# Slide 13: 數值清洗與防錯
# ==========================================
Write-Host "建立投影片 13: 數值防錯..."
$s13 = $pres.Slides.Add(13, $ppLayoutBlank)
Add-SlideHeader $s13 "Chapter 3: Step 5" "數值清洗與防錯：VALUE、SUBSTITUTE 與 IF 排除異常"
Add-SlideImage $s13 40 100 480 370 "fig9_value_iferror_freight.png" "【圖 9】數值清洗與防錯排除負值與文字型運費"
Add-CardBox $s13 540 100 380 390 '數值前處理萬用公式結構' ('1. 剔除毛重單位文字（KGS/kg）轉真數值：' + "`r`n" + '=VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(UPPER(G2), "KGS", ""), "KG", "")))' + "`r`n`r`n" + '2. 清除運費貨幣符號與千分位逗號：' + "`r`n" + '=VALUE(SUBSTITUTE(SUBSTITUTE(J2, "$", ""), ",", ""))' + "`r`n" + '轉為純數值後設定貨幣格式 $#,##0.00。' + "`r`n`r`n" + '3. 異常負值與錯誤防呆判定：' + "`r`n" + '=IFERROR(IF(VALUE(J2) -lt 0, 0, VALUE(J2)), 0)' + "`r`n" + '物理異常負重量或負運費歸零並標註待查，避免配載重心失衡與加總報錯。') 0x0284C7

# ==========================================
# Slide 14: 空值填補
# ==========================================
Write-Host "建立投影片 14: 空值填補..."
$s14 = $pres.Slides.Add(14, $ppLayoutBlank)
Add-SlideHeader $s14 "Chapter 3: Step 6" "空值批次填補：特殊目標 (Go To Special) 一秒補齊"
Add-SlideImage $s14 40 100 480 370 "fig8_goto_special_blanks.png" "【圖 8】使用「特殊目標：空格」+ Ctrl+Enter 填補空格"
Add-CardBox $s14 540 100 380 390 "航運行政三步神技實戰" "第一步：選取整欄備註範圍`r`n框選【Remarks 備註】整欄資料（L2:L29）。`r`n`r`n第二步：快捷鍵呼叫特殊目標`r`n按下鍵盤 Ctrl + G（或 F5）開啟【到】視窗 -> 點擊左下角【特殊】 -> 勾選【空格】 -> 按確定。此時全表所有空白儲存格同時被高亮選中！`r`n`r`n第三步：輸入預設值並按 Ctrl + Enter`r`n雙手離開滑鼠，直接輸入預設文字『無特殊備註』，接著按下神級組合鍵 Ctrl + Enter！`r`n`r`n成果效益：整欄數百個空格瞬間全數自動填滿，徹底消除報表中的 (空白) 分類！" 0x578B2E

# ==========================================
# Slide 15: 30筆成果對照
# ==========================================
Write-Host "建立投影片 15: 30筆成果..."
$s15 = $pres.Slides.Add(15, $ppLayoutBlank)
Add-SlideHeader $s15 "Chapter 3: Results" "30 筆示範資料清理前後成果對照"
Add-SlideImage $s15 40 100 480 370 "fig10_cleaned_data_30.png" "【圖 10】前處理完成：30 筆示範資料標準化全貌"
Add-CardBox $s15 540 100 380 390 "前處理完成指標稽核成果" "✓ 總筆數核對：`r`n原始 30 筆 -> 剔除 2 筆重複 -> 標準 28 筆有效訂單。`r`n`r`n✓ 欄位原子性：`r`n櫃號與櫃型成功分割，可直接依 20GP/40HC 統計櫃量。`r`n`r`n✓ 總運費營收加總：`r`n=SUM(K2:K29) 正常運算，產出總收入 $59,120.00。`r`n`r`n✓ 總裝載毛重加總：`r`n=SUM(H2:H29) 正常運算，產出總裝載毛重 529,820.50 kg。`r`n`r`n✓ 航程天數運算：`r`n=J2-I2 完全支持日期減法，無任何 #VALUE! 錯誤。" 0x578B2E

# ==========================================
# Slide 16: 300筆題庫架構
# ==========================================
Write-Host "建立投影片 16: 300筆題庫..."
$s16 = $pres.Slides.Add(16, $ppLayoutBlank)
Add-SlideHeader $s16 "Chapter 4: 300 Cases Practice" "300 筆多情境航運實戰題庫架構"
Add-SlideImage $s16 40 100 480 370 "fig11_practice_300_overview.png" "【圖 11】300筆實戰練習題架構：全球 10 大航商與多情境挑戰"
Add-CardBox $s16 540 100 380 390 "300 筆多情境實戰資料庫維度" "1. 全球 10 大貨櫃航商：`r`nEMC 長榮、WHL 萬海、ONE 海洋網聯、MSK 馬士基、CMA 達飛、HLC 赫伯羅特、YML 陽明、OOCL、HMM、ZIM。`r`n`r`n2. 全球 20 大樞紐港口：`r`n亞洲 10 大起運港（TWKHH, CNSHA, SGSIN...）與歐美 10 大目的港（USLAX, DEHAM, NLRTM, USNYC...）。`r`n`r`n3. 6 種主要櫃型尺寸：`r`n20GP, 40GP, 40HC, 45HC, 20RF/40RF 冷凍櫃。`r`n`r`n4. 髒資料分佈：`r`n包含 5 筆隱蔽重複提單、65 筆異構日期、48 筆帶單位毛重與 30 筆空白備註。" 0xC78402

# ==========================================
# Slide 17: 300筆解題SOP
# ==========================================
Write-Host "建立投影片 17: 300筆解題SOP..."
$s17 = $pres.Slides.Add(17, $ppLayoutBlank)
Add-SlideHeader $s17 "Chapter 4: Solution Guide" "300 筆實戰任務解題 SOP 步驟詳解"
Add-CardBox $s17 40 100 420 380 "Task 1 ~ 4 前半段任務" "• Task 1 建立工作表備份：`r`n右鍵工作表標籤 -> 建立複本命名為 Practice_Cleaned。`r`n`r`n• Task 2 提單號字串修復：`r`n使用 =TRIM(UPPER(Booking_BL)) 清除空格並轉全大寫。`r`n`r`n• Task 3 船名航次與港口規範：`r`n船名使用 =PROPER(TRIM())，港口使用 =UPPER(TRIM())。`r`n`r`n• Task 4 貨櫃複合資訊拆分：`r`n使用資料剖析（分隔符號 - 與 /）拆分為櫃號與櫃型。" 0x578B2E
Add-CardBox $s17 490 100 430 380 "Task 5 ~ 8 後半段任務" "• Task 5 剔除重複提單建檔：`r`n資料 -> 刪除重複項 -> 僅勾選 Booking_BL，剔除 5 筆重複訂單，保留 295 筆！`r`n`r`n• Task 6 毛重雜質與負值排除：`r`n=IFERROR(IF(VALUE(SUBSTITUTE(...))<0, 0, val), 0)。`r`n`r`n• Task 7 異構日期格式統一：`r`n資料剖析或 =DATEVALUE 統一為 yyyy-mm-dd 標準日期序列。`r`n`r`n• Task 8 空白貨態與備註填補：`r`nCtrl+G 特殊目標空格，批次填補 Pending 與 無特殊備註。" 0xC78402

# ==========================================
# Slide 18: 成果核算
# ==========================================
Write-Host "建立投影片 18: 成果核算..."
$s18 = $pres.Slides.Add(18, $ppLayoutBlank)
Add-SlideHeader $s18 "Chapter 4: Verification" "實戰成果查核指標與樞紐分析交叉核算"
Add-CardBox $s18 40 100 270 380 "指標 1：總記錄數核算" "樞紐分析表列標籤放【Carrier】，值放【Count of Booking_BL】：`r`n`r`n標準答案：`r`n全表總計必須精確等於 295 筆！`r`n（原始 300 筆減去 5 筆重複提單）。" 0xC78402
Add-CardBox $s18 345 100 270 380 "指標 2：總運費營收核算" "值放【Sum of Freight_USD】：`r`n`r`n標準答案：`r`n剔除貨幣符號後，全表總運費收入加總正常落在約 $600,000 區間，無任何 #VALUE! 錯誤。" 0x578B2E
Add-CardBox $s18 650 100 270 380 "指標 3：單櫃平均載重" "值放【Average of Weight_kg】：`r`n`r`n標準答案：`r`n各航商平均單櫃載重介於 16,000 至 20,000 kg，所有負值異常已排除，符合物理常理。" 0x0284C7

# ==========================================
# Slide 19: SOP 與最佳實踐
# ==========================================
Write-Host "建立投影片 19: SOP 與資料驗證..."
$s19 = $pres.Slides.Add(19, $ppLayoutBlank)
Add-SlideHeader $s19 "Chapter 5: Best Practices" "航運行政資料規範化標準作業程序 (SOP)"
Add-CardBox $s19 40 100 420 380 "航運前處理八步通關 SOP" "□ Step 1【備份防護】：開檔立即另存副本加註日期版號。`r`n□ Step 2【結構審視】：取消合併儲存格，確立單一標題列。`r`n□ Step 3【隱形除錯】：對所有文字代碼執行 =TRIM()。`r`n□ Step 4【大小寫統一】：代碼 =UPPER()，船名 =PROPER()。`r`n□ Step 5【單一原子性】：使用資料剖析拆解複合資訊。`r`n□ Step 6【唯一性去重】：依據提單號業務主鍵去重。`r`n□ Step 7【型態正規化】：數值去單位，日期設 yyyy-mm-dd。`r`n□ Step 8【空值與防呆】：特殊目標補齊預設值。" 0x578B2E
Add-CardBox $s19 490 100 430 380 "輸入端防呆防線：資料驗證 (Data Validation)" "最佳的前處理，就是在輸入源頭阻止髒資料產生！`r`n`r`n1. 港口代碼清單限制：`r`n選取 POL 欄 ->【資料驗證】-> 允許【清單】-> 輸入『TWKHH, TWKEL, TWTXG, CNSHA』，僅能由下拉選單挑選！`r`n`r`n2. 數值防呆限制：`r`n毛重與運費設定允許【小數】，條件設定【大於或等於 0】，徹底封殺負值輸入。`r`n`r`n3. 提單號長度防呆：`r`n設定允許【文字長度】介於 10 到 15 碼，防止漏打字元。" 0xC78402

# ==========================================
# Slide 20: 參考文獻
# ==========================================
Write-Host "建立投影片 20: 參考文獻..."
$s20 = $pres.Slides.Add(20, $ppLayoutBlank)
Add-SlideHeader $s20 "Chapter 6: References" "參考文獻與國際標準規範"
Add-CardBox $s20 40 100 880 380 "權威參考文獻與引註清單" "1. ISO 6346:2022 - Freight containers — Coding, identification and marking. Geneva: International Organization for Standardization.（國際貨櫃編號與尺寸代碼規範）`r`n`r`n2. UN/LOCODE (2024) - United Nations Code for Trade and Transport Locations. Geneva: UNECE.（聯合國國際港口及地點 5 碼標準清單）`r`n`r`n3. Microsoft Excel Official Documentation (2024) - Functions: TRIM, UPPER, PROPER, SUBSTITUTE, DATEVALUE, TEXT, VALUE. Redmond: Microsoft Support.（微軟官方函數手冊）`r`n`r`n4. FIATA Digital Standards (2022) - FIATA Model Rules for Freight Forwarding Services and Digital Document Standards. Zurich: FIATA.（國際貨代協會聯合會數位標準）`r`n`r`n5. 交通部航港局 (2024) - 航港單一窗口服務平臺 (MTNet) 海運進出口報關與貨櫃動態標準資料交換規範手冊. 台北: 交通部.`r`n`r`n6. DAMA-DMBOK (2017) - Data Management Body of Knowledge (2nd Edition). Technics Publications.（資料品質六大核心維度理論架構）" 0x578B2E

# ==========================================
# Slide 21: 資源下載專區
# ==========================================
Write-Host "建立投影片 21: 資源下載..."
$s21 = $pres.Slides.Add(21, $ppLayoutBlank)
Add-SlideHeader $s21 "Resources & Download" "本專案完整教材電子檔一鍵下載區"
Add-CardBox $s21 40 100 420 380 "教學文件與簡報投影片" "• 完整教學手冊 Word 檔 (.docx)：`r`n檔案名稱：航運行政人員Excel基礎資料前處理操作手冊.docx`r`n特色：符合封面、目錄、圖表目錄、頁首頁尾與高解析截圖。`r`n`r`n• 本簡報 PowerPoint 電子檔 (.pptx)：`r`n檔案名稱：航運行政人員Excel基礎資料前處理教學.pptx`r`n特色：16:9 寬螢幕排版，涵蓋全套 21 張專業投影片。`r`n`r`n• 互動式網頁簡報 (HTML/JS)：`r`n檔案名稱：index.html (支援離線播放與全螢幕)" 0x0284C7
Add-CardBox $s21 490 100 430 380 "杜撰實戰練習工作表 (Excel)" "• 30 筆示範檔 (.xlsx)：`r`n檔案名稱：航運事務資料前處理示範檔_30筆.xlsx`r`n特色：內建原始髒資料 (RawData)、逐步清理公式比對與標準清洗表。`r`n`r`n• 300 筆多情境練習檔 (.xlsx)：`r`n檔案名稱：航運案例情境實戰練習檔_300筆.xlsx`r`n特色：全球 10 大航商、20 大港口、6 大櫃型與 8 大任務 SOP 參考解答。`r`n`r`n• 雲端即時查驗：`r`n亦可於發布之 GitHub Pages 網站隨時線上查閱！" 0x578B2E

Write-Host "儲存 PowerPoint 簡報: $pptxPath"
$pres.SaveAs($pptxPath)
$pres.Close()
$ppt.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null

Write-Host "PowerPoint PPTX 簡報檔產製完成！路徑: $pptxPath"
