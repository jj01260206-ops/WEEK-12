# generate_datasets.ps1
param()

$basePath = (Get-Location).Path
$file30Path = Join-Path $basePath "航運事務資料前處理示範檔_30筆.xlsx"
$file300Path = Join-Path $basePath "航運案例情境實戰練習檔_300筆.xlsx"

Write-Host "啟動 Excel 產生資料檔..."
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

# ==========================================
# 1. 建立 30 筆示範檔
# ==========================================
$wb30 = $excel.Workbooks.Add()

# 工作表 1: 原始資料 (含髒資料)
$wsRaw = $wb30.Sheets.Item(1)
$wsRaw.Name = "原始資料_RawData"

$headersRaw = @(
    "項次 (No.)", "提單號碼 (B/L No.)", "船名航次 (Vessel/Voyage)", "裝貨港 (POL)", 
    "卸貨港 (POD)", "櫃號與尺寸 (CNTR_Info)", "貨物毛重 (Weight)", 
    "報關日期 (Customs_Date)", "預計開航日 (ETD)", "海運費 (Freight_USD)", 
    "放行狀態 (Status)", "備註 (Remarks)"
)

for ($col = 0; $col -lt $headersRaw.Length; $col++) {
    $wsRaw.Cells.Item(1, $col + 1) = $headersRaw[$col]
}

# 30筆真實感髒資料
$data30 = @(
    @(1, " WHL1098230 ", "ever given / 042w", " twkhh ", "USLAX", "EMCU1234567-40HC", " 18,500.50 KGS ", "2026.11.05", "2026/11/08", "$1,850.00", " released ", "一般品"),
    @(2, "whl1098230", "EVER GIVEN / 042W  ", "TWKHH", " uslaw ", "EMCU1234567-40HC", "18500.5", "2026/11/05", "2026-11-08", "1850", "RELEASED", "重複提單"),
    @(3, "EMCU9823101", "wan hai 315 / 102e", "twkel", "JPTYO  ", "WHLU7654321 - 20GP", "22,400 KGS", "2026/11/06", " 2026-11-09 ", "USD 950", "hold", "海關查驗"),
    @(4, "  OOCL998812", "oocl rotterdam / 015e", "CNYNT", "deham", "OOLU5544332-40GP", "15320.00kg", "06-11-2026", "2026/11/10", "2,400.00", "Hold", " "),
    @(5, "YMUL7766551", "YM WELLHEAD / 088W", "TWKHH", "NLRTM", "YMLU8899001-40HC", " 26,100 ", "20261107", "2026/11/11", "$ 2,800.00", "released", "危險品DG"),
    @(6, "ONEA4433221", "one apus / 021e", " twtxg ", "USOAK", "TGHU9876543-40GP", "N/A", "2026/11/07", "2026/11/12", "$1,920.00", "pending", "補重單"),
    @(7, "MSKU1122334", "maersk mckinney / 101w", "CNSHA", "gbfxt", "MSKU3322114-40HC", "21500", "2026.11.08", "2026/11/13", "3100", "RELEASED", "特急件"),
    @(8, "CMAU5566778", "cma cgm marco polo / 055e", "TWKHH", "FRLEH", "CMAU8877665-20GP", " 11,200.00 KGS", "2026/11/08", "2026/11/14", "1,450", "Released", ""),
    @(9, "HLCU3344556", "hamburg express / 033w", " twkel ", "BEANR", "HLXU4455667-40HC", "-500.00", "2026/11/09", "2026/11/15", "2,650.00", "hold", "重量異常負值"),
    @(10, "ZIMU9988776", "zim rotterdam / 012e", "HKHKG", "CAVAN", "ZIMU1298345-40GP", " 19,800 ", "2026.11.09", "2026/11/16", "$ -150.00", "released", "運費負值異常"),
    @(11, "HMMU2233445", "hmm algeciras / 004w", "CNTAO", "DEHAM", "HMMU6677889-40HC", "24,300 KGS", "2026/11/10", "2026/11/17", "2,900.00", "pending", "文件缺漏"),
    @(12, "  WHL1098231", "wan hai 286 / 088s", "TWKHH", "sgsin", "WHLU1122338-20GP", "14,000", "2026/11/10", "2026/11/18", "650", "released", "櫃況良好"),
    @(13, "EMCU9823102", "ever golden / 033e", "cnynt", "USLAX", "EMCU9988771-40HC", "17,600.00 KGS", "20261111", "2026/11/19", "1,850.00", "RELEASED", ""),
    @(14, "OOCL998813  ", "oocl tokyo / 067w", "TWKEL", "GBFXT", "OOLU6677881-40GP", " 23,100 ", "11-11-2026", "2026/11/20", "3,200", "hold", "查扣中"),
    @(15, "ymul7766552", "ym unicorn / 025e", " twtxg ", "JPOSA", "YMLU2233445-20GP", "9,800 KGS", "2026.11.12", "2026/11/21", "800.00", "Released", ""),
    @(16, "ONEA4433222", "one harmony / 018w", "CNSHA", "USSEA", "ONEU5544339-40HC", "20,500", "2026/11/12", "2026/11/22", "2,100.00", "released", "提單電放"),
    @(17, "MSKU1122335", "madrid maersk / 041e", "TWKHH", "NLRTM", "MSKU9911223-40HC", " 25,400.00 KGS ", "2026/11/13", "2026/11/23", "2,850", "RELEASED", ""),
    @(18, "cmau5566779", "cma cgm antoine / 092w", "CNNBO", "FRLEH", "CMAU2233441-40GP", "16,700", "2026.11.13", "2026/11/24", "2,400.00", "pending", "待付款"),
    @(19, "HLCU3344557", "berlin express / 009e", "TWKEL", "DEHAM", "HLXU7788992-40HC", "22,900 KGS", "2026/11/14", "2026/11/25", "2,950.00", "released", ""),
    @(20, "ZIMU9988777", "zim kingston / 034w", "TWTXG", "USNYC", "ZIMU4433228-40HC", " 19,400 ", "20261114", "2026/11/26", "$3,400.00", "hold", "海關未放"),
    @(21, "WHL1098232", "wan hai 171 / 055n", "TWKHH", "MYPKG", "WHLU8877662-20GP", "12,300.00 KGS", "2026/11/15", "2026/11/27", "720", "released", ""),
    @(22, "  EMCU9823103", "ever laurel / 011w", "twkel", "USLAX", "EMCU5566773-40HC", "18,200", "2026.11.15", "2026/11/28", "1,850.00", "RELEASED", "特約客戶"),
    @(23, "OOCL998814", "oocl genoa / 008e", "cnynt", "BEANR", "OOLU1199884-40GP", " 21,800 KGS ", "15-11-2026", "2026/11/29", "2,550", "released", ""),
    @(24, "YMUL7766553", "ym witness / 031w", "TWKHH", "USOAK", "YMLU3344556-40HC", "25,000", "2026/11/16", "2026/11/30", "2,050.00", "pending", "產證審查中"),
    @(25, "onea4433223", "one integrity / 003e", "CNSHA", "DEHAM", "ONEU6677885-40HC", " 22,100.00 KGS", "2026.11.16", "2026/12/01", "3,000.00", "RELEASED", ""),
    @(26, "MSKU1122336", "munich maersk / 022w", "twtxg", "GBFXT", "MSKU4455662-40GP", "17,900", "2026/11/17", "2026/12/02", "3,150", "hold", "查封條"),
    @(27, "CMAU5566780", "cma cgm jean gabriel / 014e", "TWKHH", "CAVAN", "CMAU9911334-40HC", "20,800 KGS", "20261117", "2026/12/03", "2,250.00", "released", ""),
    @(28, "hlcu3344558", "bremen express / 077w", "TWKEL", "NLRTM", "HLXU1122998-40HC", "23,600", "2026/11/18", "2026/12/04", "2,800", "released", ""),
    @(29, "ZIMU9988778", "zim antwerp / 006e", "HKHKG", "USLAX", "ZIMU8899112-40GP", "18,900.00 KGS", "2026.11.18", "2026/12/05", "1,900.00", "pending", "船期延遲"),
    @(30, "whl1098230", "EVER GIVEN / 042W  ", "TWKHH", " uslaw ", "EMCU1234567-40HC", "18500.5", "2026/11/05", "2026-11-08", "1850", "RELEASED", "重複提單完全複製")
)

for ($r = 0; $r -lt $data30.Length; $r++) {
    $row = $r + 2
    for ($c = 0; $c -lt $data30[$r].Length; $c++) {
        $wsRaw.Cells.Item($row, $c + 1) = $data30[$r][$c]
    }
}

# 美化原始資料表頭
$headRange = $wsRaw.Range("A1:L1")
$headRange.Font.Bold = $true
$headRange.Font.Color = 0xFFFFFF
$headRange.Interior.Color = 0x804000 # 海軍深藍
$headRange.HorizontalAlignment = -4108 # 置中
$wsRaw.UsedRange.Borders.LineStyle = 1
$wsRaw.Columns.AutoFit()

# 工作表 2: 清洗後標準資料
$wsClean = $wb30.Sheets.Add([System.Type]::Missing, $wsRaw)
$wsClean.Name = "清洗完成_CleanData"

$headersClean = @(
    "項次 (No.)", "提單號碼 (B/L No.)", "船名航次 (Vessel/Voyage)", "裝貨港 (POL)", 
    "卸貨港 (POD)", "櫃號 (Container No.)", "櫃型 (Type)", "貨物毛重 (kg)", 
    "報關日期 (Customs Date)", "預計開航日 (ETD)", "海運費 (USD)", 
    "放行狀態 (Status)", "備註 (Remarks)"
)

for ($col = 0; $col -lt $headersClean.Length; $col++) {
    $wsClean.Cells.Item(1, $col + 1) = $headersClean[$col]
}

# 28筆非重複且清洗乾淨的標準資料 (已除錯、補值、轉格式)
$cleanData30 = @(
    @(1, "WHL1098230", "Ever Given / 042W", "TWKHH", "USLAX", "EMCU1234567", "40HC", 18500.50, "2026-11-05", "2026-11-08", 1850.00, "Released", "一般品"),
    @(2, "EMCU9823101", "Wan Hai 315 / 102E", "TWKEL", "JPTYO", "WHLU7654321", "20GP", 22400.00, "2026-11-06", "2026-11-09", 950.00, "Hold", "海關查驗"),
    @(3, "OOCL998812", "Oocl Rotterdam / 015E", "CNYNT", "DEHAM", "OOLU5544332", "40GP", 15320.00, "2026-11-06", "2026-11-10", 2400.00, "Hold", "無"),
    @(4, "YMUL7766551", "Ym Wellhead / 088W", "TWKHH", "NLRTM", "YMLU8899001", "40HC", 26100.00, "2026-11-07", "2026-11-11", 2800.00, "Released", "危險品DG"),
    @(5, "ONEA4433221", "One Apus / 021E", "TWTXG", "USOAK", "TGHU9876543", "40GP", 0.00, "2026-11-07", "2026-11-12", 1920.00, "Pending", "補重單 (待補公證重)"),
    @(6, "MSKU1122334", "Maersk Mckinney / 101W", "CNSHA", "GBFXT", "MSKU3322114", "40HC", 21500.00, "2026-11-08", "2026-11-13", 3100.00, "Released", "特急件"),
    @(7, "CMAU5566778", "Cma Cgm Marco Polo / 055E", "TWKHH", "FRLEH", "CMAU8877665", "20GP", 11200.00, "2026-11-08", "2026-11-14", 1450.00, "Released", "無"),
    @(8, "HLCU3344556", "Hamburg Express / 033W", "TWKEL", "BEANR", "HLXU4455667", "40HC", 0.00, "2026-11-09", "2026-11-15", 2650.00, "Hold", "重量異常已修正為0待確認"),
    @(9, "ZIMU9988776", "Zim Rotterdam / 012E", "HKHKG", "CAVAN", "ZIMU1298345", "40GP", 19800.00, "2026-11-09", "2026-11-16", 0.00, "Released", "運費異常待重估"),
    @(10, "HMMU2233445", "Hmm Algeciras / 004W", "CNTAO", "DEHAM", "HMMU6677889", "40HC", 24300.00, "2026-11-10", "2026-11-17", 2900.00, "Pending", "文件缺漏"),
    @(11, "WHL1098231", "Wan Hai 286 / 088S", "TWKHH", "SGSIN", "WHLU1122338", "20GP", 14000.00, "2026-11-10", "2026-11-18", 650.00, "Released", "櫃況良好"),
    @(12, "EMCU9823102", "Ever Golden / 033E", "CNYNT", "USLAX", "EMCU9988771", "40HC", 17600.00, "2026-11-11", "2026-11-19", 1850.00, "Released", "無"),
    @(13, "OOCL998813", "Oocl Tokyo / 067W", "TWKEL", "GBFXT", "OOLU6677881", "40GP", 23100.00, "2026-11-11", "2026-11-20", 3200.00, "Hold", "查扣中"),
    @(14, "YMUL7766552", "Ym Unicorn / 025E", "TWTXG", "JPOSA", "YMLU2233445", "20GP", 9800.00, "2026-11-12", "2026-11-21", 800.00, "Released", "無"),
    @(15, "ONEA4433222", "One Harmony / 018W", "CNSHA", "USSEA", "ONEU5544339", "40HC", 20500.00, "2026-11-12", "2026-11-22", 2100.00, "Released", "提單電放"),
    @(16, "MSKU1122335", "Madrid Maersk / 041E", "TWKHH", "NLRTM", "MSKU9911223", "40HC", 25400.00, "2026-11-13", "2026-11-23", 2850.00, "Released", "無"),
    @(17, "CMAU5566779", "Cma Cgm Antoine / 092W", "CNNBO", "FRLEH", "CMAU2233441", "40GP", 16700.00, "2026-11-13", "2026-11-24", 2400.00, "Pending", "待付款"),
    @(18, "HLCU3344557", "Berlin Express / 009E", "TWKEL", "DEHAM", "HLXU7788992", "40HC", 22900.00, "2026-11-14", "2026-11-25", 2950.00, "Released", "無"),
    @(19, "ZIMU9988777", "Zim Kingston / 034W", "TWTXG", "USNYC", "ZIMU4433228", "40HC", 19400.00, "2026-11-14", "2026-11-26", 3400.00, "Hold", "海關未放"),
    @(20, "WHL1098232", "Wan Hai 171 / 055N", "TWKHH", "MYPKG", "WHLU8877662", "20GP", 12300.00, "2026-11-15", "2026-11-27", 720.00, "Released", "無"),
    @(21, "EMCU9823103", "Ever Laurel / 011W", "TWKEL", "USLAX", "EMCU5566773", "40HC", 18200.00, "2026-11-15", "2026-11-28", 1850.00, "Released", "特約客戶"),
    @(22, "OOCL998814", "Oocl Genoa / 008E", "CNYNT", "BEANR", "OOLU1199884", "40GP", 21800.00, "2026-11-15", "2026-11-29", 2550.00, "Released", "無"),
    @(23, "YMUL7766553", "Ym Witness / 031W", "TWKHH", "USOAK", "YMLU3344556", "40HC", 25000.00, "2026-11-16", "2026-11-30", 2050.00, "Pending", "產證審查中"),
    @(24, "ONEA4433223", "One Integrity / 003E", "CNSHA", "DEHAM", "ONEU6677885", "40HC", 22100.00, "2026-11-16", "2026-12-01", 3000.00, "Released", "無"),
    @(25, "MSKU1122336", "Munich Maersk / 022W", "TWTXG", "GBFXT", "MSKU4455662", "40GP", 17900.00, "2026-11-17", "2026-12-02", 3150.00, "Hold", "查封條"),
    @(26, "CMAU5566780", "Cma Cgm Jean Gabriel / 014E", "TWKHH", "CAVAN", "CMAU9911334", "40HC", 20800.00, "2026-11-17", "2026-12-03", 2250.00, "Released", "無"),
    @(27, "HLCU3344558", "Bremen Express / 077W", "TWKEL", "NLRTM", "HLXU1122998", "40HC", 23600.00, "2026-11-18", "2026-12-04", 2800.00, "Released", "無"),
    @(28, "ZIMU9988778", "Zim Antwerp / 006E", "HKHKG", "USLAX", "ZIMU8899112", "40GP", 18900.00, "2026-11-18", "2026-12-05", 1900.00, "Pending", "船期延遲")
)

for ($r = 0; $r -lt $cleanData30.Length; $r++) {
    $row = $r + 2
    for ($c = 0; $c -lt $cleanData30[$r].Length; $c++) {
        $wsClean.Cells.Item($row, $c + 1) = $cleanData30[$r][$c]
    }
}

# 格式設定
$headCleanRange = $wsClean.Range("A1:M1")
$headCleanRange.Font.Bold = $true
$headCleanRange.Font.Color = 0xFFFFFF
$headCleanRange.Interior.Color = 0x228B22 # 翡翠深綠
$headCleanRange.HorizontalAlignment = -4108

$wsClean.Range("H2:H29").NumberFormat = "#,##0.00"
$wsClean.Range("K2:K29").NumberFormat = "$#,##0.00"
$wsClean.Range("I2:J29").NumberFormat = "yyyy-mm-dd"
$wsClean.UsedRange.Borders.LineStyle = 1
$wsClean.Columns.AutoFit()

# 工作表 3: 步驟公式對照表
$wsFormulas = $wb30.Sheets.Add([System.Type]::Missing, $wsClean)
$wsFormulas.Name = "清理函數與操作步驟對照"

$fHeaders = @("清理目標維度", "原始欄位問題", "Excel 功能或公式", "標準語法範例", "說明與執行結果")
for ($i = 0; $i -lt $fHeaders.Length; $i++) {
    $wsFormulas.Cells.Item(1, $i + 1) = $fHeaders[$i]
}

$formulaRows = @(
    @("前後多餘空格", "提單號碼頭尾帶空白 ' WHL1098230 '", "=TRIM(B2)", "=TRIM(A2)", "清除字串前後所有無效半形空格"),
    @("英文大小寫統一", "港口或船名大小寫混亂 'twkhh'", "=UPPER(D2) 或 =PROPER(C2)", "=UPPER(D2)", "UPPER轉全大寫，PROPER轉首字大寫"),
    @("欄位分割拆解", "櫃號與櫃型合在同一欄 'EMCU1234567-40HC'", "資料剖析 (Text to Columns)", "分隔符號選減號 (-)", "一欄快速拆解為 Container No 與 Type 兩欄"),
    @("重複資料剔除", "提單號完全或部分重複 (如第1、2、30列)", "功能區 -> 資料 -> 刪除重複項", "勾選提單號欄", "保留第一筆唯一值，剔除後續2筆重複資料"),
    @("非標準日期轉換", "報關日帶小數點或倒序 '2026.11.05'", "=SUBSTITUTE + =DATEVALUE", "=DATEVALUE(SUBSTITUTE(H2,`".`",`"/`"))", "轉為Excel標準數值日期序列，自訂格式 yyyy-mm-dd"),
    @("文字型數字與單位", "毛重帶 ' KGS' 與千分逗號無法加總", "=VALUE(SUBSTITUTE(...))", "=VALUE(TRIM(SUBSTITUTE(SUBSTITUTE(UPPER(G2),`"KGS`",`"`"),`"KG`",`"`")))", "清除單位後轉為數值型態"),
    @("異常值與遺漏值處理", "毛重為 N/A 或負數，運費為負數", "=IF(ISNUMBER(...), IF(val<0, 0, val), 0)", "=IF(OR(ISNA(G2),G2<0), 0, G2)", "異常值歸零或標記警示待查"),
    @("空白備註填補", "備註欄位出現大量空白造成檢索斷層", "特殊目標 (Go To Special) -> 空格", "選取空格 -> 輸入'無' -> Ctrl+Enter", "整批一秒補齊預設值")
)

for ($r = 0; $r -lt $formulaRows.Length; $r++) {
    for ($c = 0; $c -lt $formulaRows[$r].Length; $c++) {
        $wsFormulas.Cells.Item($r + 2, $c + 1) = $formulaRows[$r][$c]
    }
}

$fHeadRange = $wsFormulas.Range("A1:E1")
$fHeadRange.Font.Bold = $true
$fHeadRange.Font.Color = 0xFFFFFF
$fHeadRange.Interior.Color = 0x4B0082 # 靛青紫
$fHeadRange.HorizontalAlignment = -4108
$wsFormulas.UsedRange.Borders.LineStyle = 1
$wsFormulas.Columns.AutoFit()

$wb30.SaveAs($file30Path)
$wb30.Close($false)
Write-Host "30筆示範檔建立完成: $file30Path"

# ==========================================
# 2. 建立 300 筆練習檔
# ==========================================
$wb300 = $excel.Workbooks.Add()

$ws300Raw = $wb300.Sheets.Item(1)
$ws300Raw.Name = "練習情境_300筆原始資料"

$headers300 = @(
    "序號 (Seq)", "訂單提單號 (Booking_BL)", "船公司代碼 (Carrier)", "船名航次 (Vessel_Voyage)", 
    "起運港代碼 (POL)", "目的港代碼 (POD)", "貨櫃複合資訊 (Container_Compound)", 
    "申報重量_含雜質 (Declared_Weight_Raw)", "申報報關日 (Customs_Date_Raw)", 
    "預估開航日 (ETD_Raw)", "海運預估費用 (Freight_Raw)", "付款與放行 (Status_Raw)", 
    "航運貨態備註 (Shipping_Notes)"
)

for ($col = 0; $col -lt $headers300.Length; $col++) {
    $ws300Raw.Cells.Item(1, $col + 1) = $headers300[$col]
}

# 準備產生 300 筆情境資料
$carriers = @("EMC", "WHL", "ONE", "MSK", "CMA", "HLC", "YML", "OOCL", "HMM", "ZIM")
$pols = @("TWKHH", "TWKEL", "TWTXG", "CNSHA", "CNNBO", "CNYNT", "CNTAO", "HKHKG", "SGSIN", "JPTYO")
$pods = @("USLAX", "USOAK", "USLGB", "DEHAM", "NLRTM", "BEANR", "GBFXT", "FRLEH", "CAVAN", "USNYC")
$cntrPrefixes = @("EMCU", "WHLU", "ONEU", "MSKU", "CMAU", "HLXU", "YMLU", "OOLU", "HMMU", "ZIMU")
$cntrTypes = @("20GP", "40GP", "40HC", "45HC", "20RF", "40RF")
$statuses = @("Released", "Hold", "Pending", "RELEASED", "HOLD", " pending ", "released")

$rnd = New-Object System.Random(42)

for ($i = 1; $i -le 300; $i++) {
    $carrier = $carriers[$rnd.Next(0, $carriers.Length)]
    $blNum = 1000000 + $i * 7
    
    # 刻意製造髒資料: 空白、小寫、重複
    $blRaw = switch ($rnd.Next(0, 5)) {
        0 { "  $carrier$blNum  " }
        1 { "$carrier$blNum".ToLower() }
        2 { " $carrier$blNum" }
        default { "$carrier$blNum" }
    }
    
    # 5% 重複提單
    if ($i -in @(45, 88, 132, 195, 260)) {
        $blRaw = "EMC1000049" # 重複提單
    }

    $vesselName = switch ($carrier) {
        "EMC" { "ever given / 0" + $rnd.Next(10, 99) + "w" }
        "WHL" { "wan hai " + $rnd.Next(100, 500) + " / " + $rnd.Next(10, 99) + "e" }
        "ONE" { "one apus / 0" + $rnd.Next(10, 99) + "e" }
        "MSK" { "maersk mckinney / " + $rnd.Next(10, 99) + "w" }
        "CMA" { "cma marco polo / " + $rnd.Next(10, 99) + "e" }
        "HLC" { "hamburg express / " + $rnd.Next(10, 99) + "w" }
        "YML" { "ym wellhead / " + $rnd.Next(10, 99) + "w" }
        "OOCL" { "oocl tokyo / " + $rnd.Next(10, 99) + "e" }
        "HMM" { "hmm algeciras / " + $rnd.Next(10, 99) + "w" }
        default { "zim rotterdam / " + $rnd.Next(10, 99) + "e" }
    }
    if ($rnd.Next(0, 2) -eq 1) { $vesselName = $vesselName.ToUpper() }

    $pol = $pols[$rnd.Next(0, $pols.Length)]
    if ($rnd.Next(0, 3) -eq 0) { $pol = " " + $pol.ToLower() + " " }

    $pod = $pods[$rnd.Next(0, $pods.Length)]
    if ($rnd.Next(0, 3) -eq 0) { $pod = " " + $pod.ToLower() }

    $cPrefix = $cntrPrefixes[$rnd.Next(0, $cntrPrefixes.Length)]
    $cNo = $cPrefix + ($rnd.Next(1000000, 9999999))
    $cType = $cntrTypes[$rnd.Next(0, $cntrTypes.Length)]
    $cntrCompound = switch ($rnd.Next(0, 3)) {
        0 { "$cNo-$cType" }
        1 { " $cNo - $cType " }
        default { "$cNo/$cType" }
    }

    # 毛重: 帶單位、逗號、負值或 N/A
    $baseWeight = $rnd.Next(8000, 28000)
    $weightRaw = switch ($rnd.Next(0, 6)) {
        0 { " {0:N2} KGS " -f $baseWeight }
        1 { "{0}kg" -f $baseWeight }
        2 { "{0:N0}" -f $baseWeight }
        3 { "N/A" }
        4 { "-{0:N2}" -f ($rnd.Next(100, 900)) } # 負值異常
        default { "{0:N2} KGS" -f $baseWeight }
    }

    # 日期: 混合 YYYY.MM.DD, YYYY/MM/DD, DD-MM-YYYY, YYYYMMDD
    $day = $rnd.Next(1, 28)
    $cDateRaw = switch ($rnd.Next(0, 4)) {
        0 { "2026.{0:D2}.{1:D2}" -f 11, $day }
        1 { "2026/{0:D2}.{1:D2}" -f 11, $day }
        2 { "{1:D2}-11-2026" -f 11, $day }
        default { "202611{0:D2}" -f $day }
    }

    $etdDay = $day + $rnd.Next(2, 5)
    $etdRaw = "2026/11/{0:D2}" -f $etdDay

    # 運費: 帶 $、USD、逗號、負值或空
    $baseFreight = $rnd.Next(600, 4200)
    $freightRaw = switch ($rnd.Next(0, 6)) {
        0 { "${0:N2}" -f $baseFreight }
        1 { "USD {0:N0}" -f $baseFreight }
        2 { " {0} " -f $baseFreight }
        3 { "{0:N2}" -f $baseFreight }
        4 { "$-{0:N2}" -f ($rnd.Next(50, 300)) } # 負值
        default { "" } # 遺漏值
    }

    $statusRaw = $statuses[$rnd.Next(0, $statuses.Length)]
    
    $notes = switch ($rnd.Next(0, 6)) {
        0 { "一般普通櫃" }
        1 { "危險品 (DG Class 3)" }
        2 { "特急件需優先放行" }
        3 { "海關待驗中" }
        4 { "溫控冷藏櫃 (-18C)" }
        default { "" } # 空白備註
    }

    $rowIdx = $i + 1
    $ws300Raw.Cells.Item($rowIdx, 1) = $i
    $ws300Raw.Cells.Item($rowIdx, 2) = $blRaw
    $ws300Raw.Cells.Item($rowIdx, 3) = $carrier
    $ws300Raw.Cells.Item($rowIdx, 4) = $vesselName
    $ws300Raw.Cells.Item($rowIdx, 5) = $pol
    $ws300Raw.Cells.Item($rowIdx, 6) = $pod
    $ws300Raw.Cells.Item($rowIdx, 7) = $cntrCompound
    $ws300Raw.Cells.Item($rowIdx, 8) = $weightRaw
    $ws300Raw.Cells.Item($rowIdx, 9) = $cDateRaw
    $ws300Raw.Cells.Item($rowIdx, 10) = $etdRaw
    $ws300Raw.Cells.Item($rowIdx, 11) = $freightRaw
    $ws300Raw.Cells.Item($rowIdx, 12) = $statusRaw
    $ws300Raw.Cells.Item($rowIdx, 13) = $notes
}

$head300Range = $ws300Raw.Range("A1:M1")
$head300Range.Font.Bold = $true
$head300Range.Font.Color = 0xFFFFFF
$head300Range.Interior.Color = 0x8B0000 # 深紅赭石 (代表待清洗原始題)
$head300Range.HorizontalAlignment = -4108
$ws300Raw.UsedRange.Borders.LineStyle = 1
$ws300Raw.Columns.AutoFit()

# 工作表 2: 300筆參考解答與清洗後標準資料
$ws300Ans = $wb300.Sheets.Add([System.Type]::Missing, $ws300Raw)
$ws300Ans.Name = "參考解答_清洗後標準資料"

$headers300Ans = @(
    "序號 (Seq)", "標準提單號 (Booking_BL)", "船公司代碼 (Carrier)", "標準船名航次 (Vessel_Voyage)", 
    "起運港 (POL)", "目的港 (POD)", "標準櫃號 (Container_No)", "櫃型尺寸 (Type)", 
    "貨物淨毛重_kg (Weight_kg)", "標準報關日 (Customs_Date)", "標準開航日 (ETD)", 
    "海運實收費用_USD (Freight_USD)", "放行貨態 (Status)", "備註說明 (Notes)"
)

for ($col = 0; $col -lt $headers300Ans.Length; $col++) {
    $ws300Ans.Cells.Item(1, $col + 1) = $headers300Ans[$col]
}

# 填充清洗邏輯模擬解答
for ($i = 1; $i -le 300; $i++) {
    $rowIdx = $i + 1
    $origBl = [string]$ws300Raw.Cells.Item($rowIdx, 2).Text
    $cleanBl = $origBl.Trim().ToUpper()
    
    $carrier = [string]$ws300Raw.Cells.Item($rowIdx, 3).Text
    $vessel = [string]$ws300Raw.Cells.Item($rowIdx, 4).Text
    # 轉首字大寫
    $cleanVessel = (Get-Culture).TextInfo.ToTitleCase($vessel.ToLower().Trim())
    
    $pol = ([string]$ws300Raw.Cells.Item($rowIdx, 5).Text).Trim().ToUpper()
    $pod = ([string]$ws300Raw.Cells.Item($rowIdx, 6).Text).Trim().ToUpper()
    
    $cntrComp = [string]$ws300Raw.Cells.Item($rowIdx, 7).Text
    $parts = $cntrComp -split "[-/]"
    $cleanCntrNo = if ($parts.Length -ge 1) { $parts[0].Trim().ToUpper() } else { "UNKNOWN" }
    $cleanType = if ($parts.Length -ge 2) { $parts[1].Trim().ToUpper() } else { "40HC" }
    
    $wRaw = [string]$ws300Raw.Cells.Item($rowIdx, 8).Text
    $wClean = 0.0
    $wStr = $wRaw.ToUpper() -replace "KGS", "" -replace "KG", "" -replace ",", "" -replace " ", ""
    if ([double]::TryParse($wStr, [ref]$wClean)) {
        if ($wClean -lt 0) { $wClean = 0.0 }
    } else {
        $wClean = 0.0
    }
    
    # 報關日格式化
    $dRaw = [string]$ws300Raw.Cells.Item($rowIdx, 9).Text
    $dClean = "2026-11-15"
    if ($dRaw -match "(\d{4})[./](\d{1,2})[./](\d{1,2})") {
        $dClean = "{0}-{1:D2}-{2:D2}" -f $matches[1], [int]$matches[2], [int]$matches[3]
    } elseif ($dRaw -match "(\d{1,2})-(\d{1,2})-(\d{4})") {
        $dClean = "{0}-{1:D2}-{2:D2}" -f $matches[3], [int]$matches[2], [int]$matches[1]
    } elseif ($dRaw -match "(\d{4})(\d{2})(\d{2})") {
        $dClean = "{0}-{1}-{2}" -f $matches[1], $matches[2], $matches[3]
    }
    
    $etdClean = ([string]$ws300Raw.Cells.Item($rowIdx, 10).Text).Trim() -replace "/", "-"
    
    # 運費格式化
    $fRaw = [string]$ws300Raw.Cells.Item($rowIdx, 11).Text
    $fClean = 0.0
    $fStr = $fRaw.ToUpper() -replace "USD", "" -replace "\$", "" -replace ",", "" -replace " ", ""
    if ([double]::TryParse($fStr, [ref]$fClean)) {
        if ($fClean -lt 0) { $fClean = 0.0 }
    } else {
        $fClean = 0.0
    }
    
    $stRaw = [string]$ws300Raw.Cells.Item($rowIdx, 12).Text
    $stClean = (Get-Culture).TextInfo.ToTitleCase($stRaw.ToLower().Trim())
    if (-not $stClean) { $stClean = "Pending" }
    
    $notes = [string]$ws300Raw.Cells.Item($rowIdx, 13).Text
    if (-not $notes.Trim()) { $notes = "無特殊備註" }
    
    $ws300Ans.Cells.Item($rowIdx, 1) = $i
    $ws300Ans.Cells.Item($rowIdx, 2) = $cleanBl
    $ws300Ans.Cells.Item($rowIdx, 3) = $carrier
    $ws300Ans.Cells.Item($rowIdx, 4) = $cleanVessel
    $ws300Ans.Cells.Item($rowIdx, 5) = $pol
    $ws300Ans.Cells.Item($rowIdx, 6) = $pod
    $ws300Ans.Cells.Item($rowIdx, 7) = $cleanCntrNo
    $ws300Ans.Cells.Item($rowIdx, 8) = $cleanType
    $ws300Ans.Cells.Item($rowIdx, 9) = $wClean
    $ws300Ans.Cells.Item($rowIdx, 10) = $dClean
    $ws300Ans.Cells.Item($rowIdx, 11) = $etdClean
    $ws300Ans.Cells.Item($rowIdx, 12) = $fClean
    $ws300Ans.Cells.Item($rowIdx, 13) = $stClean
    $ws300Ans.Cells.Item($rowIdx, 14) = $notes
}

$head300AnsRange = $ws300Ans.Range("A1:N1")
$head300AnsRange.Font.Bold = $true
$head300AnsRange.Font.Color = 0xFFFFFF
$head300AnsRange.Interior.Color = 0x006400 # 深墨綠 (代表解答成功)
$head300AnsRange.HorizontalAlignment = -4108

$ws300Ans.Range("I2:I301").NumberFormat = "#,##0.00"
$ws300Ans.Range("L2:L301").NumberFormat = "$#,##0.00"
$ws300Ans.Range("J2:K301").NumberFormat = "yyyy-mm-dd"
$ws300Ans.UsedRange.Borders.LineStyle = 1
$ws300Ans.Columns.AutoFit()

# 工作表 3: 解題 SOP 與查核指標
$ws300Guide = $wb300.Sheets.Add([System.Type]::Missing, $ws300Ans)
$ws300Guide.Name = "300筆實戰解題SOP指引"

$sopHeaders = @("步驟順序", "前處理核心階段", "目標欄位", "使用的 Excel 功能 / 函數", "預期清洗效果與檢核標準")
for ($col = 0; $col -lt $sopHeaders.Length; $col++) {
    $ws300Guide.Cells.Item(1, $col + 1) = $sopHeaders[$col]
}

$sopRows = @(
    @("Step 1", "備份原始資料庫", "全工作表", "右鍵工作表標籤 -> 移動或複製 -> 建立複本", "確保原始 Raw Data 完整不被破壞，保留稽核軌跡"),
    @("Step 2", "字串修剪與大小寫", "提單號、船名、港口", "=TRIM()、=UPPER()、=PROPER()", "清除前後半形空白，英文代碼全大寫、船名首字大寫"),
    @("Step 3", "欄位分離拆解", "貨櫃複合資訊", "資料剖析 -> 分隔符號 (勾選其他輸入 - 或 /)", "將複合資訊拆解為標準 11 碼櫃號與 ISO 4 碼櫃型"),
    @("Step 4", "刪除完全與部分重複項", "Booking_BL 提單號", "資料 -> 刪除重複項 -> 勾選提單號欄", "剔除 5 筆人為誤登或批次傳輸產生的重複提單"),
    @("Step 5", "文字型數字清洗與除錯", "申報重量、海運費用", "=VALUE(SUBSTITUTE()) 與 條件判定", "剔除 'KGS', '$', 'USD'，將負值與 N/A 歸零並標註待查"),
    @("Step 6", "異構日期標準化", "報關日、開航日", "資料剖析日期精靈 或 =DATEVALUE() 轉換", "統一轉換為 ISO 8601 (yyyy-mm-dd) 格式"),
    @("Step 7", "空值批次填補", "放行貨態、備註", "尋找與選取 -> 特殊目標 -> 空格 -> 輸入預設值", "空白狀態補為 'Pending'，空白備註補為 '無特殊備註'"),
    @("Step 8", "數值格式化與加總驗證", "全表數值與日期欄", "儲存格格式 -> 數值/貨幣/日期", "重量保留千分位兩位小數，運費設定貨幣格式，加總驗證總重與總運費")
)

for ($r = 0; $r -lt $sopRows.Length; $r++) {
    for ($c = 0; $c -lt $sopRows[$r].Length; $c++) {
        $ws300Guide.Cells.Item($r + 2, $c + 1) = $sopRows[$r][$c]
    }
}

$headSopRange = $ws300Guide.Range("A1:E1")
$headSopRange.Font.Bold = $true
$headSopRange.Font.Color = 0xFFFFFF
$headSopRange.Interior.Color = 0x2F4F4F # 暗石板灰
$headSopRange.HorizontalAlignment = -4108
$ws300Guide.UsedRange.Borders.LineStyle = 1
$ws300Guide.Columns.AutoFit()

$wb300.SaveAs($file300Path)
$wb300.Close($false)
Write-Host "300筆實戰練習檔建立完成: $file300Path"

$excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
Write-Host "所有 Excel 資料檔產製完畢！"
