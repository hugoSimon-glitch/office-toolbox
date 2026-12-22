# Office Toolbox — 完整 Excel 公式速查手冊（中英對照 · Excel 2024 / 365 版）

> Office 2024（Excel 2024）內建超過 500 個函數；本手冊精選最常用嘅 **164** 項核心函數、**Excel 2024 新函數**與常見錯誤碼（繁體中文 zh-hk + English Usage）。
> 可直接喺 **Office Toolbox → 🧮 Excel 公式 → 📖 完整 Excel 公式速查手冊** 即時搜尋、篩選、一鍵複製及送入分析器！

## 一、邏輯判斷與 Lambda（Logical）（23 項）

| 函數 / 錯誤碼 | 中文名 | 語法 (Syntax) | 中文用途 | English Usage | 範例 (Example) |
| --- | --- | --- | --- | --- | --- |
| `IF` | 條件判斷 | `=IF(logical_test, value_if_true, value_if_false)` | 如果條件成立回傳第一個值，否則回傳第二個值。 | Returns one value if a condition is TRUE and another if FALSE. | `=IF(C2>0,"正數","非正數")` |
| `IFS` | 多條件判斷 | `=IFS(test1, val1, test2, val2, ...)` | 依次檢查多個條件，回傳第一個成立嘅結果（替代多層 IF）。 | Checks multiple conditions in order and returns the first TRUE result (Excel 2019+/365). | `=IFS(C2<=0,"Current",C2<=30,"1-30",TRUE,"30+")` |
| `SWITCH` | 多選項對照 | `=SWITCH(expr, val1, res1, ..., [default])` | 將單一表達式與固定值清單比對並回傳對應結果。 | Matches an expression against a list of values and returns the matching result. | `=SWITCH(A2,"HKD",1,"USD",7.78,0)` |
| `AND` | 同時成立 | `=AND(logical1, [logical2], ...)` | 全部條件都成立先回傳 TRUE。 | Returns TRUE only if all arguments evaluate to TRUE. | `=AND(A2>0,B2="Paid")` |
| `OR` | 其中一項成立 | `=OR(logical1, [logical2], ...)` | 只要任何一個條件成立就回傳 TRUE。 | Returns TRUE if any argument evaluates to TRUE. | `=OR(A2="",B2="")` |
| `NOT` | 邏輯反轉 | `=NOT(logical)` | 將 TRUE 變 FALSE，FALSE 變 TRUE。 | Reverses the logical value of its argument. | `=NOT(ISBLANK(A2))` |
| `XOR` | 互斥或 | `=XOR(logical1, [logical2], ...)` | 奇數個條件成立時回傳 TRUE。 | Returns TRUE when an odd number of arguments are TRUE. | `=XOR(A2="Y",B2="Y")` |
| `IFERROR` | 錯誤攔截 | `=IFERROR(value, value_if_error)` | 公式出任何錯誤時回傳預設值。 | Returns a custom value if a formula evaluates to any error. | `=IFERROR(A2/B2,0)` |
| `IFNA` | 只攔截 #N/A | `=IFNA(value, value_if_na)` | 只攔截 #N/A，保留 #REF!/#DIV/0! 等真正錯誤方便查錯。 | Returns a custom value only for #N/A errors, keeping other errors visible. | `=IFNA(VLOOKUP(A2,B:C,2,FALSE),"Missing")` |
| `ISBLANK` | 是否空白 | `=ISBLANK(value)` | 檢查儲存格係咪完全空白。 | Returns TRUE if the referenced cell is truly empty. | `=ISBLANK(A2)` |
| `ISNUMBER` | 是否數字 | `=ISNUMBER(value)` | 檢查係咪真正數值（常用嚟搵文字數字 bug）。 | Returns TRUE if the value is a numeric value. | `=ISNUMBER(C2)` |
| `ISTEXT` | 是否文字 | `=ISTEXT(value)` | 檢查值係咪文字型態。 | Returns TRUE if the value is text. | `=ISTEXT(A2)` |
| `ISERROR` | 是否任何錯誤 | `=ISERROR(value)` | 檢查公式結果係咪任何錯誤值。 | Returns TRUE if the value is any error value. | `=ISERROR(A2)` |
| `LET` | 定義區域變數 | `=LET(name, val, ..., calc)` | 喺公式內幫計算步驟命名，提升可讀性同運算速度 (365)。 | Assigns names to intermediate calculations inside a formula (Excel 365). | `=LET(r,A2-B2,IF(ABS(r)<0.01,"OK",r))` |
| `LAMBDA` | 自訂免 VBA 函數 | `=LAMBDA(param, ..., calc)` | 建立可重複使用嘅自訂函數（可存於 Name Manager）。 | Creates reusable custom functions without VBA (Excel 365). | `=LAMBDA(x,ROUND(x*0.05,2))(30000)` |
| `ISOMITTED` | 檢查省略參數 | `=ISOMITTED(argument)` | Excel 2024：配合 LAMBDA 檢查可選參數有冇填寫。 | Checks whether an optional LAMBDA argument was omitted (2024). | `=ISOMITTED(x)` |
| `MAP` | 逐格套用函數 | `=MAP(array, lambda)` | Excel 2024：對範圍每一格套用自訂 LAMBDA 計算。 | Applies a LAMBDA function to each value in an array (2024). | `=MAP(A2:A10,LAMBDA(x,ROUND(x*1.05,2)))` |
| `BYROW` | 逐行套用函數 | `=BYROW(array, lambda)` | Excel 2024：對每一橫行做獨立匯總計算（如每行最大值）。 | Applies a LAMBDA function to each row of an array (2024). | `=BYROW(B2:E10,LAMBDA(r,SUM(r)))` |
| `BYCOL` | 逐欄套用函數 | `=BYCOL(array, lambda)` | Excel 2024：對每一直欄做獨立計算。 | Applies a LAMBDA function to each column of an array (2024). | `=BYCOL(B2:E10,LAMBDA(c,SUM(c)))` |
| `REDUCE` | 累加摺疊計算 | `=REDUCE(initial, array, lambda)` | Excel 2024：將陣列逐項累積運算得出單一結果。 | Reduces an array to a single accumulated value (2024). | `=REDUCE(0,A2:A10,LAMBDA(a,b,a+b))` |
| `SCAN` | 滾動累計陣列 | `=SCAN(initial, array, lambda)` | Excel 2024：一次過出整欄滾動餘額 (Running Total)！ | Returns running intermediate values across an array (2024). | `=SCAN(0,D2:D50,LAMBDA(a,b,a+b))` |
| `MAKEARRAY` | 動態產生陣列 | `=MAKEARRAY(rows, cols, lambda)` | Excel 2024：按公式自動生成指定行列數嘅表格。 | Creates a calculated array of specified dimensions (2024). | `=MAKEARRAY(3,4,LAMBDA(r,c,r*c))` |
| `ISFORMULA` | 是否含公式 | `=ISFORMULA(reference)` | 檢查儲存格係公式定人手硬寫數字（Audit 覆核必備！）。 | Returns TRUE if the cell contains a formula (great for audit checks). | `=ISFORMULA(D2)` |

## 二、查詢、參照與資訊（Lookup & Reference）（19 項）

| 函數 / 錯誤碼 | 中文名 | 語法 (Syntax) | 中文用途 | English Usage | 範例 (Example) |
| --- | --- | --- | --- | --- | --- |
| `XLOOKUP` | 新版萬能查詢 | `=XLOOKUP(lookup, lookup_arr, return_arr, [if_not_found], [match_mode], [search_mode])` | 取代 VLOOKUP/HLOOKUP，支援向左查同自訂搵唔到嘅回傳值。 | Modern replacement for VLOOKUP/HLOOKUP; supports left lookup and default not-found value. | `=XLOOKUP(A2,GL!A:A,GL!D:D,0)` |
| `VLOOKUP` | 垂直查詢 | `=VLOOKUP(lookup, table, col_idx, [range_lookup])` | 喺最左欄搵值，回傳指定第 N 欄（記得加 FALSE 精確配對）。 | Looks up a value in the leftmost column and returns a value in the same row. | `=VLOOKUP(A2,$F$2:$I$100,4,FALSE)` |
| `HLOOKUP` | 水平查詢 | `=HLOOKUP(lookup, table, row_idx, [range_lookup])` | 喺最頂列搵值，回傳指定第 N 行。 | Looks up a value in the top row and returns a value from a specified row. | `=HLOOKUP("Dec",$A$1:$M$5,3,FALSE)` |
| `INDEX` | 座標取值 | `=INDEX(array, row_num, [col_num])` | 按行號/列號回傳範圍內指定值，通常配 MATCH 用。 | Returns the value at a given row and column position in a range. | `=INDEX($D$2:$D$100,MATCH(A2,$A$2:$A$100,0))` |
| `MATCH` | 搵相對位置 | `=MATCH(lookup, array, [match_type])` | 搵出目標喺範圍排第幾（0=精確配對）。 | Returns the relative position of a matching item in a range (0 = exact). | `=MATCH(A2,$F$2:$F$100,0)` |
| `XMATCH` | 新版搵位置 | `=XMATCH(lookup, array, [match_mode], [search_mode])` | MATCH 升級版，支援由尾向前搵同萬用字元。 | Upgraded MATCH supporting reverse search and wildcard modes (Excel 365). | `=XMATCH(A2,F:F,0,-1)` |
| `OFFSET` | 動態偏移範圍 | `=OFFSET(ref, rows, cols, [height], [width])` | 按位移傳回範圍（易失性函數，大表慎用）。 | Returns a range shifted by rows/columns. Volatile—avoid heavy use on large sheets. | `=SUM(OFFSET(A1,1,0,12,1))` |
| `INDIRECT` | 文字轉參照 | `=INDIRECT(ref_text, [a1])` | 將文字（如工作表名）轉成真實參照（易失性函數）。 | Turns a text string into a live cell reference. Volatile—slows large workbooks. | `=INDIRECT("'"&A1&"'!D2")` |
| `CHOOSE` | 按序號揀值 | `=CHOOSE(index_num, val1, val2, ...)` | 按 1,2,3... 揀選對應數值或範圍。 | Selects a value from a list based on a numeric index. | `=CHOOSE(B1,"Q1","Q2","Q3","Q4")` |
| `ROW` | 取得行號 | `=ROW([reference])` | 回傳儲存格嘅行號（常用於自動序號）。 | Returns the row number of a reference. | `=ROW()-1` |
| `COLUMN` | 取得欄號 | `=COLUMN([reference])` | 回傳儲存格嘅欄號。 | Returns the column number of a reference. | `=COLUMN(D1)` |
| `ROWS` | 計算總行數 | `=ROWS(array)` | 計算範圍入面有幾多行。 | Returns the number of rows in a range. | `=ROWS(A2:A100)` |
| `COLUMNS` | 計算總欄數 | `=COLUMNS(array)` | 計算範圍入面有幾多欄。 | Returns the number of columns in a range. | `=COLUMNS(A1:M1)` |
| `ADDRESS` | 組合成地址文字 | `=ADDRESS(row, col, [abs_num])` | 用行號列號砌出如 $D$10 嘅地址文字。 | Creates a cell address string from row and column numbers. | `=ADDRESS(2,4,1)` |
| `HYPERLINK` | 建立超連結 | `=HYPERLINK(link_location, [friendly_name])` | 動態產生可點擊跳轉去網址或工作表嘅連結。 | Creates a clickable shortcut to a URL, file, or worksheet cell. | `=HYPERLINK("#GL!A1","跳去 GL")` |
| `FORMULATEXT` | 顯示公式文字 | `=FORMULATEXT(reference)` | 直接將隔鄰儲存格嘅公式以文字顯示出來，做文件超方便。 | Displays a cell's formula as text string. | `=FORMULATEXT(D2)` |
| `SHEET` | 取得工作表編號 | `=SHEET([value])` | 回傳工作表順序編號（第幾張表）。 | Returns the sheet number of a reference. | `=SHEET()` |
| `SHEETS` | 統計工作表總數 | `=SHEETS([reference])` | 回傳活頁簿內總共有幾多張工作表（含隱藏）。 | Returns total number of sheets in a workbook. | `=SHEETS()` |
| `IMAGE` | 儲存格內嵌圖片 | `=IMAGE(source, [alt_text], [sizing])` | Excel 2024：透過圖片 URL 直接將圖片嵌入儲存格（如公司 Logo）。 | Inserts an image from a URL directly into a cell (Excel 2024/365). | `=IMAGE("https://example.com/logo.png")` |

## 三、數學與統計（Math & Aggregation）（35 項）

| 函數 / 錯誤碼 | 中文名 | 語法 (Syntax) | 中文用途 | English Usage | 範例 (Example) |
| --- | --- | --- | --- | --- | --- |
| `SUM` | 加總 | `=SUM(number1, [number2], ...)` | 將所有指定數值或範圍相加。 | Adds all numbers in the specified cells or ranges. | `=SUM(D2:D100)` |
| `SUMIF` | 單條件加總 | `=SUMIF(range, criteria, [sum_range])` | 按單一條件加總對應欄位數值。 | Sums values in a range that meet a single condition. | `=SUMIF(B2:B100,"Rent",D2:D100)` |
| `SUMIFS` | 多條件加總 | `=SUMIFS(sum_range, crit_rng1, crit1, ...)` | 按多個條件加總，月結 GL 匯總最常用。 | Sums values that meet multiple criteria (core month-end function). | `=SUMIFS(D:D,A:A,">=2026-12-01",B:B,"Rent")` |
| `SUMPRODUCT` | 乘積加總 | `=SUMPRODUCT(array1, [array2], ...)` | 將多欄逐行相乘後加總，適合加權平均或多條件核對。 | Multiplies corresponding elements in arrays and returns the sum of products. | `=SUMPRODUCT(B2:B50,C2:C50)` |
| `SUBTOTAL` | 篩選可見列小計 | `=SUBTOTAL(function_num, ref1, ...)` | 9=SUM、109=忽略手動隱藏列；只計 AutoFilter 篩選後結果。 | Aggregates visible rows (9=SUM, 109=ignores manually hidden rows). | `=SUBTOTAL(9,D2:D5000)` |
| `AGGREGATE` | 忽略錯誤進階彙總 | `=AGGREGATE(function_num, options, ref)` | 類似 SUBTOTAL，option=6 可同時忽略錯誤值 #N/A/#DIV/0!。 | Like SUBTOTAL but can ignore errors and hidden rows (option 6 ignores errors). | `=AGGREGATE(9,6,D2:D5000)` |
| `COUNT` | 計數（只計數字） | `=COUNT(value1, ...)` | 只計算包含數字或日期嘅格數。 | Counts cells containing numeric values or dates. | `=COUNT(D2:D100)` |
| `COUNTA` | 計數（非空白） | `=COUNTA(value1, ...)` | 計算所有非空白儲存格數（包括文字）。 | Counts all non-empty cells (text, numbers, formulas). | `=COUNTA(A2:A100)` |
| `COUNTBLANK` | 計算空白格數 | `=COUNTBLANK(range)` | 統計範圍內空白儲存格數目（檢查漏填好用）。 | Counts empty cells in a range (useful for completeness checks). | `=COUNTBLANK(B2:B100)` |
| `COUNTIF` | 單條件計數 | `=COUNTIF(range, criteria)` | 計算符合單一條件嘅筆數（查重複發票必備）。 | Counts cells matching a single condition (great for duplicate checks). | `=COUNTIF($B$2:$B$1000,B2)` |
| `COUNTIFS` | 多條件計數 | `=COUNTIFS(crit_rng1, crit1, ...)` | 計算同時符合多個條件嘅筆數。 | Counts cells matching multiple criteria. | `=COUNTIFS(A:A,"ABC",D:D,">1000")` |
| `AVERAGE` | 平均值 | `=AVERAGE(number1, ...)` | 計算數值嘅算術平均數。 | Returns the arithmetic mean of its arguments. | `=AVERAGE(D2:D100)` |
| `AVERAGEIF` | 條件平均 | `=AVERAGEIF(range, criteria, [avg_range])` | 只對符合條件嘅項目計平均。 | Returns the average of cells meeting a single condition. | `=AVERAGEIF(B2:B100,"Sales",D2:D100)` |
| `AVERAGEIFS` | 多條件平均 | `=AVERAGEIFS(avg_range, crit_rng1, crit1, ...)` | 按多個條件計算平均值。 | Returns the average of cells meeting multiple conditions. | `=AVERAGEIFS(D:D,A:A,"HK",B:B,"2026")` |
| `MAX` | 最大值 | `=MAX(number1, ...)` | 找出範圍內最大數值。 | Returns the largest numeric value in a set. | `=MAX(D2:D100)` |
| `MAXIFS` | 條件最大值 | `=MAXIFS(max_range, crit_rng1, crit1, ...)` | 找出符合條件嘅最大數值（如某客戶最後交易日）。 | Returns the maximum value among cells meeting criteria. | `=MAXIFS(A:A,B:B,"ABC Ltd")` |
| `MIN` | 最小值 | `=MIN(number1, ...)` | 找出範圍內最小數值。 | Returns the smallest numeric value in a set. | `=MIN(D2:D100)` |
| `MINIFS` | 條件最小值 | `=MINIFS(min_range, crit_rng1, crit1, ...)` | 找出符合條件嘅最小數值。 | Returns the minimum value among cells meeting criteria. | `=MINIFS(A:A,B:B,"ABC Ltd")` |
| `MEDIAN` | 中位數 | `=MEDIAN(number1, ...)` | 回傳數值中位數，唔易被極端異常值拉偏。 | Returns the median (middle value), less sensitive to outliers. | `=MEDIAN(D2:D100)` |
| `LARGE` | 第 K 大值 | `=LARGE(array, k)` | 搵出範圍內第 K 大嘅數值（如 Top 5 開支）。 | Returns the k-th largest value in a data set. | `=LARGE(D2:D100,1)` |
| `SMALL` | 第 K 小值 | `=SMALL(array, k)` | 搵出範圍內第 K 細嘅數值。 | Returns the k-th smallest value in a data set. | `=SMALL(D2:D100,1)` |
| `RANK.EQ` | 排名 | `=RANK.EQ(number, ref, [order])` | 計算數字喺清單入面排第幾（0=由大到小）。 | Returns the rank of a number in a list (0 = descending). | `=RANK.EQ(D2,$D$2:$D$100,0)` |
| `ROUND` | 四捨五入 | `=ROUND(number, num_digits)` | 財務必備：消除 0.0000001 浮點數誤差。 | Rounds a number to a specified number of digits (essential for TB checks). | `=ROUND(C2-D2,2)` |
| `ROUNDUP` | 無條件進位 | `=ROUNDUP(number, num_digits)` | 遠離 0 向上進位。 | Rounds a number up, away from zero. | `=ROUNDUP(A2,2)` |
| `ROUNDDOWN` | 無條件捨去 | `=ROUNDDOWN(number, num_digits)` | 趨向 0 向下捨去。 | Rounds a number down, toward zero. | `=ROUNDDOWN(A2,2)` |
| `MROUND` | 倍數四捨五入 | `=MROUND(number, multiple)` | 四捨五入至指定倍數（如最近 $0.50 或 $10）。 | Rounds a number to the nearest specified multiple. | `=MROUND(A2,10)` |
| `INT` | 向下取整數 | `=INT(number)` | 取小於或等於該數字嘅最大整數。 | Rounds a number down to the nearest integer. | `=INT(A2)` |
| `TRUNC` | 截斷小數 | `=TRUNC(number, [num_digits])` | 直接截走小數位（唔會四捨五入）。 | Truncates a number to a specified number of digits without rounding. | `=TRUNC(A2,2)` |
| `MOD` | 求餘數 | `=MOD(number, divisor)` | 計算除法餘數（常用於間行填色 MOD(ROW(),2)=0）。 | Returns the remainder after division. | `=MOD(ROW(),2)=0` |
| `ABS` | 絕對值 | `=ABS(number)` | 將負數變正數（比較差異大小、YoY 基期必備）。 | Returns the absolute (non-negative) value of a number. | `=ABS(C2-D2)` |
| `RAND` | 隨機小數 | `=RAND()` | 產生 0 至 1 之間嘅隨機數（易失性，抽樣後記住貼值）。 | Returns a random number between 0 and 1 (volatile—paste values after sampling). | `=RAND()` |
| `RANDBETWEEN` | 隨機整數 | `=RANDBETWEEN(bottom, top)` | 產生指定上下限間嘅隨機整數。 | Returns a random integer between two specified bounds. | `=RANDBETWEEN(1,100)` |
| `STDEV.S` | 樣本標準差 | `=STDEV.S(number1, ...)` | 評估金額或銷售波動程度。 | Calculates sample standard deviation to measure spread/volatility. | `=STDEV.S(D2:D100)` |
| `CORREL` | 相關係數 | `=CORREL(array1, array2)` | 檢查兩組指標（如廣告費 vs 營收）嘅關聯強度（-1 至 +1）。 | Returns the correlation coefficient between two data sets. | `=CORREL(B2:B24,C2:C24)` |
| `PERCENTILE.INC` | 百分位數 | `=PERCENTILE.INC(array, k)` | 找出前 90%/95% 異常大額交易門檻。 | Returns the k-th percentile value in a range. | `=PERCENTILE.INC(D2:D1000,0.95)` |

## 四、財務與會計（Financial）（15 項）

| 函數 / 錯誤碼 | 中文名 | 語法 (Syntax) | 中文用途 | English Usage | 範例 (Example) |
| --- | --- | --- | --- | --- | --- |
| `PMT` | 每期定額還款 | `=PMT(rate, nper, pv, [fv], [type])` | 計算貸款/IFRS 16 租賃每期還款總額（本金+利息）。 | Calculates periodic payment for a loan or lease based on constant payments and rate. | `=-PMT(5%/12,60,500000)` |
| `PPMT` | 每期償還本金 | `=PPMT(rate, per, nper, pv)` | 計算第 per 期供款當中佔幾多係本金。 | Returns the principal portion of a payment for a given period. | `=-PPMT(5%/12,1,60,500000)` |
| `IPMT` | 每期利息支出 | `=IPMT(rate, per, nper, pv)` | 計算第 per 期供款當中佔幾多係利息。 | Returns the interest portion of a payment for a given period. | `=-IPMT(5%/12,1,60,500000)` |
| `PV` | 現值 (Present Value) | `=PV(rate, nper, pmt, [fv], [type])` | 將未來現金流折現回今日價值（IFRS 16 租賃負債初始確認）。 | Calculates the present value of a series of future payments. | `=-PV(5%/12,36,20000)` |
| `FV` | 終值 (Future Value) | `=FV(rate, nper, pmt, [pv], [type])` | 計算複利投資或定存到期總金額。 | Calculates the future value of an investment based on constant rate. | `=-FV(4%/12,12,10000)` |
| `NPV` | 淨現值 | `=NPV(rate, value1, [value2], ...)` | 按折現率計算第 1 期起未來現金流現值（記住期初投入加喺外面）。 | Net present value of future cash flows (add period 0 outflow outside NPV). | `=B1+NPV(8%,C2:C6)` |
| `XNPV` | 不規則日期淨現值 | `=XNPV(rate, values, dates)` | 按實際日期距離精準計算淨現值。 | Calculates NPV for a schedule of irregular cash flow dates. | `=XNPV(8%,B2:B6,A2:A6)` |
| `IRR` | 內部報酬率 | `=IRR(values, [guess])` | 計算定期現金流嘅內部投資回報率。 | Calculates the internal rate of return for periodic cash flows. | `=IRR(B1:B6)` |
| `XIRR` | 不規則日期 IRR | `=XIRR(values, dates, [guess])` | 按實際日期精準計出年化回報率。 | Calculates annualized IRR for irregular cash flow dates. | `=XIRR(B2:B6,A2:A6)` |
| `RATE` | 反推利率 | `=RATE(nper, pmt, pv)` | 由期數、每期供款同本金反推實際利率。 | Calculates the interest rate per period of an annuity. | `=RATE(60,-9436,500000)*12` |
| `NPER` | 反推期數 | `=NPER(rate, pmt, pv)` | 計算還清貸款所需總期數。 | Returns the number of periods required to pay off a loan. | `=NPER(5%/12,-10000,500000)` |
| `SLN` | 直線法折舊 | `=SLN(cost, salvage, life)` | 計算固定資產每期直線折舊額。 | Returns straight-line depreciation for one period. | `=SLN(12000,2000,5)` |
| `DDB` | 雙倍餘額遞減折舊 | `=DDB(cost, salvage, life, period, [factor])` | 計算加速折舊（Double-Declining Balance）。 | Returns depreciation using the double-declining balance method. | `=DDB(12000,2000,5,1)` |
| `DB` | 餘額遞減折舊 | `=DB(cost, salvage, life, period, [month])` | 按固定餘額遞減法計算每期折舊。 | Returns depreciation using the fixed-declining balance method. | `=DB(12000,2000,5,1)` |
| `STOCKHISTORY` | 歷史股價抓取 | `=STOCKHISTORY(stock, start, [end], [interval])` | Excel 365：內建直接拉取公開歷史收市價。 | Retrieves historical stock prices into Excel (Microsoft 365). | `=STOCKHISTORY("0005.HK","2026-01-01","2026-12-31")` |

## 五、日期與時間（Date & Time）（15 項）

| 函數 / 錯誤碼 | 中文名 | 語法 (Syntax) | 中文用途 | English Usage | 範例 (Example) |
| --- | --- | --- | --- | --- | --- |
| `TODAY` | 今日日期 | `=TODAY()` | 回傳當日日期（不含時間，易失性）。 | Returns the current date (volatile, updates daily). | `=TODAY()` |
| `NOW` | 現時日期時間 | `=NOW()` | 回傳當日日期連時間戳記。 | Returns the current date and time (volatile). | `=NOW()` |
| `DATE` | 組成日期 | `=DATE(year, month, day)` | 用年、月、日數字組成真正 Excel 日期（避開地區設定錯亂）。 | Builds a true Excel date from year, month, and day numbers. | `=DATE(2026,12,31)` |
| `YEAR` | 抽取年份 | `=YEAR(serial_number)` | 由日期抽取四位數年份。 | Extracts the year from a date. | `=YEAR(A2)` |
| `MONTH` | 抽取月份 | `=MONTH(serial_number)` | 由日期抽取 1-12 月份。 | Extracts the month (1-12) from a date. | `=MONTH(A2)` |
| `DAY` | 抽取日 | `=DAY(serial_number)` | 由日期抽取 1-31 日號。 | Extracts the day of the month (1-31) from a date. | `=DAY(A2)` |
| `WEEKDAY` | 星期幾 | `=WEEKDAY(serial_number, [return_type])` | return_type=2 時：1=星期一 ... 6=六、7=日（Audit 抽查週末用）。 | Returns day of week (type 2: Mon=1 ... Sat=6, Sun=7). | `=WEEKDAY(A2,2)>5` |
| `WEEKNUM` | 第幾週 | `=WEEKNUM(serial_number, [return_type])` | 計算日期係全年嘅第幾週。 | Returns the week number of the year for a given date. | `=WEEKNUM(A2,2)` |
| `EOMONTH` | 月底日期 | `=EOMONTH(start_date, months)` | 0=本月月底，-1=上月月底，1=下月月底（月結超常用）。 | Returns the last day of the month offset by N months. | `=EOMONTH(A2,0)` |
| `EDATE` | 加減月份 | `=EDATE(start_date, months)` | 計算指定月份前後嘅同一日（合約續約日/到期日）。 | Returns the date that is N months before or after start_date. | `=EDATE(A2,12)` |
| `DATEDIF` | 日期間隔 | `=DATEDIF(start_date, end_date, unit)` | unit 可填 "d"(日)、"m"(月)、"y"(年)。 | Calculates difference between two dates in days ("d"), months ("m"), or years ("y"). | `=DATEDIF(A2,B2,"m")+1` |
| `NETWORKDAYS` | 工作日天數 | `=NETWORKDAYS(start, end, [holidays])` | 扣除週末同自訂公眾假期表，計實際工作天。 | Counts working days between two dates excluding weekends and holidays. | `=NETWORKDAYS(A2,B2,$H$2:$H$20)` |
| `NETWORKDAYS.INTL` | 自訂週末工作日 | `=NETWORKDAYS.INTL(start, end, [weekend], [holidays])` | 可自訂邊幾日係休息日。 | Counts working days with customizable weekend days. | `=NETWORKDAYS.INTL(A2,B2,1,$H$2:$H$20)` |
| `WORKDAY` | 推算工作日 | `=WORKDAY(start_date, days, [holidays])` | 從某日加 N 個工作天後嘅日期（計月結死線）。 | Returns the date N working days after a start date. | `=WORKDAY(EOMONTH(A2,0),5)` |
| `DATEVALUE` | 文字轉日期 | `=DATEVALUE(date_text)` | 將文字日期轉換成真正 Excel 日期序號。 | Converts a date stored as text into an Excel date serial number. | `=DATEVALUE("2026-12-31")` |

## 六、文字處理與正則（Text & Regex）（29 項）

| 函數 / 錯誤碼 | 中文名 | 語法 (Syntax) | 中文用途 | English Usage | 範例 (Example) |
| --- | --- | --- | --- | --- | --- |
| `TRIM` | 清除多餘空格 | `=TRIM(text)` | 移除前後同重複空格（ERP 匯出清理必備）。 | Removes leading, trailing, and extra spaces between words. | `=TRIM(A2)` |
| `CLEAN` | 清除不可見字元 | `=CLEAN(text)` | 移除換行符號等非列印控制字元。 | Removes non-printable characters from text. | `=CLEAN(A2)` |
| `LEFT` | 左邊截字 | `=LEFT(text, [num_chars])` | 由左邊抽取指定字數（如取科目頭 4 碼）。 | Extracts characters from the start (left) of a text string. | `=LEFT(A2,4)` |
| `RIGHT` | 右邊截字 | `=RIGHT(text, [num_chars])` | 由右邊抽取指定字數。 | Extracts characters from the end (right) of a text string. | `=RIGHT(A2,4)` |
| `MID` | 中間截字 | `=MID(text, start_num, num_chars)` | 由指定位置抽取指定長度嘅文字。 | Extracts a substring from the middle of text. | `=MID(A2,5,6)` |
| `LEN` | 計算字元長度 | `=LEN(text)` | 檢查有冇隱藏尾隨空格（長度唔對即係有空格）。 | Returns the number of characters in a text string. | `=LEN(A2)` |
| `FIND` | 搜尋位置（分大小寫） | `=FIND(find_text, within_text, [start])` | 搵字元出現位置，區分大細寫。 | Finds the position of a substring (case-sensitive). | `=FIND("-",A2)` |
| `SEARCH` | 搜尋位置（不分大小寫） | `=SEARCH(find_text, within_text, [start])` | 搵字元出現位置，唔分大細寫且支援萬用字元。 | Finds the position of a substring (case-insensitive, supports wildcards). | `=SEARCH("inv",A2)` |
| `SUBSTITUTE` | 替換指定文字 | `=SUBSTITUTE(text, old, new, [instance])` | 將文字內所有指定字串取代（常配合 CHAR(160) 清網頁空格）。 | Replaces occurrences of specified text with new text. | `=SUBSTITUTE(A2,CHAR(160)," ")` |
| `REPLACE` | 按位置替換文字 | `=REPLACE(old_text, start, num_chars, new)` | 由指定位置起替換 N 個字元。 | Replaces characters at a specific position with new text. | `=REPLACE(A2,1,3,"INV")` |
| `UPPER` | 全部大寫 | `=UPPER(text)` | 統一轉成英文字母大寫。 | Converts all letters in text to uppercase. | `=UPPER(A2)` |
| `LOWER` | 全部小寫 | `=LOWER(text)` | 統一轉成英文字母小寫（如統一 Email）。 | Converts all letters in text to lowercase. | `=LOWER(A2)` |
| `PROPER` | 首字大寫 | `=PROPER(text)` | 每個英文字首字母轉大寫。 | Capitalizes the first letter of each word. | `=PROPER(A2)` |
| `TEXT` | 數字/日期格式化文字 | `=TEXT(value, format_text)` | 將數值或日期轉成指定格式文字（如 yyyy-mm）。 | Formats a number or date as text using a format code. | `=TEXT(A2,"yyyy-mm")` |
| `VALUE` | 文字轉數值 | `=VALUE(text)` | 將看似數字嘅文字轉成真正數值。 | Converts a text string that represents a number to a number. | `=VALUE(A2)` |
| `NUMBERVALUE` | 跨地區文字轉數字 | `=NUMBERVALUE(text, [dec_sep], [group_sep])` | 安全轉換歐美小數點/千分位格式文字。 | Converts text to number in a locale-independent way. | `=NUMBERVALUE("1,234.56",".",",")` |
| `CONCAT` | 合併文字 | `=CONCAT(text1, ...)` | 將多個文字或儲存格合併成一句。 | Combines text from multiple ranges or strings. | `=CONCAT(A2,"-",B2)` |
| `TEXTJOIN` | 分隔符連接文字 | `=TEXTJOIN(delim, ignore_empty, text1, ...)` | 用逗號等分隔符連接多格並自動跳過空白格。 | Joins text strings with a delimiter, optionally skipping blanks. | `=TEXTJOIN(", ",TRUE,A2:A10)` |
| `TEXTSPLIT` | 按分隔符拆格 | `=TEXTSPLIT(text, col_delim, [row_delim])` | Excel 365：一條公式將文字拆分落隔鄰多格。 | Splits text into multiple cells by delimiter (Excel 365). | `=TEXTSPLIT(A2,",")` |
| `CHAR` | 數字轉字元 | `=CHAR(number)` | CHAR(160) 即網頁複製常見嘅不間斷空格。 | Returns the character specified by code number (e.g., CHAR(160)). | `=CHAR(160)` |
| `CODE` | 字元轉數字碼 | `=CODE(text)` | 查出隱藏怪字元係幾號編碼。 | Returns the numeric ASCII/ANSI code for the first character. | `=CODE(RIGHT(A2,1))` |
| `REPT` | 重複文字 | `=REPT(text, number_times)` | 重複字元指定次數（可做迷你橫條圖或補零）。 | Repeats text a given number of times. | `=REPT("█",INT(D2/1000))` |
| `TEXTBEFORE` | 分隔符之前文字 | `=TEXTBEFORE(text, delimiter, [instance_num])` | Excel 2024：抽出分隔符（如 `-` / 空格）前面嘅文字。 | Returns text occurring before a given delimiter (Excel 2024/365). | `=TEXTBEFORE(A2,"-")` |
| `TEXTAFTER` | 分隔符之後文字 | `=TEXTAFTER(text, delimiter, [instance_num])` | Excel 2024：抽出分隔符後面嘅文字（如單據編號後綴）。 | Returns text occurring after a given delimiter (Excel 2024/365). | `=TEXTAFTER(A2,"-")` |
| `VALUETOTEXT` | 數值轉文字顯示 | `=VALUETOTEXT(value, [format])` | Excel 2024：將數值/邏輯/錯誤轉成文字（format=1 保留引號）。 | Converts any value into text representation (Excel 2024/365). | `=VALUETOTEXT(A2,0)` |
| `ARRAYTOTEXT` | 陣列轉文字清單 | `=ARRAYTOTEXT(array, [format])` | Excel 2024：將成個範圍轉成逗號分隔文字。 | Converts an array/range into a delimited text string (Excel 2024/365). | `=ARRAYTOTEXT(A2:A5,0)` |
| `REGEXTEST` | 正則匹配檢查 | `=REGEXTEST(text, pattern, [case_sensitivity])` | Excel 365/新版：檢查文字有冇符合 Regex 格式（如電郵/發票號）。 | Tests whether text matches a regular expression pattern. | `=REGEXTEST(A2,"^INV-\d{4}$")` |
| `REGEXEXTRACT` | 正則提取文字 | `=REGEXEXTRACT(text, pattern, [return_mode])` | Excel 365/新版：用 Regex 直接從混亂摘要抽出發票號或金額。 | Extracts substrings matching a regex pattern. | `=REGEXEXTRACT(A2,"INV-\d+")` |
| `REGEXREPLACE` | 正則取代文字 | `=REGEXREPLACE(text, pattern, replacement)` | Excel 365/新版：用 Regex 批量清理怪字元或格式。 | Replaces substrings matching a regex pattern. | `=REGEXREPLACE(A2,"[^0-9.]","")` |

## 七、動態陣列（Excel 2024 / 365）（20 項）

| 函數 / 錯誤碼 | 中文名 | 語法 (Syntax) | 中文用途 | English Usage | 範例 (Example) |
| --- | --- | --- | --- | --- | --- |
| `UNIQUE` | 動態去重清單 | `=UNIQUE(array, [by_col], [exactly_once])` | 自動列出範圍內唯一值（供應商/客戶名單超好用）。 | Returns a list of unique values from a range (Excel 365). | `=UNIQUE(A2:A1000)` |
| `FILTER` | 動態篩選 | `=FILTER(array, include, [if_empty])` | 按條件動態抽出符合嘅所有資料列。 | Filters a range based on criteria you define (Excel 365). | `=FILTER(A2:D1000,D2:D1000>10000,"無")` |
| `SORT` | 動態排序 | `=SORT(array, [sort_idx], [sort_order])` | 將結果自動按升序(1)或降序(-1)排序。 | Sorts the contents of a range or array (Excel 365). | `=SORT(A2:D100,4,-1)` |
| `SORTBY` | 按另一欄動態排序 | `=SORTBY(array, by_array, [order])` | 根據另一個欄位數值排序輸出結果。 | Sorts a range based on values in another range (Excel 365). | `=SORTBY(A2:B100,D2:D100,-1)` |
| `SEQUENCE` | 產生數字序列 | `=SEQUENCE(rows, [cols], [start], [step])` | 自動產生 1, 2, 3... 或連續月份序列。 | Generates a sequence of sequential numbers (Excel 365). | `=SEQUENCE(12,1,1,1)` |
| `VSTACK` | 垂直堆疊多表 | `=VSTACK(array1, [array2], ...)` | 唔開 VBA 直接將幾張相同欄位工作表疊成一張總表。 | Vertically appends multiple ranges into one array (Excel 365). | `=VSTACK(Jan!A2:D50,Feb!A2:D50)` |
| `HSTACK` | 水平並排多表 | `=HSTACK(array1, [array2], ...)` | 將多個欄位區域左右並排組合。 | Horizontally combines multiple ranges side by side (Excel 365). | `=HSTACK(A2:A50,D2:D50)` |
| `TAKE` | 取頭/尾 N 行 | `=TAKE(array, rows, [cols])` | 快速取出前 10 行或最後 5 行。 | Returns a specified number of rows or columns from start/end (365). | `=TAKE(SORT(A2:D100,4,-1),10)` |
| `DROP` | 跳過頭/尾 N 行 | `=DROP(array, rows, [cols])` | 自動去掉標題列或合計列。 | Excludes a specified number of rows or columns (365). | `=DROP(A1:D100,1)` |
| `WRAPROWS` | 單行折成多行 | `=WRAPROWS(vector, wrap_count, [pad])` | 將長直列按每 N 格換行排成表格。 | Wraps a 1D range into rows of fixed width (365). | `=WRAPROWS(A1:A12,3)` |
| `TOCOL` | 多欄攤平成單欄 | `=TOCOL(array, [ignore])` | 將成個二維表格壓平變成一欄清單。 | Flattens a 2D array into a single column (365). | `=TOCOL(A1:C10,1)` |
| `GROUPBY` | 公式版樞紐分組 | `=GROUPBY(row_fields, values, function, [headers], [total_depth])` | Excel 365/新版：唔開 PivotTable 直接用公式做分組加總同總計。 | Groups and aggregates data by row fields like a dynamic PivotTable. | `=GROUPBY(B2:B100,D2:D100,SUM,3,1)` |
| `PIVOTBY` | 公式版交叉樞紐表 | `=PIVOTBY(row_fields, col_fields, values, function)` | Excel 365/新版：一條公式直接出「部門 x 月份」交叉樞紐表。 | Creates a live 2D cross-tab summary using a single formula. | `=PIVOTBY(B2:B100,A2:A100,D2:D100,SUM)` |
| `PERCENTOF` | 佔總額百分比 | `=PERCENTOF(data_subset, data_all)` | Excel 365/新版：快速計出子集佔全體總額百分比。 | Calculates the percentage a subset represents of a total. | `=PERCENTOF(D2:D10,D2:D100)` |
| `EXPAND` | 擴展陣列大小 | `=EXPAND(array, rows, [cols], [pad_with])` | Excel 2024：將陣列補齊至指定行列數。 | Expands an array to specified rows/columns with optional padding (2024). | `=EXPAND(A1:B3,5,2,"")` |
| `CHOOSEROWS` | 挑選指定幾行 | `=CHOOSEROWS(array, row_num1, ...)` | Excel 2024：只抽出第 1, 3, -1（最後）行。 | Extracts specified rows from an array (negative = from end, 2024). | `=CHOOSEROWS(A1:D20,1,-1)` |
| `CHOOSECOLS` | 挑選指定幾欄 | `=CHOOSECOLS(array, col_num1, ...)` | Excel 2024：只抽出需要嘅幾欄並自由重排順序。 | Extracts and reorders specified columns from an array (2024). | `=CHOOSECOLS(A1:F100,1,4,2)` |
| `WRAPCOLS` | 單欄折成多欄 | `=WRAPCOLS(vector, wrap_count, [pad])` | Excel 2024：將長清單按每 N 格換成下一欄。 | Wraps a 1D range into columns of fixed height (2024). | `=WRAPCOLS(A1:A12,4)` |
| `TOROW` | 多行攤平成單行 | `=TOROW(array, [ignore])` | Excel 2024：將成個範圍壓平變成橫向一行（ignore=1 略過空格）。 | Flattens an array into a single horizontal row (2024). | `=TOROW(A1:C5,1)` |
| `RANDARRAY` | 隨機數字陣列 | `=RANDARRAY([rows], [cols], [min], [max], [whole])` | Excel 2024：一次過產生指定大小嘅隨機樣本表。 | Generates an array of random numbers or integers (2024). | `=RANDARRAY(10,1,1,100,TRUE)` |

## 八、常見錯誤碼速查（Error Codes）（8 項）

| 函數 / 錯誤碼 | 中文名 | 語法 (Syntax) | 中文用途 | English Usage | 範例 (Example) |
| --- | --- | --- | --- | --- | --- |
| `#N/A` | 找不到值 | `VLOOKUP / XLOOKUP / MATCH` | 查詢值唔存在，或有前後空格/文字數字型態唔同。 | Value not found. Often caused by trailing spaces or text vs number mismatch. | `用 TRIM()/CLEAN() 同 VALUE() 檢查，或包 IFNA()` |
| `#REF!` | 參照失效 | `刪除咗被引用嘅行/列/工作表` | 原本公式引用嘅格已經被刪走，必須修復參照。 | Invalid cell reference—usually caused by deleting referenced rows/sheets. | `用 store/excel/scan_formula_errors.py 批量搵出` |
| `#DIV/0!` | 除以零 | `=A2/B2 (B2=0 或空白)` | 分母係 0 或者空白格，常見於毛利率/YoY 百分比。 | Division by zero or blank cell (common in margin/% formulas). | `=IFERROR((B2-C2)/B2,0)` |
| `#VALUE!` | 型態錯誤 | `文字同數字做加減乘除` | 某格睇落係數字但其實係文字（或有空格）。 | Wrong data type in operation (e.g., adding text to a number). | `用 ISNUMBER() 檢查或 VALUE() 轉換` |
| `#NAME?` | 函數名拼錯 | `打錯公式名或舊版唔支援 365 函數` | 例如舊版 Excel 開到 XLOOKUP / TEXTJOIN / IFS。 | Unrecognized function name or missing quotes around text. | `改用 INDEX/MATCH 或檢查引號` |
| `#NUM!` | 數值無效 | `IRR 唔收斂 / 負數開方` | 計算結果超出 Excel 數值範圍或財務公式無解。 | Invalid numeric value (e.g., IRR cannot converge or square root of negative). | `幫 IRR 加上 guess 參數或檢查正負號` |
| `#SPILL!` | 動態溢出受阻 | `Excel 365 陣列結果範圍有阻擋` | UNIQUE / FILTER 輸出格下面已經有舊資料擋住。 | Dynamic array output blocked by existing data in spill range. | `清走公式下方/右方嘅舊資料` |
| `#CALC!` | 陣列計算錯誤 | `FILTER 找不到任何符合資料` | 動態陣列公式產生咗空陣列。 | Calculation error in dynamic array (e.g., empty FILTER result). | `加上第三參數 if_empty：=FILTER(...,"無")` |
