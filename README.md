# Quick book

單一 `.exe` 的 Windows 小工具,連到**已開啟的 Excel**,協助 VMB 點位的篩選、找最近點、填寫與移動。
不需要安裝。主要操作目前開啟的 Excel 與剪貼簿;「表單填入」分頁會讀取 Book / 客戶表單 xlsx,並把 Take_Off_No 直接寫回表單檔。

目前版本:**B 1.83**

## 需求
- Windows 10 / 11 (內建 .NET Framework 4.x)
- 桌面版 Microsoft Excel (不支援網頁版、Mac 版)

## 編譯
雙擊 `build.bat`,會使用 Windows 內建的編譯器產生 `Quick_book.exe`,不需另外安裝任何東西。

## 功能
| 分頁 | 說明 |
|---|---|
| 篩選 | 依 VMB Scada Status、Tool Location (可略過) 先篩選並固定篩 Supply Status =「空」(Supply Status 空白也視為「空」);再選 VMB Area (可多選)、GAS Name (可打字篩選),輸入柱位 (例 `6/t`) 找出最近的 10 組閥箱 |
| 自動填寫 | 選擇 VMBStick 決定列 (可打字篩選,或直接輸入 `VMB Code-VMBStick`,例如 `VB0111AAA_50s0-S5`,不必先篩選),填入 DEPT、Source /Tool Code、Tool Chamber、機台柱位、Tool Pressure、Tool Max Flow、EQ(K)、承商排點日期、排點廠商、Supply Status (預設「預排」),管線長度 (差值 + 12~16,取 4 的倍數)、ODD Date 等欄位。可勾選「開Tee」:複製選中列的資料 (不含自動填寫的欄位) 插入指定數量的列 (0、1 會警示),自動填寫的內容填入這些列,VMBStick 為空才依序填 1、2、3…。開Tee 時上方 Tool Chamber 不可填,改由每個 Tee 各自填一格,選中列的 Tool Chamber 固定填 `V.P` |
| 機台點位資訊 | 依機台名稱或機台簡碼/別名篩選,可一次輸入多台 (逗號或換行分隔;名稱內的空白會保留,例如 SCOUT DX),列出 GAS Name 與 `VMB Code-VMBStick` 供複製 |
| (自動填寫) 清除填寫 | 清空 Excel 選取列的自動填寫欄位,Supply Status 改回「空」 |
| 更新點位 | 把來源點位的填寫資料移到另一個點位 (可打字篩選下拉選單),來源清空並將 Supply Status 改回「空」 |

### 氣源點
- `VB0316BB_40s0` 這類為**閥箱**內的點 (S1~S8,有些到 S10 以上),以 VMB Code 為一組
- `[VMB][Submain]Code` 的 `A3-2-C4F8-L20-210m0-02-03` 視為 `210m`,是**單獨氣源點**(不在閥箱內),一個點就是一組

- `A2-SF6-L40-p-01-27` 這類只看單獨的英文字母 (`p`),不看數字;例如柱位 `6/R` 對 `q` 差 10、對 `p` 差 20

### 最近點的算法
- 柱位 `6/t` 換算成 `60t`;`6.5/f`、`(65f0)` 都是 `65f`;VMB Code `VB0316BB_40s0` 換算成 `40s`
- 差值 = 數字差 + 字母差 × 10 (例:`60t` 對 `40s` = 20 + 10 = 30)
- 排序:差值小優先,其次剩餘 Stick 少的閥箱優先,取前 10 組

## 管線長度欄 (只認這兩種標題,整格內容須相同,空白/換行/大小寫不拘)
- `GC→VMB GC→VDB VDB→VMB VMB→VMB Stick→Tool Stick→R.B Stick→V.P Pipe Length(M)`
- `VDB→VMB Stick→Tool Stick→R.B Stick→V.P Pipe Length (M)`

## 欄位標題 (大小寫、空白不拘;支援兩層標題)
| 欄位 | 也可以叫 |
|---|---|
| VMB Code | Take off or VMB、[VMB][Submain]Code |
| VMBStick | Stick |
| Source /Tool Code | EQ Name、Tool Code |
| 機台簡碼 | CLOM、Micap_id |
| VMB Scada Status、Tool Location、VMB Area、GAS Name、Supply Status | (沒有這些欄位時,篩選會略過) |

## 禁用的 VMBStick
`VE`、`V0`、`V1` 禁止使用:不會出現在篩選結果與選項中,不可填寫,也不可作為「更新點位」的目標。

## Mail 資訊 (機台點位資訊分頁下方)
- 選信件類型 (預排信 / 修改信 / 確認信),按「複製標題」「複製內文」「複製收件者」「複製 CC」。
- 資料來源優先順序:目前 Excel 篩選出的機台 (讀 CLOM/Micap_id、機台柱位、ODD Date、DEPT、承商排點日期,Book 檔名取自 Excel 活頁簿名稱;清單選哪一台就用哪一台) → 匯入的表單 → 單線圖。還沒篩選過時,按複製會用表單/單線圖的機台自動去 Excel 找。
- 標題與內文會自動帶入 Micap No.、機台、柱位 (BAY)、ODD、區域、製程;標題的日期是「自動填寫」頁的承商排點日期。
- 收件者與 CC 放在 exe 旁的 `Mail收件者.txt` (個資,已列入 `.gitignore`,不會上傳到 GitHub)。格式見程式第一次執行時產生的範本。

## 自動更新
- 開啟程式時會在背景連到本 repo 的 `version.txt` 檢查新版 (連不上就略過,不打擾)。有新版會先詢問,按「是」才下載 `releases/` 內的新 exe、放在同一個資料夾、自動重開並刪除舊版。
- 有新版時,右下角的版本號會變成紅色「↑ 新版本號」;開啟後 30 秒會再檢查一次,之後每 20 分鐘一次。選過「否」的版本不會再自動跳視窗。
- 點右下角的版本號可立即檢查更新;滑鼠停在上面會顯示上次檢查的結果 (失敗時會顯示原因)。
- 下載後會檢查檔案標頭與版本號是否和 `version.txt` 一致。

## 注意
- 每次篩選會先清除工作表上原有的篩選,再重新套用。
- 未經數位簽章,部分防毒軟體可能誤判。程式會連網檢查更新 (僅讀取本 repo)、讀寫使用者指定的 xlsx,並呼叫 `SetProcessDPIAware` (高 DPI 顯示) 與 Excel COM;不改登錄檔。建議用 `build.bat` 在自己的電腦上以 Windows 內建的編譯器重新編譯,或請資訊人員審查原始碼後放行/簽署。

## 1.84
- 表單填入頁改版:上方 Book + TUMs xlsx;下方 Book + 使用率 xlsx。
- 使用率:依 Book 在「變更說明」新增一列 (Date / Tool Code / Gas Type / Location / Description),並在各使用率分頁的「已使用」加上 port 數。

## 1.85
- Mail 資訊:只匯入 Book (沒有表單/單線圖/Excel 篩選) 時,也會從 Book 讀 Micap (CLOM / Micap ID / MICAP NO.)、柱位、ODD、DEPT、排點日期。

## 1.86
- 氣源點代碼括號寫法 (例 A1-C4F8-L40-m.5-01-13(85m0)) 視為 85/M,計算差值。

## 1.87
- 單線圖同一氣體有多個 TPOC (例 PM3、PM4):自動填寫的 Tool Chamber 先帶 PM3,寫入一次後換 PM4,依序輪流。

## 1.88
- 篩選頁「最近閥箱」右側新增「上10組 / 下10組」按鈕,可翻頁看更多閥箱。

## 1.89
- 最近閥箱翻頁改成標題列右側兩個小箭頭 ▲ ▼。

## 1.89
- 最近閥箱翻頁改成標題列右側兩個小三角形 (▲上10組 / ▼下10組),清單恢復原寬度。

## 1.90
- 閥箱翻頁的 ▲▼ 左移,不超出清單右緣。

## 1.91
- 閥箱翻頁 ▲▼ 再左移約 1 cm。

## 1.92
- 閥箱翻頁 ▲▼ 改成畫出來的三角形,置中於按鈕。

## 1.93
- 修正 1.88~1.92 篩選後最近閥箱清單是空的問題。

## 1.94
- 修正:Book 也有一頁叫「變更說明」,會被誤認成使用率檔。現在使用率檔要有完全相同的分頁名稱才算。

## 1.95
- 使用率:變更說明已有該機台碼時,更新那一列,「已使用」只加上和舊紀錄的差。
- 自動填寫頁的機台碼、排點日期同步到表單填入頁 (A1A2 日期 2026-12-08 格式)。

## 1.96
- 表單填入頁重排:「繪圖表單填入」「使用率表單填入」兩個區塊,說明文字固定 2 行 (滾輪可捲動)。
- 勾選框改成圓形綠色打勾樣式。
