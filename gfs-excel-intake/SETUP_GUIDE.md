# GFS Base Clinical Intake — Route 2 Setup Guide (Offline Excel VBA + Power Query)

呢套做法 **完全唔使裝額外軟件、唔使連外網、亦唔使寫 Python / Node**，只靠部門 Windows 電腦原本已經有嘅 **Microsoft Excel**：
- **Crew 端 (`GFS_Base_Intake.xlsm`)**：Kiosk 極簡介面（掃 QR → 入 Initials + Case No. → 撳 `SUBMIT RECORD` → 自動清空），睇唔到其他人或過往紀錄。
- **授權人端 (`GFS_Master_Database.xlsx`)**：一開大 Excel 就自動從資料夾合併所有新紀錄，可直接用 PivotTable / 圖表分析。

---

## 第一部分：建立基地掃碼 Excel (`GFS_Base_Intake.xlsm`)（只需做一次）

1. 喺 Windows 電腦開一個全新空白 Excel 檔案。
2. 按 **`Alt + F11`** 打開 VBA 編輯器。
3. 頂部選單按 **`File` → `Import File...`**，揀選 **`GFS_Intake_Macro.bas`** → 按 Open。
4. 關掉 VBA 編輯器（或返回 Excel 主視窗），按 **`Alt + F8`** 打開巨集清單：
   - 揀 **`SetupIntakeSheet`** → 按 **`Run`**。
   - 畫面會自動建立 **`Intake`**（掃碼表單）同 **`Config`**（輸出路徑設定）兩張工作表。
5. 將檔案存成 **Excel Macro-Enabled Workbook (`.xlsm`)**，例如：`GFS_Base_Intake.xlsm`。
6. **（可選）設定內聯網共享資料夾**：
   - 打開 `Config` 工作表，喺 `B2` 填入共用資料夾路徑（例如：`\\ServerName\Share\GFS_Intake_CSVs\`）。
   - 如果 `B2` 留空，就會自動存入 `GFS_Base_Intake.xlsm` 同層嘅 `GFS_Intake_CSVs\` 資料夾。
7. **即場測試（未有條碼槍都試到）**：
   - 按 **`Alt + F8`** → 揀 **`TestWithSampleQR`** → 按 **`Run`**，C5/C7/C9/C11 會自動填入一單測試資料。
   - 撳綠色 **`SUBMIT RECORD`** 掣，睇下有冇出現綠色 `Submitted GFS-TEST-001 ...` 提示，並去 `GFS_Intake_CSVs\` 確認生成咗 `.csv` 檔。

---

## 第二部分：設定授權人專用大 Excel (`GFS_Master_Database.xlsx`)（只需做一次）

> 前提：`GFS_Intake_CSVs\` 資料夾內最少已經有 **1 個 `.csv` 測試檔**。

1. 授權人開一個全新 Excel 檔案（例如存於只有授權人開到嘅資料夾：`GFS_Master_Database.xlsx`）。
2. 頂部選單按：**`Data`（資料）→ `Get Data`（取得資料）→ `From File`（從檔案）→ `From Folder`（從資料夾）**。
3. 揀選 `GFS_Intake_CSVs` 資料夾 → **`Open`**。
4. 彈出清單後，右下角按 **`Combine`（合併）→ `Combine & Load To...`**（或 **`Combine & Load`**）：
   - **File Origin** 確認揀 **`65001: Unicode (UTF-8)`**（中文唔會亂碼）。
   - **Delimiter** 揀 **`Comma`** → 按 **`OK`**。
5. **（建議）防止同一單重覆掃描**：
   - 喺 `Data` → `Queries & Connections` 雙擊打開 Power Query 編輯器 → 右鍵 `CaseNumber` 欄標題 → **`Remove Duplicates`** → `Close & Load`。
6. **設定「一開大 Excel 自動更新」**：
   - 喺 `Queries & Connections` 右鍵條 Query → **`Properties...`** → 勾選 **`Refresh data when opening the file`** → `OK`。

以後只要授權人打開 `GFS_Master_Database.xlsx`，Excel 就會自動將所有新 submit 嘅 `.csv` 併入大表；亦可以即刻喺大表上加 PivotTable（出勤地區統計、CASEVAC/SAR 比例、用藥分析、BLS ROSC 率等）。

---

## 第三部分：日常操作與保安設定建議

1. **條碼槍設定**：
   - 使用 **2D 影像式條碼槍（2D Imager）**，設為 **USB HID Keyboard Mode**（掃完自動加 Enter）。
   - 掃碼前確保 Windows 輸入法處於 **英文（ENG）模式**，避免中文輸入法截走 Base64 字符。
2. **鎖定 Kiosk 畫面（防誤刪公式或按鈕）**：
   - 右鍵 `Config` 工作表分頁 → **`Hide`**（隱藏路徑設定）。
   - 去 `Intake` 工作表 → 頂部 **`Review` → `Protect Sheet`** → 確認只勾選 `Select unlocked cells` → 設定密碼。
   - 咁樣 Crew 只可以點擊同輸入 **`C5 / C7 / C9 / C11`** 四格，改唔到版面或按鈕。
3. **共用資料夾權限隔離**：
   - **`GFS_Intake_CSVs\`**：Crew 帳戶只需 **Write / Create Files（寫入／新增檔案）** 權限，授權人需要 **Read** 權限。
   - **`GFS_Master_Database.xlsx`**：放喺只有授權人有權限讀取嘅資料夾。
