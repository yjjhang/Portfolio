# Portfolio

My own portfolio



MSSQL 資料匯出工具（GUI）功能說明

1\. 工具目的



提供一套給一般使用者操作的 Windows 視窗工具，用於 MSSQL 資料庫查詢與匯出 Excel。

支援兩種使用方式：



一般匯出模式：選目標 → 選起訖時間 → 勾選欄位 → 匯出 Excel



SQL 檔匯出模式：匯入 .sql 檔 → 直接執行查詢 → 匯出 Excel（不需選欄位、不需填時間）



2\. 使用情境



現場/辦公室人員想自行匯出資料，但不會寫 SQL、不想開 SSMS



各單位 IT 提供 .sql 查詢檔，使用者只要匯入即可匯出結果



查詢來源為 MSSQL，輸出為 .xlsx



3\. 系統需求（落地環境）

3.1 必要條件



Windows 作業系統



可連到 MSSQL（網路、IP、Port、防火牆允許）



電腦需安裝任一 SQL Server ODBC Driver（例如 13 / 17 / 18 其中之一）



未安裝將無法連線（程式會連線失敗）



3.2 EXE 版本注意



onedir（資料夾版）：需整包資料夾一起帶走（含 \_internal），不可只複製 exe



4\. 設定檔（targets Excel）



工具透過 Excel 設定檔提供「目標清單」給下拉選單選取，使用者不需要手動輸入連線資訊。



4.1 Excel 建議欄位（範例）



實際以你程式目前使用的欄位名稱為準



Name：下拉顯示名稱（例如：紡二課-早班）



Server：資料庫 IP 或主機名稱



Database：資料庫名稱



User：帳號



Password：密碼



Driver：可空白；空白則使用預設 Driver（若你的程式有預設機制）



Table：資料表名稱，可直接填 dbo.TableName 或 TableName



TimeColumn：時間欄位名稱（用於一般模式的時間區間篩選）



5\. 功能流程

5.1 一般匯出模式（欄位勾選 + 時間區間）



載入 targets Excel



下拉選擇目標（自動帶入 Server/DB/User/PW/Table/TimeColumn）



選擇 start\_time / end\_time



按「確定/下一步」後：



程式連線 MSSQL



讀取指定 Table 的欄位清單



跳出「欄位勾選視窗」（可拖曳移動）



預設全選（代表全欄位匯出）



使用者調整欄位後按確認



程式依選擇欄位 + 時間區間查詢



匯出 Excel 檔案



一般模式輸出檔名



YYYY-MM-DD HHmm\_Data.xlsx（實際格式以程式為準）



輸出位置：使用者指定的輸出資料夾



5.2 SQL 檔匯出模式（匯入 .sql、跳過欄位/時間）

功能描述



提供「匯入 .sql 檔」功能，用於直接執行由 IT/設計者提供的查詢語法，並匯出結果。



流程



勾選「使用 .sql 查詢（略過欄位選擇）」



按「匯入 .sql」選取檔案



按「確定/匯出」



程式：



直接執行 .sql 內容（不解析 start/end time、不進欄位勾選）



只允許 單一結果集（只輸出一份結果）



匯出 Excel



SQL 檔注意事項（工具規範）



允許：DECLARE/SET/CTE/Temp Table/Join/子查詢 等（只要最後回傳結果集）



不允許：同一份 .sql 回傳多個獨立結果集（多段 SELECT）



若有多結果集 → 視為不合格腳本，拒絕匯出



6\. 安全機制（防惡搞）

6.1 禁止危險語法（SQL 檔模式）



為防止使用者匯入惡意 .sql 影響資料庫，程式會在執行前掃描並拒絕含以下關鍵字的 SQL：



INSERT



UPDATE



DELETE



DROP



TRUNCATE



ALTER



MERGE



EXEC / EXECUTE



CREATE



若偵測到上述語法，視為不合格 SQL，拒絕執行。



註：此為程式端第二道防線；若公司規範允許，仍建議 DB 帳號權限設計為唯讀（更安全）。



7\. 錯誤處理與訊息

7.1 SQL 檔模式（統一錯誤訊息）



以下情況皆顯示同一訊息：



「請檢查sql語法是否有誤!!」



包含：



SQL 語法錯誤 / 執行失敗



使用禁止語法（INSERT/UPDATE/…）



無結果集（沒有回傳任何可匯出的查詢結果）



多結果集（同一檔案回傳多個結果）



（詳細錯誤會保留在程式 log 視窗供管理者查核）



8\. 輸出內容



Excel .xlsx



欄位順序：依勾選順序（或依查詢結果欄位順序）



檔名：YYYY-MM-DD HHmm\_Data.xlsx（依程式實作）



匯出路徑：使用者指定的資料夾



9\. 發佈與打包說明（EXE）

9.1 建議打包方式



建議使用 onedir（資料夾版）較穩定。



常用指令（保留 tkcalendar）：



pyinstaller --noconfirm --windowed --collect-all tkcalendar --collect-data babel mssql\_export\_gui_1.py



9.2 落地交付



請交付 dist\\mssql\_export\_gui_\1\\ 整包資料夾（不可只拿 exe）



targets.xlsx 建議與 exe 同資料夾放置（或由 UI 選取）



10\. 版本紀錄（建議你放 GitHub）



v1：一般匯出模式（時間區間 + 欄位勾選）



v2：新增 SQL 檔匯入模式（略過欄位/時間）



v3：SQL 檔安全稽核（禁止危險語法 + 單一結果集限制 + 統一錯誤訊息）

