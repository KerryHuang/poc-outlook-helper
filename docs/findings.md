# 驗證結果（2026-12-04 ～ 12-07）

環境：Windows 11、Outlook／Word 2010（14.0）、.NET 8。其他 Office 版本未測。

## 結論

做得到。瀏覽器勾過「一律允許」後，點連結約 1 秒就開出郵件。

| 項目 | 結果 |
|---|---|
| Chrome、Edge 叫起 helper | 通過。首次會跳確認，勾「一律允許」後不再出現 |
| 一次性代碼 | 通過。第二次使用回 410；同一代碼並行 8 次只有 1 次成功 |
| 開出郵件 | 通過。Outlook 已開啟 905 ms、未開啟 1086 ms（各量一次） |
| 格式還原 | 範例範本與舊作法（Word 複製貼上）的量測值相同；另以 2 支實際範本比對，文字一致，其中 1 支有 6 段行距小差異 |
| 簽名檔 | Outlook 自動帶出的簽名檔會保留，排在內文之後 |

## 為什麼這樣做

- **不用剪貼簿加 `SendKeys ^v`**：改用 `WordEditor` 的 `Range.InsertFile`，不必等待視窗、不覆蓋使用者的剪貼簿。
- **不用 `mailto:`**：只能帶純文字，放不了表格和格式。
- **不用 `ms-word:`**：只能開啟 Word 文件，叫不起 Outlook。
- **不用 Microsoft Graph／EWS，也不由伺服器直接寄**：目標信箱是 POP3，沒有這些介面，伺服器端也沒有草稿匣；而且使用者要先看過再自己寄出。
- **不用 `.eml`**：使用者要多點一次檔案。
- **不用 localhost 常駐服務**：自訂網址協定不需要常駐程式。

## 踩過的坑

- `InsertFile` 要明確指定 `Attachment=false`，否則 docx 會變成附件、內文空白。
- 維持 late binding。測試機的 Outlook 型別程式庫損壞，PowerShell 呼叫 `CreateItem` 會得到 `TYPE_E_LIBNOTREGISTERED`，late binding 不受影響。
- Word 常把一個記號拆成多個 run，取代時要跨 run 比對。
- `InsertFile` 會丟掉範本「預設段落樣式」的行距。解法是把行距寫到各段落，再從樣式移除。樣式與段落同值時段落設定會被丟掉，這點是由實測推得，沒有找到官方說明。
- 範本拼接用 `altChunk`（`TemplateFiller.Fill` 的 `subTemplates` 參數）。內附範例沒有示範這個功能。
- Outlook 有對話框開著時會拒絕建立郵件，而代碼這時已經用掉，要回網頁重點。

## 未測

- 代碼逾期（程式有檢查，沒有實際等到過期）
- 用 GPO `AutoLaunchProtocolsFromOrigins` 預先放行協定
- 範本內的文字方塊、多頁大表格、合併儲存格
- 收件端在其他郵件軟體或非中文系統上的顯示

## 正式版待辦

- 清掉自動帶出的個人簽名檔，避免與範本署名重複（已決定，helper 尚未實作）
- HTTPS、代碼綁定登入者、清理過期代碼（目前存在記憶體）
- 先確認 Outlook 可以建信再換代碼，或失敗時允許重試
- helper 打包安裝（目前需要 .NET 8 Desktop Runtime）
