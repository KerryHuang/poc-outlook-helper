# poc-outlook-helper

POC：網頁上點一下，本機的傳統版 Outlook 就開出一封新郵件，收件人、副本、密件副本、主旨都已填好，內文是套好資料的 Word 範本。使用者檢查後自己按傳送。

![Outlook 郵件視窗](docs/images/mail-window.png)

適用情境：通知信功能要從桌面程式搬到 Web，但信箱是 POP3，伺服器端沒有草稿匣，也沒有 Graph／EWS 可用，郵件只能從使用者本機的 Outlook 開出來。

## 運作方式

```
網頁連結 tsquote://open?t=<一次性代碼>
   └─ Windows 依協定註冊啟動 tsquote.exe（src/Helper）
        ├─ 拿代碼向伺服器（src/Server）換回郵件欄位＋套好的 docx
        └─ 用 COM 叫 Outlook 開新郵件，把 docx 插進內文並顯示
```

- **業務邏輯都在伺服器**：資料、套表、收件人、主旨。helper 是通用元件，只負責開信。
- **網址只帶代碼**：代碼 3 分鐘過期、只能用一次。helper 信任的伺服器網址寫死在程式裡，網頁無法指定別台。
- **套表**：伺服器用 OpenXML 取代 `[Y001]` 這類記號；含 `[Table01]` 的表格以第 2 列為樣板逐列複製。伺服器不需要安裝 Office。

## 使用的技術

網頁不能直接操作本機的 Outlook，所以用自訂網址協定叫起一支本機程式，由它透過 COM 指揮 Outlook。這和點會議連結會自動開啟會議軟體是同一種機制。

| 步驟 | 做什麼 | 技術 | 程式 |
|---|---|---|---|
| 1. 點連結 | 網頁產生帶一次性代碼的 `tsquote://` 連結 | ASP.NET Core Minimal API（.NET 8） | `src/Server/Program.cs` |
| 2. 叫起程式 | Windows 查登錄檔，啟動協定對應的程式 | 自訂網址協定（Custom URL Protocol） | `scripts/office-test.ps1` 的 `register` |
| 3. 換資料 | 拿代碼向伺服器換郵件欄位與 docx | HTTP POST＋JSON，docx 以 Base64 傳送 | `src/Helper/Program.cs` |
| 4. 套範本 | 伺服器收到代碼後取代記號、逐列複製表格 | Open XML SDK（`DocumentFormat.OpenXml`） | `src/Server/TemplateFiller.cs` |
| 5. 開信 | 建立郵件、填欄位、顯示視窗 | Outlook COM 自動化，C# `dynamic` late binding | `src/Helper/Program.cs` |
| 6. 放入內文 | 把 docx 插進郵件，保留表格、字型與框線 | Outlook 內建的 Word 編輯器，`Range.InsertFile` | `src/Helper/Program.cs` |

`tsquote` 是本專案自訂的名稱，不是現成套件。註冊協定就是在登錄檔寫入以下內容，之後瀏覽器遇到 `tsquote://` 開頭的網址，Windows 就會執行這支程式，並把整個網址當參數傳入：

```
HKEY_CURRENT_USER\Software\Classes\tsquote
    (預設值)      = URL:tsquote Protocol
    URL Protocol  = （空字串）
    shell\open\command
        (預設值)  = "<路徑>\tsquote.exe" "%1"
```

為什麼不用 `mailto:`、`.eml`、Microsoft Graph 或模擬貼上，見 [`docs/findings.md`](docs/findings.md#為什麼這樣做)。

## 需求

- Windows，已安裝並設定好傳統版 Outlook（新版 Outlook `olk.exe` 沒有 COM，不支援）
- .NET 8 SDK
- PowerShell 7（`pwsh`）
- Python 3（只有跑伺服器端驗收才需要）

## 跑起來

1. 在檔案總管按兩下 **`start.cmd`**。它會建置程式、註冊 `tsquote://` 協定（只寫 HKCU，不需要系統管理員）、在背景啟動伺服器，最後開啟測試頁 <http://localhost:5080>。第一次要下載套件，會久一點。
2. 在測試頁點「**開啟 Outlook 郵件**」，瀏覽器詢問時按「開啟」。Outlook 會跳出一封已填好的新郵件。
3. 要再開一封，先**重新整理網頁**再點，因為每個連結只能用一次。
4. 用完後按兩下 **`stop.cmd`**，解除協定註冊並停掉伺服器。

視窗顯示 `Press any key to continue`（請按任意鍵繼續）時，按任意鍵就會關閉。`start.cmd` 的視窗關掉後，伺服器仍會在背景執行，直到跑 `stop.cmd` 或重新開機。重新開機後協定註冊還在，再跑一次 `start.cmd` 就能用。

<details>
<summary>不用 .cmd，改在 pwsh 手動執行</summary>

```powershell
.\scripts\office-test.ps1 register
start http://localhost:5080
.\scripts\office-test.ps1 unregister
```

</details>

資料都是假的，收件人一律是 `example.com`，程式只開視窗、不會寄出。

| 狀況 | 處理 |
|---|---|
| 「代碼已過期或用過」 | 重新整理網頁再點 |
| 「有對話方塊已開啟。請先關閉後再試一次」 | 關掉 Outlook 的對話框，重新整理網頁再點 |
| 點了沒反應 | 確認跑過 `start.cmd`；看 `src/Helper/bin/Release/net8.0-windows/helper.log` |
| `start.cmd` 顯示 `PowerShell 7 not found` | 執行 `winget install Microsoft.PowerShell`，再重跑 |
| 出現「找不到傳統版 Outlook」 | 這台沒有傳統版 Outlook，無法使用 |

換成自己的範本（範例資料是 7 欄表格，範本的 `[Table01]` 表格欄數要相同）。先跑 `stop.cmd`，用下面的指令啟動伺服器，再跑 `start.cmd`，它會沿用已在執行的伺服器。用完在這個視窗按 Ctrl+C 停掉：

```powershell
dotnet run --project src/Server -- --Template C:\path\to\template.docx
```

## 測試

```powershell
# 伺服器端（不碰 Office）：先在另一個視窗啟動 dotnet run --project src/Server
python scripts/test-server.py

# 直接跑 helper 開一封信，記錄欄位並截圖（要先跑 start.cmd）
.\scripts\office-test.ps1 mail

# 比對「Word 複製貼上」與 InsertFile 的格式（要先關閉 Word；會覆蓋剪貼簿）
.\scripts\office-test.ps1 compare
```

紀錄與截圖寫到 `docs/evidence/`（不進版控）。

## 結構

| 路徑 | 內容 |
|---|---|
| `start.cmd`、`stop.cmd` | 一鍵啟動、一鍵收掉 |
| `src/Server` | 測試網頁、一次性代碼、OpenXML 套表。範例範本不存在時會自動產生 |
| `src/Helper` | `tsquote.exe`，late binding 操作 Outlook |
| `tools/Compare` | 格式比對工具，由 `office-test.ps1 compare` 呼叫 |
| `scripts` | 註冊／測試腳本 |
| `docs/findings.md` | 驗證結果、踩過的坑、正式版待辦 |
