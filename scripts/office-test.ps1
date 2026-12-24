# 由使用者本人執行的 Office／登錄檔測試。用法：office-test.ps1 <register|mail|compare|unregister>
#   register   建置 helper、啟動測試伺服器、在 HKCU 註冊 mailhelper://
#   mail       跑 helper 開一封測試郵件，核對欄位、截圖、驗代碼重用被拒（Outlook 開著、關著各跑一次）
#   compare    同一份 docx：舊作法（Word 複製貼上）對 InsertFile，並模擬簽名檔（會覆蓋剪貼簿）
#   unregister 解除註冊並停掉測試伺服器
# 驗收 1（瀏覽器叫起）腳本沒有涵蓋，mail 是直接執行 exe。register 之後手動做：
#   Chrome、Edge 各開 http://localhost:5080 點連結，截首次確認提示；有「一律允許」就勾，重新整理再點，記錄提示是否還出現。
# 只開郵件視窗、不寄出；只關閉主旨為測試資料（訂單 A-1001）的視窗，且不存檔。
param([Parameter(Mandatory)][ValidateSet('register','mail','compare','unregister')][string]$Step, [string]$Sub)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$root = Split-Path $PSScriptRoot
$evidence = Join-Path $root 'docs\evidence'
if ($Sub) { $evidence = Join-Path $evidence $Sub }   # 另存子資料夾，不蓋掉先前證據
$exe = Join-Path $root 'src\Helper\bin\Release\net8.0-windows\mailhelper.exe'
$base = 'http://localhost:5080'
$key = 'HKCU:\Software\Classes\mailhelper'
$testSubject = '訂單 A-1001*'
New-Item -ItemType Directory -Force $evidence | Out-Null
$report = Join-Path $evidence "$Step.txt"

function Say($text) { Write-Host $text; Add-Content -Path $report -Value $text -Encoding UTF8 }

function Test-Server { try { Invoke-WebRequest $base -UseBasicParsing -TimeoutSec 2 | Out-Null; $true } catch { $false } }

function Start-Server {
    if (Test-Server) { return }
    dotnet build (Join-Path $root 'src\Server') -nologo -v q | Out-Host
    if ($LASTEXITCODE) { throw '伺服器建置失敗' }
    $dll = Join-Path $root 'src\Server\bin\Debug\net8.0\Server.dll'
    $p = Start-Process dotnet -ArgumentList "`"$dll`"" -WorkingDirectory (Join-Path $root 'src\Server') -WindowStyle Hidden -PassThru
    Set-Content (Join-Path $evidence 'server.pid') $p.Id
    for ($i = 0; $i -lt 30 -and -not (Test-Server); $i++) { Start-Sleep 1 }
    if (-not (Test-Server)) { throw '伺服器起不來' }
}

function New-Token {
    $page = (Invoke-WebRequest $base -UseBasicParsing).Content
    [regex]::Match($page, 'mailhelper://open\?t=([0-9a-f]{32})').Groups[1].Value
}

Add-Type -AssemblyName System.Drawing
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public static class Win {
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [StructLayout(LayoutKind.Sequential)] public struct Rect { public int L, T, R, B; }
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc p, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out Rect r);
    [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint flags);
    public static IntPtr Find(string prefix) {
        IntPtr found = IntPtr.Zero;
        EnumWindows((h, l) => { var s = new StringBuilder(512); GetWindowText(h, s, 512);
            if (IsWindowVisible(h) && s.ToString().StartsWith(prefix)) { found = h; return false; } return true; }, IntPtr.Zero);
        return found;
    }
}
'@

# 只截指定標題開頭的那一個視窗，不截整個桌面
function Save-Window($titlePrefix, $name) {
    $h = [Win]::Find($titlePrefix)
    if ($h -eq [IntPtr]::Zero) { Say "  找不到視窗「$titlePrefix」，沒有截圖"; return }
    $r = New-Object Win+Rect
    [Win]::GetWindowRect($h, [ref]$r) | Out-Null
    $bmp = New-Object Drawing.Bitmap ($r.R - $r.L), ($r.B - $r.T)
    $g = [Drawing.Graphics]::FromImage($bmp)
    $dc = $g.GetHdc(); [Win]::PrintWindow($h, $dc, 2) | Out-Null; $g.ReleaseHdc($dc)
    $path = Join-Path $evidence $name
    $bmp.Save($path); $g.Dispose(); $bmp.Dispose()
    Say "  截圖 $path"
}

function Set-Size($mail) { $i = $mail.GetInspector; $i.WindowState = 2; $i.Width = 1100; $i.Height = 800 }

function Get-Metrics($editor) {
    $out = "  表格數=$($editor.Tables.Count) 含簽名模擬字串=$($editor.Content.Text.Contains('SIGNATURE-MARK'))"
    if ($editor.Tables.Count -gt 0) {
        $t = $editor.Tables.Item(1)
        $c = $t.Cell(1, 1)
        $out += " 列=$($t.Rows.Count) 欄=$($t.Columns.Count) 外框線寬=$($t.Borders.Item(-1).LineWidth) 內框線型=$($t.Borders.Item(-6).LineStyle)"
        $out += " 表頭底色=$($c.Shading.BackgroundPatternColor) 表頭粗體=$($c.Range.Font.Bold) 中文字型=$($c.Range.Font.NameFarEast) 字級=$($c.Range.Font.Size)"
    }
    $first = $editor.Paragraphs.Item(1)
    "$out`n  首段粗體=$($first.Range.Font.Bold) 字級=$($first.Range.Font.Size) 對齊=$($first.Alignment)"
}

if ($Step -eq 'register') {
    Set-Content $report "register $(Get-Date -Format s)" -Encoding UTF8
    dotnet build (Join-Path $root 'src\Helper') -c Release -nologo -v q
    if ($LASTEXITCODE) { throw 'helper 建置失敗' }
    New-Item "$key\shell\open\command" -Force | Out-Null
    Set-Item $key 'URL:mailhelper Protocol'
    Set-ItemProperty $key -Name 'URL Protocol' -Value ''
    Set-Item "$key\shell\open\command" "`"$exe`" `"%1`""
    Say "已註冊：$((Get-Item "$key\shell\open\command").GetValue(''))"
    Start-Server
    Say "伺服器 $base 已啟動"
}

if ($Step -eq 'mail') {
    # 要在碰任何 Outlook COM 之前判斷，否則會把 Outlook 叫起來
    $state = if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) { 'outlook-open' } else { 'outlook-closed' }
    $report = Join-Path $evidence "mail-$state.txt"
    Set-Content $report "mail $(Get-Date -Format s) 狀態=$state" -Encoding UTF8
    if (-not (Test-Path $exe)) { throw '請先執行 register' }
    Start-Server
    $token = New-Token
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $p = Start-Process $exe -ArgumentList "mailhelper://open?t=$token" -PassThru
    if (-not $p.WaitForExit(90000)) {
        Say 'FAIL helper 90 秒沒結束（可能停在錯誤對話框）'
        Save-Window 'mailhelper' "helper-stuck-$state.png"; $p.Kill(); exit 1
    }
    Say "helper 耗時=$([int]$watch.Elapsed.TotalMilliseconds)ms"
    Start-Sleep 3
    Say "helper 結束 3 秒後 Outlook 仍在執行=$([bool](Get-Process OUTLOOK -ErrorAction SilentlyContinue))"
    $outlook = New-Object -ComObject Outlook.Application
    # 用索引逐一取；管線列舉 COM 集合曾回報 0。只記總數，不記其他郵件的主旨
    Save-Window '訂單 A-1001' "mail-window-$state.png"
    $total = $outlook.Inspectors.Count
    $found = @()
    for ($i = 1; $i -le $total; $i++) {
        $insp = $outlook.Inspectors.Item($i)
        if ($insp.CurrentItem.Subject -like $testSubject) { $found += $insp }
    }
    Say "郵件視窗總數=$total 測試郵件視窗數=$($found.Count)"
    if ($found.Count -gt 0) {
        $mail = $found[0].CurrentItem
        Say "To=$($mail.To)"; Say "CC=$($mail.CC)"; Say "BCC=$($mail.BCC)"; Say "Subject=$($mail.Subject)"
        Say (Get-Metrics $found[0].WordEditor)
        Say "附件數=$($mail.Attachments.Count)"
        Set-Size $mail; Start-Sleep 2
        Save-Window $mail.Subject "mail-$state.png"
        $mail.Close(1)
    }
    # 同一代碼第二次要被拒絕
    $p2 = Start-Process $exe -ArgumentList "mailhelper://open?t=$token" -PassThru
    Start-Sleep 5
    Save-Window 'mailhelper' "token-reuse-$state.png"
    if (-not $p2.HasExited) { $p2.Kill() }
    Say 'helper.log 末 4 行：'
    Get-Content (Join-Path (Split-Path $exe) 'helper.log') -Tail 4 -Encoding UTF8 | ForEach-Object { Say "  $_" }
}

if ($Step -eq 'compare') {
    # PowerShell 在這台無法 early bind Outlook（TYPE_E_LIBNOTREGISTERED），改用與 helper 相同的 late binding 小工具
    Start-Server
    dotnet run --project (Join-Path $root 'tools\Compare') -- $evidence
    if ($LASTEXITCODE) { throw "compare 失敗（exit $LASTEXITCODE）" }
}

if ($Step -eq 'unregister') {
    Set-Content $report "unregister $(Get-Date -Format s)" -Encoding UTF8
    if (Test-Path $key) { Remove-Item $key -Recurse -Force }
    Say "mailhelper 機碼仍存在=$(Test-Path $key)"
    $pidFile = Join-Path $evidence 'server.pid'
    if (Test-Path $pidFile) {
        $p = Get-Process -Id (Get-Content $pidFile) -ErrorAction SilentlyContinue
        if ($p -and $p.ProcessName -eq 'dotnet') { $p.Kill(); Say '測試伺服器已停' }
        Remove-Item $pidFile
    }
}
