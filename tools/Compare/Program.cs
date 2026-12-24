using System.Diagnostics;
using System.Drawing;
using System.Net.Http.Json;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

// 同一份 docx 比對：A 舊作法（Word 全選複製、貼上）、B InsertFile、C 簽名檔模擬。
// 只開視窗、不寄出，截圖後不存檔關閉。與 helper 一樣用 late binding。
class Program
{
    static string evidence;
    static readonly StringBuilder report = new();

    static void Say(string s) { Console.WriteLine(s); report.AppendLine(s); File.WriteAllText(Path.Combine(evidence, "compare.txt"), report.ToString(), Encoding.UTF8); }

    [STAThread]
    static int Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        SetProcessDPIAware();
        evidence = args[0];
        if (Process.GetProcessesByName("WINWORD").Length > 0)
        {
            Console.WriteLine("偵測到 Word 正在執行，請先存檔並關閉 Word 再執行");
            return 1;
        }
        Say($"compare {DateTime.Now:s}");

        using var http = new HttpClient { BaseAddress = new Uri("http://localhost:5080") };
        var token = Regex.Match(http.GetStringAsync("/").Result, @"t=([0-9a-f]{32})").Groups[1].Value;
        var data = http.PostAsync($"/api/tickets/{token}/redeem", null).Result.Content.ReadFromJsonAsync<JsonElement>().Result;
        var docx = Path.Combine(evidence, "compare.docx");
        File.WriteAllBytes(docx, data.GetProperty("docx").GetBytesFromBase64());

        dynamic outlook = Activator.CreateInstance(Type.GetTypeFromProgID("Outlook.Application"));
        Say($"Outlook 版本={(string)outlook.Version}");

        dynamic NewMail(string label)
        {
            dynamic m = outlook.CreateItem(0);
            m.Subject = "訂單 A-1001 " + label;
            m.BodyFormat = 2;
            return m;
        }

        // 每封做完立刻量測、截圖、關閉，避免視窗互相干擾
        void Finish(dynamic mail, string label)
        {
            dynamic inspector = mail.GetInspector;
            inspector.WindowState = 2; // olNormalWindow
            inspector.Width = 1100;
            inspector.Height = 800;
            inspector.Activate();
            Thread.Sleep(2000);
            Say($"[{label}]");
            Say(Metrics(inspector.WordEditor));
            Say($"  附件數={(int)mail.Attachments.Count}");
            Capture((string)mail.Subject, $"compare-{label}.png");
            File.WriteAllText(Path.Combine(evidence, $"compare-{label}.html"), (string)mail.HTMLBody, Encoding.UTF8);
            mail.Close(1); // olDiscard
        }

        // A：以 Range.Paste 代替舊系統的 SendKeys ^v
        dynamic word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        try
        {
            Say($"Word 版本={(string)word.Version}");
            word.Visible = true;
            dynamic doc = word.Documents.Open(docx, false, true);
            word.Selection.WholeStory();
            word.Selection.Copy();
            dynamic a = NewMail("A-copy-paste");
            a.HTMLBody = "";
            a.Display(false);
            Thread.Sleep(3000);
            a.GetInspector.WordEditor.Range().Paste();
            doc.Close(false);
            Finish(a, "A-copy-paste");
        }
        finally { word.Quit(false); }

        dynamic b = NewMail("B-insertfile");
        b.Display(false);
        Thread.Sleep(1000);
        b.GetInspector.WordEditor.Range(0, 0).InsertFile(docx, "", false, false, false);
        Finish(b, "B-insertfile");

        dynamic c = NewMail("C-signature");
        c.Display(false);
        Thread.Sleep(1000);
        c.GetInspector.WordEditor.Range(0, 0).InsertAfter("SIGNATURE-MARK");
        c.GetInspector.WordEditor.Range(0, 0).InsertFile(docx, "", false, false, false);
        Finish(c, "C-signature");

        var signatures = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Microsoft", "Signatures");
        Say($"本機簽名檔資料夾存在={Directory.Exists(signatures)}");
        return 0;
    }

    static string Metrics(dynamic editor)
    {
        string text = editor.Content.Text;
        int tables = editor.Tables.Count;
        var s = new StringBuilder($"  表格數={tables} 內嵌圖形數={(int)editor.InlineShapes.Count} 含簽名模擬字串={text.Contains("SIGNATURE-MARK")}");
        if (text.Contains("SIGNATURE-MARK")) s.Append($" 簽名在最後={text.TrimEnd().EndsWith("SIGNATURE-MARK")}");
        if (tables > 0)
        {
            dynamic t = editor.Tables.Item(1);
            dynamic cell = t.Cell(1, 1);
            s.Append($" 列={(int)t.Rows.Count} 欄={(int)t.Columns.Count} 外框線寬={(int)t.Borders.Item(-1).LineWidth} 內框線型={(int)t.Borders.Item(-6).LineStyle}");
            s.Append($" 表頭底色={(int)cell.Shading.BackgroundPatternColor} 表頭粗體={(int)cell.Range.Font.Bold} 中文字型={(string)cell.Range.Font.NameFarEast} 字級={(float)cell.Range.Font.Size}");
        }
        dynamic first = editor.Paragraphs.Item(1);
        s.Append($"\n  首段粗體={(int)first.Range.Font.Bold} 字級={(float)first.Range.Font.Size} 對齊={(int)first.Alignment} 段落數={(int)editor.Paragraphs.Count}");
        return s.ToString();
    }

    // 只截指定標題開頭的那一個視窗
    static void Capture(string titlePrefix, string name)
    {
        var found = IntPtr.Zero;
        EnumWindows((h, _) =>
        {
            var title = new StringBuilder(512);
            GetWindowText(h, title, 512);
            if (!IsWindowVisible(h) || !title.ToString().StartsWith(titlePrefix)) return true;
            found = h;
            return false;
        }, IntPtr.Zero);
        if (found == IntPtr.Zero) { Say($"  找不到視窗「{titlePrefix}」，沒有截圖"); return; }
        GetWindowRect(found, out var r);
        using var bitmap = new Bitmap(r.Right - r.Left, r.Bottom - r.Top);
        using (var g = Graphics.FromImage(bitmap))
        {
            var dc = g.GetHdc();
            PrintWindow(found, dc, 2);
            g.ReleaseHdc(dc);
        }
        var path = Path.Combine(evidence, name);
        bitmap.Save(path);
        Say($"  截圖 {path}");
    }

    delegate bool EnumProc(IntPtr h, IntPtr l);
    [StructLayout(LayoutKind.Sequential)] struct Rect { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc proc, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out Rect r);
    [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr h, IntPtr dc, uint flags);
    [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
}
