using System.Collections.Concurrent;
using System.Security.Cryptography;

var builder = WebApplication.CreateBuilder(args);
builder.WebHost.UseUrls("http://localhost:5080");
var app = builder.Build();


// 可用 --Template <路徑> 換成其他範本；沒給就用範例範本
var template = app.Configuration["Template"] ?? Path.Combine(app.Environment.ContentRootPath, "templates", "order-sample.docx");
var tickets = new ConcurrentDictionary<string, DateTime>(); // token -> 到期時間
if (!File.Exists(template)) SampleTemplate.Create(template);
var ttl = TimeSpan.FromMinutes(app.Configuration.GetValue("TicketMinutes", 3.0));

app.MapGet("/", () =>
{
    var token = Convert.ToHexString(RandomNumberGenerator.GetBytes(16)).ToLowerInvariant();
    tickets[token] = DateTime.UtcNow + ttl;
    return Results.Content($"""
        <!doctype html><meta charset="utf-8"><title>mailhelper POC</title>
        <body style="font-family:sans-serif;padding:2em">
        <h1>訂單出貨通知（POC 測試頁）</h1>
        <p><a id="open" href="mailhelper://open?t={token}" style="font-size:1.5em">開啟 Outlook 郵件</a></p>
        <p>代碼 {ttl.TotalMinutes} 分鐘內有效、限用一次；重新整理頁面可取得新代碼。</p>
        """, "text/html; charset=utf-8");
});

// 代碼只能換一次：TryRemove 是原子操作，並行請求也只有一個拿得到
app.MapPost("/api/tickets/{token}/redeem", (string token) =>
{
    if (!tickets.TryRemove(token, out var expires) || expires < DateTime.UtcNow)
        return Results.StatusCode(StatusCodes.Status410Gone);

    // 假資料；網域一律用 example.com，避免測試信誤寄給真實收件人
    var rows = new[]
    {
        new[] { "1", "P-001", "無線滑鼠", "黑色", "2", "590", "1,180" },
        new[] { "2", "P-002", "機械式鍵盤", "中文／茶軸", "1", "2,490", "2,490" },
        new[] { "3", "P-003", "USB-C 充電線", "1 公尺", "3", "250", "750" },
    };
    var values = new Dictionary<string, string>
    {
        ["[Y001]"] = DateTime.Today.AddDays(3).ToString("yyyy年MM月dd日"),
        ["[Y002]"] = "王小明",
    };
    var docx = TemplateFiller.Fill(File.ReadAllBytes(template), values, "[Table01]", rows);

    return Results.Json(new
    {
        to = "王小明 <to1@example.com>; to2@example.com",
        cc = "副本信箱 <cc1@example.com>; cc2@example.com",
        bcc = "backup@example.com",
        subject = $"訂單 A-1001 出貨通知_{DateTime.Today:yyyyMMdd}",
        docx = Convert.ToBase64String(docx),
    });
});

app.Run();
