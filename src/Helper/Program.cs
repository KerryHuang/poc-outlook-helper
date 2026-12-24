using System.Net.Http.Json;
using System.Text.RegularExpressions;

// 通用 helper：換資料、建郵件、插入 docx、Display。不放業務邏輯。
// 信任的伺服器寫死在 helper，網址只帶一次性代碼，網頁無法指定別的伺服器。
const string Server = "http://localhost:5080";

var log = Path.Combine(AppContext.BaseDirectory, "helper.log");
void Log(string message) => File.AppendAllText(log, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} {message}{Environment.NewLine}");

string? file = null;
var step = "解析網址";
try
{
    var match = Regex.Match(args.Length == 1 ? args[0] : "", @"^mailhelper://open/?\?t=([0-9a-f]{32})$");
    if (!match.Success) throw new InvalidOperationException("網址格式不符");
    Log("啟動");

    step = "換取資料";
    using var http = new HttpClient(new HttpClientHandler { AllowAutoRedirect = false }) { Timeout = TimeSpan.FromSeconds(30) };
    using var response = http.PostAsync($"{Server}/api/tickets/{match.Groups[1].Value}/redeem", null).GetAwaiter().GetResult();
    if (response.StatusCode == System.Net.HttpStatusCode.Gone) throw new InvalidOperationException("代碼已過期或用過，請回網頁重新點一次");
    response.EnsureSuccessStatusCode();
    var mailData = response.Content.ReadFromJsonAsync<MailData>().GetAwaiter().GetResult()!;

    file = Path.Combine(Path.GetTempPath(), $"mailhelper-{Guid.NewGuid():N}.docx");
    File.WriteAllBytes(file, Convert.FromBase64String(mailData.Docx));

    step = "連接 Outlook";
    var outlookType = Type.GetTypeFromProgID("Outlook.Application") ?? throw new InvalidOperationException("找不到傳統版 Outlook");
    dynamic outlook = Activator.CreateInstance(outlookType)!;
    step = "建立郵件";
    dynamic mail = outlook.CreateItem(0); // olMailItem
    step = "填欄位";
    mail.To = mailData.To;
    mail.CC = mailData.Cc;
    mail.BCC = mailData.Bcc;
    mail.Subject = mailData.Subject;
    mail.BodyFormat = 2; // olFormatHTML
    step = "顯示視窗";
    mail.Display(false);
    // 插在開頭、不清 HTMLBody，Outlook 已放進內文的預設簽名檔會留在後面
    step = "插入內文";
    dynamic editor = mail.GetInspector.WordEditor;
    // 參數：FileName, Range, ConfirmConversions, Link, Attachment。Attachment 要明確給 false，插內容而不是夾附件
    editor.Range(0, 0).InsertFile(file, "", false, false, false);
    Log($"郵件已開啟 表格數={(int)editor.Tables.Count} 附件數={(int)mail.Attachments.Count}");
}
catch (Exception ex)
{
    Log($"失敗（{step}）：{ex.Message}");
    MessageBox.Show(ex.Message, "mailhelper", MessageBoxButtons.OK, MessageBoxIcon.Error);
    Environment.ExitCode = 1;
}
finally
{
    if (file != null && File.Exists(file)) File.Delete(file);
}

record MailData(string To, string Cc, string Bcc, string Subject, string Docx);
