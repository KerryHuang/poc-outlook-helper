using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

// 沿用舊範本的記號：[Y001] 之類做文字取代；含 [Table01] 的表格以第 2 列為樣板逐列複製
public static class TemplateFiller
{
    public static byte[] Fill(byte[] template, IReadOnlyDictionary<string, string> values,
        string tableMarker, IReadOnlyList<string[]> rows,
        IReadOnlyDictionary<string, string>? subTemplates = null)
    {
        using var stream = new MemoryStream();
        stream.Write(template);
        using (var doc = WordprocessingDocument.Open(stream, true))
        {
            var main = doc.MainDocumentPart!;
            var body = main.Document.Body!;
            var table = body.Descendants<Table>().FirstOrDefault(t => t.InnerText.Contains(tableMarker))
                ?? throw new InvalidOperationException($"範本找不到表格記號 {tableMarker}");
            var sample = table.Elements<TableRow>().ElementAt(1);
            foreach (var row in rows)
            {
                var copy = (TableRow)sample.CloneNode(true);
                var cells = copy.Elements<TableCell>().ToList();
                if (cells.Count != row.Length)
                    throw new InvalidOperationException($"表格欄數 {cells.Count} 與資料欄數 {row.Length} 不符");
                for (var i = 0; i < cells.Count; i++) SetCellText(cells[i], row[i]);
                table.InsertBefore(copy, sample);
            }
            sample.Remove();

            var roots = new List<OpenXmlElement> { body };
            roots.AddRange(main.HeaderParts.Select(p => (OpenXmlElement)p.Header));
            roots.AddRange(main.FooterParts.Select(p => (OpenXmlElement)p.Footer));
            foreach (var p in roots.SelectMany(r => r.Descendants<Paragraph>()).ToList())
            {
                Replace(p, tableMarker, "");
                foreach (var (key, value) in values)
                {
                    // 多行值：記號獨占一段時，每行複製成一個段落（對應舊系統的 ^p）
                    if (value.Contains('\n') && p.InnerText.Trim() == key)
                    {
                        foreach (var line in value.Split('\n'))
                        {
                            var copy = (Paragraph)p.CloneNode(true);
                            Replace(copy, key, line);
                            p.InsertBeforeSelf(copy);
                        }
                        p.Remove();
                        break;
                    }
                    Replace(p, key, value);
                }
            }

            // InsertFile 插進郵件後改用郵件端的預設樣式，範本預設樣式的行距會不見，所以直接寫到段落上
            var spacing = main.StyleDefinitionsPart?.Styles?.Elements<Style>()
                .FirstOrDefault(s => s.Type?.Value == StyleValues.Paragraph && s.Default?.Value == true)
                ?.StyleParagraphProperties?.SpacingBetweenLines;
            if (spacing != null)
            {
                ApplySpacing(body, spacing);
                spacing.Remove(); // 樣式若還留著同樣的值，InsertFile 會把段落上的設定當多餘丟掉
            }

            // 子範本：在記號段落前放 altChunk，Word 開檔時併入子文件；記號段落清空保留（舊作法也留這一段）
            foreach (var (marker, path) in subTemplates ?? new Dictionary<string, string>())
            {
                var target = body.Descendants<Paragraph>().FirstOrDefault(p => p.InnerText.Contains(marker))
                    ?? throw new InvalidOperationException($"範本找不到子範本記號 {marker}");
                var part = main.AddAlternativeFormatImportPart(AlternativeFormatImportPartType.WordprocessingML);
                using (var source = File.OpenRead(path)) part.FeedData(source);
                target.InsertBeforeSelf(new AltChunk { Id = main.GetIdOfPart(part) });
                Replace(target, marker, "");
            }
        }
        return stream.ToArray();
    }

    // 只補「沒指定樣式、也沒自訂行距」的段落
    private static void ApplySpacing(Body body, SpacingBetweenLines spacing)
    {
        foreach (var p in body.Descendants<Paragraph>())
        {
            if (p.ParagraphProperties?.ParagraphStyleId != null || p.ParagraphProperties?.SpacingBetweenLines != null) continue;
            p.ParagraphProperties ??= new ParagraphProperties();
            p.ParagraphProperties.SpacingBetweenLines = (SpacingBetweenLines)spacing.CloneNode(true);
        }
    }

    // 保留樣板儲存格第一個段落與 run 的格式，只換文字
    private static void SetCellText(TableCell cell, string value)
    {
        var paragraphs = cell.Elements<Paragraph>().ToList();
        var first = paragraphs[0];
        var format = (first.Descendants<RunProperties>().FirstOrDefault()?.CloneNode(true)
            ?? first.ParagraphProperties?.ParagraphMarkRunProperties?.CloneNode(true)) as OpenXmlElement;
        foreach (var extra in paragraphs.Skip(1)) extra.Remove();
        foreach (var child in first.ChildElements.Where(c => c is not ParagraphProperties).ToList()) child.Remove();
        var run = new Run();
        if (format is RunProperties rp) run.Append(rp);
        else if (format != null) run.Append(new RunProperties(format.ChildElements.Select(c => c.CloneNode(true))));
        run.Append(new Text(value) { Space = SpaceProcessingModeValues.Preserve });
        first.Append(run);
    }

    // Word 常把一個記號拆成多個 run，所以要跨 Text 節點比對
    private static void Replace(Paragraph paragraph, string key, string value)
    {
        var texts = paragraph.Descendants<Text>().ToList();
        var from = 0;
        while (true)
        {
            var all = string.Concat(texts.Select(t => t.Text));
            var start = all.IndexOf(key, from, StringComparison.Ordinal);
            if (start < 0) return;
            var end = start + key.Length;
            var offset = 0;
            foreach (var t in texts)
            {
                var length = t.Text.Length;
                var a = Math.Max(start - offset, 0);
                var b = Math.Min(end - offset, length);
                if (a < b)
                {
                    var insert = start >= offset ? value : "";
                    t.Text = t.Text[..a] + insert + t.Text[b..];
                    t.Space = SpaceProcessingModeValues.Preserve;
                }
                offset += length;
            }
            from = start + value.Length;
        }
    }
}
