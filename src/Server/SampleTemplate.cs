using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

// 範例範本；[Y001] 刻意拆成多個 run，模擬 Word 的實際存檔狀況
public static class SampleTemplate
{
    private static Run R(string text, bool bold = false, int size = 24, string? color = null)
    {
        var p = new RunProperties(new RunFonts { Ascii = "Times New Roman", HighAnsi = "Times New Roman", EastAsia = "標楷體" });
        if (bold) p.Append(new Bold());
        if (color != null) p.Append(new Color { Val = color });
        p.Append(new FontSize { Val = size.ToString() });
        return new Run(p, new Text(text) { Space = SpaceProcessingModeValues.Preserve });
    }

    private static T Border<T>(uint size) where T : BorderType, new() => new() { Val = BorderValues.Single, Size = size };

    public static void Create(string path)
    {
        var head = new[] { "項次", "商品編號", "商品名稱", "規格", "數量", "單價", "小計" };
        var widths = new[] { 800, 1600, 4200, 2400, 1000, 1400, 1600 };

        var table = new Table(
            new TableProperties(new TableBorders(
                Border<TopBorder>(18), Border<LeftBorder>(18), Border<BottomBorder>(18), Border<RightBorder>(18),
                Border<InsideHorizontalBorder>(4), Border<InsideVerticalBorder>(4))),
            new TableGrid(widths.Select(w => new GridColumn { Width = w.ToString() })));
        TableRow Row(string[] cells, bool header) => new(cells.Select((text, i) =>
        {
            var props = new TableCellProperties(new TableCellWidth { Width = widths[i].ToString(), Type = TableWidthUnitValues.Dxa });
            if (header) props.Append(new Shading { Val = ShadingPatternValues.Clear, Fill = "B8CCE4" });
            return new TableCell(props, new Paragraph(R(text, header, 20)));
        }));
        table.Append(Row(head, true));
        table.Append(Row(head.Select((_, i) => i == 0 ? "[Table01]" : "").ToArray(), false));

        var body = new Body(
            new Paragraph(new ParagraphProperties(new Justification { Val = JustificationValues.Center }), R("訂單出貨通知", true, 32)),
            new Paragraph(R("[Y002] 您好：")),
            new Paragraph(R("您訂購的商品已備妥，預計於 "), R("[Y", true, color: "FF0000"), R("00", true, color: "FF0000"),
                R("1]", true, color: "FF0000"), R(" 出貨。")),
            table,
            new Paragraph(R("金額以新臺幣計，已含運費。")),
            new Paragraph(R("敬祝　商祺")),
            new Paragraph(R("範例商店 敬上")),
            new SectionProperties(
                new PageSize { Width = 16838, Height = 11906, Orient = PageOrientationValues.Landscape },
                new PageMargin { Top = 1134, Bottom = 1134, Left = 1134, Right = 1134 }));

        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        using var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
        doc.AddMainDocumentPart().Document = new Document(body);
    }
}
