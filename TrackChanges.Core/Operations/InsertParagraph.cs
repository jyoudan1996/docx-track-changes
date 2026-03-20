using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using TrackChanges.Core.Internal;

namespace TrackChanges.Core.Operations;

/// <summary>在目标段落之后插入一个新段落（整段标记为插入）。</summary>
public class InsertParagraph : IRevisionOperation
{
    public required LocateOptions Locate    { get; set; }
    public required string        Text      { get; set; }
    /// <summary>left | center | right | both，默认 left</summary>
    public string Alignment { get; set; } = "left";

    public void Apply(IList<Paragraph> paragraphs, RevisionContext ctx)
    {
        var refPara = Locator.ResolveParagraph(paragraphs, Locate);

        var newPara = new Paragraph();
        var pPr     = new ParagraphProperties();

        var val = Alignment.ToLowerInvariant() switch
        {
            "center" => JustificationValues.Center,
            "right"  => JustificationValues.Right,
            "both"   => JustificationValues.Both,
            _        => JustificationValues.Left,
        };
        if (val != JustificationValues.Left)
            pPr.Append(new Justification { Val = val });

        // 段落标记标为插入
        var pMarkRpr = new ParagraphMarkRunProperties();
        pMarkRpr.Append(new Inserted { Id = ctx.NextId(), Author = ctx.Author, Date = ctx.Date });
        pPr.Append(pMarkRpr);
        newPara.Append(pPr);

        // 内容 run 用 <w:ins> 包裹
        var ins    = XmlHelper.MakeInsWrapper(ctx);
        var insRun = new Run();
        insRun.Append(new Text(Text) { Space = SpaceProcessingModeValues.Preserve });
        ins.AppendChild(insRun);
        newPara.Append(ins);

        refPara.InsertAfterSelf(newPara);
    }
}
