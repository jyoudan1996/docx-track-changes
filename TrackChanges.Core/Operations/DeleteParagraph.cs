using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using TrackChanges.Core.Internal;

namespace TrackChanges.Core.Operations;

/// <summary>将整个段落标记为删除。</summary>
public class DeleteParagraph : IRevisionOperation
{
    public required LocateOptions Locate { get; set; }

    public void Apply(IList<Paragraph> paragraphs, RevisionContext ctx)
    {
        var para = Locator.ResolveParagraph(paragraphs, Locate);

        // 段落标记标为删除（pPr > rPr > del）
        var pPr = para.GetFirstChild<ParagraphProperties>();
        if (pPr == null) { pPr = new ParagraphProperties(); para.InsertAt(pPr, 0); }

        var pMarkRpr = pPr.GetFirstChild<ParagraphMarkRunProperties>();
        if (pMarkRpr == null) { pMarkRpr = new ParagraphMarkRunProperties(); pPr.Append(pMarkRpr); }
        pMarkRpr.Append(new Deleted { Id = ctx.NextId(), Author = ctx.Author, Date = ctx.Date });

        // 每个 run 的文字换成 delText，用 <w:del> 包裹
        foreach (var run in para.Elements<Run>().ToList())
        {
            var texts = run.Elements<Text>().ToList();
            if (texts.Count == 0) continue;

            var del    = XmlHelper.MakeDelWrapper(ctx);
            var delRun = new Run();
            var rpr    = run.GetFirstChild<RunProperties>();
            if (rpr != null) delRun.Append((RunProperties)rpr.CloneNode(true));
            foreach (var t in texts)
                delRun.AppendChild(new DeletedText(t.Text)
                    { Space = SpaceProcessingModeValues.Preserve });
            del.AppendChild(delRun);

            run.InsertBeforeSelf(del);
            run.Remove();
        }
    }
}
