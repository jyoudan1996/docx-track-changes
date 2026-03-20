using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using TrackChanges.Core.Internal;

namespace TrackChanges.Core.Operations;

/// <summary>在 anchor 文字之后插入新文字。</summary>
public class InsertText : IRevisionOperation
{
    public required LocateOptions Locate { get; set; }
    /// <summary>插入位置：anchor 之前(before)还是之后(after)，默认 after</summary>
    public string Position { get; set; } = "after";
    public required string Text { get; set; }

    public void Apply(IList<Paragraph> paragraphs, RevisionContext ctx)
    {
        var para        = Locator.ResolveParagraph(paragraphs, Locate);
        var (run, pos)  = Locator.ResolveRun(para, Locate);
        var anchorLen   = Locate.Anchor!.Length;
        var rpr         = run.GetFirstChild<RunProperties>();

        // 拆 run：before / anchor / after
        var (before, mid, after) = XmlHelper.SplitRun(run, pos, anchorLen);

        var ins    = XmlHelper.MakeInsWrapper(ctx);
        var insRun = new Run();
        if (rpr != null) insRun.Append((RunProperties)rpr.CloneNode(true));
        insRun.Append(new Text(Text) { Space = SpaceProcessingModeValues.Preserve });
        ins.AppendChild(insRun);

        if (before != null) run.InsertBeforeSelf(before);

        if (Position == "before")
        {
            run.InsertBeforeSelf(ins);
            run.InsertBeforeSelf(mid);
        }
        else // after
        {
            run.InsertBeforeSelf(mid);
            run.InsertBeforeSelf(ins);
        }

        if (after != null) run.InsertBeforeSelf(after);
        run.Remove();
    }
}
