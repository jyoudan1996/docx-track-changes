using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using TrackChanges.Core.Internal;

namespace TrackChanges.Core.Operations;

/// <summary>将 anchor 文字标记为删除。</summary>
public class DeleteText : IRevisionOperation
{
    public required LocateOptions Locate { get; set; }

    public void Apply(IList<Paragraph> paragraphs, RevisionContext ctx)
    {
        var para       = Locator.ResolveParagraph(paragraphs, Locate);
        var (run, pos) = Locator.ResolveRun(para, Locate);
        var anchorLen  = Locate.Anchor!.Length;
        var rpr        = run.GetFirstChild<RunProperties>();

        var (before, mid, after) = XmlHelper.SplitRun(run, pos, anchorLen);

        var del    = XmlHelper.MakeDelWrapper(ctx);
        var delRun = new Run();
        if (rpr != null) delRun.Append((RunProperties)rpr.CloneNode(true));
        delRun.AppendChild(new DeletedText(mid.GetFirstChild<Text>()!.Text)
            { Space = SpaceProcessingModeValues.Preserve });
        del.AppendChild(delRun);

        if (before != null) run.InsertBeforeSelf(before);
        run.InsertBeforeSelf(del);
        if (after != null) run.InsertBeforeSelf(after);
        run.Remove();
    }
}
