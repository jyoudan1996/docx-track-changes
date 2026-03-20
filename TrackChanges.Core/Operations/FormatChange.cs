using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using TrackChanges.Core.Internal;

namespace TrackChanges.Core.Operations;

/// <summary>对 anchor 文字做格式修订（目前支持 bold / italic / underline）。</summary>
public class FormatChange : IRevisionOperation
{
    public required LocateOptions Locate { get; set; }
    public bool? Bold      { get; set; }
    public bool? Italic    { get; set; }
    public bool? Underline { get; set; }

    public void Apply(IList<Paragraph> paragraphs, RevisionContext ctx)
    {
        var para       = Locator.ResolveParagraph(paragraphs, Locate);
        var (run, pos) = Locator.ResolveRun(para, Locate);
        var anchorLen  = Locate.Anchor!.Length;
        var originalRpr = run.GetFirstChild<RunProperties>();

        var (before, mid, after) = XmlHelper.SplitRun(run, pos, anchorLen);

        var newRpr = new RunProperties();
        if (Bold == true)      newRpr.Append(new Bold());
        if (Italic == true)    newRpr.Append(new Italic());
        if (Underline == true) newRpr.Append(new Underline { Val = UnderlineValues.Single });

        var rPrChange = new RunPropertiesChange
            { Id = ctx.NextId(), Author = ctx.Author, Date = ctx.Date };
        rPrChange.Append(originalRpr != null
            ? (RunProperties)originalRpr.CloneNode(true)
            : new RunProperties());
        newRpr.Append(rPrChange);

        var fmtRun = new Run();
        fmtRun.Append(newRpr);
        fmtRun.Append(new Text(Locate.Anchor!) { Space = SpaceProcessingModeValues.Preserve });

        if (before != null) run.InsertBeforeSelf(before);
        run.InsertBeforeSelf(fmtRun);
        if (after != null) run.InsertBeforeSelf(after);
        run.Remove();
    }
}
