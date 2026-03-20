using DocumentFormat.OpenXml.Wordprocessing;
using TrackChanges.Core.Internal;

namespace TrackChanges.Core.Operations;

/// <summary>
/// 修订段落行距。
/// lineRule: auto（倍数）| exact（固定值）| atLeast（最小值）
/// line: 当 lineRule=auto 时为倍数×240（如 1.5倍=360，2倍=480）；
///       当 lineRule=exact/atLeast 时为磅数×20（如 24磅=480）。
/// before/after: 段前/段后间距，单位为磅×20（如 12磅=240）。
/// </summary>
public class SpacingChange : IRevisionOperation
{
    public required LocateOptions Locate { get; set; }

    /// <summary>auto | exact | atLeast</summary>
    public string? LineRule { get; set; }

    /// <summary>行距值（twips）。lineRule=auto 时：240=单倍, 360=1.5倍, 480=2倍</summary>
    public int? Line { get; set; }

    /// <summary>段前间距（twips，1磅=20）</summary>
    public int? Before { get; set; }

    /// <summary>段后间距（twips，1磅=20）</summary>
    public int? After { get; set; }

    public void Apply(IList<Paragraph> paragraphs, RevisionContext ctx)
    {
        var para = Locator.ResolveParagraph(paragraphs, Locate);
        var pPr  = para.GetFirstChild<ParagraphProperties>();
        if (pPr == null) { pPr = new ParagraphProperties(); para.InsertAt(pPr, 0); }

        var pPrChange = new ParagraphPropertiesChange
            { Id = ctx.NextId(), Author = ctx.Author, Date = ctx.Date };
        pPrChange.Append(pPr.CloneNode(true) as ParagraphProperties ?? new ParagraphProperties());

        var spacing = pPr.GetFirstChild<SpacingBetweenLines>() ?? new SpacingBetweenLines();
        pPr.GetFirstChild<SpacingBetweenLines>()?.Remove();

        if (Line != null)     spacing.Line = Line.Value.ToString();
        if (Before != null)   spacing.Before = Before.Value.ToString();
        if (After != null)    spacing.After  = After.Value.ToString();

        if (LineRule != null)
        {
            spacing.LineRule = LineRule.ToLowerInvariant() switch
            {
                "exact"    => LineSpacingRuleValues.Exact,
                "atleast"  => LineSpacingRuleValues.AtLeast,
                _          => LineSpacingRuleValues.Auto,
            };
        }

        pPr.Append(spacing);
        pPr.Append(pPrChange);
    }
}
