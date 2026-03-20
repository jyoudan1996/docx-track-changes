using DocumentFormat.OpenXml.Wordprocessing;
using TrackChanges.Core.Internal;

namespace TrackChanges.Core.Operations;

/// <summary>修订段落对齐方式（left / center / right / both）。</summary>
public class ParagraphAlignChange : IRevisionOperation
{
    public required LocateOptions Locate { get; set; }
    /// <summary>left | center | right | both</summary>
    public required string Alignment { get; set; }

    public void Apply(IList<Paragraph> paragraphs, RevisionContext ctx)
    {
        var para = Locator.ResolveParagraph(paragraphs, Locate);
        var pPr  = para.GetFirstChild<ParagraphProperties>();
        if (pPr == null) { pPr = new ParagraphProperties(); para.InsertAt(pPr, 0); }

        var val = Alignment.ToLowerInvariant() switch
        {
            "center" => JustificationValues.Center,
            "right"  => JustificationValues.Right,
            "both"   => JustificationValues.Both,
            _        => JustificationValues.Left,
        };

        var pPrChange = new ParagraphPropertiesChange
            { Id = ctx.NextId(), Author = ctx.Author, Date = ctx.Date };
        pPrChange.Append(pPr.CloneNode(true) as ParagraphProperties ?? new ParagraphProperties());

        pPr.Append(new Justification { Val = val });
        pPr.Append(pPrChange);
    }
}
