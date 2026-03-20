using DocumentFormat.OpenXml.Wordprocessing;

namespace TrackChanges.Core.Operations;

public interface IRevisionOperation
{
    void Apply(IList<Paragraph> paragraphs, RevisionContext ctx);
}
