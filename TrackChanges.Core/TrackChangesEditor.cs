using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using TrackChanges.Core.Operations;

namespace TrackChanges.Core;

public class TrackChangesEditor
{
    private readonly string _inputPath;
    private readonly List<IRevisionOperation> _ops = new();

    private TrackChangesEditor(string inputPath) => _inputPath = inputPath;

    public static TrackChangesEditor Open(string inputPath) => new(inputPath);

    public TrackChangesEditor Add(IRevisionOperation op)  { _ops.Add(op); return this; }
    public TrackChangesEditor Add(IEnumerable<IRevisionOperation> ops) { _ops.AddRange(ops); return this; }

    /// <summary>扫描文档段落，返回 (索引, 文字内容) 列表（含空段落）。</summary>
    public static IReadOnlyList<(int Index, string Text)> Scan(string inputPath)
    {
        using var doc      = WordprocessingDocument.Open(inputPath, false);
        var body           = doc.MainDocumentPart!.Document.Body!;
        var result         = new List<(int, string)>();
        int i              = 0;
        foreach (var para in body.Elements<Paragraph>())
        {
            var text = string.Concat(para.Descendants<Text>().Select(t => t.Text));
            result.Add((i++, text));
        }
        return result;
    }

    public void SaveAs(string outputPath, string author, DateTime? date = null)
    {
        File.Copy(_inputPath, outputPath, overwrite: true);
        File.SetAttributes(outputPath, FileAttributes.Normal);

        using var doc  = WordprocessingDocument.Open(outputPath, true);
        var body       = doc.MainDocumentPart!.Document.Body!;
        var paragraphs = body.Elements<Paragraph>().ToList();
        var ctx        = new RevisionContext(author, date);

        foreach (var op in _ops)
            op.Apply(paragraphs, ctx);

        doc.MainDocumentPart.Document.Save();
    }
}
