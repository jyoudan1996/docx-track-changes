using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

namespace TrackChanges.Core.Internal;

internal static class XmlHelper
{
    internal const string WNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>
    /// 创建段落级别的 &lt;w:ins&gt; 包裹容器。
    /// SDK 3.x 中 Inserted 为 non-composite，段落级包裹必须用 OpenXmlUnknownElement。
    /// </summary>
    internal static OpenXmlElement MakeInsWrapper(RevisionContext ctx) =>
        MakeTrackWrapper("ins", ctx);

    /// <summary>创建段落级别的 &lt;w:del&gt; 包裹容器。</summary>
    internal static OpenXmlElement MakeDelWrapper(RevisionContext ctx) =>
        MakeTrackWrapper("del", ctx);

    private static OpenXmlElement MakeTrackWrapper(string tag, RevisionContext ctx)
    {
        var el = new OpenXmlUnknownElement("w", tag, WNs);
        el.SetAttribute(new OpenXmlAttribute("w:id",     WNs, ctx.NextId()));
        el.SetAttribute(new OpenXmlAttribute("w:author", WNs, ctx.Author));
        el.SetAttribute(new OpenXmlAttribute("w:date",   WNs, ctx.DateStr));
        return el;
    }

    /// <summary>按位置把一个 Run 拆成三段。</summary>
    internal static (Run? before, Run mid, Run? after) SplitRun(Run run, int start, int len)
    {
        var fullText = run.GetFirstChild<Text>()!.Text;
        var rpr      = run.GetFirstChild<RunProperties>();

        Run MakeRun(string text)
        {
            var r = new Run();
            if (rpr != null) r.Append((RunProperties)rpr.CloneNode(true));
            r.Append(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
            return r;
        }

        Run? before = start > 0                      ? MakeRun(fullText[..start])           : null;
        var  mid    =                                  MakeRun(fullText.Substring(start, len));
        Run? after  = start + len < fullText.Length  ? MakeRun(fullText[(start + len)..])   : null;
        return (before, mid, after);
    }
}
