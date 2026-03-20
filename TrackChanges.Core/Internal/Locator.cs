using DocumentFormat.OpenXml.Wordprocessing;

namespace TrackChanges.Core.Internal;

internal static class Locator
{
    /// <summary>
    /// 根据 LocateOptions 找到目标段落，并校验 context（如有）。
    /// </summary>
    internal static Paragraph ResolveParagraph(IList<Paragraph> paragraphs, LocateOptions loc)
    {
        if (loc.Paragraph is not { } idx)
            throw new ArgumentException("locate.paragraph 是必填项");

        if (idx < 0 || idx >= paragraphs.Count)
            throw new ArgumentOutOfRangeException(nameof(loc),
                $"paragraph={idx} 超出范围（共 {paragraphs.Count} 段）");

        var para = paragraphs[idx];

        if (loc.Context is { } ctx)
        {
            var fullText = string.Concat(para.Descendants<Text>().Select(t => t.Text));
            if (!fullText.Contains(ctx, StringComparison.Ordinal))
                throw new InvalidOperationException(
                    $"段落 {idx} 中未找到 context=\"{ctx}\"，定位失败。\n" +
                    $"段落实际内容：{fullText}");
        }

        return para;
    }

    /// <summary>
    /// 在段落内找到包含 anchor 文字的 Run，返回 (run, anchor 在 run 内的起始位置)。
    /// </summary>
    internal static (Run run, int pos) ResolveRun(Paragraph para, LocateOptions loc)
    {
        if (loc.Anchor is not { } anchor)
            throw new ArgumentException("locate.anchor 是必填项（run 级操作）");

        foreach (var run in para.Elements<Run>())
        {
            var t = run.GetFirstChild<Text>();
            if (t == null) continue;
            int idx = t.Text.IndexOf(anchor, StringComparison.Ordinal);
            if (idx >= 0) return (run, idx);
        }

        var paraText = string.Concat(para.Descendants<Text>().Select(t => t.Text));
        throw new InvalidOperationException(
            $"段落中未找到 anchor=\"{anchor}\"。\n段落内容：{paraText}");
    }
}
