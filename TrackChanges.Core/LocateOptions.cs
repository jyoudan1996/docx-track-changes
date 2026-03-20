namespace TrackChanges.Core;

/// <summary>
/// 定位文档中操作目标的选项。
/// paragraph 缩小范围，context + anchor 精准定位并校验。
/// </summary>
public class LocateOptions
{
    /// <summary>段落索引（0-based，含空段落）</summary>
    public int? Paragraph { get; set; }

    /// <summary>
    /// 锚定词：在段落内要操作的具体文字（如 "南阳"）。
    /// 段落级操作（整段插入/删除）无需设置。
    /// </summary>
    public string? Anchor { get; set; }

    /// <summary>
    /// 上下文校验串：包含 anchor 的前后文（如 "躬耕于南阳，苟全"）。
    /// 设置后，定位时会校验该串确实存在于段落内，不匹配则抛出异常。
    /// </summary>
    public string? Context { get; set; }
}
