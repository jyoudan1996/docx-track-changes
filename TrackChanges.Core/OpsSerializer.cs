using System.Text.Json;
using System.Text.Json.Nodes;
using TrackChanges.Core.Operations;

namespace TrackChanges.Core;

public static class OpsSerializer
{
    /// <summary>
    /// 从 JSON 数组字符串解析操作列表。
    /// 每个元素必须有 "type" 字段，支持：
    ///   insert-text | delete-text | format-change |
    ///   align-change | spacing-change | insert-paragraph | delete-paragraph
    /// </summary>
    public static List<IRevisionOperation> FromJson(string json)
    {
        var array = JsonNode.Parse(json)?.AsArray()
            ?? throw new ArgumentException("ops JSON 必须是数组");

        var result = new List<IRevisionOperation>();
        var opts   = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };

        foreach (var node in array)
        {
            var type = node?["type"]?.GetValue<string>()?.ToLowerInvariant()
                ?? throw new ArgumentException("每个 op 必须有 type 字段");

            IRevisionOperation op = type switch
            {
                "insert-text"       => node.Deserialize<InsertText>(opts)!,
                "delete-text"       => node.Deserialize<DeleteText>(opts)!,
                "format-change"     => node.Deserialize<FormatChange>(opts)!,
                "align-change"      => node.Deserialize<ParagraphAlignChange>(opts)!,
                "spacing-change"    => node.Deserialize<SpacingChange>(opts)!,
                "insert-paragraph"  => node.Deserialize<InsertParagraph>(opts)!,
                "delete-paragraph"  => node.Deserialize<DeleteParagraph>(opts)!,
                _ => throw new ArgumentException($"未知操作类型：{type}")
            };
            result.Add(op);
        }

        return result;
    }

    public static List<IRevisionOperation> FromFile(string path) =>
        FromJson(File.ReadAllText(path));
}
