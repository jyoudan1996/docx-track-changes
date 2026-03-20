using TrackChanges.Core;

static string? GetArg(string[] args, string key)
{
    var idx = Array.IndexOf(args, key);
    return idx >= 0 && idx + 1 < args.Length ? args[idx + 1] : null;
}

// ── --scan 模式 ───────────────────────────────────────────────────────────
if (args.Contains("--scan"))
{
    var input = GetArg(args, "--input") ?? throw new ArgumentException("--scan 需要 --input");
    foreach (var (idx, text) in TrackChangesEditor.Scan(input))
        Console.WriteLine($"[{idx:D2}] {(string.IsNullOrWhiteSpace(text) ? "<空段落>" : text)}");
    return 0;
}

// ── --help ────────────────────────────────────────────────────────────────
if (args.Length == 0 || args.Contains("--help") || args.Contains("-h"))
{
    Console.WriteLine("""
        docx-tc - 为 Word 文档生成 Track Changes 修订标记

        扫描段落（确认索引后再写 ops.json）：
          docx-tc --scan --input <input.docx>

        应用修订：
          docx-tc --input <input.docx> --output <output.docx> --author <作者> --ops <ops.json>

        ops.json 支持的操作类型：
          insert-text       在 anchor 前/后插入文字
          delete-text       将 anchor 文字标记为删除
          format-change     修改 anchor 文字格式（bold/italic/underline）
          align-change      修改段落对齐方式（left/center/right/both）
          insert-paragraph  在目标段落后插入新段落
          delete-paragraph  将整段标记为删除

        locate 字段说明：
          paragraph  段落索引（0-based，必填）
          anchor     要操作的文字（run 级操作必填）
          context    包含 anchor 的前后文，用于校验定位准确性（强烈建议填写）
        """);
    return 0;
}

// ── 应用修订 ──────────────────────────────────────────────────────────────
var inputPath  = GetArg(args, "--input")  ?? throw new ArgumentException("缺少 --input");
var outputPath = GetArg(args, "--output") ?? throw new ArgumentException("缺少 --output");
var author     = GetArg(args, "--author") ?? throw new ArgumentException("缺少 --author");
var opsPath    = GetArg(args, "--ops")    ?? throw new ArgumentException("缺少 --ops");

try
{
    var ops = OpsSerializer.FromFile(opsPath);
    TrackChangesEditor
        .Open(inputPath)
        .Add(ops)
        .SaveAs(outputPath, author);

    Console.WriteLine($"完成：{ops.Count} 个修订 -> {outputPath}");
    return 0;
}
catch (Exception ex)
{
    Console.Error.WriteLine($"错误：{ex.Message}");
    return 1;
}
