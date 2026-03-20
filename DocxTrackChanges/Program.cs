using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

const string srcPath = "/Users/marklee/claude-workspace/docx-track-changes/出师表.docx";
const string dstPath = "/Users/marklee/claude-workspace/docx-track-changes/出师表_修订版.docx";
const string WNs   = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const string author = "诸葛编辑";
var revDate = new DateTime(2026, 3, 20, 10, 0, 0, DateTimeKind.Utc);
string dateStr = revDate.ToString("yyyy-MM-ddTHH:mm:ssZ");
int revId = 1;
string NextId() => (revId++).ToString();

File.Copy(srcPath, dstPath, overwrite: true);
File.SetAttributes(dstPath, FileAttributes.Normal);
using var doc = WordprocessingDocument.Open(dstPath, true);
var body = doc.MainDocumentPart!.Document.Body!;
var paras = body.Elements<Paragraph>().ToList();

// ── 工具方法 ──────────────────────────────────────────────────────────────

// 找到段落内包含指定文字的 Run
static (Run? run, int pos) FindRun(Paragraph para, string target)
{
    foreach (var run in para.Elements<Run>())
    {
        var t = run.GetFirstChild<Text>();
        if (t == null) continue;
        int idx = t.Text.IndexOf(target, StringComparison.Ordinal);
        if (idx >= 0) return (run, idx);
    }
    return (null, -1);
}

// 把一个 Run 按位置拆成三段
static (Run? before, Run mid, Run? after) SplitRun(Run run, int start, int len)
{
    var fullText = run.GetFirstChild<Text>()!.Text;
    var rpr = run.GetFirstChild<RunProperties>();

    Run MakeRun(string text)
    {
        var r = new Run();
        if (rpr != null) r.Append((RunProperties)rpr.CloneNode(true));
        r.Append(new Text(text) { Space = SpaceProcessingModeValues.Preserve });
        return r;
    }

    Run? before = start > 0 ? MakeRun(fullText[..start]) : null;
    var mid = MakeRun(fullText.Substring(start, len));
    Run? after = start + len < fullText.Length ? MakeRun(fullText[(start + len)..]) : null;
    return (before, mid, after);
}

// SDK 3.x 中 Inserted/Deleted 作为 non-composite 只能用于 rPr 内的标记；
// 段落级别的 <w:ins>/<w:del> 包裹容器通过 OpenXmlUnknownElement 创建，
// 它是 composite 的，可以 AppendChild，序列化时输出正确的 XML。
OpenXmlElement MakeInsWrapper(string id)
{
    var el = new OpenXmlUnknownElement("w", "ins", WNs);
    el.SetAttribute(new OpenXmlAttribute("w:id",     WNs, id));
    el.SetAttribute(new OpenXmlAttribute("w:author", WNs, author));
    el.SetAttribute(new OpenXmlAttribute("w:date",   WNs, dateStr));
    return el;
}

OpenXmlElement MakeDelWrapper(string id)
{
    var el = new OpenXmlUnknownElement("w", "del", WNs);
    el.SetAttribute(new OpenXmlAttribute("w:id",     WNs, id));
    el.SetAttribute(new OpenXmlAttribute("w:author", WNs, author));
    el.SetAttribute(new OpenXmlAttribute("w:date",   WNs, dateStr));
    return el;
}

// ─────────────────────────────────────────────────────────────────────────
// 1. 插入（<w:ins>）：在"南阳"之后插入"（隆中）"
// ─────────────────────────────────────────────────────────────────────────
{
    var para = paras[4]; // 臣本布衣...
    var (run, pos) = FindRun(para, "南阳");
    if (run != null)
    {
        var rpr = run.GetFirstChild<RunProperties>();
        var (before, mid, after) = SplitRun(run, pos, 2);

        var ins = MakeInsWrapper(NextId());
        var insRun = new Run();
        if (rpr != null) insRun.Append((RunProperties)rpr.CloneNode(true));
        insRun.Append(new Text("（隆中）") { Space = SpaceProcessingModeValues.Preserve });
        ins.AppendChild(insRun);

        if (before != null) run.InsertBeforeSelf(before);
        run.InsertBeforeSelf(mid);
        run.InsertBeforeSelf(ins);
        if (after != null) run.InsertBeforeSelf(after);
        run.Remove();
    }
    Console.WriteLine("✓ 1. 插入：在[南阳]后插入[（隆中）]");
}

// ─────────────────────────────────────────────────────────────────────────
// 2. 删除（<w:del>）：删除"猥自枉屈，"
// ─────────────────────────────────────────────────────────────────────────
{
    var para = paras[4];
    var (run, pos) = FindRun(para, "猥自枉屈，");
    if (run != null)
    {
        var rpr = run.GetFirstChild<RunProperties>();
        var (before, mid, after) = SplitRun(run, pos, 5);

        var del = MakeDelWrapper(NextId());
        var delRun = new Run();
        if (rpr != null) delRun.Append((RunProperties)rpr.CloneNode(true));
        delRun.AppendChild(new DeletedText(mid.GetFirstChild<Text>()!.Text)
            { Space = SpaceProcessingModeValues.Preserve });
        del.AppendChild(delRun);

        if (before != null) run.InsertBeforeSelf(before);
        run.InsertBeforeSelf(del);
        if (after != null) run.InsertBeforeSelf(after);
        run.Remove();
    }
    Console.WriteLine("✓ 2. 删除：[猥自枉屈，]");
}

// ─────────────────────────────────────────────────────────────────────────
// 3. 格式修订（<w:rPrChange>）："兴复汉室"改为粗体
// ─────────────────────────────────────────────────────────────────────────
{
    var para = paras[6]; // 先帝知臣谨慎...
    var (run, pos) = FindRun(para, "兴复汉室");
    if (run != null)
    {
        var originalRpr = run.GetFirstChild<RunProperties>();
        var (before, mid, after) = SplitRun(run, pos, 4);

        var newRpr = new RunProperties();
        newRpr.Append(new Bold());
        var rPrChange = new RunPropertiesChange { Id = NextId(), Author = author, Date = revDate };
        rPrChange.Append(originalRpr != null
            ? (RunProperties)originalRpr.CloneNode(true)
            : new RunProperties());
        newRpr.Append(rPrChange);

        var boldRun = new Run();
        boldRun.Append(newRpr);
        boldRun.Append(new Text("兴复汉室") { Space = SpaceProcessingModeValues.Preserve });

        if (before != null) run.InsertBeforeSelf(before);
        run.InsertBeforeSelf(boldRun);
        if (after != null) run.InsertBeforeSelf(after);
        run.Remove();
    }
    Console.WriteLine("✓ 3. 格式修订：[兴复汉室]改为粗体");
}

// ─────────────────────────────────────────────────────────────────────────
// 4. 段落属性修订（<w:pPrChange>）："今当远离"段改为居中
// ─────────────────────────────────────────────────────────────────────────
{
    var para = paras[10]; // 今当远离...
    var pPr = para.GetFirstChild<ParagraphProperties>();
    if (pPr == null)
    {
        pPr = new ParagraphProperties();
        para.InsertAt(pPr, 0);
    }

    var pPrChange = new ParagraphPropertiesChange { Id = NextId(), Author = author, Date = revDate };
    pPrChange.Append(pPr.CloneNode(true) as ParagraphProperties ?? new ParagraphProperties());
    pPr.Append(new Justification { Val = JustificationValues.Center });
    pPr.Append(pPrChange);
    Console.WriteLine("✓ 4. 段落属性修订：[今当远离]段改为居中");
}

// ─────────────────────────────────────────────────────────────────────────
// 5. 整段插入：在"臣 诸葛亮 谨上"之后插入落款日期行
//    段落标记用 ParagraphMarkRunProperties 内的 Inserted（rPr 内标记，非 composite）
//    内容 run 用 MakeInsWrapper 包裹
// ─────────────────────────────────────────────────────────────────────────
{
    var para12 = paras[12]; // 臣 诸葛亮 谨上

    var newPara = new Paragraph();
    var newPPr  = new ParagraphProperties();
    newPPr.Append(new Justification { Val = JustificationValues.Right });

    // 段落标记本身标记为插入（rPr 内的 Inserted，SDK 3.x non-composite，用法正确）
    var pMarkRpr = new ParagraphMarkRunProperties();
    pMarkRpr.Append(new Inserted { Id = NextId(), Author = author, Date = revDate });
    newPPr.Append(pMarkRpr);
    newPara.Append(newPPr);

    // 内容 run 用段落级 <w:ins> 包裹
    var ins = MakeInsWrapper(NextId());
    var insRun = new Run();
    insRun.Append(new Text("建兴五年三月，写于汉中军营") { Space = SpaceProcessingModeValues.Preserve });
    ins.AppendChild(insRun);
    newPara.Append(ins);

    para12.InsertAfterSelf(newPara);
    Console.WriteLine("✓ 5. 整段插入：签名后新增[建兴五年三月，写于汉中军营]");
}

// ─────────────────────────────────────────────────────────────────────────
// 6. 整段删除：把"四、告别 · 临表涕零"小节标题整段标记为删除
//    做法：
//    a) 每个 run 的文字改为 <w:delText>，run 用 <w:del> 包裹
//    b) 段落标记（paragraph mark）在 <w:pPr><w:rPr> 内加 <w:del> 标记
// ─────────────────────────────────────────────────────────────────────────
{
    var para = paras[9]; // 四、告别 · 临表涕零

    // b) 标记段落标记为删除（pPr > rPr > del）
    var pPr = para.GetFirstChild<ParagraphProperties>();
    if (pPr == null)
    {
        pPr = new ParagraphProperties();
        para.InsertAt(pPr, 0);
    }
    var pMarkRpr = pPr.GetFirstChild<ParagraphMarkRunProperties>();
    if (pMarkRpr == null)
    {
        pMarkRpr = new ParagraphMarkRunProperties();
        pPr.Append(pMarkRpr);
    }
    // Deleted 在 rPr 内是 non-composite 标记，用法和 Inserted 一致
    pMarkRpr.Append(new Deleted { Id = NextId(), Author = author, Date = revDate });

    // a) 把段落内所有 run 的文字换成 <w:delText>，用 <w:del> 包裹
    foreach (var run in para.Elements<Run>().ToList())
    {
        var texts = run.Elements<Text>().ToList();
        if (texts.Count == 0) continue;

        var del = MakeDelWrapper(NextId());
        var delRun = new Run();

        var rpr = run.GetFirstChild<RunProperties>();
        if (rpr != null) delRun.Append((RunProperties)rpr.CloneNode(true));

        foreach (var t in texts)
            delRun.AppendChild(new DeletedText(t.Text) { Space = SpaceProcessingModeValues.Preserve });

        del.AppendChild(delRun);
        run.InsertBeforeSelf(del);
        run.Remove();
    }
    Console.WriteLine("✓ 6. 整段删除：[四、告别 · 临表涕零]");
}

// ─────────────────────────────────────────────────────────────────────────
// 保存
// ─────────────────────────────────────────────────────────────────────────
doc.MainDocumentPart!.Document.Save();
Console.WriteLine();
Console.WriteLine($"输出文件：{dstPath}");
