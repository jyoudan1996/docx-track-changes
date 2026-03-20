为 Word 文档（.docx）生成 Track Changes 修订标记。

## 工具位置

将本仓库克隆到本地，源码包含：
- `TrackChanges.Core/` — 核心逻辑库
- `TrackChanges.Cli/` — CLI 入口

## 使用前检查

1. 确认 `~/.dotnet/dotnet` 存在且版本 >= 9：
   ```
   ~/.dotnet/dotnet --version
   ```
   若不存在，运行安装脚本：
   ```
   curl -sSL https://dot.net/v1/dotnet-install.sh | bash /dev/stdin --version latest --channel 9.0
   ```
   安装后检查 `~/.dotnet` 权限，若为 root 所有需 `sudo chown -R $USER ~/.dotnet ~/.nuget`。

2. 确认项目可编译（在仓库根目录执行）：
   ```
   ~/.dotnet/dotnet build TrackChanges.sln -q
   ```

## 调用方式

用户提供输入文件、作者名，以及用自然语言描述的修订需求。
你需要将用户需求转换为 ops.json，然后调用 CLI。

### 步骤

1. **理解用户需求**，将每条修订映射为以下操作类型之一：
   - `insert-text` — 在某文字前后插入新文字
   - `delete-text` — 将某段文字标记为删除
   - `format-change` — 修改某段文字格式（bold/italic/underline）
   - `align-change` — 修改段落对齐方式（left/center/right/both）
   - `spacing-change` — 修改段落行距及段前/段后间距
   - `insert-paragraph` — 在某段落后插入新段落
   - `delete-paragraph` — 将整段标记为删除

2. **扫描文档段落**，确认 paragraph 索引和 context 上下文：
   ```bash
   cd <仓库根目录> && \
   ~/.dotnet/dotnet run --project TrackChanges.Cli -- --scan --input "<输入文件路径>"
   ```
   输出格式为 `[索引] 段落内容`，含空段落（显示为 `<空段落>`）。
   根据输出确定每个操作的 `paragraph` 索引和 `context` 校验串。

3. **生成 ops.json**，写入临时文件 `/tmp/docx-tc-ops.json`：

   ```json
   [
     {
       "type": "insert-text",
       "locate": {
         "paragraph": <段落索引>,
         "context": "<包含anchor的前后文，用于校验>",
         "anchor": "<要操作的文字>"
       },
       "text": "<插入的新文字>",
       "position": "after"
     },
     {
       "type": "delete-text",
       "locate": { "paragraph": <idx>, "anchor": "<要删除的文字>" }
     },
     {
       "type": "format-change",
       "locate": { "paragraph": <idx>, "anchor": "<文字>" },
       "bold": true
     },
     {
       "type": "align-change",
       "locate": { "paragraph": <idx> },
       "alignment": "center"
     },
     {
       "type": "spacing-change",
       "locate": { "paragraph": <idx> },
       "lineRule": "auto",
       "line": 360,
       "before": 0,
       "after": 240
     },
     {
       "type": "insert-paragraph",
       "locate": { "paragraph": <idx> },
       "text": "<新段落内容>",
       "alignment": "left"
     },
     {
       "type": "delete-paragraph",
       "locate": { "paragraph": <idx>, "context": "<段落内容片段>" }
     }
   ]
   ```

   **定位规则**：
   - `paragraph`（必填）：0-based 段落索引，包含空段落
   - `anchor`（run 级操作必填）：要操作的具体文字，应尽量短且唯一
   - `context`（强烈建议填写）：包含 anchor 的前后文片段，用于校验定位准确性；定位失败时会报错而非静默操作错误位置

4. **执行 CLI**：
   ```bash
   cd <仓库根目录> && \
   ~/.dotnet/dotnet run --project TrackChanges.Cli -- \
     --input "<输入文件路径>" \
     --output "<输出文件路径>" \
     --author "<作者名>" \
     --ops /tmp/docx-tc-ops.json
   ```

5. **告知用户**输出文件路径，以及每条修订的简要说明。若执行报错，根据错误信息调整 ops.json（常见问题：anchor 文字与文档不符、paragraph 索引偏移）。

## 注意事项

- 同一段落内相同文字出现多次时，优先用 `context` 区分
- 操作按数组顺序依次执行，前一步改动会影响后续步骤的段落内容（但不影响索引）
- 格式修订（format-change）目前支持 bold、italic、underline，可同时设置多个
- spacing-change 的 line 单位为 twip（1/20 磅）：lineRule=auto 时 240=单倍行距，360=1.5倍，480=2倍
- 用户未指定输出路径时，默认在输入文件同目录生成 `<原文件名>_修订版.docx`

## 示例

用户说：「帮我在"示例.docx"里，把"南阳"后面加上"（隆中）"，把"猥自枉屈，"删掉，作者是张三」

你应生成：
```json
[
  { "type": "insert-text",
    "locate": { "paragraph": 4, "context": "躬耕于南阳，苟全", "anchor": "南阳" },
    "text": "（隆中）", "position": "after" },
  { "type": "delete-text",
    "locate": { "paragraph": 4, "anchor": "猥自枉屈，" } }
]
```

然后执行 CLI，输出 `示例_修订版.docx`。
