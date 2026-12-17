# memoQ 12.x `.mqres` XML 契约（实测核定版）

> 以下字段均已对照 memoQ 12.x 真实导出件并在 **memoQ 12.6（12.6.28）** 实机导入 6 份不同结构样本验证通过。

## 1. 文件容器与命名约束

| 项 | 规范 |
|---|---|
| 编码与行尾 | UTF-8 **带 BOM**（`EF BB BF`）+ **CRLF**（`\r\n`） |
| 根元素结构 | 双根片段：`<MemoQResource>` + `<MemoQFilterConfiguration>` 或 `<MemoQChainedFilterConfiguration>` |
| XML 校验方式 | 不能用单根严格解析器；用 `.NET XmlReader(ConformanceLevel.Fragment)` 或外包临时根标签解析 |
| 文件名前缀 | 层叠：`ChainedConverter#<Name>.mqres`；纯多语言：`MuLiDelimitedConverter#<Name>.mqres` |
| 名称一致性 | `<FileName>` 等于不含 `.mqres` 的文件名；`<Name>` 必须等于 `#` 之后的部分（不一致会产生重复资源） |
| 层叠顺序 | 第 1 层 `MemoQ.DocConverters.MuLiDelimited.MuLiDelimitedConverter`；最后一层 `MemoQ.DocConverters.RegexTagger.RegexConverter` |

## 2. 列含义内部枚举（实测锁死）

| 业务角色 | `Meaning` | `MeaningRaw` | `ForColumn` | `Lang` | `ShowInPreview` |
|---|---|---|---|---|---|
| 不导入 | `NotImported` | `0` | `""` | `""` | `False` |
| 上下文 / Key | `Context` | `1` | `""` | `""` | `True` |
| 注释 | `Comment` | `2` | 单源留 `""`（全行）；多源可填所属列 | `""` | `True` |
| 原文 | `SourceText` | `4` | `""` | `""` | `True` |
| 译文 | `Translation` | `5` | 所属 `SourceText` 列标（如 `C`） | memoQ 三位码 | `True` |
| **长度限制（字符数）** | **`NotImported`** | **`7`** | **分语种绑目标列（如 `D`）；全语种绑源列（如 `C`）** | `""` | **`True`** |

> 实测结论（memoQ 12.6）：
> - `LengthLimit` 在 XML 中沿用 `Meaning="NotImported"`，由 `MeaningRaw="7"` 承载限长含义；
> - `ForColumn` 指向目标列（如 `D`）时，仅该目标语生效字符上限，其他语种不受影响；
> - `ForColumn` 指向源列（如 `C`）时，该源列对应的全部目标语共享同一字符上限。

## 3. 多 Sheet 与列填充规则

- `ImportHiddenSheets="False"` 时，`<ColumnMeanings>` 里的 `<Sheet>` 块数与顺序严格对应工作簿中的**可见 Sheet**（已实测验证：即使第 1 个物理 Sheet 为隐藏页，`<Sheet>` #1 仍对应第 1 个可见页）。
- 可见说明页（如 `Information` / `Readme`）必须保留一个完整 `<Sheet>` 块且所有列设为 `NotImported`，不可省略该块。
- 每个 `<Sheet>` 块按导出惯例至少铺满 `A–Z`（26 列）；列数超过 26 时按 26 的倍数向上补齐（如 27–52 列补到 `AZ`）。

## 4. 关键属性组合（实测值）

### 已有译文导入状态
- 导入为已编辑（默认）：`TargetImportMode="ImportAsEdited" TargetImportModeRaw="0"`
- 导入为已确认并锁定：`TargetImportMode="ImportAsConfirmedAndLocked" TargetImportModeRaw="1"`

### 断句与换行（互斥红线）
- **单元格不分句（默认）**：
  `SegmentationMode="Never" ShouldSegmentSource="False" ShouldSegmentOnLineBreak="False" IncludeInlineTagOnLineBreak="False"`
- **按单元格硬回车断句（实测通过）**：
  `SegmentationMode="IfThereIsNoTarget" ShouldSegmentSource="True" ShouldSegmentOnLineBreak="True" IncludeInlineTagOnLineBreak="False"`
- **严禁同时启用** `ShouldSegmentOnLineBreak="True"` 与 `IncludeInlineTagOnLineBreak="True"`。

### Excel 选项默认值
```xml
<ExcelConfigOptions ExcludeHiddenRows="True" ImportHiddenSheets="False"
  ImportFormulas="False" OverwriteIgnoredFormulas="False"
  ImportIfBackground="False" MaintainInlineFormatting="False">
  <ExcludedBgColors />
</ExcelConfigOptions>
```

## 5. 常用 memoQ 三位语言码速查

| 常见表头 | 通用码 | 常见需确认的地区变体 |
|---|---|---|
| 简中 / `zh-CN` / `zh` | `zho-CN` | — |
| 台繁 / `zh-TW` | `zho-TW` | — |
| 港繁 / `zh-HK` | `zho-HK` | — |
| 英语 / `en` | `eng` | `eng-US` / `eng-GB` |
| 日语 / `ja` | `jpn` | — |
| 韩语 / `ko` | `kor` | — |
| 德语 / `de` | `ger` | `ger-DE` |
| 法语 / `fr` | `fre` | `fre-FR` |
| 西语 / `es` | `spa` | `spa-M9`（拉美西）/ `spa-ES` |
| 葡语 / `pt` | `por` | `por-BR`（巴葡）/ `por-PT` |
| 俄语 / `ru` | `rus` | — |
| 阿语 / `ar` | `ara` | — |
| 意语 / `it` | `ita` | — |
| 印尼语 / `id` | `ind` | — |
| 泰语 / `th` | `tha` | — |
| 土耳其语 / `tr` | `tur` | — |
| 越南语 / `vi` | `vie` | — |

## 6. 尚未在 12.6 实测验证的边界项

遇到以下需求时不得盲写 XML，须提示用户先由 memoQ 12.6 手工导出 1 份样本再对照实现：
- `Condition`（条件列）的 `MeaningRaw` 枚举值；
- `ImportIfBackground="True"` + `<ExcludedBgColors>` 的精确颜色序列化格式；
- 层叠中间插入 `RegexTextConverter` 按字面 `\n` 强拆段落的 `<ParagraphSettings>` 规则；
- 0 条 `<TaggerRule>` 的空层叠过滤器行为（当前 0 标签默认直接输出 `MuLiDelimitedConverter`）。
