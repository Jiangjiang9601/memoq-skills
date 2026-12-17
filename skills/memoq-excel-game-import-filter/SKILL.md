---
name: memoq-excel-game-import-filter
description: 分析游戏多语言 Excel 文本并生成可直接导入 memoQ 12.x 的多语言分隔文本过滤器 / 层叠过滤器（.mqres），支持多 Sheet、隐藏页、长度限制列、已有译文（已编辑）、换行断句、变量与富文本标签正则保护，以及「中→英日韩繁 / 英→小语种」两段接力拆套。当用户说「这是一个游戏的 Excel 文本」「帮我分析游戏 Excel」「生成游戏 memoQ 过滤器」或提供游戏多语言表格准备导入 memoQ 时使用。不负责非表格格式（Word/IDML/XML/JSON 过滤器）及 memoQ 服务器故障排查。
---

# memoQ 游戏 Excel 过滤器与导入配置

根据真实游戏多语言 Excel，先诊断表结构与标签，再生成合规、可直接导入 memoQ 12.x 的 `.mqres` 过滤器配置。

## 核心工作流（两步式防错）

### Step 1：只读分析并出确认表（默认不直接出文件）

收到游戏 Excel 路径后，先运行只读分析脚本：

```powershell
python "<skill_dir>\scripts\analyze_game_excel.py" "<excel_path>" --markdown
```

向用户输出紧凑的确认表，包含 4 部分：
1. **Sheet 盘点与体检告警**：列出全部 Sheet 的物理顺序、可见/隐藏状态、行列数、是否说明页（`Information`/`Readme` 等可见说明页整页设 `NotImported`），以及隐藏行列、合并单元格、公式、筛选、背景色差异、空源行、重复原文和相同内容重复列（如 `Text` 与 `zh-CN` 完全一致）的告警。
2. **逐 Sheet · 字段组 · 列映射确认表**：按语义（不按列位）给出每列的建议角色、`ForColumn`、memoQ 三位语言码及预期句段数；对有歧义的表头或地区变体语言码（如 `eng` vs `eng-US`、`spa` vs `spa-M9`、`por` vs `por-BR`）直接标红追问，绝不按列序硬猜。
3. **正则标签候选表**：仅基于候选 `SourceText` 与非空 `Translation` 列扫描结果列出建议规则、标签类型（`Open`/`Close`/`Empty`）、命中次数与真实样句；高误伤片段（`[...]`、`$`、`@`、疑似笔误 `\d%`）单独提醒、不自动加入。
4. **命名、描述与断句预览**：给出按规范生成的配置名、中文极简描述、输出目录及断句策略。

> 当用户明确说「直接输出 / 按默认生成」且结构无严重歧义时，可在报告分析结果的同时直接进入 Step 2；发现严重歧义（如多组源列归属不明、表头无法识别语言）仍须先确认再生成。

### Step 2：生成 `.mqres` 并自动校验

将确认后的映射写成 spec JSON，运行生成器：

```powershell
python "<skill_dir>\scripts\build_mqres.py" "<spec.json>" "<output_dir>"
```

生成后必须完成并汇报以下校验：
- 脚本自动校验：UTF-8 带 BOM、CRLF 行尾（0 孤立 LF）、双根片段级 XML、`<Name>` 与文件名 `#` 后严格一致；
- 如含正则层，用 PowerShell `.NET [regex]::Matches` 对源文（及已有译文）列全量试跑，确认命中数准确且 0 误报；
- 交付必须附：**实际输出绝对路径 + 配置名 + 逐列核对表 + 未实机验证项 + 导入后检查提醒**（原文/译文/Key/注释/限长/标签/导出回读）。

## 领域规则（已在 memoQ 12.6 实测验证）

1. **两段接力拆套（Pivot Workflow）**：
   - 当表格**同时存在中文列 + 英文列（无论英文列是否为空）+ 至少 1 个除中/英/日/韩/繁中外的其他小语种列**时，默认自动生成成对的 **2 份过滤器**：
     - **阶段 1（中→英/日/韩/繁）**：中文为 `SourceText`，仅英/日/韩/台繁/港繁为 `Translation`（绑中文列），其余小语种 `NotImported`，命名末尾用 `ZH-EN_CJK`（或 1–3 语时写具体码）；
     - **阶段 2（英→其他小语种）**：英文为 `SourceText`，其余全部小语种为 `Translation`（绑英文列），中文列与日/韩/繁中默认 `NotImported`，命名末尾用 `EN-Multi`；两份共用同一套正则保护规则，通用限长列在阶段 2 改绑英文源列。
   - 若只有中+英/日/韩/繁，或只有英+小语种，只生成 1 份，不强行拆套。

2. **列角色与已有译文**：
   - 译文列已有内容默认 `TargetImportMode="ImportAsEdited"`（导入为已编辑，不自动确认锁定）。
   - Key 类唯一标识走 `Context`；同时存在流水号 `ID` 与语义 `Unique Name` 时，优先把语义列设 `Context`、流水号改 `Comment` 或 `NotImported`。
   - 单源列场景下 `Comment` 列的 `ForColumn` 留空 `""`；多源列场景需逐组核对 `ForColumn` 并提前告知预期总条数（行数 × 源列数）。
   - 长度限制列自动区分：**分语种限长**（如 `English maximum`）`ForColumn` 指向对应目标语列；**全语种共享限长**（如 `All Limits` / `字符限制`）`ForColumn` 指向源列。

3. **多 Sheet 与隐藏页**：
   - 保持 `ImportHiddenSheets="False"` 时，`<ColumnMeanings>` 中 `<Sheet>` 块数与顺序严格对应**可见 Sheet**（跳过隐藏 Sheet，即使隐藏 Sheet 排在第一位）。
   - 若可见 Sheet 间源语言不同或表头行号不同，提示拆分配置或先整理表格，不硬揉进同一份 `.mqres`。

4. **换行与断句互斥**：
   - 单元格无硬回车且不需拆句时，默认 `SegmentationMode="Never"`、`ShouldSegmentSource="False"`、`ShouldSegmentOnLineBreak="False"`、`IncludeInlineTagOnLineBreak="False"`。
   - 需要按单元格硬回车断句时，使用 `SegmentationMode="IfThereIsNoTarget"`、`ShouldSegmentSource="True"`、`ShouldSegmentOnLineBreak="True"`、`IncludeInlineTagOnLineBreak="False"`。
   - **`ShouldSegmentOnLineBreak` 与 `IncludeInlineTagOnLineBreak` 严禁同时为 `True`**。字面 `\n` 统一用正则标注器 `\\n` 保护。

5. **正则标注层与纯过滤器选择**：
   - 检出需保护的标签/变量/字面 `\n` 时，输出 `ChainedConverter#<Name>.mqres`（多语言层在前，正则层永远在最后）。
   - 源/译文列 0 标签时，默认输出纯 `MuLiDelimitedConverter#<Name>.mqres`，不盲塞未验证的通用正则（用户要求预置基线时除外）。
   - 详细正则规范与避坑规则见 [references/game-regex-patterns.md](references/game-regex-patterns.md)。

6. **命名与中文极简描述**：
   - 命名格式：`<YYYYMMDD>_<项目简称>_<文件名称>_<源语>-<目标>`（同日改版末尾加 `_v2`）；目标语 1–3 个写具体缩写，≥4 个写 `Multi`（接力第一轮写 `ZH-EN_CJK`）。自动清除 `#/\:*?"<>|`；原文件名过长时在 Step 1 给出简短别名确认。
   - 描述（`<Description>`）：中文极简 4 段，控制在 **约 60 字（memoQ 弹窗 2 行内）**，不写 `NotImported` 列，不写「已验证导入」：
     `<表数>表｜<导入列映射>｜<已编辑/已确认锁定>·<不分句/换行断句>｜<正则:摘要 或 无标签>`

## 安全与边界红线

- **只读源目录**：严禁修改、移动或重命名用户的源 Excel 及其所在客户目录；`.mqres` 仅写入用户指定的输出目录（未指定时默认写工作区临时目录并在 Step 1 说明）。
- **未验证不盲写**：不凭记忆编造未实测的 XML 字段或语言码；具体 XML 结构与语言码查阅 [references/mqres-schema.md](references/mqres-schema.md)。
- **V2 服务器操作门禁**：若用户进一步要求将 `.mqres` 上传 memoQ Server、按模板建项或自动导入文件，先读 [references/v2-cli-import.md](references/v2-cli-import.md)，所有服务器写入动作必须先获用户当次明确确认。
