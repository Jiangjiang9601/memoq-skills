# memoQ Skills

面向本地化 PM、本地化工程师与 AI Agent（Cindy / Claude Code / Codex 等）的 **memoQ 实战 Skill 集合**。

---

## 已收录 Skill

### [`memoq-excel-game-import-filter`](./skills/memoq-excel-game-import-filter) — 游戏多语言 Excel 分析与 memoQ 12.x 过滤器生成

输入一份游戏多语言 Excel（`.xlsx` / `.xlsm`），两步式自动完成表结构诊断与可直接导入 memoQ 12.x 的 `.mqres` 过滤器生成：

1. **只读体检与列角色诊断**（`scripts/analyze_game_excel.py`）
   - 自动识别全部 Sheet（可见/隐藏、说明页自动整页排除 `NotImported`）、隐藏行列、合并单元格、公式、空源行、重复原文与内容完全一致的重复源列；
   - 按语义识别 Key（`Context`）、原文（`SourceText`）、各目标语（`Translation`）、注释（`Comment`）、长度限制（`LengthLimit`）与不导入元数据（`NotImported`），对有歧义的区域语种码（如 `spa` / `spa-M9`、`por` / `por-BR`）显式提醒确认；
   - 自动识别游戏本地化常见的**两段接力流程（Pivot Workflow）**：表中同时存在中文 + 英文 + 其他小语种时，默认拆成成对的两份过滤器（① 中→英/日/韩/港台；② 英→其余全部小语种）；
   - 自动区分**分语种字符上限**（如 `English maximum` 仅绑英文列）与**全语种共享上限**（如 `All Limits` 绑源列）；
   - 仅扫描源列与非空译文列抽取安全正则候选（覆盖 `<color=...>`、Unreal 空闭合标签 `</>`、带空格变量 `{Menu Select}`、`%s/%d/%.1f/%02d`、字面 `\n` 等），自动隔离注释列符号，检出 ICU 嵌套花括号时主动告警暂停。
2. **确定性 `.mqres` 构建与校验**（`scripts/build_mqres.py`）
   - 自动按需输出 `ChainedConverter#<Name>.mqres`（多语言 + 正则层叠）或 `MuLiDelimitedConverter#<Name>.mqres`（0 标签纯多语言）；
   - 严格保证 UTF-8 带 BOM、CRLF 行尾、双根片段 XML、`<Name>` 与文件名 `#` 后一致，内置贪婪正则、换行断句/行内标签互斥、非法列标与重复绑定拦截；
   - 已有译文默认导入为 **已编辑（`ImportAsEdited`）**；支持按单元格硬回车断句（`ShouldSegmentOnLineBreak="True"`）；
   - 默认命名格式 `<YYYYMMDD>_<项目简称>_<文件名称>_<源语>-<目标>` 与 2 行不截断的中文极简描述。

> 以上全部 XML 结构与场景已在 **memoQ 12.6** 实机导入多份真实/教学游戏表格验证通过。

---

## 环境依赖

- Python 3.10+
- `openpyxl`：
  ```bash
  pip install openpyxl
  ```

---

## 安装与调用方式

### 1. 克隆仓库并安装到你的 Agent Skill 目录

```bash
git clone https://github.com/Jiangjiang9601/memoq-skills.git
```

将 `skills/memoq-excel-game-import-filter` 复制到你的工具技能目录：

- **全局可用（Cindy / Claude Code / Codex 共享目录）**：
  - Windows：`%USERPROFILE%\.agents\skills\memoq-excel-game-import-filter`
  - macOS / Linux：`~/.agents/skills/memoq-excel-game-import-filter`
- **仅限单个项目或单个 Cindy 伙伴使用**：
  - 复制到对应工作区下的 `.agents/skills/memoq-excel-game-import-filter`

重启或新开会话后生效。

### 2. 对话触发示例

直接把游戏 Excel 路径发给 Agent：

> 「这是一个游戏的 Excel 文本：`./game_strings.xlsx`，帮我分析各 Sheet 与列含义并生成 memoQ 过滤器。」

### 3. 也可以直接命令行使用内置脚本

```bash
# 1) 只读分析 Excel 并输出 Markdown 确认表
python skills/memoq-excel-game-import-filter/scripts/analyze_game_excel.py path/to/game.xlsx --markdown

# 2) 按确认后的 spec.json 生成 .mqres 并自动校验
python skills/memoq-excel-game-import-filter/scripts/build_mqres.py path/to/spec.json path/to/output_dir

# 3) 校验任意已生成的 .mqres 文件
python skills/memoq-excel-game-import-filter/scripts/build_mqres.py path/to/filter.mqres --validate
```

---

## 目录结构

```text
memoq-skills/
├── LICENSE
├── README.md
└── skills/
    └── memoq-excel-game-import-filter/
        ├── SKILL.md
        ├── agents/openai.yaml
        ├── scripts/
        │   ├── analyze_game_excel.py
        │   └── build_mqres.py
        └── references/
            ├── mqres-schema.md
            ├── game-regex-patterns.md
            └── v2-cli-import.md
```

---

## License

[MIT](./LICENSE)
