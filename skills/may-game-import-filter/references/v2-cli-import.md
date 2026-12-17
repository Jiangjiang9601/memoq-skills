# V2 扩展参考：通过 memoQ CLI / WSAPI 建项与带过滤器导入

> 仅在用户明确要求「顺便上传过滤器到 memoQ Server、按模板建项并自动导入 Excel」时阅读本文件。所有服务器写入操作均须先获用户当次明确确认。

## 1. 可选外部工具参考

- **memoq-cli**（社区开源 WSAPI/RSAPI 命令行工具：`https://github.com/iridescentding/memoq-cli`）：需本地配置 `~/.memoq/config.json` 指向目标 memoQ Server WSAPI 地址（切生产环境前须先确认 HTTPS 证书校验与账号权限）。
- **MemoQ_mcp**（社区开源只读 WSAPI 目录查询：`https://github.com/7dix/MemoQ_mcp`）：可用于查询服务器实际 WSDL 操作与参数结构。

## 2. 端到端步骤与当前支持状态

| 步骤 | 对应 WSAPI 接口 | `memoq-cli` 支持状态 | 说明 |
|---|---|---|---|
| 1. 上传 `.mqres` 过滤器 | `ImportNewAndPublish` (`FilterConfigs`) | **已实现**：`memoq resource importnewfilter <mqres> --name "<Name>"` | 返回新发布的过滤器资源 GUID (`FilterConfigResGuid`) |
| 2. 按模板创建项目 | `CreateProjectFromTemplate` | **已实现**：`memoq project createfromtemplate <TEMPLATE_GUID> -n "<项目名>" -s <源语> -l <目标语>` | 返回 `ProjectGuid` |
| 3. 带自定义过滤器导入 Excel | `ImportTranslationDocumentsWithFilterConfigResource`（或 `ImportTranslationDocumentOptions.FilterConfigResGuid`） | **待扩展**：上游 `file upload` 当前未暴露 `--filter-config-guid` | V2 启用前须在 `file_manager.py` 补传 `FilterConfigResGuid` 并在测试服实测 |
| 4. 导出回读验收 | `ExportTranslationDocument` / `memoq file download` | **已有下载命令，需测试服联调** | 导出后按 `Sheet + Key + 字段 + 语种` 逐格比对回填保真 |

## 3. 操作门禁

- 严禁未经用户当次明确确认执行任何 `resource importnewfilter`、`project createfromtemplate` 或 `file upload` 写入命令。
- 涉及两段接力流程（`ZH-EN_CJK` + `EN-Multi`）时，两阶段分属不同源语言项目，不可把同一文件用两份不同源语过滤器混导进同一个项目。
