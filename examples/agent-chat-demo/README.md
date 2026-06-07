# 招采合同 Agent MVP

这个示例把原来的 agent chat demo 改造成“招采平台内置合同编辑页”的最小演示：

- 左侧展示招采平台已有的结构化信息。
- 中间挂载 `DocxEditor`，展示 Word-like 在线合同编辑器。
- 右侧挂载 `agentPanel`，通过对话读取合同、添加批注、提出修订建议。
- 顶部“生成合同初稿”按钮调用 DeepSeek，根据示例招采数据生成 DOCX 文档模型。
- 对话记录和保存版本计数用 `localStorage` 做 MVP 级持久化。

## 运行

首次运行需要先在仓库根目录安装依赖并构建本地 workspace 包：

```bash
set DEEPSEEK_API_KEY=sk-...
set DEEPSEEK_MODEL=deepseek-v4-flash
set DEEPSEEK_BASE_URL=https://api.deepseek.com
bun install --frozen-lockfile --backend=copyfile
bun run --filter @eigenpal/docx-editor-i18n build
bun run --filter @eigenpal/docx-editor-core build
bun run --filter @eigenpal/docx-editor-react build
bun run --filter @eigenpal/docx-editor-agents build
cd examples/agent-chat-demo
bun run dev
```

打开 http://localhost:3002。

`--backend=copyfile` 是 Windows 上避免 workspace symlink 路径过长问题的安装方式；macOS/Linux 可以按团队习惯使用普通 `bun install`。

## 演示路径

1. 点击“生成合同初稿”，确认中间编辑器加载合同内容。
2. 后端 `/api/generate-contract` 会调用 `deepseek-v4-flash` 生成结构化合同段落。
3. 在右侧 Agent 面板点击“检查付款条款”或输入自己的问题。
4. Agent 会先读取文档，再通过工具添加批注或提出可接受/拒绝的修订建议。
5. 点击“保存版本”可导出当前 DOCX，并更新页面上的版本状态。
6. 刷新页面，对话记录会从浏览器本地存储恢复。

## 这个 MVP 复用了什么

- `@eigenpal/docx-editor-react`：Word-like DOCX 编辑器、保存、打开、标题栏、右侧 Agent 面板槽位。
- `@eigenpal/docx-editor-core`：用 `createEmptyDocument` 构造合同初稿文档模型。
- `@eigenpal/docx-editor-agents`：`useDocxAgentTools`、工具 schema、工具执行器、聊天日志和输入框。
- DeepSeek Chat route：服务端负责 LLM 调用和工具 schema 暴露，真正的文档修改仍在浏览器端通过编辑器桥接完成。
- DeepSeek 生成 route：服务端负责把招采上下文生成结构化合同段落，前端再转换成编辑器文档模型。

## 生产化时需要替换的部分

- 示例招采数据要替换成平台真实项目、供应商、中标金额、履约周期等接口。
- `createContractDraftDocument()` 应替换为模板库、条款库和变量填充服务。
- `localStorage` 持久化应替换为后端会话表、工具调用日志、合同版本库和审计记录。
- 系统提示词和工具权限应按角色、合同状态、审批阶段配置化。
