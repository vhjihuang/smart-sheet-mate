# Smart Sheet Mate（智能表格助手）

面向基层教师和办公人员的桌面端 Excel 模板映射、学生数据匹配与保真导出工具。

## 架构说明

本项目基于 **Electron + React 19 (Vite) + TypeScript + SQLite (`node:sqlite`)** 构建，采用对话驱动与本地计算分离架构：

- **渲染层（前端）**：React 19 + Base UI + Tailwind CSS v4，提供对话工作台、匹配纠偏页、计划确认对话框、工作副本预览与任务列表。
- **主进程（本地服务）**：Electron + Node.js，负责文件读取、学生匹配计算、任务状态机与 SQLite 审计日志、工作副本隔离备份与崩溃恢复。
- **大模型交互**：基于 Vercel AI SDK 与 `@ai-sdk/openai-compatible` 接入用户配置的 OpenAI 兼容模型（默认预设含 DeepSeek、OpenAI 及自定义接口）。Agent 仅调用只读工具分析结构与生成计划，没有直接写文件或导出权限。
- **保真导出引擎**：
  - `.xlsx`：通过 OOXML 局部文本补丁写入目标单元格，保留原工作簿样式、公式、合并、数据验证、条件格式及其他工作表。
  - `.xls`：对不含公式的 BIFF8 工作簿执行原格式二进制最小写入，保持扩展名与容器不变。

## 数据隐私与边界

- 所有文件读取、匹配计算、工作副本修改与最终导出均在本地完成。
- 与大模型对话时，应用会向用户配置的模型接口发送表头名称、模板结构摘要和脱敏后的样例值，用于语义映射与计划生成。
- 原始模板与源文件始终保持只读。所有增量修改先写入独立任务工作副本，并在导出时输出为新文件。

## 核心工作流

1. **空白模板整段填入**：选择源文件与模板 → 对话分析表头与字段映射 → 生成带校验凭证（`planToken`）的填入计划 → 在确认对话框核对并导出新文件。
2. **已有学生表增量匹配**：选择源文件与模板 → 检查唯一匹配键 → 预览匹配、歧义、缺失与冲突行 → 在「处理匹配」页逐行裁决或人工改值 → 写入工作副本（自动备份，支持回滚）→ 导出更新后的文件。
3. **内置转换规则**：支持 `TRIM`、`UPPER`、`LOWER`、`CROP`、`REPLACE`、`PREFIX`、`SUFFIX`、`DATE_FORMAT`、`ID_BIRTHDATE`、`ID_AGE`、`SCORE_GRADE`、`ID_MASK`，以及固定值列与序号列生成。

## 快速开始

### 1. 安装依赖

```bash
npm install
```

### 2. 开发模式联调

启动 Vite 开发服务并拉起 Electron 窗口：

```bash
npm run dev:electron
```

### 3. 校验与测试

```bash
npm run lint
npx tsc -p tsconfig.app.json --noEmit
npm run electron:compile
npm run test
npm run test:template-corpus
npm run test:s5-release
```

### 4. 打包构建

构建前端与主进程并通过 `electron-builder` 输出安装包（支持 macOS arm64 `dmg`/`zip` 与 Windows `nsis`）：

```bash
npm run build:electron
```

构建产物输出在 `release/` 目录中。

## 目录结构

- `src/`：React 前端页面、对话框组件与工具函数
- `electron/`：Electron 主进程入口、IPC 接口、LLM 会话引擎、SQLite 任务管理与 Excel 保真导出服务
- `shared/`：前后端共享的类型定义、转换流水线、源行过滤与模板档案规则
- `skills/excel-template-fill/`：应用内 Agent 技能指令与外部脚本入口
- `fixtures/template-corpus/`：脱敏后的回归测试模板语料库
- `docs/`：数据处理规则与架构说明

## 数据处理规则

模板读写、冲突拦截、格式保护、共享字符串擦除与写后校验规则维护在：

- [数据处理规则](docs/template-adaptation-contract.md)

开发与沟通标准维护在：

- [开发规范](AGENTS.md)
