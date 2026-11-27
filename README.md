# Smart Sheet Mate (智能表格助手)

一款面向基层教师和办公人员的本地化 Excel 数据映射与转换工具。
通过直观的可视化连线与拖拽操作，帮助用户快速将杂乱的源 Excel 数据，清洗、转换并填入标准模板中。

## 架构说明

本项目基于 **Electron + React (Vite) + TypeScript** 构建，完全抛弃了后端的依赖，实现轻量化、跨平台的桌面端部署：

- **渲染层 (前端)**: React 19 + Tailwind CSS + dnd-kit (拖拽库)
- **主进程 (后端)**: Electron + Node.js
- **Excel 处理**: SheetJS (`xlsx`) 用于源文件读取，ExcelJS/JSZip 用于 `.xlsx` 结构检查与 OOXML 最小修改；公式为空的 BIFF8 `.xls` 走 OLE2/BIFF 原格式最小写入。
- **打包分发**: Electron-builder (支持 Windows NSIS)

## 核心特性

- **数据隐私安全**: 所有操作均在本地离线完成，无任何云端上传，保护学生与教职工隐私数据。
- **表头辅助识别**: 提供表头范围建议，并允许用户在同一页面手工确认或修正；支持预览合并单元格。源文件选择后自动加载，确认两边表头后自动预填明确字段。
- **内置转换流水线**:
  - `TRIM` 去空格
  - `UPPER` / `LOWER` 大小写转换
  - `CROP` 智能截取
  - `REPLACE` 文本替换
  - `PREFIX` / `SUFFIX` 前后缀拼接
  - `SCORE_GRADE` 成绩分级
  - `ID_MASK` 证件号脱敏
- **多对一聚合**: 支持将源数据的多个字段（如：省、市、区）按指定符号拼接后填入同一个模板字段。
- **格式锁定**: 强制文本格式导出(`forceText`)，彻底解决长数字（如身份证、学号）被 Excel 科学计数法吞噬的问题。
- **模板格式边界**: 当前支持 `.xls`、`.xlsx`；输出保持与上传模板相同的格式和容器，不直接读取 `.numbers`。
- **能力边界**: 当前优先覆盖已验证的教师模板结构；陌生模板仍要求用户检查 Sheet、表头、数据起始行和填入计划，不承诺任意模板自动完成。

## 快速开始

### 1. 安装依赖

```bash
npm install
```

### 2. 开发模式联调

启动 Vite 本地服务，并随后拉起 Electron 窗口进行联调开发：

```bash
npm run dev:electron
```

### 3. 打包构建

构建 React 前端并使用 `electron-builder` 打包出 Windows 安装程序 (.exe)：

```bash
npm run build:electron
```

构建结果将输出在 `release/` 目录中。

## 目录结构

- `/src`: React 前端代码 (UI组件、Hooks、类型定义)
- `/electron`: Electron 主进程代码 (IPC 接口、窗口管理、Excel处理服务)
- `/dist`: Vite 构建的前端产物
- `/dist-electron`: `tsc` 编译后的主进程产物
- `/release`: 打包出的最终可执行文件

## 开发契约

模板识别、数据区域、填入计划和 Excel 导出的开发阶段、能力边界及验收标准统一维护在：

- [模板适配开发与验收契约](docs/template-adaptation-contract.md)

相关开发不得以单个模板或自动化测试通过替代该契约中的阶段验收。
