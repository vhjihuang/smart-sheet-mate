# Smart Sheet Mate Agent Instructions

## 代码与沟通标准

1. 代码中不写注释。用命名、类型和拆分函数表达意图。仅保留工具必需的指令行，例如 `// @vitest-environment node`。
2. 变量、函数、模块、类型必须能直接说明用途。禁止 `msg`、`info`、`tmp`、`res` 这类缩写。
3. 工具指令、文档、提交信息、给用户的回复遵循 ASD-STE100：一句只表达一个意思，用主动语态，用受控词汇，不用比喻和口语。

## 数据安全与验证门禁

1. 禁止向 Git 提交包含真实学生姓名、身份证号、手机号或其他敏感信息的文件。
2. 测试样例必须先完成脱敏处理，再存入 `fixtures/template-corpus/`。
3. 提交代码前，必须运行以下检查并确保通过：`npm run lint`、`npx tsc -p tsconfig.app.json --noEmit`、`npm run electron:compile`、`npm run test`、`npm run test:s5-release`。

数据处理规则见 `docs/template-adaptation-contract.md`。
