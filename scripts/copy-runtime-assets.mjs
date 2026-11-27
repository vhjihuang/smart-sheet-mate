#!/usr/bin/env node
/**
 * 把 Agent 运行时需要的文档资源复制进 dist-electron：
 *   skills/**（SKILL.md、references 等，不含 .ts 源码）
 *
 * 应用内 Agent 读取 dist-electron/skills 下的判断依据。
 * 由 npm run electron:compile 调用。
 */
import { cp } from "node:fs/promises";
import * as path from "node:path";
import { fileURLToPath } from "node:url";

const projectRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const skillsSource = path.join(projectRoot, "skills");
const skillsTarget = path.join(projectRoot, "dist-electron/skills");

await cp(skillsSource, skillsTarget, {
  recursive: true,
  // 只带文档与参考资料；脚本由 tsc 编译产出，不复制 .ts 源码
  filter: (src) => !src.endsWith(".ts"),
});
process.stdout.write("[copy-runtime-assets] dist-electron/skills\n");
