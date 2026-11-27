#!/usr/bin/env node
/**
 * 通过 CDP 驱动已启动的 Electron 渲染进程。
 * 依赖 Node 22+ 的全局 fetch / WebSocket，不引入任何第三方包。
 *
 * 用法：
 *   node scripts/verify/cdp.mjs targets
 *   node scripts/verify/cdp.mjs eval "document.body.innerText.slice(0,300)"
 *   node scripts/verify/cdp.mjs shot .audit/verify/xxx/home.png
 *
 * 环境变量 SSM_CDP 可覆盖调试端口，默认 http://127.0.0.1:9222
 */
import { writeFile } from "node:fs/promises";

const ENDPOINT = process.env.SSM_CDP || "http://127.0.0.1:9222";

const fail = (message) => {
  console.error(message);
  process.exit(1);
};

const listTargets = async () => {
  try {
    const response = await fetch(`${ENDPOINT}/json/list`);
    return await response.json();
  } catch {
    fail(`连不上 ${ENDPOINT}，确认启动时带了 --remote-debugging-port=9222`);
  }
};

const connect = async (target) => {
  if (typeof WebSocket === "undefined") fail("需要 Node 22+（没有全局 WebSocket）");
  const socket = new WebSocket(target.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => {
    socket.addEventListener("open", resolve, { once: true });
    socket.addEventListener("error", () => reject(new Error("CDP WebSocket 连接失败")), { once: true });
  });

  let messageId = 0;
  const pending = new Map();
  socket.addEventListener("message", (event) => {
    const message = JSON.parse(event.data);
    const handler = pending.get(message.id);
    if (!handler) return;
    pending.delete(message.id);
    if (message.error) handler.reject(new Error(message.error.message));
    else handler.resolve(message.result);
  });

  const send = (method, params = {}) => new Promise((resolve, reject) => {
    const id = ++messageId;
    pending.set(id, { resolve, reject });
    socket.send(JSON.stringify({ id, method, params }));
  });

  return { socket, send };
};

const [command, ...args] = process.argv.slice(2);
const targets = await listTargets();
const page = targets.find((target) => target.type === "page" && /localhost|file:/.test(target.url))
  || targets.find((target) => target.type === "page");

if (!page) fail("没有渲染进程页面，应用可能未启动或窗口未加载");

if (command === "targets") {
  for (const target of targets) {
    console.log(`${target.type}\t${target.title}\t${target.url}`);
  }
  process.exit(0);
}

if (command === "eval") {
  const expression = args.join(" ");
  if (!expression) fail("eval 需要一段 JavaScript 表达式");
  const { socket, send } = await connect(page);
  const result = await send("Runtime.evaluate", {
    expression,
    awaitPromise: true,
    returnByValue: true,
  });
  if (result.exceptionDetails) fail(result.exceptionDetails.text);
  console.log(JSON.stringify(result.result?.value ?? result.result, null, 2));
  socket.close();
  process.exit(0);
}

if (command === "shot") {
  const output = args[0] || "screenshot.png";
  const { socket, send } = await connect(page);
  const result = await send("Page.captureScreenshot", { format: "png" });
  await writeFile(output, Buffer.from(result.data, "base64"));
  console.log(`已保存 ${output}`);
  socket.close();
  process.exit(0);
}

console.log("用法: cdp.mjs targets | eval <js> | shot <file>");
process.exit(1);
