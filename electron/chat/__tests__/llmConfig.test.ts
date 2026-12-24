// @vitest-environment node
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";

const mockState = vi.hoisted(() => ({
  userDataDir: "",
  encryptionAvailable: true,
}));

vi.mock("electron", () => ({
  app: {
    getPath: () => mockState.userDataDir,
  },
  safeStorage: {
    isEncryptionAvailable: () => mockState.encryptionAvailable,
    encryptString: (plainText: string) => Buffer.from(`enc:${plainText}`, "utf8"),
    decryptString: (cipherBuffer: Buffer) => cipherBuffer.toString("utf8").replace(/^enc:/, ""),
  },
}));

import {
  LLM_PROVIDER_PRESETS,
  createLlmModel,
  describeLlmConfig,
  getConfigPath,
  loadLlmConfig,
  saveLlmConfig,
} from "../llmConfig";

const savedEnv = {
  provider: process.env.SMART_SHEET_LLM_PROVIDER,
  baseURL: process.env.SMART_SHEET_LLM_BASE_URL,
  model: process.env.SMART_SHEET_LLM_MODEL,
  apiKey: process.env.SMART_SHEET_LLM_API_KEY,
};

beforeEach(async () => {
  mockState.userDataDir = await fs.mkdtemp(path.join(os.tmpdir(), "ssm-llm-config-"));
  mockState.encryptionAvailable = true;
  delete process.env.SMART_SHEET_LLM_PROVIDER;
  delete process.env.SMART_SHEET_LLM_BASE_URL;
  delete process.env.SMART_SHEET_LLM_MODEL;
  delete process.env.SMART_SHEET_LLM_API_KEY;
});

afterEach(async () => {
  if (savedEnv.provider === undefined) delete process.env.SMART_SHEET_LLM_PROVIDER;
  else process.env.SMART_SHEET_LLM_PROVIDER = savedEnv.provider;
  if (savedEnv.baseURL === undefined) delete process.env.SMART_SHEET_LLM_BASE_URL;
  else process.env.SMART_SHEET_LLM_BASE_URL = savedEnv.baseURL;
  if (savedEnv.model === undefined) delete process.env.SMART_SHEET_LLM_MODEL;
  else process.env.SMART_SHEET_LLM_MODEL = savedEnv.model;
  if (savedEnv.apiKey === undefined) delete process.env.SMART_SHEET_LLM_API_KEY;
  else process.env.SMART_SHEET_LLM_API_KEY = savedEnv.apiKey;
  await fs.rm(mockState.userDataDir, { recursive: true, force: true });
});

describe("llmConfig", () => {
  it("包含本地离线 Ollama 预设且无需 API Key 即可创建模型", () => {
    expect(LLM_PROVIDER_PRESETS.some((preset) => preset.id === "ollama")).toBe(true);
    saveLlmConfig({
      providerId: "ollama",
      baseURL: "http://127.0.0.1:11434/v1",
      model: "qwen2.5:7b",
      apiKey: "",
    });

    const described = describeLlmConfig();
    expect(described.providerId).toBe("ollama");
    expect(described.hasApiKey).toBe(true);
    expect(() => createLlmModel(loadLlmConfig())).not.toThrow();
  });

  it("safeStorage 可用时加密写入 apiKey 且不落盘明文", async () => {
    saveLlmConfig({
      providerId: "deepseek",
      apiKey: "sk-secret-value",
    });

    const rawFile = JSON.parse(await fs.readFile(getConfigPath(), "utf8")) as Record<string, unknown>;
    expect(rawFile.apiKey).toBeUndefined();
    expect(typeof rawFile.apiKeyEncrypted).toBe("string");
    expect(loadLlmConfig().apiKey).toBe("sk-secret-value");
  });

  it("safeStorage 不可用时回退保存并可正常读取", async () => {
    mockState.encryptionAvailable = false;
    saveLlmConfig({
      providerId: "openai",
      baseURL: "https://api.openai.com/v1",
      model: "gpt-4o-mini",
      apiKey: "sk-fallback-key",
    });

    const rawFile = JSON.parse(await fs.readFile(getConfigPath(), "utf8")) as Record<string, unknown>;
    expect(rawFile.apiKey).toBe("sk-fallback-key");
    expect(loadLlmConfig().apiKey).toBe("sk-fallback-key");
  });

  it("缺少模型地址或云端 API Key 时抛出明确错误", () => {
    expect(() => createLlmModel({
      providerId: "custom",
      baseURL: "",
      model: "test",
      apiKey: "sk-1",
    })).toThrow("未配置模型地址");

    expect(() => createLlmModel({
      providerId: "deepseek",
      baseURL: "https://api.deepseek.com/v1",
      model: "deepseek-chat",
      apiKey: "",
    })).toThrow("未配置 API Key");
  });
});
