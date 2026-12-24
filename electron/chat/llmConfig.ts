import { app, safeStorage } from 'electron';
import * as fs from 'fs';
import * as path from 'path';
import { createOpenAICompatible } from '@ai-sdk/openai-compatible';

export interface LlmProviderPreset {
  id: string;
  label: string;
  baseURL: string;
  model: string;
}

export const LLM_PROVIDER_PRESETS: LlmProviderPreset[] = [
  { id: 'deepseek', label: 'DeepSeek', baseURL: 'https://api.deepseek.com/v1', model: 'deepseek-chat' },
  { id: 'openai', label: 'OpenAI', baseURL: 'https://api.openai.com/v1', model: 'gpt-4o-mini' },
  { id: 'ollama', label: 'Ollama（本地离线）', baseURL: 'http://127.0.0.1:11434/v1', model: 'qwen2.5:7b' },
  { id: 'custom', label: '自定义（OpenAI 兼容）', baseURL: '', model: '' },
];

export interface LlmConfig {
  providerId: string;
  baseURL: string;
  model: string;
  apiKey: string;
}

const CONFIG_FILE_NAME = 'llm.config.json';

export const getConfigPath = () => path.join(app.getPath('userData'), CONFIG_FILE_NAME);

interface StoredLlmConfig extends Partial<LlmConfig> {
  apiKeyEncrypted?: string;
}

const canEncryptSecrets = (): boolean => {
  try {
    return Boolean(safeStorage?.isEncryptionAvailable?.());
  } catch {
    return false;
  }
};

const decryptApiKey = (stored: StoredLlmConfig): string => {
  if (stored.apiKeyEncrypted && canEncryptSecrets()) {
    try {
      return safeStorage.decryptString(Buffer.from(stored.apiKeyEncrypted, 'base64'));
    } catch {
      return '';
    }
  }
  return stored.apiKey || '';
};

const readConfigFile = (): StoredLlmConfig => {
  try {
    return JSON.parse(fs.readFileSync(getConfigPath(), 'utf8')) as StoredLlmConfig;
  } catch {
    return {};
  }
};

export const loadLlmConfig = (): LlmConfig => {
  const file = readConfigFile();
  const providerId = file.providerId || process.env['SMART_SHEET_LLM_PROVIDER'] || 'deepseek';
  const preset = LLM_PROVIDER_PRESETS.find((item) => item.id === providerId) ?? LLM_PROVIDER_PRESETS[0];
  return {
    providerId: preset.id,
    baseURL: file.baseURL || process.env['SMART_SHEET_LLM_BASE_URL'] || preset.baseURL,
    model: file.model || process.env['SMART_SHEET_LLM_MODEL'] || preset.model,
    apiKey: decryptApiKey(file) || process.env['SMART_SHEET_LLM_API_KEY'] || '',
  };
};

export const saveLlmConfig = (patch: Partial<LlmConfig>): void => {
  const next: LlmConfig = { ...loadLlmConfig(), ...patch };
  const target = getConfigPath();
  fs.mkdirSync(path.dirname(target), { recursive: true });
  const stored: StoredLlmConfig = {
    providerId: next.providerId,
    baseURL: next.baseURL,
    model: next.model,
  };
  if (next.apiKey) {
    if (canEncryptSecrets()) {
      stored.apiKeyEncrypted = safeStorage.encryptString(next.apiKey).toString('base64');
    } else {
      stored.apiKey = next.apiKey;
    }
  }
  fs.writeFileSync(target, JSON.stringify(stored, null, 2), { encoding: 'utf8', mode: 0o600 });
};

export const describeLlmConfig = () => {
  const config = loadLlmConfig();
  return {
    providerId: config.providerId,
    baseURL: config.baseURL,
    model: config.model,
    hasApiKey: config.providerId === 'ollama' || config.apiKey.length > 0,
    presets: LLM_PROVIDER_PRESETS,
    configPath: getConfigPath(),
  };
};

export const createLlmModel = (config: LlmConfig) => {
  if (!config.baseURL) {
    throw new Error('[llm] 未配置模型地址，请打开右上角「模型设置」选择供应商或填写自定义地址');
  }
  const requiresApiKey = config.providerId !== 'ollama';
  if (requiresApiKey && !config.apiKey) {
    throw new Error('[llm] 未配置 API Key，请打开右上角「模型设置」填写，或设置环境变量 SMART_SHEET_LLM_API_KEY');
  }
  const provider = createOpenAICompatible({
    name: config.providerId,
    baseURL: config.baseURL,
    apiKey: config.apiKey || 'ollama',
  });
  return provider(config.model);
};
