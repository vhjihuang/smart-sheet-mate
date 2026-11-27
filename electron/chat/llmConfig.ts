import { app } from 'electron';
import * as fs from 'fs';
import * as path from 'path';
import { createOpenAICompatible } from '@ai-sdk/openai-compatible';

/**
 * 供应商预设：默认 DeepSeek，全部通过 OpenAI 兼容协议接入。
 * 换国内其他服务或换成国外服务时，只需改配置或在此追加预设，不动调用代码。
 */
export interface LlmProviderPreset {
  id: string;
  label: string;
  baseURL: string;
  model: string;
}

export const LLM_PROVIDER_PRESETS: LlmProviderPreset[] = [
  { id: 'deepseek', label: 'DeepSeek', baseURL: 'https://api.deepseek.com/v1', model: 'deepseek-chat' },
  { id: 'openai', label: 'OpenAI', baseURL: 'https://api.openai.com/v1', model: 'gpt-4o-mini' },
  { id: 'custom', label: '自定义（OpenAI 兼容）', baseURL: '', model: '' },
];

export interface LlmConfig {
  providerId: string;
  baseURL: string;
  model: string;
  apiKey: string;
}

const CONFIG_FILE_NAME = 'llm.config.json';

/** 配置文件放在应用数据目录，不写进仓库 */
export const getConfigPath = () => path.join(app.getPath('userData'), CONFIG_FILE_NAME);

const readConfigFile = (): Partial<LlmConfig> => {
  try {
    return JSON.parse(fs.readFileSync(getConfigPath(), 'utf8')) as Partial<LlmConfig>;
  } catch {
    return {};
  }
};

/**
 * 配置优先级：本地配置文件 → 环境变量 → 预设默认值。
 * API Key 只从配置文件或环境变量读取，不允许写死在代码里。
 */
export const loadLlmConfig = (): LlmConfig => {
  const file = readConfigFile();
  const providerId = file.providerId || process.env['SMART_SHEET_LLM_PROVIDER'] || 'deepseek';
  const preset = LLM_PROVIDER_PRESETS.find((item) => item.id === providerId) ?? LLM_PROVIDER_PRESETS[0];
  return {
    providerId: preset.id,
    baseURL: file.baseURL || process.env['SMART_SHEET_LLM_BASE_URL'] || preset.baseURL,
    model: file.model || process.env['SMART_SHEET_LLM_MODEL'] || preset.model,
    apiKey: file.apiKey || process.env['SMART_SHEET_LLM_API_KEY'] || '',
  };
};

/** 增量写入配置；apiKey 只在用户显式传入时才改动 */
export const saveLlmConfig = (patch: Partial<LlmConfig>): void => {
  const next: LlmConfig = { ...loadLlmConfig(), ...patch };
  const target = getConfigPath();
  fs.mkdirSync(path.dirname(target), { recursive: true });
  fs.writeFileSync(target, JSON.stringify(next, null, 2), 'utf8');
};

/** 回传给渲染层时抹掉 apiKey，只说明是否已配置 */
export const describeLlmConfig = () => {
  const config = loadLlmConfig();
  return {
    providerId: config.providerId,
    baseURL: config.baseURL,
    model: config.model,
    hasApiKey: config.apiKey.length > 0,
    presets: LLM_PROVIDER_PRESETS,
    configPath: getConfigPath(),
  };
};

/** 创建模型实例：换供应商只改配置，不触碰调用代码 */
export const createLlmModel = (config: LlmConfig) => {
  if (!config.baseURL) {
    throw new Error('[llm] 未配置模型地址，请打开右上角「模型设置」选择供应商或填写自定义地址');
  }
  if (!config.apiKey) {
    throw new Error('[llm] 未配置 API Key，请打开右上角「模型设置」填写，或设置环境变量 SMART_SHEET_LLM_API_KEY');
  }
  const provider = createOpenAICompatible({
    name: config.providerId,
    baseURL: config.baseURL,
    apiKey: config.apiKey,
  });
  return provider(config.model);
};
