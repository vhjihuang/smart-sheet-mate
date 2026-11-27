import * as path from "node:path";
import { app } from "electron";
import { TemplateProfileService } from "./templateProfileService";

let service: TemplateProfileService | null = null;

/** userData 下的档案目录单例；只在 main 进程初始化。 */
export const getTemplateProfileService = (): TemplateProfileService => {
  if (!service) {
    service = new TemplateProfileService(path.join(app.getPath("userData"), "template-profiles"));
  }
  return service;
};
