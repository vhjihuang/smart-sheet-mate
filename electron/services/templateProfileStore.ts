import * as path from "node:path";
import { app } from "electron";
import { TemplateProfileService } from "./templateProfileService";

let service: TemplateProfileService | null = null;

export const getTemplateProfileService = (): TemplateProfileService => {
  if (!service) {
    service = new TemplateProfileService(path.join(app.getPath("userData"), "template-profiles"));
  }
  return service;
};
