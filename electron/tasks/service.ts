import { app } from "electron";
import * as path from "node:path";
import type { DatabaseSync } from "node:sqlite";
import { openTaskDatabase } from "./database";
import { TaskManager } from "./TaskManager";
import { TaskRepository } from "./TaskRepository";

let database: DatabaseSync | null = null;
let manager: TaskManager | null = null;

/** 主进程内单例；数据库放在用户数据目录，Renderer 不直接访问。 */
export const getTaskManager = (): TaskManager => {
  if (manager) return manager;
  const databasePath = path.join(app.getPath("userData"), "tasks.sqlite");
  database = openTaskDatabase(databasePath);
  manager = new TaskManager(new TaskRepository(database));
  return manager;
};

export const closeTaskManager = (): void => {
  manager = null;
  database?.close();
  database = null;
};
