/**
 * 任务库使用 Electron 内置的 node:sqlite，避免引入需要按 Electron ABI 重编译的原生依赖。
 * 打开时只做建表，不做业务判断；业务规则在 TaskManager。
 */
import { DatabaseSync } from "node:sqlite";

export const openTaskDatabase = (filePath: string): DatabaseSync => {
  const db = new DatabaseSync(filePath);
  db.exec("PRAGMA journal_mode = WAL;");
  db.exec("PRAGMA foreign_keys = ON;");
  applySchema(db);
  return db;
};

const applySchema = (db: DatabaseSync): void => {
  db.exec(`
    CREATE TABLE IF NOT EXISTS tasks (
      id TEXT PRIMARY KEY,
      status TEXT NOT NULL,
      source_path TEXT NOT NULL,
      target_path TEXT NOT NULL,
      working_path TEXT NOT NULL,
      output_path TEXT,
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL,
      error_message TEXT
    );

    CREATE TABLE IF NOT EXISTS tool_executions (
      id TEXT PRIMARY KEY,
      task_id TEXT NOT NULL,
      tool_name TEXT NOT NULL,
      arguments_json TEXT NOT NULL,
      result_json TEXT,
      status TEXT NOT NULL,
      started_at TEXT NOT NULL,
      finished_at TEXT,
      FOREIGN KEY(task_id) REFERENCES tasks(id)
    );

    CREATE TABLE IF NOT EXISTS issues (
      id TEXT PRIMARY KEY,
      task_id TEXT NOT NULL,
      type TEXT NOT NULL,
      severity TEXT NOT NULL,
      location_json TEXT,
      description TEXT NOT NULL,
      suggested_actions_json TEXT,
      status TEXT NOT NULL,
      resolution_json TEXT,
      created_at TEXT NOT NULL,
      resolved_at TEXT,
      FOREIGN KEY(task_id) REFERENCES tasks(id)
    );

    CREATE TABLE IF NOT EXISTS audit_logs (
      id TEXT PRIMARY KEY,
      task_id TEXT NOT NULL,
      actor TEXT NOT NULL,
      action TEXT NOT NULL,
      details_json TEXT,
      created_at TEXT NOT NULL,
      FOREIGN KEY(task_id) REFERENCES tasks(id)
    );

    CREATE TABLE IF NOT EXISTS chat_messages (
      id TEXT PRIMARY KEY,
      task_id TEXT NOT NULL,
      role TEXT NOT NULL,
      content TEXT NOT NULL,
      files_json TEXT,
      tool_name TEXT,
      tool_input_json TEXT,
      tool_output_json TEXT,
      status TEXT,
      created_at TEXT NOT NULL,
      FOREIGN KEY(task_id) REFERENCES tasks(id)
    );

    CREATE INDEX IF NOT EXISTS idx_tasks_status ON tasks(status);
    CREATE INDEX IF NOT EXISTS idx_tool_executions_task ON tool_executions(task_id);
    CREATE INDEX IF NOT EXISTS idx_issues_task ON issues(task_id);
    CREATE INDEX IF NOT EXISTS idx_audit_logs_task ON audit_logs(task_id);
    CREATE INDEX IF NOT EXISTS idx_chat_messages_task ON chat_messages(task_id);
  `);
};
