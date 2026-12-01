import fs from 'node:fs/promises';
import path from 'node:path';
import { createStaticServer } from './scripts/static-server.js';
import { distRoot } from './scripts/paths.js';
import { Server } from '@grapecity-software/js-collaboration';
import * as OT from '@grapecity-software/js-collaboration-ot';
import { type } from '@grapecity-software/spread-sheets-collaboration';
import { SqliteDb } from '@grapecity-software/js-collaboration-ot-sqlite';
import sqlite3 from 'sqlite3';

const preview = process.argv.includes('--preview');
const port = Number(process.env.PORT || 5188);
if (!Number.isInteger(port) || port < 1 || port > 65535) {
  console.error('PORT 必须是 1–65535 之间的整数。');
  process.exit(1);
}
try {
  await fs.access(path.join(distRoot, 'app.js'));
} catch {
  console.error(preview ? '未找到构建产物，请先运行 npm run build。' : '未找到 public/index.html。');
  process.exit(1);
}

const dbPath = path.resolve(process.env.DATABASE_PATH || 'data/collaboration.db');
await fs.mkdir(path.dirname(dbPath), { recursive: true });
const db = new sqlite3.Database(dbPath);
await new Promise((resolve, reject) => db.exec(`
  PRAGMA journal_mode=WAL;
  CREATE TABLE IF NOT EXISTS documents (id TEXT PRIMARY KEY, type TEXT NOT NULL, version INTEGER NOT NULL, snapshot_version INTEGER NOT NULL);
  CREATE TABLE IF NOT EXISTS operations (doc_id TEXT NOT NULL, version INTEGER NOT NULL, operation TEXT NOT NULL, PRIMARY KEY(doc_id, version));
  CREATE TABLE IF NOT EXISTS snapshot_fragments (doc_id TEXT NOT NULL, fragment_id TEXT NOT NULL, data TEXT NOT NULL, PRIMARY KEY(doc_id, fragment_id));
`, error => error ? reject(error) : resolve()));
OT.TypesManager.register(type);
const server = createStaticServer({ root: distRoot, runtimeConfig: { licenseKey: process.env.SPREADJS_LICENSE || '' } });
const collaborationServer = new Server({ httpServer: server });
if (process.env.SPREADJS_LICENSE) collaborationServer.licenseKey = process.env.SPREADJS_LICENSE;
if (process.env.SPREADJS_SERVER_LICENSE) collaborationServer.serverLicenseKey = process.env.SPREADJS_SERVER_LICENSE;
collaborationServer.useFeature(OT.documentFeature(new OT.DocumentServices({ db: new SqliteDb(db) })));
server.on('error', error => {
  console.error(error.code === 'EADDRINUSE' ? `端口 ${port} 已被占用，请设置 PORT 后重试。` : error.message);
  process.exitCode = 1;
});
server.listen(port, process.env.HOST || '127.0.0.1', () => {
  console.log(`任务管理${preview ? '（构建预览）' : ''}：http://localhost:${port}`);
  console.log('按 Ctrl+C 停止服务。');
});
for (const signal of ['SIGINT', 'SIGTERM']) process.on(signal, () => {
  server.close(() => db.close());
  server.closeAllConnections();
  setTimeout(() => process.exit(0), 1000).unref();
});
