import fs from 'node:fs/promises';
import path from 'node:path';
import { createStaticServer } from './scripts/static-server.js';
import { distRoot } from './scripts/paths.js';
import { structureGuardMessage } from './public/shared-model.js';
import { demoReadOnlyMessage, demoRoomNeedsEditorMessage, findDemoUser } from './public/demo-users.js';
import { Server } from '@grapecity-software/js-collaboration';
import * as OT from '@grapecity-software/js-collaboration-ot';
import { presenceFeature } from '@grapecity-software/js-collaboration-presence';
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
const documents = new OT.DocumentServices({ db: new SqliteDb(db) });

documents.use('submit', async ({ connection, request }, next) => {
  const user = connection?.tags.get('demoUser');
  if (!user?.canEdit) {
    const message = request.op.create ? demoRoomNeedsEditorMessage : demoReadOnlyMessage;
    return next(new Error(message));
  }
  return next();
});

function workspaceIssues(rows) {
  const rowIds = new Set();
  const issues = new Set();
  const tables = new Set();
  const tablesWithViews = new Set();
  for (const row of rows) {
    if (typeof row?.id !== 'string' || typeof row.payload !== 'string') continue;
    const { id, payload } = row;
    if (rowIds.has(id)) issues.add(`duplicate:${id}`);
    rowIds.add(id);
    const [kind, tableId, itemId, property] = JSON.parse(id);
    const isTable = kind === 'table' && itemId === 'id';
    const isView = kind === 'view' && property === 'id';
    if ((!isTable && !isView) || JSON.parse(payload)?.deleted) continue;
    if (isTable) tables.add(tableId);
    else tablesWithViews.add(tableId);
  }
  if (!tables.size) issues.add('no-tables');
  for (const id of tables) {
    if (!tablesWithViews.has(id)) issues.add(`no-views:${id}`);
  }
  return issues;
}

function updatedWorkspaceRows(changes) {
  const fragments = changes.setSnapshotFragments ?? { ...changes.createFragments, ...changes.updateFragments };
  for (const [id, fragment] of Object.entries(fragments)) {
    if (id.startsWith('dataManagerData_') && fragment.data?.some(row => row.id === '["members"]')) {
      return fragment.data;
    }
  }
  return null;
}

documents.use('commit', async ({ request }, next) => {
  // At this stage the changes were transformed and applied against the current
  // document version. A conflicting commit reruns this check on its retry.
  const changes = request.snapshot?.fragmentsChanges;
  const rows = changes && updatedWorkspaceRows(changes);
  if (!rows) return next();
  const issues = workspaceIssues(rows);
  if (!issues.size) return next();

  // Let an existing damaged room make partial repairs without accepting a new
  // invalid state. Ordinary edits and operation retries need no extra read.
  if (!request.op.create) {
    const previous = await documents.fetch(request.id);
    if (previous.v === request.snapshot.fromVersion) {
      const metadata = Object.values(previous.data?.dataManager?.tables ?? {})
        .find(table => table.name === 'businessMetadata');
      if (Array.isArray(metadata?.dataSourceOption?.data)) {
        const previousIssues = workspaceIssues(metadata.dataSourceOption.data);
        if (issues.size < previousIssues.size && [...issues].every(issue => previousIssues.has(issue))) return next();
      }
    } else if (previous.v > request.snapshot.fromVersion) {
      return next(); // The SQLite version check will retry from the new state.
    }
  }
  return next(new Error(structureGuardMessage));
});

const server = createStaticServer({ root: distRoot, runtimeConfig: { licenseKey: process.env.SPREADJS_LICENSE || '' } });
const collaborationServer = new Server({ httpServer: server });
collaborationServer.use('connect', async ({ connection }, next) => {
  const user = findDemoUser(connection.auth?.userId);
  if (user) connection.tags.set('demoUser', user);
  return next();
});
if (process.env.SPREADJS_LICENSE) collaborationServer.licenseKey = process.env.SPREADJS_LICENSE;
if (process.env.SPREADJS_SERVER_LICENSE) collaborationServer.serverLicenseKey = process.env.SPREADJS_SERVER_LICENSE;
collaborationServer.useFeature(OT.documentFeature(documents));
collaborationServer.useFeature(presenceFeature());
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
