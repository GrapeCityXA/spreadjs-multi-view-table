import { makeView, newTable } from './model.js';
import { difference } from './shared-model.js';

// Stable IDs let concurrent clients propose the same repair for the same room.
const recoveredTableId = 'table-recovered';
const recoveredViewId = 'view-recovered-grid';

export function planWorkspaceRecovery(workspace) {
  if (!workspace.tables.length) {
    const table = newTable('恢复后的数据表');
    table.id = recoveredTableId;
    table.views[0].id = recoveredViewId;
    table.activeView = recoveredViewId;
    return {
      changes: difference(workspace, { ...workspace, tables: [table] }),
      message: '此房间的旧数据表已被删除，已创建空表以恢复访问。原表和记录需从备份恢复。'
    };
  }

  if (workspace.tables.every(table => table.views.length)) return null;

  const tables = workspace.tables.map(table => {
    if (table.views.length) return table;
    const view = { ...makeView(table, 'grid', '恢复表格'), id: recoveredViewId };
    return { ...table, views: [view], activeView: view.id };
  });
  return {
    changes: difference(workspace, { ...workspace, tables }),
    message: '已为没有视图的数据表添加默认表格，保留原有记录和字段。'
  };
}
