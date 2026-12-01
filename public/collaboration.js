import * as GC from '@grapecity-software/spread-sheets';
import '@grapecity-software/spread-sheets-tablesheet';
import '@grapecity-software/spread-sheets-collaboration-addon';
import { Client } from '@grapecity-software/js-collaboration-client';
import * as OT from '@grapecity-software/js-collaboration-ot-client';
import { type } from '@grapecity-software/spread-sheets-collaboration-client';
import { difference, replay } from './shared-model.js';

export { GC };
const tableName = 'workspaceChanges', viewName = 'workspaceChangesView';
const columns = ['id', 'clock', 'changes'];
OT.TypesManager.register(type);

// The shared workbook never renders the user's grid/board/calendar layout.
// Each transaction contains only changed business properties. Keeping its
// changes together also prevents remote views from rendering half a paste.
export async function connectWorkspace({ room, seed, beforeRemote, onRemote, onStatus }) {
  const host = document.createElement('div');
  host.style.cssText = 'position:fixed;left:-10000px;top:0;width:800px;height:400px;visibility:hidden';
  host.setAttribute('aria-hidden', 'true'); document.body.append(host);
  const workbook = new GC.Spread.Sheets.Workbook(host);
  const connection = new Client().connect(room);
  const doc = new OT.SharedDoc(connection);
  let view, source, writer, clock = 0, failure = null, queue = Promise.resolve();
  let transactions = [];
  const pending = new Map();
  let acknowledgements = [];
  let initialized = false;
  const actor = crypto.randomUUID();
  const status = () => onStatus(failure ? 'error' : !initialized ? 'connecting' : !connection.connected ? 'offline' : pending.size ? 'saving' : 'ready', failure);
  const fail = error => { failure = error; console.error('协同失败', error); status(); };
  connection.on('connect', status);
  connection.on('disconnect', status);
  connection.on('reconnect', status);

  async function attach() {
    const table = workbook.dataManager().tables[tableName];
    if (!table) throw new Error('房间数据格式不匹配，请使用新的 room。');
    view = table.views[viewName];
    await view.fetch(true);
    source = new GC.Spread.Sheets.Bindings.CellBindingSource(view);
    writer = workbook.getSheetTab('共享数据');
  }
  async function read() {
    await view.fetch(true);
    transactions = [];
    for (let row = 0; row < view.length(); row++) {
      source.activeRecordIndex(row);
      const transaction = Object.fromEntries(columns.map(column => [column, source.getValue(column)]));
      clock = Math.max(clock, Number(transaction.clock));
      transactions.push(transaction);
    }
  }
  function enqueue(action) {
    queue = queue.then(action).catch(fail);
    return queue;
  }
  try {
    onStatus('connecting');
    await doc.fetch();
    if (!doc.type) {
      const changes = difference({ members: [], tables: [] }, seed);
      const table = workbook.dataManager().addTable(tableName, {
        data: [{ id: 'initial', clock: 0, changes: JSON.stringify(changes) }]
      });
      view = table.addView(viewName, columns); await view.fetch();
      writer = workbook.addSheetTab(0, '共享数据', GC.Spread.Sheets.SheetType.tableSheet);
      writer.setDataView(view);
      try { await doc.create(workbook.collaboration.toSnapshot(), type.uri, {}); }
      catch (error) {
        if (error.code !== Number(OT.OTError.CODES.ERR_DOC_ALREADY_CREATED)) throw error;
        // A losing create request retains pending state in SharedDoc. Start a
        // fresh session against the room that the other participant created.
        connection.close(); doc.destroy(); workbook.destroy(); host.remove();
        return connectWorkspace({ room, seed, beforeRemote, onRemote, onStatus });
      }
    }
    workbook.collaboration.registerCollaborationType(type);
    await doc.subscribe();
    workbook.collaboration.fromSnapshot(doc.data);
    workbook.collaboration.onChangeSet(changeSet => {
      const acknowledgement = doc.submitOp(changeSet, { source: connection.id });
      acknowledgements.push(acknowledgement);
      acknowledgement.catch(fail);
    });
    doc.on('error', fail);
    await attach(); await read();
    doc.on('op', (changeSet, origin) => {
      if (origin === connection.id) return;
      beforeRemote();
      try { workbook.collaboration.applyChangeSet(changeSet); }
      catch (error) { fail(error); return; }
      enqueue(async () => { await read(); onRemote(false); status(); });
    });
    initialized = true;
    status();
  } catch (error) { connection.close(); workbook.destroy(); host.remove(); throw error; }

  return {
    workbook, doc, connection,
    get failed() { return failure; },
    get ready() { return connection.connected && !failure; },
    get queue() { return queue; },
    materialize(personal) {
      const combined = new Map(transactions.map(transaction => [transaction.id, transaction]));
      for (const [id, transaction] of pending) combined.set(id, transaction);
      return replay([...combined.values()], personal);
    },
    submit(changes) {
      if (!changes.length) return queue;
      if (!connection.connected || failure) throw new Error('协同连接不可用，恢复连接后再编辑。');
      onStatus('saving');
      const transaction = { id: `${actor}:${crypto.randomUUID()}`, clock: ++clock, changes: JSON.stringify(changes) };
      pending.set(transaction.id, transaction);
      return enqueue(async () => {
        await writer.addRow(transaction);
        await Promise.all(acknowledgements.splice(0));
        await read();
        pending.delete(transaction.id);
        onRemote(true);
        status();
      });
    },
    destroy() { connection.close(); doc.destroy(); workbook.destroy(); host.remove(); }
  };
}
