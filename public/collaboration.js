import * as GC from '@grapecity-software/spread-sheets';
import '@grapecity-software/spread-sheets-tablesheet';
import '@grapecity-software/spread-sheets-collaboration-addon';
import { Client } from '@grapecity-software/js-collaboration-client';
import { Presence } from '@grapecity-software/js-collaboration-presence-client';
import * as OT from '@grapecity-software/js-collaboration-ot-client';
import { type } from '@grapecity-software/spread-sheets-collaboration-client';
import { demoReadOnlyMessage, demoRoomNeedsEditorMessage, findDemoUser } from './demo-users.js';
import { replay, sharedProperties, structureGuardMessage } from './shared-model.js';
import { planWorkspaceRecovery } from './workspace-recovery.js';

export { GC };

const metadataTableName = 'businessMetadata';
const metadataViewName = 'businessMetadataView';
const metadataSheetName = '__business_metadata__';
const recordTablePrefix = 'businessRecords_';
const recordViewName = 'businessRecordPropertiesView';
const dataColumns = ['id', 'payload'];

OT.TypesManager.register(type);

function recordTableName(tableId) {
  return recordTablePrefix + tableId;
}

function recordSheetName(tableId) {
  const safeId = String(tableId).replace(/[^A-Za-z0-9]/g, '').slice(0, 24);
  return `__data_${safeId}`;
}

function encodeProperty(value, deleted = false) {
  return JSON.stringify(deleted ? { deleted: true } : { deleted: false, value });
}

function decodeProperty(payload) {
  const parsed = JSON.parse(payload);
  if (parsed && typeof parsed === 'object' && 'deleted' in parsed) return parsed;
  return { deleted: false, value: parsed };
}

function rowsForProperties(properties) {
  return properties.map(([id, value]) => ({ id, payload: encodeProperty(value) }));
}

function propertyKind(key) {
  return JSON.parse(key)[0];
}

export async function connectWorkspace({ workbook, room, seed, userId, beforeRemote, onRemote, onStatus, onPresence }) {
  const canEdit = findDemoUser(userId)?.canEdit;
  const connection = new Client().connect(room, { auth: { userId } });
  const doc = new OT.SharedDoc(connection);
  const recordStores = new Map();
  let presence;
  let metadataStore;
  let properties = new Map();
  let failure = null;
  let initialized = false;
  let readyForRemoteOps = false;
  let reconciling = false;
  let snapshotVersion = 0;
  let queue = Promise.resolve();
  const pending = new Map();
  const acknowledgements = [];
  const bufferedRemoteOps = [];

  const status = () => onStatus(
    failure ? 'error' : !initialized || reconciling ? 'connecting' : !connection.connected ? 'offline' : pending.size ? 'saving' : 'ready',
    failure
  );
  const fail = error => {
    failure = error;
    console.error('协同失败', error);
    status();
  };
  const isStructureRejection = error => error?.message?.includes(structureGuardMessage);
  const reportUnexpectedError = error => { if (!isStructureRejection(error)) fail(error); };
  const enqueue = action => {
    queue = queue.then(() => {
      if (!failure) return action();
    }).catch(fail);
    return queue;
  };

  function startPresence() {
    if (!initialized || !connection.connected || presence || failure) return;
    const session = new Presence(connection);
    presence = session;
    const refresh = () => {
      if (presence !== session) return;
      onPresence(Object.values(session.otherStates).map(state => state?.userId).filter(findDemoUser));
    };
    session.on('add', refresh);
    session.on('update', refresh);
    session.on('remove', refresh);
    session.subscribe().then(() => {
      if (presence !== session) return;
      session.submitLocalState({ userId });
      refresh();
    }).catch(error => {
      if (presence !== session) return;
      stopPresence();
      console.warn('无法订阅协同在线状态', error);
    });
  }

  function stopPresence() {
    presence?.destroy();
    presence = null;
    onPresence([]);
  }

  function onConnect() {
    status();
    startPresence();
  }

  connection.on('connect', onConnect);
  connection.on('reconnect', onConnect);
  connection.on('disconnect', () => { stopPresence(); status(); });
  doc.on('error', reportUnexpectedError);

  function activateDisplaySheet() {
    // TableSheet tabs have their own index collection, separate from Worksheet.
    workbook.setActiveSheet(workbook.getSheet(0).name());
  }

  function bindWriter(sheetName, view) {
    const writer = workbook.getSheetTab(sheetName)
      || workbook.addSheetTab(workbook.getSheetTabCount(), sheetName, GC.Spread.Sheets.SheetType.tableSheet);
    writer.setDataView(view);
    activateDisplaySheet();
    writer.visible(false);
    return writer;
  }

  async function attachStore(tableName, viewName, sheetName) {
    const table = workbook.dataManager().tables[tableName];
    if (!table) return null;
    const view = table.views[viewName] || table.addView(viewName, dataColumns);
    await view.fetch(true);
    const writer = bindWriter(sheetName, view);
    return { table, view, source: new GC.Spread.Sheets.Bindings.CellBindingSource(view), writer };
  }

  async function attachDataManager() {
    metadataStore = await attachStore(metadataTableName, metadataViewName, metadataSheetName);
    if (!metadataStore) throw new Error('协同文档与当前 DataManager 数据格式不匹配，请使用新的 room。');

    recordStores.clear();
    const tableNames = Object.keys(workbook.dataManager().tables)
      .filter(name => name.startsWith(recordTablePrefix))
      .sort();
    for (const tableName of tableNames) {
      const tableId = tableName.slice(recordTablePrefix.length);
      const store = await attachStore(tableName, recordViewName, recordSheetName(tableId));
      if (store) recordStores.set(tableId, store);
    }
  }

  async function createStore(tableName, viewName, sheetName, rows) {
    const table = workbook.dataManager().addTable(tableName, {
      data: rows,
      schema: { columns: { id: { dataType: 'string', isPrimaryKey: true }, payload: { dataType: 'string' } } }
    });
    const view = table.addView(viewName, dataColumns);
    await view.fetch();
    const writer = bindWriter(sheetName, view);
    return { table, view, source: new GC.Spread.Sheets.Bindings.CellBindingSource(view), writer };
  }

  async function ensureRecordStore(tableId) {
    if (recordStores.has(tableId)) return recordStores.get(tableId);
    const store = await attachStore(recordTableName(tableId), recordViewName, recordSheetName(tableId));
    if (store) {
      recordStores.set(tableId, store);
      return store;
    }
    const created = await createStore(recordTableName(tableId), recordViewName, recordSheetName(tableId), []);
    recordStores.set(tableId, created);
    return created;
  }

  async function readStore(store, destination) {
    for (let index = 0; index < store.view.length(); index++) {
      store.source.activeRecordIndex(index);
      const id = store.source.getValue('id');
      const payload = store.source.getValue('payload');
      if (typeof id === 'string' && typeof payload === 'string') destination.set(id, payload);
    }
  }

  function findRowIndex(store, id) {
    for (let index = 0; index < store.view.length(); index++) {
      store.source.activeRecordIndex(index);
      if (store.source.getValue('id') === id) return index;
    }
    return -1;
  }

  async function readProperties() {
    const next = new Map();
    await readStore(metadataStore, next);
    for (const store of recordStores.values()) await readStore(store, next);
    properties = next;
  }

  function materialize(personal) {
    const saved = [...properties].flatMap(([key, payload]) => {
      const property = decodeProperty(payload);
      return property.deleted ? [] : [{ key, after: property.value }];
    });
    // The DataManager reflects submitted operations. Keep newer queued edits in
    // the browser projection until their own confirmation arrives.
    const transactions = [saved, ...pending.values()].map((changes, clock) => ({
      id: String(clock), clock, changes: JSON.stringify(changes)
    }));
    return replay(transactions, personal);
  }

  function storeForProperty(key) {
    const path = JSON.parse(key);
    return path[0] === 'record' ? recordStores.get(path[1]) : metadataStore;
  }

  async function applyPropertyChanges(changes) {
    const newTableIds = changes
      .filter(change => {
        const path = JSON.parse(change.key);
        return path[0] === 'table' && path[2] === 'id' && !change.removeAfter;
      })
      .map(change => JSON.parse(change.key)[1]);

    workbook.collaboration.startBatchOp();
    try {
      for (const tableId of newTableIds) await ensureRecordStore(tableId);

      const grouped = new Map();
      for (const change of changes) {
        const store = storeForProperty(change.key);
        if (!store) throw new Error('缺少业务表的 DataManager 数据源。');
        if (!grouped.has(store)) grouped.set(store, []);
        grouped.get(store).push(change);
      }

      for (const [store, storeChanges] of grouped) {
        await store.view.fetch(true);
        const indexes = new Map();
        for (let index = 0; index < store.view.length(); index++) {
          store.source.activeRecordIndex(index);
          indexes.set(store.source.getValue('id'), index);
        }

        for (const change of storeChanges) {
          const payload = encodeProperty(change.after, change.removeAfter);
          const index = indexes.get(change.key);
          if (index === undefined) {
            await store.writer.addRow({ id: change.key, payload });
            const inserted = store.writer.getChanges().find(item => item.type === 'insert' && item.dataItem?.id === change.key);
            if (inserted) await store.writer.saveRow(inserted.index);
            let savedIndex = findRowIndex(store, change.key);
            if (savedIndex < 0) {
              await store.view.fetch(true);
              savedIndex = findRowIndex(store, change.key);
            }
            if (savedIndex < 0) throw new Error('DataManager 新增属性行后未能从本地数据表读回。');
            store.source.activeRecordIndex(savedIndex);
            if (store.source.getValue('payload') !== payload) {
              throw new Error('DataManager 新增属性行后未能从本地数据表读回。');
            }
            indexes.set(change.key, savedIndex);
          } else {
            store.source.activeRecordIndex(index);
            store.source.setValue('payload', payload);
          }
        }
      }
    } finally {
      workbook.collaboration.endBatchOp();
    }
  }

  async function loadSnapshot() {
    const version = doc.version;
    workbook.suspendPaint();
    try {
      workbook.collaboration.fromSnapshot(doc.data);
      activateDisplaySheet();
    } finally {
      workbook.resumePaint();
    }
    snapshotVersion = version;
    await attachDataManager();
    await readProperties();
  }

  async function writeChanges(changes) {
    await applyPropertyChanges(changes);
    try {
      await Promise.all(acknowledgements.splice(0));
    } catch (error) {
      if (!isStructureRejection(error)) throw error;
      beforeRemote();
      reconciling = true;
      status();
      try {
        await doc.hardRollback();
        await loadSnapshot();
      } finally {
        reconciling = false;
      }
      return false;
    }
    await readProperties();
    return true;
  }

  async function applyRemoteOperation({ changeSet, version }, notify = true) {
    if (version <= snapshotVersion) return;
    beforeRemote();
    workbook.collaboration.applyChangeSet(changeSet);
    await attachDataManager();
    await readProperties();
    if (notify) onRemote({ own: false });
    status();
  }

  doc.on('op', (changeSet, origin) => {
    if (origin === connection.id) return;
    const event = { changeSet, version: doc.version };
    if (!readyForRemoteOps) {
      bufferedRemoteOps.push(event);
      return;
    }
    enqueue(() => applyRemoteOperation(event));
  });

  let recoveryMessage;
  try {
    onStatus('connecting');
    workbook.collaboration.registerCollaborationType(type);
    await doc.fetch();
    const existingDocument = Boolean(doc.type);
    if (!doc.type) {
      if (!canEdit) throw new Error(demoRoomNeedsEditorMessage);
      const initial = [...sharedProperties(seed)];
      const metadata = initial.filter(([key]) => propertyKind(key) !== 'record');
      const recordsByTable = new Map();
      for (const property of initial.filter(([key]) => propertyKind(key) === 'record')) {
        const tableId = JSON.parse(property[0])[1];
        if (!recordsByTable.has(tableId)) recordsByTable.set(tableId, []);
        recordsByTable.get(tableId).push(property);
      }

      metadataStore = await createStore(metadataTableName, metadataViewName, metadataSheetName, rowsForProperties(metadata));
      for (const businessTable of seed.tables) {
        const rows = rowsForProperties(recordsByTable.get(businessTable.id) || []);
        recordStores.set(businessTable.id, await createStore(
          recordTableName(businessTable.id), recordViewName, recordSheetName(businessTable.id), rows
        ));
      }
      try {
        await doc.create(workbook.collaboration.toSnapshot(), type.uri, {});
      } catch (error) {
        if (error.code !== Number(OT.OTError.CODES.ERR_DOC_ALREADY_CREATED)) throw error;
        connection.close();
        doc.destroy();
        location.reload();
        throw new Error('房间正在由其他成员创建，请刷新页面后重试。');
      }
    }

    if (existingDocument && !JSON.stringify(doc.data).includes(metadataTableName)) {
      throw new Error('此 room 使用旧版协同数据格式，请更换 room 名称以创建 DataManager 业务数据工作区。');
    }

    await doc.subscribe();
    await loadSnapshot();
    workbook.collaboration.onChangeSet(changeSet => {
      if (reconciling || !canEdit) return;
      const dataOps = changeSet.ops.filter(operation => operation.module === 'dataManager');
      if (!dataOps.length) return;
      const acknowledgement = doc.submitOp({ ...changeSet, ops: dataOps }, { source: connection.id });
      acknowledgements.push(acknowledgement);
      acknowledgement.catch(reportUnexpectedError);
    });

    const repair = planWorkspaceRecovery(materialize(seed));
    if (repair) {
      if (!canEdit) throw new Error('请切换到可编辑用户以恢复房间。');
      await writeChanges(repair.changes);
      if (planWorkspaceRecovery(materialize(seed))) throw new Error('旧房间结构恢复失败，请检查协同数据库。');
      recoveryMessage = repair.message;
    }
    readyForRemoteOps = true;
    for (const event of bufferedRemoteOps.splice(0)) enqueue(() => applyRemoteOperation(event, false));
    await queue;

    initialized = true;
    onConnect();
  } catch (error) {
    connection.close();
    doc.destroy();
    throw error;
  }

  return {
    doc,
    connection,
    get failed() { return failure; },
    get ready() { return initialized && connection.connected && !reconciling && !failure; },
    get queue() { return queue; },
    recoveryMessage,
    materialize,
    async whenIdle() {
      if (!pending.size) return;
      const connectionError = () => new Error('连接已中断，请等待未完成的修改同步后再切换。');
      if (!connection.connected) throw connectionError();
      let disconnected;
      try {
        await Promise.race([queue, new Promise((_, reject) => {
          disconnected = connection.on('disconnect', () => reject(connectionError()));
        })]);
        if (failure) throw failure;
      } finally {
        connection.off('disconnect', disconnected);
      }
    },
    submit(changes) {
      if (!changes.length) return queue;
      if (!canEdit) throw new Error(demoReadOnlyMessage);
      if (!connection.connected || failure) throw new Error('协同连接不可用，恢复连接后再编辑。');
      const id = Symbol();
      pending.set(id, changes);
      status();
      return enqueue(async () => {
        const accepted = await writeChanges(changes);
        pending.delete(id);
        onRemote({ own: true, rejected: !accepted });
        status();
      });
    },
    destroy() {
      if (connection.connected) presence?.removeLocalState();
      stopPresence();
      connection.close();
      doc.destroy();
    }
  };
}
