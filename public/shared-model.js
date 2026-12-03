// Stable IDs, rather than displayed row numbers, identify shared properties.
// Arrays used as field values (tags, filters, etc.) are replaced atomically.
const localViewKeys = new Set(['query', 'collapsed', 'timelineStart', 'month']);
const equal = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const compareIds = (a, b) => a < b ? -1 : a > b ? 1 : 0;

export const structureGuardMessage = '至少保留一个数据表和每张数据表的一个视图。';

export function sharedProperties(workspace) {
  const result = new Map();
  const add = (path, object, omitted = new Set()) => {
    for (const [key, value] of Object.entries(object)) {
      if (!omitted.has(key) && value !== undefined) result.set(JSON.stringify([...path, key]), value);
    }
  };
  result.set('["members"]', workspace.members);
  workspace.tables.forEach((table, index) => {
    add(['table', table.id], { ...table, _order: index }, new Set(['records', 'fields', 'views', 'activeView']));
    for (const [kind, items] of [['record', table.records], ['field', table.fields], ['view', table.views]]) {
      items.forEach((item, order) => add([kind, table.id, item.id], { ...item, _order: order }, kind === 'view' ? localViewKeys : new Set()));
    }
  });
  return result;
}

export function difference(before, after) {
  const left = sharedProperties(before), right = sharedProperties(after);
  return [...new Set([...left.keys(), ...right.keys()])].filter(key => !equal(left.get(key), right.get(key)))
    .map(key => ({ key, before: left.has(key) ? left.get(key) : null, after: right.has(key) ? right.get(key) : null,
      removeBefore: !left.has(key), removeAfter: !right.has(key) }));
}

export function replay(transactions, personal) {
  const properties = new Map();
  const ordered = [...transactions].sort((a, b) => a.clock - b.clock || compareIds(a.id, b.id));
  for (const transaction of ordered) {
    const changes = JSON.parse(transaction.changes);
    const previous = changes.map(change => ({ key: change.key, exists: properties.has(change.key), value: properties.get(change.key) }));
    for (const change of changes) {
      if (change.removeAfter) properties.delete(change.key);
      else properties.set(change.key, change.after);
    }
    // Concurrent deletions must obey the same last-table / last-view rule as
    // the UI. Reject the later transaction deterministically on every client.
    const tableIds = [...properties.keys()].filter(key => {
      const path = JSON.parse(key); return path[0] === 'table' && path[2] === 'id';
    }).map(key => JSON.parse(key)[1]);
    const invalid = changes.some(change => {
      const path = JSON.parse(change.key);
      if (!change.removeAfter || path.at(-1) !== 'id') return false;
      if (path[0] === 'table') return tableIds.length === 0;
      if (path[0] === 'view' && tableIds.includes(path[1])) {
        return ![...properties.keys()].some(key => {
          const candidate = JSON.parse(key);
          return candidate[0] === 'view' && candidate[1] === path[1] && candidate[3] === 'id';
        });
      }
      return false;
    });
    if (invalid) for (const old of previous) {
      if (old.exists) properties.set(old.key, old.value); else properties.delete(old.key);
    }
  }
  const tables = new Map(), collections = new Map();
  for (const [key, value] of properties) {
    const [kind, tableId, itemId, property] = JSON.parse(key);
    if (kind === 'members') continue;
    if (kind === 'table') {
      if (!tables.has(tableId)) tables.set(tableId, { records: [], fields: [], views: [] });
      tables.get(tableId)[itemId] = value;
    } else {
      const itemKey = JSON.stringify([kind, tableId, itemId]);
      if (!collections.has(itemKey)) collections.set(itemKey, {});
      collections.get(itemKey)[property] = value;
    }
  }
  for (const [key, item] of collections) {
    const [kind, tableId] = JSON.parse(key);
    // A concurrent field edit cannot resurrect an entity deleted by its ID.
    if (item.id && tables.get(tableId)?.id) tables.get(tableId)[{ record: 'records', field: 'fields', view: 'views' }[kind]].push(item);
  }
  const sort = items => items.sort((a, b) => a._order - b._order || compareIds(a.id, b.id));
  const restored = sort([...tables.values()].filter(table => table.id));
  for (const table of restored) {
    sort(table.records); sort(table.fields); sort(table.views);
    const previous = personal?.tables?.find(item => item.id === table.id);
    for (const view of table.views) {
      const old = previous?.views.find(item => item.id === view.id);
      Object.assign(view, { query: '', collapsed: [], timelineStart: new Date().toISOString().slice(0, 10), month: new Date().toISOString().slice(0, 7) });
      if (old) for (const key of localViewKeys) if (old[key] !== undefined) view[key] = old[key];
      // Ignore references removed concurrently by another participant.
      const fields = new Set(table.fields.map(field => field.id));
      view.columns = (view.columns || []).filter(id => fields.has(id));
      view.fieldOrder = (view.fieldOrder || []).filter(id => fields.has(id));
      view.groupFields = (view.groupFields || []).filter(id => fields.has(id));
      view.sorts = (view.sorts || []).filter(rule => fields.has(rule.field));
    }
    table.activeView = table.views.some(view => view.id === previous?.activeView) ? previous.activeView : table.views[0]?.id;
  }
  return { version: 2, members: properties.get('["members"]') || [], currentUser: personal?.currentUser || '林晓',
    tables: restored, activeTableId: restored.some(table => table.id === personal?.activeTableId) ? personal.activeTableId : restored[0]?.id };
}

export class SharedHistory {
  constructor(document) { this.document = document; this.past = []; this.future = []; }
  snapshot() { return structuredClone(this.document); }
  record(before) {
    const changes = difference(before, this.document);
    if (!changes.length) return [];
    this.past.push(changes); this.past = this.past.slice(-60); this.future = [];
    return changes;
  }
  clear() { this.past = []; this.future = []; }
  takeUndo() {
    const changes = this.past.pop();
    if (!changes) return [];
    this.future.push(changes);
    return changes.map(change => ({ ...change, before: change.after, after: change.before,
      removeBefore: change.removeAfter, removeAfter: change.removeBefore }));
  }
  takeRedo() { const changes = this.future.pop(); if (changes) this.past.push(changes); return changes || []; }
}

export function applyChanges(workspace, changes) {
  return replay([{ id: 'base', clock: 0, changes: JSON.stringify(difference({ members: [], tables: [] }, workspace)) },
    { id: 'patch', clock: 1, changes: JSON.stringify(changes) }], workspace);
}
