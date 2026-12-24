'use strict';
// SyncFolderItems and SyncFolderHierarchy on Graph's delta queries.
const { createHash } = require('node:crypto');
const zlib = require('node:zlib');
const { EwsError, GraphError } = require('./errors');
const { tag, text } = require('./xml');
const { toEws, toGraph } = require('./ids');
const { folderXml, taskId } = require('./context');
const { fetchItem, childFolders, learnFolder } = require('./find');
const { pool } = require('./graph');
const render = require('./render');

// Graph says what changed, not whether it is new. EWS's state remembers the folder's items; so does
// this one: next to Graph's link it keeps 4 bytes of hash for every item reported.
const PREFIX = 'ewsgraph-js-1:';
const hash = (id) => createHash('sha256').update(toGraph(id)).digest().readUInt32BE(0);
const short = (value) => createHash('sha256').update(String(value)).digest('base64').slice(0, 8);

const encode = (state) => PREFIX + zlib.deflateSync(JSON.stringify(state)).toString('base64');

function decode(text, kind) {
  if (!text) return null;
  const bad = (why) => new EwsError('ErrorInvalidSyncStateData', `${why} Start again without a sync state: every item then comes as new, as in the first sync of EWS.`);
  if (!text.startsWith(PREFIX)) throw bad('This sync state was made by Exchange Web Services and cannot continue on Microsoft Graph.');
  let state;
  try {
    state = JSON.parse(zlib.inflateSync(Buffer.from(text.slice(PREFIX.length), 'base64')).toString('utf8'));
  } catch {
    throw bad('The sync state is damaged.');
  }
  if (state.kind !== kind) throw bad('This sync state belongs to a folder of another kind.');
  return state;
}

function packIds(set) {
  const raw = Buffer.alloc(set.size * 4);
  [...set].sort((a, b) => a - b).forEach((value, n) => raw.writeUInt32BE(value, n * 4));
  return raw.toString('base64');
}
function unpackIds(value) {
  const raw = Buffer.from(value || '', 'base64');
  const set = new Set();
  for (let n = 0; n + 4 <= raw.length; n += 4) set.add(raw.readUInt32BE(n));
  return set;
}

const READ_FLAG = new Set(['id', 'isRead', 'parentFolderId', 'changeKey']);
const properties = (row) => Object.keys(row).filter((key) => !key.startsWith('@'));
const removed = (id) => tag('t:Delete', null, tag('t:ItemId', { Id: id }));

/** A page of a delta: {rows, link, last}. An expired link is EWS's "start again". */
async function deltaPage(ctx, link, params, size) {
  try {
    const page = await ctx.graph.get(link, params, { Prefer: `odata.maxpagesize=${size}` });
    return { rows: page.value || [], link: page['@odata.nextLink'] || page['@odata.deltaLink'], last: !page['@odata.nextLink'] };
  } catch (error) {
    if (error instanceof GraphError && (error.status === 410 || /syncState|resync/i.test(error.code || ''))) {
      throw new EwsError('ErrorInvalidSyncStateData', 'The sync state is too old for Microsoft Graph. Start again without a sync state.');
    }
    throw error;
  }
}

async function syncFolderItems(ctx, op) {
  const folder = await ctx.folder(op.get('SyncFolderId').children[0]);
  const shape = render.readShape(op.get('ItemShape'), { summary: true });
  const size = Math.min(512, Math.max(1, Number(op.value('MaxChangesReturned') || 100)));
  const ignored = new Set((op.get('Ignore') ? op.get('Ignore').children : []).map((e) => toGraph(e.attrs.Id)));
  const state = decode(op.value('SyncState'), folder.kind);
  const work = folder.kind === 'messages' || folder.kind === 'contacts' ? byDelta : bySnapshot;
  const { changes, next, last } = await work(ctx, folder, shape, size, state, ignored);
  return ctx.single(text('m:SyncState', encode({ kind: folder.kind, ...next })) + text('m:IncludesLastItemInRange', last) + tag('m:Changes', null, changes.join('')));
}

async function byDelta(ctx, folder, shape, size, state, ignored) {
  const { kind } = folder;
  const known = unpackIds(state && state.ids);
  // Delta answers with the fields the first call asked for, and never with extended properties: when
  // the program wants others, each changed item is read by its id. A change of the read flag alone
  // comes as a row with little else than the flag, which only shows next to a field like the subject.
  const plain = [...new Set([...render.selection(shape, kind).$select.split(','), ...(kind === 'messages' ? ['isRead', 'subject'] : ['displayName'])])].join(',');
  const more = shape.extended.length > 0 || render.chosen(shape, kind).some((uri) => render.FIELDS[kind][uri].ids.length);
  const readEach = more || Boolean(state && state.select !== short(plain));
  let link = state ? state.link : `${folder.items}/delta`;
  let params = state ? undefined : { $select: plain };
  let page;
  do {
    page = await deltaPage(ctx, link, params, size);
    link = page.link;
    params = undefined;
  } while (!page.rows.length && !page.last);
  const changes = await pool(page.rows, async (row) => {
    const id = hash(row.id);
    if (row['@removed']) {
      return known.delete(id) && !ignored.has(row.id) ? removed(toEws(row.id)) : '';
    }
    const old = known.has(id);
    known.add(id);
    ctx.learn(row, kind, folder);
    if (ignored.has(row.id)) return '';
    if (old && kind === 'messages' && row.isRead !== undefined && properties(row).every((key) => READ_FLAG.has(key))) {
      return tag('t:ReadFlagChange', null, render.itemId(row, kind) + text('t:IsRead', row.isRead));
    }
    let xml;
    try {
      // A short row says only what changed: the item is read whole.
      if (readEach || row.changeKey === undefined) ({ xml } = await fetchItem(ctx, ctx.at(row.id, kind, folder.mailbox), shape));
      else xml = render.render(row, kind, shape, { zone: ctx.zone });
    } catch (error) {
      if (!(error instanceof GraphError) || error.status !== 404) throw error;
      known.delete(id); // gone since: the next sync says so
      return old ? removed(toEws(row.id)) : '';
    }
    return tag(old ? 't:Update' : 't:Create', null, xml);
  });
  return { changes: changes.filter(Boolean), last: page.last, next: { link, ids: packIds(known), select: state ? state.select : short(plain) } };
}

/** Calendars and task lists have no delta over all their items: the ids and versions are compared. */
async function bySnapshot(ctx, folder, shape, size, state, ignored) {
  const { kind } = folder;
  const before = new Map(Object.entries((state && state.items) || {}));
  const params = kind === 'events' ? { $select: 'id,changeKey', $top: 1000 } : { $top: 100 };
  const rows = await ctx.graph.list(folder.items, params);
  const version = (row) => short(row.changeKey || row.lastModifiedDateTime);
  const now = new Set(rows.map((row) => row.id));
  const gone = [...before.keys()].filter((id) => !now.has(id));
  const changed = rows.filter((row) => before.get(row.id) !== version(row));
  const todo = [...changed.map((row) => ({ row })), ...gone.map((id) => ({ id }))];
  const part = todo.slice(0, size);
  const changes = await pool(part, async ({ row, id }) => {
    if (!row) {
      before.delete(id);
      return ignored.has(id) ? '' : removed(kind === 'tasks' ? taskId(folder.key, id) : toEws(id));
    }
    const old = before.has(row.id);
    before.set(row.id, version(row));
    if (ignored.has(row.id)) return '';
    const own = kind === 'tasks' ? taskId(folder.key, row.id) : row.id;
    try {
      const { xml } = await fetchItem(ctx, ctx.at(own, kind, folder.mailbox), shape);
      return tag(old ? 't:Update' : 't:Create', null, xml);
    } catch (error) {
      if (!(error instanceof GraphError) || error.status !== 404) throw error;
      return '';
    }
  });
  return { changes: changes.filter(Boolean), last: todo.length <= size, next: { items: Object.fromEntries(before) } };
}

async function syncFolderHierarchy(ctx, op) {
  const top = op.get('SyncFolderId') ? await ctx.folder(op.get('SyncFolderId').children[0]) : ctx.distinguished('msgfolderroot');
  const state = decode(op.value('SyncState'), 'folders');
  const before = new Map(Object.entries((state && state.items) || {}));
  const rows = await childFolders(ctx, top, true);
  const now = new Set(rows.map((row) => row.id));
  const changes = [];
  for (const row of rows) {
    learnFolder(ctx, row, row.kind, top.mailbox);
    const version = short(`${row.displayName || row.name}|${row.parentFolderId}`);
    if (before.get(row.id) !== version) changes.push(tag(before.has(row.id) ? 't:Update' : 't:Create', null, folderXml(row, row.kind)));
    before.set(row.id, version);
  }
  for (const id of [...before.keys()].filter((key) => !now.has(key))) {
    before.delete(id);
    changes.push(tag('t:Delete', null, tag('t:FolderId', { Id: toEws(id) })));
  }
  return ctx.single(text('m:SyncState', encode({ kind: 'folders', items: Object.fromEntries(before) })) + text('m:IncludesLastFolderInRange', true) + tag('m:Changes', null, changes.join('')));
}

module.exports = { syncFolderItems, syncFolderHierarchy, deltaPage };
