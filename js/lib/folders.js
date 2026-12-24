'use strict';
// CreateFolder, UpdateFolder, DeleteFolder, EmptyFolder, MoveFolder, CopyFolder, MarkAllItemsAsRead.
const { EwsError, unsupported } = require('./errors');
const { tag } = require('./xml');
const { toGraph, pathId } = require('./ids');
const { folderId, FOLDER_CLASSES, FOLDER_CLASS } = require('./context');
const { childFolders, learnFolder } = require('./find');
const { markRead } = require('./items');
const { readPermissions, setPermissions } = require('./delegates');
const mapi = require('./mapi');
const { Filter } = require('./filter');
const { pool } = require('./graph');

const ELEMENT_KINDS = { Folder: 'messages', CalendarFolder: 'events', ContactsFolder: 'contacts', TasksFolder: 'tasks', SearchFolder: 'messages' };
const ELEMENTS = { messages: 't:Folder', events: 't:CalendarFolder', contacts: 't:ContactsFolder', tasks: 't:TasksFolder' };
const only = (row, kind, element = ELEMENTS[kind]) => tag('m:Folders', null, tag(element, null, folderId(row, kind)));

const kindOfClass = (name) => Object.keys(FOLDER_CLASSES).find((kind) => (name || '').toLowerCase().startsWith(FOLDER_CLASSES[kind].toLowerCase()));

async function createFolder(ctx, op) {
  const parent = await ctx.folder(op.get('ParentFolderId').children[0]);
  return ctx.each(op.get('Folders').children, async (element) => {
    const kind = element.name === 'Folder' ? kindOfClass(element.value('FolderClass')) || 'messages' : ELEMENT_KINDS[element.name];
    if (!kind) throw unsupported(`${element.name} cannot be created through Microsoft Graph.`);
    const name = element.value('DisplayName');
    if (!name) throw new EwsError('ErrorFolderSavePropertyError', 'A new folder needs a DisplayName.');
    const base = ctx.base(parent.mailbox);
    const more = {};
    const set = element.get('PermissionSet');
    const shared = set && readPermissions(set);
    if (shared && shared.length && kind !== 'events') throw unsupported('Microsoft Graph has permissions on calendars only, not on other folders.');
    extend(more, element.all('ExtendedProperty'), kind);
    // A program's own folder class is kept as Exchange keeps it; Graph has no property for it.
    const own = element.value('FolderClass');
    if (own && kind === 'messages' && own.toLowerCase() !== FOLDER_CLASSES.messages.toLowerCase()) mapi.add(more, 'singleValueExtendedProperties', { id: FOLDER_CLASS, value: own });
    let row;
    if (kind === 'messages') {
      if (parent.kind !== 'messages') throw new EwsError('ErrorInvalidFolderTypeForOperation', 'A mail folder can be created under a mail folder only.');
      if (element.name === 'SearchFolder') Object.assign(more, SEARCH, await searchParameters(ctx, element.get('SearchParameters')));
      row = await ctx.graph.post(parent.root ? `${base}/mailFolders` : `${parent.path}/childFolders`, { displayName: name, ...more });
    } else if (kind === 'events') row = await ctx.graph.post(`${base}/calendars`, { name });
    else if (kind === 'contacts') {
      const inside = parent.kind === 'contacts' && !parent.wellKnown;
      row = await ctx.graph.post(inside ? `${parent.path}/childFolders` : `${base}/contactFolders`, { displayName: name, ...more });
    } else row = await ctx.graph.post(`${base}/todo/lists`, { displayName: name });
    learnFolder(ctx, row, kind, parent.mailbox);
    if (shared && shared.length) {
      const folder = await ctx.folderById(row.id, parent.mailbox);
      try {
        await setPermissions(ctx, folder, shared);
      } catch (error) {
        await ctx.graph.delete(folder.path).catch(() => { error.message += ` The new calendar "${name}" was left without its permissions.`; });
        throw error;
      }
    }
    return only(row, kind, element.name === 'SearchFolder' ? 't:SearchFolder' : undefined);
  });
}

const SEARCH = { '@odata.type': 'microsoft.graph.mailSearchFolder' };

/** What a search folder looks for, in Graph's words. */
async function searchParameters(ctx, element) {
  const folders = element && element.get('BaseFolderIds');
  const restriction = element && element.get('Restriction');
  if (!folders || !folders.children.length || !restriction) throw new EwsError('ErrorInvalidArgument', 'A search folder needs SearchParameters with a SearchFilter and RootFolderIds.');
  const sources = await Promise.all(folders.children.map((e) => ctx.folder(e)));
  if (sources.some((f) => f.kind !== 'messages')) throw unsupported('Microsoft Graph has search folders over mail folders only.');
  const { odata, exact } = new Filter('messages', ctx.zone).read(restriction.children[0]);
  if (!exact) throw unsupported('This SearchFilter cannot be said in one Microsoft Graph filter, so a search folder would show other messages.', 'FindItems with the same filter.');
  return {
    includeNestedFolders: element.attrs.Traversal === 'Deep', filterQuery: odata,
    sourceFolderIds: await Promise.all(sources.map(async (f) => (f.wellKnown ? (await ctx.graph.get(f.path, { $select: 'id' })).id : f.key))),
  };
}

/** Adds extended properties to a folder's JSON: Graph keeps them for mail and contact folders. */
function extend(json, properties, kind) {
  if (properties.length && kind !== 'messages' && kind !== 'contacts') {
    throw unsupported('Microsoft Graph keeps extended properties of mail and contact folders only.');
  }
  for (const property of properties) mapi.add(json, ...mapi.write(property));
}

async function updateFolder(ctx, op) {
  return ctx.each(op.get('FolderChanges').children, async (change) => {
    const folder = await ctx.folder(change.children.find((c) => /FolderId$/.test(c.name)));
    const json = {};
    let shared = null;
    for (const update of change.get('Updates').children) {
      const uri = (update.get('FieldURI') || { attrs: {} }).attrs.FieldURI;
      const set = update.name === 'SetFolderField';
      if (set && uri === 'folder:DisplayName') json[folder.kind === 'events' ? 'name' : 'displayName'] = update.find('DisplayName').text;
      else if (set && uri === 'folder:PermissionSet' && folder.kind === 'events') shared = readPermissions(update.find('PermissionSet'));
      else if (set && uri === 'folder:SearchParameters') Object.assign(json, SEARCH, await searchParameters(ctx, update.find('SearchParameters')));
      else if (set && update.get('ExtendedFieldURI')) extend(json, [update.find('ExtendedProperty')], folder.kind);
      else throw unsupported(`Microsoft Graph changes a folder's name and extended properties and a calendar's permissions, not ${uri || 'this'}${set ? '' : ' to nothing'}.`);
    }
    if (shared) await setPermissions(ctx, folder, shared);
    const row = Object.keys(json).length ? await ctx.graph.patch(folder.path, json) : await ctx.graph.get(folder.path);
    return only({ id: row.id || folder.key, changeKey: row.changeKey }, folder.kind);
  });
}

async function deleteFolder(ctx, op) {
  const how = op.attrs.DeleteType;
  return ctx.each(op.get('FolderIds').children, async (element) => {
    const folder = await ctx.folder(element);
    if (folder.wellKnown) throw new EwsError('ErrorDeleteDistinguishedFolder', 'A default folder cannot be deleted.');
    if (folder.kind === 'tasks' && how !== 'HardDelete') throw unsupported('Microsoft Graph deletes a task list for good.', 'Delete(DeleteMode.HardDelete).');
    if (folder.kind !== 'messages' && how === 'SoftDelete') throw unsupported('Microsoft Graph has a soft delete for mail folders only.', 'DeleteMode.MoveToDeletedItems or HardDelete.');
    if (folder.kind === 'messages' && how === 'MoveToDeletedItems') await ctx.graph.post(`${folder.path}/move`, { destinationId: 'deleteditems' });
    else if (how === 'HardDelete' && folder.kind !== 'tasks') await ctx.graph.send('POST', `${folder.path}/permanentDelete`);
    else await ctx.graph.delete(folder.path);
    ctx.known.delete(folder.key);
    return '';
  });
}

async function emptyFolder(ctx, op) {
  const how = op.attrs.DeleteType;
  const below = op.attrs.DeleteSubFolders === 'true';
  return ctx.each(op.get('FolderIds').children, async (element) => {
    const folder = await ctx.folder(element);
    if (folder.kind !== 'messages' || folder.root) throw new EwsError('ErrorCannotEmptyFolder', 'Only a mail folder can be emptied.');
    if (how === 'MoveToDeletedItems' && await ctx.is(folder, 'deleteditems')) {
      throw new EwsError('ErrorCannotEmptyFolder', 'The items of Deleted Items are there already. Empty it with DeleteMode.HardDelete or SoftDelete.');
    }
    const base = ctx.base(folder.mailbox);
    const seen = new Set();
    for (;;) {
      // Deleted rows shift the pages: the first page is read again until there is none.
      const { value: rows = [] } = await ctx.graph.get(folder.items, { $select: 'id', $top: 500 });
      if (!rows.length) break;
      if (rows.every(({ id }) => seen.has(id))) throw new EwsError('ErrorCannotEmptyFolder', 'Microsoft Graph keeps showing items it was told to delete. Try again later.');
      rows.forEach(({ id }) => seen.add(id));
      await pool(rows, ({ id }) => {
        const path = `${base}/messages/${pathId(id)}`;
        if (how === 'HardDelete') return ctx.graph.send('POST', `${path}/permanentDelete`);
        return how === 'MoveToDeletedItems' ? ctx.graph.post(`${path}/move`, { destinationId: 'deleteditems' }) : ctx.graph.delete(path);
      });
    }
    if (below) {
      const children = await childFolders(ctx, folder, false);
      for (const { id } of children) {
        const path = `${base}/mailFolders/${encodeURIComponent(id)}`;
        if (how === 'HardDelete') await ctx.graph.send('POST', `${path}/permanentDelete`);
        else if (how === 'MoveToDeletedItems') await ctx.graph.post(`${path}/move`, { destinationId: 'deleteditems' });
        else await ctx.graph.delete(path);
      }
    }
    return '';
  });
}

const mover = (action) => async (ctx, op) => {
  const to = await ctx.folder(op.get('ToFolderId').children[0]);
  return ctx.each(op.get('FolderIds').children, async (element) => {
    const folder = await ctx.folder(element);
    if (folder.kind !== 'messages' || to.kind !== 'messages') throw unsupported(`Microsoft Graph has a ${action} for mail folders only.`);
    const row = await ctx.graph.post(`${folder.path}/${action}`, { destinationId: toGraph(to.key) });
    learnFolder(ctx, row, 'messages', folder.mailbox);
    return only(row, 'messages');
  });
};

async function markAllItemsAsRead(ctx, op) {
  const read = op.value('ReadFlag') !== 'false';
  return ctx.each(op.get('FolderIds').children, async (element) => {
    const folder = await ctx.folder(element);
    if (folder.kind !== 'messages') throw new EwsError('ErrorInvalidFolderTypeForOperation', 'Only messages have a read flag.');
    await markRead(ctx, folder, read);
    return '';
  });
}

module.exports = { createFolder, updateFolder, deleteFolder, emptyFolder, moveFolder: mover('move'), copyFolder: mover('copy'), markAllItemsAsRead };
