'use strict';
// Copies and moves that Graph has no method for. Calendar items and contacts (and messages to another
// mailbox) go through Exchange's own export and import, whole; To Do tasks are written again.
const { EwsError, GraphError, unsupported } = require('./errors');
const { toEws, toGraph, pathId } = require('./ids');
const { FOLDER_CLASSES, taskId } = require('./context');
const { FIELDS } = require('./render');
const mapi = require('./mapi');

const admin = (id) => `/admin/exchange/mailboxes/${encodeURIComponent(id)}`;
const NEEDS = 'It is done by Microsoft Graph\'s mailbox export and import, which needs the permission MailboxItem.ImportExport (for an application MailboxItem.ImportExport.All) and is in the worldwide cloud only.';
const mailboxes = new WeakMap(); // graph client -> Map(base -> id)

async function mailboxId(ctx, base) {
  if (!mailboxes.has(ctx.graph)) mailboxes.set(ctx.graph, new Map());
  const known = mailboxes.get(ctx.graph);
  if (!known.has(base)) {
    const { primaryMailboxId } = await ctx.graph.get(`${base}/settings/exchange`);
    if (!primaryMailboxId) throw new EwsError('ErrorNonExistentMailbox', 'Microsoft Graph does not give the id of the mailbox, which a copy needs.');
    known.set(base, primaryMailboxId);
  }
  return known.get(base);
}

/** The id that the import knows a folder by. */
async function folderId(ctx, folder, mailbox) {
  const type = FOLDER_CLASSES[folder.kind];
  const row = await ctx.graph.get(folder.path, folder.kind === 'messages' ? { $select: 'id,displayName' } : undefined);
  try {
    const same = await ctx.graph.get(`${admin(mailbox)}/folders/${pathId(row.id)}`);
    if (String(same.type || '').startsWith(type)) return same.id;
  } catch (error) {
    if (!(error instanceof GraphError) || ![400, 404].includes(error.status)) throw error;
  }
  // A calendar's id may be another one there: found by its place and name, when only one fits.
  const top = (await ctx.graph.list(`${admin(mailbox)}/folders`, { $top: 100 })).filter((f) => String(f.type || '').startsWith(type));
  const main = top.find((f) => f.wellKnownName === folder.wellKnown) || top.find((f) => f.wellKnownName);
  const own = folder.kind === 'events' ? 'calendar' : folder.kind === 'contacts' ? 'contacts' : null;
  const isMain = folder.wellKnown || (folder.kind === 'events' ? row.isDefaultCalendar : own && row.id === (await ctx.graph.get(`${folder.base}/contactFolders/contacts`, { $select: 'id' })).id);
  if (isMain && main && main.wellKnownName === (folder.wellKnown || own)) return main.id;
  const below = main ? await ctx.graph.list(`${admin(mailbox)}/folders/${pathId(main.id)}/childFolders`, { $top: 100 }) : [];
  const name = row.displayName !== undefined ? row.displayName : row.name;
  const fits = [...top, ...below].filter((f) => f.displayName === name && f !== main);
  if (fits.length !== 1) throw new EwsError('ErrorToFolderNotFound', `Microsoft Graph's import does not show ${fits.length ? 'which' : 'a'} folder "${name}" is meant.`);
  return fits[0].id;
}

/** One item, exported and imported: {id, changeKey} of the copy. */
async function copyItem(ctx, item, folder) {
  try {
    const [from, to] = await Promise.all([mailboxId(ctx, ctx.base(item.mailbox)), mailboxId(ctx, folder.base)]);
    const target = await folderId(ctx, folder, to);
    const { value: [exported] = [] } = await ctx.graph.post(`${admin(from)}/exportItems`, { itemIds: [toGraph(item.id)] });
    if (!exported || !exported.data) {
      const { code, message } = (exported && exported.error) || {};
      throw new EwsError('ErrorMoveCopyFailed', `Microsoft Graph did not export the item${message ? `: ${message} (${code})` : '.'}`);
    }
    const { importUrl } = await ctx.graph.post(`${admin(to)}/createImportSession`);
    return await ctx.graph.importItem(importUrl, { FolderId: target, Mode: 'create', Data: exported.data });
  } catch (error) {
    if (error instanceof GraphError && error.status === 403) error.message += ` ${NEEDS}`;
    throw error;
  }
}

/** Copies an event, a contact or a message; `move` then deletes the original, once the copy is seen. */
async function transfer(ctx, item, folder, move) {
  if (folder.kind !== item.kind) throw new EwsError('ErrorMoveCopyFailed', 'The folder is for items of another kind.');
  if (item.kind === 'events') {
    const row = await ctx.graph.get(item.path, { $select: 'id,type,isOrganizer,attendees,isCancelled' });
    if (/occurrence|exception/.test(row.type || '')) throw new EwsError('ErrorCalendarCannotMoveOrCopyOccurrence', 'One occurrence of a series cannot be moved or copied.');
    if (move && row.isOrganizer && (row.attendees || []).length && !row.isCancelled) {
      throw unsupported('A meeting cannot be moved by its organizer: Microsoft Graph has no move, and mails every attendee a cancellation when the original is deleted. Nothing was changed.', 'Copy().');
    }
  }
  const made = await copyItem(ctx, item, folder);
  const id = made.itemId || made.ItemId;
  const copy = ctx.at(toGraph(id), item.kind, folder.mailbox);
  let row;
  try {
    row = await ctx.graph.get(copy.path, { $select: 'id,changeKey' });
  } catch (error) {
    error.message += ` The copy was made (${toEws(id)}) but cannot be read${move ? ', so the original was not deleted' : ''}.`;
    throw error;
  }
  ctx.learn(row, item.kind, folder);
  if (move) await remove(ctx, item, toEws(row.id));
  return row;
}

async function remove(ctx, item, id) {
  try {
    await ctx.graph.delete(item.path);
    ctx.known.delete(item.id);
  } catch (error) {
    error.message += ` The copy is made (${id}); the original is still there.`;
    throw error;
  }
}

const TASK = ['title', 'body', 'importance', 'status', 'categories', 'dueDateTime', 'startDateTime', 'completedDateTime', 'reminderDateTime', 'isReminderOn', 'recurrence'];

// What Exchange keeps of a task and To Do does not take: a copy that would lose one of these is not made.
const EXTRA = ['task:PercentComplete', 'task:ActualWork', 'task:TotalWork', 'task:Mileage', 'task:BillingInformation'];
const EXTRA_IDS = EXTRA.flatMap((name) => FIELDS.tasks[name].ids);
const extras = (row) => EXTRA.map((name) => FIELDS.tasks[name].value(row) || 0);

/** A task written again in another list, with its steps, links and files. */
async function transferTask(ctx, item, folder, move, attach) {
  if (folder.kind !== 'tasks') throw new EwsError('ErrorMoveCopyFailed', 'A task can be put in a task folder only.');
  const [row, steps, links] = await Promise.all([ctx.graph.get(item.path, { $expand: mapi.expand(EXTRA_IDS) }), ctx.graph.list(`${item.path}/checklistItems`), ctx.graph.list(`${item.path}/linkedResources`)]);
  const files = row.hasAttachments ? await ctx.graph.list(`${item.path}/attachments`) : [];
  const json = Object.fromEntries(TASK.filter((name) => row[name] !== undefined && row[name] !== null).map((name) => [name, row[name]]));
  const made = await ctx.graph.post(folder.items, json);
  const copy = ctx.at(taskId(folder.key, made.id), 'tasks', folder.mailbox);
  try {
    const kept = extras(row);
    if (kept.some(Boolean)) {
      const there = extras(await ctx.graph.get(copy.path, { $expand: mapi.expand(EXTRA_IDS) }));
      const lost = EXTRA.filter((_, n) => kept[n] && String(kept[n]) !== String(there[n])).map((name) => name.slice(5));
      if (lost.length) throw unsupported(`The task was not ${move ? 'moved' : 'copied'}: Microsoft Graph cannot write its ${lost.join(', ')}, which the copy would lose.`);
    }
    for (const { displayName, isChecked } of steps) await ctx.graph.post(`${copy.path}/checklistItems`, { displayName, isChecked });
    for (const { webUrl, applicationName, displayName, externalId } of links) await ctx.graph.post(`${copy.path}/linkedResources`, { webUrl, applicationName, displayName, externalId });
    for (const file of files) {
      const { buffer } = await ctx.graph.send('GET', `${item.path}/attachments/${encodeURIComponent(file.id)}/$value`, { as: 'buffer' });
      await attach(ctx, copy.path, { json: { name: file.name, contentType: file.contentType, contentBytes: buffer.toString('base64') }, bytes: buffer }, 'tasks');
    }
  } catch (error) {
    await ctx.graph.delete(copy.path).catch(() => { error.message += ` The unfinished copy (${copy.id}) is still there.`; });
    throw error;
  }
  if (move) await remove(ctx, item, copy.id);
  return { id: copy.id };
}

module.exports = { transfer, transferTask };
