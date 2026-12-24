'use strict';
// CreateAttachment, GetAttachment, DeleteAttachment, and attachments of items being created.
const { EwsError, GraphError, unsupported } = require('./errors');
const { tag, text } = require('./xml');
const { toEws, toGraph, attachmentId, splitAttachmentId } = require('./ids');
const { write, times, mergeAttendees } = require('./write');
const render = require('./render');
const { pool } = require('./graph');

// base64 grows bytes by a third, and one request of Graph takes 4 MB.
const INLINE_TOTAL = 2500000;
const SINGLE = 3000000;
const LARGEST_ITEM = 4000000; // an attached item goes in one request: upload sessions take files only
const LARGEST = 150 * 1024 * 1024;
const FILE = '#microsoft.graph.fileAttachment';
const ITEM = '#microsoft.graph.itemAttachment';
const TASK_FILE = '#microsoft.graph.taskFileAttachment';
const PART = 3932160; // To Do takes parts of 4 MB at most
const ITEM_KINDS = { Message: 'messages', CalendarItem: 'events', Contact: 'contacts' };
const ITEM_TYPES = { messages: '#microsoft.graph.message', events: '#microsoft.graph.event', contacts: '#microsoft.graph.contact' };

const PHOTO = 'photo'; // the id of a contact's picture, the only attachment it can have
const PICTURE = { '@odata.type': FILE, id: PHOTO, name: 'ContactPicture.jpg', contentType: 'image/jpeg', isInline: false, isContactPhoto: true };
const LARGEST_TASK_FILE = 25 * 1024 * 1024;

/** One attachment of a request: {json, size, bytes} (bytes for files, to upload the large ones). */
function read(element, ctx, kind = 'messages') {
  const file = element.name === 'FileAttachment';
  if (kind === 'contacts' && !(file && element.value('IsContactPhoto') === 'true')) throw unsupported('Microsoft Graph keeps no attachments of a contact but its picture.', 'SetContactPicture().');
  if (kind === 'tasks' && !file) throw unsupported('Microsoft Graph attaches files to tasks, not items.');
  const found = readAny(element, ctx);
  if (kind === 'contacts') {
    if (found.size > 4 * 1024 * 1024) throw new EwsError('ErrorAttachmentSizeLimitExceeded', 'The picture is over 4 MB, the most Microsoft Graph takes.');
    found.json.isContactPhoto = true;
  }
  if (kind === 'tasks' && found.size > LARGEST_TASK_FILE) throw new EwsError('ErrorAttachmentSizeLimitExceeded', `The attachment "${found.json.name}" is over 25 MB, the most To Do takes.`);
  return found;
}

function readAny(element, ctx) {
  const name = element.value('Name') || 'attachment';
  const common = { name, isInline: element.value('IsInline') === 'true' };
  if (element.name === 'ItemAttachment') {
    const item = element.children.find((c) => ITEM_KINDS[c.name]);
    if (!item) throw unsupported(`The attached item "${name}" is of a kind Microsoft Graph cannot attach.`, 'attach a message, an appointment or a contact.');
    const kind = ITEM_KINDS[item.name];
    const { json, notes } = write(item.children, kind, ctx);
    if (kind === 'events') {
      times(json, notes, ctx);
      mergeAttendees(json, notes);
    }
    if (notes.attachments || notes.mime) throw unsupported('An attached item with attachments or MIME content of its own cannot be created through Microsoft Graph.', 'attach it as a file.');
    const whole = { '@odata.type': ITEM, ...common, item: { '@odata.type': ITEM_TYPES[kind], ...json } };
    const length = Buffer.byteLength(JSON.stringify(whole));
    if (length > LARGEST_ITEM) throw new EwsError('ErrorAttachmentSizeLimitExceeded', `The attached item "${name}" is over 4 MB, the most Microsoft Graph takes for an item.`);
    return { json: whole, size: Math.ceil(length * 0.75) };
  }
  if (element.name !== 'FileAttachment') throw unsupported(`${element.name} is not an attachment Microsoft Graph can create.`);
  const bytes = Buffer.from(element.value('Content') || '', 'base64');
  if (bytes.length > LARGEST) throw new EwsError('ErrorAttachmentSizeLimitExceeded', `The attachment "${name}" is over 150 MB, the most Microsoft Graph takes.`);
  const json = { '@odata.type': FILE, ...common, contentType: element.value('ContentType') || 'application/octet-stream', contentBytes: bytes.toString('base64') };
  if (element.value('ContentId')) json.contentId = element.value('ContentId');
  if (element.value('ContentLocation')) json.contentLocation = element.value('ContentLocation');
  return { json, size: bytes.length, bytes };
}

const fitInline = (list) => list.reduce((sum, a) => sum + a.size, 0) <= INLINE_TOTAL;

/** Adds one attachment to an item; returns Graph's id of it. */
async function add(ctx, path, { json, size, bytes }, kind) {
  if (kind === 'contacts') {
    await ctx.graph.send('PUT', `${path}/photo/$value`, { body: bytes, headers: { 'Content-Type': 'image/jpeg' } });
    return PHOTO;
  }
  if (kind === 'tasks') return addToTask(ctx, path, json, bytes);
  if (!bytes || size < SINGLE) return (await ctx.graph.post(`${path}/attachments`, json)).id;
  const listed = () => ctx.graph.list(`${path}/attachments`, { $select: 'id,name' });
  const before = new Set((await listed()).map((a) => a.id));
  const session = await ctx.graph.post(`${path}/attachments/createUploadSession`, {
    AttachmentItem: { attachmentType: 'file', name: json.name, size, contentType: json.contentType, isInline: json.isInline, contentId: json.contentId },
  });
  const { location, failure } = await ctx.graph.upload(session.uploadUrl, bytes);
  const named = /attachments\('?([^')]+)'?\)/i.exec(decodeURIComponent(location || ''));
  if (named) return named[1];
  const mine = (await listed()).find((a) => a.name === json.name && !before.has(a.id));
  if (!mine) throw failure || new GraphError(500, undefined, `Microsoft Graph took the attachment "${json.name}" but does not show it.`);
  return mine.id;
}

/** A file on a To Do task. A large one goes in parts, with the token, to the session's /content. */
async function addToTask(ctx, path, { name, contentType, contentBytes }, bytes) {
  if (bytes.length < SINGLE) return (await ctx.graph.post(`${path}/attachments`, { '@odata.type': TASK_FILE, name, contentType, contentBytes, size: bytes.length })).id;
  const listed = () => ctx.graph.list(`${path}/attachments`);
  const before = new Set((await listed()).map((a) => a.id));
  const { uploadUrl } = await ctx.graph.post(`${path}/attachments/createUploadSession`, { attachmentInfo: { attachmentType: 'file', name, size: bytes.length } });
  for (let start = 0; start < bytes.length; start += PART) {
    const part = bytes.subarray(start, start + PART);
    await ctx.graph.send('PUT', `${uploadUrl}/content`, {
      body: part, as: 'buffer', headers: { 'Content-Type': 'application/octet-stream', 'Content-Range': `bytes ${start}-${start + part.length - 1}/${bytes.length}` },
    });
  }
  const mine = (await listed()).find((a) => a.name === name && !before.has(a.id));
  if (!mine) throw new GraphError(500, undefined, `Microsoft Graph took the attachment "${name}" but does not show it.`);
  return mine.id;
}

const currentKey = async (ctx, item) => (item.kind === 'tasks' ? undefined : render.changeKey(await ctx.graph.get(item.path, { $select: 'id,changeKey' }), item.kind));

async function createAttachment(ctx, op) {
  const item = await ctx.item(op.get('ParentItemId'));
  const elements = op.get('Attachments').children;
  const done = [];
  // One after another: they change the same item, and Exchange refuses that at once.
  for (const element of elements) {
    try {
      const attachment = read(element, ctx, item.kind);
      done.push({ attachment, id: await add(ctx, item.path, attachment, item.kind) });
    } catch (error) {
      done.push({ error });
    }
  }
  const key = done.some((d) => d.id) ? await currentKey(ctx, item) : undefined;
  return done.map(({ attachment, id, error }) => {
    if (error) return ctx.failure(error);
    const name = attachment.json['@odata.type'] === ITEM ? 't:ItemAttachment' : 't:FileAttachment';
    return ctx.success(tag('m:Attachments', null, tag(name, null, tag('t:AttachmentId', {
      Id: attachmentId(id, item.id, item.kind), RootItemId: toEws(item.id), RootItemChangeKey: key,
    }))));
  });
}

/** {path, itemPath, parts} of an attachment id. */
async function locate(ctx, id) {
  const parts = splitAttachmentId(id);
  if (!parts.item) {
    throw new EwsError('ErrorInvalidAttachmentId', 'This attachment id was not given by ewsgraph (Microsoft Graph needs the item with it). Load the item and take the id from its Attachments.');
  }
  const mailbox = (ctx.known.get(parts.item) || {}).mailbox;
  const item = ctx.at(parts.item, parts.kind, mailbox);
  return { item, parts, path: `${item.path}/attachments/${encodeURIComponent(toGraph(parts.attachment))}` };
}

async function getAttachment(ctx, op) {
  const shape = render.readShape(op.get('AttachmentShape'));
  shape.base = 'AllProperties';
  return ctx.each(op.get('AttachmentIds').children, async (element) => {
    const { item, parts, path } = await locate(ctx, element.attrs.Id);
    if (item.kind === 'contacts') {
      const { buffer, headers } = await ctx.graph.send('GET', `${item.path}/photo/$value`, { as: 'buffer' });
      return tag('m:Attachments', null, render.attachment({ ...PICTURE, contentType: headers.get('content-type') || PICTURE.contentType, size: buffer.length }, item.id, item.kind, text('t:Content', buffer.toString('base64'))));
    }
    const row = await ctx.graph.get(path);
    const type = row['@odata.type'] || FILE;
    if (type === FILE || type === TASK_FILE) {
      const bytes = row.contentBytes !== undefined && row.contentBytes !== null ? row.contentBytes
        : (await ctx.graph.send('GET', `${path}/$value`, { as: 'buffer' })).buffer.toString('base64');
      return tag('m:Attachments', null, render.attachment({ ...row, id: parts.attachment }, item.id, item.kind, text('t:Content', bytes)));
    }
    if (type !== ITEM) throw unsupported(`"${row.name}" is a link to a file (${row.sourceUrl || 'in the cloud'}), not an attached file.`);
    const [whole, mime] = await Promise.all([
      ctx.graph.get(path, { $expand: 'microsoft.graph.itemAttachment/item' }),
      shape.mime ? ctx.graph.send('GET', `${path}/$value`, { as: 'buffer' }).then((r) => r.buffer.toString('base64')) : undefined,
    ]);
    const inner = whole.item || {};
    const kind = /event$/.test(inner['@odata.type'] || '') ? 'events' : /contact$/.test(inner['@odata.type'] || '') ? 'contacts' : 'messages';
    return tag('m:Attachments', null, render.attachment({ ...row, id: parts.attachment }, item.id, item.kind,
      render.render({ ...inner, id: inner.id || parts.attachment }, kind, shape, { zone: ctx.zone, mime })));
  });
}

async function deleteAttachment(ctx, op) {
  const results = [];
  const items = new Map();
  for (const element of op.get('AttachmentIds').children) {
    try {
      const { item, path } = await locate(ctx, element.attrs.Id);
      if (item.kind === 'contacts') throw unsupported('Microsoft Graph cannot remove the picture of a contact.', 'SetContactPicture() with another picture.');
      await ctx.graph.delete(path);
      items.set(item.path, item);
      results.push({ item });
    } catch (error) {
      results.push({ error });
    }
  }
  const keys = new Map();
  await pool([...items.values()], async (item) => { keys.set(item.path, await currentKey(ctx, item)); });
  return results.map(({ item, error }) => (error ? ctx.failure(error)
    : ctx.success(tag('m:RootItemId', { RootItemId: toEws(item.id), RootItemChangeKey: keys.get(item.path) }))));
}

module.exports = { PICTURE, read, add, fitInline, createAttachment, getAttachment, deleteAttachment, FILE };
