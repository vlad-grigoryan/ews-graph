'use strict';
// CreateItem (new items, replies, meeting answers), UpdateItem, SendItem, DeleteItem, MoveItem, CopyItem.
const { randomUUID } = require('node:crypto');
const { EwsError, unsupported } = require('./errors');
const { tag } = require('./xml');
const { toEws, toGraph, pathId } = require('./ids');
const { write, times, mergeAttendees, morePhones, fileAs, empty, toText, toHtml, body, people } = require('./write');
const { resolveItem, mimeOf } = require('./find');
const { transfer, transferTask } = require('./transfer');
const { taskId } = require('./context');
const attachments = require('./attachments');
const { pool } = require('./graph');
const groups = require('./groups');
const render = require('./render');
const time = require('./time');

const KINDS = { Message: 'messages', PostItem: 'messages', CalendarItem: 'events', Contact: 'contacts', Task: 'tasks' };
const DEFAULT_FOLDERS = { messages: 'drafts', events: 'calendar', contacts: 'contacts', tasks: 'tasks' };
const REPLIES = { ReplyToItem: 'createReply', ReplyAllToItem: 'createReplyAll', ForwardItem: 'createForward' };
const ANSWERS = { AcceptItem: 'accept', TentativelyAcceptItem: 'tentativelyAccept', DeclineItem: 'decline', CancelCalendarItem: 'cancel' };

// The library reads an empty list as none at all and stumbles on it: an empty element keeps it a list.
const items = (...rows) => tag('m:Items', null, rows.join('') || '<t:None/>');
const ELEMENTS = { groups: 't:DistributionList', messages: 't:Message', events: 't:CalendarItem', contacts: 't:Contact', tasks: 't:Task' };
const only = (row, kind, element, more = '') => items(tag(element || ELEMENTS[kind], null, render.itemId(row, kind) + more));

/** The ids of a new item's attachments: without them the library would add the attachments again. */
const attached = (files, ids, row, kind) => (files.length ? tag('t:Attachments', null, files.map(({ json }, n) =>
  render.attachment({ '@odata.type': json['@odata.type'], id: ids[n], name: json.name, isContactPhoto: json.isContactPhoto }, row.id, kind)).join('')) : '');

async function createItem(ctx, op) {
  const disposition = op.attrs.MessageDisposition;
  const target = op.get('SavedItemFolderId');
  const options = { disposition, invite: op.attrs.SendMeetingInvitations, folder: target ? await ctx.folder(target.children[0]) : null };
  return ctx.each(op.get('Items').children, async (element) => {
    if (REPLIES[element.name]) return reply(ctx, element, options);
    if (ANSWERS[element.name]) return answer(ctx, element, options);
    if (element.name === 'DistributionList') return only(await groups.create(ctx, element, options), 'groups');
    if (element.name === 'SuppressReadReceipt') throw unsupported('Microsoft Graph sends no read receipts, so there is none to suppress.');
    const kind = KINDS[element.name];
    if (!kind) throw unsupported(`${element.name} cannot be created through Microsoft Graph.`);
    const folder = options.folder || (kind === 'messages' ? null : await ctx.distinguished(DEFAULT_FOLDERS[kind]));
    if (folder && folder.kind !== kind && !(kind === 'messages' && disposition && disposition !== 'SaveOnly')) {
      throw new EwsError('ErrorInvalidFolderTypeForOperation', `This folder cannot hold a ${element.name} in Microsoft Graph.`);
    }
    return { messages: createMessage, events: createEvent, contacts: createContact, tasks: createTask }[kind](ctx, element, { ...options, folder });
  });
}

// --- messages ----------------------------------------------------------------------------------------

async function createMessage(ctx, element, { disposition, folder }) {
  const { json, notes } = write(element.children, 'messages', ctx);
  if (element.name === 'PostItem') {
    require('./mapi').add(json, 'singleValueExtendedProperties', { id: render.CLASS, value: 'IPM.Post' });
  }
  const files = (notes.attachments || []).map((e) => attachments.read(e, ctx));
  const inline = attachments.fitInline(files);
  const send = disposition === 'SendOnly' || disposition === 'SendAndSaveCopy';
  const copy = disposition === 'SendAndSaveCopy';
  if (send) {
    if (copy) await sentItems(ctx, folder);
    if (inline && !notes.mime) {
      if (files.length) json.attachments = files.map((f) => f.json);
      await ctx.graph.post(`${ctx.base()}/sendMail`, { message: json, saveToSentItems: copy });
      return items();
    }
  }
  const { row: draft, ids, path } = await saveMessage(ctx, json, notes, files, inline, send ? null : folder);
  if (!send) return only(draft, 'messages', element.name === 'PostItem' ? 't:PostItem' : undefined, attached(files, ids, draft, 'messages'));
  await sendNew(ctx, { id: draft.id, path }, copy);
  return items();
}

/** A step failed after ewsgraph made something: it is deleted again when `remove`, else the error names it. */
async function takeBack(ctx, { id, path }, error, remove) {
  if (remove) {
    try {
      await ctx.graph.send('POST', `${path}/permanentDelete`);
      return error;
    } catch { /* it stays: say so */ }
  }
  error.message += ` The unfinished item is still in the mailbox, with the id ${toEws(id)}.`;
  return error;
}

/** Sends a draft ewsgraph made for this call. */
async function sendNew(ctx, item, copy) {
  try {
    if (copy) await sendDraft(ctx, item.path);
    else await sendAndRemove(ctx, item);
  } catch (error) {
    if (!error.unsure) throw await takeBack(ctx, item, error, true);
    error.message += ` It was not sent if the draft with the id ${toEws(item.id)} is still in the mailbox.`;
    throw error;
  }
}

async function sentItems(ctx, folder) {
  if (folder && !await ctx.is(folder, 'sentitems')) {
    throw unsupported('Microsoft Graph keeps the copy of a sent message in Sent Items only.', 'SendAndSaveCopy() without a folder.');
  }
}

async function saveMessage(ctx, json, notes, files, inline, folder) {
  const path = folder ? folder.items : `${ctx.base()}/messages`;
  const base = ctx.base(folder ? folder.mailbox : undefined);
  let row;
  if (notes.mime) {
    row = (await ctx.graph.send('POST', path, { body: notes.mime.replace(/\s+/g, ''), headers: { 'Content-Type': 'text/plain' } })).json;
  } else row = await ctx.graph.post(path, inline && files.length ? { ...json, attachments: files.map((f) => f.json) } : json);
  ctx.learn(row, 'messages', folder);
  const own = `${base}/messages/${pathId(row.id)}`;
  const ids = [];
  try {
    if (notes.mime || !inline) {
      if (notes.mime && Object.keys(json).length) row = await ctx.graph.patch(own, json);
      for (const file of files) ids.push(await attachments.add(ctx, own, file));
      if (files.length) row = await ctx.graph.get(own, { $select: 'id,changeKey' });
    } else if (files.length) {
      const made = await ctx.graph.list(`${own}/attachments`, { $select: 'id,name' });
      for (const { json: { name } } of files) {
        const at = Math.max(0, made.findIndex((a) => a.name === name));
        ids.push(...made.splice(at, 1).map((a) => a.id));
      }
    }
  } catch (error) {
    throw await takeBack(ctx, { id: row.id, path: own }, error, true);
  }
  return { row, ids, path: own };
}

const sendDraft = (ctx, path) => ctx.graph.send('POST', `${path}/send`, { headers: { 'Content-Length': '0' } });

async function sendItem(ctx, op) {
  const save = op.attrs.SaveItemToFolder !== 'false';
  const target = op.get('SavedItemFolderId');
  if (save && target) await sentItems(ctx, await ctx.folder(target.children[0]));
  return ctx.each(op.get('ItemIds').children, async (element) => {
    const item = await ctx.item(element);
    await sendSaved(ctx, item, save);
    return '';
  });
}

/** Sends a saved draft. Graph always keeps a copy of one; for a send without a copy it is deleted after. */
async function sendSaved(ctx, item, save) {
  if (item.kind !== 'messages') throw new EwsError('ErrorInvalidItemForOperationSendItem', 'Only a message can be sent.');
  if (save) await sendDraft(ctx, item.path);
  else await sendAndRemove(ctx, item);
}

async function sendAndRemove(ctx, item) {
  const { internetMessageId } = await ctx.graph.get(item.path, { $select: 'id,internetMessageId' });
  await sendDraft(ctx, item.path);
  // The message is out: from here on nothing may look like a failure to send.
  const base = ctx.base(item.mailbox);
  try {
    for (let tries = 0; tries < 5; tries += 1) {
      const [copy] = await ctx.graph.list(`${base}/mailFolders/sentitems/messages`, {
        $filter: `internetMessageId eq '${String(internetMessageId).replace(/'/g, "''")}'`, $select: 'id',
      });
      if (copy) {
        await ctx.graph.send('POST', `${base}/messages/${pathId(copy.id)}/permanentDelete`);
        return;
      }
      await ctx.graph.wait(1000 * (tries + 1));
    }
  } catch { /* the copy stays in Sent Items */ }
}

// --- replies and forwards ------------------------------------------------------------------------------

async function reply(ctx, element, { disposition, folder }) {
  const item = await ctx.item(element.get('ReferenceItemId'));
  const action = REPLIES[element.name];
  const send = disposition !== 'SaveOnly';
  if (send) await sentItems(ctx, folder);
  if (item.kind !== 'messages' && item.kind !== 'events') throw unsupported('Only messages and appointments can be answered or forwarded.');
  if (item.kind === 'events' && action === 'createForward' && send) return forwardEvent(ctx, element, item);
  const draft = item.kind === 'events' ? await answerDraft(ctx, item, action) : await ctx.graph.post(`${item.path}/${action}`, {});
  const path = `${ctx.base(item.mailbox)}/messages/${pathId(draft.id)}`;
  const own = { id: draft.id, path, mailbox: item.mailbox };
  let row = { id: draft.id };
  try {
    const fields = element.children.filter((c) => !['ReferenceItemId', 'NewBodyContent', 'ReceivedBy', 'ReceivedRepresenting'].includes(c.name));
    const { json, notes } = write(fields, 'messages', ctx);
    const added = element.get('NewBodyContent');
    if (added && !json.body) json.body = above(body(added), draft.body);
    if (Object.keys(json).length) await ctx.graph.patch(path, json);
    if (draft.invitation) await attachments.add(ctx, path, draft.invitation);
    for (const file of (notes.attachments || []).map((e) => attachments.read(e, ctx))) await attachments.add(ctx, path, file);
    if (!send) {
      if (folder && folder.wellKnown !== 'drafts') row = await ctx.graph.post(`${path}/move`, { destinationId: folder.key });
      else row = await ctx.graph.get(path, { $select: 'id,changeKey' });
    }
  } catch (error) {
    throw await takeBack(ctx, own, error, true);
  }
  if (send) {
    await sendNew(ctx, own, disposition !== 'SendOnly');
    return items();
  }
  ctx.learn(row, 'messages', folder || undefined);
  return only(row, 'messages');
}

/** The draft of an answer to an appointment, which Graph has no method for: to its organizer, or to
 * everyone in it but the mailbox itself. A forward has the appointment with it as a file. */
async function answerDraft(ctx, item, action) {
  const [row, { owner = {} }] = await Promise.all([ctx.graph.get(item.path, { $select: 'id,subject,body,organizer,attendees' }), ctx.graph.get(`${item.path}/calendar`)]);
  const me = String((owner || {}).address || item.mailbox || ctx.mailbox || '').toLowerCase();
  const others = (list) => list.filter(({ emailAddress: { address } }) => address && address.toLowerCase() !== me).map(({ emailAddress }) => ({ emailAddress }));
  const forward = action === 'createForward';
  const by = (type) => others((row.attendees || []).filter((a) => (a.type || 'required') === type));
  const json = {
    subject: /^(re|fw):/i.test(row.subject || '') ? row.subject : `${forward ? 'FW' : 'RE'}: ${row.subject || ''}`, body: row.body,
    toRecipients: forward ? [] : action === 'createReply' ? [row.organizer].filter(Boolean).map(({ emailAddress }) => ({ emailAddress })) : [...others([row.organizer].filter(Boolean)), ...by('required')],
    ccRecipients: action === 'createReplyAll' ? by('optional') : [],
  };
  const mime = forward ? await mimeOf(ctx, item) : null;
  const draft = await ctx.graph.post(`${ctx.base(item.mailbox)}/messages`, json);
  if (mime) {
    const bytes = Buffer.from(mime, 'base64');
    draft.invitation = { json: { '@odata.type': attachments.FILE, name: 'invite.ics', contentType: 'text/calendar', contentBytes: mime, isInline: false }, size: bytes.length, bytes };
  }
  return draft;
}

/** New text above the quoted message, as Exchange puts it. */
function above(added, quoted) {
  const html = added.contentType === 'html' ? added.content : toHtml(added.content);
  if (!quoted || !quoted.content) return added;
  if (/^text$/i.test(quoted.contentType)) {
    if (added.contentType === 'text') return { contentType: 'text', content: `${added.content}\r\n${quoted.content}` };
    return { contentType: 'html', content: `${html}${toHtml(quoted.content)}` };
  }
  const start = /<body[^>]*>/i.exec(quoted.content);
  const inner = html.replace(/^[\s\S]*?<body[^>]*>|<\/body>[\s\S]*$/gi, '');
  const at = start ? start.index + start[0].length : 0;
  return { contentType: 'html', content: quoted.content.slice(0, at) + inner + quoted.content.slice(at) };
}

/** Refuses what Graph's meeting actions have no place for, before anything goes out. */
function onlyThese(element, names, what) {
  const other = element.children.find((c) => !names.includes(c.name));
  if (other) throw unsupported(`Microsoft Graph takes no ${other.name} with ${what}.`, 'leave it out.');
}

async function forwardEvent(ctx, element, item) {
  onlyThese(element, ['ReferenceItemId', 'ToRecipients', 'NewBodyContent'], 'a forwarded appointment');
  const to = element.get('ToRecipients');
  const added = element.get('NewBodyContent');
  await ctx.graph.post(`${item.path}/forward`, { toRecipients: to ? people(to) : [], comment: added ? comment(added) : '' });
  return items();
}

const comment = (e) => (e.attrs.BodyType === 'Text' ? e.text : toText(e.text));

// --- meeting answers -------------------------------------------------------------------------------------

async function answer(ctx, element, { disposition }) {
  const action = ANSWERS[element.name];
  const send = disposition !== 'SaveOnly';
  onlyThese(element, ['ReferenceItemId', 'NewBodyContent', 'Body', 'ProposedStart', 'ProposedEnd'], 'an answer to a meeting');
  const item = await ctx.item(element.get('ReferenceItemId'));
  let { path } = item;
  if (item.kind === 'messages') {
    const { event } = await ctx.graph.get(path, { $select: 'id', $expand: 'microsoft.graph.eventMessage/event($select=id,changeKey)' });
    if (!event || !event.id) throw new EwsError('ErrorCalendarMeetingRequestIsOutOfDate', 'The meeting of this message is not in the calendar.');
    path = ctx.at(event.id, 'events', item.mailbox).path;
  } else if (item.kind !== 'events') throw new EwsError('ErrorInvalidItemForOperationAcceptItem', 'Only a meeting can be answered.');
  const words = element.get('NewBodyContent') || element.get('Body');
  const payload = words && words.text ? { comment: comment(words) } : {};
  if (payload.comment && !send) throw unsupported('Microsoft Graph takes a message with an answer only when the answer is sent.', 'send the answer, or leave the body out.');
  const from = element.value('ProposedStart');
  const to = element.value('ProposedEnd');
  if (Boolean(from) !== Boolean(to)) throw new EwsError('ErrorInvalidPropertySet', 'A proposed time needs both ProposedStart and ProposedEnd.');
  if (from) {
    if (action === 'accept' || !send) throw unsupported('Microsoft Graph takes a proposed time only with a sent tentative answer or refusal.');
    const at = (value) => ({ dateTime: time.iso(time.parseDate(value, ctx.zone)).replace(/Z$/, ''), timeZone: 'UTC' });
    payload.proposedNewTime = { start: at(from), end: at(to) };
  }
  if (action === 'cancel') {
    if (!send) throw unsupported('Microsoft Graph cancels a meeting only by mailing the cancellation.', 'CancelMeeting(), which sends it.');
  } else payload.sendResponse = send;
  await ctx.graph.post(`${path}/${action}`, payload);
  if (item.kind === 'messages') {
    // Exchange puts an answered request in Deleted Items; Graph leaves it. The answer is given by now.
    await ctx.graph.post(`${item.path}/move`, { destinationId: 'deleteditems' }).catch(() => {});
    return items();
  }
  if (action === 'accept' || action === 'tentativelyAccept') {
    const row = await ctx.graph.get(path, { $select: 'id,changeKey' }).catch(() => null);
    if (row) return only(row, 'events');
  }
  return items();
}

// --- events ----------------------------------------------------------------------------------------------

const TO_ALL = new Set(['SendOnlyToAll', 'SendToAllAndSaveCopy']);
const TO_CHANGED = new Set(['SendOnlyToChanged', 'SendToChangedAndSaveCopy']);
const refuseMail = (what, why, instead) => unsupported(`This would send ${what}: ${why}, and that cannot be turned off. The call asks for no mail (SendToNone), so nothing was changed.`, instead);

async function createEvent(ctx, element, { invite, folder }) {
  const { json, notes } = write(element.children, 'events', ctx);
  if (!notes.start || !notes.end) throw new EwsError('ErrorInvalidPropertySet', 'An appointment needs Start and End.');
  times(json, notes, ctx);
  mergeAttendees(json, notes);
  const invited = json.attendees && json.attendees.length ? json.attendees : null;
  if (invited && !TO_ALL.has(invite)) {
    throw refuseMail('invitations', 'Microsoft Graph mails every attendee when a meeting is created', 'Save(SendInvitationsMode.SendToAllAndSaveCopy).');
  }
  const files = (notes.attachments || []).map((e) => attachments.read(e, ctx));
  // Graph drops attachments sent with a new event, and invites at once: attendees come after the files.
  if (files.length) delete json.attendees;
  const ids = [];
  json.transactionId = randomUUID(); // a repeated request makes no second event
  let row = await ctx.graph.post(folder.items, json);
  ctx.learn(row, 'events', folder);
  if (files.length) {
    const { path } = ctx.at(row.id, 'events', folder.mailbox);
    try {
      for (const file of files) ids.push(await attachments.add(ctx, path, file));
    } catch (error) {
      throw await takeBack(ctx, { id: row.id, path }, error, true); // nobody was invited yet
    }
    try {
      row = invited ? await ctx.graph.patch(path, { attendees: invited }) : await ctx.graph.get(path, { $select: 'id,changeKey' });
    } catch (error) {
      throw await takeBack(ctx, { id: row.id, path }, error, !error.unsure);
    }
  }
  return only(row, 'events', undefined, attached(files, ids, row, 'events'));
}

async function createContact(ctx, element, { folder }) {
  const { json, notes } = write(element.children, 'contacts', ctx);
  if (notes.fileAs && json.fileAs === undefined) json.fileAs = fileAs(notes.fileAs, json);
  const files = (notes.attachments || []).map((e) => attachments.read(e, ctx, 'contacts'));
  const row = await ctx.graph.post(folder.items, json);
  ctx.learn(row, 'contacts', folder);
  const ids = await addFiles(ctx, ctx.at(row.id, 'contacts', folder.mailbox), files);
  return only(row, 'contacts', undefined, attached(files, ids, row, 'contacts'));
}

async function createTask(ctx, element, { folder }) {
  const { json, notes } = write(element.children, 'tasks', ctx);
  // To Do repeats a task from its due date.
  if (notes.starts && !json.dueDateTime) json.dueDateTime = { dateTime: notes.starts, timeZone: 'UTC' };
  const files = (notes.attachments || []).map((e) => attachments.read(e, ctx, 'tasks'));
  const row = { ...await ctx.graph.post(folder.items, json) };
  row.id = taskId(folder.key, row.id);
  const ids = await addFiles(ctx, ctx.at(row.id, 'tasks', folder.mailbox), files);
  return only(row, 'tasks', undefined, attached(files, ids, row, 'tasks'));
}

/** The files of a new contact or task; without them the item is not kept. */
async function addFiles(ctx, item, files) {
  const ids = [];
  try {
    for (const file of files) ids.push(await attachments.add(ctx, item.path, file, item.kind));
  } catch (error) {
    if (item.kind !== 'tasks') throw await takeBack(ctx, item, error, true);
    await ctx.graph.delete(item.path).catch(() => { error.message += ` The unfinished task is still there, with the id ${item.id}.`; });
    throw error;
  }
  return ids;
}

// --- changes -----------------------------------------------------------------------------------------------

// What an organizer changes without Graph mailing the attendees.
const QUIET = new Set(['categories', 'isReminderOn', 'reminderMinutesBeforeStart', 'showAs']);

async function updateItem(ctx, op) {
  const { ConflictResolution: conflict, MessageDisposition: disposition, SendMeetingInvitationsOrCancellations: invite } = op.attrs;
  const target = op.get('SavedItemFolderId');
  return ctx.each(op.get('ItemChanges').children, async (change) => {
    const updates = change.get('Updates') ? change.get('Updates').children : [];
    const item = await resolveItem(ctx, change.children.find((c) => /ItemId$/.test(c.name)));
    if (conflict === 'NeverOverwrite') await ctx.unchanged(item);
    const send = item.kind === 'messages' && (disposition === 'SendOnly' || disposition === 'SendAndSaveCopy');
    if (send && disposition === 'SendAndSaveCopy' && target) await sentItems(ctx, await ctx.folder(target.children[0]));
    const row = await applyChanges(ctx, item, updates, invite);
    if (send) {
      await sendSaved(ctx, item, disposition === 'SendAndSaveCopy');
      return items() + CONFLICTS;
    }
    return only(item.kind === 'tasks' ? { ...row, id: item.id } : row, item.kind) + CONFLICTS;
  });
}

const CONFLICTS = tag('m:ConflictResults', null, tag('t:Count', null, '0'));

async function applyChanges(ctx, item, updates, invite) {
  if (item.kind === 'groups') return groups.update(ctx, item, updates);
  const elements = [];
  const emptied = {};
  const cleared = {};
  for (const update of updates) {
    if (update.name === 'DeleteItemField') empty(update, item.kind, emptied, cleared);
    else {
      const holder = update.children.find((c) => !/URI$/.test(c.name));
      for (const field of holder ? holder.children : []) elements.push(update.name === 'AppendToItemField' ? await append(ctx, item, field) : field);
    }
  }
  const { json, notes } = write(elements, item.kind, ctx);
  if (notes.mime) throw unsupported('Microsoft Graph cannot replace the MIME content of a saved message.', 'save a new message with this content.');
  for (const [name, value] of Object.entries(emptied)) {
    if (Array.isArray(value) && Array.isArray(json[name])) json[name].push(...value);
    else if (json[name] === undefined) json[name] = value;
  }
  if (cleared.attendees) notes.attendees = { ...cleared.attendees, ...notes.attendees };
  if (item.kind === 'events') await eventChange(ctx, item, json, notes, invite);
  for (const name of ['emails', 'ims', 'phones', 'places']) if (cleared[name]) notes[name] = { ...cleared[name], ...notes[name] };
  if (cleared.phones) morePhones(json, Object.fromEntries(Object.entries(cleared.phones).filter(([key]) => notes.phones[key] === null)));
  if (notes.fileAs && json.fileAs === undefined) {
    json.fileAs = fileAs(notes.fileAs, { ...await ctx.graph.get(item.path, { $select: 'id,surname,givenName,middleName,companyName,generation,displayName' }), ...json });
  }
  if (notes.starts && json.dueDateTime === undefined) {
    const now = await ctx.graph.get(item.path);
    if (!now.dueDateTime) json.dueDateTime = { dateTime: notes.starts, timeZone: 'UTC' };
  }
  if (item.kind === 'contacts' && (notes.emails || notes.phones || notes.ims || notes.places)) await contactLists(ctx, item, json, notes);
  if (!Object.keys(json).length) {
    return item.kind === 'tasks' ? { id: item.id } : ctx.graph.get(item.path, { $select: 'id,changeKey' });
  }
  return ctx.graph.patch(item.path, json);
}

/** The value an AppendToItemField makes. */
async function append(ctx, item, field) {
  const { Element } = require('./xml');
  const result = new Element(field.name, field.attrs);
  if (field.name === 'Body') {
    const text = field.attrs.BodyType === 'Text';
    const now = await ctx.graph.get(item.path, { $select: 'id,body' }, text ? { Prefer: 'outlook.body-content-type="text"' } : undefined);
    const old = (now.body || {}).content || '';
    const end = text ? -1 : old.search(/<\/body>/i);
    result.text = end < 0 ? old + field.text : old.slice(0, end) + field.text + old.slice(end);
    return result;
  }
  const property = { ToRecipients: 'toRecipients', CcRecipients: 'ccRecipients', BccRecipients: 'bccRecipients', ReplyTo: 'replyTo' }[field.name];
  if (!property) throw new EwsError('ErrorInvalidPropertyAppend', `${field.name} cannot be appended to.`);
  const now = await ctx.graph.get(item.path, { $select: `id,${property}` });
  const old = (now[property] || []).map(({ emailAddress }) => {
    const box = new Element('Mailbox', {});
    for (const [name, value] of [['Name', emailAddress.name], ['EmailAddress', emailAddress.address]]) {
      const part = new Element(name, {});
      part.text = value || '';
      box.children.push(part);
    }
    return box;
  });
  result.children = [...old, ...field.children];
  return result;
}

async function eventChange(ctx, item, json, notes, invite) {
  const timed = notes.start || notes.end || notes.startZone || notes.recurrence || json.isAllDay !== undefined;
  const loud = timed || notes.attendees || Object.keys(json).some((name) => !QUIET.has(name));
  if (!loud) return;
  const known = await ctx.graph.get(item.path, { $select: 'id,isAllDay,start,end,originalStartTimeZone,originalEndTimeZone,attendees,isOrganizer' });
  if (timed) {
    // Graph needs both ends when an event turns into an all-day one or back.
    if (json.isAllDay !== undefined && json.isAllDay !== known.isAllDay) {
      const asText = (name) => time.iso(render.eventTime(known, name, ctx.zone));
      notes.start = notes.start || asText('start');
      notes.end = notes.end || asText('end');
    }
    times(json, notes, ctx, known);
  }
  mergeAttendees(json, notes, known);
  const meeting = known.isOrganizer !== false && ((known.attendees || []).length || (json.attendees || []).length);
  if (!meeting || TO_ALL.has(invite)) return;
  // A change of the attendees alone mails only those added or removed, as SendToChanged asks.
  const fields = Object.keys(json).filter((name) => !QUIET.has(name) && !(TO_CHANGED.has(invite) && name === 'attendees'));
  if (!fields.length) return;
  throw unsupported(`Microsoft Graph mails every attendee when the organizer changes ${fields.join(', ')}, and that cannot be turned off. `
    + `The call asks for ${invite || 'SendToNone'}, so nothing was changed.`, 'Update(mode, SendInvitationsOrCancellationsMode.SendToAllAndSaveCopy).');
}

/** EWS changes one address or phone of a contact, or one line of an address; Graph takes the whole. */
async function contactLists(ctx, item, json, notes) {
  const now = await ctx.graph.get(item.path, { $select: 'id,emailAddresses,imAddresses,businessPhones,homePhones,mobilePhone,businessAddress,homeAddress,otherAddress' });
  for (const [name, parts] of Object.entries(notes.places || {})) json[name] = { ...now[name], ...parts };
  const fill = (list, map, name) => {
    const slots = [0, 1, 2].map((n) => (`${name}${n + 1}` in map ? map[`${name}${n + 1}`] : (list || [])[n]));
    return slots.filter((v) => v && (typeof v === 'string' || v.address));
  };
  if (notes.emails) json.emailAddresses = fill(now.emailAddresses, notes.emails, 'EmailAddress');
  if (notes.ims) json.imAddresses = fill(now.imAddresses, notes.ims, 'ImAddress');
  if (notes.phones) {
    const pick = (list, names) => names.map((name, n) => (name in notes.phones ? notes.phones[name] : (list || [])[n])).filter(Boolean);
    json.businessPhones = pick(now.businessPhones, ['BusinessPhone', 'BusinessPhone2']);
    json.homePhones = pick(now.homePhones, ['HomePhone', 'HomePhone2']);
    if ('MobilePhone' in notes.phones) json.mobilePhone = notes.phones.MobilePhone || null;
    else delete json.mobilePhone;
  }
}

// --- deleting and moving --------------------------------------------------------------------------------------

async function deleteItem(ctx, op) {
  const how = op.attrs.DeleteType;
  const send = op.attrs.SendMeetingCancellations;
  return ctx.each(op.get('ItemIds').children, async (element) => {
    const item = await resolveItem(ctx, element);
    if (item.kind === 'tasks' && how !== 'HardDelete') throw unsupported('Microsoft Graph deletes a task for good: To Do has no Deleted Items.', 'Delete(DeleteMode.HardDelete).');
    if (how === 'SoftDelete' && item.kind !== 'messages') throw unsupported('Microsoft Graph has a soft delete for messages only.', 'DeleteMode.MoveToDeletedItems or HardDelete.');
    if (item.kind === 'events') await mayCancel(ctx, item, send);
    if (item.kind === 'tasks' || item.kind === 'groups') await ctx.graph.delete(item.path);
    else if (how === 'HardDelete') await ctx.graph.send('POST', `${item.path}/permanentDelete`);
    else if (item.kind === 'messages' && how === 'MoveToDeletedItems') await ctx.graph.post(`${item.path}/move`, { destinationId: 'deleteditems' });
    else await ctx.graph.delete(item.path);
    ctx.known.delete(item.id);
    return '';
  });
}

async function mayCancel(ctx, item, send) {
  if (TO_ALL.has(send)) return;
  const row = await ctx.graph.get(item.path, { $select: 'id,isOrganizer,attendees,isCancelled' });
  if (row.isOrganizer && (row.attendees || []).length && !row.isCancelled) {
    throw refuseMail('cancellations', 'Microsoft Graph mails every attendee when the organizer deletes a meeting', 'Delete(mode, SendCancellationsMode.SendToAllAndSaveCopy).');
  }
}

const mover = (action) => async (ctx, op) => {
  const folder = await ctx.folder(op.get('ToFolderId').children[0]);
  return ctx.each(op.get('ItemIds').children, async (element) => {
    const item = await ctx.item(element);
    const move = action === 'move';
    if (item.kind === 'groups') throw unsupported(`Microsoft Graph has no ${action} for contact groups: they are in the default Contacts folder only.`);
    if (item.kind === 'tasks') return only(await transferTask(ctx, item, folder, move, attachments.add), 'tasks');
    if (item.kind !== 'messages') {
      if (folder.kind === 'messages' && move && await ctx.is(folder, 'deleteditems')) throw unsupported('Microsoft Graph has no move for this item.', 'Delete(DeleteMode.MoveToDeletedItems).');
      return only(await transfer(ctx, item, folder, move), item.kind);
    }
    if (folder.kind !== 'messages') throw new EwsError('ErrorMoveCopyFailed', 'A message can be put in a mail folder only.');
    if (!await ctx.sameMailbox(folder.mailbox, item.mailbox)) return only(await transfer(ctx, item, folder, move), 'messages');
    const row = await ctx.graph.post(`${item.path}/${action}`, { destinationId: toGraph(folder.key) });
    ctx.learn(row, 'messages', folder);
    if (action === 'move') ctx.known.delete(item.id);
    return only(row, 'messages');
  });
};

/** Sets the read flag of many messages, a few at a time. */
async function markRead(ctx, folder, read) {
  const rows = await ctx.graph.list(folder.items, { $filter: `isRead eq ${!read}`, $select: 'id', $top: 1000 });
  await pool(rows, (row) => ctx.graph.patch(`${ctx.base(folder.mailbox)}/messages/${pathId(row.id)}`, { isRead: read }));
}

module.exports = {
  createItem, updateItem, sendItem, deleteItem, moveItem: mover('move'), copyItem: mover('copy'), markRead,
};
