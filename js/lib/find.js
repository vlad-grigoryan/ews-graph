'use strict';
// FindItem, GetItem, FindFolder, GetFolder, FindConversation, GetConversationItems.
const { EwsError, GraphError, unsupported } = require('./errors');
const { tag, text } = require('./xml');
const { toEws, toGraph, pathId } = require('./ids');
const { Filter, search, quote, rank } = require('./filter');
const { Folder, folderXml, taskId, FOLDER_CLASSES, FOLDER_CLASS } = require('./context');
const { permissionSet } = require('./delegates');
const { PICTURE } = require('./attachments');
const { pool } = require('./graph');
const groups = require('./groups');
const render = require('./render');
const mapi = require('./mapi');
const mime = require('./mime');
const { words } = require('./words');
const time = require('./time');
const recurrence = require('./recurrence');

const PAGE = 1000; // the largest $top Outlook's collections take
const SEARCH_LIMIT = 1000;
const FOLDER_SELECT = 'id,displayName,parentFolderId,childFolderCount,totalItemCount,unreadItemCount';
const TEXT = { Prefer: 'outlook.body-content-type="text"' };
const SERIES = 'Binary {00062002-0000-0000-C000-000000000046} Id 0x8216';

const wantsText = (shape) => shape.bodyType === 'Text' || (shape.fields.includes('item:TextBody') && !shape.fields.includes('item:Body') && shape.base !== 'AllProperties');

/** The rows of a folder that a view shows: {rows, total, next}. `view` is {offset, size, fromEnd}. */
async function page(ctx, folder, { path = folder.items, params, check, sort, view, headers, more = [] }) {
  const { offset = 0, size = Infinity } = view;
  if (check || sort || view.fromEnd || more.length) {
    let rows = await ctx.graph.list(path, { ...params, $top: PAGE }, { headers });
    const cut = Boolean(params.$search) && rows.length >= SEARCH_LIMIT;
    if (check) rows = rows.filter(check);
    rows.push(...more);
    // Graph stops there without a word: only the first ones in its own order are sure to be right.
    if (cut && (sort || view.fromEnd || offset + size > rows.length)) {
      throw new EwsError('ErrorExceededFindCountLimit', `Microsoft Graph's search gives the first ${SEARCH_LIMIT} matches only, and there may be more. Narrow the query string, or use a SearchFilter.`);
    }
    if (sort) rows.sort(sort);
    const start = view.fromEnd ? Math.max(0, rows.length - offset - size) : offset;
    const end = view.fromEnd ? rows.length - offset : Math.min(rows.length, offset + size);
    const last = view.fromEnd ? start === 0 : end >= rows.length && !cut;
    return { rows: rows.slice(start, end), total: rows.length, next: view.fromEnd ? rows.length - start : end, last };
  }
  const first = await ctx.graph.get(path, {
    ...params, $top: Math.min(size, PAGE), $skip: offset || undefined, $count: 'true',
  }, headers);
  const rows = first.value || [];
  let link = first['@odata.nextLink'];
  while (link && rows.length < size) {
    const more = await ctx.graph.get(link, undefined, headers);
    rows.push(...more.value || []);
    link = more['@odata.nextLink'];
  }
  const extra = rows.length > size;
  rows.length = Math.min(rows.length, size);
  const total = first['@odata.count'];
  const end = offset + rows.length;
  const last = total !== undefined ? end >= total : !link && !extra;
  return { rows, total: total !== undefined ? total : end + (last ? 0 : 1), next: end, last };
}

function readView(op) {
  const paged = op.get('IndexedPageItemView') || op.get('IndexedPageFolderView');
  const number = (value) => (value === undefined ? undefined : Number(value));
  if (paged) {
    return { offset: Number(paged.attrs.Offset || 0), size: number(paged.attrs.MaxEntriesReturned) || PAGE, fromEnd: paged.attrs.BasePoint === 'End' };
  }
  const seek = op.get('SeekToConditionPageItemView');
  // The library writes this view's base point as a number.
  if (seek) return { offset: 0, size: number(seek.attrs.MaxEntriesReturned) || PAGE, seek: seek.get('Condition').children[0], back: /^(1|End)$/.test(seek.attrs.BasePoint) };
  const other = op.get('CalendarView') || op.get('ContactsView');
  return { offset: 0, size: (other && number(other.attrs.MaxEntriesReturned)) || PAGE, calendar: other && other.name === 'CalendarView' ? other.attrs : null };
}

async function findItem(ctx, op) {
  const shape = render.readShape(op.get('ItemShape'), { summary: true });
  const grouping = op.get('GroupBy');
  if (/^(Associated|2)$/.test(op.attrs.Traversal)) throw unsupported('Microsoft Graph has no associated (hidden) items.');
  const view = readView(op);
  const query = op.value('QueryString');
  return ctx.each(op.get('ParentFolderIds').children, async (element) => {
    const folder = /^(SoftDeleted|1)$/.test(op.attrs.Traversal) ? ctx.distinguished('recoverableitemsdeletions', (await ctx.folder(element)).mailbox) : await ctx.folder(element);
    const { kind } = folder;
    const filter = new Filter(kind, ctx.zone);
    const restriction = op.get('Restriction');
    // Graph takes no $filter and $orderby with $search, and To Do few of either: checked here.
    const here = query || kind === 'tasks';
    const own = query && (kind === 'events' || kind === 'tasks') ? words(query, kind) : null;
    const special = grouping || view.seek ? { group: grouping && [grouping, grouping.get('AggregateOn')].map((e) => filter.target(e)), seek: view.seek && filter.read(view.seek).test } : null;
    if (special && special.group) special.group.forEach((target) => filter.needs(target));
    let plan;
    if (here) {
      const only = restriction ? filter.read(restriction.children[0]).test : () => true;
      const check = own ? (row) => own.test(row) && only(row) : only;
      if (own) own.select.forEach((name) => filter.select.add(name));
      const sort = filter.sorter(filter.orders(op.get('SortOrder')));
      plan = { params: query && !own ? { $search: search(query) } : {}, check, sort, select: [...filter.select], ids: [...filter.ids] };
    } else plan = filter.plan(restriction, op.get('SortOrder'));
    if (special) Object.assign(plan, { select: [...filter.select], ids: [...filter.ids] });
    const { check, sort } = plan;
    const params = { ...render.selection(shape, kind, plan), ...plan.params };
    let path = folder.items;
    if (view.calendar) {
      if (kind !== 'events') throw new EwsError('ErrorCalendarFolderIsInvalidForCalendarView', 'A calendar view needs a calendar folder.');
      path = `${folder.path}/calendarView`;
      params.startDateTime = time.iso(time.parseDate(view.calendar.StartDate, ctx.zone));
      params.endDateTime = time.iso(time.parseDate(view.calendar.EndDate, ctx.zone));
      if (!params.$orderby) params.$orderby = 'start/dateTime';
    }
    let order = sort;
    let more = [];
    if (kind === 'contacts' && folder.wellKnown) {
      more = await contactGroups(ctx, folder, { shape, query, restriction });
      if (more.length) { // one order over both
        const both = new Filter(kind, ctx.zone);
        order = both.sorter(both.orders(op.get('SortOrder')));
        const { $select: fields = '' } = params;
        params.$select = [...new Set([...fields.split(','), ...both.select])].filter(Boolean).join(',');
        params.$expand = mapi.expand([...new Set([...render.idsOf(shape, kind), ...plan.ids, ...both.ids])]) || undefined;
        delete params.$orderby;
        if (params.$filter) params.$filter = params.$filter.replace(/^displayName ge '' and /, '');
      }
    }
    let found = await page(ctx, folder, { path, params, check, sort: order, view: special ? { offset: 0, size: Infinity } : view, headers: wantsText(shape) ? TEXT : undefined, more });
    if (special) found = special.group ? grouped(found.rows, special.group.map((target) => (row) => filter.value(row, target)), grouping, view) : sought(found.rows, special.seek, view);
    const parent = (kind === 'events' || kind === 'tasks') && render.chosen(shape, kind).includes('item:ParentFolderId')
      ? (folder.wellKnown ? (await ctx.graph.get(folder.path)).id : folder.key) : undefined;
    const items = found.rows.map((row) => {
      if (parent) row.parentFolderId = parent;
      if (row.isGroup) {
        ctx.known.set(row.id, { kind: 'groups', mailbox: folder.mailbox });
        return render.render(row, 'groups', shape, { zone: ctx.zone });
      }
      if (kind === 'tasks') row.id = taskId(folder.key, row.id);
      else ctx.learn(row, kind, folder);
      return render.render(row, kind, shape, { zone: ctx.zone });
    });
    const attrs = { IndexedPagingOffset: found.next, TotalItemsInView: found.total, IncludesLastItemInRange: found.last };
    if (!found.groups) return tag('m:RootFolder', attrs, tag('t:Items', null, items.join('')));
    let at = 0;
    return tag('m:RootFolder', attrs, tag('t:Groups', null, found.groups.map(({ index, count }) => {
      const inside = items.slice(at, at + count);
      at += count;
      return tag('t:GroupedItems', null, text('t:GroupIndex', index) + tag('t:Items', null, inside.join('')));
    }).join('')));
  });
}

/** A page that begins (or, from the end, stops) at the item the view asks for. */
function sought(rows, test, { size, back }) {
  const at = back ? rows.findLastIndex(test) : rows.findIndex(test);
  const start = at < 0 ? rows.length : back ? Math.max(0, at - size + 1) : at;
  const end = at < 0 ? rows.length : back ? at + 1 : Math.min(rows.length, at + size);
  return { rows: rows.slice(start, end), total: rows.length, next: end, last: back ? start === 0 : end >= rows.length };
}

/** Rows by groups, which stand in the order of the largest or smallest value of a field in each. */
function grouped(rows, [key, measure], grouping, { offset, size, fromEnd }) {
  const groupsOf = new Map();
  for (const row of rows) {
    const value = key(row);
    const name = JSON.stringify(typeof value === 'string' ? value.toLowerCase() : value === undefined ? null : value);
    if (!groupsOf.has(name)) groupsOf.set(name, []);
    groupsOf.get(name).push(row);
  }
  const sign = grouping.get('AggregateOn').attrs.Aggregate === 'Maximum' ? 1 : -1;
  const list = [...groupsOf.values()].map((inside) => ({ inside, best: inside.map(measure).reduce((a, b) => (sign * rank(b, a) > 0 ? b : a)) }));
  list.sort((a, b) => (grouping.attrs.Order === 'Descending' ? -1 : 1) * rank(a.best, b.best));
  const all = list.flatMap(({ inside }, index) => inside.map((row) => ({ row, index })));
  const start = fromEnd ? Math.max(0, all.length - offset - size) : offset;
  const end = fromEnd ? Math.max(0, all.length - offset) : offset + size;
  const part = all.slice(start, end);
  const found = [];
  for (const { index } of part) if (found.length && found[found.length - 1].index === index) found[found.length - 1].count += 1; else found.push({ index, count: 1 });
  return { rows: part.map(({ row }) => row), groups: found, total: all.length, next: fromEnd ? all.length - start : offset + part.length, last: fromEnd ? start === 0 : offset + part.length >= all.length };
}

/** The contact groups that a search of the Contacts folder finds: EWS has them among the contacts. */
async function contactGroups(ctx, folder, { shape, query, restriction }) {
  const filter = new Filter('contacts', ctx.zone);
  const test = restriction ? filter.read(restriction.children[0]).test : () => true;
  const words = (query || '').toLowerCase().replace(/"/g, '').split(/\s+/).filter(Boolean);
  const rows = await groups.all(ctx, folder.mailbox, { ids: [...new Set([...render.idsOf(shape, 'groups'), ...filter.ids])] });
  return rows.map(groups.asContact).filter((row) => test(row) && words.every((word) => String(row.displayName).toLowerCase().includes(word)));
}

/** The MIME content of an item, base64: Graph's own for a message, ewsgraph's for an event or a contact. */
async function mimeOf(ctx, { kind, path }) {
  if (kind === 'messages') return (await ctx.graph.send('GET', `${path}/$value`, { as: 'buffer' })).buffer.toString('base64');
  if (kind === 'events') {
    const row = await ctx.graph.get(path);
    const all = row.type === 'seriesMaster' ? await series(ctx, path) : null;
    const changed = all ? await pool(all.modified, (r) => ctx.graph.get(path.replace(/[^/]+$/, pathId(r.id)))) : [];
    return mime.calendar(row, { zone: ctx.zone, series: all, changed });
  }
  if (kind === 'contacts') {
    const ids = [...Object.values(render.PHONES), render.PICTURE];
    const row = await ctx.graph.get(path, { $expand: mapi.expand(ids) });
    const photo = render.hasPicture(row) ? (await ctx.graph.send('GET', `${path}/photo/$value`, { as: 'buffer' })).buffer.toString('base64') : undefined;
    return mime.card(row, { photo, phones: Object.entries(render.PHONES).map(([key, id]) => [key, mapi.read(row, id)]).filter(([, value]) => value) });
  }
  throw unsupported(`There is no MIME content for ${kind === 'tasks' ? 'tasks' : 'contact groups'}.`);
}

/** One item, whole: with its attachments, text body, MIME, series and meeting as the shape asks. */
async function fetchItem(ctx, item, shape) {
  const { kind, path } = item;
  if (kind === 'groups') {
    const row = await groups.fetch(ctx, item, { ids: render.idsOf(shape, kind), members: render.chosen(shape, kind).includes('distributionlist:Members') });
    if (render.chosen(shape, kind).includes('item:ParentFolderId')) row.parentFolderId = (await ctx.graph.get(ctx.distinguished('contacts', item.mailbox).path)).id;
    return { row, xml: render.render(row, kind, shape, { zone: ctx.zone }) };
  }
  const params = render.selection(shape, kind);
  const uris = render.chosen(shape, kind);
  const onlyText = wantsText(shape);
  const row = await ctx.graph.get(path, params, onlyText ? TEXT : undefined);
  const context = { zone: ctx.zone };
  if (kind === 'tasks') row.id = item.id;
  else ctx.known.set(row.id, { kind, mailbox: item.mailbox });
  const jobs = [];
  if (uris.includes('item:Attachments') && kind === 'contacts' && render.hasPicture(row)) row.attachments = [PICTURE];
  if (uris.includes('item:Attachments') && kind === 'tasks' && row.hasAttachments) jobs.push(ctx.graph.list(`${path}/attachments`).then((list) => { row.attachments = list; }));
  if (uris.includes('item:ParentFolderId') && kind === 'tasks') row.parentFolderId = item.list;
  const beside = uris.some((uri) => render.FIELDS[kind][uri].near);
  if (kind === 'events' && (beside || uris.includes('item:ParentFolderId'))) {
    jobs.push(ctx.graph.get(`${path}/calendar`, { $select: 'id' }).then(async ({ id }) => {
      row.parentFolderId = id;
      ctx.known.set(id, { folder: 'events', mailbox: item.mailbox });
      if (beside) context.near = await around(ctx, item, id);
    }));
  }
  if (uris.includes('item:Attachments') && (kind === 'messages' || kind === 'events')) {
    if (row.hasAttachments || /cid:/i.test((row.body || {}).content || '')) jobs.push(attachments(ctx, item).then((list) => { row.attachments = list; }));
  }
  if (shape.fields.includes('item:TextBody') && !onlyText && kind !== 'contacts') {
    jobs.push(ctx.graph.get(path, { $select: 'id,body' }, TEXT).then((g) => { context.textBody = (g.body || {}).content || ''; }));
  }
  if (shape.mime) {
    jobs.push(mimeOf(ctx, item).then((content) => { context.mime = content; }));
  }
  if (kind === 'events' && row.type === 'seriesMaster' && uris.some((uri) => render.FIELDS.events[uri].series)) {
    jobs.push(series(ctx, path).then((s) => { context.series = s; }));
  }
  if (kind === 'messages' && /eventMessage/.test(row['@odata.type'] || '')) {
    const wants = shape.base === 'AllProperties' || shape.fields.some((uri) => /^(calendar|meeting|meetingRequest):/.test(uri));
    if (wants) jobs.push(meeting(ctx, path).then((found) => { context.meeting = found; }));
  }
  await Promise.all(jobs);
  return { row, xml: render.render(row, kind, shape, context) };
}

const ATTACHMENT_SELECT = 'id,name,contentType,size,isInline,lastModifiedDateTime';

/** An item's attachments without their bytes. The content id is on file attachments only. */
async function attachments(ctx, item) {
  const path = `${item.path}/attachments`;
  try {
    return await ctx.graph.list(path, { $select: `${ATTACHMENT_SELECT},microsoft.graph.fileAttachment/contentId` });
  } catch (error) {
    if (!(error instanceof GraphError) || error.status !== 400) throw error;
    return ctx.graph.list(path, { $select: ATTACHMENT_SELECT });
  }
}

/** The meetings over an event and those that end or begin where it does. */
async function around(ctx, item, calendar) {
  const row = await ctx.graph.get(item.path, { $select: 'id,type,start,end,isAllDay' });
  const [start, end] = ['start', 'end'].map((name) => render.eventTime(row, name, ctx.zone));
  const rows = await ctx.graph.list(`${ctx.base(item.mailbox)}/calendars/${pathId(calendar)}/calendarView`, {
    startDateTime: time.iso(start - 60000), endDateTime: time.iso(end + 60000), $select: 'id,changeKey,subject,start,end,isAllDay,showAs,location,isCancelled,seriesMasterId', $top: 100,
  });
  const result = { conflicting: [], adjacent: [] };
  for (const other of rows) {
    // A series does not stand in its own way.
    if ([other.id, row.type === 'seriesMaster' && other.seriesMasterId].some((id) => id && toGraph(id) === toGraph(row.id)) || other.isCancelled || other.showAs === 'free') continue;
    const [from, to] = ['start', 'end'].map((name) => render.eventTime(other, name, ctx.zone));
    if (from < end && to > start) result.conflicting.push(other);
    else if (from === end || to === start) result.adjacent.push(other);
  }
  return result;
}

/** A meeting message with its calendar event, which is not there when the meeting was deleted; null without permission. */
async function meeting(ctx, path) {
  try {
    return await ctx.graph.get(path, { $expand: 'microsoft.graph.eventMessage/event' });
  } catch (error) {
    if (error instanceof GraphError && [400, 403, 404].includes(error.status)) return null;
    throw error;
  }
}

const EPOCH = Date.UTC(1601, 0, 1);
const WINDOW = 4 * 365 * 86400000; // /instances takes at most five years
const INSTANCE = 'id,changeKey,start,end,isAllDay,originalStart,type';

/** What Exchange keeps about a series: {start, end, deleted (instants), modified}, times in ms. */
async function loadSeries(ctx, path) {
  const row = await ctx.graph.get(path, {
    $select: 'id,type,isAllDay,recurrence', $expand: `singleValueExtendedProperties($filter=id eq '${SERIES}')`,
  });
  const [property] = row.singleValueExtendedProperties || [];
  if (row.type !== 'seriesMaster' || !row.recurrence) return null;
  if (!property) throw new EwsError('ErrorCalendarInvalidRecurrence', 'Microsoft Graph gave a series without its recurrence data.');
  const blob = recurrence.readBlob(Buffer.from(property.value, 'base64'));
  // Days of an all-day series are the program's days, as for its other times.
  const zone = row.isAllDay ? ctx.zone : time.iana(row.recurrence.range.recurrenceTimeZone) || 'UTC';
  const at = (minutes) => time.wallToInstant(new Date(EPOCH + minutes * 60000).toISOString().slice(0, 19), zone);
  return {
    start: at(blob.startDate),
    end: blob.endDate === null ? null : at(blob.endDate + 1440),
    deleted: blob.deleted.map((day) => at(day + blob.startOffset)),
    changed: blob.modified.length ? [at(Math.min(...blob.modified)) - 86400000, at(Math.max(...blob.modified)) + 2 * 86400000] : null,
  };
}

async function instances(ctx, path, low, high, more = {}) {
  const rows = [];
  for (let from = low; from < high; from += WINDOW) {
    rows.push(...await ctx.graph.list(`${path}/instances`, {
      startDateTime: time.iso(from), endDateTime: time.iso(Math.min(high, from + WINDOW)), $select: INSTANCE, $top: more.limit || 500, $orderby: more.order,
    }, { limit: more.limit }));
    if (more.limit && rows.length >= more.limit) break;
  }
  return rows;
}

async function series(ctx, path) {
  const known = await loadSeries(ctx, path);
  if (!known) return null;
  const [first, last, changed] = await Promise.all([
    instances(ctx, path, known.start, known.end || known.start + WINDOW, { order: 'start/dateTime', limit: 1 }),
    known.end ? instances(ctx, path, Math.max(known.start, known.end - WINDOW), known.end, { order: 'start/dateTime desc', limit: 1 }) : [],
    known.changed ? instances(ctx, path, ...known.changed) : [],
  ]);
  return { first: first[0], last: last[0], deleted: known.deleted, modified: changed.filter((r) => r.type === 'exception') };
}

/** The index-th occurrence (from 1) of a series, counted as EWS counts: deleted ones keep their place. */
async function occurrence(ctx, masterId, index) {
  const master = ctx.at(masterId, 'events', (ctx.known.get(masterId) || {}).mailbox);
  const known = await loadSeries(ctx, master.path);
  const outOfRange = () => new EwsError('ErrorCalendarOccurrenceIndexIsOutOfRecurrenceRange', `The series has no occurrence ${index}.`);
  if (!known) throw outOfRange();
  let entries = [];
  const found = [];
  for (let low = known.start; ; low += WINDOW) {
    const high = known.end ? Math.min(known.end, low + WINDOW) : low + WINDOW;
    const rows = await instances(ctx, master.path, low, high);
    found.push(...rows.map((row) => [Date.parse(row.originalStart), row]));
    entries = [...found, ...known.deleted.filter((at) => at < high).map((at) => [at, null])].sort((a, b) => a[0] - b[0]);
    if (entries.length >= index || (known.end ? high >= known.end : !rows.length)) break;
  }
  if (index < 1 || entries.length < index) throw outOfRange();
  if (!entries[index - 1][1]) throw new EwsError('ErrorCalendarOccurrenceIsDeletedFromRecurrence', `Occurrence ${index} was deleted from the series.`);
  return ctx.at(entries[index - 1][1].id, 'events', master.mailbox);
}

/** The item an id element of any kind names. */
async function resolveItem(ctx, element) {
  if (element.name === 'OccurrenceItemId') return occurrence(ctx, element.attrs.RecurringMasterId, Number(element.attrs.InstanceIndex));
  if (element.name === 'RecurringMasterItemId') {
    const child = ctx.at(element.attrs.OccurrenceId, 'events', (ctx.known.get(element.attrs.OccurrenceId) || {}).mailbox);
    const { seriesMasterId } = await ctx.graph.get(child.path, { $select: 'id,seriesMasterId' });
    if (!seriesMasterId) throw new EwsError('ErrorCalendarOccurrenceIndexIsOutOfRecurrenceRange', 'The item is not an occurrence of a series.');
    return ctx.at(seriesMasterId, 'events', child.mailbox);
  }
  return ctx.item(element);
}

async function getItem(ctx, op) {
  const shape = render.readShape(op.get('ItemShape'));
  return ctx.each(op.get('ItemIds').children, async (element) => {
    const { xml } = await fetchItem(ctx, await resolveItem(ctx, element), shape);
    return tag('m:Items', null, xml);
  });
}

// --- folders ---------------------------------------------------------------------------------------

/** What a folder is in EWS terms, for filters: {uri: value}. */
const FOLDER_VALUES = {
  'folder:DisplayName': (r) => (r.displayName !== undefined ? r.displayName : r.name),
  'folder:TotalCount': (r) => r.totalItemCount, 'folder:UnreadCount': (r) => r.unreadItemCount,
  'folder:ChildFolderCount': (r) => r.childFolderCount || 0,
  'folder:FolderClass': (r) => FOLDER_CLASSES[r.kind],
  'folder:ParentFolderId': (r) => toEws(r.parentFolderId), 'folder:FolderId': (r) => toEws(r.id),
};

function folderTest(node) {
  if (node.name === 'And') { const all = node.children.map(folderTest); return (r) => all.every((t) => t(r)); }
  if (node.name === 'Or') { const all = node.children.map(folderTest); return (r) => all.some((t) => t(r)); }
  if (node.name === 'Not') { const inner = folderTest(node.children[0]); return (r) => !inner(r); }
  const uri = (node.get('FieldURI') || { attrs: {} }).attrs.FieldURI;
  const value = FOLDER_VALUES[uri];
  if (!value) throw new EwsError('ErrorUnsupportedPathForQuery', `Folders cannot be searched on ${uri || 'an extended property'} through Microsoft Graph.`);
  return Filter.test(node, value);
}

async function optional(work) {
  try {
    return await work();
  } catch (error) {
    if (error instanceof GraphError && [403, 404].includes(error.status)) return [];
    throw error;
  }
}

/** Every mail folder of a mailbox, flat (Graph's delta lists the whole tree). */
async function allMailFolders(ctx, base) {
  const rows = await ctx.graph.list(`${base}/mailFolders/delta`, { $select: FOLDER_SELECT }, { headers: { Prefer: 'odata.maxpagesize=250' } });
  const found = new Map(); // a delta may name a folder twice, or one that is gone
  for (const row of rows) if (row['@removed']) found.delete(row.id); else found.set(row.id, row);
  return [...found.values()];
}

async function calendars(ctx, base, wanted) {
  const rows = await ctx.graph.list(`${base}/calendars`, { $top: 100 });
  const own = rows.find((r) => r.isDefaultCalendar);
  const owner = (r) => ((r && r.owner) || {}).address;
  // Calendars that others share are in the list too; they belong to other mailboxes.
  const mine = (r) => !owner(r) || !owner(own) || owner(r).toLowerCase() === owner(own).toLowerCase();
  return rows.filter((r) => Boolean(r.isDefaultCalendar) === wanted && mine(r)).map((r) => ({ ...r, kind: 'events' }));
}

/** The folders under one: mail folders in their tree; under the root also the calendar and contacts. */
async function childFolders(ctx, folder, deep) {
  const { base } = folder;
  if (folder.kind === 'events') return folder.wellKnown ? calendars(ctx, base, false) : [];
  if (folder.kind === 'contacts') {
    const top = await ctx.graph.list(folder.wellKnown ? `${base}/contactFolders` : `${folder.path}/childFolders`, { $top: 100 });
    const rows = top.filter((r) => r.wellKnownName !== 'contacts').map((r) => ({ ...r, kind: 'contacts' }));
    if (!deep) return rows;
    const below = await pool(rows, (r) => childFolders(ctx, new Folder(base, 'contacts', r.id, folder.mailbox), true));
    return [...rows, ...below.flat()];
  }
  if (folder.kind === 'tasks') return [];
  let rows;
  if (deep) {
    const [every, self] = await Promise.all([allMailFolders(ctx, base), ctx.graph.get(folder.path, { $select: 'id' })]);
    const inside = new Set([self.id]);
    for (let size = 0; size !== inside.size;) {
      size = inside.size;
      for (const row of every) if (inside.has(row.parentFolderId)) inside.add(row.id);
    }
    rows = every.filter((row) => row.id !== self.id && inside.has(row.id));
  } else rows = await ctx.graph.list(`${folder.path}/childFolders`, { $select: FOLDER_SELECT, $top: 250 });
  rows = rows.map((r) => ({ ...r, kind: 'messages' }));
  if (folder.root) {
    const more = [optional(async () => {
      const [main] = await calendars(ctx, base, true);
      return [...(main ? [main] : []), ...(deep ? await calendars(ctx, base, false) : [])];
    }), optional(async () => {
      const contacts = ctx.distinguished('contacts', folder.mailbox);
      const main = await ctx.graph.get(contacts.path);
      return [{ ...main, kind: 'contacts' }, ...(deep ? await childFolders(ctx, contacts, true) : [])];
    })];
    rows.push(...(await Promise.all(more)).flat());
  }
  return rows;
}

function learnFolder(ctx, row, kind, mailbox) { ctx.known.set(row.id, { folder: kind, mailbox }); }

async function findFolder(ctx, op) {
  const view = readView(op);
  const restriction = op.get('Restriction');
  const test = restriction && folderTest(restriction.children[0]);
  return ctx.each(op.get('ParentFolderIds').children, async (element) => {
    const folder = await ctx.folder(element);
    let rows = await childFolders(ctx, folder, op.attrs.Traversal === 'Deep');
    if (test) rows = rows.filter(test);
    const total = rows.length;
    rows = rows.slice(view.offset, view.offset + view.size);
    rows.forEach((r) => learnFolder(ctx, r, r.kind, folder.mailbox));
    const more = folderExtras(op);
    const xml = await pool(rows, async (r) => {
      if (!more.ids.length && !more.permissions) return folderXml(r, r.kind);
      const found = r.kind === 'tasks' ? new Folder(folder.base, 'tasks', r.id, folder.mailbox) : await ctx.folderById(r.id, folder.mailbox);
      return folderXml(r, r.kind, await folderMore(ctx, found, more, more.ids.length ? await readFolder(ctx, found, more.ids) : r));
    });
    const next = view.offset + rows.length;
    return tag('m:RootFolder', { IndexedPagingOffset: next, TotalItemsInView: total, IncludesLastItemInRange: next >= total },
      tag('t:Folders', null, xml.join('')));
  });
}

/** What a FolderShape asks for beyond the usual. */
function folderExtras(op) {
  const shape = render.readShape(op.get('FolderShape'));
  return { extended: shape.extended, ids: shape.extended.map(mapi.graphId), permissions: shape.fields.includes('folder:PermissionSet') };
}

async function folderMore(ctx, folder, { extended, permissions }, row) {
  const values = extended.map((attrs) => [attrs, mapi.read(row, mapi.graphId(attrs))]).filter(([, value]) => value !== undefined);
  return values.map(([attrs, value]) => mapi.render(attrs, value)).join('') + (permissions && folder.kind === 'events' ? await permissionSet(ctx, folder) : '');
}

/** Graph keeps extended properties of mail and contact folders only. */
async function readFolder(ctx, folder, ids = []) {
  const params = {};
  if (folder.kind === 'messages') params.$select = FOLDER_SELECT;
  if (folder.kind === 'messages' || folder.kind === 'contacts') params.$expand = mapi.expand([...new Set([...(folder.kind === 'messages' ? [FOLDER_CLASS] : []), ...ids])]) || undefined;
  const row = await ctx.graph.get(folder.path, params);
  // $select leaves out what only a search folder has.
  return /mailSearchFolder$/.test(row['@odata.type'] || '') ? { ...await ctx.graph.get(folder.path), ...row } : row;
}

async function getFolder(ctx, op) {
  const more = folderExtras(op);
  return ctx.each(op.get('FolderIds').children, async (element) => {
    const folder = await ctx.folder(element);
    const row = await readFolder(ctx, folder, more.ids);
    learnFolder(ctx, row, folder.kind, folder.mailbox);
    return tag('m:Folders', null, folderXml(row, folder.kind, await folderMore(ctx, folder, more, row)
      + (folder.wellKnown ? text('t:DistinguishedFolderId', folder.wellKnown) : '')));
  });
}

// --- conversations -----------------------------------------------------------------------------------

const CONVERSATION_SELECT = 'id,changeKey,conversationId,subject,from,toRecipients,isRead,hasAttachments,importance,categories,receivedDateTime,lastModifiedDateTime,bodyPreview,flag,isDraft';
const unique = (list) => [...new Set(list.filter(Boolean))];
const newest = (a, b) => Date.parse(b.receivedDateTime) - Date.parse(a.receivedDateTime);

async function findConversation(ctx, op) {
  const view = readView(op);
  const folder = await ctx.folder(op.get('ParentFolderId').children[0]);
  if (folder.kind !== 'messages') throw new EwsError('ErrorInvalidFolderId', 'Conversations are in mail folders only.');
  const query = op.value('QueryString');
  const wanted = view.offset + view.size;
  const groups = new Map();
  let more = false;
  const params = { $select: CONVERSATION_SELECT, $top: 100, ...(query ? { $search: search(query) } : { $orderby: 'receivedDateTime desc' }) };
  for await (const row of ctx.graph.rows(folder.items, params)) {
    if (!groups.has(row.conversationId)) {
      if (groups.size >= wanted) { more = true; break; }
      groups.set(row.conversationId, [row]);
    } else groups.get(row.conversationId).push(row);
  }
  const shown = [...groups.keys()].slice(view.offset, wanted);
  // The scan stopped early: older messages of a conversation may lie behind the point it reached.
  const lists = await pool(shown, async (id) => (more
    ? ctx.graph.list(folder.items, { $filter: `conversationId eq ${quote(id)}`, $select: CONVERSATION_SELECT, $top: 100 })
    : groups.get(id)));
  const list = (name, values) => tag(name, null, values.map((v) => text('t:String', v)).join(''));
  const xml = lists.map((rows, n) => {
    rows.sort(newest);
    rows.forEach((r) => ctx.learn(r, 'messages', folder));
    const [last] = rows;
    const who = (r) => (r.from && r.from.emailAddress && (r.from.emailAddress.name || r.from.emailAddress.address));
    const unread = rows.filter((r) => !r.isRead);
    const rank = (r) => ['low', 'normal', 'high'].indexOf(r.importance);
    const importance = rows.reduce((a, b) => (rank(b) > rank(a) ? b : a)).importance || 'normal';
    return tag('t:Conversation', null, tag('t:ConversationId', { Id: toEws(shown[n]) })
      + text('t:ConversationTopic', (last.subject || '').replace(/^((re|fw|fwd):\s*)+/i, ''))
      + list('t:UniqueRecipients', unique(rows.flatMap((r) => (r.toRecipients || []).map((t) => t.emailAddress.name || t.emailAddress.address))))
      + (unread.length ? list('t:UniqueUnreadSenders', unique(unread.map(who))) : '')
      + list('t:UniqueSenders', unique(rows.map(who)))
      + text('t:LastDeliveryTime', time.iso(Date.parse(last.receivedDateTime)))
      + (rows.some((r) => (r.categories || []).length) ? list('t:Categories', unique(rows.flatMap((r) => r.categories || []))) : '')
      + text('t:HasAttachments', rows.some((r) => r.hasAttachments)) + text('t:MessageCount', rows.length) + text('t:UnreadCount', unread.length)
      + text('t:Importance', importance[0].toUpperCase() + importance.slice(1))
      + tag('t:ItemIds', null, rows.map((r) => render.itemId(r, 'messages')).join(''))
      + text('t:LastModifiedTime', time.iso(Math.max(...rows.map((r) => Date.parse(r.lastModifiedDateTime)))))
      + text('t:Preview', last.bodyPreview));
  });
  return ctx.single(tag('m:Conversations', null, xml.join('')) + text('m:TotalConversationsInView', more ? wanted + 1 : groups.size)
    + text('m:IndexedOffset', view.offset + shown.length));
}

async function getConversationItems(ctx, op) {
  const shape = render.readShape(op.get('ItemShape'));
  const ignored = new Set();
  for (const element of (op.get('FoldersToIgnore') || { children: [] }).children) {
    const folder = await ctx.folder(element);
    ignored.add(folder.wellKnown ? (await ctx.graph.get(folder.path, { $select: 'id' })).id : folder.key);
  }
  const limit = Number(op.value('MaxItemsToReturn') || 0) || Infinity;
  const ascending = /Ascending/.test(op.value('SortOrder') || '');
  return ctx.each(op.get('Conversations').children, async (conversation) => {
    const id = conversation.get('ConversationId').attrs.Id;
    const ids = ['String 0x1042'];
    const params = render.selection({ ...shape, summary: false }, 'messages', { select: ['internetMessageId', 'receivedDateTime', 'parentFolderId'], ids });
    let rows = await ctx.graph.list(`${ctx.base()}/messages`, { ...params, $filter: `conversationId eq ${quote(toGraph(id))}`, $top: 100 },
      { headers: wantsText(shape) ? TEXT : undefined });
    rows = rows.filter((r) => !ignored.has(r.parentFolderId)).sort((a, b) => (ascending ? -newest(a, b) : newest(a, b))).slice(0, limit);
    if (!rows.length) throw new EwsError('ErrorItemNotFound', 'The conversation was not found in the mailbox.');
    const uris = render.chosen(shape, 'messages');
    await pool(rows, async (row) => {
      ctx.learn(row, 'messages');
      if (uris.includes('item:Attachments') && row.hasAttachments) row.attachments = await attachments(ctx, ctx.at(row.id, 'messages'));
    });
    const nodes = rows.map((row) => tag('t:ConversationNode', null, text('t:InternetMessageId', row.internetMessageId)
      + text('t:ParentInternetMessageId', mapi.read(row, ids[0]))
      + tag('t:Items', null, render.render(row, 'messages', shape, { zone: ctx.zone }))));
    return tag('m:Conversation', null, tag('t:ConversationId', { Id: id }) + tag('t:ConversationNodes', null, nodes.join('')));
  });
}

module.exports = {
  findItem, getItem, findFolder, getFolder, findConversation, getConversationItems,
  fetchItem, resolveItem, mimeOf, attachments, allMailFolders, childFolders, learnFolder, calendars,
};
