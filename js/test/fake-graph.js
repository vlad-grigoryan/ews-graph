'use strict';
// Microsoft Graph in memory: enough of Outlook's collections for the tests, with the rules that
// ewsgraph has to live by (checked on a real tenant for the Python package).

const parseKey = (text) => { const m = /^(\w+)\s+0x([0-9a-f]+)$/i.exec(text); return m ? `${m[1]} 0x${parseInt(m[2], 16).toString(16)}`.toLowerCase() : text.toLowerCase(); };

// --- $filter ---------------------------------------------------------------------------------------
function tokens(text) {
  const found = [];
  const pattern = /\s*('(?:[^']|'')*'|\(|\)|,|:|[^\s(),:']+(?::\d\d(?::\d\d(?:\.\d+)?)?Z?)*)/gy;
  let at = 0;
  while (at < text.length) {
    pattern.lastIndex = at;
    const m = pattern.exec(text);
    if (!m) break;
    found.push(m[1]);
    at = pattern.lastIndex;
  }
  if (text.slice(at).trim()) throw new Error(`filter: cannot read "${text.slice(at)}"`);
  return found;
}

const at = (row, path) => path.split('/').reduce((value, name) => (value === undefined || value === null ? undefined : value[name]), row);
const same = (v) => (typeof v === 'string' ? (/^\d{4}-\d\d-\d\dT/.test(v) ? Date.parse(/Z$|[+-]\d\d:\d\d$/.test(v) ? v : `${v}Z`) : v.toLowerCase()) : v);

function filter(text) {
  const list = tokens(text);
  let n = 0;
  const take = (wanted) => { if (wanted && list[n] !== wanted) throw new Error(`filter: expected ${wanted}, got ${list[n]} in ${text}`); return list[n++]; };
  const literal = (token) => {
    if (token[0] === "'") return token.slice(1, -1).replace(/''/g, "'");
    if (token === 'true' || token === 'false') return token === 'true';
    if (token === 'null') return null;
    if (/^\d{4}-/.test(token)) return token;
    if (/^-?\d+$/.test(token)) return Number(token);
    return undefined;
  };
  const value = (token) => { const v = literal(token); return v !== undefined ? () => v : (row, vars) => { const [head, ...rest] = token.split('/'); return vars && head in vars ? (rest.length ? at(vars[head], rest.join('/')) : vars[head]) : at(row, token); }; };
  function primary() {
    if (list[n] === '(') { take('('); const inner = or(); take(')'); return inner; }
    const token = take();
    if (token === 'not') { const inner = primary(); return (row, vars) => !inner(row, vars); }
    if (token === 'contains' || token === 'startswith') {
      take('('); const a = value(take()); take(','); const b = value(take()); take(')');
      return (row, vars) => { const v = a(row, vars); return typeof v === 'string' && v.toLowerCase()[token === 'contains' ? 'includes' : 'startsWith'](b().toLowerCase()); };
    }
    if (/\/any$/i.test(token)) {
      take('('); const name = take(); take(':'); const inner = or(); take(')');
      return (row, vars) => (at(row, token.slice(0, -4)) || []).some((entry) => inner(row, { ...vars, [name]: entry }));
    }
    const left = value(token);
    const operator = take();
    const right = value(take());
    return (row, vars) => {
      let a = same(left(row, vars)); let b = same(right(row, vars));
      if (/\/id$/.test(token) && typeof a === 'string') { a = parseKey(a); b = parseKey(b); }
      if (a === undefined) a = null;
      return { eq: a === b, ne: a !== b, gt: a > b, ge: a >= b, lt: a < b, le: a <= b }[operator];
    };
  }
  function and() { let left = primary(); while (list[n] === 'and') { take(); const a = left; const b = primary(); left = (r, v) => a(r, v) && b(r, v); } return left; }
  function or() { let left = and(); while (list[n] === 'or') { take(); const a = left; const b = and(); left = (r, v) => a(r, v) || b(r, v); } return left; }
  const result = or();
  if (n !== list.length) throw new Error(`filter: "${list[n]}" is left over in ${text}`);
  return result;
}

class Refusal extends Error { constructor(status, code, message) { super(message || code); this.status = status; this.code = code; } }
const refuse = (status, code, message) => { throw new Refusal(status, code, message); };

const FOLDERS = ['inbox', 'drafts', 'sentitems', 'deleteditems', 'outbox', 'junkemail', 'archive', 'searchfolders'];
const NAMES = { inbox: 'Inbox', drafts: 'Drafts', sentitems: 'Sent Items', deleteditems: 'Deleted Items', outbox: 'Outbox', junkemail: 'Junk Email', archive: 'Archive', searchfolders: 'Search Folders' };

class FakeGraph {
  constructor() {
    this.count = 0;
    this.requests = [];
    this.sent = [];
    this.mailed = []; // meeting mail Graph sends by itself
    this.log = []; // changes of messages and contacts, for delta
    this.failures = []; // {match, status, code, times, headers}
    this.messages = new Map();
    this.events = new Map();
    this.contacts = new Map();
    this.attachments = new Map();
    this.uploads = new Map();
    this.now = Date.parse('2026-12-24T08:00:00Z');
    this.folders = new Map();
    this.folders.set('ROOT', { id: 'ROOT', displayName: 'Top of Information Store', parentFolderId: 'TOP' });
    for (const name of FOLDERS) this.addFolder({ displayName: NAMES[name], wellKnown: name });
    this.calendars = [{ id: 'CAL-main_', name: 'Calendar', isDefaultCalendar: true }];
    this.contactFolders = [{ id: 'CON-main_', displayName: 'Contacts', wellKnownName: 'contacts', parentFolderId: 'ROOT' }];
    this.lists = [{ id: 'LI-ST_=', displayName: 'Tasks', wellknownListName: 'defaultList' }];
    this.tasks = new Map();
    this.settings = { automaticRepliesSetting: { status: 'disabled', externalAudience: 'all', internalReplyMessage: '', externalReplyMessage: '', scheduledStartDateTime: { dateTime: '2026-12-24T00:00:00.0000000', timeZone: 'UTC' }, scheduledEndDateTime: { dateTime: '2026-12-25T00:00:00.0000000', timeZone: 'UTC' } } };
    this.users = [];
    this.groups = [];
    this.members = {};
    this.roomLists = [];
    this.rooms = {};
    this.schedules = {};
    this.rules = [];
    this.personal = [];
    this.configurations = new Map();
    this.photos = new Map();
    this.sessions = new Map();
    this.domains = {};
    this.sites = {}; // other hosts: name -> (request) => Response
    this.permissions = [{ id: 'P-org', isRemovable: false, isInsideOrganization: true, role: 'freeBusyRead', allowedRoles: [], emailAddress: { name: 'My Organization' } }];
    this.fetch = this.fetch.bind(this);
  }

  id(prefix) { this.count += 1; return `${prefix}-${String(this.count).padStart(4, '0')}_x=`; }

  key() { this.count += 1; return Buffer.from(`key${this.count}`).toString('base64'); }

  stamp() { this.now += 1000; return new Date(this.now).toISOString().replace('.000Z', 'Z'); }

  addFolder(folder) {
    const id = folder.wellKnown ? `F-${folder.wellKnown}=` : this.id('F');
    const row = { id, parentFolderId: 'ROOT', childFolderCount: 0, ...folder };
    this.folders.set(id, row);
    return row;
  }

  folder(name) {
    if (/^msgfolderroot$/i.test(name)) return this.folders.get('ROOT');
    return this.folders.get(name) || [...this.folders.values()].find((f) => f.wellKnown === name.toLowerCase()) || refuse(404, 'ErrorItemNotFound', 'folder');
  }

  addMessage(message = {}, folder = 'inbox') {
    const received = message.receivedDateTime || this.stamp();
    const row = {
      '@odata.type': '#microsoft.graph.message', id: this.id('M'), changeKey: this.key(), subject: '', body: { contentType: 'html', content: '' }, bodyPreview: '',
      importance: 'normal', categories: [], isRead: false, isDraft: false, hasAttachments: false, toRecipients: [], ccRecipients: [], bccRecipients: [], replyTo: [],
      receivedDateTime: received, sentDateTime: received, createdDateTime: received, lastModifiedDateTime: received, conversationId: 'CONV-1_=', flag: { flagStatus: 'notFlagged' },
      parentFolderId: this.folder(folder).id, isReadReceiptRequested: false, isDeliveryReceiptRequested: false, ...message,
    };
    if (!row.internetMessageId) row.internetMessageId = `<${row.id}@example.com>`;
    this.messages.set(row.id, row);
    this.log.push({ kind: 'messages', folder: row.parentFolderId, id: row.id });
    return row;
  }

  addEvent(event = {}, calendar = 'CAL-main_') {
    const made = this.stamp();
    const row = {
      id: this.id('E'), changeKey: this.key(), subject: '', body: { contentType: 'html', content: '' }, bodyPreview: '', categories: [], importance: 'normal', sensitivity: 'normal',
      showAs: 'busy', isAllDay: false, isCancelled: false, isOrganizer: true, isReminderOn: true, reminderMinutesBeforeStart: 15, hasAttachments: false, attendees: [], type: 'singleInstance',
      responseStatus: { response: 'organizer', time: '0001-01-01T00:00:00Z' }, organizer: { emailAddress: { name: 'Me', address: 'me@example.com' } }, location: { displayName: '' },
      start: { dateTime: '2026-12-24T10:00:00.0000000', timeZone: 'UTC' }, end: { dateTime: '2026-12-24T11:00:00.0000000', timeZone: 'UTC' }, originalStartTimeZone: 'UTC', originalEndTimeZone: 'UTC',
      createdDateTime: made, lastModifiedDateTime: made, iCalUId: `uid-${this.count}`, responseRequested: true, allowNewTimeProposals: true, isDraft: false, calendar, recurrence: null, ...event,
    };
    this.events.set(row.id, row);
    return row;
  }

  addContact(contact = {}) {
    const made = this.stamp();
    const row = { id: this.id('C'), changeKey: this.key(), parentFolderId: 'CON-main_', displayName: '', emailAddresses: [], businessPhones: [], homePhones: [], mobilePhone: null, imAddresses: [], categories: [], createdDateTime: made, lastModifiedDateTime: made, ...contact };
    this.contacts.set(row.id, row);
    this.log.push({ kind: 'contacts', folder: row.parentFolderId, id: row.id });
    return row;
  }

  attach(owner, attachment) {
    const row = { '@odata.type': '#microsoft.graph.fileAttachment', id: this.id('A'), contentType: 'text/plain', isInline: false, contentId: null, lastModifiedDateTime: this.stamp(), ...attachment };
    if (row.contentBytes !== undefined && row.size === undefined) row.size = Buffer.from(row.contentBytes, 'base64').length;
    if (!this.attachments.has(owner.id)) this.attachments.set(owner.id, []);
    this.attachments.get(owner.id).push(row);
    owner.hasAttachments = !row.isInline || owner.hasAttachments;
    owner.changeKey = this.key();
    return row;
  }

  touch(row, changes, kind) {
    Object.assign(row, changes);
    row.changeKey = this.key();
    row.lastModifiedDateTime = this.stamp();
    if (kind) this.log.push({ kind, folder: row.parentFolderId, id: row.id, only: Object.keys(changes) });
    return row;
  }

  remove(kind, row) {
    this[kind].delete(row.id);
    this.log.push({ kind, folder: row.parentFolderId, id: row.id, removed: true });
  }

  move(row, folder) {
    this.remove('messages', row);
    const { id, changeKey, ...rest } = row;
    const moved = this.addMessage(rest, folder);
    moved.parentFolderId = this.folder(folder).id;
    this.log[this.log.length - 1].folder = moved.parentFolderId;
    if (this.attachments.has(id)) this.attachments.set(moved.id, this.attachments.get(id));
    return moved;
  }

  /** The next requests that match fail; with `after`, once their work is done. */
  fail(match, status, code, { times = 1, headers = {}, message, after = false } = {}) { this.failures.push({ match, status, code, times, headers, message, after }); }

  calls(method, match) { return this.requests.filter((r) => r.method === method && match.test(r.path)); }

  // --- the wire -------------------------------------------------------------------------------------
  async fetch(url, options = {}) {
    const parsed = new URL(url);
    const params = Object.fromEntries(parsed.searchParams);
    const path = decodeURIComponent(parsed.pathname.replace(/^\/(v1\.0|beta)/, ''));
    const method = options.method || 'GET';
    const headers = Object.fromEntries(Object.entries(options.headers || {}).map(([k, v]) => [k.toLowerCase(), v]));
    const body = headers['content-type'] === 'application/json' && options.body ? JSON.parse(options.body) : options.body;
    const request = { method, path, params, headers, body, beta: parsed.pathname.startsWith('/beta/'), segments: parsed.pathname.replace(/^\/(v1\.0|beta)/, '').split('/').map(decodeURIComponent) };
    this.requests.push(request);
    const reply = (status, value, more = {}) => new Response(value === undefined || status === 204 ? null : Buffer.isBuffer(value) || typeof value === 'string' ? value : JSON.stringify(value), { status, headers: more });
    const failure = this.failures.find((f) => f.match.test(`${method} ${path}`) && f.times > 0);
    if (failure) {
      failure.times -= 1;
      if (failure.after) {
        failure.after = false;
        this.requests.pop();
        const { times } = failure;
        failure.times = 0;
        await this.fetch(url, options);
        Object.assign(failure, { times, after: true });
      }
      if (failure.status === 0) throw new TypeError('fetch failed');
      return reply(failure.status, { error: { code: failure.code, message: failure.message || failure.code } }, failure.headers);
    }
    if (this.sites[parsed.host]) return this.sites[parsed.host](request);
    if (parsed.host === 'outlook.example.com') return this.importItem(headers, body);
    if (parsed.host === 'upload.example.com') return this.upload(parsed, method, headers, options.body);
    try {
      if (!/^Bearer \S+$/.test(headers.authorization || '')) refuse(401, 'InvalidAuthenticationToken');
      const answer = this.route(request);
      if (answer === undefined) return reply(204);
      if (Buffer.isBuffer(answer)) return reply(200, answer);
      return reply(method === 'POST' ? 201 : 200, answer);
    } catch (error) {
      if (error instanceof Refusal) return reply(error.status, { error: { code: error.code, message: error.message } });
      return reply(400, { error: { code: 'RequestBroker--ParseUri', message: `fake: ${error.message}` } });
    }
  }

  upload(url, method, headers, bytes) {
    const session = this.uploads.get(url.pathname.slice(1));
    if (headers.authorization) return new Response('token leaked', { status: 400 });
    if (!session) return new Response('{}', { status: 404 });
    const had = session.parts.reduce((sum, p) => sum + p.length, 0);
    if (method === 'GET') return new Response(JSON.stringify({ nextExpectedRanges: [`${had}-`] }), { status: 200 });
    if (Number(/^bytes (\d+)-/.exec(headers['content-range'])[1]) !== had) return new Response('{}', { status: 416 });
    session.parts.push(Buffer.from(bytes));
    const whole = Buffer.concat(session.parts);
    if (whole.length < session.size) return new Response('{}', { status: 202 });
    this.uploads.delete(url.pathname.slice(1));
    const row = this.attach(session.owner, { name: session.name, contentType: session.contentType, contentBytes: whole.toString('base64') });
    return new Response(null, { status: 201, headers: { location: `https://outlook.office.com/api/v2.0/Users('x')/Messages('y')/Attachments('${row.id}')` } });
  }

  show(row, params, kind) {
    const shown = { ...row };
    delete shown.calendar;
    delete shown.wellKnown;
    if (kind === 'folders') {
      const inside = [...this.messages.values()].filter((m) => m.parentFolderId === row.id);
      Object.assign(shown, { totalItemCount: inside.length, unreadItemCount: inside.filter((m) => !m.isRead).length, childFolderCount: [...this.folders.values()].filter((f) => f.parentFolderId === row.id).length });
    }
    const wanted = params.$select && params.$select.split(',');
    if (wanted) for (const key of Object.keys(shown)) if (!wanted.includes(key) && key !== 'id' && !key.startsWith('@')) delete shown[key];
    delete shown.singleValueExtendedProperties;
    delete shown.multiValueExtendedProperties;
    if (params.$expand) {
      for (const [, name, inner] of params.$expand.matchAll(/((?:single|multi)ValueExtendedProperties)\(\$filter=((?:[^()'{}]|'(?:[^']|'')*')*)\)/g)) {
        const ids = [...inner.matchAll(/id eq '((?:[^']|'')*)'/g)].map((m) => parseKey(m[1]));
        const values = (row[name] || []).filter((p) => ids.includes(parseKey(p.id)));
        if (values.length) shown[name] = values.map((p) => ({ ...p, id: p.id.replace(/0x0+(?=[0-9a-f])/i, '0x') }));
      }
      if (/eventMessage\/event/.test(params.$expand) && row.eventId) shown.event = this.show(this.events.get(row.eventId) || refuse(404, 'ErrorItemNotFound'), {}, 'events');
    }
    return shown;
  }

  page(rows, request, kind) {
    const { params } = request;
    if (params.$search !== undefined) {
      if (params.$orderby || params.$filter || params.$skip) refuse(400, 'SearchWithOrderBy');
      const words = JSON.parse(params.$search).toLowerCase().split(/\s+/);
      rows = rows.filter((r) => words.every((w) => { const m = /^subject:(.*)$/.exec(w); return m ? r.subject.toLowerCase().includes(m[1].replace(/"/g, '')) : JSON.stringify(r).toLowerCase().includes(w); }));
    }
    if (params.$filter) {
      if (kind === 'events' && /not\(/.test(params.$filter)) refuse(500, 'ErrorInternalServerError');
      // Documented: of a contact's addresses only "address", only with any and eq.
      if (kind === 'contacts' && /emailAddresses/.test(params.$filter.replace(/emailAddresses\/any\(a:a\/address eq '(?:[^']|'')*'\)/g, ''))) refuse(400, 'ErrorInvalidUrlQueryFilter');
      if ((kind === 'messages' || kind === 'contacts') && params.$orderby) {
        const first = params.$orderby.split(',').map((o) => o.split(' ')[0]);
        if (!params.$filter.replace(/^\(+/, '').startsWith(first[0])) refuse(400, 'InefficientFilter', 'The restriction or sort order is too complex for this operation.');
      }
      rows = rows.filter((row) => filter(params.$filter)(row));
    }
    if (params.$orderby) {
      const orders = params.$orderby.split(',').map((o) => o.trim().split(' '));
      rows = [...rows].sort((a, b) => { for (const [path, way] of orders) { const x = same(at(a, path)); const y = same(at(b, path)); if (x !== y) return (x < y ? -1 : 1) * (way === 'desc' ? -1 : 1); } return 0; });
    }
    const start = Number(params.$skip || 0);
    const size = Math.min(Number(params.$top || 10), this.pageLimit || 1000);
    const result = { value: rows.slice(start, start + size).map((row) => this.show(row, params, kind)) };
    if (params.$count === 'true') result['@odata.count'] = rows.length;
    if (start + size < rows.length) {
      const next = new URL(`https://graph.microsoft.com/v1.0${encodeURI(request.path)}`);
      for (const [key, value] of Object.entries({ ...params, $skip: start + size })) next.searchParams.set(key, value);
      result['@odata.nextLink'] = next.toString();
    }
    return result;
  }

  delta(kind, folder, request) {
    const { params, headers } = request;
    const size = Number((/maxpagesize=(\d+)/.exec(headers.prefer || '') || [])[1] || 10);
    if (params.$expand) refuse(400, 'ErrorInvalidUrlQuery');
    const token = params.$token ? JSON.parse(params.$token) : { from: 0, first: true, select: params.$select, filter: params.$filter };
    if (token.from > this.log.length) refuse(410, 'syncStateNotFound');
    const latest = new Map();
    this.log.slice(token.from).forEach((entry, n) => {
      if (entry.kind !== kind || entry.folder !== folder) return;
      const old = latest.get(entry.id);
      latest.delete(entry.id);
      latest.set(entry.id, { ...entry, at: token.from + n, fresh: (old && old.fresh) || !entry.only, only: old && old.only && entry.only ? [...old.only, ...entry.only] : old && !old.only ? undefined : entry.only });
    });
    const entries = [...latest.values()].filter((e) => !(token.first && e.removed));
    const part = entries.slice(0, size);
    const value = [];
    for (const entry of part) {
      const row = this[kind].get(entry.id);
      if (!row || entry.removed || row.parentFolderId !== folder) value.push({ '@removed': { reason: 'deleted' }, id: entry.id });
      else if (token.filter && !filter(token.filter)(row)) continue;
      else if (!token.first && entry.only && entry.only.every((k) => k === 'isRead')) value.push({ '@odata.type': '#microsoft.graph.message', id: row.id, isRead: row.isRead });
      else value.push(this.show(row, { $select: token.select }, kind));
    }
    const done = part.length === entries.length;
    const next = new URL(`https://graph.microsoft.com/v1.0${encodeURI(request.path)}`);
    next.searchParams.set('$token', JSON.stringify({ ...token, from: done ? this.log.length : part[part.length - 1].at + 1, first: token.first && !done }));
    return { value, [done ? '@odata.deltaLink' : '@odata.nextLink']: next.toString() };
  }

  body(row, request) {
    if (!/body-content-type="text"/.test(request.headers.prefer || '') || !row.body) return row;
    return { ...row, body: { contentType: 'text', content: row.body.content.replace(/<br>/g, '\n').replace(/<[^>]+>/g, '') } };
  }

  route(request) {
    const { method, path, params, body } = request;
    const own = /^\/(me|users\/[^/]+)(\/.*)$/.exec(path);
    if (!own) return this.directory(request);
    request.owner = own[1];
    const parts = request.segments.slice(own[1].split('/').length + 1);
    const [head] = parts;
    if (head === 'settings' && parts[1] === 'exchange') return { primaryMailboxId: `MBX:${own[1]}` };
    if (head === 'sendMail') {
      this.sent.push(body);
      if (body.saveToSentItems !== false) this.addMessage(body.message, 'sentitems');
      return undefined;
    }
    if (head === 'mailboxSettings') {
      if (method === 'PATCH') { const { automaticRepliesSetting: oof, ...rest } = body; Object.assign(this.settings, rest); Object.assign(this.settings.automaticRepliesSetting, oof); }
      return this.settings;
    }
    if (head === 'translateExchangeIds') {
      return { value: body.inputIds.map((id) => ({ sourceId: id, targetId: body.targetIdType === 'entryId' ? `${Buffer.from(id).toString('base64url')}${(3 - (Buffer.from(id).length % 3)) % 3}` : Buffer.from(id.slice(0, -1), 'base64url').toString() })) };
    }
    if (head === 'calendar' && parts[1] === 'getSchedule') {
      return { value: body.schedules.map((address) => ({ scheduleId: address, ...(this.schedules[address] || { error: { message: 'Unable to resolve e-mail address to an Active Directory object.', responseCode: '5009' } }) })) };
    }
    if (head === 'mailFolders') return this.mailFolders(request, parts.slice(1));
    if (head === 'messages') return this.collection(request, 'messages', parts.slice(1));
    if (head === 'calendars' || head === 'calendar') return this.calendarRoutes(request, head, parts.slice(1));
    if (head === 'events') return this.collection(request, 'events', parts.slice(1));
    if (head === 'contacts') return this.collection(request, 'contacts', parts.slice(1));
    if (head === 'contactFolders') return this.contactRoutes(request, parts.slice(1));
    if (head === 'distributionLists') return this.distributionLists(request, parts.slice(1));
    if (head === 'todo') return this.todo(request, parts.slice(2));
    return refuse(400, 'UnknownPath', `no route for ${method} ${path} ${JSON.stringify(params)}`);
  }

  mailFolders(request, [name, action, ...rest]) {
    const { method, body, params } = request;
    if (!name) {
      if (method === 'POST') return this.show(this.addFolder({ ...body }), {}, 'folders');
      return this.page([...this.folders.values()].filter((f) => f.parentFolderId === 'ROOT'), request, 'folders');
    }
    if (name === 'delta') return { value: [...this.folders.values()].map((f) => this.show(f, params, 'folders')), '@odata.deltaLink': 'https://graph.microsoft.com/v1.0/x' };
    const folder = this.folder(name);
    if (folder.wellKnown && ((method === 'DELETE' && !action) || action === 'permanentDelete')) refuse(403, 'ErrorDeleteDistinguishedFolder', 'Distinguished folders cannot be deleted.');
    if (!action) {
      if (method === 'PATCH') return Object.assign(folder, body);
      if (method === 'DELETE') { this.folders.delete(folder.id); return undefined; }
      return this.show(folder, params, 'folders');
    }
    if (action === 'childFolders') {
      if (method === 'POST') return this.show(this.addFolder({ ...body, parentFolderId: folder.id }), {}, 'folders');
      return this.page([...this.folders.values()].filter((f) => f.parentFolderId === folder.id), request, 'folders');
    }
    if (action === 'userConfigurations') {
      if (!request.beta) refuse(400, 'BadRequest', 'only in beta');
      if (!this.configurations.has(folder.id)) this.configurations.set(folder.id, []);
      return this.list(this.configurations.get(folder.id), request, rest[0], (row) => row);
    }
    if (action === 'messageRules') return this.list(this.rules, request, rest[0], (row) => ({ id: `AQAA/${this.rules.length}+=`, hasError: false, isReadOnly: false, ...row }));
    if (action === 'move') { folder.parentFolderId = this.folder(body.destinationId).id; return this.show(folder, {}, 'folders'); }
    if (action === 'copy') return this.show(this.addFolder({ displayName: folder.displayName, parentFolderId: this.folder(body.destinationId).id }), {}, 'folders');
    if (action === 'permanentDelete') { this.folders.delete(folder.id); return undefined; }
    if (rest[0] === 'delta') return this.delta('messages', folder.id, request);
    if (method === 'POST') return this.create('messages', request, folder.id);
    return this.page([...this.messages.values()].filter((m) => m.parentFolderId === folder.id).reverse().map((m) => this.body(m, request)), request, 'messages');
  }

  create(kind, request, folder) {
    const { body, headers } = request;
    if (kind === 'messages') {
      const { attachments = [], ...rest } = headers['content-type'] === 'text/plain' ? { mime: body, subject: (/^Subject: (.*)$/m.exec(Buffer.from(body, 'base64').toString()) || [])[1] } : body;
      const row = this.addMessage({ isDraft: true, ...rest }, folder || 'drafts');
      attachments.forEach((a) => this.attach(row, a));
      return this.show(row, {}, kind);
    }
    if (kind === 'events') {
      const { attachments, transactionId, ...rest } = body; // attachments are dropped, as Graph does
      if (rest.iCalUId) refuse(400, 'ErrorInvalidRequest');
      const zoned = { originalStartTimeZone: rest.start.timeZone, originalEndTimeZone: rest.end.timeZone };
      if (rest.attendees && rest.attendees.length) this.mailed.push('invitation');
      return this.show(this.addEvent({ ...rest, ...zoned, transactionId, type: rest.recurrence ? 'seriesMaster' : 'singleInstance' }, folder), {}, kind);
    }
    return this.show(this.addContact({ ...body, parentFolderId: folder || 'CON-main_' }), {}, kind);
  }

  collection(request, kind, [id, action, ...rest], scope) {
    const { method, body, params, headers } = request;
    const rows = this[kind];
    if (!id) {
      if (method === 'POST') return this.create(kind, request, scope);
      return this.page([...rows.values()].filter((r) => !scope || r.calendar === scope || r.parentFolderId === scope).map((r) => this.body(r, request)), request, kind);
    }
    if (/[/+]/.test(id)) refuse(400, 'ErrorInvalidIdMalformed', 'Id is malformed.');
    const row = rows.get(id) || refuse(404, 'ErrorItemNotFound', 'The specified object was not found in the store.');
    if (action === 'attachments') return this.attachmentRoutes(request, row, rest);
    if (action === 'photo') {
      if (kind !== 'contacts' || method === 'DELETE') refuse(405, 'ErrorInvalidRequest');
      if (method === 'GET') return this.photos.get(row.id) || refuse(404, 'ErrorItemNotFound');
      if (headers['content-type'] !== 'image/jpeg') refuse(400, 'ErrorInvalidRequest');
      this.photos.set(row.id, Buffer.from(body));
      const has = 'Boolean {00062004-0000-0000-c000-000000000046} Id 0x8015';
      row.singleValueExtendedProperties = [...(row.singleValueExtendedProperties || []).filter((p) => p.id !== has), { id: has, value: 'true' }];
      return undefined;
    }
    if (action === 'calendar') return this.calendars.find((c) => c.id === row.calendar);
    if (action === '$value') return kind === 'messages' ? Buffer.from(`Subject: ${row.subject}\r\n\r\nbody`) : refuse(405, 'ErrorInvalidRequest');
    if (action === 'permanentDelete') { if (kind === 'events' && row.attendees.length && row.isOrganizer) this.mailed.push('cancellation'); this.remove(kind, row); return undefined; }
    if (action === 'move') { if (kind !== 'messages') refuse(400, 'BadRequest'); return this.show(this.move(row, body.destinationId), {}, kind); }
    if (action === 'copy') { const { id: old, ...copy } = row; return this.show(this.addMessage({ ...copy, parentFolderId: this.folder(body.destinationId).id }, body.destinationId), {}, kind); }
    if (action === 'reportMessage') {
      this.reported = { ...body, id: row.id };
      return this.show(body.IsMessageMoveRequested ? this.move(row, body.ReportAction === 'junk' ? 'junkemail' : 'inbox') : row, {}, kind);
    }
    if (action === 'send') {
      this.sent.push({ message: { ...row, attachments: this.attachments.get(row.id) || [] }, saveToSentItems: true, draft: true });
      this.move(row, 'sentitems').isDraft = false;
      return undefined;
    }
    if (/^create(Reply|ReplyAll|Forward)$/.test(action || '')) {
      const forward = action === 'createForward';
      const to = forward ? [] : [row.from || { emailAddress: { address: 'from@example.com' } }];
      const draft = this.addMessage({
        isDraft: true, subject: `${forward ? 'FW' : 'RE'}: ${row.subject}`, toRecipients: to, ccRecipients: action === 'createReplyAll' ? row.ccRecipients : [], conversationId: row.conversationId,
        body: { contentType: 'html', content: `<html><head></head><body><hr>${row.body.content}</body></html>` },
      }, 'drafts');
      return this.show(draft, {}, kind);
    }
    if (/^(accept|tentativelyAccept|decline|cancel)$/.test(action || '')) {
      if (body.comment && body.sendResponse === false) refuse(400, 'ErrorInvalidRequest');
      this.mailed.push({ action, ...body });
      if (action === 'cancel' || action === 'decline') this.events.delete(row.id);
      else row.responseStatus = { response: action === 'accept' ? 'accepted' : 'tentativelyAccepted', time: this.stamp() };
      return undefined;
    }
    if (action === 'forward') { this.mailed.push({ action, ...body }); return undefined; }
    if (action === 'instances') return this.page([...this.events.values()].filter((e) => e.seriesMasterId === row.id && Date.parse(`${e.start.dateTime.slice(0, 19)}Z`) < Date.parse(params.endDateTime) && Date.parse(`${e.end.dateTime.slice(0, 19)}Z`) > Date.parse(params.startDateTime)), request, 'events');
    if (action) refuse(400, 'UnknownPath', `no action ${action}`);
    if (method === 'DELETE') {
      if (kind === 'events' && row.attendees.length && row.isOrganizer) this.mailed.push('cancellation');
      this.remove(kind, row);
      return undefined;
    }
    if (method === 'PATCH') {
      const { singleValueExtendedProperties: single, multiValueExtendedProperties: multi, ...others } = body;
      if (multi) row.multiValueExtendedProperties = [...(row.multiValueExtendedProperties || []).filter((p) => !multi.some((q) => q.id === p.id)), ...multi];
      if (kind === 'events' && row.isOrganizer && (row.attendees.length || (others.attendees || []).length) && Object.keys(others).some((k) => !['categories', 'isReminderOn', 'reminderMinutesBeforeStart', 'showAs'].includes(k))) this.mailed.push('update');
      if (single) {
        const ids = single.map((p) => parseKey(p.id));
        row.singleValueExtendedProperties = [...(row.singleValueExtendedProperties || []).filter((p) => !ids.includes(parseKey(p.id))), ...single.filter((p) => p.value !== null)];
      }
      return this.show(this.touch(row, others, kind === 'events' ? null : kind), {}, kind);
    }
    return this.show(this.body(row, request), params, kind);
  }

  /** A plain collection: `make` completes a new row. */
  list(rows, { method, body }, id, make) {
    if (!id) {
      if (method !== 'POST') return { value: rows };
      const row = make(body);
      rows.push(row);
      return row;
    }
    const row = rows.find((r) => r.id === id) || refuse(404, 'ErrorItemNotFound');
    if (method === 'DELETE') { rows.splice(rows.indexOf(row), 1); return undefined; }
    return method === 'PATCH' ? Object.assign(row, body) : row;
  }

  attachmentRoutes(request, owner, [id, value]) {
    const { method, body, params } = request;
    const list = this.attachments.get(owner.id) || [];
    if (id === 'createUploadSession') {
      const key = `s${this.uploads.size}`;
      this.uploads.set(key, { owner, parts: [], ...body.AttachmentItem });
      return { uploadUrl: `https://upload.example.com/${key}` };
    }
    if (!id) {
      if (method === 'POST') return this.attach(owner, body);
      return { value: list.map((a) => { const shown = { ...a }; if (params.$select) { delete shown.contentBytes; delete shown.item; } return shown; }) };
    }
    const row = list.find((a) => a.id === id) || refuse(404, 'ErrorItemNotFound');
    if (method === 'DELETE') { list.splice(list.indexOf(row), 1); owner.hasAttachments = list.length > 0; owner.changeKey = this.key(); return undefined; }
    if (value === '$value') return Buffer.from(row.contentBytes || 'MIME of the item');
    const { item, ...rest } = row;
    return params.$expand ? row : rest;
  }

  calendarRoutes(request, head, parts) {
    const { method, body, params } = request;
    if (head === 'calendar') parts = ['CAL-main_', ...parts];
    const [id, action, ...rest] = parts;
    if (!id) {
      if (method === 'POST') { const made = { id: this.id('CAL'), name: body.name, isDefaultCalendar: false }; this.calendars.push(made); return made; }
      return { value: this.calendars };
    }
    const calendar = this.calendars.find((c) => c.id === id) || refuse(404, 'ErrorItemNotFound', 'calendar');
    if (!action) {
      if (method === 'PATCH') return Object.assign(calendar, body);
      if (method === 'DELETE') { this.calendars.splice(this.calendars.indexOf(calendar), 1); return undefined; }
      return calendar;
    }
    if (action === 'permanentDelete') { this.calendars.splice(this.calendars.indexOf(calendar), 1); return undefined; }
    if (action === 'calendarPermissions') {
      calendar.permissions = calendar.permissions || (calendar.isDefaultCalendar ? this.permissions : []);
      return this.list(calendar.permissions, request, rest[0], (row) => ({ id: this.id('P'), isRemovable: true, ...row }));
    }
    if (action === 'calendarView') {
      const rows = [...this.events.values()].filter((e) => e.calendar === id && e.type !== 'seriesMaster' && Date.parse(`${e.start.dateTime.slice(0, 19)}Z`) < Date.parse(params.endDateTime) && Date.parse(`${e.end.dateTime.slice(0, 19)}Z`) > Date.parse(params.startDateTime));
      return this.page(rows, request, 'events');
    }
    if (rest.length || method === 'POST') return this.collection(request, 'events', rest, id);
    return this.page([...this.events.values()].filter((e) => e.calendar === id && !e.seriesMasterId), request, 'events');
  }

  contactRoutes(request, [name, action, ...rest]) {
    const { method, body } = request;
    if (!name) {
      if (method === 'POST') { const made = { id: this.id('CF'), displayName: body.displayName, parentFolderId: 'CON-main_' }; this.contactFolders.push(made); return made; }
      return { value: this.contactFolders.filter((f) => !f.wellKnownName) };
    }
    const folder = this.contactFolders.find((f) => f.id === name || f.wellKnownName === name) || refuse(404, 'ErrorItemNotFound', 'contact folder');
    if (!action) return folder;
    if (action === 'childFolders') return { value: [] };
    if (rest[0] === 'delta') return this.delta('contacts', folder.id, request);
    return this.collection(request, 'contacts', rest, folder.id);
  }

  distributionLists(request, [id, action]) {
    const { method, body, params } = request;
    if (/[/+]/.test(id || '')) refuse(400, 'ErrorInvalidIdMalformed', 'Id is malformed.');
    const shown = (row) => { const out = this.show(row, params, 'groups'); if (!/members/.test(params.$expand || '')) delete out.members; return out; };
    if (action) {
      const row = this.personal.find((g) => g.id === id) || refuse(404, 'ErrorItemNotFound');
      for (const member of body.members) {
        if (!member.type || !(member.key || member.memberId)) refuse(400, 'ErrorInvalidArgument', 'member');
        const same = (m) => m.type === member.type && (member.key ? m.id === member.key : m.memberId === member.memberId);
        if (action === 'deleteMembers') { if (!row.members.some(same)) refuse(400, 'ErrorInvalidArgument', 'no such member'); row.members = row.members.filter((m) => !same(m)); }
        else row.members = [...row.members.filter((m) => !same(m)), { id: member.key || `key-${member.memberId}`, displayName: member.displayName, type: member.type, ...(member.type === 'oneOff' ? {} : { memberId: member.memberId || `gen-${member.key}` }) }];
      }
      return shown(this.touch(row, {}));
    }
    if (method === 'PATCH' && Object.keys(body).some((k) => !['displayName', 'singleValueExtendedProperties'].includes(k))) refuse(400, 'ErrorInvalidRequest');
    const answer = this.list(this.personal, request, id, (row) => ({ id: this.id('G'), changeKey: this.key(), personId: `person-${this.count}`, categories: [], members: [], createdDateTime: this.stamp(), lastModifiedDateTime: this.stamp(), ...row }));
    if (!answer) return answer;
    return answer.value ? { value: answer.value.map(shown) } : shown(answer);
  }

  // Folders have other ids here than calendars have elsewhere, but for mail and contact folders.
  admin({ method, body }, [, what, id, below]) {
    if (what === 'exportItems') {
      return { value: body.itemIds.map((itemId) => {
        const kind = ['events', 'contacts', 'messages'].find((k) => this[k].has(itemId));
        return kind ? { itemId, changeKey: 'x', data: Buffer.from(JSON.stringify({ kind, row: this[kind].get(itemId) })).toString('base64') } : { itemId, error: { code: 'ErrorItemNotFound', message: 'not found' } };
      }) };
    }
    if (what === 'createImportSession') return { importUrl: 'https://outlook.example.com/importItem?authtoken=secret' };
    const folders = [...this.calendars.map((c) => ({ id: `X${c.id}`, displayName: c.name, type: 'IPF.Appointment', wellKnownName: c.isDefaultCalendar ? 'calendar' : null })),
      ...this.contactFolders.map((c) => ({ id: c.id, displayName: c.displayName, type: 'IPF.Contact', wellKnownName: c.wellKnownName || null })),
      ...[...this.folders.values()].map((f) => ({ id: f.id, displayName: f.displayName, type: 'IPF.Note', wellKnownName: f.wellKnown || null }))];
    if (method !== 'GET' || what !== 'folders') refuse(405, 'ErrorInvalidRequest');
    const inside = (f) => f.type === 'IPF.Appointment' && !f.wellKnownName;
    if (below) return { value: folders.filter(inside) };
    if (id) return folders.find((f) => f.id === id) || refuse(404, 'ErrorItemNotFound');
    return { value: folders.filter((f) => !inside(f)) };
  }

  importItem(headers, { FolderId: folder, Mode: mode, Data: data }) {
    if (headers.authorization || mode !== 'create') return new Response('no', { status: 400 });
    const { kind, row } = JSON.parse(Buffer.from(data, 'base64').toString());
    const { id, changeKey, ...rest } = row;
    const made = kind === 'events' ? this.addEvent(rest, folder.slice(1)) : kind === 'contacts' ? this.addContact({ ...rest, parentFolderId: folder }) : this.addMessage({ ...rest, parentFolderId: folder });
    if (kind === 'events') made.calendar = folder.slice(1);
    return new Response(JSON.stringify({ itemId: made.id, changeKey: made.changeKey }));
  }

  taskFiles(request, row, [id, value]) {
    const { method, body } = request;
    row.files = row.files || [];
    const add = (file) => { const made = { '@odata.type': '#microsoft.graph.taskFileAttachment', id: this.id('TF'), ...file }; row.files.push(made); row.hasAttachments = true; return made; };
    if (id === 'createUploadSession') {
      const key = `ts${this.sessions.size}`;
      this.sessions.set(key, { add, ...body.attachmentInfo, parts: [] });
      return { uploadUrl: `https://graph.microsoft.com/v1.0/todo-session/${key}` };
    }
    if (!id) {
      if (method === 'POST') return add(body);
      return { value: row.files.map(({ contentBytes, ...rest }) => rest) };
    }
    const file = row.files.find((f) => f.id === id) || refuse(404, 'ErrorItemNotFound');
    if (method === 'DELETE') { row.files.splice(row.files.indexOf(file), 1); row.hasAttachments = row.files.length > 0; return undefined; }
    return value === '$value' ? Buffer.from(file.contentBytes, 'base64') : file;
  }

  todoSession({ body, headers }, [key]) {
    const session = this.sessions.get(key);
    const [, start, end, total] = /^bytes (\d+)-(\d+)\/(\d+)$/.exec(headers['content-range']);
    if (Number(start) !== session.parts.reduce((n, p) => n + p.length, 0) || end - start + 1 > 4 * 1024 * 1024) refuse(400, 'invalidRange');
    session.parts.push(Buffer.from(body));
    if (Number(end) + 1 === Number(total)) session.add({ name: session.name, size: session.size, contentBytes: Buffer.concat(session.parts).toString('base64') });
    return undefined;
  }

  todo(request, [list, tasks, id, action, ...rest]) {
    const { method, body, params } = request;
    if (params.$select || /multiValue/.test(params.$expand || '')) refuse(400, 'invalidRequest');
    if (body && (body.singleValueExtendedProperties || body.multiValueExtendedProperties)) refuse(500, 'generalException');
    if (!list) return { value: this.lists };
    if (!this.lists.some((l) => l.id === list)) refuse(404, 'ErrorItemNotFound', 'no such list');
    if (!tasks) return this.lists.find((l) => l.id === list) || refuse(404, 'ErrorItemNotFound');
    if (!id) {
      if (method === 'POST') { const row = { id: this.id('T'), '@odata.etag': this.key(), status: 'notStarted', importance: 'normal', categories: [], createdDateTime: this.stamp(), lastModifiedDateTime: this.stamp(), ...body }; this.tasks.set(row.id, row); return row; }
      return { value: [...this.tasks.values()].map((t) => this.show(t, params, 'tasks')) };
    }
    const row = this.tasks.get(id) || refuse(404, 'ErrorItemNotFound');
    if (action === 'attachments') return this.taskFiles(request, row, rest);
    if (action === 'checklistItems' || action === 'linkedResources') { row[action] = row[action] || []; return this.list(row[action], request, rest[0], (x) => ({ id: this.id('S'), ...x })); }
    if ((body || {}).recurrence && !(body.dueDateTime || row.dueDateTime)) refuse(400, 'invalidRequest', 'a repeating task needs a due date');
    if (method === 'DELETE') { this.tasks.delete(id); return undefined; }
    if (method === 'PATCH') Object.assign(row, body, { lastModifiedDateTime: this.stamp() });
    return this.show(row, params, 'tasks');
  }

  directory(request) {
    const { path, params } = request;
    let m;
    if (request.segments[1] === 'admin') return this.admin(request, request.segments.slice(4));
    if (request.segments[1] === 'todo-session') return this.todoSession(request, request.segments.slice(2));
    if (path === '/users') return this.page(this.users, { ...request, params: { ...params, $filter: params.$filter } }, 'users');
    if (path === '/groups') return this.page(this.groups, request, 'groups');
    if ((m = /^\/groups\/([^/]+)\/members$/.exec(path))) return { value: this.members[m[1]] || [] };
    if (path === '/places/microsoft.graph.roomlist') return { value: this.roomLists };
    if ((m = /^\/places\/([^/]+)\/microsoft\.graph\.roomlist\/rooms$/.exec(path))) return this.rooms[m[1]] ? { value: this.rooms[m[1]] } : refuse(404, 'ErrorItemNotFound');
    if ((m = /^\/domains\/([^/]+)$/.exec(path))) return this.domains[m[1]] || refuse(404, 'Request_ResourceNotFound', 'domain');
    if (path === '/me') return this.users[0];
    if ((m = /^\/users\/([^/]+)$/.exec(path))) return this.users.find((u) => u.mail === m[1]) || refuse(404, 'Request_ResourceNotFound', 'user');
    return refuse(400, 'UnknownPath', `no route for ${path}`);
  }
}

module.exports = { FakeGraph, filter };
