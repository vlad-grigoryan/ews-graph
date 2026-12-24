'use strict';
// EWS restrictions and sort orders as OData. What Graph cannot decide, or decides differently (letter
// case, recipients...), is checked here on the rows Graph returns: Graph then gets a wider filter.
const { EwsError } = require('./errors');
const { FIELDS, PHONES, PLACES, PLACE_PARTS } = require('./render');
const mapi = require('./mapi');
const { parseDate, iso } = require('./time');
const { toICalUId } = require('./uid');
const { toGraph } = require('./ids');
const { toText } = require('./write');
const lib = require('ews-javascript-api');

const quote = (value) => `'${String(value).replace(/'/g, "''")}'`;

// path in $filter and $orderby; kind of value; sort: Graph sorts on it
const COMMON = {
  'item:Subject': { path: 'subject', kind: 'string', sort: true },
  'item:Body': { path: 'body/content', kind: 'body' },
  'item:TextBody': { path: 'body/content', kind: 'body' },
  'item:Categories': { path: 'categories', kind: 'list' },
  'item:Importance': { path: 'importance', kind: 'enum', sort: true },
  'item:DateTimeCreated': { path: 'createdDateTime', kind: 'date', sort: true },
  'item:LastModifiedTime': { path: 'lastModifiedDateTime', kind: 'date', sort: true },
  'item:HasAttachments': { path: 'hasAttachments', kind: 'boolean', sort: true },
};
const PATHS = {
  messages: {
    ...COMMON,
    'item:DateTimeReceived': { path: 'receivedDateTime', kind: 'date', sort: true },
    'item:DateTimeSent': { path: 'sentDateTime', kind: 'date', sort: true },
    'item:ConversationId': { path: 'conversationId', kind: 'id' },
    'message:From': { path: 'from/emailAddress/address', kind: 'address' },
    'message:Sender': { path: 'sender/emailAddress/address', kind: 'address' },
    'message:IsRead': { path: 'isRead', kind: 'boolean', sort: true },
    'message:InternetMessageId': { path: 'internetMessageId', kind: 'string' },
  },
  events: {
    ...COMMON,
    'calendar:Start': { path: 'start/dateTime', kind: 'time', sort: true },
    'calendar:End': { path: 'end/dateTime', kind: 'time', sort: true },
    'calendar:UID': { path: 'iCalUId', kind: 'uid' },
  },
  contacts: {
    ...Object.fromEntries(['DisplayName', 'GivenName', 'Surname', 'CompanyName', 'FileAs'].map((n) => [`contacts:${n}`, { path: n[0].toLowerCase() + n.slice(1), kind: 'string', sort: true }])),
    ...Object.fromEntries(['MiddleName', 'Department', 'JobTitle'].map((n) => [`contacts:${n}`, { path: n[0].toLowerCase() + n.slice(1), kind: 'string' }])),
    'item:Subject': { path: 'displayName', kind: 'string', sort: true },
    'item:DateTimeCreated': COMMON['item:DateTimeCreated'],
    'item:LastModifiedTime': COMMON['item:LastModifiedTime'],
    'item:Categories': COMMON['item:Categories'],
    'contacts:EmailAddress': { kind: 'email' },
    'contacts:EmailAddresses': { kind: 'email' },
  },
  tasks: {},
};
delete PATHS.events['item:Body'];
delete PATHS.events['item:TextBody'];

// Of a contact's addresses Graph compares only the whole address, and does not say which of the three it is.
const hasEmail = (address) => `emailAddresses/any(a:a/address eq ${quote(address)})`;

const SLOTS = {
  EmailAddress1: ['emailAddresses', 0, 'address'], EmailAddress2: ['emailAddresses', 1, 'address'], EmailAddress3: ['emailAddresses', 2, 'address'],
  ImAddress1: ['imAddresses', 0], ImAddress2: ['imAddresses', 1], ImAddress3: ['imAddresses', 2],
  BusinessPhone: ['businessPhones', 0], BusinessPhone2: ['businessPhones', 1], HomePhone: ['homePhones', 0], HomePhone2: ['homePhones', 1], MobilePhone: ['mobilePhone'],
};

/** One address, phone or line of a postal address of a contact, as EWS names it: EmailAddress1, HomePhone2... */
function indexed(uri, index) {
  const [, list, part] = /^contacts:(EmailAddress|ImAddress|PhoneNumber|PhysicalAddress)(?::(\w+))?$/.exec(uri) || [];
  if (list === 'PhoneNumber' && PHONES[index]) return { id: PHONES[index], type: 'String' };
  const steps = list === 'PhysicalAddress' ? PLACES[index] && PLACE_PARTS[part] && [PLACES[index], PLACE_PARTS[part]] : list && SLOTS[index];
  if (!steps) return null;
  const value = (row) => steps.reduce((v, step) => (v === undefined || v === null ? undefined : v[step]), row);
  return { uri, field: { select: [steps[0]], ids: [], value } };
}

const OPERATORS = {
  IsEqualTo: 'eq', IsNotEqualTo: 'ne', IsGreaterThan: 'gt', IsGreaterThanOrEqualTo: 'ge', IsLessThan: 'lt', IsLessThanOrEqualTo: 'le',
};
const ALL = { all: true }; // Graph is asked for every row

// The library writes an enum in a filter as its number.
const ENUMS = {
  'item:Importance': lib.Importance, 'item:Sensitivity': lib.Sensitivity, 'task:Status': lib.TaskStatus, 'calendar:LegacyFreeBusyStatus': lib.LegacyFreeBusyStatus,
  'calendar:CalendarItemType': lib.AppointmentType, 'calendar:MyResponseType': lib.MeetingResponseType, 'item:Flag': lib.ItemFlagStatus,
};
const IMPORTANCE = ['low', 'normal', 'high']; // in this order, not by the alphabet

const DATES = new Set(['item:DateTimeCreated', 'item:LastModifiedTime', 'item:DateTimeReceived', 'item:DateTimeSent', 'item:ReminderDueBy',
  'calendar:Start', 'calendar:End', 'calendar:OriginalStart', 'calendar:AppointmentReplyTime', 'contacts:Birthday', 'task:DueDate', 'task:StartDate', 'task:CompleteDate',
  'item:RetentionDate', 'postitem:PostedTime', 'contacts:WeddingAnniversary', 'task:AssignedTime', 'calendar:DateTimeStamp']);

class Filter {
  /** `kind` is messages, events, contacts or tasks; `zone` the program's time zone. */
  constructor(kind, zone) {
    this.kind = kind;
    this.zone = zone;
    this.paths = PATHS[kind];
    this.select = new Set(); // what the checks here read
    this.ids = new Set();
  }

  /** The field an element names: {uri} or {attrs, id} for an extended property. */
  target(element) {
    const uri = element.children.find((c) => /^(FieldURI|ExtendedFieldURI|IndexedFieldURI)$/.test(c.name));
    if (!uri) throw new EwsError('ErrorInvalidRestriction', 'The search filter names no field.');
    if (uri.name === 'ExtendedFieldURI') return { id: mapi.graphId(uri.attrs), type: uri.attrs.PropertyType };
    const one = uri.name === 'IndexedFieldURI' && this.kind === 'contacts' && indexed(uri.attrs.FieldURI, uri.attrs.FieldIndex);
    return one || this.known(uri.attrs.FieldURI);
  }

  known(uri) {
    const field = FIELDS[this.kind][uri];
    if (!field && uri !== 'item:TextBody') {
      throw new EwsError('ErrorUnsupportedPathForQuery', `Microsoft Graph does not have ${uri} for ${this.kind}, so it cannot be searched or sorted on.`);
    }
    return { uri, field: field || FIELDS[this.kind]['item:Body'] };
  }

  /** A row's value for a target. */
  value(row, target) {
    if (target.id) {
      const found = mapi.read(row, target.id);
      return target.type === 'SystemTime' && found ? Date.parse(found) : found;
    }
    const value = target.field.value(row, { zone: this.zone });
    if (target.uri === 'item:Importance') return IMPORTANCE.indexOf(String(value).toLowerCase());
    if (/^item:(Text)?Body$/.test(target.uri) && value) return [value, toText(value)]; // Graph searches the words, not the tags
    return typeof value === 'string' && DATES.has(target.uri) ? Date.parse(value) : value;
  }

  /** Remembers what the check of a target needs in $select and $expand. */
  needs(target) {
    if (target.id) this.ids.add(target.id);
    else {
      target.field.select.forEach((p) => this.select.add(p));
      target.field.ids.forEach((id) => this.ids.add(id));
    }
  }

  /** {odata, exact, test, check}: Graph's condition (string or ALL), whether it alone decides, the whole
   * test, and the check of what Graph did not decide. */
  read(node) {
    if (node.name === 'And' || node.name === 'Or') {
      const parts = node.children.map((child) => this.read(child));
      const all = node.name === 'And';
      const asked = parts.map((p) => p.odata).filter((o) => o !== ALL);
      let odata = ALL;
      if (all ? asked.length : asked.length === parts.length) odata = asked.length === 1 ? asked[0] : `(${asked.join(all ? ' and ' : ' or ')})`;
      return {
        odata, parts: all ? parts : null,
        exact: parts.every((p) => p.exact),
        test: all ? (row) => parts.every((p) => p.test(row)) : (row) => parts.some((p) => p.test(row)),
        check: all ? (row) => parts.every((p) => p.exact || (p.check || p.test)(row)) : undefined,
      };
    }
    if (node.name === 'Not') {
      const inner = this.read(node.children[0]);
      const test = (row) => !inner.test(row);
      // Only an exact condition can be turned round; /events has no not().
      if (inner.exact && inner.odata !== ALL && this.kind !== 'events') return { odata: `not(${inner.odata})`, exact: true, test };
      this.need(node.children[0]);
      return { odata: ALL, exact: false, test };
    }
    const target = this.target(node);
    this.needs(target);
    if (node.name === 'Contains') return this.contains(node, target);
    if (node.name === 'Exists') {
      return { odata: ALL, exact: false, test: (row) => { const v = this.value(row, target); return v !== undefined && v !== null && v !== '' && !(Array.isArray(v) && !v.length); } };
    }
    if (node.name === 'Excludes') {
      const mask = Number(node.get('Bitmask').attrs.Value);
      return { odata: ALL, exact: false, test: (row) => (Number(this.value(row, target) || 0) & mask) === 0 };
    }
    if (OPERATORS[node.name]) return this.compare(node, target, OPERATORS[node.name]);
    throw new EwsError('ErrorUnsupportedQueryFilter', `The search filter ${node.name} is not supported.`);
  }

  need(node) { if (!node.children.length || node.get('FieldURI') || node.get('ExtendedFieldURI') || node.get('IndexedFieldURI')) this.needs(this.target(node)); else node.children.forEach((c) => this.need(c)); }

  compare(node, target, operator) {
    const other = node.get('FieldURIOrConstant');
    const constant = other && other.get('Constant');
    if (!constant) {
      const second = this.target(other);
      this.needs(second);
      return { odata: ALL, exact: false, test: (row) => compare(this.value(row, target), this.value(row, second), operator) };
    }
    let raw = constant.attrs.Value || '';
    const path = !target.id && this.paths[target.uri];
    if (ENUMS[target.uri] && /^\d+$/.test(raw)) raw = ENUMS[target.uri][raw] || raw;
    const wanted = this.constant(raw, target, path);
    const test = (row) => compare(this.value(row, target), wanted, operator);
    if (target.id) {
      if (target.type !== 'String' || !/^eq$/.test(operator)) return { odata: ALL, exact: false, test };
      return { odata: extended(target.id, `ep/value eq ${quote(raw)}`), exact: true, test };
    }
    if (!path) return { odata: ALL, exact: false, test };
    if (path.kind === 'list') {
      if (operator !== 'eq') return { odata: ALL, exact: false, test };
      return { odata: `${path.path}/any(c:c eq ${quote(raw)})`, exact: true, test };
    }
    if (path.kind === 'body') return { odata: ALL, exact: false, test };
    if (path.kind === 'email') return { odata: operator === 'eq' && raw ? hasEmail(raw) : ALL, exact: false, test };
    if (path.kind === 'enum' && !/^(eq|ne)$/.test(operator)) {
      const fit = IMPORTANCE.filter((level, n) => compare(n, wanted, operator)).map((level) => `${path.path} eq '${level}'`);
      return fit.length ? { odata: fit.length > 1 ? `(${fit.join(' or ')})` : fit[0], exact: true, test } : { odata: ALL, exact: false, test };
    }
    if (path.kind === 'uid') {
      if (operator !== 'eq') return { odata: ALL, exact: false, test };
      const forms = [...new Set([toICalUId(raw), raw])].map((id) => `${path.path} eq ${quote(id)}`);
      return { odata: forms.length > 1 ? `(${forms.join(' or ')})` : forms[0], exact: true, test };
    }
    const literal = {
      string: () => quote(raw), address: () => quote(raw), id: () => quote(toGraph(raw)), enum: () => quote(raw.toLowerCase()),
      boolean: () => String(wanted), date: () => iso(wanted), time: () => quote(iso(wanted).replace(/Z$/, '')),
    }[path.kind]();
    // An all-day event's start is a day, kept by Graph at UTC midnight: ask a day wider, check here.
    if (path.kind === 'time') {
      if (operator === 'ne') return { odata: ALL, exact: false, test };
      const around = (ms) => quote(iso(wanted + ms).replace(/Z$/, ''));
      const odata = operator === 'eq' ? `(${path.path} ge ${around(-86400000)} and ${path.path} le ${around(86400000)})`
        : `${path.path} ${operator} ${around(operator[0] === 'g' ? -86400000 : 86400000)}`;
      return { odata, exact: false, test, path: path.path };
    }
    return { odata: `${path.path} ${operator} ${literal}`, exact: true, test, path: path.path };
  }

  constant(raw, target, path) {
    if (target.id) {
      if (/^(Integer|Long|Short|Double|Float|Currency|ApplicationTime)$/.test(target.type)) return Number(raw);
      if (target.type === 'Boolean') return raw;
      if (target.type === 'SystemTime') return parseDate(raw, this.zone);
      return raw;
    }
    if (DATES.has(target.uri)) {
      const instant = parseDate(raw, this.zone);
      if (Number.isNaN(instant)) throw new EwsError('ErrorInvalidRestriction', `"${raw}" is not a date.`);
      return instant;
    }
    if (target.uri === 'item:Importance') return IMPORTANCE.indexOf(raw.toLowerCase());
    if (/^(true|false)$/i.test(raw) && (!path || path.kind === 'boolean')) return raw.toLowerCase() === 'true';
    return raw;
  }

  contains(node, target) {
    const needle = node.get('Constant').attrs.Value || '';
    const mode = node.attrs.ContainmentMode || 'Substring';
    const loose = /IgnoreCase|Loose/.test(node.attrs.ContainmentComparison || 'IgnoreCase');
    const path = !target.id && this.paths[target.uri];
    const test = (row) => {
      const value = this.value(row, target);
      const list = Array.isArray(value) ? value : [value];
      return list.some((v) => v !== undefined && v !== null && holds(String(v), needle, mode, loose));
    };
    const literal = quote(needle);
    const whole = { FullString: (p) => `${p} eq ${literal}`, Prefixed: (p) => `startswith(${p},${literal})` }[mode] || ((p) => `contains(${p},${literal})`);
    const alone = loose && /^(FullString|Prefixed|Substring)$/.test(mode);
    if (target.id) return target.type === 'String' ? { odata: extended(target.id, whole('ep/value')), exact: alone, test } : { odata: ALL, exact: false, test };
    if (!path || !needle) return { odata: ALL, exact: false, test };
    // A search on "from" in EWS looks at the name too: Graph is asked for both.
    if (path.kind === 'address') {
      const name = path.path.replace(/address$/, 'name');
      return { odata: `(${whole(path.path)} or ${whole(name)})`, exact: alone, test: (row) => { const m = row[path.path.split('/')[0]]; return [m && m.emailAddress && m.emailAddress.address, m && m.emailAddress && m.emailAddress.name].some((v) => v && holds(v, needle, mode, loose)); } };
    }
    if (path.kind === 'body') return { odata: `contains(${path.path},${literal})`, exact: true, test };
    if (path.kind === 'email') return { odata: mode === 'FullString' ? hasEmail(needle) : ALL, exact: false, test };
    if (path.kind === 'string') return { odata: whole(path.path), exact: alone, test };
    if (path.kind === 'list' && mode === 'FullString') return { odata: `${path.path}/any(c:c eq ${literal})`, exact: loose, test };
    return { odata: ALL, exact: false, test };
  }

  /** A SortOrder element's fields. */
  orders(order) {
    return (order ? order.all('FieldOrder') : []).map((o) => {
      const target = this.target(o);
      return { target, descending: o.attrs.Order === 'Descending', path: !target.id && this.paths[target.uri] };
    });
  }

  sorter(orders) {
    if (!orders.length) return null;
    orders.forEach((o) => this.needs(o.target));
    return (a, b) => {
      for (const { target, descending } of orders) {
        const result = rank(this.value(a, target), this.value(b, target));
        if (result) return descending ? -result : result;
      }
      return 0;
    };
  }

  /** The check of a condition on something else than an item: `value` reads the row. */
  static test(node, value) {
    const constant = node.find('Constant');
    const raw = constant ? constant.attrs.Value || '' : '';
    if (node.name === 'Exists') return (row) => value(row) !== undefined && value(row) !== null;
    if (node.name === 'Contains') {
      const loose = /IgnoreCase|Loose/.test(node.attrs.ContainmentComparison || 'IgnoreCase');
      return (row) => holds(String(value(row) === undefined ? '' : value(row)), raw, node.attrs.ContainmentMode || 'Substring', loose);
    }
    if (!OPERATORS[node.name]) throw new EwsError('ErrorUnsupportedQueryFilter', `The search filter ${node.name} is not supported.`);
    return (row) => compare(value(row), typeof value(row) === 'number' ? Number(raw) : raw, OPERATORS[node.name]);
  }

  /** A whole search: {params, check, sort}. `check` and `sort` are what is left to do here. */
  plan(restriction, order) {
    const root = restriction && restriction.children[0] && this.read(restriction.children[0]);
    const orders = this.orders(order);
    let conditions = [];
    if (root && root.odata !== ALL) conditions = root.parts ? root.parts.filter((p) => p.odata !== ALL) : [root];
    // Graph does not promise an order together with a search by address: the few contacts are sorted here.
    const onGraph = orders.every((o) => o.path && o.path.sort) && !conditions.some((c) => c.odata.includes('emailAddresses/any('));
    const params = {};
    let sort = null;
    let head = [];
    if (orders.length && onGraph && conditions.length && this.kind !== 'events') {
      // Messages and contacts: a sorted field has to come first in $filter, in the same order.
      for (const { path } of orders) {
        const mine = conditions.filter((c) => c.path === path.path);
        if (mine.length) {
          head.push(...mine.map((c) => c.odata));
          conditions = conditions.filter((c) => !mine.includes(c));
        } else if (path.path === 'displayName') head.push("displayName ge ''"); // true for every contact
        else if (path.kind === 'date') head.push(`${path.path} ge 1601-01-01T00:00:00Z`);
        else head = null;
        if (!head) break;
      }
    }
    if (orders.length && onGraph && head) {
      params.$orderby = orders.map((o) => `${o.path.path}${o.descending ? ' desc' : ''}`).join(',');
    } else if (orders.length) {
      conditions = root && root.odata !== ALL ? [root] : [];
      head = [];
      sort = this.sorter(orders);
    }
    const all = [...(head || []), ...conditions.map((c) => c.odata)];
    if (all.length) params.$filter = all.join(' and ');
    const check = root && !root.exact ? root.check || root.test : null;
    return { params, check, sort, select: check || sort ? [...this.select] : [], ids: check || sort ? [...this.ids] : [] };
  }
}

const extended = (id, condition) => `singleValueExtendedProperties/any(ep:ep/id eq ${quote(id)} and ${condition})`;

function rank(a, b) {
  const none = (v) => v === undefined || v === null || v === '' || Number.isNaN(v);
  if (none(a) || none(b)) return none(a) === none(b) ? 0 : none(a) ? -1 : 1;
  if (Array.isArray(a) || Array.isArray(b)) return rank([].concat(a)[0], [].concat(b)[0]);
  if (typeof a === 'string' || typeof b === 'string') return String(a).localeCompare(String(b), undefined, { sensitivity: 'base' });
  return a < b ? -1 : a > b ? 1 : 0;
}

function compare(value, wanted, operator) {
  if (Array.isArray(value)) {
    const has = value.some((v) => rank(v, wanted) === 0);
    return operator === 'ne' ? !has : operator === 'eq' && has;
  }
  let actual = value;
  if (typeof wanted === 'number' && typeof value === 'string') actual = Number(value);
  if (typeof wanted === 'boolean') actual = Boolean(value);
  if (actual === undefined || actual === null) return operator === 'ne' ? Boolean(wanted) : operator === 'eq' && wanted === '';
  const result = rank(actual, wanted);
  return { eq: result === 0, ne: result !== 0, gt: result > 0, ge: result >= 0, lt: result < 0, le: result <= 0 }[operator];
}

function holds(value, needle, mode, loose) {
  const text = loose ? value.toLowerCase() : value;
  const part = loose ? needle.toLowerCase() : needle;
  if (mode === 'FullString') return text === part;
  if (mode === 'Prefixed') return text.startsWith(part);
  if (mode === 'PrefixOnWords' || mode === 'ExactPhrase') {
    const at = part.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return new RegExp(`(^|[^\\p{L}\\p{N}])${at}${mode === 'ExactPhrase' ? '($|[^\\p{L}\\p{N}])' : ''}`, 'u').test(text);
  }
  return text.includes(part);
}

const KEYWORDS = { hasattachment: 'hasAttachments', isread: 'isRead' };

/** An EWS query string (AQS) as Graph's $search (KQL): the same words, except for a few names. */
function search(query) {
  const kql = query.replace(/\b(hasattachment|isread)(?=\s*:)/gi, (name) => KEYWORDS[name.toLowerCase()]);
  return `"${kql.replace(/\\/g, '\\\\').replace(/"/g, '\\"')}"`;
}

module.exports = { Filter, search, quote, rank };
