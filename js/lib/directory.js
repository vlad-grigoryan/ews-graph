'use strict';
// ResolveNames, ExpandDL, GetRoomLists, GetRooms, ConvertId, GetServerTimeZones.
const { EwsError, GraphError, unsupported } = require('./errors');
const { tag, text } = require('./xml');
const { toEws, toGraph } = require('./ids');
const { quote } = require('./filter');
const { iso, iana, rules, offsetAt, WINDOWS } = require('./time');
const render = require('./render');
const groups = require('./groups');

const MOST = 100; // EWS gives at most 100 candidates for a name
const USER = 'id,displayName,mail,mailNickname,userPrincipalName,givenName,surname,jobTitle,department,companyName,officeLocation,businessPhones,mobilePhone,proxyAddresses,streetAddress,city,state,country,postalCode';
const GROUP = 'id,displayName,mail,mailNickname,groupTypes,mailEnabled';
const NONE = () => new EwsError('ErrorNameResolutionNoResults', 'No results were found.');

const box = (name, address, type, id) => tag('t:Mailbox', null, text('t:Name', name) + text('t:EmailAddress', address)
  + text('t:RoutingType', address ? 'SMTP' : 'MAPIPDL') + text('t:MailboxType', type) + (id || ''));

/** The start of each name or address, "first last" both names, or one address exactly ("smtp:..."). */
function nameFilter(name, fields) {
  if (/^smtp:/i.test(name)) return `mail eq ${quote(name.slice(5).trim())}`;
  const parts = fields.map((field) => `startswith(${field},${quote(name)})`);
  parts.push(`proxyAddresses/any(p:startswith(p,${quote(`smtp:${name}`)}))`);
  const words = name.split(/\s+/);
  if (words.length === 2 && fields.includes('givenName')) {
    for (const [first, last] of [words, [words[1], words[0]]]) parts.push(`(startswith(givenName,${quote(first)}) and startswith(surname,${quote(last)}))`);
  }
  return parts.join(' or ');
}

async function fromDirectory(ctx, name) {
  const [users, groups] = await Promise.all([
    ctx.graph.list('/users', { $filter: nameFilter(name, ['displayName', 'givenName', 'surname', 'mail', 'mailNickname', 'userPrincipalName']), $select: USER, $top: MOST }, { limit: MOST + 1 }),
    ctx.graph.list('/groups', { $filter: `mailEnabled eq true and (${nameFilter(name, ['displayName', 'mail', 'mailNickname'])})`, $select: GROUP, $top: MOST }, { limit: MOST + 1 }),
  ]);
  const rows = [...users.map((row) => [row, 'Mailbox']), ...groups.map((row) => [row, (row.groupTypes || []).includes('Unified') ? 'GroupMailbox' : 'PublicDL'])];
  return rows.filter(([row]) => row.mail)
    .sort(([a], [b]) => String(a.displayName).localeCompare(String(b.displayName)))
    .map(([row, type]) => ({ mailbox: box(row.displayName || row.mailNickname, row.mail, type), contact: directoryContact(row, type) }));
}

function directoryContact(row, type) {
  const addresses = row.proxyAddresses && row.proxyAddresses.length ? row.proxyAddresses : [`SMTP:${row.mail}`];
  const place = { street: row.streetAddress, city: row.city, state: row.state, countryOrRegion: row.country, postalCode: row.postalCode };
  const g = {
    id: undefined, displayName: row.displayName, givenName: row.givenName, surname: row.surname, jobTitle: row.jobTitle, department: row.department,
    companyName: row.companyName, officeLocation: row.officeLocation, businessPhones: row.businessPhones, mobilePhone: row.mobilePhone,
    emailAddresses: addresses.map((address) => ({ address })), businessAddress: Object.values(place).some(Boolean) ? place : undefined,
  };
  const fields = ['contacts:DisplayName', 'contacts:GivenName', 'contacts:CompanyName', 'contacts:EmailAddresses', 'contacts:PhysicalAddresses',
    'contacts:PhoneNumbers', 'contacts:Department', 'contacts:JobTitle', 'contacts:OfficeLocation', 'contacts:Surname'];
  return tag('t:Contact', null, fields.map((uri) => render.FIELDS.contacts[uri].xml(g, {})).join('')
    + text('t:ContactSource', 'ActiveDirectory') + text('t:Alias', row.mailNickname) + (type === 'Mailbox' ? text('t:DirectoryId', row.id) : ''));
}

async function fromContacts(ctx, name, folders) {
  let filter;
  if (/^smtp:/i.test(name)) filter = `emailAddresses/any(a:a/address eq ${quote(name.slice(5).trim())})`;
  else {
    const parts = ['displayName', 'givenName', 'surname'].map((field) => `startswith(${field},${quote(name)})`);
    if (name.includes('@')) parts.push(`emailAddresses/any(a:a/address eq ${quote(name)})`);
    filter = parts.join(' or ');
  }
  const shape = { base: 'AllProperties', fields: [], extended: [] };
  const found = [];
  for (const folder of folders) {
    const rows = await ctx.graph.list(folder.items, { $filter: filter, $top: MOST }, { limit: MOST + 1 });
    rows.sort((a, b) => String(b.createdDateTime).localeCompare(String(a.createdDateTime)));
    for (const row of rows) {
      ctx.learn(row, 'contacts', folder);
      for (const entry of (row.emailAddresses || []).filter((e) => e.address)) {
        found.push({ mailbox: box(entry.name || entry.address, entry.address, 'Contact', render.itemId(row, 'contacts')), contact: render.render(row, 'contacts', shape, { zone: ctx.zone }) });
      }
    }
  }
  if (!/^smtp:/i.test(name) && folders.some((folder) => folder.wellKnown)) {
    const { mailbox } = folders.find((folder) => folder.wellKnown);
    for (const row of await groups.all(ctx, mailbox)) {
      if (!String(row.displayName).toLowerCase().startsWith(name.toLowerCase())) continue;
      ctx.known.set(row.id, { kind: 'groups', mailbox });
      found.push({ mailbox: box(row.displayName, undefined, 'PrivateDL', render.itemId(row, 'groups')), contact: '' });
    }
  }
  return found;
}

async function resolveNames(ctx, op) {
  const name = (op.value('UnresolvedEntry') || '').trim();
  if (!name) throw new EwsError('ErrorNameResolutionNoResults', 'The name to resolve is empty.');
  const scope = op.attrs.SearchScope || 'ActiveDirectoryContacts';
  const parents = op.get('ParentFolderIds');
  const folders = parents && parents.children.length ? await Promise.all(parents.children.map((e) => ctx.folder(e))) : null;
  if (folders && folders.some((f) => f.kind !== 'contacts')) throw new EwsError('ErrorInvalidFolderId', 'Names are looked up in contact folders only.');
  const parts = [];
  if (scope !== 'Contacts') parts.push(await fromDirectory(ctx, name));
  if (scope !== 'ActiveDirectory') parts[scope.startsWith('Contacts') ? 'unshift' : 'push'](await fromContacts(ctx, name, folders || [ctx.distinguished('contacts')]));
  const all = parts.flat();
  if (!all.length) throw NONE();
  const shown = all.slice(0, MOST);
  const full = op.attrs.ReturnFullContactData === 'true';
  const content = tag('m:ResolutionSet', { TotalItemsInView: shown.length, IncludesLastItemInRange: all.length <= MOST },
    shown.map((r) => tag('t:Resolution', null, r.mailbox + (full ? r.contact : ''))).join(''));
  return shown.length > 1 ? ctx.warning('ErrorNameResolutionMultipleResults', 'Multiple results were found.', content) : ctx.single(content);
}

const MEMBERS = { '#microsoft.graph.user': 'Mailbox', '#microsoft.graph.group': 'PublicDL', '#microsoft.graph.orgContact': 'Contact' };

async function expandDL(ctx, op) {
  const element = op.get('Mailbox');
  const address = element && element.value('EmailAddress');
  const id = element && element.get('ItemId');
  if (id) {
    const item = await ctx.itemById(id.attrs.Id);
    if (item.kind !== 'groups') throw new EwsError('ErrorInvalidIdMalformed', 'The id is not of a contact group.');
    const { members: own = [] } = await groups.fetch(ctx, item);
    return ctx.single(tag('m:DLExpansion', { TotalItemsInView: own.length, IncludesLastItemInRange: true }, own.map(render.memberBox).join('')));
  }
  if (!address) throw new EwsError('ErrorInvalidArgument', 'Pass the e-mail address of a group, or the id of a contact group.');
  const [group] = await ctx.graph.list('/groups', { $filter: `mail eq ${quote(address)} or proxyAddresses/any(p:p eq ${quote(`smtp:${address}`)})`, $select: GROUP });
  let members;
  if (group) {
    members = (await ctx.graph.list(`/groups/${group.id}/members`, { $select: 'id,displayName,mail', $top: 999 }))
      .filter((m) => MEMBERS[m['@odata.type']] && m.mail).map((m) => box(m.displayName, m.mail, MEMBERS[m['@odata.type']]));
  } else {
    // A room list is no Graph group, but /places knows its rooms.
    try {
      members = (await rooms(ctx, address)).map((r) => box(r.displayName, r.emailAddress, 'Mailbox'));
    } catch (error) {
      if (error instanceof GraphError && [400, 403, 404].includes(error.status)) throw NONE();
      throw error;
    }
    if (!members.length) throw NONE();
  }
  return ctx.single(tag('m:DLExpansion', { TotalItemsInView: members.length, IncludesLastItemInRange: true }, members.join('')));
}

const rooms = (ctx, list) => ctx.graph.list(`/places/${encodeURIComponent(list)}/microsoft.graph.roomlist/rooms`, { $top: 100 });
const place = (name, r) => tag(name, null, text('t:Name', r.displayName) + text('t:EmailAddress', r.emailAddress) + text('t:RoutingType', 'SMTP'));

async function getRoomLists(ctx) {
  const rows = await ctx.graph.list('/places/microsoft.graph.roomlist', { $top: 100 });
  return ctx.single(tag('m:RoomLists', null, rows.map((r) => tag('t:Address', null, text('t:Name', r.displayName) + text('t:EmailAddress', r.emailAddress)
    + text('t:RoutingType', 'SMTP') + text('t:MailboxType', 'PublicDL'))).join('')));
}

async function getRooms(ctx, op) {
  const rows = await rooms(ctx, op.get('RoomList').value('EmailAddress'));
  return ctx.single(tag('m:Rooms', null, rows.map((r) => tag('t:Room', null, place('t:Id', r).replace('</t:Id>', `${text('t:MailboxType', 'Mailbox')}</t:Id>`))).join('')));
}

// --- password -------------------------------------------------------------------------------------------------

const NEVER = 2147483647;

async function getPasswordExpirationDate(ctx, op) {
  const user = await ctx.graph.get(ctx.base(op.value('MailboxSmtpAddress') || undefined), { $select: 'id,userPrincipalName,lastPasswordChangeDateTime,passwordPolicies' });
  let expires = '9999-12-31T23:59:59Z'; // EWS's word for "never"
  if (!/DisablePasswordExpiration/i.test(user.passwordPolicies || '') && user.lastPasswordChangeDateTime) {
    const domain = await ctx.graph.get(`/domains/${encodeURIComponent(user.userPrincipalName.split('@').pop())}`);
    const days = domain.passwordValidityPeriodInDays === undefined || domain.passwordValidityPeriodInDays === null ? 90 : domain.passwordValidityPeriodInDays;
    if (days !== NEVER) expires = iso(Date.parse(user.lastPasswordChangeDateTime) + days * 86400000);
  }
  return ctx.single(text('m:PasswordExpirationDate', expires));
}

// --- ids ---------------------------------------------------------------------------------------------------

/** Graph's entryId is URL-safe base64 whose last digit counts the "=" left out. */
function entryBytes(value) {
  const digit = /[012]$/.test(value) ? Number(value.slice(-1)) : -1;
  const body = digit >= 0 && (value.length - 1 + digit) % 4 === 0 ? value.slice(0, -1) : value;
  return Buffer.from(body, 'base64url');
}
const entryText = (bytes) => { const base64 = bytes.toString('base64'); const pads = (base64.match(/=/g) || []).length; return bytes.toString('base64url') + pads; };

const TO_REST = {
  EwsId: (id) => toGraph(id), EwsLegacyId: null, OwaId: (id) => toGraph(decodeURIComponent(id)),
  EntryId: (id) => entryText(Buffer.from(id, 'base64')), HexEntryId: (id) => entryText(Buffer.from(id, 'hex')),
};
const FROM_REST = {
  EwsId: (id) => toEws(id), OwaId: (id) => encodeURIComponent(toEws(id)),
  EntryId: (id) => entryBytes(id).toString('base64'), HexEntryId: (id) => entryBytes(id).toString('hex').toUpperCase(),
};
const isEntry = (format) => /EntryId$/.test(format);

async function convertId(ctx, op) {
  const to = op.attrs.DestinationFormat;
  return ctx.each(op.get('SourceIds').children, async (source) => {
    const { Format: from, Id: id, Mailbox: mailbox } = source.attrs;
    if (source.name !== 'AlternateId' || !TO_REST[from] || !FROM_REST[to]) {
      throw unsupported(`Microsoft Graph cannot convert ${source.name === 'AlternateId' ? from : 'a public folder id'} to ${to}.`, 'EwsId, EntryId, HexEntryId or OwaId.');
    }
    let value = TO_REST[from](id);
    if (isEntry(from) !== isEntry(to)) {
      const type = (format) => (isEntry(format) ? 'entryId' : 'restId');
      const { value: [answer] = [] } = await ctx.graph.post(`${ctx.base(mailbox && mailbox.includes('@') ? mailbox : undefined)}/translateExchangeIds`, {
        inputIds: [value], sourceIdType: type(from), targetIdType: type(to),
      });
      if (!answer || !answer.targetId) throw new EwsError('ErrorInvalidIdMalformed', (answer && answer.errorDetails && answer.errorDetails.message) || 'The id could not be converted.');
      value = answer.targetId;
    }
    return `<m:AlternateId xsi:type="t:AlternateIdType"${tag('x', { Format: to, Id: FROM_REST[to](value), Mailbox: mailbox || '' }).slice(2, -2)}/>`;
  });
}

// --- time zones ------------------------------------------------------------------------------------------------

const minutes = (n) => `${n < 0 ? '-' : ''}PT${Math.abs(n)}M`;

function definition(name, full) {
  const zone = iana(name);
  if (!full) return tag('t:TimeZoneDefinition', { Id: name, Name: name });
  const changes = rules(zone);
  const standard = changes.length === 2 ? Math.min(changes[0].after, changes[1].after) : offsetAt(zone, Date.now());
  const id = (offset) => `trule:Microsoft/Registry/${name}/${offset === standard ? 'Standard' : 'Daylight'}`;
  const period = (offset, label) => tag('t:Period', { Bias: minutes(-offset), Name: label, Id: id(offset) });
  const yearly = changes.length === 2;
  const group = tag('t:TransitionsGroup', { Id: '0' }, yearly
    ? changes.map((c) => tag('t:RecurringDayTransition', null, tag('t:To', { Kind: 'Period' }, id(c.after)) + text('t:TimeOffset', minutes(c.minute))
      + text('t:Month', c.month) + text('t:DayOfWeek', c.weekday) + text('t:Occurrence', c.occurrence))).join('')
    : tag('t:Transition', null, tag('t:To', { Kind: 'Period' }, id(standard))));
  return tag('t:TimeZoneDefinition', { Id: name, Name: name }, tag('t:Periods', null, period(standard, 'Standard')
    + (yearly ? period(Math.max(changes[0].after, changes[1].after), 'Daylight') : ''))
    + tag('t:TransitionsGroups', null, group) + tag('t:Transitions', null, tag('t:Transition', null, tag('t:To', { Kind: 'Group' }, '0'))));
}

async function getServerTimeZones(ctx, op) {
  const asked = op.get('Ids') && op.get('Ids').children.map((e) => e.text);
  const names = asked && asked.length ? asked.filter((n) => n in WINDOWS || iana(n) === 'UTC') : Object.keys(WINDOWS);
  const full = op.attrs.ReturnFullTimeZoneData !== 'false';
  return ctx.single(tag('m:TimeZoneDefinitions', null, names.map((name) => definition(name, full)).join('')));
}

module.exports = { getPasswordExpirationDate, resolveNames, expandDL, getRoomLists, getRooms, convertId, getServerTimeZones, rules };
