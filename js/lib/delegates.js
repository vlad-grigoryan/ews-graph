'use strict';
// GetDelegate, AddDelegate, UpdateDelegate, RemoveDelegate, and who may open a calendar. Graph knows the
// calendar's delegates and sharing (calendarPermissions); it has nothing of the kind for other folders.
const { EwsError, unsupported } = require('./errors');
const { tag, text } = require('./xml');

const WITH = 'delegateWithPrivateEventAccess';
const WITHOUT = 'delegateWithoutPrivateEventAccess';
const isDelegate = (row) => row.role === WITH || row.role === WITHOUT;
const SCOPES = { DelegatesOnly: 'sendToDelegateOnly', DelegatesAndMe: 'sendToDelegateAndPrincipal', DelegatesAndSendInformationToMe: 'sendToDelegateAndInformationToPrincipal' };
const OTHERS = ['Tasks', 'Inbox', 'Contacts', 'Notes', 'Journal'];

const addressOf = (row) => ((row.emailAddress || {}).address || '').toLowerCase();
const permissions = (ctx, path) => ctx.graph.list(`${path}/calendarPermissions`);
const calendar = (ctx, mailbox) => `${ctx.base(mailbox)}/calendar`;

function who(user) {
  const address = user.value('PrimarySmtpAddress');
  if (address) return address;
  throw unsupported(`Microsoft Graph finds a delegate by e-mail address, not by ${user.children.length ? user.children[0].name : 'nothing'}.`, 'new UserId(address).');
}

function delegateXml(row, full) {
  const { name, address } = row.emailAddress || {};
  return tag('m:DelegateUser', null, tag('t:UserId', null, text('t:PrimarySmtpAddress', address) + text('t:DisplayName', name || address))
    + (full ? tag('t:DelegatePermissions', null, text('t:CalendarFolderPermissionLevel', 'Editor')) : '')
    + text('t:ReceiveCopiesOfMeetingMessages', 'true') + text('t:ViewPrivateItems', row.role === WITH));
}

const MESSAGE = 'm:DelegateUserResponseMessageType';

/** One answer for every delegate, in the order of the request. */
async function each(ctx, elements, work) {
  const answers = [];
  for (const element of elements) { // one after another: they change the same list
    try {
      answers.push(ctx.success(await work(element), MESSAGE));
    } catch (error) {
      answers.push(ctx.failure(error, MESSAGE));
    }
  }
  return tag('m:ResponseMessages', null, answers.join(''));
}

async function getDelegate(ctx, op) {
  const mailbox = op.get('Mailbox').value('EmailAddress');
  const [rows, settings] = await Promise.all([permissions(ctx, calendar(ctx, mailbox)), ctx.graph.get(`${ctx.base(mailbox)}/mailboxSettings`, { $select: 'delegateMeetingMessageDeliveryOptions' })]);
  const full = op.attrs.IncludePermissions === 'true';
  const asked = op.get('UserIds');
  const own = rows.filter(isDelegate);
  const users = asked
    ? await each(ctx, asked.all('UserId'), (user) => {
      const row = own.find((r) => addressOf(r) === who(user).toLowerCase());
      if (!row) throw new EwsError('ErrorNotDelegate', 'The user is not a delegate for the mailbox.');
      return delegateXml(row, full);
    })
    : own.length ? tag('m:ResponseMessages', null, own.map((row) => ctx.success(delegateXml(row, full), MESSAGE)).join('')) : '';
  const scope = Object.keys(SCOPES).find((name) => SCOPES[name] === settings.delegateMeetingMessageDeliveryOptions);
  return ctx.single(users + text('m:DeliverMeetingRequests', scope));
}

/** The role in Graph that a DelegateUser asks for; whatever has no place there is refused. */
function roleOf(user) {
  const levels = user.get('DelegatePermissions');
  const level = (name) => (levels && levels.value(`${name}FolderPermissionLevel`)) || 'None';
  const other = OTHERS.find((name) => level(name) !== 'None');
  if (other) throw unsupported(`Microsoft Graph makes delegates for the calendar only, not for the ${other} folder.`, `leave ${other}FolderPermissionLevel at None and give that right in Outlook.`);
  if (level('Calendar') !== 'Editor') throw unsupported(`A delegate in Microsoft Graph is always an Editor of the calendar, not ${level('Calendar')}.`, 'CalendarFolder.Permissions, which shares the calendar with other rights.');
  if (user.value('ReceiveCopiesOfMeetingMessages') !== 'true') {
    throw unsupported('A delegate in Microsoft Graph always receives the meeting messages.', 'ReceiveCopiesOfMeetingMessages = true, or CalendarFolder.Permissions with the level Editor.');
  }
  return user.value('ViewPrivateItems') === 'true' ? WITH : WITHOUT;
}

function scopeOf(op) {
  const asked = op.value('DeliverMeetingRequests');
  if (asked && !SCOPES[asked]) throw unsupported(`Microsoft Graph has no way to deliver meeting requests as ${asked}.`, `${Object.keys(SCOPES).join(', ')}.`);
  return asked && SCOPES[asked];
}

const changer = (work) => async (ctx, op) => {
  const mailbox = op.get('Mailbox').value('EmailAddress');
  const path = calendar(ctx, mailbox);
  const scope = scopeOf(op);
  const rows = await permissions(ctx, path);
  const elements = (op.get('DelegateUsers') || op.get('UserIds') || { children: [] }).children;
  let done = !elements.length;
  const users = elements.length ? await each(ctx, elements, async (element) => {
    const address = who(element.get('UserId') || element);
    const xml = await work(ctx, { path, element, address, row: rows.find((r) => addressOf(r) === address.toLowerCase()) });
    done = true;
    return xml;
  }) : '';
  // As nobody was changed, neither is the setting.
  if (scope && done) await ctx.graph.patch(`${ctx.base(mailbox)}/mailboxSettings`, { delegateMeetingMessageDeliveryOptions: scope });
  return ctx.single(users);
};

/** Gives a user a role on a calendar: a new permission, or a change of the one there is. */
async function grant(ctx, path, address, role, row, name) {
  if (row) return { ...row, ...await ctx.graph.patch(`${path}/calendarPermissions/${encodeURIComponent(row.id)}`, { role }), role };
  const json = { emailAddress: { address, name: name || address }, role };
  if (isDelegate(json)) json.isInsideOrganization = true;
  return { ...json, ...await ctx.graph.post(`${path}/calendarPermissions`, json) };
}

const addDelegate = changer(async (ctx, { path, element, address, row }) => {
  if (row && isDelegate(row)) throw new EwsError('ErrorDelegateAlreadyExists', 'The user is already a delegate for the mailbox.');
  return delegateXml(await grant(ctx, path, address, roleOf(element), row, element.get('UserId').value('DisplayName')), true);
});

const updateDelegate = changer(async (ctx, { path, element, address, row }) => {
  if (!row || !isDelegate(row)) throw new EwsError('ErrorNotDelegate', 'The user is not a delegate for the mailbox.');
  return delegateXml(await grant(ctx, path, address, roleOf(element), row), true);
});

const removeDelegate = changer(async (ctx, { path, row }) => {
  if (!row || !isDelegate(row)) throw new EwsError('ErrorNotDelegate', 'The user is not a delegate for the mailbox.');
  await ctx.graph.delete(`${path}/calendarPermissions/${encodeURIComponent(row.id)}`);
  return '';
});

// --- the permissions of a calendar folder ----------------------------------------------------------------

// Graph's role: EWS's level, and what the level means one by one
const LEVELS = {
  none: ['None', false, 'None', 'None'], freeBusyRead: ['FreeBusyTimeOnly', false, 'None', 'TimeOnly'],
  limitedRead: ['FreeBusyTimeAndSubjectAndLocation', false, 'None', 'TimeAndSubjectAndLocation'], read: ['Reviewer', false, 'None', 'FullDetails'],
  write: ['Editor', true, 'All', 'FullDetails'], [WITHOUT]: ['Editor', true, 'All', 'FullDetails'], [WITH]: ['Editor', true, 'All', 'FullDetails'],
};

function permissionXml(row) {
  const { name, address } = row.emailAddress || {};
  const user = address ? text('t:PrimarySmtpAddress', address) + text('t:DisplayName', name) : text('t:DistinguishedUser', 'Default');
  const [level, items, change, see] = LEVELS[row.role] || ['Custom', false, 'None', 'None'];
  return tag('t:CalendarPermission', null, tag('t:UserId', null, user) + text('t:CanCreateItems', items) + text('t:CanCreateSubFolders', false) + text('t:IsFolderOwner', false)
    + text('t:IsFolderVisible', row.role !== 'none' && see === 'FullDetails') + text('t:IsFolderContact', false) + text('t:EditItems', change) + text('t:DeleteItems', change)
    + text('t:ReadItems', see) + text('t:CalendarPermissionLevel', level));
}

async function permissionSet(ctx, folder) {
  const rows = await permissions(ctx, folder.path);
  return tag('t:PermissionSet', null, tag('t:CalendarPermissions', null, rows.map(permissionXml).join('')));
}

/** The roles a PermissionSet element asks for: [{address, role}]; no address is everyone in the organization. */
function readPermissions(element) {
  const list = element.get('CalendarPermissions') || element.get('Permissions');
  return (list ? list.children : []).map((entry) => {
    const level = entry.value('CalendarPermissionLevel') || entry.value('PermissionLevel');
    const role = level === 'Custom' ? 'custom' : Object.keys(LEVELS).find((name) => LEVELS[name][0] === level);
    if (!role) throw unsupported(`Microsoft Graph shares a calendar with the levels ${[...new Set(Object.values(LEVELS).map(([own]) => own))].join(', ')}, not ${level}.`);
    const user = entry.get('UserId');
    const standard = user.value('DistinguishedUser');
    if (standard === 'Anonymous') {
      if (role === 'none') return null;
      throw unsupported('Microsoft Graph shares no calendar with anonymous users.');
    }
    return { address: standard === 'Default' ? null : who(user), name: user.value('DisplayName'), role };
  }).filter(Boolean);
}

/** Makes a calendar's permissions what the list says: those not in it lose theirs, as in EWS. */
async function setPermissions(ctx, folder, wanted) {
  const rows = await permissions(ctx, folder.path);
  const known = wanted.map((w) => ({ ...w, row: rows.find((r) => addressOf(r) === (w.address || '').toLowerCase()) }));
  for (const { address, role, row } of known) {
    if (role === 'custom' && !(row && row.role === 'custom')) throw unsupported('Microsoft Graph cannot give rights to a calendar one by one.', 'a ready level, such as FolderPermissionLevel.Reviewer or Editor.');
    if (!row && !address) throw unsupported('This calendar has no permission for the whole organization to change.');
  }
  for (const { address, name, role, row } of known) {
    // A delegate stays one when the program saves the level it read.
    if (row && (row.role === role || (isDelegate(row) && role === 'write'))) continue;
    await grant(ctx, folder.path, address, role, row, name);
  }
  const kept = new Set(known.map((w) => w.row));
  for (const row of rows) {
    if (!kept.has(row) && addressOf(row) && row.isRemovable !== false) await ctx.graph.delete(`${folder.path}/calendarPermissions/${encodeURIComponent(row.id)}`);
  }
}

module.exports = { getDelegate, addDelegate, updateDelegate, removeDelegate, permissionSet, readPermissions, setPermissions };
