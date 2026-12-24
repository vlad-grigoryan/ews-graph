'use strict';
// Contact groups: EWS's <t:DistributionList> <-> Graph's distributionList. EWS keeps them among the
// contacts; Graph has them in a collection of their own, always in the default Contacts folder.
const { EwsError, GraphError, unsupported } = require('./errors');
const { toGraph } = require('./ids');
const mapi = require('./mapi');

const lists = (ctx, mailbox) => `${ctx.base(mailbox)}/distributionLists`;
const OTHER = Symbol('ids of the group'); // not sent to Graph
const NAMES = { DisplayName: 'displayName', Subject: 'displayName', FileAs: null, ItemClass: null, ItemId: null, ParentFolderId: null, Culture: null };

/** The groups of a mailbox. A cloud or sign-in without them has none to show. */
async function all(ctx, mailbox, { ids = [], members = false } = {}) {
  try {
    return await ctx.graph.list(lists(ctx, mailbox), { $top: 100, $expand: expand(ids, members) });
  } catch (error) {
    if (error instanceof GraphError && [400, 403, 404].includes(error.status)) return [];
    throw error;
  }
}

const expand = (ids, members) => [members ? 'members' : '', mapi.expand(ids)].filter(Boolean).join(',') || undefined;

/** One group whole; a member that is a group itself gets its id. */
async function fetch(ctx, item, { ids = [], members = true } = {}) {
  const row = await ctx.graph.get(item.path, { $expand: expand(ids, members) });
  if ((row.members || []).some((m) => m.type === 'privateDL')) {
    const every = await all(ctx, item.mailbox);
    for (const member of row.members.filter((m) => m.type === 'privateDL')) {
      const list = every.find((r) => member.memberId && (r.personId === member.memberId || r.id === toGraph(member.memberId)));
      if (list) member.listId = list.id;
    }
  }
  return row;
}

/** A <t:Member> as Graph's member. */
async function readMember(element, ctx) {
  const box = element.get('Mailbox');
  const name = box.value('Name');
  let address = box.value('EmailAddress');
  const type = box.value('MailboxType') || 'OneOff';
  const id = box.get('ItemId') && box.get('ItemId').attrs.Id;
  if (type === 'PublicFolder') throw unsupported('Microsoft Graph has no public folders, so none can be in a contact group.');
  if (id) {
    const item = await ctx.itemById(id);
    if (item.kind === 'groups') {
      const list = await ctx.graph.get(item.path);
      return { displayName: list.displayName, memberId: list.personId || list.id, type: 'privateDL', [OTHER]: [list.personId, list.id].filter(Boolean).map(toGraph) };
    }
    if (item.kind !== 'contacts') throw new EwsError('ErrorInvalidIdMalformed', 'A member of a contact group is a contact, another group or an address.');
    const contact = await ctx.graph.get(item.path, { $select: 'id,displayName,emailAddresses' });
    address = address || ((contact.emailAddresses || [])[0] || {}).address;
    if (!address) throw new EwsError('ErrorInvalidRecipients', `The contact "${contact.displayName}" has no e-mail address.`);
    return { displayName: name || contact.displayName, key: address, type: 'contact' };
  }
  if (!address) throw new EwsError('ErrorInvalidRecipients', `The member "${name || ''}" has no e-mail address.`);
  return { displayName: name || address, key: address, type: type === 'OneOff' ? 'oneOff' : 'mailbox' };
}

/** Whether a member to add is one that is there. */
function same(member, row) {
  if (member[OTHER]) return row.type === 'privateDL' && member[OTHER].includes(toGraph(row.memberId || row.id));
  return row.type !== 'privateDL' && (member.type === 'contact') === (row.type === 'contact') && member.key.toLowerCase() === String(row.id).toLowerCase();
}

const asMember = (row) => ({ key: row.id, ...(row.memberId ? { memberId: row.memberId } : {}), type: row.type });

/** {json, members} of a DistributionList's elements. */
async function read(elements, ctx) {
  const json = {};
  const found = { json, members: null };
  for (const element of elements) {
    if (element.name === 'Members') found.members = await Promise.all(element.all('Member').map((m) => readMember(m, ctx)));
    else if (element.name === 'ExtendedProperty') mapi.add(json, ...mapi.write(element));
    else if (NAMES[element.name]) json[NAMES[element.name]] = element.text;
    else if (NAMES[element.name] === undefined) {
      throw unsupported(`Microsoft Graph keeps a contact group's name and members, not its ${element.name}.`);
    }
  }
  return found;
}

const change = (ctx, path, action, members) => (members && members.length ? ctx.graph.post(`${path}/${action}`, { members }) : null);

async function create(ctx, element, { folder }) {
  if (folder && folder.kind !== 'contacts') throw new EwsError('ErrorInvalidFolderTypeForOperation', 'A contact group is kept in a contact folder.');
  if (folder && !folder.wellKnown) throw unsupported('Microsoft Graph keeps contact groups in the default Contacts folder only.', 'Save() without a folder.');
  const { json, members } = await read(element.children, ctx);
  if (!json.displayName) throw new EwsError('ErrorInvalidPropertySet', 'A contact group needs a DisplayName.');
  const row = await ctx.graph.post(lists(ctx, folder && folder.mailbox), json);
  const { path } = ctx.at(row.id, 'groups', folder && folder.mailbox);
  ctx.known.set(row.id, { kind: 'groups', mailbox: folder ? folder.mailbox : undefined });
  if (!members || !members.length) return row;
  try {
    await change(ctx, path, 'addMembers', members);
    return await ctx.graph.get(path);
  } catch (error) {
    await ctx.graph.delete(path).catch(() => { error.message += ` The group "${json.displayName}" (${row.id}) was left without its members.`; });
    throw error;
  }
}

async function update(ctx, item, updates) {
  const steps = [];
  const json = {};
  let now = null;
  const current = async () => { now = now || (await ctx.graph.get(item.path, { $expand: 'members' })).members || []; return now; };
  // All of it is read first, so that what Graph cannot do stops the change before it begins.
  for (const update of updates) {
    const holder = update.get('DistributionList');
    const uri = update.children[0].attrs;
    if (update.name === 'DeleteItemField') {
      if (!/^distributionlist:Members/i.test(uri.FieldURI || '')) throw new EwsError('ErrorInvalidPropertyDelete', `${uri.FieldURI || 'The property'} of a contact group cannot be emptied through Microsoft Graph.`);
      const rows = await current();
      const gone = uri.FieldIndex ? rows.filter((r) => r.id === uri.FieldIndex) : rows;
      if (uri.FieldIndex && !gone.length) throw new EwsError('ErrorItemNotFound', 'The member is not in the contact group.');
      steps.push(['deleteMembers', gone.map(asMember)]);
      continue;
    }
    const found = await read(holder ? holder.children : [], ctx);
    Object.assign(json, found.json);
    if (!found.members) continue;
    if (update.name === 'SetItemField') {
      const rows = await current();
      steps.push(['addMembers', found.members.filter((m) => !rows.some((r) => same(m, r)))], ['deleteMembers', rows.filter((r) => !found.members.some((m) => same(m, r))).map(asMember)]);
    } else steps.push(['addMembers', found.members]);
  }
  if (Object.keys(json).length) await ctx.graph.patch(item.path, json);
  for (const [action, members] of steps) await change(ctx, item.path, action, members);
  return ctx.graph.get(item.path);
}

/** A group as a contact's row, for filters and sort orders over a whole Contacts folder. */
const asContact = (row) => ({ emailAddresses: [], businessPhones: [], homePhones: [], imAddresses: [], ...row, fileAs: row.displayName, personalNotes: row.notes, isGroup: true });

module.exports = { all, fetch, create, update, asContact };
