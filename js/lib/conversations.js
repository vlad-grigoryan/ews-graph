'use strict';
// ApplyConversationAction (what is done once to the messages there are) and MarkAsJunk.
const { EwsError, unsupported } = require('./errors');
const { tag, text } = require('./xml');
const { toEws, toGraph } = require('./ids');
const { quote } = require('./filter');
const { pool } = require('./graph');
const { FLAGS, utc } = require('./write');
const time = require('./time');

const realId = async (ctx, folder) => (folder.wellKnown ? (await ctx.graph.get(folder.path, { $select: 'id' })).id : folder.key);
const inside = (action, name) => action.get(name) && action.get(name).children[0];

function flagOf(element, ctx) {
  if (!element) throw new EwsError('ErrorInvalidArgument', 'The action needs a Flag.');
  const flag = { flagStatus: FLAGS[element.value('FlagStatus')] || 'notFlagged' };
  for (const [name, property] of [['StartDate', 'startDateTime'], ['DueDate', 'dueDateTime'], ['CompleteDate', 'completedDateTime']]) {
    if (element.get(name)) flag[property] = utc(element.get(name), ctx);
  }
  return flag;
}

/** What an action does to one message; everything it needs is looked up before the first one. */
async function workOf(ctx, action, name, mailbox) {
  if (name === 'Move' || name === 'Copy') {
    const folder = await ctx.folder(inside(action, 'DestinationFolderId'));
    if (folder.kind !== 'messages') throw new EwsError('ErrorMoveCopyFailed', 'Messages can be put in a mail folder only.');
    if (!await ctx.sameMailbox(folder.mailbox, mailbox)) throw unsupported('Microsoft Graph moves and copies conversations within one mailbox only.', 'MoveItems or CopyItems with the messages.');
    const destinationId = await realId(ctx, folder);
    return { skip: name === 'Move' ? destinationId : null, run: (path) => ctx.graph.post(`${path}/${name.toLowerCase()}`, { destinationId }) };
  }
  if (name === 'Delete') {
    const how = action.value('DeleteType');
    if (how === 'HardDelete') return { run: (path) => ctx.graph.send('POST', `${path}/permanentDelete`) };
    if (how === 'SoftDelete') return { run: (path) => ctx.graph.delete(path) };
    const destinationId = await realId(ctx, ctx.distinguished('deleteditems', mailbox));
    return { skip: destinationId, run: (path) => ctx.graph.post(`${path}/move`, { destinationId }) };
  }
  if (name === 'SetReadState') {
    const isRead = action.value('IsRead') === 'true';
    return { idle: (row) => row.isRead === isRead, run: (path) => ctx.graph.patch(path, { isRead }) };
  }
  if (name === 'Flag') {
    const flag = flagOf(action.get('Flag'), ctx);
    return { run: (path) => ctx.graph.patch(path, { flag }) };
  }
  if (name === 'SetRetentionPolicy') throw unsupported('Microsoft Graph has no retention tags for messages.');
  throw unsupported(`Microsoft Graph has no standing actions on conversations (${name}).`, 'an inbox rule for new messages, and MoveItemsInConversations, DeleteItemsInConversations and the like for those there are.');
}

async function applyConversationAction(ctx, op) {
  return ctx.each(op.get('ConversationActions').children, async (action) => {
    const context = inside(action, 'ContextFolderId') && await ctx.folder(inside(action, 'ContextFolderId'));
    if (context && context.kind !== 'messages') throw new EwsError('ErrorInvalidFolderId', 'Conversations are in mail folders only.');
    const work = await workOf(ctx, action, action.value('Action'), context ? context.mailbox : undefined);
    const whole = !context || context.root;
    const rows = await ctx.graph.list(whole ? `${ctx.base(context && context.mailbox)}/messages` : context.items, {
      $filter: `conversationId eq ${quote(toGraph(action.get('ConversationId').attrs.Id))}`, $select: 'id,receivedDateTime,parentFolderId,isRead', $top: 100,
    });
    // Messages that came after the program looked are left alone.
    const until = action.value('ConversationLastSyncTime') ? time.parseDate(action.value('ConversationLastSyncTime'), ctx.zone) : Infinity;
    const mine = rows.filter((row) => row.parentFolderId !== work.skip && !(work.idle && work.idle(row)) && !(Date.parse(row.receivedDateTime) > until));
    await pool(mine, (row) => work.run(ctx.at(row.id, 'messages', context ? context.mailbox : undefined).path));
    return '';
  });
}

async function markAsJunk(ctx, op) {
  const junk = op.attrs.IsJunk === 'true';
  const move = op.attrs.MoveItem === 'true';
  return ctx.each(op.get('ItemIds').children, async (element) => {
    const item = await ctx.item(element);
    if (item.kind !== 'messages') throw new EwsError('ErrorInvalidOperation', 'Only a message can be junk.');
    const row = await ctx.graph.post(`${item.path}/reportMessage`, { IsMessageMoveRequested: move, ReportAction: junk ? 'junk' : 'notJunk' });
    if (!move || !row.id) return '';
    ctx.learn(row, 'messages', item);
    // The library looks at the moved id only when there is a Token, by mistake.
    return tag('m:MovedItemId', { Id: toEws(row.id), ChangeKey: toEws(row.changeKey) }) + text('m:Token', 'moved');
  });
}

module.exports = { applyConversationAction, markAsJunk };
