'use strict';
// GetInboxRules and UpdateInboxRules: EWS's <t:Rule> <-> Graph's messageRule.
const { EwsError, toEwsError, unsupported } = require('./errors');
const { tag, text } = require('./xml');
const { toEws } = require('./ids');
const { pool } = require('./graph');
const lib = require('ews-javascript-api');

const lower = (s) => s[0].toLowerCase() + s.slice(1);
const upper = (s) => s[0].toUpperCase() + s.slice(1);
const person = (e) => ({ emailAddress: { address: e.value('EmailAddress'), ...(e.value('Name') ? { name: e.value('Name') } : {}) } });

/** Kinds of value: how one is read from EWS's element and written as one. */
const list = {
  read: (e) => e.all('String').map((s) => s.text),
  xml: (name, value) => (value.length ? tag(name, null, value.map((v) => text('t:String', v)).join('')) : ''),
};
const people = {
  read: (e) => e.all('Address').map((a) => {
    if (!a.value('EmailAddress')) throw new EwsError('ErrorInvalidRecipients', 'An address of the rule is empty.', { rule: 'InvalidAddress' });
    return person(a);
  }),
  xml: (name, value) => (value.length ? tag(name, null, value.map(({ emailAddress: { name: called, address } }) => tag('t:Address', null,
    text('t:Name', called || address) + text('t:EmailAddress', address) + text('t:RoutingType', 'SMTP'))).join('')) : ''),
};
const yes = { read: (e) => e.text === 'true', xml: (name, value) => (value ? text(name, 'true') : '') };
const level = { read: (e) => lower(e.text), xml: (name, value) => text(name, upper(value)) };
const FLAGGED = { FYI: 'fyi' };
const flagged = { read: (e) => FLAGGED[e.text] || lower(e.text), xml: (name, value) => text(name, value === 'fyi' ? 'FYI' : upper(value)) };
const size = {
  read: (e) => {
    const number = (name) => (e.value(name) ? Number(e.value(name)) : undefined);
    return { ...(number('MinimumSize') !== undefined ? { minimumSize: number('MinimumSize') } : {}), ...(number('MaximumSize') !== undefined ? { maximumSize: number('MaximumSize') } : {}) };
  },
  xml: (name, value) => tag(name, null, text('t:MinimumSize', value.minimumSize) + text('t:MaximumSize', value.maximumSize)),
};
const folder = {
  read: async (e, ctx) => {
    const found = await ctx.folder(e.children[0]);
    if (found.kind !== 'messages') throw new EwsError('ErrorInvalidFolderId', 'A rule moves or copies to a mail folder only.', { rule: 'InvalidFolderId' });
    return (await ctx.graph.get(found.path, { $select: 'id' })).id;
  },
  xml: (name, value) => tag(name, null, tag('t:FolderId', { Id: toEws(value) })),
};

// EWS's name: [Graph's name, kind of value]; in the order of EWS's schema
const CONDITIONS = {
  Categories: ['categories', list], ContainsBodyStrings: ['bodyContains', list], ContainsHeaderStrings: ['headerContains', list],
  ContainsRecipientStrings: ['recipientContains', list], ContainsSenderStrings: ['senderContains', list],
  ContainsSubjectOrBodyStrings: ['bodyOrSubjectContains', list], ContainsSubjectStrings: ['subjectContains', list],
  FlaggedForAction: ['messageActionFlag', flagged], FromAddresses: ['fromAddresses', people], HasAttachments: ['hasAttachments', yes], Importance: ['importance', level],
  IsApprovalRequest: ['isApprovalRequest', yes], IsAutomaticForward: ['isAutomaticForward', yes], IsAutomaticReply: ['isAutomaticReply', yes], IsEncrypted: ['isEncrypted', yes],
  IsMeetingRequest: ['isMeetingRequest', yes], IsMeetingResponse: ['isMeetingResponse', yes], IsNDR: ['isNonDeliveryReport', yes], IsPermissionControlled: ['isPermissionControlled', yes],
  IsReadReceipt: ['isReadReceipt', yes], IsSigned: ['isSigned', yes], IsVoicemail: ['isVoicemail', yes], NotSentToMe: ['notSentToMe', yes], SentCcMe: ['sentCcMe', yes],
  SentOnlyToMe: ['sentOnlyToMe', yes], SentToAddresses: ['sentToAddresses', people], SentToMe: ['sentToMe', yes], SentToOrCcMe: ['sentToOrCcMe', yes],
  Sensitivity: ['sensitivity', level], WithinSizeRange: ['withinSizeRange', size],
};
const ACTIONS = {
  AssignCategories: ['assignCategories', list], CopyToFolder: ['copyToFolder', folder], Delete: ['delete', yes], ForwardAsAttachmentToRecipients: ['forwardAsAttachmentTo', people],
  ForwardToRecipients: ['forwardTo', people], MarkImportance: ['markImportance', level], MarkAsRead: ['markAsRead', yes], MoveToFolder: ['moveToFolder', folder],
  PermanentDelete: ['permanentDelete', yes], RedirectToRecipients: ['redirectTo', people], StopProcessingRules: ['stopProcessingRules', yes],
};

const present = (value) => value !== undefined && value !== null && value !== false && !(Array.isArray(value) && !value.length);
const parts = (name, table, values) => tag(name, null, Object.entries(table)
  .map(([own, [property, kind]]) => (present((values || {})[property]) ? kind.xml(`t:${own}`, values[property]) : '')).join(''));

/** A rule holds something this version does not know: EWS's word for it is "not supported". */
const strange = (values, table) => Object.entries(values || {})
  .some(([name, value]) => !name.startsWith('@') && present(value) && !Object.values(table).some(([property]) => property === name));

const unknown = (rule) => strange(rule.conditions, CONDITIONS) || strange(rule.exceptions, CONDITIONS) || strange(rule.actions, ACTIONS);

function ruleXml(rule) {
  const foreign = rule.isReadOnly || unknown(rule);
  return tag('t:Rule', null, text('t:RuleId', rule.id) + text('t:DisplayName', rule.displayName) + text('t:Priority', rule.sequence)
    + text('t:IsEnabled', Boolean(rule.isEnabled)) + text('t:IsNotSupported', Boolean(foreign)) + text('t:IsInError', Boolean(rule.hasError))
    + parts('t:Conditions', CONDITIONS, rule.conditions) + parts('t:Exceptions', CONDITIONS, rule.exceptions) + parts('t:Actions', ACTIONS, rule.actions));
}

const mailboxOf = (op) => op.value('MailboxSmtpAddress') || undefined;
const rulesOf = (ctx, mailbox) => `${ctx.base(mailbox)}/mailFolders/inbox/messageRules`;

async function getInboxRules(ctx, op) {
  const rows = await ctx.graph.list(rulesOf(ctx, mailboxOf(op)));
  rows.sort((a, b) => a.sequence - b.sequence);
  // Graph does not tell of Outlook's own copy of the rules.
  return ctx.single(text('m:OutlookRuleBlobExists', 'false') + (rows.length ? tag('m:InboxRules', null, rows.map(ruleXml).join('')) : ''));
}

const NOT_HERE = { ItemClasses: 'item classes', FromConnectedAccounts: 'connected accounts', MessageClassifications: 'message classifications', WithinDateRange: 'a date range', SendSMSAlertToRecipients: 'text message alerts', ServerReplyWithMessage: 'a reply by the server' };

async function values(element, table, ctx, prefix, problems) {
  const json = {};
  for (const child of element ? element.children : []) {
    const known = table[child.name];
    const field = `${prefix}${{ IsNDR: 'IsNonDeliveryReport', AssignCategories: 'Categories', MarkImportance: 'Importance' }[child.name] || child.name}`;
    try {
      if (!known) throw unsupported(`Microsoft Graph has no rules with ${NOT_HERE[child.name] || child.name}.`);
      json[known[0]] = await known[1].read(child, ctx);
    } catch (error) {
      if (!(error instanceof EwsError)) throw error;
      const code = error.rule || (error.unsupported ? 'UnsupportedRule' : error.code === 'ErrorFolderNotFound' ? 'FolderDoesNotExist' : 'InvalidValue');
      problems.push({ field, code, message: error.message, value: child.text.trim() });
    }
  }
  return json;
}

async function readRule(rule, ctx, problems) {
  return {
    displayName: rule.value('DisplayName') || '', sequence: Number(rule.value('Priority') || 1), isEnabled: rule.value('IsEnabled') !== 'false',
    conditions: await values(rule.get('Conditions'), CONDITIONS, ctx, 'Condition', problems),
    exceptions: await values(rule.get('Exceptions'), CONDITIONS, ctx, 'Exception', problems),
    actions: await values(rule.get('Actions'), ACTIONS, ctx, 'Action', problems),
  };
}

const errorXml = (operation, problems) => tag('t:RuleOperationError', null, text('t:OperationIndex', operation) + tag('t:ValidationErrors', null, problems.map((p) =>
  tag('t:Error', null, text('t:FieldURI', p.field) + text('t:ErrorCode', p.code) + text('t:ErrorMessage', p.message) + tag('t:FieldValue', null, text('x', p.value).slice(3, -4)))).join('')));
const refused = (ctx, message, operations) => [ctx.failure(new EwsError('ErrorInboxRulesValidationError', message), undefined,
  tag('m:RuleOperationErrors', null, operations.map(([n, problems]) => errorXml(n, problems)).join('')))];

async function updateInboxRules(ctx, op) {
  const base = rulesOf(ctx, mailboxOf(op));
  const operations = op.get('Operations').children;
  const now = operations.some((o) => o.name !== 'CreateRuleOperation') ? await ctx.graph.list(base) : [];
  // Everything is read and checked before the first change, as Exchange does.
  const plans = await pool(operations, async (operation) => {
    const problems = [];
    let before;
    const rule = operation.get('Rule');
    const id = operation.name === 'DeleteRuleOperation' ? operation.value('RuleId') : rule.value('RuleId');
    if (operation.name === 'CreateRuleOperation' && id) problems.push({ field: 'RuleId', code: 'CreateWithRuleId', message: 'A new rule cannot have an id.', value: id });
    if (operation.name !== 'CreateRuleOperation') {
      const old = now.find((r) => r.id === id);
      if (!old) problems.push({ field: 'RuleId', code: 'RuleNotFound', message: 'The rule does not exist.', value: id });
      else if (old.isReadOnly) problems.push({ field: 'IsNotSupported', code: 'UnsupportedRule', message: 'Microsoft Graph cannot change or delete this rule: it is read-only there.', value: id });
      else if (rule && unknown(old)) problems.push({ field: 'IsNotSupported', code: 'UnsupportedRule', message: 'The rule has a condition or an action that ewsgraph does not know, and that a change would lose.', value: id });
      before = old;
    }
    const json = rule ? await readRule(rule, ctx, problems) : null;
    if (json && !problems.length && !Object.keys(json.actions).length) problems.push({ field: 'Actions', code: 'MissingAction', message: 'The rule has no action.', value: '' });
    return { name: operation.name, id, json, before, problems };
  });
  const wrong = plans.map(({ problems }, n) => [n, problems]).filter(([, problems]) => problems.length);
  if (wrong.length) return refused(ctx, `The rules were not changed. ${wrong.map(([, problems]) => problems.map((p) => p.message).join(' ')).join(' ')}`, wrong);
  for (const [n, { name, id, json, before }] of plans.entries()) {
    try {
      const path = `${base}/${encodeURIComponent(id)}`;
      if (name === 'CreateRuleOperation') await ctx.graph.post(base, json);
      else if (name === 'DeleteRuleOperation') await ctx.graph.delete(path);
      else {
        const now = await ctx.graph.patch(path, json);
        // Microsoft does not say whether a part that is left out goes away: it must have.
        const left = ['conditions', 'exceptions', 'actions'].flatMap((part) => Object.keys((before || {})[part] || {})
          .filter((key) => json[part][key] === undefined && present(before[part][key]) && present(((now || {})[part] || {})[key])));
        if (left.length) throw new EwsError('ErrorInboxRulesValidationError', `Microsoft Graph changed the rule but kept what you removed from it (${left.join(', ')}). Delete the rule and create it again.`);
      }
    } catch (error) {
      if (!n) throw error;
      const { message } = toEwsError(error, lib.ServiceError);
      return refused(ctx, `The first ${n} of ${plans.length} rule changes were made; the next one failed: ${message}`,
        [[n, [{ field: 'RuleId', code: 'UnexpectedError', message, value: id }]]]);
    }
  }
  return ctx.single('');
}

module.exports = { getInboxRules, updateInboxRules };
