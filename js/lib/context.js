'use strict';
// One EWS request on its way to Graph: whose mailbox, which folder, which kind of item.
const { EwsError, GraphError, unsupported } = require('./errors');
const { toEws, toGraph, pathId, bareChangeKey } = require('./ids');
const { iana } = require('./time');
const { tag, text } = require('./xml');
const mapi = require('./mapi');

// EWS's distinguished folders that Graph's mailFolders has, by Graph's well-known name.
const MAIL = {
  inbox: 'inbox', drafts: 'drafts', sentitems: 'sentitems', deleteditems: 'deleteditems', outbox: 'outbox', junkemail: 'junkemail',
  msgfolderroot: 'msgfolderroot', root: 'msgfolderroot', archive: 'archive', conversationhistory: 'conversationhistory',
  searchfolders: 'searchfolders', syncissues: 'syncissues', conflicts: 'conflicts', localfailures: 'localfailures', serverfailures: 'serverfailures',
  recoverableitemsdeletions: 'recoverableitemsdeletions', scheduled: 'scheduled',
};
const OTHER = { calendar: 'events', contacts: 'contacts', tasks: 'tasks' };
const FOLDER_ELEMENTS = { messages: 't:Folder', events: 't:CalendarFolder', contacts: 't:ContactsFolder', tasks: 't:TasksFolder' };
const FOLDER_CLASSES = { messages: 'IPF.Note', events: 'IPF.Appointment', contacts: 'IPF.Contact', tasks: 'IPF.Task' };
const COLLECTIONS = { messages: 'mailFolders', events: 'calendars', contacts: 'contactFolders', tasks: 'todo/lists' };

/** A folder of one kind: `path` addresses it, `items` its items. */
class Folder {
  constructor(base, kind, key, mailbox, wellKnown) {
    this.kind = kind;
    this.key = key;
    this.mailbox = mailbox;
    this.wellKnown = wellKnown || null;
    this.root = wellKnown === 'msgfolderroot';
    this.path = kind === 'events' && wellKnown ? `${base}/calendar` : `${base}/${COLLECTIONS[kind]}/${encodeURIComponent(key)}`;
    this.items = `${this.path}/${kind}`;
    this.base = base;
  }
}

class Context {
  constructor({ graph, known, header, service, mailbox, appOnly, settings }) {
    this.graph = graph;
    this.known = known;
    this.service = service;
    this.mailbox = mailbox;
    this.appOnly = appOnly;
    this.settings = settings;
    const zone = header && header.find('TimeZoneContext');
    const definition = zone && zone.get('TimeZoneDefinition');
    this.zoneName = (definition && iana(definition.attrs.Id) && definition.attrs.Id) || this.serviceZone();
    this.zone = iana(this.zoneName) || 'UTC';
  }

  /** The program's time zone (service.TimeZone, the machine's unless it was set). */
  serviceZone() {
    const zone = this.service.TimeZone;
    for (const name of [zone && zone.Id, zone && zone.IanaId]) if (iana(name)) return name;
    return 'UTC';
  }

  /** The path of a mailbox: the one named, else the impersonated one, else the signed-in user's. */
  base(mailbox) {
    const owner = mailbox || this.mailbox;
    if (owner) return `/users/${encodeURIComponent(owner)}`;
    if (this.appOnly) {
      throw new EwsError('ErrorAccessDenied', 'This sign-in is an application, not a user, so the request has to say whose mailbox to open: '
        + "set service.ImpersonatedUserId = new ImpersonatedUserId(ConnectingIdType.SmtpAddress, 'user@example.com'), or pass mailbox to GraphCredentials.");
    }
    return '/me';
  }

  /** The folder a FolderId or DistinguishedFolderId element names. */
  async folder(element) {
    const box = element.get('Mailbox');
    const mailbox = box && box.value('EmailAddress');
    if (element.name === 'DistinguishedFolderId') return this.distinguished(element.attrs.Id, mailbox);
    if (element.name !== 'FolderId') throw new EwsError('ErrorInvalidFolderId', `${element.name} is not a folder id Microsoft Graph knows.`);
    return this.folderById(element.attrs.Id, mailbox);
  }

  distinguished(name, mailbox) {
    const id = String(name).toLowerCase();
    if (MAIL[id]) return new Folder(this.base(mailbox), 'messages', MAIL[id], mailbox, MAIL[id]);
    if (id === 'tasks') return this.tasks(mailbox);
    if (OTHER[id]) return new Folder(this.base(mailbox), OTHER[id], id, mailbox, id);
    throw new EwsError('ErrorFolderNotFound', /^archive/.test(id)
      ? 'Microsoft Graph has no access to the In-Place Archive mailbox.'
      : /publicfolders/.test(id) ? 'Microsoft Graph has no public folders.' : `Microsoft Graph has no folder "${name}".`);
  }

  async tasks(mailbox) {
    const base = this.base(mailbox);
    const lists = await this.graph.list(`${base}/todo/lists`);
    const list = lists.find((l) => l.wellknownListName === 'defaultList') || lists[0];
    if (!list) throw new EwsError('ErrorFolderNotFound', 'The mailbox has no task list.');
    return new Folder(base, 'tasks', list.id, mailbox, 'tasks');
  }

  /** Nothing in an id says what it is of: what was seen before, else Graph is asked. */
  async folderById(id, mailbox) {
    const known = this.known.get(id);
    const owner = mailbox || (known && known.mailbox);
    const base = this.base(owner);
    const make = (kind) => new Folder(base, kind, toGraph(id), owner);
    if (known && known.folder) return make(known.folder);
    for (const kind of ['messages', 'events', 'contacts']) {
      const folder = make(kind);
      if (await this.exists(folder.path, kind !== 'messages')) {
        this.known.set(id, { folder: kind, mailbox: owner });
        return folder;
      }
    }
    throw new EwsError('ErrorFolderNotFound', 'The specified folder could not be found in the store.');
  }

  /** Whether two owners are one mailbox, also when the signed-in user is meant by one and named by the other. */
  async sameMailbox(a, b) {
    const [one, two] = [a, b].map((owner) => String(owner || this.mailbox || '').toLowerCase());
    if (one === two) return true;
    if ((one && two) || this.appOnly) return false;
    try {
      const me = await this.graph.get('/me', { $select: 'id,mail,userPrincipalName' });
      return [me.id, me.mail, me.userPrincipalName].some((own) => own && own.toLowerCase() === (one || two));
    } catch (error) {
      if (error instanceof GraphError && error.status === 403) return false;
      throw error;
    }
  }

  /** Whether a folder is one of the mailbox's own, by its id too. */
  async is(folder, name) {
    if (folder.wellKnown) return folder.wellKnown === name;
    if (folder.kind !== 'messages') return false;
    const { id } = await this.graph.get(`${folder.base}/mailFolders/${name}`, { $select: 'id' });
    return id === folder.key;
  }

  /** `optional`: no permission counts as "not there" (an app with mail permissions only). */
  async exists(path, optional) {
    try {
      await this.graph.get(path, { $select: 'id' });
      return true;
    } catch (error) {
      if (error instanceof GraphError && (error.status === 404 || error.status === 400 || (optional && error.status === 403))) return false;
      throw error;
    }
  }

  learn(row, kind, folder) {
    this.known.set(row.id, { kind, mailbox: folder ? folder.mailbox : undefined });
    if (row.parentFolderId) this.known.set(row.parentFolderId, { folder: kind, mailbox: folder ? folder.mailbox : undefined });
  }

  /** {id, kind, path, mailbox, changeKey} of an ItemId element (occurrence ids are for events.js). */
  async item(element) {
    if (element.name !== 'ItemId' && element.name !== 'ReferenceItemId' && element.name !== 'ParentItemId') {
      throw new EwsError('ErrorInvalidIdMalformed', `${element.name} cannot be used here.`);
    }
    return this.itemById(element.attrs.Id, element.attrs.ChangeKey);
  }

  at(id, kind, mailbox, more) {
    if (kind === 'tasks') {
      const [list, task] = splitTask(id);
      return { id, kind, mailbox, path: `${this.base(mailbox)}/todo/lists/${pathId(list)}/tasks/${pathId(task)}`, list: toGraph(list), ...more };
    }
    return { id, kind, mailbox, path: `${this.base(mailbox)}/${kind === 'groups' ? 'distributionLists' : kind}/${pathId(id)}`, ...more };
  }

  async itemById(id, changeKey) {
    if (!id) throw new EwsError('ErrorInvalidIdEmpty', 'The item id is empty.');
    if (id.startsWith(TASK)) return this.at(id, 'tasks', undefined, { changeKey });
    const known = this.known.get(id);
    if (known && known.kind) return this.at(id, known.kind, known.mailbox, { changeKey });
    for (const kind of ['messages', 'events', 'contacts', 'groups']) {
      const item = this.at(id, kind, undefined, { changeKey });
      if (await this.exists(item.path, kind !== 'messages')) {
        this.known.set(id, { kind });
        return item;
      }
    }
    throw new EwsError('ErrorItemNotFound', 'The specified object was not found in the store. If it is in another mailbox, set service.ImpersonatedUserId to that mailbox.');
  }

  /** ConflictResolution="NeverOverwrite": the item must still be the one the program read. */
  async unchanged(item) {
    if (!item.changeKey || item.kind === 'tasks') return;
    const now = await this.graph.get(item.path, { $select: 'id,changeKey' });
    if (bareChangeKey(now.changeKey) !== bareChangeKey(item.changeKey)) {
      throw new EwsError('ErrorIrresolvableConflict', 'The item was changed by someone else since it was read.');
    }
  }
}

// A To Do task's id means nothing without its list's.
const TASK = 'todo:';
const taskId = (list, id) => `${TASK}${list}:${id}`;
const splitTask = (id) => id.slice(TASK.length).split(':');

const FOLDER_CLASS = 'String 0x3613';

/** A folder row of Graph as XML; `more` is what the row does not hold (permissions...). */
function folderXml(row, kind, more = '') {
  const name = row.displayName !== undefined ? row.displayName : row.name;
  const search = /mailSearchFolder$/.test(row['@odata.type'] || '');
  return tag(search ? 't:SearchFolder' : FOLDER_ELEMENTS[kind], null, folderId(row, kind)
    + (row.parentFolderId ? tag('t:ParentFolderId', { Id: toEws(row.parentFolderId) }) : '')
    + text('t:FolderClass', mapi.read(row, FOLDER_CLASS) || FOLDER_CLASSES[kind]) + text('t:DisplayName', name)
    + text('t:TotalCount', row.totalItemCount) + text('t:ChildFolderCount', row.childFolderCount !== undefined ? row.childFolderCount : 0)
    + (kind === 'messages' ? text('t:UnreadCount', row.unreadItemCount) : '')
    + (search && row.sourceFolderIds ? tag('t:SearchParameters', { Traversal: row.includeNestedFolders ? 'Deep' : 'Shallow' },
      tag('t:BaseFolderIds', null, row.sourceFolderIds.map((id) => tag('t:FolderId', { Id: toEws(id) })).join(''))) : '') + more);
}

const folderId = (row, kind) => tag('t:FolderId', { Id: kind === 'tasks' ? row.id : toEws(row.id), ChangeKey: row.changeKey });

module.exports = { Context, Folder, folderXml, folderId, FOLDER_CLASSES, FOLDER_CLASS, taskId, splitTask, unsupported };
