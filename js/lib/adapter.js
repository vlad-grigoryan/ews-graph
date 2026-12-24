'use strict';
// Stands where ews-javascript-api has its HTTP client: takes the SOAP request the library wrote, does
// it on Microsoft Graph, and gives back the SOAP response the library reads.
const lib = require('ews-javascript-api');
const { parse, tag, text } = require('./xml');
const { EwsError, toEwsError, unsupported } = require('./errors');
const { GraphClient, pool, sleep } = require('./graph');
const { CLOUDS, cloudOf, claims, tokenSource, GraphCredentials } = require('./credentials');
const { Context } = require('./context');
const { Known } = require('./ids');
const { OURS } = require('./writer');
const find = require('./find');
const items = require('./items');
const folders = require('./folders');
const attachments = require('./attachments');
const directory = require('./directory');
const availability = require('./availability');
const sync = require('./sync');
const subscriptions = require('./subscriptions');
const autodiscover = require('./autodiscover');
const rules = require('./rules');
const delegates = require('./delegates');
const conversations = require('./conversations');
const configurations = require('./configurations');
const license = require('./license');

const HANDLERS = {
  FindItem: find.findItem, GetItem: find.getItem, FindFolder: find.findFolder, GetFolder: find.getFolder,
  FindConversation: find.findConversation, GetConversationItems: find.getConversationItems,
  CreateItem: items.createItem, UpdateItem: items.updateItem, SendItem: items.sendItem, DeleteItem: items.deleteItem,
  MoveItem: items.moveItem, CopyItem: items.copyItem,
  CreateFolder: folders.createFolder, UpdateFolder: folders.updateFolder, DeleteFolder: folders.deleteFolder, EmptyFolder: folders.emptyFolder,
  MoveFolder: folders.moveFolder, CopyFolder: folders.copyFolder, MarkAllItemsAsRead: folders.markAllItemsAsRead,
  CreateAttachment: attachments.createAttachment, GetAttachment: attachments.getAttachment, DeleteAttachment: attachments.deleteAttachment,
  ResolveNames: directory.resolveNames, ExpandDL: directory.expandDL, GetRoomLists: directory.getRoomLists, GetRooms: directory.getRooms,
  ConvertId: directory.convertId, GetServerTimeZones: directory.getServerTimeZones,
  GetUserAvailability: availability.getUserAvailability, GetUserOofSettings: availability.getUserOofSettings, SetUserOofSettings: availability.setUserOofSettings,
  SyncFolderItems: sync.syncFolderItems, SyncFolderHierarchy: sync.syncFolderHierarchy,
  GetInboxRules: rules.getInboxRules, UpdateInboxRules: rules.updateInboxRules,
  GetDelegate: delegates.getDelegate, AddDelegate: delegates.addDelegate, UpdateDelegate: delegates.updateDelegate, RemoveDelegate: delegates.removeDelegate,
  ApplyConversationAction: conversations.applyConversationAction, MarkAsJunk: conversations.markAsJunk, GetPasswordExpirationDate: directory.getPasswordExpirationDate,
  GetUserConfiguration: configurations.getUserConfiguration, CreateUserConfiguration: configurations.createUserConfiguration,
  UpdateUserConfiguration: configurations.updateUserConfiguration, DeleteUserConfiguration: configurations.deleteUserConfiguration,
  Subscribe: subscriptions.subscribe, Unsubscribe: subscriptions.unsubscribe, GetEvents: subscriptions.getEvents,
};
const AUTODISCOVER = { GetUserSettingsRequestMessage: autodiscover.getUserSettings, GetDomainSettingsRequestMessage: autodiscover.getDomainSettings };
const DIRECT = new Set(['FindConversation', 'GetRoomLists', 'GetRooms', 'GetInboxRules', 'UpdateInboxRules', 'GetDelegate', 'AddDelegate', 'UpdateDelegate', 'RemoveDelegate', 'GetPasswordExpirationDate']); // the response is itself the message
const BARE = new Set(['GetUserAvailability', 'GetUserOofSettings', 'SetUserOofSettings']); // it has parts of its own
const ABOUT_FOLDERS = /Folder|^FindItem$|^FindConversation$|^Subscribe$/;

const NOT_ON_GRAPH = {
  ArchiveItem: 'the In-Place Archive mailbox', SearchMailboxes: 'EWS eDiscovery searches', GetSearchableMailboxes: 'EWS eDiscovery searches',
  GetDiscoverySearchConfiguration: 'EWS eDiscovery searches', GetHoldOnMailboxes: 'EWS mailbox holds', SetHoldOnMailboxes: 'EWS mailbox holds',
  GetNonIndexableItemStatistics: 'EWS eDiscovery searches', GetNonIndexableItemDetails: 'EWS eDiscovery searches', GetUserRetentionPolicyTags: 'retention tags of a mailbox',
  GetClientAccessToken: 'tokens for Office add-ins', GetAppManifests: 'Office add-ins of a mailbox', InstallApp: 'Office add-ins of a mailbox', UninstallApp: 'Office add-ins of a mailbox',
  DisableApp: 'Office add-ins of a mailbox', GetAppMarketplaceUrl: 'Office add-ins of a mailbox', PlayOnPhone: 'Unified Messaging', GetPhoneCall: 'Unified Messaging', DisconnectPhoneCall: 'Unified Messaging',
};

const NAMESPACES = 'xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages" xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types" '
  + 'xmlns:a="http://schemas.microsoft.com/exchange/2010/Autodiscover" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:i="http://www.w3.org/2001/XMLSchema-instance"';
const SERVER = 'MajorVersion="15" MinorVersion="20" MajorBuildNumber="0" MinorBuildNumber="0" Version="V2018_01_08"';
const envelope = (body) => `<?xml version="1.0" encoding="utf-8"?><s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/" ${NAMESPACES}><s:Header><t:ServerVersionInfo ${SERVER}/></s:Header><s:Body>${body}</s:Body></s:Envelope>`;
const autodiscoverEnvelope = (body) => `<?xml version="1.0" encoding="utf-8"?><s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/" ${NAMESPACES}><s:Header><a:ServerVersionInfo>`
  + `<a:MajorVersion>15</a:MajorVersion><a:MinorVersion>20</a:MinorVersion><a:MajorBuildNumber>0</a:MajorBuildNumber><a:MinorBuildNumber>0</a:MinorBuildNumber><a:Version>Exchange2015</a:Version></a:ServerVersionInfo></s:Header><s:Body>${body}</s:Body></s:Envelope>`;
// The library cuts a stream at these two words, without a prefix.
const chunk = (messages) => `<Envelope xmlns="http://schemas.xmlsoap.org/soap/envelope/" ${NAMESPACES}><Body><m:GetStreamingEventsResponse><m:ResponseMessages>${messages}</m:ResponseMessages></m:GetStreamingEventsResponse></Body></Envelope>`;

const fault = ({ code, message, retryAfter }) => envelope(`<s:Fault><faultcode>t:${code}</faultcode><faultstring>${text('x', message).slice(3, -4)}</faultstring><detail>`
  + `<e:ResponseCode xmlns:e="http://schemas.microsoft.com/exchange/services/2006/errors">${code}</e:ResponseCode>`
  + `<e:Message xmlns:e="http://schemas.microsoft.com/exchange/services/2006/errors">${text('x', message).slice(3, -4)}</e:Message>`
  + `${retryAfter ? `<t:MessageXml><t:Value Name="BackOffMilliseconds">${Math.round(retryAfter)}</t:Value></t:MessageXml>` : ''}</detail></s:Fault>`);

const response = (status, responseText) => ({
  status, statusText: status === 200 ? 'OK' : 'Internal Server Error', response: responseText, responseText,
  getAllResponseHeaders: () => 'content-type: text/xml; charset=utf-8\r\n',
  getResponseHeader: (name) => (/^content-type$/i.test(name) ? 'text/xml; charset=utf-8' : null),
});

const known = new Known();

const DEFAULTS = { baseUrl: null, fetch: null, timeout: null, retries: 5, wait: sleep, pollInterval: 30000, mailbox: null };

class GraphAdapter {
  constructor(service) {
    this.service = service;
    this.settings = { ...DEFAULTS };
    this.streams = new Map();
    this.closing = null; // the streaming request being closed, see writer.js
    this.client = null;
  }

  get apiName() { return 'ewsgraph'; }

  /** The Graph client for the service's credentials as they are now. */
  connection() {
    const credentials = this.service.Credentials;
    const cloud = (credentials instanceof GraphCredentials && credentials.cloud) || cloudOf(this.service.Url && this.service.Url.ToString());
    const { baseUrl, fetch, retries, wait } = this.settings;
    const timeout = this.settings.timeout || this.service.Timeout || 100000;
    const made = this.client;
    const inputs = [credentials, cloud, baseUrl, fetch, retries, wait, timeout];
    if (made && made.inputs.every((value, n) => value === inputs[n])) return made;
    const source = tokenSource(credentials, cloud);
    let held = null;
    const token = async ({ refresh } = {}) => {
      if (!held || refresh || held.until < Date.now() || held.source !== (credentials && credentials.token)) {
        const value = await source({ refresh });
        const { exp } = claims(value);
        held = { value, until: exp ? exp * 1000 - 300000 : 0, source: credentials && credentials.token };
      }
      return held.value;
    };
    const graph = new GraphClient({ token, baseUrl: baseUrl || `${CLOUDS[cloud].graph}/v1.0`, fetch, retries, wait, timeout });
    this.client = { inputs, graph, token, cloud };
    return this.client;
  }

  async context(document) {
    const { graph, token, cloud } = this.connection();
    const envelopeElement = document.get('Envelope');
    const header = envelopeElement.get('Header');
    const op = envelopeElement.get('Body').children[0];
    const name = op.name.replace(/Request$/, '');
    const { roles, scp, idtyp, tid } = claims(await token());
    const credentials = this.service.Credentials;
    license.check([tid, credentials instanceof GraphCredentials && credentials.signIn.tenantId], { fetch: this.settings.fetch });
    const context = new Context({
      graph, known, header, service: this.service, settings: this.settings,
      mailbox: impersonated(header) || (credentials && credentials.mailbox) || this.settings.mailbox || null,
      appOnly: idtyp === 'app' || Boolean(roles && !scp),
    });
    const element = DIRECT.has(name) ? `m:${name}Response` : `m:${name}ResponseMessage`;
    const missing = ABOUT_FOLDERS.test(name) ? 'ErrorFolderNotFound' : undefined;
    Object.assign(context, {
      success: (content, as = element) => tag(as, { ResponseClass: 'Success' }, text('m:ResponseCode', 'NoError') + content),
      warning: (code, message, content) => [tag(element, { ResponseClass: 'Warning' }, text('m:MessageText', message) + text('m:ResponseCode', code) + text('m:DescriptiveLinkKey', 0) + content)],
      failure: (error, as = element, content = '') => {
        const { code, message, retryAfter } = toEwsError(error, lib.ServiceError, { missing });
        return tag(as, { ResponseClass: 'Error' }, text('m:MessageText', message) + text('m:ResponseCode', code) + text('m:DescriptiveLinkKey', 0)
          + (retryAfter ? tag('m:MessageXml', null, text('t:Value', Math.round(retryAfter), { Name: 'BackOffMilliseconds' })) : '') + content);
      },
      single: (content) => [context.success(content)],
      bare: (content) => content,
      each: (elements, work) => pool(elements, async (entry) => {
        try {
          return context.success(await work(entry));
        } catch (error) {
          return context.failure(error);
        }
      }),
    });
    return { context, op, name, cloud };
  }

  async xhr(options) {
    try {
      return response(200, await this.answer(options));
    } catch (error) {
      const problem = toEwsError(error, lib.ServiceError);
      throw Object.assign(response(500, fault(problem)), { message: problem.message, cause: error });
    }
  }

  async answer(options) {
    const { context, op, name, cloud } = await this.context(parse(options.data));
    if (AUTODISCOVER[op.name]) return autodiscoverEnvelope(await AUTODISCOVER[op.name](context, op, cloud));
    const handler = HANDLERS[name];
    if (!handler) throw unsupported(`${name} is not supported: Microsoft Graph has no ${NOT_ON_GRAPH[name] || 'such operation'}.`);
    if (BARE.has(name)) return envelope(tag(`m:${name}Response`, null, await handler(context, op)));
    let messages;
    try {
      messages = await handler(context, op);
    } catch (error) {
      messages = [context.failure(error)];
    }
    if (DIRECT.has(name)) return envelope(messages.join(''));
    return envelope(tag(`m:${name}Response`, null, tag('m:ResponseMessages', null, messages.join(''))));
  }

  /** GetStreamingEvents: `progress` is called for every event of the connection. */
  async xhrStream(options, progress) {
    let stream;
    try {
      const { context, op } = await this.context(parse(options.data));
      const emit = (message) => progress({ type: 'data', data: chunk(message) });
      stream = new subscriptions.Stream(context, op, emit);
    } catch (error) {
      const problem = toEwsError(error, lib.ServiceError);
      throw Object.assign(response(500, fault(problem)), { message: problem.message });
    }
    const key = options[OURS] || stream;
    this.streams.set(key, stream);
    progress({ type: 'header', headers: { 'content-type': 'text/xml' } });
    stream.run()
      .then(() => { if (!stream.closed) progress({ type: 'end' }); }, (error) => { if (!stream.closed) progress({ type: 'error', error }); })
      .finally(() => { this.streams.delete(key); });
    return response(200, '');
  }

  disconnect() {
    const one = this.closing && this.streams.get(this.closing);
    for (const stream of one ? [one] : [...this.streams.values()]) stream.close();
  }
}

/** The mailbox of an ExchangeImpersonation header. */
function impersonated(header) {
  const sid = header && header.find('ConnectingSID');
  const who = sid && sid.children[0];
  if (!who) return null;
  if (who.name === 'SID') throw new EwsError('ErrorImpersonationFailed', 'Microsoft Graph does not find a mailbox by its SID. Use ConnectingIdType.SmtpAddress or PrincipalName.');
  return who.text;
}

module.exports = { GraphAdapter };
