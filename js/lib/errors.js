'use strict';

/** An error the library reads as an EWS response: `code` is an EWS response code. */
class EwsError extends Error {
  constructor(code, message, extra = {}) {
    super(message);
    this.name = 'EwsError';
    this.code = code;
    Object.assign(this, extra);
  }
}

/** A non-2xx answer from Microsoft Graph. */
class GraphError extends Error {
  constructor(status, code, message, extra = {}) {
    super(message);
    this.name = 'GraphError';
    this.status = status;
    this.code = code;
    Object.assign(this, extra);
  }
}

const unsupported = (what, instead) =>
  new EwsError('ErrorInvalidOperation', `${what}${instead ? ` Instead: ${instead}` : ''}`, { unsupported: true });

const BY_STATUS = {
  400: 'ErrorInvalidRequest', 401: 'ErrorAccessDenied', 403: 'ErrorAccessDenied', 404: 'ErrorItemNotFound',
  409: 'ErrorIrresolvableConflict', 412: 'ErrorIrresolvableConflict', 413: 'ErrorMessageSizeExceeded',
  423: 'ErrorIrresolvableConflict', 429: 'ErrorServerBusy', 503: 'ErrorServerBusy',
};
const BY_CODE = {
  MailboxNotEnabledForRESTAPI: 'ErrorNonExistentMailbox',
  ResourceNotFound: 'ErrorNonExistentMailbox',
  Request_ResourceNotFound: 'ErrorNonExistentMailbox',
  ErrorInvalidUser: 'ErrorNonExistentMailbox',
};

/** The Microsoft Graph permission a request needs, from its address. */
function permissionFor(method = 'GET', url = '') {
  let path;
  try {
    path = new URL(url).pathname.replace(/^\/(v1\.0|beta)/, '');
  } catch {
    return null;
  }
  const own = path.replace(/^\/(me|users\/[^/]+)(?=\/)/, '');
  const write = method !== 'GET' ? 'ReadWrite' : 'Read';
  if (/\/(sendMail|send)$/.test(own)) return 'Mail.Send';
  if (/getSchedule$/.test(own)) return 'Calendars.Read';
  if (/^\/(events|calendars?)(\/|$)/.test(own)) return `Calendars.${write}`;
  if (/^\/mailFolders\/[^/]+\/messageRules/.test(own)) return `MailboxSettings.${write}`;
  if (/^\/mailFolders\/[^/]+\/userConfigurations/.test(own)) return `MailboxConfigItem.${write}`;
  if (/^\/(contacts|contactFolders|distributionLists)(\/|$)/.test(own)) return `Contacts.${write}`;
  if (/^\/(messages|mailFolders)(\/|$)/.test(own)) return `Mail.${write}`;
  if (/^\/mailboxSettings/.test(own)) return `MailboxSettings.${write}`;
  if (/^\/settings\/exchange/.test(own)) return 'User.Read.All';
  if (/^\/todo/.test(own)) return `Tasks.${write}`;
  if (/^\/groups/.test(own)) return 'GroupMember.Read.All';
  if (/^\/domains/.test(own)) return 'Domain.Read.All';
  if (/^\/places/.test(own)) return 'Place.Read.All';
  if (/^\/translateExchangeIds/.test(own)) return 'User.Read.All';
  if (/^\/users/.test(own)) return 'User.Read.All';
  return null;
}

/** Any error as an EwsError. `names` is the library's ServiceError enum: Graph's mail errors often
 * carry the EWS code itself. */
function toEwsError(error, names, { missing } = {}) {
  if (error instanceof EwsError) {
    if (names[error.code] === undefined) error.code = 'ErrorInternalServerError';
    return error;
  }
  if (!(error instanceof GraphError)) {
    return new EwsError('ErrorInternalServerError', error && error.message ? error.message : String(error), { cause: error });
  }
  let code = BY_CODE[error.code] || (names[error.code] !== undefined ? error.code : undefined)
    || BY_STATUS[error.status] || (error.status >= 500 ? 'ErrorInternalServerError' : 'ErrorInvalidRequest');
  if (missing && code === 'ErrorItemNotFound') code = missing;
  let message = error.message;
  const permission = error.status === 403 && permissionFor(error.method, error.url);
  if (permission) message += ` This call needs the Microsoft Graph permission ${permission} (with admin consent for an application).`;
  return new EwsError(code, message, { status: error.status, retryAfter: error.retryAfter, cause: error });
}

module.exports = { EwsError, GraphError, unsupported, toEwsError };
