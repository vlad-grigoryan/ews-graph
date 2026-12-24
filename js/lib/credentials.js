'use strict';
const lib = require('ews-javascript-api');
const { EwsError } = require('./errors');

const CLOUDS = {
  global: { graph: 'https://graph.microsoft.com', login: 'https://login.microsoftonline.com' },
  usgov: { graph: 'https://graph.microsoft.us', login: 'https://login.microsoftonline.us' },
  dod: { graph: 'https://dod-graph.microsoft.us', login: 'https://login.microsoftonline.us' },
  china: { graph: 'https://microsoftgraph.chinacloudapi.cn', login: 'https://login.chinacloudapi.cn' },
};

/** The cloud an Exchange or Graph address belongs to. */
function cloudOf(url) {
  let host = '';
  try {
    host = new URL(String(url)).hostname.toLowerCase();
  } catch { /* no address yet */ }
  if (host === 'dod-graph.microsoft.us' || host.endsWith('apps.mil')) return 'dod';
  if (host.endsWith('.us')) return 'usgov';
  if (host.endsWith('.cn')) return 'china';
  return 'global';
}

/** The claims of an access token, {} when it is not one that can be read. */
function claims(token) {
  try {
    return JSON.parse(Buffer.from(token.split('.')[1], 'base64url').toString('utf8'));
  } catch {
    return {};
  }
}

/**
 * How ewsgraph signs in to Microsoft Graph. One of:
 *
 *   new GraphCredentials({ tenantId, clientId, clientSecret })
 *   new GraphCredentials({ tenantId, clientId, certificate: { privateKey, thumbprintSha256 } })
 *   new GraphCredentials({ getToken: async (scope) => accessToken })   // your own MSAL, @azure/identity...
 *
 * `mailbox` is the mailbox to open when the service has no ImpersonatedUserId.
 */
class GraphCredentials extends lib.ExchangeCredentials {
  constructor(options) {
    super();
    const { tenantId, clientId, clientSecret, certificate, getToken, mailbox, cloud } = options || {};
    if (typeof getToken !== 'function' && !(tenantId && clientId && (clientSecret || certificate))) {
      throw new TypeError('GraphCredentials needs tenantId, clientId and clientSecret (or certificate), or getToken.');
    }
    if (cloud && !CLOUDS[cloud]) throw new TypeError(`cloud must be one of ${Object.keys(CLOUDS).join(', ')}`);
    this.mailbox = mailbox || null;
    this.cloud = cloud || null;
    // Not a property of the object, so that logging the credentials does not print the secret.
    Object.defineProperty(this, 'signIn', { value: { tenantId, clientId, clientSecret, certificate, getToken }, enumerable: false });
    Object.defineProperty(this, 'app', { value: null, writable: true, enumerable: false });
  }

  /** The library adds its Authorization header here; Graph requests get theirs from `token`. */
  PrepareWebRequest() {}

  async token(cloud, refresh) {
    const { graph, login } = CLOUDS[this.cloud || cloud];
    const scope = `${graph}/.default`;
    const { tenantId, clientId, clientSecret, certificate, getToken } = this.signIn;
    if (getToken) {
      const answer = await getToken(scope, { forceRefresh: refresh });
      const token = answer && typeof answer === 'object' ? answer.token || answer.accessToken : answer;
      if (!token) throw new EwsError('ErrorAccessDenied', 'getToken gave no access token.');
      return String(token).replace(/^Bearer\s+/i, '');
    }
    if (!this.app) {
      const { ConfidentialClientApplication } = require('@azure/msal-node');
      this.app = new ConfidentialClientApplication({
        auth: { clientId, authority: `${login}/${tenantId}`, clientSecret, clientCertificate: certificate },
      });
    }
    try {
      const answer = await this.app.acquireTokenByClientCredential({ scopes: [scope], skipCache: refresh });
      return answer.accessToken;
    } catch (error) {
      throw new EwsError('ErrorAccessDenied', `Sign-in to Microsoft Entra ID failed: ${error.message}`, { cause: error });
    }
  }
}

const HOW = 'Set service.Credentials = new GraphCredentials({ tenantId, clientId, clientSecret }), with Microsoft Graph '
  + 'permissions on the app registration.';

/** The function that gives access tokens for whatever the program assigned to service.Credentials. */
function tokenSource(credentials, cloud) {
  if (credentials instanceof GraphCredentials) return ({ refresh }) => credentials.token(cloud, refresh);
  if (credentials instanceof lib.OAuthCredentials) {
    return async () => {
      const token = credentials.token.replace(/^Bearer\s+/i, '');
      const { aud } = claims(token);
      if (aud && /outlook\.office|00000002-0000-0ff1-ce00-000000000000|\/ews/i.test(String(aud))) {
        throw new EwsError('ErrorAccessDenied', `This access token is for Exchange (${aud}), not for Microsoft Graph. Ask for `
          + `the scope ${CLOUDS[cloud].graph}/.default instead of the outlook.office365.com one, or use GraphCredentials.`);
      }
      return token;
    };
  }
  if (!credentials) return async () => { throw new EwsError('ErrorAccessDenied', `The service has no credentials. ${HOW}`); };
  return async () => {
    throw new EwsError('ErrorAccessDenied', `Microsoft Graph has no sign-in with a user name and password. ${HOW}`);
  };
}

/** What a program may assign: an @azure/identity credential becomes GraphCredentials. */
function accept(value) {
  if (value && typeof value.getToken === 'function' && !(value instanceof lib.ExchangeCredentials)) {
    return new GraphCredentials({ getToken: (scope) => value.getToken(scope) });
  }
  return value;
}

module.exports = { CLOUDS, GraphCredentials, cloudOf, claims, tokenSource, accept };
