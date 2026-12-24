'use strict';
// Autodiscover's GetUserSettings and GetDomainSettings. Exchange Online has one address for everyone;
// the user's own settings come from the directory.
const { GraphError } = require('./errors');
const { tag, text } = require('./xml');
const { pool } = require('./graph');

const EWS_URLS = {
  global: 'https://outlook.office365.com/EWS/Exchange.asmx', usgov: 'https://outlook.office365.us/EWS/Exchange.asmx',
  dod: 'https://webmail.apps.mil/EWS/Exchange.asmx', china: 'https://partner.outlook.cn/EWS/Exchange.asmx',
};

function common(cloud) {
  const url = EWS_URLS[cloud];
  const host = new URL(url).hostname;
  return {
    ExternalEwsUrl: url, InternalEwsUrl: url, ExternalEwsVersion: '15.20.0000.000', EwsSupportedSchemas: 'Exchange2007, Exchange2007_SP1, Exchange2010, Exchange2010_SP1, Exchange2010_SP2, Exchange2013, Exchange2013_SP1, Exchange2015, Exchange2016',
    CasVersion: '15.20.0000.000', ExternalMailboxServer: host, InternalMailboxServer: host, ExternalMailboxServerRequiresSSL: 'True',
    ExternalWebClientUrls: undefined, MobileMailboxPolicy: undefined,
  };
}

const error = (code, message) => text('a:ErrorCode', code) + text('a:ErrorMessage', message);
const settingsXml = (outer, inner, type, values) => tag(outer, null, values.map(([name, value]) => `<a:${inner} i:type="${type}">${text('a:Name', name)}${text('a:Value', value)}</a:${inner}>`).join(''));
const missing = (outer, inner, names) => (names.length ? tag(outer, null, names.map((name) => tag(inner, null, text('a:ErrorCode', 'SettingIsNotAvailable')
  + text('a:ErrorMessage', 'Microsoft Graph does not have this setting.') + text('a:SettingName', name))).join('')) : '');

async function userSettings(ctx, address, cloud, names) {
  const values = { ...common(cloud), AutoDiscoverSMTPAddress: address };
  if (names.some((name) => /^User(DisplayName|DeploymentId)$|^AutoDiscoverSMTPAddress$/.test(name))) {
    try {
      const user = await ctx.graph.get(`/users/${encodeURIComponent(address)}`, { $select: 'id,displayName,mail' });
      values.UserDisplayName = user.displayName;
      if (user.mail) values.AutoDiscoverSMTPAddress = user.mail;
    } catch (failure) {
      if (!(failure instanceof GraphError) || ![403, 404].includes(failure.status)) throw failure;
      if (failure.status === 404) return error('InvalidUser', `The e-mail address '${address}' was not found.`);
    }
  }
  const has = names.filter((name) => values[name] !== undefined && values[name] !== null);
  return error('NoError', 'No error.') + missing('a:UserSettingErrors', 'a:UserSettingError', names.filter((name) => !has.includes(name)))
    + settingsXml('a:UserSettings', 'UserSetting', 'StringSetting', has.map((name) => [name, values[name]]));
}

async function getUserSettings(ctx, op, cloud) {
  const request = op.get('Request');
  const names = request.get('RequestedSettings').children.map((e) => e.text);
  const users = await pool(request.get('Users').children, (user) => userSettings(ctx, user.value('Mailbox'), cloud, names));
  return tag('a:GetUserSettingsResponseMessage', null, tag('a:Response', null, error('NoError', 'No error.')
    + tag('a:UserResponses', null, users.map((xml) => tag('a:UserResponse', null, xml)).join(''))));
}

async function getDomainSettings(ctx, op, cloud) {
  const request = op.get('Request');
  const names = request.get('RequestedSettings').children.map((e) => e.text);
  const values = common(cloud);
  const has = names.filter((name) => values[name]);
  const domains = request.get('Domains').children.map(() => tag('a:DomainResponse', null, error('NoError', 'No error.')
    + missing('a:DomainSettingErrors', 'a:DomainSettingError', names.filter((name) => !has.includes(name)))
    + settingsXml('a:DomainSettings', 'DomainSetting', 'DomainStringSetting', has.map((name) => [name, values[name]]))));
  return tag('a:GetDomainSettingsResponseMessage', null, tag('a:Response', null, error('NoError', 'No error.') + tag('a:DomainResponses', null, domains.join(''))));
}

module.exports = { getUserSettings, getDomainSettings, EWS_URLS };
