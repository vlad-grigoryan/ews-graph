'use strict';
const ews = require('..');
const { FakeGraph } = require('./fake-graph');

require('../lib/license').state.checked = true; // no test may depend on the machine's license file

const token = (claims) => `h.${Buffer.from(JSON.stringify(claims)).toString('base64url')}.s`;
const USER = token({ scp: 'Mail.ReadWrite', exp: 4000000000 });
const APP = token({ roles: ['Mail.ReadWrite'], exp: 4000000000 });

/** A service on a fresh in-memory Graph. */
function start({ zone, credentials, settings, version } = {}) {
  const graph = new FakeGraph();
  const args = [version === undefined ? ews.ExchangeVersion.Exchange2013_SP1 : version];
  args.push(ews.TimeZoneInfo.FindSystemTimeZoneById(zone || 'UTC'));
  const service = new ews.ExchangeService(...args);
  service.Credentials = credentials || new ews.OAuthCredentials(USER);
  service.GraphSettings = { fetch: graph.fetch, wait: async () => {}, pollInterval: 10, ...settings };
  return { graph, service };
}

const all = (collection) => Array.from({ length: collection.Count }, (_, n) => collection._getItem(n));

/** Runs a call that has to fail; gives the ServiceError name and the message. */
async function failure(work) {
  try {
    await work();
  } catch (error) {
    const code = error.ErrorCode !== undefined ? error.ErrorCode : error.ResponseCode;
    return { code: ews.ServiceError[code], message: error.Message || error.message || '', error };
  }
  throw new Error('the call did not fail');
}

module.exports = { ews, start, all, failure, token, USER, APP };
