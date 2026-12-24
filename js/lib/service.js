'use strict';
const lib = require('ews-javascript-api');
const { GraphAdapter } = require('./adapter');
const { accept, cloudOf, GraphCredentials } = require('./credentials');
const { EWS_URLS } = require('./autodiscover');
const { repair, OURS } = require('./writer');

repair();

const adapters = new WeakMap();
const adapterOf = (service) => {
  if (!adapters.has(service)) adapters.set(service, new GraphAdapter(service));
  return adapters.get(service);
};

/** The parts both services share. */
const onGraph = (Base) => class extends Base {
  get [OURS]() { return true; }

  /** Every request goes to Microsoft Graph; an XHR provider meant for Exchange has nothing to do here. */
  get XHRApi() { return adapterOf(this); }

  set XHRApi(_) { /* kept so that programs which set one go on working */ }

  get Credentials() { return super.Credentials; }

  set Credentials(value) { super.Credentials = accept(value); }

  /** Settings of ewsgraph itself: mailbox, pollInterval, timeout, retries, baseUrl, fetch. */
  get GraphSettings() { return adapterOf(this).settings; }

  set GraphSettings(value) {
    const { settings } = adapterOf(this);
    for (const [name, setting] of Object.entries(value || {})) {
      if (!(name in settings)) throw new TypeError(`GraphSettings has no "${name}". It has: ${Object.keys(settings).join(', ')}.`);
      settings[name] = setting;
    }
  }
};

class ExchangeService extends onGraph(lib.ExchangeService) {
  constructor(...args) {
    super(...args);
    if (!this.Url) this.Url = new lib.Uri(EWS_URLS.global);
  }

  /** Exchange Online has one address, so there is nothing to look up. */
  async AutodiscoverUrl() { this.Url = new lib.Uri(EWS_URLS[cloudOf(this.Url && this.Url.ToString())]); }
}

class AutodiscoverService extends onGraph(lib.AutodiscoverService) {
  constructor(...args) {
    super(...args);
    if (!this.Url) this.Url = new lib.Uri('https://autodiscover-s.outlook.com/autodiscover/autodiscover.svc');
  }
}

module.exports = { ExchangeService, AutodiscoverService, GraphCredentials };
