'use strict';
const { GraphError, EwsError } = require('./errors');
const { version } = require('../package.json');

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const PER_MAILBOX = 4; // Outlook's limit of requests at once for one app and mailbox
const CHUNK = 12 * 320 * 1024; // upload sessions take multiples of 320 KiB, under 4 MB
// Only these may be sent again after an answer that leaves it open whether Graph acted: a second PATCH of
// a meeting mails its attendees twice.
const safe = (method, url) => method === 'GET' || /\/(getSchedule|translateExchangeIds)$/.test(url);
const UNSURE = ' It may have been carried out: check before you repeat it.';
const GONE = new Set([401, 403, 404, 410]);

function query(params) {
  const parts = [];
  for (const [key, value] of Object.entries(params || {})) {
    if (value !== undefined && value !== null && value !== '') {
      parts.push(`${encodeURIComponent(key).replace(/%24/g, '$')}=${encodeURIComponent(value)}`);
    }
  }
  return parts.length ? `?${parts.join('&')}` : '';
}

const COPY_UNSURE = 'The copy may or may not be in the folder: look before you try again. The original was not touched.';

/** Sends requests to Microsoft Graph: token, limits, retries, pages, uploads. */
class GraphClient {
  constructor({ token, baseUrl, fetch, timeout = 100000, retries = 5, wait = sleep }) {
    this.token = token; // async ({refresh}) => access token
    this.baseUrl = baseUrl.replace(/\/+$/, '');
    this.fetch = fetch || globalThis.fetch;
    this.timeout = timeout;
    this.retries = retries;
    this.wait = wait;
    this.lanes = new Map();
    this.skew = null;
  }

  /** The address of Graph's beta version, for the few things that are nowhere else. */
  get beta() { return this.baseUrl.replace(/\/v1\.0$/, '/beta'); }

  /** The time by Graph's clock, as its last answer gave it. */
  now() { return Date.now() + (this.skew || 0); }

  /** One request. `path` starts with "/", or is a link Graph gave. Returns {status, headers, json|buffer}. */
  async send(method, path, { params, json, body, headers, as = 'json' } = {}) {
    const url = `${path.startsWith('/') ? `${this.baseUrl}${path}` : this.own(path)}${query(params)}`;
    const lane = /\/(?:v1\.0|beta)\/(users\/[^/?]+|me)(?:[/?]|$)/i.exec(url);
    return this.queued(lane ? lane[1].toLowerCase() : '', async () => {
      const all = { Accept: 'application/json', 'User-Agent': `ewsgraph-js/${version}`, ...headers };
      if (json !== undefined) all['Content-Type'] = 'application/json';
      return this.attempt(method, url, all, json !== undefined ? JSON.stringify(json) : body, as);
    });
  }

  /** A link from an answer goes out with the token only when it leads back to Graph. */
  own(link) {
    if (new URL(link).origin !== new URL(this.baseUrl).origin) {
      throw new EwsError('ErrorInvalidRequest', 'Microsoft Graph sent a link to another host; it was not followed.');
    }
    return link;
  }

  async attempt(method, url, headers, body, as) {
    let refreshed = false;
    for (let tries = 0; ; tries += 1) {
      const token = await this.token({ refresh: refreshed }).catch((error) => { error.signIn = true; throw error; });
      let response;
      let payload;
      try {
        response = await this.fetch(url, {
          method, headers: { ...headers, Authorization: `Bearer ${token}` }, body, redirect: 'manual',
          signal: AbortSignal.timeout(this.timeout),
        });
        payload = Buffer.from(await response.arrayBuffer());
      } catch (error) {
        if (safe(method, url) && tries < this.retries) {
          await this.wait(this.delay(tries));
          continue;
        }
        const unsure = !safe(method, url);
        throw new GraphError(0, 'NetworkError',
          `No answer from Microsoft Graph: ${(error.cause && error.cause.message) || error.message}.${unsure ? UNSURE : ''}`, { cause: error, unsure });
      }
      const date = Date.parse(response.headers.get('date'));
      if (date) this.skew = date - Date.now();
      if (response.ok) {
        if (as === 'buffer') return { status: response.status, headers: response.headers, buffer: payload };
        const content = payload.toString('utf8');
        return { status: response.status, headers: response.headers, json: content ? JSON.parse(content) : {} };
      }
      const error = Object.assign(this.error(response, payload), { method, url });
      if (response.status === 401 && !refreshed) {
        refreshed = true;
        continue;
      }
      // Only 429 means that Graph did not start. A gateway can answer 503 after Graph acted.
      const open = response.status === 408 || (response.status >= 500 && response.status !== 501);
      if (tries < this.retries && (response.status === 429 || (open && safe(method, url)))) {
        await this.wait(error.retryAfter !== undefined ? error.retryAfter : this.delay(tries));
        continue;
      }
      if (open && !safe(method, url)) {
        error.unsure = true;
        error.message += UNSURE;
      }
      throw error;
    }
  }

  delay(tries) { return Math.min(30000, 500 * 2 ** tries) * (0.75 + Math.random() / 2); }

  error(response, payload) {
    let code;
    let message = `Microsoft Graph answered HTTP ${response.status}.`;
    try {
      const { error } = JSON.parse(payload.toString('utf8'));
      code = error.code;
      if (error.message) message = `Microsoft Graph: ${error.message} (${code || response.status})`;
    } catch { /* not JSON: a gateway's page */ }
    const after = response.headers.get('retry-after');
    let retryAfter;
    if (after) {
      const seconds = Number(after);
      retryAfter = Number.isFinite(seconds) ? seconds * 1000 : Math.max(0, Date.parse(after) - Date.now());
      if (!Number.isFinite(retryAfter)) retryAfter = undefined;
    }
    return new GraphError(response.status, code, message, { retryAfter, requestId: response.headers.get('request-id') || undefined });
  }

  /** At most PER_MAILBOX requests at once for one mailbox. */
  async queued(name, work) {
    if (!this.lanes.has(name)) this.lanes.set(name, { busy: 0, waiting: [] });
    const lane = this.lanes.get(name);
    if (lane.busy >= PER_MAILBOX) await new Promise((resolve) => lane.waiting.push(resolve));
    else lane.busy += 1;
    try {
      return await work();
    } finally {
      const next = lane.waiting.shift();
      if (next) next(); // the place goes to the next one
      else {
        lane.busy -= 1;
        if (!lane.busy) this.lanes.delete(name);
      }
    }
  }

  async get(path, params, headers) { return (await this.send('GET', path, { params, headers })).json; }

  async post(path, json, headers) { return (await this.send('POST', path, { json, headers })).json; }

  async patch(path, json) { return (await this.send('PATCH', path, { json })).json; }

  async delete(path) { await this.send('DELETE', path); }

  /** Rows of a collection, page after page. */
  async* rows(path, params, headers) {
    let link = path;
    let first = params;
    while (link) {
      const page = await this.get(link, first, headers);
      yield* page.value || [];
      link = page['@odata.nextLink'];
      first = undefined;
    }
  }

  async list(path, params, { headers, limit = Infinity } = {}) {
    const found = [];
    if (limit <= 0) return found;
    for await (const row of this.rows(path, params, headers)) {
      found.push(row);
      if (found.length >= limit) break;
    }
    return found;
  }

  /**
   * Bytes to an upload session's URL. The URL is its own permission: no token goes with it. Returns
   * {location}, or {failure} when the last bytes went out and no answer says what became of them.
   */
  async upload(url, bytes) {
    let start = 0;
    let finished = false;
    for (let tries = 0; ;) {
      const part = bytes.subarray(start, start + CHUNK);
      const last = start + part.length >= bytes.length;
      finished = finished || last;
      let failure;
      try {
        const response = await this.fetch(url, {
          method: 'PUT', body: part,
          headers: { 'Content-Type': 'application/octet-stream', 'Content-Range': `bytes ${start}-${start + part.length - 1}/${bytes.length}` },
          signal: AbortSignal.timeout(this.timeout),
        });
        const payload = Buffer.from(await response.arrayBuffer());
        if (response.ok) {
          if (last) return { location: response.headers.get('location') };
          start += part.length;
          tries = 0;
          continue;
        }
        failure = this.error(response, payload);
      } catch (error) {
        failure = new GraphError(0, 'NetworkError', `The upload of an attachment broke off: ${error.message}`);
      }
      const { status } = failure;
      if (finished && GONE.has(status)) return { failure };
      const passing = status === 0 || status === 408 || status === 416 || status === 429 || status >= 500;
      if (!passing || tries >= this.retries) {
        if (finished && passing) return { failure };
        throw failure;
      }
      await this.wait(failure.retryAfter !== undefined ? failure.retryAfter : this.delay(tries));
      tries += 1;
      if (status !== 429) {
        const next = await this.expected(url);
        if (next === null && finished) return { failure };
        if (next !== null && next !== undefined) {
          if (next > start) tries = 0;
          start = next;
        }
      }
    }
  }

  /** An item of a mailbox export to an import session's URL, which is its own permission: no token goes with it. */
  async importItem(url, item) {
    for (let tries = 0; ; tries += 1) {
      let response;
      let payload;
      try {
        response = await this.fetch(url, {
          method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(item), redirect: 'manual', signal: AbortSignal.timeout(this.timeout),
        });
        payload = Buffer.from(await response.arrayBuffer());
      } catch (error) {
        throw new GraphError(0, 'NetworkError', `The import of the copy broke off (${(error.cause && error.cause.message) || error.message}). ${COPY_UNSURE}`, { cause: error, unsure: true });
      }
      if (response.ok) {
        try {
          const made = JSON.parse(payload.toString('utf8'));
          if (made.itemId || made.ItemId) return made;
        } catch { /* said below */ }
        throw new GraphError(response.status, 'InvalidAnswer', `The answer to the import of the copy cannot be read. ${COPY_UNSURE}`, { unsure: true });
      }
      const failure = this.error(response, payload);
      if (response.status === 408 || response.status >= 500) { failure.message += ` ${COPY_UNSURE}`; failure.unsure = true; }
      if (response.status !== 429 || tries >= this.retries) throw failure;
      await this.wait(failure.retryAfter !== undefined ? failure.retryAfter : this.delay(tries));
    }
  }

  /** Where an upload session goes on: a position, null when it is over, undefined when it did not say. */
  async expected(url) {
    try {
      const response = await this.fetch(url, { method: 'GET', signal: AbortSignal.timeout(this.timeout) });
      const payload = Buffer.from(await response.arrayBuffer());
      if (!response.ok) return GONE.has(response.status) ? null : undefined;
      const [range] = JSON.parse(payload.toString('utf8')).nextExpectedRanges || [];
      return range === undefined ? null : Number(String(range).split('-')[0]);
    } catch {
      return undefined;
    }
  }
}

/** Runs `work` over `items`, a few at a time, results in order. */
async function pool(items, work, size = PER_MAILBOX) {
  const results = new Array(items.length);
  let next = 0;
  await Promise.all(Array.from({ length: Math.min(size, items.length) }, async () => {
    while (next < items.length) {
      const index = next;
      next += 1;
      results[index] = await work(items[index], index);
    }
  }));
  return results;
}

module.exports = { GraphClient, pool, sleep };
