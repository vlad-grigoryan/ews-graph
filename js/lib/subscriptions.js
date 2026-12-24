'use strict';
// Subscribe, GetEvents, Unsubscribe and GetStreamingEvents. Graph pushes changes only to a public web
// address, so ewsgraph asks its delta queries instead: at each GetEvents, or every 30 seconds
// (GraphSettings.pollInterval) while a streaming connection is open.
const { randomUUID } = require('node:crypto');
const { EwsError, GraphError, unsupported } = require('./errors');
const { tag, text } = require('./xml');
const { toEws } = require('./ids');
const { Folder, taskId } = require('./context');
const { allMailFolders } = require('./find');
const { deltaPage } = require('./sync');
const { pool } = require('./graph');
const time = require('./time');

const subscriptions = new Map(); // id -> subscription; they live as long as the process
const HEARTBEAT = 45000;
const PAGE = 500;

class Subscription {
  constructor({ kind, folders, types, timeout }) {
    this.id = randomUUID();
    this.kind = kind;
    this.types = types;
    this.watches = folders.map((folder) => ({ folder }));
    this.timeout = timeout;
    this.since = 0;
    this.touched = Date.now();
    this.count = 0;
    this.log = []; // events a pull program has not confirmed yet: {mark, xml}
    this.busy = null;
  }

  mark() {
    this.count += 1;
    return `${this.id}:${this.count}`;
  }

  wants(type) { return this.types.has(type); }

  /** New mail alone; a CreatedEvent also comes for an old message moved in. */
  get arrivalsOnly() { return this.types.size === 1 && this.wants('NewMailEvent'); }

  /** Remembers where the folders stand now. */
  async start(ctx) {
    // By Graph's clock, which dates the messages: this machine's may be fast.
    if (ctx.graph.skew === null) await ctx.graph.get(this.watches[0].folder.path, { $select: 'id' });
    this.since = Math.floor(ctx.graph.now() / 1000) * 1000 - 1000;
    await pool(this.watches, (watch) => this.baseline(ctx, watch));
    return this;
  }

  async baseline(ctx, watch) {
    const { folder } = watch;
    if (folder.kind === 'messages' || folder.kind === 'contacts') {
      const params = folder.kind === 'messages' ? { $select: 'id,isRead,isDraft,receivedDateTime,parentFolderId' } : { $select: 'id,displayName,parentFolderId' };
      // Only arrivals are asked for: the rest of a large folder need not be walked through first.
      if (folder.kind === 'messages' && this.arrivalsOnly) params.$filter = `receivedDateTime ge ${time.iso(this.since)}`;
      watch.known = new Set();
      await this.follow(ctx, watch, `${folder.items}/delta`, params);
    } else watch.items = await this.snapshot(ctx, folder);
  }

  /** Reads a delta to its end; returns the rows. */
  async follow(ctx, watch, link, params) {
    const rows = [];
    let page = { link, last: false };
    let first = params;
    while (!page.last) {
      page = await deltaPage(ctx, page.link, first, PAGE);
      first = undefined;
      rows.push(...page.rows);
    }
    watch.link = page.link;
    const fresh = [];
    for (const row of rows) {
      fresh.push({ row, old: watch.known.has(row.id) });
      if (row['@removed']) watch.known.delete(row.id); else watch.known.add(row.id);
    }
    return fresh;
  }

  async snapshot(ctx, folder) {
    const rows = await ctx.graph.list(folder.items, folder.kind === 'events' ? { $select: 'id,changeKey', $top: 1000 } : { $top: 100 });
    return new Map(rows.map((row) => [row.id, row.changeKey || row.lastModifiedDateTime]));
  }

  /** The events since the last look, as XML. Two looks at once share one answer. */
  poll(ctx) {
    if (!this.busy) this.busy = this.look(ctx).finally(() => { this.busy = null; });
    return this.busy;
  }

  async look(ctx) {
    if (this.lost) this.end();
    let failure;
    const lists = await pool(this.watches, async (watch) => {
      // Each folder goes on by itself: what one has brought is not lost when another fails.
      try {
        return await this.changes(ctx, watch);
      } catch (error) {
        failure = failure || error;
        return [];
      }
    });
    const events = lists.flat();
    // Its folder has not moved on, so the next look meets the failure again if it lasts.
    if (this.lost && !events.length) this.end();
    if (failure && !events.length) throw failure;
    return events;
  }

  /** Graph can no longer tell what changed. Said once the events that were found are delivered. */
  end() {
    subscriptions.delete(this.id);
    throw this.lost;
  }

  async changes(ctx, watch) {
    const { folder } = watch;
    if (watch.items) return this.compare(watch, await this.snapshot(ctx, folder));
    let rows;
    try {
      rows = await this.follow(ctx, watch, watch.link);
    } catch (error) {
      if (!(error instanceof EwsError) || error.code !== 'ErrorInvalidSyncStateData') throw error;
      this.lost = new EwsError('ErrorExpiredSubscription', 'Too long ago for Microsoft Graph to tell what changed since: some events are lost. Subscribe again, and read the folder for what came in between.');
      return [];
    }
    return rows.flatMap(({ row, old }) => {
      ctx.learn(row, folder.kind, folder);
      return this.describe(row, old, folder);
    });
  }

  describe(row, old, folder) {
    if (row['@removed']) {
      if (!old && !this.arrivalsOnly) return [];
      // Graph says that it left the folder, not where to.
      if (this.wants('DeletedEvent')) return [this.event('DeletedEvent', row.id, folder)];
      return this.wants('MovedEvent') ? [this.event('MovedEvent', row.id, folder)] : [];
    }
    if (old) return this.wants('ModifiedEvent') ? [this.event('ModifiedEvent', row.id, folder, row.changeKey)] : [];
    const events = [];
    if (this.wants('CreatedEvent')) events.push(this.event('CreatedEvent', row.id, folder));
    const arrived = folder.kind === 'messages' && !row.isDraft && folder.wellKnown !== 'sentitems'
      && (!row.receivedDateTime || Date.parse(row.receivedDateTime) >= this.since);
    if (arrived && this.wants('NewMailEvent')) events.push(this.event('NewMailEvent', row.id, folder));
    return events;
  }

  compare(watch, now) {
    const before = watch.items;
    const { folder } = watch;
    const name = (id) => (folder.kind === 'tasks' ? taskId(folder.key, id) : id);
    const events = [];
    for (const [id, version] of now) {
      if (!before.has(id)) events.push(['CreatedEvent', id]);
      else if (before.get(id) !== version) events.push(['ModifiedEvent', id]);
    }
    for (const id of before.keys()) if (!now.has(id)) events.push(['DeletedEvent', id]);
    watch.items = now;
    const xml = events.filter(([type]) => this.wants(type)).map(([type, id]) => this.event(type, name(id), folder));
    if (events.length && folder.kind === 'events' && this.wants('FreeBusyChangedEvent')) xml.push(...events.map(([, id]) => this.event('FreeBusyChangedEvent', id, folder)));
    return xml;
  }

  event(type, id, folder) {
    const own = folder.kind === 'tasks' ? id : toEws(id);
    const parent = { Id: folder.kind === 'tasks' ? folder.key : toEws(folder.key) };
    const mark = this.mark();
    return {
      mark: this.count,
      xml: tag(`t:${type}`, null, text('t:Watermark', mark) + text('t:TimeStamp', time.iso(Date.now())) + tag('t:ItemId', { Id: own }) + tag('t:ParentFolderId', parent)
        + (type === 'MovedEvent' ? tag('t:OldItemId', { Id: own }) + tag('t:OldParentFolderId', parent) : '')),
    };
  }
}

const KINDS = { PushSubscriptionRequest: 'push', StreamingSubscriptionRequest: 'streaming', PullSubscriptionRequest: 'pull' };

/** The web address a push subscription calls. */
function pushAddress(request) {
  let url;
  try { url = new URL(request.value('URL')); } catch { url = {}; }
  if (!/^https?:$/.test(url.protocol)) throw new EwsError('ErrorInvalidPushSubscriptionUrl', 'The push subscription needs an http or https address.');
  if (request.value('Watermark')) throw new EwsError('ErrorInvalidWatermark', 'ewsgraph keeps subscriptions in the process that made them, so a push subscription cannot go on from a watermark. Subscribe without one.');
  return url.toString();
}

async function subscribe(ctx, op) {
  const request = op.children[0];
  const kind = KINDS[request.name];
  const url = kind === 'push' ? pushAddress(request) : null;
  const streaming = request.name === 'StreamingSubscriptionRequest';
  const types = new Set(request.get('EventTypes').all('EventType').map((e) => e.text));
  let folders;
  if (request.attrs.SubscribeToAllFolders === 'true') {
    folders = (await allMailFolders(ctx, ctx.base())).map((row) => new Folder(ctx.base(), 'messages', row.id));
  } else {
    folders = await pool(request.get('FolderIds').children, async (element) => {
      const folder = await ctx.folder(element);
      if (folder.root) throw unsupported('The root folder holds no items to watch.', 'the folders themselves, or SubscribeToStreamingNotificationsOnAllFolders.');
      // Events name the folder by its real id.
      if (folder.wellKnown && folder.kind !== 'tasks') folder.key = (await ctx.graph.get(folder.path, { $select: 'id' })).id || folder.key;
      return folder;
    });
  }
  const subscription = new Subscription({ kind, folders, types, timeout: kind === 'pull' ? Number(request.value('Timeout') || 30) * 60000 : null });
  await subscription.start(ctx);
  subscriptions.set(subscription.id, subscription);
  if (url) new Push(ctx, subscription, url, Number(request.value('StatusFrequency') || 30)).run().catch(() => {});
  return ctx.single(text('m:SubscriptionId', subscription.id) + (streaming ? '' : text('m:Watermark', `${subscription.id}:0`)));
}

function find(id, kind) {
  const subscription = subscriptions.get(id);
  if (!subscription) throw new EwsError('ErrorSubscriptionNotFound', 'The subscription does not exist. ewsgraph keeps subscriptions in the process that made them: subscribe again after a restart.');
  if (kind && subscription.kind !== kind) throw new EwsError('ErrorInvalidSubscription', `This is not a ${kind} subscription.`);
  if (subscription.timeout && Date.now() - subscription.touched > subscription.timeout) {
    subscriptions.delete(id);
    throw new EwsError('ErrorExpiredSubscription', 'The subscription was not used within its timeout. Subscribe again.');
  }
  subscription.touched = Date.now();
  return subscription;
}

async function unsubscribe(ctx, op) {
  const { id } = find(op.value('SubscriptionId'));
  subscriptions.delete(id);
  return ctx.single('');
}

async function getEvents(ctx, op) {
  const subscription = find(op.value('SubscriptionId'), 'pull');
  const given = op.value('Watermark') || '';
  const from = Number(given.split(':')[1] || 0);
  if (!given.startsWith(subscription.id)) throw new EwsError('ErrorInvalidWatermark', 'The watermark belongs to another subscription.');
  subscription.log.push(...await subscription.poll(ctx));
  // Everything up to the watermark has been read; what came after it is given again.
  subscription.log = subscription.log.filter((event) => event.mark > from);
  const xml = subscription.log.map((event) => event.xml);
  if (!xml.length) xml.push(tag('t:StatusEvent', null, text('t:Watermark', given)));
  return ctx.single(tag('m:Notification', null, text('t:SubscriptionId', subscription.id) + text('t:PreviousWatermark', given) + text('t:MoreEvents', false) + xml.join('')));
}

const NOTIFICATION = (content) => '<?xml version="1.0" encoding="utf-8"?><soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/" '
  + 'xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages" xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"><soap:Header>'
  + `<t:RequestServerVersion Version="Exchange2013_SP1"/></soap:Header><soap:Body><m:SendNotification><m:ResponseMessages>${content}</m:ResponseMessages></m:SendNotification></soap:Body></soap:Envelope>`;

/** A push subscription: this process looks for events and calls the program's address as Exchange did. */
const PATIENCE = 10 * 60000; // for a sign-in that fails, which may be the network or a wrong secret
const passing = (error, since) => (error.signIn ? Date.now() - since < PATIENCE
  : error instanceof GraphError && (error.status === 0 || error.status === 429 || error.status >= 500));

class Push {
  constructor(ctx, subscription, url, minutes) {
    this.ctx = ctx;
    this.subscription = subscription;
    this.url = url;
    this.quiet = minutes * 60000; // a sign of life this often; as long without an answer ends it
    this.mark = `${subscription.id}:0`;
  }

  get alive() { return subscriptions.get(this.subscription.id) === this.subscription; }

  end() { subscriptions.delete(this.subscription.id); }

  async run() {
    let waiting = [];
    let heard = Date.now();
    let looked = Date.now();
    let status = true; // the first call shows whether the address answers
    while (this.alive) {
      try {
        waiting.push(...await this.subscription.poll(this.ctx));
        looked = Date.now();
      } catch (error) {
        if (!passing(error, looked)) {
          await this.call(this.ctx.failure(error, 'm:SendNotificationResponseMessage')).catch(() => {});
          this.end();
          return;
        }
      }
      if (!this.alive) return;
      if (waiting.length || status || Date.now() - heard >= this.quiet) {
        const last = waiting.length ? `${this.subscription.id}:${waiting[waiting.length - 1].mark}` : this.mark;
        const content = waiting.length ? waiting.map((event) => event.xml).join('') : tag('t:StatusEvent', null, text('t:Watermark', this.mark));
        try {
          const answer = await this.call(this.ctx.success(tag('m:Notification', null, text('t:SubscriptionId', this.subscription.id) + text('t:PreviousWatermark', this.mark)
            + text('t:MoreEvents', false) + content), 'm:SendNotificationResponseMessage'));
          if (/<(?:\w+:)?SubscriptionStatus>\s*Unsubscribe\s*</i.test(answer)) { this.end(); return; }
          waiting = [];
          status = false;
          heard = Date.now();
          this.mark = last;
        } catch {
          if (Date.now() - heard >= this.quiet) { this.end(); return; }
        }
      }
      // The wait does not keep a program running that has nothing else to do.
      await new Promise((resolve) => { setTimeout(resolve, Math.min(this.ctx.settings.pollInterval, this.quiet)).unref(); });
    }
  }

  /** Only the event goes to the address, never the token. */
  async call(content) {
    const response = await (this.ctx.settings.fetch || globalThis.fetch)(this.url, {
      method: 'POST', body: NOTIFICATION(content), redirect: 'manual', signal: AbortSignal.timeout(30000),
      headers: { 'Content-Type': 'text/xml; charset=utf-8', SOAPAction: '"http://schemas.microsoft.com/exchange/services/2006/messages/SendNotification"' },
    });
    const answer = await response.text();
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    return answer;
  }
}

/** One GetStreamingEvents connection: calls `emit` with response messages until it closes. */
class Stream {
  constructor(ctx, op, emit) {
    this.ctx = ctx;
    this.emit = emit;
    this.ids = op.get('SubscriptionIds').all('SubscriptionId').map((e) => e.text);
    this.ends = Date.now() + Math.min(30, Math.max(1, Number(op.value('ConnectionTimeout') || 30))) * 60000 * (ctx.settings.minute || 1);
    this.closed = false;
  }

  close() {
    this.closed = true;
    if (this.wake) this.wake();
  }

  sleep(ms) {
    return new Promise((resolve) => {
      const timer = setTimeout(resolve, ms);
      this.wake = () => { clearTimeout(timer); resolve(); };
    });
  }

  status(value) { this.emit(this.ctx.success(text('m:ConnectionStatus', value), 'm:GetStreamingEventsResponseMessage')); }

  async run() {
    let told = 0;
    let looked = Date.now();
    const interval = this.ctx.settings.pollInterval;
    this.status('OK');
    told = Date.now();
    while (!this.closed && this.ids.length && Date.now() < this.ends) {
      const found = [];
      for (const id of [...this.ids]) {
        try {
          const events = await find(id, 'streaming').poll(this.ctx);
          looked = Date.now();
          if (events.length) found.push(tag('m:Notification', null, text('t:SubscriptionId', id) + events.map((e) => e.xml).join('')));
        } catch (error) {
          if (this.closed) return;
          if (passing(error, looked)) continue; // no folder has moved on: the next look brings it
          this.ids = this.ids.filter((other) => other !== id);
          this.emit(this.ctx.failure(error, 'm:GetStreamingEventsResponseMessage', tag('m:ErrorSubscriptionIds', null, text('m:SubscriptionId', id))));
        }
      }
      if (this.closed) return;
      if (found.length) {
        this.emit(this.ctx.success(tag('m:Notifications', null, found.join('')), 'm:GetStreamingEventsResponseMessage'));
        told = Date.now();
      } else if (Date.now() - told >= HEARTBEAT) {
        this.status('OK');
        told = Date.now();
      }
      await this.sleep(Math.max(0, Math.min(interval, this.ends - Date.now())));
    }
    if (!this.closed) this.status('Closed');
  }
}

module.exports = { subscribe, unsubscribe, getEvents, Stream, subscriptions };
