'use strict';
// Graph's ids of messages, events, contacts and folders are EWS's ids in another base64 alphabet:
// Graph writes "-" for "/" and "_" for "+". Programs see EWS's form, so ids they stored keep matching.
// An event's change key also has an 8-byte head in EWS that Graph leaves out.

const toEws = (id) => (typeof id === 'string' ? id.replace(/-/g, '/').replace(/_/g, '+') : id);
const toGraph = (id) => (typeof id === 'string' ? id.replace(/\//g, '-').replace(/\+/g, '_') : id);
const pathId = (id) => encodeURIComponent(toGraph(id));

function hasHead(raw) {
  return raw.length >= 8 && raw.readUInt32LE(0) === 0x0f && raw.readUInt32LE(4) === raw.length - 8;
}

function eventChangeKey(key) {
  if (!key) return key;
  const raw = Buffer.from(toEws(key), 'base64');
  if (hasHead(raw)) return toEws(key);
  const head = Buffer.alloc(8);
  head.writeUInt32LE(0x0f, 0);
  head.writeUInt32LE(raw.length, 4);
  return Buffer.concat([head, raw]).toString('base64');
}

/** The same key whatever form it came in: to compare two of them. */
function bareChangeKey(key) {
  const raw = Buffer.from(toEws(key || ''), 'base64');
  return (hasHead(raw) ? raw.subarray(8) : raw).toString('base64');
}

// An attachment's id alone does not say which item it is on, and Graph needs the item in the path. The
// id a program gets is "<attachment>.<item>.<kind>"; "." is in neither alphabet.
const attachmentId = (id, itemId, kind) => `${toEws(id)}.${toEws(itemId)}.${kind}`;

function splitAttachmentId(id) {
  const [attachment, item, kind] = String(id).split('.');
  return { attachment, item, kind: kind || 'messages' };
}

/** What the adapter has learned about ids: their kind and mailbox. Bounded, oldest out first. */
class Known {
  constructor(limit = 20000) {
    this.limit = limit;
    this.map = new Map();
  }

  get(id) { return this.map.get(toGraph(id)); }

  set(id, value) {
    const key = toGraph(id);
    if (!key) return;
    this.map.delete(key);
    this.map.set(key, value);
    if (this.map.size > this.limit) this.map.delete(this.map.keys().next().value);
  }

  delete(id) { this.map.delete(toGraph(id)); }
}

module.exports = { toEws, toGraph, pathId, eventChangeKey, bareChangeKey, attachmentId, splitAttachmentId, Known };
