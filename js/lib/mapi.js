'use strict';
// Extended (MAPI) properties: EWS's ExtendedFieldURI <-> Graph's "Type 0xTAG" / "Type {guid} Name x" ids.
const { tag, text } = require('./xml');
const { EwsError } = require('./errors');

const SETS = {
  Address: '00062004-0000-0000-c000-000000000046',
  AirSync: '71035549-0739-4dcb-9163-00f0580dbbdf',
  Appointment: '00062002-0000-0000-c000-000000000046',
  CalendarAssistant: '11000e07-b51b-40d6-af21-caa85edab1d0',
  Common: '00062008-0000-0000-c000-000000000046',
  InternetHeaders: '00020386-0000-0000-c000-000000000046',
  Log: '0006200a-0000-0000-c000-000000000046',
  Mapi: '00020328-0000-0000-c000-000000000046',
  Meeting: '6ed8da90-450b-101b-98da-00aa003f1305',
  Messaging: '41f28f13-83f4-4114-a584-eedb5a6b0bff',
  Note: '0006200e-0000-0000-c000-000000000046',
  PostRss: '00062041-0000-0000-c000-000000000046',
  PublicStrings: '00020329-0000-0000-c000-000000000046',
  Remote: '00062014-0000-0000-c000-000000000046',
  Report: '00062013-0000-0000-c000-000000000046',
  Sharing: '00062040-0000-0000-c000-000000000046',
  Task: '00062003-0000-0000-c000-000000000046',
  UnifiedMessaging: '4442858e-a9e3-4e80-b900-317a210cc15b',
};

const isArray = (type) => /Array$/.test(type);

/** Graph's id for an ExtendedFieldURI element's attributes. */
function graphId(attrs) {
  const type = attrs.PropertyType;
  if (attrs.PropertyTag) return `${type} 0x${Number(attrs.PropertyTag).toString(16).padStart(4, '0')}`;
  const set = attrs.PropertySetId || SETS[attrs.DistinguishedPropertySetId];
  if (!set) throw new EwsError('ErrorInvalidExtendedProperty', 'The extended property has no known property set.');
  if (attrs.PropertyName) return `${type} {${set.toLowerCase()}} Name ${attrs.PropertyName}`;
  return `${type} {${set.toLowerCase()}} Id 0x${Number(attrs.PropertyId).toString(16)}`;
}

/** An id by meaning: Graph answers "Binary 0xfff" for "Binary 0x0FFF". */
function key(id) {
  const tagged = /^(\w+)\s+0x([0-9a-f]+)$/i.exec(id);
  if (tagged) return `${tagged[1]} ${parseInt(tagged[2], 16)}`.toLowerCase();
  const named = /^(\w+)\s+\{?([0-9a-f-]+)\}?\s+(Name|Id)\s+(.*)$/i.exec(id);
  if (!named) return id.toLowerCase();
  const last = named[3].toLowerCase() === 'id' ? Number(named[4]) : named[4];
  return `${named[1]} ${named[2]} ${named[3]} `.toLowerCase() + last;
}

/** The value of an extended property on a Graph row, undefined when the item has none. */
function read(row, id) {
  const wanted = key(id);
  for (const property of [...(row.singleValueExtendedProperties || []), ...(row.multiValueExtendedProperties || [])]) {
    if (key(property.id) === wanted) return property.value;
  }
  return undefined;
}

/** $expand for the given ids, or undefined. */
function expand(ids) {
  const parts = [];
  for (const [name, list] of [
    ['singleValueExtendedProperties', ids.filter((id) => !isArray(id.split(' ')[0]))],
    ['multiValueExtendedProperties', ids.filter((id) => isArray(id.split(' ')[0]))],
  ]) {
    if (list.length) {
      parts.push(`${name}($filter=${[...new Set(list)].map((id) => `id eq '${id.replace(/'/g, "''")}'`).join(' or ')})`);
    }
  }
  return parts.join(',');
}

function render(attrs, value) {
  const names = ['DistinguishedPropertySetId', 'PropertySetId', 'PropertyTag', 'PropertyName', 'PropertyId', 'PropertyType'];
  const uri = tag('t:ExtendedFieldURI', Object.fromEntries(names.map((name) => [name, attrs[name]])));
  const content = Array.isArray(value)
    ? tag('t:Values', null, value.map((v) => text('t:Value', v)).join(''))
    : text('t:Value', value);
  return tag('t:ExtendedProperty', null, uri + content);
}

/** An ExtendedProperty element of a request as Graph's {id, value}, with the collection it goes in. */
function write(element) {
  const attrs = element.get('ExtendedFieldURI').attrs;
  const id = graphId(attrs);
  if (isArray(attrs.PropertyType)) {
    const values = element.get('Values');
    return ['multiValueExtendedProperties', { id, value: values ? values.all('Value').map((v) => v.text) : [] }];
  }
  return ['singleValueExtendedProperties', { id, value: element.value('Value') || '' }];
}

function add(body, collection, property) {
  if (!body[collection]) body[collection] = [];
  body[collection].push(property);
}

module.exports = { graphId, key, read, expand, render, write, add, isArray };
