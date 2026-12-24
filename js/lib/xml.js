'use strict';
// A small XML reader and writer for the SOAP the library sends and reads. Names lose their prefix.

const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

function decode(text) {
  if (text.indexOf('&') < 0) return text;
  return text.replace(/&(?:#x([0-9a-fA-F]+)|#(\d+)|(amp|lt|gt|quot|apos));/g, (all, hex, dec, name) => {
    if (name) return ENTITIES[name];
    const code = hex ? parseInt(hex, 16) : parseInt(dec, 10);
    return code <= 0x10ffff ? String.fromCodePoint(code) : all;
  });
}

// Characters XML 1.0 has no place for (a mail body can carry them): they would break the answer.
// eslint-disable-next-line no-control-regex
const INVALID = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g;

function escape(value) {
  return String(value)
    .replace(INVALID, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/\r/g, '&#13;');
}

const escapeAttribute = (value) => escape(value).replace(/\n/g, '&#10;').replace(/\t/g, '&#9;');

/** What the caller meant by a value the library is about to write without escaping it.
 *
 * ews-javascript-api writes text into the XML as it is, so programs escape it themselves, wrap it in
 * CDATA, or do not know and break on "&". All three give the same text here: markup in the value
 * means it was not escaped, otherwise its entities are read as the server would read them. */
function meant(value) {
  if (!/[<&]/.test(value)) return value;
  if (value.includes('<![CDATA[')) {
    return value.split(/(<!\[CDATA\[[\s\S]*?\]\]>)/).map((part) =>
      part.startsWith('<![CDATA[') ? part.slice(9, -3) : decode(part)).join('');
  }
  return value.includes('<') ? value : decode(value);
}

class Element {
  constructor(name, attrs) {
    this.name = name;
    this.attrs = attrs;
    this.children = [];
    this.text = '';
  }

  get(name) { return this.children.find((c) => c.name === name); }

  all(name) { return this.children.filter((c) => c.name === name); }

  has(name) { return this.children.some((c) => c.name === name); }

  /** Text of a child, or undefined when there is no such child. */
  value(name) {
    const child = this.get(name);
    return child && child.text;
  }

  /** First descendant by name. */
  find(name) {
    for (const child of this.children) {
      if (child.name === name) return child;
      const found = child.find(name);
      if (found) return found;
    }
    return undefined;
  }
}

const local = (name) => name.slice(name.indexOf(':') + 1);
const TOKEN = /<!\[CDATA\[([\s\S]*?)\]\]>|<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<\/([^\s>]+)\s*>|<([^\s/>]+)((?:\s+[^\s=>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
const ATTRIBUTE = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

function parse(xml) {
  const top = new Element('#document', {});
  const stack = [top];
  TOKEN.lastIndex = 0;
  let end = 0;
  for (let m; (m = TOKEN.exec(xml)); end = TOKEN.lastIndex) {
    if (m.index !== end) break;
    const current = stack[stack.length - 1];
    if (m[1] !== undefined) current.text += m[1];
    else if (m[2] !== undefined) {
      if (stack.length < 2 || local(m[2]) !== current.name) throw new Error(`XML: unexpected </${m[2]}>`);
      stack.pop();
    } else if (m[3] !== undefined) {
      const attrs = {};
      for (const a of m[4].matchAll(ATTRIBUTE)) {
        if (!a[1].startsWith('xmlns')) attrs[local(a[1])] = decode(a[2] !== undefined ? a[2] : a[3]);
      }
      const element = new Element(local(m[3]), attrs);
      current.children.push(element);
      if (!m[5]) stack.push(element);
    } else if (m[6] !== undefined) current.text += decode(m[6]);
  }
  if (end !== xml.length || stack.length !== 1) throw new Error('XML: the document is not well formed');
  return top;
}

/** `<t:Name a="1">content</t:Name>`; attributes that are null or undefined are left out. `content` is
 * XML already (see `text`). */
function tag(name, attrs, content = '') {
  let head = `<${name}`;
  for (const [key, value] of Object.entries(attrs || {})) {
    if (value !== undefined && value !== null) head += ` ${key}="${escapeAttribute(value)}"`;
  }
  return content === '' ? `${head}/>` : `${head}>${content}</${name}>`;
}

/** An element holding text, or '' when the value is null, undefined or empty. */
function text(name, value, attrs) {
  if (value === undefined || value === null || value === '') return '';
  return tag(name, attrs, escape(value));
}

module.exports = { parse, tag, text, escape, decode, meant, Element };
