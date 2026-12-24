'use strict';
// A query string (AQS) checked here, for calendars and tasks: Graph has no text search in them.
const { unsupported } = require('./errors');
const { toText } = require('./write');

const who = (r) => (r && r.emailAddress ? [r.emailAddress.name, r.emailAddress.address] : []);
const PLACES = {
  events: {
    subject: (g) => [g.subject], body: (g) => [toText((g.body || {}).content || '')], location: (g) => [(g.location || {}).displayName],
    organizer: (g) => who(g.organizer), attendees: (g) => (g.attendees || []).flatMap(who), category: (g) => g.categories || [],
  },
  tasks: { subject: (g) => [g.title], body: (g) => [toText((g.body || {}).content || '')], category: (g) => g.categories || [] },
};
const SAME = { from: 'organizer', to: 'attendees', participants: 'attendees', requiredattendees: 'attendees', keywords: 'category', categories: 'category', content: 'body', title: 'subject' };
const SELECT = { events: ['subject', 'body', 'location', 'organizer', 'attendees', 'categories'], tasks: [] };

/** The check of a row: every word begins a word somewhere in it, "a phrase" stands in it whole, subject:x looks in one place. */
function words(query, kind) {
  const places = PLACES[kind];
  const tests = [...query.matchAll(/(-?)(?:([a-z]\w*):\s*)?("[^"]*"|[^\s"]+)/gi)].map(([part, minus, name, value]) => {
    if (part === 'AND') return null;
    if (/^(OR|NOT)$/.test(part) || /^[^"]*[()<>=]/.test(part)) throw unsupported(`The query string "${query}" has "${part}": ewsgraph searches calendars and tasks itself, by words, "phrases", -word and subject:word.`, 'a SearchFilter.');
    const place = name && (SAME[name.toLowerCase()] || name.toLowerCase());
    if (place && !places[place]) throw unsupported(`The query string looks in "${name}", which ewsgraph does not search in ${kind === 'events' ? 'calendars' : 'tasks'}.`, 'a SearchFilter.');
    const phrase = (value.startsWith('"') ? value.slice(1, -1) : value.replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{N}]+$/gu, '')).trim();
    if (!phrase) return null;
    const pattern = new RegExp(`(^|[^\\p{L}\\p{N}])${phrase.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, '\\s+')}`, 'iu');
    return (g) => (place ? [places[place]] : Object.values(places)).some((read) => read(g).some((text) => text && pattern.test(text))) !== Boolean(minus);
  }).filter(Boolean);
  if (!tests.length) throw unsupported(`The query string "${query}" has no word to look for.`, 'FindItems without a query string.');
  return { select: SELECT[kind], test: (g) => tests.every((test) => test(g)) };
}

module.exports = { words };
