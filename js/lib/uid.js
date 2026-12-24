'use strict';
// EWS's UID of a calendar item and Graph's iCalUId. The second is the GlobalObjectId in hex: bytes 16-19
// hold the date of an occurrence, which EWS leaves out, and an id that came with an .ics file stands in it
// after a marker, where EWS gives that id itself.
const HEADER = '040000008200E00074C5B7101A82E008';
const MARKER = Buffer.from('vCal-Uid\x01\0\0\0', 'latin1');

function fromICalUId(value) {
  if (!value || !/^([0-9a-f]{2}){40,}$/i.test(value) || !value.toUpperCase().startsWith(HEADER)) return value;
  const raw = Buffer.from(value, 'hex');
  const data = raw.subarray(40, 40 + raw.readUInt32LE(36));
  if (data.subarray(0, MARKER.length).equals(MARKER)) return data.subarray(MARKER.length).toString('utf8').split('\0')[0];
  raw.fill(0, 16, 20);
  return raw.toString('hex').toUpperCase();
}

function toICalUId(uid) {
  if (uid.toUpperCase().startsWith(HEADER)) return uid.toUpperCase();
  const data = Buffer.concat([MARKER, Buffer.from(`${uid}\0`, 'utf8')]);
  const size = Buffer.alloc(4);
  size.writeUInt32LE(data.length);
  return Buffer.concat([Buffer.from(HEADER, 'hex'), Buffer.alloc(20), size, data]).toString('hex').toUpperCase();
}

module.exports = { fromICalUId, toICalUId };
