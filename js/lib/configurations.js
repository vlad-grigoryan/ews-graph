'use strict';
// Get, Create, Update and DeleteUserConfiguration: settings a program keeps in a folder. Graph has them
// in its beta version only.
const { unsupported } = require('./errors');
const { tag, text } = require('./xml');

const lower = (s) => s[0].toLowerCase() + s.slice(1);
const upper = (s) => s[0].toUpperCase() + s.slice(1);

/** {name, path of the folder's configurations, element of the folder}. */
async function locate(ctx, element) {
  const holder = element.children[0];
  if (String(holder.attrs.Id).toLowerCase() === 'root') {
    throw unsupported('Microsoft Graph does not open the root of a mailbox, so the configurations kept there are out of reach.', 'WellKnownFolderName.MsgFolderRoot or another folder.');
  }
  const folder = await ctx.folder(holder);
  if (folder.kind === 'tasks') throw unsupported('Microsoft Graph keeps user configurations in mail, calendar and contact folders.');
  return { name: element.attrs.Name, path: `${ctx.graph.beta}${folder.base}/mailFolders/${encodeURIComponent(folder.key)}/userConfigurations` };
}

const entry = (element) => {
  if (!element || !element.get('Type')) return null;
  return { type: lower(element.value('Type')), values: element.all('Value').map((v) => v.text) };
};
const entryXml = (name, value) => (value ? tag(name, null, text('t:Type', upper(value.type)) + (value.values || []).map((v) => tag('t:Value', null, text('x', v).slice(3, -4))).join(''))
  : tag(name, { 'xsi:nil': 'true' }));

function read(element) {
  const json = {};
  const dictionary = element.get('Dictionary');
  if (dictionary) {
    json.structuredData = dictionary.all('DictionaryEntry').map((e) => {
      const valueEntry = entry(e.get('DictionaryValue'));
      return { keyEntry: entry(e.get('DictionaryKey')), ...(valueEntry ? { valueEntry } : {}) };
    });
  }
  for (const [name, property] of [['XmlData', 'xmlData'], ['BinaryData', 'binaryData']]) if (element.get(name)) json[property] = element.value(name) || null;
  return json;
}

async function getUserConfiguration(ctx, op) {
  const holder = op.get('UserConfigurationName');
  const { name, path } = await locate(ctx, holder);
  const asked = (op.value('UserConfigurationProperties') || 'All').split(/[\s,]+/);
  const wants = (property) => asked.includes('All') || asked.includes(property);
  const row = await ctx.graph.get(`${path}/${encodeURIComponent(name)}`);
  const folder = holder.children[0];
  return ctx.single(tag('m:UserConfiguration', null, tag('t:UserConfigurationName', { Name: name }, tag(`t:${folder.name}`, { Id: folder.attrs.Id }))
    + (wants('Dictionary') ? tag('t:Dictionary', null, (row.structuredData || []).map((e) => tag('t:DictionaryEntry', null, entryXml('t:DictionaryKey', e.keyEntry) + entryXml('t:DictionaryValue', e.valueEntry))).join('')) : '')
    + (wants('XmlData') ? text('t:XmlData', row.xmlData) : '') + (wants('BinaryData') ? text('t:BinaryData', row.binaryData) : '')));
}

async function createUserConfiguration(ctx, op) {
  const element = op.get('UserConfiguration');
  const { name, path } = await locate(ctx, element.get('UserConfigurationName'));
  await ctx.graph.post(path, { id: name, ...read(element) });
  return ctx.single('');
}

async function updateUserConfiguration(ctx, op) {
  const element = op.get('UserConfiguration');
  const { name, path } = await locate(ctx, element.get('UserConfigurationName'));
  await ctx.graph.patch(`${path}/${encodeURIComponent(name)}`, read(element));
  return ctx.single('');
}

async function deleteUserConfiguration(ctx, op) {
  const { name, path } = await locate(ctx, op.get('UserConfigurationName'));
  await ctx.graph.delete(`${path}/${encodeURIComponent(name)}`);
  return ctx.single('');
}

module.exports = { getUserConfiguration, createUserConfiguration, updateUserConfiguration, deleteUserConfiguration };
