'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { execFile } = require('node:child_process');
const { ews, start, token } = require('./helpers');
const license = require('../lib/license');
const { run } = require('../lib/cli');

const KEY = 'EWSGRAPH-0F2A-5104';
const TENANT = '11111111-2222-3333-4444-555555555555';
const OTHER = '99999999-2222-3333-4444-555555555555';
const NOW = Date.parse('2026-12-24T12:00:00Z');
const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'ewsgraph-license-'));
const FILE = path.join(folder, 'config', 'license.json');
process.env.EWSGRAPH_LICENSE_FILE = FILE;
test.after(() => fs.rmSync(folder, { recursive: true, force: true }));
test.beforeEach(() => fs.rmSync(path.dirname(FILE), { recursive: true, force: true }));

const keyBody = (more) => ({ status: 'granted', benefit_id: '33878a26-939f-46dd-926b-fbb0581e278c', expires_at: null, limit_activations: null, customer: { email: 'buyer@example.com' }, ...more });
const saved = () => JSON.parse(fs.readFileSync(FILE, 'utf8'));
const stored = (more) => {
  fs.mkdirSync(path.dirname(FILE), { recursive: true });
  // As the Python package writes it: the file is shared.
  fs.writeFileSync(FILE, JSON.stringify({
    activated_at: '2026-12-01T00:00:00Z', activation_id: null, benefit_id: keyBody().benefit_id, key: KEY, license_expires_at: null,
    status: 'granted', tenant: TENANT, use: 'license', validated_at: '2026-12-01T00:00:00Z', version: 1, ...more,
  }));
};

/** Polar with these answers, one after another: [status, body] or an Error. */
function polar(...answers) {
  const requests = [];
  const fetch = async (url, { body }) => {
    const { organization_id: organization, ...fields } = JSON.parse(body);
    assert.equal(organization, '2878e412-8010-4477-b264-600372ea492d');
    requests.push([url.replace('https://api.polar.sh/v1/customer-portal/license-keys/', ''), fields]);
    const answer = answers.shift();
    if (answer instanceof Error) throw answer;
    return new Response(answer[1] === null ? null : typeof answer[1] === 'string' ? answer[1] : JSON.stringify(answer[1]), { status: answer[0] });
  };
  return { fetch, requests };
}

/** The warnings of one check in a program that just started. */
async function warned(tenants, options, work) {
  const found = [];
  const { emitWarning } = process;
  process.emitWarning = (message, { type, code }) => found.push({ message, type, code });
  license.state.checked = false;
  try {
    await (work ? work() : license.check(tenants, { now: NOW, ...options }));
  } finally {
    process.emitWarning = emitWarning;
    license.state.checked = true;
  }
  return found;
}

test('without a record there is one warning, and the library works', async () => {
  const { service, graph } = start({ credentials: new ews.OAuthCredentials(token({ scp: 'Mail.Read', tid: TENANT, exp: 4000000000 })) });
  const found = await warned(null, null, async () => {
    for (let n = 0; n < 2; n += 1) assert.equal((await service.FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(5))).TotalCount, 0);
  });
  assert.equal(found.length, 1);
  assert.deepEqual([found[0].type, found[0].code], ['LicenseWarning', 'EWSGRAPH_LICENSE']);
  assert.match(found[0].message, /npx ewsgraph activate --personal.*buy\.polar\.sh.*npx ewsgraph activate KEY --tenant TENANT/);
  assert.ok(graph);
});

test('the program\'s tenant is compared with the licensed one', async () => {
  stored();
  const service = (tid) => start({ credentials: new ews.OAuthCredentials(token({ scp: 'Mail.Read', tid, exp: 4000000000 })) }).service;
  const look = (tid) => warned(null, null, () => service(tid).FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(5)));
  stored({ validated_at: new Date().toISOString() });
  assert.deepEqual(await look(TENANT), []);
  const [{ message }] = await look(OTHER);
  assert.ok(message.includes(TENANT) && message.includes(OTHER) && message.includes('one tenant'));
  stored({ tenant: 'contoso.com' });
  assert.deepEqual(await warned([OTHER]), [], 'an id against a domain: nothing can be said');
  assert.deepEqual(await warned([OTHER, 'Contoso.com']), []);
  assert.equal((await warned([OTHER, 'fabrikam.com'])).length, 1);
  assert.deepEqual(await warned([OTHER, 'organizations']), []);
});

test('personal use and a fresh key are silent and send nothing', async () => {
  const service = polar();
  license.personal();
  assert.deepEqual(await warned([OTHER], service), []);
  stored();
  assert.deepEqual(await warned([TENANT], service), []);
  assert.deepEqual(service.requests, []);
});

test('a key is validated again after 30 days', async () => {
  stored({ validated_at: '2026-11-01T00:00:00Z', activation_id: 'act-1' });
  const service = polar([200, keyBody()]);
  assert.deepEqual(await warned([TENANT], service), []);
  assert.deepEqual(service.requests, [['validate', { key: KEY, activation_id: 'act-1' }]]);
  assert.equal(saved().validated_at, '2026-12-24T12:00:00Z');
  assert.ok(!JSON.stringify(saved()).includes('buyer'));
});

test('a revoked, expired or unknown key warns and is recorded', async () => {
  const again = async (...answer) => {
    stored({ validated_at: '2026-11-01T00:00:00Z' });
    const [{ message }] = await warned([TENANT], polar(answer));
    return message;
  };
  assert.match(await again(200, keyBody({ status: 'revoked' })), /the key is revoked/);
  assert.equal(saved().status, 'revoked');
  assert.match(await again(200, keyBody({ expires_at: '2026-12-01T00:00:00Z' })), /expired on 2026-12-01/);
  assert.match(await again(404, { detail: 'Not found' }), /does not know this key/);
  assert.equal(saved().status, 'invalid');
  assert.match((await warned([TENANT]))[0].message, /does not know this key/, 'said again from the record');
});

test('no network or a server error warns and keeps the record', async () => {
  for (const answer of [new TypeError('fetch failed'), [502, { detail: 'bad gateway' }], [200, '<html>'], [302, null]]) {
    stored({ validated_at: '2026-11-01T00:00:00Z' });
    const [{ message }] = await warned([TENANT], polar(answer));
    assert.match(message, /could not check its license again.*works the same/);
    assert.equal(saved().validated_at, '2026-11-01T00:00:00Z');
  }
});

test('mail does not wait for Polar', async () => {
  stored({ validated_at: '2026-01-01T00:00:00Z' });
  const { service, graph } = start();
  let answer;
  const asked = new Promise((resolve) => {
    service.GraphSettings = { fetch: (url, init) => (String(url).startsWith('https://api.polar.sh/') ? new Promise((done) => { answer = done; resolve(); }) : graph.fetch(url, init)) };
  });
  await warned(null, null, async () => {
    await service.FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(5));
    await asked;
  });
  answer(new Response('{}', { status: 500 }));
});

test('a broken file warns; one that cannot be written does not', { skip: process.platform === 'win32' || process.getuid() === 0 }, async () => {
  stored();
  for (const content of ['{not json', 'null', '{"version":2}']) {
    fs.writeFileSync(FILE, content);
    assert.match((await warned([TENANT]))[0].message, /could not check its license/);
  }
  stored({ validated_at: '2026-11-01T00:00:00Z' });
  fs.chmodSync(path.dirname(FILE), 0o500);
  try {
    assert.deepEqual(await warned([TENANT], polar([200, keyBody()])), []);
  } finally {
    fs.chmodSync(path.dirname(FILE), 0o700);
  }
});

async function cli(argv, ...answers) {
  const service = polar(...answers);
  const lines = { out: [], err: [] };
  const code = await run(['activate', ...argv], { out: (line) => lines.out.push(line), err: (line) => lines.err.push(line), fetch: service.fetch });
  return { code, out: lines.out.join('\n'), err: lines.err.join('\n'), requests: service.requests };
}

test('activate records the key, for its owner only', async () => {
  const done = await cli([KEY, '--tenant', TENANT], [200, keyBody()]);
  assert.equal(done.code, 0);
  assert.ok(done.out.includes('Activated for tenant') && !done.out.includes(KEY));
  assert.deepEqual(done.requests, [['validate', { key: KEY }]]);
  const record = saved();
  assert.deepEqual([record.version, record.use, record.key, record.tenant, record.activation_id, record.status], [1, 'license', KEY, TENANT, null, 'granted']);
  assert.ok(!JSON.stringify(record).includes('buyer'));
  if (process.platform !== 'win32') assert.equal(fs.statSync(FILE).mode & 0o777, 0o600);
  assert.deepEqual(fs.readdirSync(path.dirname(FILE)), ['license.json']);
  const shown = await cli(['--status']);
  assert.equal(JSON.parse(shown.out).key, '…5104');
  assert.deepEqual(await warned([TENANT], { now: Date.now() }), []);
});

test('an activation is recorded and freed', async () => {
  const done = await cli([KEY, '--tenant', TENANT], [200, keyBody({ limit_activations: 3 })], [200, { id: 'act-1', license_key: keyBody() }]);
  assert.deepEqual(done.requests, [['validate', { key: KEY }], ['activate', { key: KEY, label: TENANT }]]);
  assert.equal(saved().activation_id, 'act-1');
  const freed = await cli(['--deactivate'], [204, null]);
  assert.deepEqual([freed.code, freed.requests], [0, [['deactivate', { key: KEY, activation_id: 'act-1' }]]]);
  assert.ok(!fs.existsSync(FILE));
  assert.equal((await cli(['--deactivate'])).code, 1);
});

test('refusals record nothing', async () => {
  const args = [KEY, '--tenant', TENANT];
  const refused = async (pattern, code, ...answers) => {
    const result = await cli(args, ...answers);
    assert.equal(result.code, code);
    assert.match(result.err, pattern);
    assert.ok(!result.err.includes(KEY) && !fs.existsSync(FILE));
    return result;
  };
  await refused(/does not know this key/, 1, [404, { detail: 'Not found' }]);
  await refused(/not in the form/, 1, [422, { detail: [{ msg: KEY }] }]);
  await refused(/revoked/, 1, [200, keyBody({ status: 'revoked' })]);
  await refused(/limit already reached/, 1, [200, keyBody({ limit_activations: 1 })], [403, { detail: `limit already reached for ${KEY}` }]);
  await refused(/Nothing was changed/, 3, new TypeError('fetch failed'));
  const foreign = await refused(/another SD Software product/, 1, [200, keyBody({ benefit_id: 'other', limit_activations: 3 })]);
  assert.equal(foreign.requests.length, 1, 'no activation is used up');
  for (const wrong of [[], [KEY], [KEY, '--tenant', 'not a tenant!'], [KEY, '--personal'], ['--status', '--personal'], ['--nothing'], [KEY, KEY, '--tenant', TENANT]]) {
    const result = await cli(wrong);
    assert.deepEqual([result.code, result.requests], [2, []], wrong.join(' '));
  }
});

test('the command and the warning of a real program', async () => {
  const node = (...args) => new Promise((resolve) => { execFile(process.execPath, args, { cwd: path.join(__dirname, '..') }, (error, out, err) => resolve({ code: error ? error.code : 0, out, err })); });
  const program = `const { ExchangeService, OAuthCredentials, ItemView, WellKnownFolderName } = require('.');
    const { FakeGraph } = require('./test/fake-graph');
    const service = new ExchangeService(); service.Credentials = new OAuthCredentials('h.e30.s'); service.GraphSettings = { fetch: new FakeGraph().fetch };
    service.FindItems(WellKnownFolderName.Inbox, new ItemView(1)).then((found) => console.log('found', found.TotalCount));`;
  const before = await node('-e', program);
  assert.equal(before.out, 'found 0\n');
  assert.equal(before.err.match(/LicenseWarning/g).length, 1);
  const done = await node('bin/ewsgraph.js', 'activate', '--personal');
  assert.deepEqual([done.code, saved().use], [0, 'personal']);
  assert.deepEqual(await node('-e', program), { code: 0, out: 'found 0\n', err: '' });
  assert.equal((await node('bin/ewsgraph.js')).code, 2);
});
