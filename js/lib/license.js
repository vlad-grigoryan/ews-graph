'use strict';
// The license key, checked softly, as in the Python package (src/ewsgraph/licensing), with which it
// shares the license file. The check never stops the library: it gives one LicenseWarning per process.
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { randomUUID } = require('node:crypto');

const POLAR = 'https://api.polar.sh/v1/customer-portal/license-keys/';
const ORGANIZATION_ID = '2878e412-8010-4477-b264-600372ea492d'; // SD Software at Polar
const BENEFIT_ID = '33878a26-939f-46dd-926b-fbb0581e278c'; // "ewsgraph license key"
const BUY_URL = 'https://buy.polar.sh/polar_cl_TIRL3JWNU1LEx8rZI8u1kxKLW1XRXHib1zgYj1b6hAK';
const REVALIDATE_AFTER = 30 * 24 * 3600 * 1000;
const VERSION = 1; // of the license file
const GUID = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
const CODE = 'EWSGRAPH_LICENSE';

const NO_LICENSE = 'no license is recorded on this machine. ewsgraph is free for personal and noncommercial use and for '
  + 'work on open-source projects that depend on it (LICENSE-EXCEPTION.md): record that with `npx ewsgraph activate --personal`. '
  + `Other business use needs a license (see ${BUY_URL}): then run \`npx ewsgraph activate KEY --tenant TENANT\`. `
  + 'ewsgraph works the same either way.';

/** Polar could not be reached, or did not answer as its API says. */
class LicenseServiceError extends Error {}

const iso = (time) => new Date(time).toISOString().replace(/\.\d+Z$/, 'Z');
const mask = (key) => (key.length > 4 ? `…${key.slice(-4)}` : '…');

/** Where the license is recorded: EWSGRAPH_LICENSE_FILE, or the user's config folder. */
function file() {
  const { env, platform } = process;
  if (env.EWSGRAPH_LICENSE_FILE) return env.EWSGRAPH_LICENSE_FILE.replace(/^~(?=$|[\\/])/, () => os.homedir());
  let base = env.XDG_CONFIG_HOME || path.join(os.homedir(), '.config');
  if (platform === 'win32') base = env.APPDATA || path.join(os.homedir(), 'AppData', 'Roaming');
  if (platform === 'darwin') base = path.join(os.homedir(), 'Library', 'Application Support');
  return path.join(base, 'ewsgraph', 'license.json');
}

function load() {
  let record;
  try {
    record = JSON.parse(fs.readFileSync(file(), 'utf8'));
  } catch (error) {
    if (error.code === 'ENOENT') return null;
    throw new Error(`the license file ${file()} cannot be read (${error.code || error.name})`);
  }
  if (!record || record.version !== VERSION) throw new Error(`the license file ${file()} is not one ewsgraph wrote`);
  return record;
}

/** Written for its owner only, since it holds the key, and in one step. */
function save(record) {
  const target = file();
  fs.mkdirSync(path.dirname(target), { recursive: true });
  const temporary = path.join(path.dirname(target), `.license-${randomUUID()}`);
  try {
    fs.writeFileSync(temporary, JSON.stringify({ version: VERSION, ...record }, null, 2), { mode: 0o600 });
    fs.renameSync(temporary, target);
  } catch (error) {
    fs.rmSync(temporary, { force: true });
    throw error;
  }
  return target;
}

/** One request to Polar: {status, body}, with 4xx for a refusal. */
async function ask(action, fields, { fetch = globalThis.fetch, timeout = 10000 } = {}) {
  let response;
  let content;
  try {
    response = await fetch(POLAR + action, {
      method: 'POST', headers: { Accept: 'application/json', 'Content-Type': 'application/json' },
      body: JSON.stringify({ ...fields, organization_id: ORGANIZATION_ID }), redirect: 'manual', signal: AbortSignal.timeout(timeout),
    });
    content = await response.text();
  } catch (error) {
    throw new LicenseServiceError(`Polar could not be reached: ${(error.cause && error.cause.code) || error.name}`);
  }
  const { status } = response;
  if (status === 204) return { status, body: {} };
  let body = null;
  try {
    body = JSON.parse(content);
  } catch { /* said below */ }
  if (!body || typeof body !== 'object' || Array.isArray(body) || status >= 500 || status < 200) throw new LicenseServiceError(`Polar answered HTTP ${status}`);
  return { status, body };
}

const validate = (key, activation, options) => ask('validate', activation ? { key, activation_id: activation } : { key }, options);

/** Why Polar said no, in words. */
function refusal({ status, body }) {
  if (status === 404) return 'Polar does not know this key (it is not an SD Software key, or its activation is gone)';
  if (Array.isArray(body.detail)) return 'the key is not in the form Polar expects';
  return String(body.detail || body.error || `HTTP ${status}`);
}

/** What is wrong with the license for a program that signs in to one of `tenants` (an id, a domain), or null. */
async function problem(tenants, { fetch, now }) {
  const record = load();
  if (!record) return NO_LICENSE;
  if (record.use === 'personal') return null;
  if (!(now - Date.parse(record.validated_at) <= REVALIDATE_AFTER)) {
    let answer;
    try {
      answer = await validate(record.key, record.activation_id, { fetch, timeout: 5000 });
    } catch (error) {
      return `could not check its license again (${error.message}); ewsgraph works the same and tries again on the next start.`;
    }
    record.validated_at = iso(now);
    delete record.error;
    if (answer.status === 200) Object.assign(record, { status: answer.body.status, license_expires_at: answer.body.expires_at });
    else Object.assign(record, { status: 'invalid', error: refusal(answer) });
    try {
      save(record);
    } catch { /* a file mounted read-only: the answer holds for this process */ }
  }
  if (record.status !== 'granted') return `the recorded license does not cover this use: ${record.error || `the key is ${record.status}`}. See ${BUY_URL}.`;
  if (Date.parse(record.license_expires_at) < now) return `the license expired on ${iso(Date.parse(record.license_expires_at)).slice(0, 10)}. See ${BUY_URL}.`;
  // An id can only be compared with an id, a domain with a domain.
  const licensed = String(record.tenant || '').toLowerCase();
  const alike = tenants.filter(Boolean).map((name) => String(name).toLowerCase())
    .filter((name) => (GUID.test(licensed) ? GUID.test(name) : name.includes('.')));
  if (licensed && alike.length && !alike.includes(licensed)) {
    return `the license is activated for tenant ${record.tenant}, this program signs in to ${alike[0]}: a Single App license covers one tenant.`;
  }
  return null;
}

const state = { checked: false };

/** The check, once per process, at the first request. Never throws, and nothing waits for it. */
async function check(tenants = [], { fetch, now = Date.now() } = {}) {
  if (state.checked) return;
  state.checked = true;
  try {
    const found = await problem(tenants, { fetch: fetch || undefined, now });
    if (found) process.emitWarning(`ewsgraph: ${found}`, { type: 'LicenseWarning', code: CODE });
  } catch (error) {
    process.emitWarning(`ewsgraph could not check its license (${error.message}); ewsgraph works the same.`, { type: 'LicenseWarning', code: CODE });
  }
}

/** Records a bought key for a tenant: {done, message}. Throws LicenseServiceError. */
async function activate(key, tenant, options) {
  const no = (message) => ({ done: false, message });
  let answer = await validate(key, null, options);
  if (answer.status !== 200) return no(`Polar did not accept the key: ${refusal(answer)}.`);
  let found = answer.body;
  if (found.benefit_id !== BENEFIT_ID) return no('This is not an ewsgraph license key: this key is for another SD Software product.');
  if (found.status !== 'granted') return no(`The key is ${found.status}: it does not license ewsgraph now.`);
  let activation = null;
  if (found.limit_activations) {
    answer = await ask('activate', { key, label: tenant }, options);
    if (answer.status !== 200) return no(`Polar did not activate the key: ${refusal(answer)}.`);
    activation = answer.body.id || null;
    found = answer.body.license_key || found;
  }
  const when = iso(Date.now());
  const where = save({
    use: 'license', key, tenant, activation_id: activation, status: found.status, license_expires_at: found.expires_at || null,
    benefit_id: found.benefit_id, activated_at: when, validated_at: when,
  });
  return { done: true, message: `Activated for tenant ${tenant}: ewsgraph license. Recorded in ${where}.` };
}

/** Frees the activation, if the license has them, and removes the record. */
async function deactivate(options) {
  const record = load();
  if (!record) return { done: false, message: 'No license is recorded on this machine.' };
  if (record.key && record.activation_id) {
    const answer = await ask('deactivate', { key: record.key, activation_id: record.activation_id }, options);
    if (![200, 204, 404].includes(answer.status)) return { done: false, message: `Polar did not deactivate the key: ${refusal(answer)}.` };
  }
  fs.rmSync(file(), { force: true });
  return { done: true, message: 'Deactivated: the activation is free again, and the license file is removed.' };
}

/** Records personal, noncommercial or open-source-project use. */
function personal() {
  return `Recorded personal, noncommercial or open-source-project use in ${save({ use: 'personal', recorded_at: iso(Date.now()) })}: no license warning from now on.`;
}

/** What is recorded, without the whole key, or null. */
function status() {
  const record = load();
  return record && record.key ? { ...record, key: mask(record.key) } : record;
}

module.exports = { check, activate, deactivate, personal, status, mask, state, LicenseServiceError };
