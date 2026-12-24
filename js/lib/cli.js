'use strict';
const { parseArgs } = require('node:util');
const license = require('./license');

const TENANT = /^(?:[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}|(?=.{1,253}$)[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?(?:\.[a-z0-9-]{1,63})+)$/i;
const USAGE = `Usage:
  ewsgraph activate --personal             personal, noncommercial or open-source-project use: no key
  ewsgraph activate KEY --tenant TENANT    a bought key, for the tenant your program signs in to
  ewsgraph activate --status               what is recorded
  ewsgraph activate --deactivate           free the activation and remove the record

ewsgraph works the same without a record; it only stops the license warning.`;

/** Runs the command. Gives the exit code: 0 done, 1 refused, 2 usage, 3 Polar could not be reached. */
async function run(argv, { out = console.log, err = console.error, fetch } = {}) {
  const usage = (message) => { err(message); return 2; };
  let options;
  let words;
  try {
    ({ values: options, positionals: words } = parseArgs({
      args: argv, allowPositionals: true,
      options: {
        tenant: { type: 'string' }, personal: { type: 'boolean' }, status: { type: 'boolean' }, deactivate: { type: 'boolean' }, help: { type: 'boolean', short: 'h' },
      },
    }));
  } catch (error) {
    return usage(`${error.message}\n\n${USAGE}`);
  }
  if (options.help) { out(USAGE); return 0; }
  const [command, given, ...rest] = words;
  const modes = ['personal', 'status', 'deactivate'].filter((name) => options[name]);
  if (command !== 'activate' || rest.length || modes.length > 1) return usage(USAGE);
  if (modes.length && (given || options.tenant)) return usage(`--${modes[0]} takes no key and no tenant.`);
  const key = (given || '').trim();
  try {
    if (options.status) {
      const record = license.status();
      out(record ? JSON.stringify(record, null, 2) : 'No license is recorded.');
      return 0;
    }
    if (options.personal) { out(license.personal()); return 0; }
    let result;
    if (options.deactivate) result = await license.deactivate({ fetch });
    else {
      const tenant = (options.tenant || '').trim();
      if (!key || !tenant) return usage('Give the key and --tenant (the Directory (tenant) ID or primary domain), or --personal, --status or --deactivate.');
      if (!TENANT.test(tenant)) return usage(`--tenant "${tenant}" is neither a GUID nor a domain name.`);
      result = await license.activate(key, tenant, { fetch });
    }
    (result.done ? out : err)(key ? result.message.split(key).join(license.mask(key)) : result.message);
    return result.done ? 0 : 1;
  } catch (error) {
    if (error instanceof license.LicenseServiceError) {
      err(`${error.message}. Nothing was changed; ewsgraph works the same. Try again later.`);
      return 3;
    }
    err(error.message);
    return 1;
  }
}

module.exports = { run };
