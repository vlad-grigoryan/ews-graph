'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const lib = require('ews-javascript-api');
const ewsgraph = require('..');

test('everything the library exports is here, by require and by import', async () => {
  const imported = await import('../index.js');
  for (const name of [...Object.keys(lib), 'GraphCredentials']) {
    assert.ok(name in ewsgraph, name);
    assert.ok(name in imported, `import { ${name} }`);
  }
  const replaced = Object.keys(lib).filter((name) => ewsgraph[name] !== lib[name]);
  assert.deepEqual(replaced.sort(), ['AutodiscoverService', 'ExchangeService']);
});
