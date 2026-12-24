'use strict';
// Everything ews-javascript-api exports, with the two services and the credentials that work on
// Microsoft Graph. Written as spreads of require(): Node finds the names for `import { ... }` in them.
module.exports = {
  ...require('ews-javascript-api'),
  ...require('./lib/service'),
};
