'use strict';

// Stands in for require('crypto') in the browser bundles (see Gruntfile.js).
// Browserify's default, crypto-browserify, bundles every Node crypto API,
// including elliptic, which has an unfixed advisory and no maintainer.
// exceljs only hashes sheet protection passwords and makes their salts
// (lib/utils/encryptor.js), so this provides just that.

// Only bundled, so it is a devDependency, like core-js in exceljs.browser.js.
// eslint-disable-next-line import/no-extraneous-dependencies, node/no-unpublished-require
const createHash = require('create-hash/browser');

const HASHES = [
  'sha1',
  'sha224',
  'sha256',
  'sha384',
  'sha512',
  'md5',
  'rmd160',
];

// getRandomValues fills at most 65536 bytes per call.
const MAX_RANDOM_BYTES = 65536;

function randomBytes(size) {
  // eslint-disable-next-line node/no-unsupported-features/node-builtins
  const {crypto} = globalThis;
  const bytes = new Uint8Array(size);
  for (let i = 0; i < size; i += MAX_RANDOM_BYTES) {
    crypto.getRandomValues(bytes.subarray(i, i + MAX_RANDOM_BYTES));
  }
  return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

module.exports = {
  createHash,
  getHashes: () => HASHES.slice(),
  randomBytes,
};
