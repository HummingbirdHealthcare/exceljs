'use strict';

// A random (v4) UUID. Uses Web Crypto, which Node and browsers both provide,
// instead of require('crypto'): browserify replaces that with
// crypto-browserify, which has no randomUUID. randomUUID itself only exists
// in secure contexts (https, localhost), so fall back to getRandomValues.
function uuidv4() {
  // global crypto: available in Node 22, labelled stable from Node 23
  // eslint-disable-next-line node/no-unsupported-features/node-builtins
  const {crypto} = globalThis;
  if (typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  const bytes = crypto.getRandomValues(new Uint8Array(16));
  /* eslint-disable no-bitwise */
  bytes[6] = (bytes[6] & 0x0f) | 0x40; // version 4
  bytes[8] = (bytes[8] & 0x3f) | 0x80; // RFC 4122 variant
  /* eslint-enable no-bitwise */
  const hex = Array.from(bytes, b => b.toString(16).padStart(2, '0')).join('');
  return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}`;
}

module.exports = uuidv4;
