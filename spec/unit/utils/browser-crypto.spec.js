const crypto = require('crypto');
const Module = require('module');

const browserCrypto = verquire('utils/browser-crypto');

// Loads lib/utils/encryptor.js with require('crypto') answered by
// browser-crypto, the way the browser bundles build it.
function loadBrowserEncryptor() {
  const encryptorPath = require.resolve('../../../lib/utils/encryptor');
  const {require: originalRequire} = Module.prototype;
  delete require.cache[encryptorPath];
  Module.prototype.require = function(id) {
    return id === 'crypto' ? browserCrypto : originalRequire.call(this, id);
  };
  try {
    // eslint-disable-next-line import/no-dynamic-require
    return require(encryptorPath);
  } finally {
    Module.prototype.require = originalRequire;
    delete require.cache[encryptorPath];
  }
}

describe('browser-crypto', () => {
  it('hashes like Node crypto', () => {
    const data = Buffer.from('Hello, World! \u00e4\u4e2d', 'utf8');
    for (const algorithm of browserCrypto.getHashes()) {
      const expected = crypto.createHash(algorithm).update(data).digest();
      const actual = browserCrypto.createHash(algorithm).update(data).digest();
      expect(actual.equals(expected), algorithm).to.equal(true);
    }
  });

  it('lists sha512, which sheet protection uses', () => {
    expect(browserCrypto.getHashes()).to.include('sha512');
  });

  it('makes random bytes as a Buffer', () => {
    const a = browserCrypto.randomBytes(16);
    const b = browserCrypto.randomBytes(16);
    expect(Buffer.isBuffer(a)).to.equal(true);
    expect(a).to.have.length(16);
    expect(a.equals(b)).to.equal(false);
    expect(browserCrypto.randomBytes(0)).to.have.length(0);
  });

  it('makes more random bytes than getRandomValues allows at once', () => {
    const chunk = 65536;
    const size = chunk + chunk + 10;
    const bytes = browserCrypto.randomBytes(size);
    expect(bytes).to.have.length(size);
    // the last chunk was filled too
    expect(bytes.subarray(-10).some(b => b !== 0)).to.equal(true);
  });

  it('gives encryptor the same sheet protection hash as Node crypto', () => {
    const Encryptor = loadBrowserEncryptor();
    const args = ['p\u00e4ssword', 'SHA512', 'c2FsdHNhbHRzYWx0c2FsdA==', 1000];
    const expected =
      'iERckJD+Dbqv6T0fRve7zV0qRwyy2FHINyXlsSGFyBwWgBMZYBD2EekXwPi3D9F28Xu1ldYopSYFTNZZ9vVWMw==';
    expect(Encryptor.convertPasswordToHash(...args)).to.equal(expected);
    expect(verquire('utils/encryptor').convertPasswordToHash(...args)).to.equal(
      expected
    );
    expect(Encryptor.randomBytes(16)).to.have.length(16);
  });
});
