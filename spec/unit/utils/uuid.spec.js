/* eslint-disable node/no-unsupported-features/node-builtins */
// global crypto: available in Node 22, labelled stable from Node 23

const uuidv4 = verquire('utils/uuid');

const V4 =
  /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;

describe('uuidv4', () => {
  it('returns a random v4 UUID', () => {
    const a = uuidv4();
    expect(a).to.match(V4);
    expect(uuidv4()).not.to.equal(a);
  });

  describe('without crypto.randomUUID (insecure browser context)', () => {
    beforeEach(() => {
      globalThis.crypto.randomUUID = undefined;
    });
    afterEach(() => {
      delete globalThis.crypto.randomUUID;
    });

    it('builds one from getRandomValues', () => {
      expect(typeof globalThis.crypto.randomUUID).to.equal('undefined');
      const a = uuidv4();
      expect(a).to.match(V4);
      expect(uuidv4()).not.to.equal(a);
    });
  });
});
