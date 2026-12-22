const parseSax = verquire('utils/parse-sax');

describe('parse-sax', () => {
  it('decodes UTF-8 characters split across input chunks', async () => {
    const firstCharacter = Buffer.from('中');
    const chunks = [
      Buffer.concat([Buffer.from('<root>'), firstCharacter.slice(0, 1)]),
      Buffer.concat([firstCharacter.slice(1), Buffer.from('文</root>')]),
    ];
    const text = [];

    async function* input() {
      yield* chunks;
    }

    for await (const events of parseSax(input())) {
      events.forEach(event => {
        if (event.eventType === 'text') {
          text.push(event.value);
        }
      });
    }

    expect(text.join('')).to.equal('中文');
  });

  async function collect(chunks) {
    async function* input() {
      yield* chunks.map(chunk => Buffer.from(chunk));
    }
    const events = [];
    for await (const batch of parseSax(input())) {
      events.push(...batch);
    }
    return events;
  }

  async function expectRejection(promise, message) {
    let error;
    try {
      await promise;
    } catch (caught) {
      error = caught;
    }
    expect(error).to.be.an('error');
    expect(error.message).to.contain(message);
  }

  it('rejects input that ends inside an element', async () => {
    await expectRejection(collect(['<root><row>', '<c>1</c>']), 'unclosed tag');
  });

  it('rejects input that ends inside a tag', async () => {
    await expectRejection(collect(['<root><row a="1']), 'unexpected end');
  });

  it('emits text that is still buffered at the end of input', async () => {
    const events = await collect(['<root/>', '\n']);
    expect(events.map(e => e.eventType)).to.deep.equal([
      'opentag',
      'closetag',
      'text',
    ]);
  });

  it('accepts input with no elements, as before', async () => {
    expect(await collect([''])).to.deep.equal([]);
  });
});
