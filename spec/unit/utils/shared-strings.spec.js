const SharedStrings = verquire('utils/shared-strings');

describe('SharedStrings', () => {
  it('Stores and shares string values', () => {
    const ss = new SharedStrings();

    const iHello = ss.add('Hello');
    const iHelloV2 = ss.add('Hello');
    const iGoodbye = ss.add('Goodbye');

    expect(iHello).to.equal(iHelloV2);
    expect(iGoodbye).to.not.equal(iHelloV2);

    expect(ss.count).to.equal(2);
    expect(ss.totalRefs).to.equal(3);
  });

  it('Does not escape values', () => {
    // that's the job of the xml utils
    const ss = new SharedStrings();

    const iXml = ss.add('<tag>value</tag>');
    const iAmpersand = ss.add('&');

    expect(ss.getString(iXml)).to.equal('<tag>value</tag>');
    expect(ss.getString(iAmpersand)).to.equal('&');
  });

  it('Keeps distinct rich text values apart', () => {
    const ss = new SharedStrings();

    const iOne = ss.add({richText: [{text: 'value 1'}]});
    const iTwo = ss.add({richText: [{text: 'value 2'}]});
    const iOneV2 = ss.add({richText: [{text: 'value 1'}]});

    expect(iOne).to.not.equal(iTwo);
    expect(iOneV2).to.equal(iOne);
    expect(ss.getString(iTwo)).to.deep.equal({richText: [{text: 'value 2'}]});
    expect(ss.count).to.equal(2);
  });

  it('Does not confuse rich text with a plain string', () => {
    const ss = new SharedStrings();
    const rich = {richText: [{text: 'x'}]};

    const iPlain = ss.add(JSON.stringify(rich));
    const iObject = ss.add('[object Object]');
    const iRich = ss.add(rich);

    expect(iRich).to.not.equal(iPlain);
    expect(iRich).to.not.equal(iObject);
    expect(ss.getString(iRich)).to.equal(rich);
  });
});
