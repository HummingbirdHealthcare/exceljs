const DataValidations = verquire('doc/data-validations');

describe('DataValidations', () => {
  const list = {type: 'list', formulae: ['"a,b"']};
  const whole = {type: 'whole', formulae: [1]};

  it('finds cell and range entries', () => {
    const dv = new DataValidations({A1: list, 'C1:D10': whole});
    expect(dv.find('A1')).to.equal(list);
    expect(dv.find('D5')).to.equal(whole);
    expect(dv.find('E5')).to.be.undefined();
  });

  it('sees range entries added or removed after a find', () => {
    const dv = new DataValidations();
    expect(dv.find('B2')).to.be.undefined();
    dv.add('A1:C3', list);
    expect(dv.find('B2')).to.equal(list);
    dv.remove('A1:C3');
    expect(dv.find('B2')).to.be.undefined();
    dv.model = {'B1:B5': whole};
    expect(dv.find('B2')).to.equal(whole);
  });

  it('misses quickly when the model holds many cell entries', () => {
    const model = {'Z1:Z1048576': whole};
    for (let i = 1; i <= 200000; i++) {
      model[`A${i}`] = list;
    }
    const dv = new DataValidations(model);
    const start = Date.now();
    for (let i = 1; i <= 100; i++) {
      expect(dv.find(`B${i}`)).to.be.undefined();
    }
    expect(dv.find('Z7')).to.equal(whole);
    expect(Date.now() - start).to.be.below(1000);
  });
});
