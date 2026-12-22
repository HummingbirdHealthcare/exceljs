const {slideFormula} = verquire('utils/shared-formula');

describe('shared-formula', () => {
  describe('slideFormula', () => {
    const expectations = [
      {args: ['A1+1', 'A2', 'A3'], result: 'A2+1'},
      {args: ['A1+1', 'A2', 'B2'], result: 'B1+1'},
      {args: ['SUM(A1:A10)', 'A11', 'B11'], result: 'SUM(B1:B10)'},
      {args: ['$A$1+A1', 'A2', 'A3'], result: '$A$1+A2'},
      {args: ['$A$1+A1', 'A2', 'B2'], result: '$A$1+B1'},
      {args: ['$A1+A1', 'A2', 'A3'], result: '$A2+A2'},
      {args: ['$A1+A1', 'A2', 'B2'], result: '$A1+B1'},
      {args: ['A$1+A1', 'A2', 'A3'], result: 'A$1+A2'},
      {args: ['A$1+A1', 'A2', 'B2'], result: 'B$1+B1'},
      {args: ['Sheet1!A1+B1', 'A1', 'B2'], result: 'Sheet1!B2+C2'},
      {args: ['AB1!C2+AB1', 'A1', 'A2'], result: 'AB1!C3+AB2'},
      {args: ['LOG10(A1)', 'A1', 'A2'], result: 'LOG10(A2)'},
      {args: ['\'My Sheet\'!A1-XFE1', 'A1', 'B1'], result: '\'My Sheet\'!B1-XFE1'},
      {args: ['A1-B1-C1', 'A1', 'A2'], result: 'A2-B2-C2'},
    ];
    expectations.forEach(({args, result}) => {
      it(`${args[0]} from ${args[1]} to ${args[2]}`, () => {
        expect(slideFormula(...args)).to.equal(result);
      });
    });

    it('slides a formula with a long run of name characters in linear time', () => {
      const dashes = '-'.repeat(60000);
      const start = Date.now();
      expect(slideFormula(`${dashes}A1`, 'A1', 'A2')).to.equal(`${dashes}A2`);
      expect(
        slideFormula(`${'a-'.repeat(30000)}!x`, 'A1', 'A2')
      ).to.have.length(60002);
      expect(Date.now() - start).to.be.below(500);
    });
  });
});
