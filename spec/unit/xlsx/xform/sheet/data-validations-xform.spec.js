const testXformHelper = require('../test-xform-helper');

const DataValidationsXform = verquire(
  'xlsx/xform/sheet/data-validations-xform'
);

const expectations = [
  {
    title: 'list type',
    create: () => new DataValidationsXform(),
    preparedModel: {
      E1: {
        type: 'list',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: ['Ducks'],
      },
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="E1">
          <formula1>Ducks</formula1>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'whole type',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A1: {
        type: 'whole',
        operator: 'between',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: [5, 10],
      },
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="whole" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A1">
          <formula1>5</formula1>
          <formula2>10</formula2>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'decimal type',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A1: {
        type: 'decimal',
        operator: 'notBetween',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: [5, 10],
      },
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="decimal" operator="notBetween" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A1">
          <formula1>5</formula1>
          <formula2>10</formula2>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'custom type',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A1: {
        type: 'custom',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: ['OR(C21=5,C21=7)'],
      },
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="custom" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A1">
          <formula1>OR(C21=5,C21=7)</formula1>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'parse open office',
    create: () => new DataValidationsXform(),
    xml: `
      <dataValidations count="1">
        <dataValidation type="whole" allowBlank="true" showInputMessage="false" sqref="A1">
          <formula1>5</formula1>
          <formula2>10</formula2>
        </dataValidation>
      </dataValidations>
    `,
    parsedModel: {
      A1: {
        type: 'whole',
        operator: 'between',
        allowBlank: true,
        showInputMessage: false,
        formulae: [5, 10],
      },
    },
    tests: ['parse'],
  },
  {
    title: 'optimised',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A1: {type: 'whole', operator: 'between', formulae: [5, 10]},
      A2: {type: 'whole', operator: 'between', formulae: [5, 10]},
      B1: {type: 'whole', operator: 'between', formulae: [5, 10]},
      B2: {type: 'whole', operator: 'between', formulae: [5, 10]},
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="whole" sqref="A1:B2">
          <formula1>5</formula1>
          <formula2>10</formula2>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'parse'],
  },
];

function parseSqref(sqref) {
  const xform = new DataValidationsXform();
  xform.parseOpen({name: 'dataValidations'});
  xform.parseOpen({name: 'dataValidation', attributes: {type: 'list', sqref}});
  xform.parseClose('dataValidation');
  xform.parseClose('dataValidations');
  return xform.model;
}

describe('DataValidationsXform', () => {
  testXformHelper(expectations);

  it('keeps a huge range as one entry instead of expanding it', () => {
    const model = parseSqref('A1:XFD1048576');
    expect(Object.keys(model)).to.deep.equal(['A1:XFD1048576']);
  });

  it('still expands small ranges cell by cell', () => {
    const model = parseSqref('A1:B2 D4');
    expect(Object.keys(model).sort()).to.deep.equal(['A1', 'A2', 'B1', 'B2', 'D4']);
  });

  it('skips an invalid range instead of failing or expanding it', () => {
    // https://github.com/exceljs/exceljs/issues/3093
    const model = parseSqref('A2:83333-3333 C3');
    expect(Object.keys(model)).to.deep.equal(['C3']);
  });

  it('does not set the prototype of the model from a sqref', () => {
    const model = parseSqref('__proto__');
    expect(Object.getPrototypeOf(model)).to.equal(null);
  });

  it('writes a kept range back as the same sqref', () => {
    const xform = new DataValidationsXform();
    const xml = xform.toXml({'A1:A1048576': {type: 'list', formulae: ['"a,b"']}});
    expect(xml).to.include('sqref="A1:A1048576"');
  });
});
