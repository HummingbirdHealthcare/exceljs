/* eslint-disable no-await-in-loop */
const {Readable} = require('stream');
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

// Element names that exist on Object.prototype. A parser that looks up child
// parsers with map[name] picks these up and throws a TypeError.
const NAMES = ['constructor', 'toString', '__proto__'];

async function createWorkbookBuffer() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet');
  ws.getCell('A1').value = 'text';
  ws.getCell('A1').note = 'a note';
  ws.getCell('A2').value = {richText: [{text: 'rich', font: {bold: true}}]};
  ws.getCell('B2').value = {text: 'link', hyperlink: 'http://example.com'};
  ws.getCell('B3').value = 3;
  ws.getCell('B3').numFmt = '0.00';
  ws.addTable({name: 'T1', ref: 'D1', columns: [{name: 'a'}], rows: [[1]]});
  ws.addConditionalFormatting({
    ref: 'A1:A3',
    rules: [
      {type: 'expression', formulae: ['A1>1'], style: {font: {bold: true}}},
    ],
  });
  ws.dataValidations.add('C1', {type: 'list', formulae: ['"a,b"']});
  wb.definedNames.add('Sheet!$A$1', 'name1');
  return wb.xlsx.writeBuffer();
}

async function readAllStreaming(buffer) {
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(
    Readable.from([buffer]),
    {
      sharedStrings: 'cache',
      hyperlinks: 'emit',
      styles: 'cache',
      worksheets: 'emit',
    }
  );
  // eslint-disable-next-line no-unused-vars
  for await (const worksheet of reader) {
    // eslint-disable-next-line no-unused-vars
    for await (const row of worksheet) {
      // just read
    }
  }
}

describe('Element names that exist on Object.prototype', function() {
  this.timeout(60000);

  it('do not make loading throw a TypeError', async () => {
    const buffer = await createWorkbookBuffer();
    const zip = await JSZip.loadAsync(buffer);
    const parts = Object.keys(zip.files).filter(name =>
      /\.(xml|rels|vml)$/.test(name)
    );
    const typeErrors = [];

    for (const part of parts) {
      const xml = await zip.file(part).async('string');
      for (const name of NAMES) {
        // add <name/> as the first child of every element that has children
        const injected = xml.replace(
          /(<[A-Za-z][^<>]*[^/]>)(?=<)/g,
          `$1<${name}/>`
        );
        const zip2 = await JSZip.loadAsync(buffer);
        zip2.file(part, injected);
        const buffer2 = await zip2.generateAsync({type: 'nodebuffer'});

        for (const [how, read] of [
          ['load', () => new ExcelJS.Workbook().xlsx.load(buffer2)],
          ['stream', () => readAllStreaming(buffer2)],
        ]) {
          try {
            await read();
          } catch (error) {
            if (error instanceof TypeError) {
              typeErrors.push(`${how} ${part} <${name}/>: ${error.message}`);
            }
          }
        }
      }
    }

    expect(typeErrors).to.deep.equal([]);
  });

  it('do not collide with part names', async () => {
    const buffer = await createWorkbookBuffer();
    const zip = await JSZip.loadAsync(buffer);
    // a table part named after an Object.prototype property
    const tablePath = Object.keys(zip.files).find(name =>
      /^xl\/tables\/table\d+\.xml$/.test(name)
    );
    const tableXml = await zip.file(tablePath).async('string');
    zip.remove(tablePath);
    zip.file('xl/tables/constructor.xml', tableXml);
    const relsPath = 'xl/worksheets/_rels/sheet1.xml.rels';
    const rels = await zip.file(relsPath).async('string');
    zip.file(
      relsPath,
      rels.replace(/tables\/table\d+\.xml/, 'tables/constructor.xml')
    );
    const buffer2 = await zip.generateAsync({type: 'nodebuffer'});

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buffer2);
    expect(wb.getWorksheet('Sheet').getCell('A1').value).to.equal('text');
  });
});
