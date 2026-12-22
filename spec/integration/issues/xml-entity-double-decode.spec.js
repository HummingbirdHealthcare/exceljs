const JSZip = require('jszip');
const {Readable} = require('stream');

const ExcelJS = verquire('exceljs');

function toStream(buffer) {
  const input = new Readable({read() {}});
  input.push(buffer);
  input.push(null);
  return input;
}

// The XML parser already turns entities into characters, so text that
// contains a literal entity (written as &amp;lt;) must load as that literal.
describe('github issues', () => {
  describe('entity text is decoded once', () => {
    let buffer;

    before(async () => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('a &lt; b');
      sheet.getCell('A1').value = {formula: 'B1', result: 'x &lt; y'};
      sheet.getCell('A2').value = 'placeholder';
      const written = await workbook.xlsx.writeBuffer();

      // ExcelJS writes plain strings to sharedStrings; rewrite A2 as a
      // t="str" cell, which other producers write.
      const zip = await JSZip.loadAsync(written);
      const sheetXml = await zip
        .file('xl/worksheets/sheet1.xml')
        .async('string');
      const patched = sheetXml.replace(
        /<c r="A2"([^>]*?) t="s"([^>]*)><v>\d+<\/v><\/c>/,
        '<c r="A2"$1 t="str"$2><v>&amp;amp; &amp;gt;</v></c>'
      );
      expect(patched).to.not.equal(sheetXml);
      zip.file('xl/worksheets/sheet1.xml', patched);
      buffer = await zip.generateAsync({type: 'nodebuffer'});
    });

    it('when loading the workbook', async () => {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(buffer);
      const sheet = workbook.worksheets[0];
      expect(sheet.name).to.equal('a &lt; b');
      expect(sheet.getCell('A1').value.result).to.equal('x &lt; y');
      expect(sheet.getCell('A2').value).to.equal('&amp; &gt;');
    });

    it('when streaming the workbook', async () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(buffer), {
        sharedStrings: 'cache',
      });
      const values = [];
      for await (const worksheet of reader) {
        for await (const row of worksheet) {
          values.push(row.getCell(1).value);
        }
      }
      expect(values[0].result).to.equal('x &lt; y');
      expect(values[1]).to.equal('&amp; &gt;');
    });
  });
});
