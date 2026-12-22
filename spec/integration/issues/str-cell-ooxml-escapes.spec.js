const JSZip = require('jszip');
const {PassThrough, Readable} = require('stream');

const ExcelJS = verquire('exceljs');

function toStream(buffer) {
  const input = new Readable({read() {}});
  input.push(buffer);
  input.push(null);
  return input;
}

async function streamCells(buffer) {
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(buffer), {
    hyperlinks: 'cache',
  });
  const values = {};
  for await (const worksheet of reader) {
    for await (const row of worksheet) {
      row.eachCell((cell, col) => {
        values[`${row.number}:${col}`] = cell.value;
      });
    }
  }
  return values;
}

// <v> holds an OOXML string (ST_Xstring), like <t>: a character can be
// written as _xHHHH_, so text that already looks like one must be escaped.
describe('github issues', () => {
  describe('t="str" cell values with _xHHHH_ text', () => {
    let buffer;

    before(async () => {
      // Without shared strings, plain and hyperlink text is written as
      // t="str" too. (The streaming writer honours useSharedStrings.)
      const stream = new PassThrough();
      const chunks = [];
      stream.on('data', chunk => chunks.push(chunk));
      const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({
        stream,
        useSharedStrings: false,
      });
      const sheet = workbook.addWorksheet('s');
      sheet.getCell('A1').value = {formula: 'B1', result: 'code _x0041_'};
      sheet.getCell('A2').value = 'plain _x0042_';
      sheet.getCell('A3').value = {
        text: 'link _x0043_',
        hyperlink: 'https://example.com',
      };
      sheet.commit();
      await workbook.commit();
      buffer = Buffer.concat(chunks);
    });

    it('escapes them when writing', async () => {
      const zip = await JSZip.loadAsync(buffer);
      const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
      expect(xml).to.contain('<v>code _x005F_x0041_</v>');
      expect(xml).to.contain('<v>plain _x005F_x0042_</v>');
      expect(xml).to.contain('<v>link _x005F_x0043_</v>');
    });

    it('round-trips them when loading the workbook', async () => {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(buffer);
      const sheet = workbook.getWorksheet('s');
      expect(sheet.getCell('A1').value.result).to.equal('code _x0041_');
      expect(sheet.getCell('A2').value).to.equal('plain _x0042_');
      expect(sheet.getCell('A3').value.text).to.equal('link _x0043_');
    });

    it('round-trips them when streaming the workbook', async () => {
      const values = await streamCells(buffer);
      expect(values['1:1'].result).to.equal('code _x0041_');
      expect(values['2:1']).to.equal('plain _x0042_');
    });

    it('decodes escapes other producers write', async () => {
      const zip = await JSZip.loadAsync(buffer);
      const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
      zip.file(
        'xl/worksheets/sheet1.xml',
        xml.replace('<v>plain _x005F_x0042_</v>', '<v>line_x000D_break</v>')
      );
      const patched = await zip.generateAsync({type: 'nodebuffer'});

      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(patched);
      expect(workbook.getWorksheet('s').getCell('A2').value).to.equal(
        'line\rbreak'
      );
      expect((await streamCells(patched))['2:1']).to.equal('line\rbreak');
    });
  });
});
