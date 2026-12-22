const JSZip = require('jszip');
const {Readable} = require('stream');

const ExcelJS = verquire('exceljs');

function toStream(buffer) {
  const input = new Readable({read() {}});
  input.push(buffer);
  input.push(null);
  return input;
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

async function streamAll(buffer) {
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(buffer), {});
  for await (const worksheet of reader) {
    // eslint-disable-next-line no-unused-vars
    for await (const row of worksheet) {
      // consume
    }
  }
}

// A worksheet part that was cut off mid-file must fail to load rather than
// load as a sheet with the trailing rows silently missing.
describe('github issues', () => {
  describe('truncated XML part', () => {
    let truncated;

    before(async () => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('data');
      for (let i = 1; i <= 50; i++) {
        sheet.addRow([i, `row ${i}`]);
      }
      const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
      const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
      zip.file(
        'xl/worksheets/sheet1.xml',
        xml.slice(0, xml.indexOf('<row r="30"'))
      );
      truncated = await zip.generateAsync({type: 'nodebuffer'});
    });

    it('rejects when loading the workbook', async () => {
      await expectRejection(
        new ExcelJS.Workbook().xlsx.load(truncated),
        'unclosed tag'
      );
    });

    it('rejects when streaming the workbook', async () => {
      await expectRejection(streamAll(truncated), 'unclosed tag');
    });

    it('still loads a complete workbook', async () => {
      const workbook = new ExcelJS.Workbook();
      workbook.addWorksheet('data').addRow([1, 'one']);
      const buffer = await workbook.xlsx.writeBuffer();
      const loaded = new ExcelJS.Workbook();
      await loaded.xlsx.load(buffer);
      expect(loaded.getWorksheet('data').getCell('B1').value).to.equal('one');
      await streamAll(buffer);
    });
  });
});
