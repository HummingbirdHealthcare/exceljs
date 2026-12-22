const {Readable} = require('stream');

const ExcelJS = verquire('exceljs');

// The streaming reader called Column.fromModel(cols) without the worksheet,
// so the <cols> of a worksheet were dropped and columns had no width.
describe('streaming reader columns', () => {
  it('reads column widths from <cols>', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('cols');
    sheet.columns = [{width: 30}, {width: 5}];
    sheet.addRow([1, 2]);
    const buffer = Buffer.from(await workbook.xlsx.writeBuffer());

    const input = new Readable({read() {}});
    input.push(buffer);
    input.push(null);
    const reader = new ExcelJS.stream.xlsx.WorkbookReader(input, {});
    const widths = [];
    for await (const worksheet of reader) {
      // eslint-disable-next-line no-unused-vars
      for await (const row of worksheet) {
        // columns are read before the rows
      }
      worksheet.columns.forEach(column => widths.push(column.width));
    }
    expect(widths).to.deep.equal([30, 5]);
  });
});
