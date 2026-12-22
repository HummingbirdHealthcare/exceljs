const Stream = require('readable-stream');

const Excel = verquire('exceljs');

describe('Workbook Writer', () => {
  it('returns undefined for non-existant sheet', () => {
    const stream = new Stream.Writable({
      write: function noop() {},
    });
    const wb = new Excel.stream.xlsx.WorkbookWriter({
      stream,
    });
    wb.addWorksheet('first');
    expect(wb.getWorksheet('w00t')).to.equal(undefined);
  });

  it('rejects an image extension that is not letters and digits', () => {
    const stream = new Stream.Writable({
      write: function noop() {},
    });
    const wb = new Excel.stream.xlsx.WorkbookWriter({stream});
    expect(() =>
      wb.addImage({buffer: Buffer.from(''), extension: 'png/../../evil'})
    ).to.throw('Invalid image extension');
    expect(wb.media).to.have.length(0);
    expect(wb.addImage({buffer: Buffer.from(''), extension: 'jpeg'})).to.equal(
      0
    );
  });
});
