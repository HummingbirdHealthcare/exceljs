const ExcelJS = verquire('exceljs');

const FILE = './spec/integration/data/test-issue-3000.xlsx';

describe('github issues', () => {
  describe('issue 3000 - streaming reader emits merged cells', () => {
    it('emits mergeCell from WorksheetReader.read()', async () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(FILE, {worksheets: 'emit'});
      const merges = [];
      for await (const worksheetReader of reader) {
        worksheetReader.on('mergeCell', ref => merges.push(ref));
        // eslint-disable-next-line no-await-in-loop
        await worksheetReader.read();
      }
      expect(merges).to.deep.equal(['A2:C4']);
    });

    it('emits mergeCell from WorkbookReader.read()', async () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(FILE, {worksheets: 'emit'});
      const merges = [];
      reader.on('worksheet', worksheet => {
        worksheet.on('mergeCell', ref => merges.push(ref));
      });
      await new Promise((resolve, reject) => {
        reader.on('end', resolve);
        reader.on('error', reject);
        reader.read();
      });
      expect(merges).to.deep.equal(['A2:C4']);
    });
  });
});
