const fs = require('fs');
const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

// CT_Worksheet ends with ... drawing, legacyDrawing, legacyDrawingHF, drawingHF,
// picture, oleObjects, controls, webPublishItems, tableParts, extLst.
// <legacyDrawing> (comments) used to be written last, after <tableParts> and
// <extLst>.
describe('github issues', () => {
  it('writes the trailing worksheet elements in schema order', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Sheet');
    const imageId = workbook.addImage({
      buffer: fs.readFileSync(`${__dirname}/../data/image.png`),
      extension: 'png',
    });
    sheet.addImage(imageId, {tl: {col: 5, row: 5}, ext: {width: 10, height: 10}});
    sheet.addBackgroundImage(imageId);
    sheet.getCell('A1').value = 'commented';
    sheet.getCell('A1').note = 'a comment';
    sheet.addTable({
      name: 'T',
      ref: 'B2',
      columns: [{name: 'n'}],
      rows: [[1], [2]],
    });
    sheet.addConditionalFormatting({
      ref: 'B3:B4',
      rules: [{type: 'dataBar', cfvo: [{type: 'min'}, {type: 'max'}], color: {argb: 'FF638EC6'}}],
    });

    const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
    const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    const positions = ['<drawing ', '<legacyDrawing ', '<picture ', '<tableParts ', '<extLst>'].map(tag => {
      // the worksheet's own <extLst> is the last one (a data bar rule has one too)
      const index = tag === '<extLst>' ? xml.lastIndexOf(tag) : xml.indexOf(tag);
      expect(index, tag).to.be.above(-1);
      return index;
    });
    expect(positions).to.deep.equal([...positions].sort((a, b) => a - b));

    // and it still loads
    const loaded = new ExcelJS.Workbook();
    await loaded.xlsx.load(await zip.generateAsync({type: 'nodebuffer'}));
    expect(loaded.getWorksheet('Sheet').getCell('A1').note).to.equal('a comment');
  });
});
