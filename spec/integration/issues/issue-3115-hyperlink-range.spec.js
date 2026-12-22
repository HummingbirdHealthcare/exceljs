const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');
const WorkSheetXform = verquire('xlsx/xform/sheet/worksheet-xform');

describe('github issues', () => {
  it('issue 3115 - reads a hyperlink shared by a range of cells', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Links');
    const target = 'https://example.com/shared';
    sheet.getCell('A1').value = {text: 'single', hyperlink: 'https://example.com/single'};
    sheet.getCell('B2').value = {text: 'first', hyperlink: target};
    sheet.getCell('C2').value = 'second';
    sheet.getCell('B4').value = 'third';
    sheet.getCell('C4').value = 'last';
    sheet.getCell('D4').value = 'outside';

    // Excel can write a single hyperlink ref for an entire pasted rectangle.
    const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
    const path = 'xl/worksheets/sheet1.xml';
    const xml = await zip.file(path).async('string');
    zip.file(path, xml.replace('<hyperlink ref="B2"', '<hyperlink ref="B2:C4"'));

    const loaded = new ExcelJS.Workbook();
    await loaded.xlsx.load(await zip.generateAsync({type: 'nodebuffer'}));
    const links = loaded.getWorksheet('Links');
    expect(links.getCell('B2').value).to.deep.equal({text: 'first', hyperlink: target});
    expect(links.getCell('C2').value).to.deep.equal({text: 'second', hyperlink: target});
    expect(links.getCell('B4').value).to.deep.equal({text: 'third', hyperlink: target});
    expect(links.getCell('C4').value).to.deep.equal({text: 'last', hyperlink: target});
    expect(links.getCell('A1').hyperlink).to.equal('https://example.com/single');
    expect(links.getCell('D4').value).to.equal('outside');
  });

  it('issue 3115 - stops applying range hyperlinks past the work limit', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Links');
    for (let r = 1; r <= 50; r++) {
      sheet.getRow(r).values = ['a', 'b', 'c'];
    }
    sheet.getCell('A1').value = {text: 'a', hyperlink: 'https://example.com/'};
    const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
    const path = 'xl/worksheets/sheet1.xml';
    const xml = await zip.file(path).async('string');
    zip.file(path, xml.replace('<hyperlink ref="A1"', '<hyperlink ref="A1:C50"'));
    const buffer = await zip.generateAsync({type: 'nodebuffer'});

    const linked = async () => {
      const loaded = new ExcelJS.Workbook();
      await loaded.xlsx.load(buffer);
      let count = 0;
      loaded.getWorksheet('Links').eachRow(row =>
        row.eachCell(cell => {
          if (cell.hyperlink) count++;
        })
      );
      return count;
    };

    expect(await linked()).to.equal(150);
    const max = WorkSheetXform.MAX_HYPERLINK_RANGE_WORK;
    WorkSheetXform.MAX_HYPERLINK_RANGE_WORK = 40;
    try {
      // 10 rows of 1 check + 3 cells each fit in 40
      expect(await linked()).to.equal(30);
    } finally {
      WorkSheetXform.MAX_HYPERLINK_RANGE_WORK = max;
    }
  });
});
