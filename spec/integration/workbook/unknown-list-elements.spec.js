const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

describe('Unknown elements inside lists', () => {
  it('keep the list items after them', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet');
    ws.getCell('A1').value = 1;
    ws.getCell('A1').font = {bold: true};
    ws.getCell('A1').fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: {argb: 'FF00FF00'},
    };
    ws.getCell('A1').border = {top: {style: 'thin'}};
    const buffer = await wb.xlsx.writeBuffer();

    const zip = await JSZip.loadAsync(buffer);
    const styles = await zip.file('xl/styles.xml').async('string');
    // an element exceljs doesn't know, first in each list
    zip.file(
      'xl/styles.xml',
      styles.replace(
        /(<(fonts|fills|borders|cellXfs)\b[^>]*>)/g,
        '$1<x:unknown><x:inner/></x:unknown>'
      )
    );

    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(await zip.generateAsync({type: 'nodebuffer'}));
    const cell = wb2.getWorksheet('Sheet').getCell('A1');
    expect(cell.font.bold).to.equal(true);
    expect(cell.fill.fgColor.argb).to.equal('FF00FF00');
    expect(cell.border.top.style).to.equal('thin');
  });
});
