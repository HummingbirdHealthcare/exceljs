const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

function createWorkbook() {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('s');
  sheet.getCell('A1').value = 'plain';
  sheet.getCell('A2').value = {richText: [{text: 'rich', font: {bold: true}}]};
  sheet.getCell('A3').value = {text: 'link', hyperlink: 'https://example.com'};
  sheet.getCell('A4').value = 'plain';
  return workbook;
}

async function readZip(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
  const contentTypes = await zip.file('[Content_Types].xml').async('string');
  const rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
  return {zip, sheetXml, contentTypes, rels};
}

describe('Workbook.xlsx.write useSharedStrings', () => {
  it('uses shared strings by default', async () => {
    const buffer = await createWorkbook().xlsx.writeBuffer();
    const {zip, sheetXml} = await readZip(buffer);
    expect(zip.file('xl/sharedStrings.xml')).to.be.ok();
    expect(sheetXml).to.contain('t="s"');
  });

  it('writes text inline when useSharedStrings is false', async () => {
    const buffer = await createWorkbook().xlsx.writeBuffer({
      useSharedStrings: false,
    });
    const {zip, sheetXml, contentTypes, rels} = await readZip(buffer);
    expect(zip.file('xl/sharedStrings.xml')).to.equal(null);
    expect(contentTypes).not.to.contain('sharedStrings');
    expect(rels).not.to.contain('sharedStrings');
    expect(sheetXml).not.to.contain('t="s"');
    expect(sheetXml).to.contain('t="inlineStr"');

    const loaded = new ExcelJS.Workbook();
    await loaded.xlsx.load(buffer);
    const sheet = loaded.getWorksheet('s');
    expect(sheet.getCell('A1').value).to.equal('plain');
    expect(sheet.getCell('A2').value).to.deep.equal({
      richText: [{text: 'rich', font: {bold: true}}],
    });
    expect(sheet.getCell('A3').value).to.deep.equal({
      text: 'link',
      hyperlink: 'https://example.com',
    });
    expect(sheet.getCell('A4').value).to.equal('plain');
  });
});
