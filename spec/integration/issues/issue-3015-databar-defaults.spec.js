const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

describe('github issues', () => {
  it('issue 3015 - writes a data bar rule that has no cfvo or color', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('S');
    sheet.addRows([[1], [2], [3]]);
    sheet.addConditionalFormatting({ref: 'A1:A3', rules: [{type: 'dataBar'}]});

    const buffer = await workbook.xlsx.writeBuffer();
    const zip = await JSZip.loadAsync(buffer);
    const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    const dataBar = xml.match(/<dataBar>.*?<\/dataBar>/)[0];
    expect(dataBar).to.equal('<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>');
    expect(xml).to.match(/<x14:dataBar[^>]*><x14:cfvo type="min"\/><x14:cfvo type="max"\/>/);

    const loaded = new ExcelJS.Workbook();
    await loaded.xlsx.load(buffer);
    const [rule] = loaded.getWorksheet('S').conditionalFormattings[0].rules;
    expect(rule.type).to.equal('dataBar');
    expect(rule.cfvo.map(cfvo => cfvo.type)).to.deep.equal(['min', 'max']);
  });
});
