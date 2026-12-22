const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

async function sheetXml(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  return zip.file('xl/worksheets/sheet1.xml').async('string');
}

async function written(rules) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('S');
  sheet.addRows([[1], [2], [3], [4], [5]]);
  sheet.addConditionalFormatting({ref: 'A1:A5', rules});
  const buffer = await workbook.xlsx.writeBuffer();
  return {buffer, xml: await sheetXml(buffer)};
}

const cfvoOf = xml =>
  [...xml.matchAll(/<cfvo type="(\w+)" val="(\d+)"\/>/g)].map(
    m => `${m[1]}:${m[2]}`
  );
const extCfvoOf = xml =>
  [
    ...xml.matchAll(/<x14:cfvo type="(\w+)"><xm:f>(\d+)<\/xm:f><\/x14:cfvo>/g),
  ].map(m => `${m[1]}:${m[2]}`);

describe('github issues', () => {
  describe('icon set rule written without cfvo', () => {
    it('gets one threshold per icon in the standard rule', async () => {
      const {buffer, xml} = await written([
        {type: 'iconSet', iconSet: '3TrafficLights'},
      ]);
      expect(cfvoOf(xml)).to.deep.equal([
        'percent:0',
        'percent:33',
        'percent:67',
      ]);

      const loaded = new ExcelJS.Workbook();
      await loaded.xlsx.load(buffer);
      const [rule] = loaded.getWorksheet('S').conditionalFormattings[0].rules;
      expect(rule.cfvo.map(c => `${c.type}:${c.value}`)).to.deep.equal([
        'percent:0',
        'percent:33',
        'percent:67',
      ]);
    });

    it('defaults to 3 icons when the rule names no set', async () => {
      const {xml} = await written([{type: 'iconSet'}]);
      expect(cfvoOf(xml)).to.deep.equal([
        'percent:0',
        'percent:33',
        'percent:67',
      ]);
    });

    it('follows the icon count in the set name, in the x14 rule too', async () => {
      const {xml} = await written([{type: 'iconSet', iconSet: '5Quarters'}]);
      expect(cfvoOf(xml)).to.deep.equal([
        'percent:0',
        'percent:20',
        'percent:40',
        'percent:60',
        'percent:80',
      ]);

      const triangles = await written([
        {type: 'iconSet', iconSet: '3Triangles'},
      ]);
      expect(extCfvoOf(triangles.xml)).to.deep.equal([
        'percent:0',
        'percent:33',
        'percent:67',
      ]);
    });

    it('follows the number of custom icons', async () => {
      const icons = ['3Arrows', '3Arrows', '3Flags', '3Flags'].map(
        (iconSet, iconId) => ({iconSet, iconId})
      );
      // custom: true sends the rule through the x14 extension, where the icons are written.
      const {xml} = await written([
        {type: 'iconSet', iconSet: '4Arrows', custom: true, icons},
      ]);
      expect(extCfvoOf(xml)).to.deep.equal([
        'percent:0',
        'percent:25',
        'percent:50',
        'percent:75',
      ]);
    });

    it('leaves cfvo that the rule gives alone', async () => {
      const cfvo = [
        {type: 'num', value: 1},
        {type: 'num', value: 2},
        {type: 'num', value: 4},
      ];
      const {xml} = await written([
        {type: 'iconSet', iconSet: '3Arrows', cfvo},
      ]);
      expect(cfvoOf(xml)).to.deep.equal(['num:1', 'num:2', 'num:4']);
    });
  });
});
