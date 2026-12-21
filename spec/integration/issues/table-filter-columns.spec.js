const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

async function loadWithTableXml(edit) {
  const workbook = new ExcelJS.Workbook();
  workbook.addWorksheet('S').addTable({
    name: 'T',
    ref: 'A1',
    columns: [
      {name: 'a', filterButton: true},
      {name: 'b', filterButton: true},
    ],
    rows: [[1, 2]],
  });
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  const path = 'xl/tables/table1.xml';
  zip.file(path, edit(await zip.file(path).async('string')));
  const loaded = new ExcelJS.Workbook();
  await loaded.xlsx.load(await zip.generateAsync({type: 'nodebuffer'}));
  return loaded.getWorksheet('S').getTable('T');
}

describe('github issues', () => {
  ['<dynamicFilter type="today"/>', '<top10 val="5"/>', '<colorFilter dxfId="0"/>', '<iconFilter iconSet="3Arrows" iconId="0"/>'].forEach(filter => {
    it(`loads a table whose filter column has ${filter}`, async () => {
      const table = await loadWithTableXml(xml =>
        xml.replace('<filterColumn colId="0" hiddenButton="0"/>', `<filterColumn colId="0" hiddenButton="0">${filter}</filterColumn>`)
      );
      expect(table.table.columns.map(column => column.name)).to.deep.equal(['a', 'b']);
    });
  });

  it('loads a table whose autoFilter has more filter columns than the table', async () => {
    const table = await loadWithTableXml(xml =>
      xml.replace('</autoFilter>', '<filterColumn colId="2" hiddenButton="1"/></autoFilter>')
    );
    expect(table.table.columns.map(column => column.filterButton)).to.deep.equal([true, true]);
  });
});
