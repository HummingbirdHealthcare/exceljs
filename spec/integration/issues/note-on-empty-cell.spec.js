const ExcelJS = verquire('exceljs');

async function roundTrip(workbook) {
  const loaded = new ExcelJS.Workbook();
  await loaded.xlsx.load(await workbook.xlsx.writeBuffer());
  return loaded;
}

// Neither Excel nor ExcelJS writes a <c> element for an empty, unstyled
// cell, so a note on one used to be dropped when the file was loaded.
describe('github issues', () => {
  it('keeps a note on a cell that has no value', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('notes');
    sheet.getCell('B2').note = 'on an empty cell';
    sheet.getCell('D2').value = 'text';
    sheet.getCell('C2').note = 'next to a value';
    sheet.getCell('D2').note = 'with a value';
    sheet.getCell('A9').note = 'in a row with no cells';

    let loaded = await roundTrip(workbook);
    // and again, from the loaded copy
    loaded = await roundTrip(loaded);

    const out = loaded.getWorksheet('notes');
    expect(out.getCell('B2').note).to.equal('on an empty cell');
    expect(out.getCell('C2').note).to.equal('next to a value');
    expect(out.getCell('D2').note).to.equal('with a value');
    expect(out.getCell('D2').value).to.equal('text');
    expect(out.getCell('A9').note).to.equal('in a row with no cells');
    expect(out.getCell('B2').value).to.equal(null);
    expect(out.getCell('A9').value).to.equal(null);
  });
});
