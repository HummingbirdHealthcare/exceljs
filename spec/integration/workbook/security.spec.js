const JSZip = require('jszip');

const ExcelJS = verquire('exceljs');

// Build a valid workbook, then let the test rewrite parts of its zip
async function craftWorkbook(edit) {
  const workbook = new ExcelJS.Workbook();
  workbook.addWorksheet('Sheet1').getCell('A1').value = 'hello';
  const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
  await edit(zip);
  return zip.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
}

async function editEntry(zip, name, edit) {
  const xml = await zip.file(name).async('string');
  zip.file(name, edit(xml));
}

function load(buffer, options) {
  return new ExcelJS.Workbook().xlsx.load(buffer, options);
}

describe('Loading untrusted workbooks', () => {
  it('does not pollute Object.prototype through a defined name', async () => {
    const buffer = await craftWorkbook(zip =>
      editEntry(zip, 'xl/workbook.xml', xml =>
        xml.replace(
          '</sheets>',
          () =>
            '</sheets><definedNames><definedName name="nm">\'__proto__\'!$A$1</definedName></definedNames>'
        )
      )
    );
    await load(buffer);
    expect({}[1]).to.be.undefined();
  });

  it('rejects a whole-sheet merge instead of running out of memory', async () => {
    const buffer = await craftWorkbook(zip =>
      editEntry(zip, 'xl/worksheets/sheet1.xml', xml =>
        xml.replace(
          '</sheetData>',
          '</sheetData><mergeCells count="1"><mergeCell ref="A1:XFD1048576"/></mergeCells>'
        )
      )
    );
    let error;
    try {
      await load(buffer);
    } catch (e) {
      error = e;
    }
    expect(error).to.be.an('error');
    expect(error.message).to.match(/limit/);
  });

  it('loads a whole-sheet data validation quickly and writes it back', async function() {
    this.timeout(5000);
    const buffer = await craftWorkbook(zip =>
      editEntry(zip, 'xl/worksheets/sheet1.xml', xml =>
        xml.replace(
          '</sheetData>',
          '</sheetData><dataValidations count="1"><dataValidation type="list" sqref="A1:XFD1048576">' +
            '<formula1>"a,b"</formula1></dataValidation></dataValidations>'
        )
      )
    );
    const workbook = await load(buffer);
    const worksheet = workbook.getWorksheet('Sheet1');
    expect(worksheet.getCell('Z500000').dataValidation).to.deep.include({type: 'list'});

    const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
    const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    expect(xml).to.include('sqref="A1:XFD1048576"');
  });

  it('rejects a workbook larger than maxUncompressedSize', async () => {
    const buffer = await craftWorkbook(zip =>
      editEntry(zip, 'xl/sharedStrings.xml', xml => xml.replace('hello', 'x'.repeat(100000)))
    );
    let error;
    try {
      await load(buffer, {maxUncompressedSize: 50000});
    } catch (e) {
      error = e;
    }
    expect(error).to.be.an('error');
    expect(error.message).to.match(/maxUncompressedSize/);

    // and loads it with the default limit
    const workbook = await load(buffer);
    expect(workbook.getWorksheet('Sheet1').getCell('A1').value).to.have.length(100000);
  });

  it('does not inflate entries it does not use', async () => {
    const buffer = await craftWorkbook(zip => {
      zip.file('xl/unused.bin', Buffer.alloc(10 * 1024 * 1024));
    });
    const workbook = await load(buffer, {maxUncompressedSize: 1024 * 1024});
    expect(workbook.getWorksheet('Sheet1').getCell('A1').value).to.equal('hello');
  });

  it('rejects a workbook with more than maxEntries entries', async () => {
    const buffer = await craftWorkbook(() => {});
    let error;
    try {
      await load(buffer, {maxEntries: 3});
    } catch (e) {
      error = e;
    }
    expect(error).to.be.an('error');
    expect(error.message).to.match(/maxEntries/);
  });
});

describe('Writing CSV', () => {
  async function writeCsv(values, options) {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('Sheet1').addRow(values);
    const buffer = await workbook.csv.writeBuffer(options);
    return buffer.toString();
  }

  it('escapes formula-like text when escapeFormulae is set', async () => {
    const csv = await writeCsv(['=HYPERLINK("http://x")', '+1', '-1', '@SUM(A1)', 'plain', -5], {
      escapeFormulae: true,
    });
    expect(csv).to.equal('"\'=HYPERLINK(""http://x"")",\'+1,\'-1,\'@SUM(A1),plain,-5');
  });

  it('leaves values alone by default', async () => {
    const csv = await writeCsv(['=1+1', 'plain']);
    expect(csv).to.equal('=1+1,plain');
  });
});
