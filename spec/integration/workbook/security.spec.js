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

async function rejection(promise) {
  try {
    await promise;
  } catch (error) {
    return error;
  }
  throw new Error('expected a rejection');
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
    expect(worksheet.getCell('Z500000').dataValidation).to.deep.include({
      type: 'list',
    });

    const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
    const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    expect(xml).to.include('sqref="A1:XFD1048576"');
  });

  it('rejects a workbook larger than maxUncompressedSize', async () => {
    const buffer = await craftWorkbook(zip =>
      editEntry(zip, 'xl/sharedStrings.xml', xml =>
        xml.replace('hello', 'x'.repeat(100000))
      )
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
    expect(workbook.getWorksheet('Sheet1').getCell('A1').value).to.have.length(
      100000
    );
  });

  it('does not inflate entries it does not use', async () => {
    const buffer = await craftWorkbook(zip => {
      zip.file('xl/unused.bin', Buffer.alloc(10 * 1024 * 1024));
    });
    const workbook = await load(buffer, {maxUncompressedSize: 1024 * 1024});
    expect(workbook.getWorksheet('Sheet1').getCell('A1').value).to.equal(
      'hello'
    );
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
  describe('keys from the file that name Object.prototype members', () => {
    afterEach(() => {
      // keep a failure here from leaking into the other specs
      Object.keys(Object.prototype).forEach(
        key => delete Object.prototype[key]
      );
    });

    it('does not pollute Object.prototype through a conditional format rule id', async () => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('Sheet1');
      sheet.getCell('A1').value = 1;
      sheet.addConditionalFormatting({
        ref: 'A1:A5',
        rules: [
          {
            type: 'dataBar',
            priority: 1,
            cfvo: [{type: 'min'}, {type: 'max'}],
            color: {argb: 'FF00FF00'},
          },
        ],
      });
      const zip = await JSZip.loadAsync(await workbook.xlsx.writeBuffer());
      await editEntry(zip, 'xl/worksheets/sheet1.xml', xml =>
        xml.replace(/(<x14:cfRule[^>]*id=")[^"]+"/, '$1__proto__"')
      );
      const loaded = await load(await zip.generateAsync({type: 'nodebuffer'}));

      expect(Object.keys(Object.prototype)).to.deep.equal([]);
      expect({}.cfvo).to.be.undefined();
      // the orphaned extension rule is kept as a rule of its own
      const {rules} = loaded.getWorksheet('Sheet1').conditionalFormattings[0];
      expect(rules.map(rule => rule.type)).to.deep.equal([
        'dataBar',
        'dataBar',
      ]);
    });

    ['toString', 'rId99'].forEach(rId => {
      it(`skips a hyperlink whose rel is missing (${rId})`, async () => {
        const buffer = await craftWorkbook(zip =>
          editEntry(zip, 'xl/worksheets/sheet1.xml', xml =>
            xml.replace(
              '</sheetData>',
              `</sheetData><hyperlinks><hyperlink ref="A1" r:id="${rId}"/></hyperlinks>`
            )
          )
        );
        const loaded = await load(buffer);
        const cell = loaded.getWorksheet('Sheet1').getCell('A1');
        expect(cell.value).to.equal('hello');
        expect(cell.hyperlink).to.be.undefined();
      });
    });

    it('rejects a shared formula whose master is "__proto__" when writing', async () => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('Sheet1');
      sheet.getCell('A1').value = {formula: '1+1'};
      sheet.getCell('A2').value = {sharedFormula: '__proto__'};
      const error = await rejection(workbook.xlsx.writeBuffer());
      expect(error.message).to.contain('Shared Formula master must exist');
      expect({}.shareType).to.be.undefined();
      expect({}.si).to.be.undefined();
    });

    it('rejects a shared formula whose master is "__proto__" when streaming', async () => {
      const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({
        stream: new (require('stream').PassThrough)().resume(),
      });
      const sheet = workbook.addWorksheet('Sheet1');
      sheet.getCell('A1').value = {formula: '1+1'};
      sheet.getCell('A2').value = {sharedFormula: '__proto__'};
      expect(() => sheet.getRow(2).commit()).to.throw(
        'Shared Formula master must exist'
      );
      expect({}.shareType).to.be.undefined();
    });

    it('keeps a table named "__proto__"', async () => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('Sheet1');
      sheet.addTable({
        name: '__proto__',
        ref: 'A1',
        columns: [{name: 'a'}],
        rows: [[1]],
      });
      const loaded = new ExcelJS.Workbook();
      await loaded.xlsx.load(await workbook.xlsx.writeBuffer());
      const tables = loaded.getWorksheet('Sheet1').getTables();
      expect(tables.map(table => table.name)).to.deep.equal(['__proto__']);
    });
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
    const csv = await writeCsv(
      ['=HYPERLINK("http://x")', '+1', '-1', '@SUM(A1)', 'plain', -5],
      {
        escapeFormulae: true,
      }
    );
    expect(csv).to.equal(
      '"\'=HYPERLINK(""http://x"")",\'+1,\'-1,\'@SUM(A1),plain,-5'
    );
  });

  it('leaves values alone by default', async () => {
    const csv = await writeCsv(['=1+1', 'plain']);
    expect(csv).to.equal('=1+1,plain');
  });
});
