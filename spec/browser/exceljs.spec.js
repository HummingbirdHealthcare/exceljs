/* global ExcelJS */
// ExcelJS is a global injected by `./dist/exceljs.js` during jasmine's setup

'use strict';

function unexpectedError(done) {
  return function(error) {
    // eslint-disable-next-line no-console
    console.error('Error Caught', error.message, error.stack);
    expect(true).toEqual(false);
    done();
  };
}

describe('ExcelJS', () => {
  it('should read and write xlsx via binary buffer', done => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('blort');

    ws.getCell('A1').value = 'Hello, World!';
    ws.getCell('A2').value = 7;

    wb.xlsx
      .writeBuffer()
      .then(buffer => {
        const wb2 = new ExcelJS.Workbook();
        return wb2.xlsx.load(buffer).then(() => {
          const ws2 = wb2.getWorksheet('blort');
          expect(ws2).toBeTruthy();

          expect(ws2.getCell('A1').value).toEqual('Hello, World!');
          expect(ws2.getCell('A2').value).toEqual(7);
          done();
        });
      })
      .catch(error => {
        throw error;
      })
      .catch(unexpectedError(done));
  });
  it('should read and write xlsx via base64 buffer', done => {
    const options = {
      base64: true,
    };
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('blort');

    ws.getCell('A1').value = 'Hello, World!';
    ws.getCell('A2').value = 7;

    wb.xlsx
      .writeBuffer(options)
      .then(buffer => {
        const wb2 = new ExcelJS.Workbook();
        return wb2.xlsx.load(buffer.toString('base64'), options).then(() => {
          const ws2 = wb2.getWorksheet('blort');
          expect(ws2).toBeTruthy();

          expect(ws2.getCell('A1').value).toEqual('Hello, World!');
          expect(ws2.getCell('A2').value).toEqual(7);
          done();
        });
      })
      .catch(error => {
        throw error;
      })
      .catch(unexpectedError(done));
  });
  it('should write csv via buffer', done => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('blort');

    ws.getCell('A1').value = 'Hello, World!';
    ws.getCell('B1').value = 'What time is it?';
    ws.getCell('A2').value = 7;
    ws.getCell('B2').value = '12pm';

    wb.csv
      .writeBuffer()
      .then(buffer => {
        expect(buffer.toString()).toEqual(
          '"Hello, World!",What time is it?\n7,12pm'
        );
        done();
      })
      .catch(error => {
        throw error;
      })
      .catch(unexpectedError(done));
  });
  it('should write and read data bar conditional formatting', done => {
    // the x14 extension rule needs a UUID; this failed in the bundle when
    // it came from require('crypto') (crypto-browserify has no randomUUID)
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('blort');
    ws.getCell('A1').value = 1;
    ws.getCell('A2').value = 5;
    ws.addConditionalFormatting({
      ref: 'A1:A2',
      rules: [
        {
          type: 'dataBar',
          priority: 1,
          cfvo: [{type: 'min'}, {type: 'max'}],
          color: {argb: 'FF638EC6'},
        },
      ],
    });

    wb.xlsx
      .writeBuffer()
      .then(buffer => {
        const wb2 = new ExcelJS.Workbook();
        return wb2.xlsx.load(buffer).then(() => {
          const cf = wb2.getWorksheet('blort').conditionalFormattings;
          expect(cf.length).toEqual(1);
          expect(cf[0].rules[0].type).toEqual('dataBar');
          done();
        });
      })
      .catch(unexpectedError(done));
  });

  it('should protect a sheet with a password', done => {
    const wb = new ExcelJS.Workbook();
    const ws1 = wb.addWorksheet('one');
    const ws2 = wb.addWorksheet('two');

    Promise.all([
      ws1.protect('secret', {spinCount: 1000}),
      ws2.protect('secret', {spinCount: 1000}),
    ])
      .then(() => {
        const p1 = ws1.sheetProtection;
        const p2 = ws2.sheetProtection;
        expect(p1.algorithmName).toEqual('SHA-512');
        // a 16 byte salt and a 64 byte SHA-512 hash, in base64
        expect(p1.saltValue.length).toEqual(24);
        expect(p1.hashValue.length).toEqual(88);
        // each sheet gets its own random salt, so its own hash
        expect(p1.saltValue).not.toEqual(p2.saltValue);
        expect(p1.hashValue).not.toEqual(p2.hashValue);
        return wb.xlsx.writeBuffer();
      })
      .then(buffer => {
        const wb2 = new ExcelJS.Workbook();
        return wb2.xlsx.load(buffer).then(() => {
          const loaded = wb2.getWorksheet('one').sheetProtection;
          expect(loaded.hashValue).toEqual(ws1.sheetProtection.hashValue);
          expect(loaded.saltValue).toEqual(ws1.sheetProtection.saltValue);
          done();
        });
      })
      .catch(unexpectedError(done));
  });
});
