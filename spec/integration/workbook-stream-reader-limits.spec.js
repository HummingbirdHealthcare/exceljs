const fs = require('fs');
const tmp = require('tmp');
const JSZip = require('jszip');
const {Readable} = require('stream');

const ExcelJS = verquire('exceljs');

function toStream(buffer) {
  const input = new Readable({read() {}});
  input.push(buffer);
  input.push(null);
  return input;
}

async function readAll(buffer, options) {
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(
    toStream(buffer),
    options
  );
  const rows = [];
  for await (const worksheet of reader) {
    for await (const row of worksheet) {
      rows.push(row.values.slice(1));
    }
  }
  return rows;
}

async function expectRejection(promise, message) {
  let error;
  try {
    await promise;
  } catch (caught) {
    error = caught;
  }
  expect(error).to.be.an('error');
  expect(error.message).to.contain(message);
}

// records the temp files the reader creates
function trackTempFiles() {
  const paths = [];
  const {file} = tmp;
  tmp.file = (callback, ...rest) =>
    file.call(
      tmp,
      (err, path, ...args) => {
        if (!err) paths.push(path);
        callback(err, path, ...args);
      },
      ...rest
    );
  return {
    paths,
    restore() {
      tmp.file = file;
    },
  };
}

describe('WorkbookReader (stream)', () => {
  let buffer;

  before(async () => {
    const workbook = new ExcelJS.Workbook();
    ['first', 'second', 'third'].forEach(name => {
      const sheet = workbook.addWorksheet(name);
      for (let i = 1; i <= 200; i++) {
        sheet.addRow([name, i, 'x'.repeat(50)]);
      }
    });
    // shared strings are written after the worksheets, so with
    // sharedStrings: 'cache' every worksheet goes through a temp file
    buffer = Buffer.from(await workbook.xlsx.writeBuffer());
  });

  describe('maxUncompressedSize', () => {
    ['cache', 'ignore'].forEach(sharedStrings => {
      it(`rejects a workbook that inflates past the limit (sharedStrings: ${sharedStrings})`, async () => {
        await expectRejection(
          readAll(buffer, {sharedStrings, maxUncompressedSize: 10000}),
          'maxUncompressedSize (10000 bytes)'
        );
      });

      it(`reads a workbook within the limit (sharedStrings: ${sharedStrings})`, async () => {
        const rows = await readAll(buffer, {
          sharedStrings,
          maxUncompressedSize: 10 * 1024 * 1024,
        });
        expect(rows).to.have.length(600);
      });
    });

    describe('default', () => {
      const {DEFAULT_MAX_UNCOMPRESSED_SIZE} =
        ExcelJS.stream.xlsx.WorkbookReader;
      afterEach(() => {
        ExcelJS.stream.xlsx.WorkbookReader.DEFAULT_MAX_UNCOMPRESSED_SIZE =
          DEFAULT_MAX_UNCOMPRESSED_SIZE;
      });

      it('is 2 GiB', () => {
        expect(DEFAULT_MAX_UNCOMPRESSED_SIZE).to.equal(2 * 1024 * 1024 * 1024);
      });

      it('applies when the option is not given', async () => {
        ExcelJS.stream.xlsx.WorkbookReader.DEFAULT_MAX_UNCOMPRESSED_SIZE = 10000;
        await expectRejection(
          readAll(buffer, {}),
          'maxUncompressedSize (10000 bytes)'
        );
      });

      it('is lifted by Infinity', async () => {
        ExcelJS.stream.xlsx.WorkbookReader.DEFAULT_MAX_UNCOMPRESSED_SIZE = 10000;
        const rows = await readAll(buffer, {maxUncompressedSize: Infinity});
        expect(rows).to.have.length(600);
      });
    });

    it('emits the error from read()', async () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(buffer), {
        maxUncompressedSize: 10000,
      });
      const error = await new Promise(resolve => {
        reader.once('error', resolve);
        reader.read();
      });
      expect(error.message).to.contain('maxUncompressedSize');
    });
  });

  // Before patch.5, a zip entry the reader did not consume stalled the unzip
  // once it was larger than the counting stream's buffers (~32 KB), so the
  // read never finished.
  describe('entries the caller does not read', function() {
    this.timeout(10000);

    let big;
    let sharedStringsFirst;

    before(async () => {
      const workbook = new ExcelJS.Workbook();
      ['first', 'second'].forEach(name => {
        const sheet = workbook.addWorksheet(name);
        for (let i = 1; i <= 2000; i++) {
          sheet.addRow([name, i, 'x'.repeat(50)]);
          sheet.getCell(`D${i}`).value = {
            text: 'link',
            hyperlink: `https://example.com/${i}`,
          };
        }
      });
      big = Buffer.from(await workbook.xlsx.writeBuffer());

      // shared strings and rels before the worksheets, so the worksheets are
      // streamed straight from the zip rather than through temp files
      const zip = await JSZip.loadAsync(big);
      const names = Object.keys(zip.files).filter(name => !zip.files[name].dir);
      const isSheet = name => /^xl\/worksheets\/sheet\d+\.xml$/.test(name);
      const reordered = new JSZip();
      for (const name of [
        ...names.filter(entry => !isSheet(entry)),
        ...names.filter(isSheet),
      ]) {
        // eslint-disable-next-line no-await-in-loop
        reordered.file(name, await zip.file(name).async('nodebuffer'));
      }
      sharedStringsFirst = await reordered.generateAsync({
        type: 'nodebuffer',
        compression: 'DEFLATE',
      });
    });

    it('reads past large hyperlink rels it ignores', async () => {
      const rows = await readAll(big, {});
      expect(rows).to.have.length(4000);
    });

    it('finishes with worksheets: ignore', async () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(big), {
        worksheets: 'ignore',
      });
      await new Promise((resolve, reject) => {
        reader.on('end', resolve);
        reader.on('error', reject);
        reader.read();
      });
    });

    it('skips a streamed worksheet the caller does not iterate', async () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(
        toStream(sharedStringsFirst),
        {}
      );
      const rows = [];
      let sheetNo = 0;
      for await (const worksheet of reader) {
        if (sheetNo++ === 0) continue;
        for await (const row of worksheet) {
          rows.push(row.values[1]);
        }
      }
      expect(sheetNo).to.equal(2);
      expect(rows).to.have.length(2000);
      expect(rows[0]).to.equal('second');
    });

    it('skips the rest of a streamed worksheet the caller stops iterating', async () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(
        toStream(sharedStringsFirst),
        {}
      );
      const firstRows = [];
      for await (const worksheet of reader) {
        for await (const row of worksheet) {
          firstRows.push(row.values[1]);
          break;
        }
      }
      expect(firstRows).to.deep.equal(['first', 'second']);
    });

    it('counts the entries it skips against maxUncompressedSize', async () => {
      const zip = await JSZip.loadAsync(buffer);
      zip.file('xl/media/padding.bin', Buffer.alloc(200000));
      const padded = await zip.generateAsync({
        type: 'nodebuffer',
        compression: 'DEFLATE',
      });
      await expectRejection(
        readAll(padded, {maxUncompressedSize: 150000}),
        'maxUncompressedSize (150000 bytes)'
      );
      const rows = await readAll(padded, {maxUncompressedSize: 400000});
      expect(rows).to.have.length(600);
    });
  });

  describe('temp files', () => {
    let tracker;
    beforeEach(() => {
      tracker = trackTempFiles();
    });
    afterEach(() => tracker.restore());

    // the reader deletes them asynchronously (close, then unlink)
    async function expectDeleted(count) {
      expect(tracker.paths).to.have.length(count);
      for (
        let i = 0;
        i < 100 && tracker.paths.some(path => fs.existsSync(path));
        i++
      ) {
        // eslint-disable-next-line no-await-in-loop
        await new Promise(resolve => setTimeout(resolve, 20));
      }
      tracker.paths.forEach(path =>
        expect(fs.existsSync(path), path).to.equal(false)
      );
    }

    it('deletes them after reading', async () => {
      await readAll(buffer, {});
      await expectDeleted(3);
    });

    it('deletes them when the caller stops early', async () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(
        toStream(buffer),
        {}
      );
      // eslint-disable-next-line no-unused-vars
      for await (const worksheet of reader) {
        break;
      }
      await expectDeleted(3);
    });

    it('deletes them when reading fails', async () => {
      // each worksheet inflates to about 28 KB: the first one is written to its
      // temp file, then the limit is hit while writing the second
      await expectRejection(
        readAll(buffer, {maxUncompressedSize: 40000}),
        'maxUncompressedSize'
      );
      await expectDeleted(2);
    });
  });
});
