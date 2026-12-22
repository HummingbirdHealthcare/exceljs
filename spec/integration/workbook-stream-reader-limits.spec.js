const fs = require('fs');
const tmp = require('tmp');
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
