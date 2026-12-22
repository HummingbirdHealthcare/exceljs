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

// records the temp files the reader creates, and the options it asks for
function trackTempFiles() {
  const paths = [];
  const options = [];
  const {file} = tmp;
  tmp.file = (...args) => {
    const callback = args.pop();
    options.push(args[0]);
    return file.call(tmp, ...args, (err, path, ...rest) => {
      if (!err) paths.push(path);
      callback(err, path, ...rest);
    });
  };
  return {
    paths,
    options,
    restore() {
      tmp.file = file;
    },
  };
}

// the same workbook with the zip entries whose names pass `test` moved to the
// end, or left out with `drop`
async function moveToEnd(buffer, test, drop) {
  const zip = await JSZip.loadAsync(buffer);
  const names = Object.keys(zip.files).filter(name => !zip.files[name].dir);
  const reordered = new JSZip();
  for (const name of [
    ...names.filter(entry => !test(entry)),
    ...(drop ? [] : names.filter(test)),
  ]) {
    // eslint-disable-next-line no-await-in-loop
    reordered.file(name, await zip.file(name).async('nodebuffer'));
  }
  return reordered.generateAsync({type: 'nodebuffer', compression: 'DEFLATE'});
}

const isSheet = name => /^xl\/worksheets\/sheet\d+\.xml$/.test(name);

// resolves with the error read() emits, or null on 'end'
function readEvents(reader) {
  return new Promise(resolve => {
    reader.on('error', resolve);
    reader.on('end', () => resolve(null));
    reader.read();
  });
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

    // tmp keeps a descriptor open per temp file unless told not to, and a
    // workbook with many worksheets ran out of them (EMFILE)
    it('keeps no descriptor open for them', async () => {
      await readAll(buffer, {});
      expect(tracker.options).to.have.length(3);
      tracker.options.forEach(options =>
        expect(options).to.include({discardDescriptor: true})
      );
    });

    // tmp's cleanup unlinks asynchronously, so a process that exited right
    // after the read left them behind
    it('has deleted them when the read settles', async () => {
      await readAll(buffer, {});
      expect(tracker.paths).to.have.length(3);
      tracker.paths.forEach(path =>
        expect(fs.existsSync(path), path).to.equal(false)
      );

      await expectRejection(
        readAll(buffer, {maxUncompressedSize: 40000}),
        'maxUncompressedSize'
      );
      expect(tracker.paths).to.have.length(5);
      tracker.paths.forEach(path =>
        expect(fs.existsSync(path), path).to.equal(false)
      );
    });
  });

  // Before patch.5 a truncated zip or a failed input left the read pending
  // forever, and a missing file threw an uncaught ENOENT.
  describe('broken input', function() {
    this.timeout(5000);

    let streamed;
    before(async () => {
      // worksheets after the shared strings, so they are streamed straight
      // from the zip rather than through temp files
      streamed = await moveToEnd(buffer, isSheet);
    });

    [0.3, 0.6, 0.9, 0.99].forEach(fraction => {
      it(`rejects a zip cut at ${fraction * 100}%`, async () => {
        for (const input of [buffer, streamed]) {
          const cut = input.slice(0, Math.floor(input.length * fraction));
          // eslint-disable-next-line no-await-in-loop
          await expectRejection(readAll(cut, {}), 'FILE_ENDED');
          // eslint-disable-next-line no-await-in-loop
          await expectRejection(
            readAll(cut, {maxUncompressedSize: Infinity}),
            'FILE_ENDED'
          );
        }
      });
    });

    it('emits the error of a truncated zip from read()', async () => {
      const cut = streamed.slice(0, Math.floor(streamed.length * 0.6));
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(cut), {});
      const error = await readEvents(reader);
      expect(error).to.be.an('error');
      expect(error.message).to.equal('FILE_ENDED');
    });

    it('rejects a worksheet the caller reads after the zip failed', async () => {
      const cut = streamed.slice(0, Math.floor(streamed.length * 0.6));
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(cut), {});
      await expectRejection(
        (async () => {
          for await (const worksheet of reader) {
            // let the zip fail before the worksheet is read
            await new Promise(resolve => setTimeout(resolve, 20));
            // eslint-disable-next-line no-unused-vars
            for await (const row of worksheet) {
              // nothing
            }
          }
        })(),
        'FILE_ENDED'
      );
    });

    it('rejects when the input stream fails', async () => {
      const input = new Readable({read() {}});
      input.push(streamed.slice(0, Math.floor(streamed.length / 2)));
      setTimeout(() => input.destroy(new Error('connection reset')), 20);
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(input, {});
      await expectRejection(
        (async () => {
          for await (const worksheet of reader) {
            // eslint-disable-next-line no-unused-vars
            for await (const row of worksheet) {
              // nothing
            }
          }
        })(),
        'connection reset'
      );
    });

    describe('a file path', () => {
      let tempFile;
      let padded;
      before(async () => {
        // larger than the stream buffers, so the file is still open when the
        // reader stops
        const zip = await JSZip.loadAsync(streamed);
        zip.file('xl/media/padding.bin', Buffer.alloc(1024 * 1024), {
          compression: 'STORE',
        });
        padded = await zip.generateAsync({type: 'nodebuffer'});
      });
      beforeEach(() => {
        tempFile = tmp.fileSync({discardDescriptor: true});
      });
      afterEach(() => tempFile.removeCallback());

      it('rejects for a file that does not exist', async () => {
        const missing = `${tempFile.name}.missing.xlsx`;
        const reader = new ExcelJS.stream.xlsx.WorkbookReader(missing, {});
        await expectRejection(
          (async () => {
            // eslint-disable-next-line no-unused-vars
            for await (const worksheet of reader) {
              // nothing
            }
          })(),
          'ENOENT'
        );
        const error = await readEvents(
          new ExcelJS.stream.xlsx.WorkbookReader(missing, {})
        );
        expect(error.code).to.equal('ENOENT');
      });

      it('closes the file when reading fails', async () => {
        fs.writeFileSync(tempFile.name, padded);
        const reader = new ExcelJS.stream.xlsx.WorkbookReader(tempFile.name, {
          maxUncompressedSize: 10000,
        });
        const error = await readEvents(reader);
        expect(error.message).to.contain('maxUncompressedSize');
        expect(reader.stream.destroyed).to.equal(true);
      });

      it('closes the file when the caller stops early', async () => {
        fs.writeFileSync(tempFile.name, padded);
        const reader = new ExcelJS.stream.xlsx.WorkbookReader(
          tempFile.name,
          {}
        );
        // eslint-disable-next-line no-unused-vars
        for await (const worksheet of reader) {
          break;
        }
        expect(reader.stream.destroyed).to.equal(true);
      });
    });

    it('leaves a stream the caller passed in open', async () => {
      // never ends, so the reader stops before the input does
      const input = new Readable({read() {}});
      input.push(streamed);
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(input, {});
      // eslint-disable-next-line no-unused-vars
      for await (const worksheet of reader) {
        break;
      }
      expect(input.destroyed).to.equal(false);
      expect(input.listenerCount('data')).to.equal(0);
      input.destroy();
    });
  });

  // reading a worksheet's name needs xl/workbook.xml, which a zip need not
  // have before the worksheets, or at all
  describe('xl/workbook.xml', () => {
    let sharedStringsFirst;
    before(async () => {
      sharedStringsFirst = await moveToEnd(buffer, isSheet);
    });

    it('may come after the worksheets', async () => {
      const input = await moveToEnd(
        sharedStringsFirst,
        name => name === 'xl/workbook.xml'
      );
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(
        toStream(input),
        {}
      );
      const names = [];
      let rows = 0;
      for await (const worksheet of reader) {
        // eslint-disable-next-line no-unused-vars
        for await (const row of worksheet) {
          rows++;
        }
        names.push(worksheet.name);
      }
      expect(names).to.deep.equal(['first', 'second', 'third']);
      expect(rows).to.equal(600);
    });

    it('may be missing', async () => {
      const input = await moveToEnd(
        sharedStringsFirst,
        name => name === 'xl/workbook.xml',
        true
      );
      const rows = await readAll(input, {});
      expect(rows).to.have.length(600);
    });
  });

  // Cached parts are parsed into objects that take many times their size:
  // 20 million <si><r/></si> (a 500 KB zip) ran out of memory.
  describe('maxCachedPartSize', () => {
    let manyStrings;
    before(async () => {
      const zip = await JSZip.loadAsync(buffer);
      const sst = await zip.file('xl/sharedStrings.xml').async('string');
      zip.file(
        'xl/sharedStrings.xml',
        sst.replace('</sst>', `${'<si><r/></si>'.repeat(20000)}</sst>`)
      );
      manyStrings = await zip.generateAsync({
        type: 'nodebuffer',
        compression: 'DEFLATE',
      });
    });

    it('rejects cached shared strings past the limit', async () => {
      await expectRejection(
        readAll(manyStrings, {maxCachedPartSize: 200000}),
        'xl/sharedStrings.xml is larger than maxCachedPartSize (200000 bytes)'
      );
      const rows = await readAll(manyStrings, {maxCachedPartSize: 400000});
      expect(rows).to.have.length(600);
    });

    it('does not limit shared strings that are not cached', async () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(
        toStream(manyStrings),
        {sharedStrings: 'emit', maxCachedPartSize: 200000}
      );
      let count = 0;
      for await (const event of reader.parse()) {
        // the emitted shared strings are {index, text}
        if (event.index !== undefined) count++;
      }
      expect(count).to.be.above(20000);
    });

    it('limits workbook.xml and its rels', async () => {
      await expectRejection(
        readAll(buffer, {maxCachedPartSize: 100}),
        'is larger than maxCachedPartSize (100 bytes)'
      );
    });

    it('is lifted by Infinity, even without maxUncompressedSize', async () => {
      const rows = await readAll(manyStrings, {
        maxCachedPartSize: Infinity,
        maxUncompressedSize: Infinity,
      });
      expect(rows).to.have.length(600);
      await expectRejection(
        readAll(manyStrings, {
          maxCachedPartSize: 200000,
          maxUncompressedSize: Infinity,
        }),
        'maxCachedPartSize (200000 bytes)'
      );
    });

    describe('default', () => {
      const {DEFAULT_MAX_CACHED_PART_SIZE} = ExcelJS.stream.xlsx.WorkbookReader;
      afterEach(() => {
        ExcelJS.stream.xlsx.WorkbookReader.DEFAULT_MAX_CACHED_PART_SIZE =
          DEFAULT_MAX_CACHED_PART_SIZE;
      });

      it('is 64 MiB', () => {
        expect(DEFAULT_MAX_CACHED_PART_SIZE).to.equal(64 * 1024 * 1024);
      });

      it('applies when the option is not given', async () => {
        ExcelJS.stream.xlsx.WorkbookReader.DEFAULT_MAX_CACHED_PART_SIZE = 200000;
        await expectRejection(
          readAll(manyStrings, {}),
          'maxCachedPartSize (200000 bytes)'
        );
      });
    });
  });
});
