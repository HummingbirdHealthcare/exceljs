const fs = require('fs');
const os = require('os');
const path = require('path');
const {PassThrough} = require('stream');
const JSZip = require('jszip');

const {ZipArchive} = verquire('utils/zip-archive');
const StreamBuf = verquire('utils/stream-buf');

function writeZip(build, options) {
  return new Promise((resolve, reject) => {
    const zip = new ZipArchive(options);
    const out = new StreamBuf();
    zip.on('error', reject);
    out.on('finish', () => resolve(out.toBuffer()));
    zip.pipe(out);
    build(zip);
    zip.finalize();
  });
}

describe('ZipArchive', () => {
  it('writes buffers, strings, streams and files in order', async () => {
    const tmpFile = path.join(
      os.tmpdir(),
      `exceljs-zip-archive-${process.pid}.txt`
    );
    fs.writeFileSync(tmpFile, 'from a file');
    try {
      const buffer = await writeZip(zip => {
        const stream = new PassThrough();
        zip.append(Buffer.from('a buffer'), {name: 'a.txt'});
        zip.append(stream, {name: 'dir/b.txt'});
        zip.append('a string', {name: 'c.txt'});
        zip.file(tmpFile, {name: 'd.txt'});
        // the stream ends after later entries were queued
        setTimeout(() => stream.end('a stream'), 10);
      });

      const zip = await JSZip.loadAsync(buffer);
      expect(Object.keys(zip.files)).to.deep.equal([
        'a.txt',
        'dir/b.txt',
        'c.txt',
        'd.txt',
      ]);
      expect(await zip.file('a.txt').async('string')).to.equal('a buffer');
      expect(await zip.file('dir/b.txt').async('string')).to.equal('a stream');
      expect(await zip.file('c.txt').async('string')).to.equal('a string');
      expect(await zip.file('d.txt').async('string')).to.equal('from a file');
    } finally {
      fs.unlinkSync(tmpFile);
    }
  });

  it('strips a leading slash from entry names', async () => {
    const buffer = await writeZip(zip => {
      zip.append('<xml/>', {name: '/xl/workbook.xml'});
    });
    const zip = await JSZip.loadAsync(buffer);
    expect(Object.keys(zip.files)).to.deep.equal(['xl/workbook.xml']);
  });

  it('honours the store option', async () => {
    const text = 'x'.repeat(10000);
    const stored = await writeZip(zip => zip.append(text, {name: 'a.txt'}), {
      store: true,
    });
    const deflated = await writeZip(zip => zip.append(text, {name: 'a.txt'}));
    expect(stored.length).to.be.greaterThan(text.length);
    expect(deflated.length).to.be.lessThan(1000);
  });

  it('emits an error when a file is missing', async () => {
    let error;
    try {
      await writeZip(zip =>
        zip.file(path.join(os.tmpdir(), 'exceljs-no-such-file'), {name: 'a'})
      );
    } catch (e) {
      error = e;
    }
    expect(error).to.be.an('error');
    expect(error.code).to.equal('ENOENT');
  });
});
