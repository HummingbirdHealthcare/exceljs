const JSZip = require('jszip');
const {PassThrough} = require('stream');

const ExcelJS = verquire('exceljs');

const MANY = 2100; // needs three 1024-id blocks

function addNotes(sheet, count) {
  for (let i = 1; i <= count; i++) {
    sheet.getCell(i, 1).value = i;
    sheet.getCell(i, 1).note = `note ${i}`;
  }
}

// Check every VML part: its shape ids must fall inside the id blocks its
// <o:idmap> lists (block b holds ids b*1024 .. b*1024+1023), and no block or
// shape id may appear in two parts.
async function checkShapeIds(buffer, expectedCounts) {
  const zip = await JSZip.loadAsync(buffer);
  const names = Object.keys(zip.files)
    .filter(name => /^xl\/drawings\/vmlDrawing\d+\.vml$/.test(name))
    .sort();
  expect(names.length).to.equal(expectedCounts.length);
  const allIds = new Set();
  const allBlocks = new Set();
  for (const [i, name] of names.entries()) {
    // eslint-disable-next-line no-await-in-loop
    const xml = await zip.file(name).async('string');
    const blocks = xml
      .match(/<o:idmap [^>]*data="([\d,]+)"/)[1]
      .split(',')
      .map(Number);
    const ids = xml
      .match(/id="_x0000_s\d+"/g)
      .map(id => Number(id.match(/_s(\d+)/)[1]));
    expect(ids.length).to.equal(expectedCounts[i]);
    blocks.forEach(block => {
      expect(allBlocks.has(block), `block ${block} reused`).to.equal(false);
      allBlocks.add(block);
    });
    ids.forEach(id => {
      expect(blocks, `id ${id} in ${name}`).to.include(Math.floor(id / 1024));
      expect(allIds.has(id), `id ${id} reused`).to.equal(false);
      allIds.add(id);
    });
  }
}

describe('github issues', () => {
  describe('VML shape ids for a sheet with more than 1024 comments', () => {
    it('are unique when writing a workbook', async () => {
      const workbook = new ExcelJS.Workbook();
      addNotes(workbook.addWorksheet('many'), MANY);
      addNotes(workbook.addWorksheet('few'), 2);
      addNotes(workbook.addWorksheet('exactly 1024'), 1024);
      const buffer = await workbook.xlsx.writeBuffer();
      await checkShapeIds(buffer, [MANY, 2, 1024]);

      const loaded = new ExcelJS.Workbook();
      await loaded.xlsx.load(buffer);
      expect(loaded.getWorksheet('many').getCell(MANY, 1).note).to.equal(
        `note ${MANY}`
      );
      expect(loaded.getWorksheet('few').getCell(2, 1).note).to.equal('note 2');
    });

    it('are unique when streaming a workbook', async () => {
      const stream = new PassThrough();
      const chunks = [];
      stream.on('data', chunk => chunks.push(chunk));
      const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
      const counts = [MANY, 2, 1024];
      counts.forEach((count, i) => {
        const sheet = workbook.addWorksheet(`sheet ${i + 1}`);
        for (let r = 1; r <= count; r++) {
          const row = sheet.getRow(r);
          row.getCell(1).value = r;
          row.getCell(1).note = `note ${r}`;
          row.commit();
        }
        sheet.commit();
      });
      await workbook.commit();
      const buffer = Buffer.concat(chunks);
      await checkShapeIds(buffer, counts);

      const loaded = new ExcelJS.Workbook();
      await loaded.xlsx.load(buffer);
      expect(loaded.getWorksheet('sheet 1').getCell(MANY, 1).note).to.equal(
        `note ${MANY}`
      );
    });
  });
});
