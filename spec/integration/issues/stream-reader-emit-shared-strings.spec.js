const {Readable} = require('stream');

const ExcelJS = verquire('exceljs');

function toStream(buffer) {
  const input = new Readable({read() {}});
  input.push(buffer);
  input.push(null);
  return input;
}

const richText = {
  richText: [{font: {bold: true}, text: 'bold'}, {text: ' plain'}],
};

// With sharedStrings: 'emit', the reader hands out each shared string as
// {index, text}: as a 'shared-strings' event from parse(), and as the
// 'shared-strings' event that read() emits.
describe('github issues', () => {
  describe('stream reader with sharedStrings: emit', () => {
    let buffer;

    before(async () => {
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet('s');
      sheet.getCell('A1').value = 'first';
      sheet.getCell('A2').value = richText;
      sheet.getCell('A3').value = 'third';
      buffer = await workbook.xlsx.writeBuffer();
    });

    function check(strings) {
      expect(strings).to.have.length(3);
      expect(strings.map(s => s.index)).to.deep.equal([0, 1, 2]);
      expect(strings[0].text).to.equal('first');
      expect(strings[1].text.richText.map(r => r.text)).to.deep.equal([
        'bold',
        ' plain',
      ]);
      expect(strings[1].text.richText[0].font.bold).to.equal(true);
      expect(strings[2].text).to.equal('third');
    }

    it('parse() yields shared-strings events', async () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(buffer), {
        sharedStrings: 'emit',
      });
      const strings = [];
      for await (const {eventType, value} of reader.parse()) {
        expect(eventType).to.be.a('string');
        if (eventType === 'shared-strings') strings.push(value);
        if (eventType === 'worksheet') await value.read();
      }
      check(strings);
    });

    it('read() emits shared-strings events', async () => {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(toStream(buffer), {
        sharedStrings: 'emit',
      });
      const strings = [];
      reader.on('shared-strings', value => strings.push(value));
      await new Promise((resolve, reject) => {
        reader.on('end', resolve);
        reader.on('error', reject);
        reader.read();
      });
      check(strings);
    });
  });
});
