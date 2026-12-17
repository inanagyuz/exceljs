const assert = require('assert');
const fs = require('fs');
const os = require('os');
const {PassThrough} = require('readable-stream');
const {Readable, Writable} = require('stream');
const {unzipSync} = require('fflate');
const ExcelJS = verquire('exceljs');

const date = new Date('2026-12-17T00:00:00.000Z');
const format = 'dd/mm/yyyy';
const text = 'Ağyüz 📊'.repeat(1000);

function tempDirs() {
  return fs.readdirSync(os.tmpdir()).filter(name => name.startsWith(`exceljs-${process.pid}-`));
}

function fill(sheet) {
  const header = sheet.addRow(['Başlık', 'Sayı', 'Tarih']);
  header.font = {bold: true};
  header.commit();
  const row = sheet.addRow([text, 42.5, date]);
  row.getCell(3).numFmt = format;
  row.commit();
}

function check([header, row]) {
  expect(header.getCell(1).value).to.equal('Başlık');
  expect(header.getCell(1).font.bold).to.equal(true);
  expect(row.getCell(1).value).to.equal(text);
  expect(row.getCell(2).value).to.equal(42.5);
  expect(row.getCell(3).value).to.deep.equal(date);
  expect(row.getCell(3).numFmt).to.equal(format);
}

describe('XLSX ZIP round trips', () => {
  it('preserves document values, styles and UTF-8 across chunk boundaries', async () => {
    const workbook = new ExcelJS.Workbook();
    fill(workbook.addWorksheet('Satış'));
    const buffer = await workbook.xlsx.writeBuffer({zip: {compression: 'STORE'}});
    const copy = await new ExcelJS.Workbook().xlsx.load(new Uint8Array(buffer));
    check(copy.getWorksheet('Satış').getRows(1, 2));
  });

  for (const zip of [{store: true}, {zlib: {level: 9, memLevel: 5}, forceZip64: true, comment: 'Ağyüz'}]) {
    it(`preserves streamed values and styles with ${JSON.stringify(zip)}`, async () => {
      const writer = new ExcelJS.stream.xlsx.WorkbookWriter({useStyles: true, useSharedStrings: true, zip});
      fill(writer.addWorksheet('Satış'));
      await writer.commit();
      const buffer = writer.stream.read();
      expect(buffer.readUInt16LE(8)).to.equal(zip.store ? 0 : 8);
      if (zip.forceZip64) {
        expect(buffer.includes('PK\x06\x06')).to.equal(true);
        expect(buffer.subarray(-Buffer.byteLength(zip.comment)).toString()).to.equal(zip.comment);
      }
      expect(unzipSync(buffer)).to.have.property('xl/worksheets/sheet1.xml');

      function* chunks() {
        for (let i = 0; i < buffer.length; i += 37) yield buffer.subarray(i, i + 37);
      }
      const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from(chunks()), {styles: 'cache'});
      const rows = [];
      for await (const sheet of reader) {
        expect(sheet.name).to.equal('Satış');
        for await (const row of sheet) rows.push(row);
      }
      check(rows);
    });
  }

  it('rejects truncated archives', async () => {
    const workbook = new ExcelJS.Workbook();
    workbook.addWorksheet('Sheet');
    const buffer = await workbook.xlsx.writeBuffer();
    await assert.rejects(workbook.xlsx.load(buffer.subarray(0, -10)), /truncated ZIP/);
  });

  it('propagates input and output stream failures', async () => {
    const input = new Readable({read() { this.destroy(new Error('input failure')); }});
    const reader = new ExcelJS.stream.xlsx.WorkbookReader(input);
    await assert.rejects(reader.read(), /input failure/);
    const stream = new Writable({write(chunk, encoding, done) { done(new Error('output failure')); }});
    const writer = new ExcelJS.stream.xlsx.WorkbookWriter({stream});
    writer.addWorksheet('Sheet');
    await assert.rejects(writer.commit(), /output failure/);
  });

  for (const stopEarly of [false, true]) {
    it(`cleans up deferred worksheets on ${stopEarly ? 'early exit' : 'completion'}`, async () => {
      const writer = new ExcelJS.stream.xlsx.WorkbookWriter();
      fill(writer.addWorksheet('First'));
      fill(writer.addWorksheet('Second'));
      await writer.commit();
      const input = new PassThrough();
      input.end(writer.stream.read());
      const before = tempDirs();
      let count = 0;
      for await (const sheet of new ExcelJS.stream.xlsx.WorkbookReader(input)) {
        count++;
        expect(tempDirs()).to.have.length(before.length + 1);
        if (stopEarly) break;
        await sheet.read();
      }
      expect(count).to.equal(stopEarly ? 1 : 2);
      expect(tempDirs()).to.deep.equal(before);
    });
  }

  it('rejects a broken streamed workbook without an unhandled temp file error', async () => {
    const before = tempDirs();
    const errors = [];
    const onError = error => errors.push(error);
    process.on('uncaughtException', onError);
    try {
      const reader = new ExcelJS.stream.xlsx.WorkbookReader('./spec/integration/data/missing-bits.xlsx', {worksheets: 'emit'});
      await assert.rejects(async () => {
        for await (const sheet of reader) for await (const row of sheet) row.number;
      });
      await new Promise(resolve => setTimeout(resolve, 50));
    } finally {
      process.off('uncaughtException', onError);
    }
    expect(errors).to.deep.equal([]);
    expect(tempDirs()).to.deep.equal(before);
  });

  it('marks data descriptors in both local and central headers', async () => {
    for (const write of [
      async () => Buffer.from(await (() => { const w = new ExcelJS.Workbook(); fill(w.addWorksheet('Satış')); return w.xlsx.writeBuffer(); })()),
      async () => {
        const chunks = [];
        const stream = new Writable({write(chunk, encoding, callback) { chunks.push(chunk); callback(); }});
        const writer = new ExcelJS.stream.xlsx.WorkbookWriter({stream, useStyles: true});
        fill(writer.addWorksheet('Satış'));
        await writer.commit();
        return Buffer.concat(chunks);
      },
    ]) {
      const buffer = await write();
      const end = buffer.lastIndexOf(Buffer.from('PK\x05\x06', 'latin1'));
      let at = buffer.readUInt32LE(end + 16);
      for (let i = buffer.readUInt16LE(end + 10); i > 0; i--) {
        const local = buffer.readUInt32LE(at + 42);
        // LibreOffice rejects archives whose local and central flags disagree.
        expect(buffer.readUInt16LE(at + 8) & 8).to.equal(buffer.readUInt16LE(local + 6) & 8);
        at += 46 + buffer.readUInt16LE(at + 28) + buffer.readUInt16LE(at + 30) + buffer.readUInt16LE(at + 32);
      }
    }
  });

  it('loads binary data created in another JavaScript realm', async () => {
    const vm = require('vm');
    const workbook = new ExcelJS.Workbook();
    fill(workbook.addWorksheet('Satış'));
    const buffer = await workbook.xlsx.writeBuffer();
    // jsdom, iframes and workers have their own ArrayBuffer constructors.
    const foreign = vm.runInNewContext('new ArrayBuffer(size)', {size: buffer.length});
    new Uint8Array(foreign).set(buffer);
    for (const data of [foreign, vm.runInNewContext('new Uint8Array(data)', {data: foreign})]) {
      const copy = await new ExcelJS.Workbook().xlsx.load(data);
      check(copy.getWorksheet('Satış').getRows(1, 2));
    }
  });
});
