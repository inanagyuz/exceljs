const {PassThrough, Readable} = require('stream');
const {buffer} = require('stream/consumers');
const {zipSync, unzipSync, strToU8, strFromU8} = require('fflate');

const ExcelJS = verquire('exceljs');
const {WorkbookReader, WorkbookWriter} = ExcelJS.stream.xlsx;

async function readRows(data, options) {
  const rows = [];
  const reader = new WorkbookReader(Readable.from([data]), options);
  for await (const sheet of reader) {
    for await (const row of sheet) rows.push(row);
  }
  return rows;
}

describe('Streaming XLSX', () => {
  it('preserves split UTF-8 characters in shared and inline strings', async () => {
    const value = '中文İğ😀'.repeat(2000);
    const data = zipSync({
      'xl/_rels/workbook.xml.rels': strToU8('<Relationships/>'),
      'xl/sharedStrings.xml': strToU8(`<sst><si><t>${value}</t></si></sst>`),
      'xl/worksheets/sheet1.xml': strToU8(
        '<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c>' +
        `<c r="B1" t="inlineStr"><is><t>${value}</t></is></c></row></sheetData></worksheet>`
      ),
    }, {level: 0});
    function* chunks() {
      for (let i = 0; i < data.length; i += 31) yield data.subarray(i, i + 31);
    }
    const reader = new WorkbookReader(Readable.from(chunks(), {highWaterMark: 1}));
    const values = [];
    for await (const sheet of reader) {
      for await (const row of sheet) values.push(...row.values.slice(1));
    }
    expect(values).to.deep.equal([value, value]);
  });

  it('finishes a PassThrough while its output is being consumed', async () => {
    const stream = new PassThrough({highWaterMark: 16});
    const output = buffer(stream);
    const writer = new WorkbookWriter({stream, useStyles: true, useSharedStrings: true});
    const sheet = writer.addWorksheet('Data');
    sheet.addRow(['done']).commit();
    sheet.commit();
    await writer.commit();
    expect(stream.writableFinished).to.equal(true);
    const rows = await readRows(await output);
    expect(rows[0].getCell(1).value).to.equal('done');
  });

  it('reads dates with cached styles even when styles follow the worksheet', async () => {
    const book = new ExcelJS.Workbook();
    const date = new Date('2023-04-05T00:00:00Z');
    book.addWorksheet('Data').addRow(['date', date]);
    const files = unzipSync(await book.xlsx.writeBuffer());
    const data = zipSync({
      'xl/workbook.xml': files['xl/workbook.xml'],
      'xl/_rels/workbook.xml.rels': files['xl/_rels/workbook.xml.rels'],
      'xl/sharedStrings.xml': files['xl/sharedStrings.xml'],
      'xl/worksheets/sheet1.xml': files['xl/worksheets/sheet1.xml'],
      'xl/styles.xml': files['xl/styles.xml'],
    });
    const plain = await readRows(data);
    expect(plain[0].getCell(2).value).to.be.a('number');
    const styled = await readRows(data, {styles: 'cache'});
    expect(styled[0].getCell(2).value).to.deep.equal(date);
  });

  it('converts numeric formula results with date formats when caching styles', async () => {
    const book = new ExcelJS.Workbook();
    const cell = book.addWorksheet('Data').getCell('A1');
    cell.value = {formula: 'DATE(2023,4,5)', result: 45021};
    cell.numFmt = 'yyyy-mm-dd';
    const rows = await readRows(await book.xlsx.writeBuffer(), {styles: 'cache'});
    expect(rows[0].getCell(1).result).to.deep.equal(new Date('2023-04-05T00:00:00Z'));
  });

  it('writes column and cell number formats to cellXfs', async () => {
    const writer = new WorkbookWriter({useStyles: true});
    const sheet = writer.addWorksheet('Data');
    sheet.columns = [{header: 'Rate', key: 'rate', style: {numFmt: '0.00%'}}];
    const row = sheet.addRow({rate: 0.12});
    row.getCell(2).value = 12;
    row.getCell(2).numFmt = '0.0000';
    await writer.commit();
    const data = writer.stream.read();
    const styles = strFromU8(unzipSync(data)['xl/styles.xml']);
    const xfs = styles.match(/<cellXfs[^>]*>(.*?)<\/cellXfs>/)[1];
    expect(xfs).to.include('numFmtId="10"');
    expect(xfs).to.include('numFmtId="164"');
    const rows = await readRows(data, {styles: 'cache'});
    expect(rows[1].getCell(1).numFmt).to.equal('0.00%');
    expect(rows[1].getCell(2).numFmt).to.equal('0.0000');
  });

  [true, false].forEach(useSharedStrings => {
    it(`preserves distinct rich text with useSharedStrings=${useSharedStrings}`, async () => {
      const writer = new WorkbookWriter({useSharedStrings, useStyles: true});
      const sheet = writer.addWorksheet('Data');
      const first = {richText: [{font: {bold: true}, text: 'One'}, {text: ' more'}]};
      const second = {richText: [{font: {italic: true}, text: 'Two'}, {text: ' others'}]};
      const values = [first, second, first, '[object Object]', JSON.stringify(first)];
      sheet.addRow(values);
      await writer.commit();
      const book = new ExcelJS.Workbook();
      await book.xlsx.load(writer.stream.read());
      expect(book.getWorksheet(1).getRow(1).values.slice(1)).to.deep.equal(values);
    });
  });

  it('reads row breaks after the worksheet rows', async () => {
    const writer = new WorkbookWriter();
    const sheet = writer.addWorksheet('Data');
    sheet.addRow([1]).addPageBreak(2, 5);
    sheet.addRow([2]).addPageBreak();
    await writer.commit();
    const reader = new WorkbookReader(Readable.from([writer.stream.read()]));
    const breaks = [];
    for await (const worksheet of reader) {
      await worksheet.read();
      breaks.push(worksheet.rowBreaks);
    }
    expect(breaks).to.deep.equal([sheet.rowBreaks]);
  });

  it('adds uncommitted rows with inherited styles including empty cells', async () => {
    const writer = new WorkbookWriter({useStyles: true});
    const sheet = writer.addWorksheet('Data');
    sheet.columns = [{key: 'id'}];
    const source = sheet.addRow([1]);
    source.height = 25;
    source.getCell(1).font = {bold: true};
    source.getCell(2).numFmt = '0.00%';
    const rows = sheet.addRows([{id: 2}, [3]], 'i+');
    expect(rows.map(row => row.getCell(1).value)).to.deep.equal([2, 3]);
    expect(rows[1].height).to.equal(25);
    expect(rows[1].getCell(2).numFmt).to.equal('0.00%');
    rows[0].getCell(1).font.bold = false;
    expect(rows[1].getCell(1).font.bold).to.equal(true);
    rows[1].commit();
    expect(sheet.addRows([[4]], 'i')[0].number).to.equal(4);
    await writer.commit();
    expect(await readRows(writer.stream.read())).to.have.length(4);
  });
});
