const {Readable} = require('stream');
const {unzipSync, zipSync, strFromU8, strToU8} = require('fflate');

const ExcelJS = verquire('exceljs');
const sheetPath = 'xl/worksheets/sheet1.xml';
const relsPath = 'xl/worksheets/_rels/sheet1.xml.rels';

async function load(data) {
  return (await new ExcelJS.Workbook().xlsx.load(data)).worksheets[0];
}

describe('Worksheet cell round trips', () => {
  let wb;
  let ws;

  beforeEach(() => {
    wb = new ExcelJS.Workbook();
    ws = wb.addWorksheet('Sheet');
    ws.getCell('A1').value = 'text';
  });

  it('reads explicit false alignment attributes (#1908)', async () => {
    ws.getCell('A1').alignment = {horizontal: 'center', wrapText: false, shrinkToFit: false};
    const files = unzipSync(await wb.xlsx.writeBuffer());
    const styles = strFromU8(files['xl/styles.xml']);
    expect(styles).not.to.match(/(wrapText|shrinkToFit)="1"/);
    files['xl/styles.xml'] = strToU8(styles.replace('<alignment ', '<alignment wrapText="0" shrinkToFit="false" '));
    const sheet = await load(zipSync(files));
    expect(sheet.getCell('A1').alignment).to.include({wrapText: false, shrinkToFit: false});
  });

  it('preserves literal commas in custom number formats (#2094)', async () => {
    const format = '_("$"* # ##0,00_);_("$"* (# ##0,00);_("$"* "-"??_);_(@_)';
    ws.getCell('A1').value = 1100;
    ws.getCell('A1').numFmt = format;
    expect((await load(await wb.xlsx.writeBuffer())).getCell('A1').numFmt).to.equal(format);
  });

  it('detaches a non-extensible style before adding a number format (#1454)', () => {
    const style = Object.freeze({font: {bold: true}});
    ws.getCell('A1').style = style;
    ws.getCell('A1').numFmt = '#,##0';
    expect(ws.getCell('A1').style).to.deep.equal({...style, numFmt: '#,##0'});
    expect(style.numFmt).to.equal(undefined);
  });

  it('moves merged ranges before merging inserted and duplicated rows (#2317)', async () => {
    ws.getCell('A2').value = 'master';
    ws.mergeCells('A2:B3');
    ws.insertRow(2, ['new']);
    ws.duplicateRow(2, 1, true);
    ws.mergeCells('A2:B2');
    ws.mergeCells('A3:B3');
    for (const sheet of [ws, await load(await wb.xlsx.writeBuffer())]) {
      expect(sheet.getCell('B5').master).to.equal(sheet.getCell('A4'));
      expect(sheet.getCell('B5').value).to.equal('master');
      sheet.unMergeCells('A4:B5');
      expect(sheet.getCell('A4').isMerged).to.equal(false);
    }
  });

  it('expands a merge across inserted rows and releases its master on unmerge (#2317)', () => {
    ws.mergeCells('A1:B2');
    ws.insertRow(2, []);
    expect(ws.getCell('B2').master).to.equal(ws.getCell('A1'));
    expect(ws.getCell('B3').master).to.equal(ws.getCell('A1'));
    ws.unMergeCells('B3');
    expect(ws.getCell('A1').isMerged).to.equal(false);
  });

  it('keeps individual merged cell borders when copying a worksheet model (#1648)', async () => {
    ws.mergeCells('A1:B1');
    const border = {right: {style: 'medium'}};
    ws.getCell('B1').style = {border};
    const source = await load(await wb.xlsx.writeBuffer());
    const copy = source.workbook.addWorksheet('Copy');
    copy.model = {...source.model, name: 'Copy', mergeCells: source.model.merges};
    expect(copy.getCell('B1').border).to.deep.equal(border);
  });

  it('marks a changed default row height as custom (#1836)', async () => {
    ws.properties.defaultRowHeight = 25;
    const data = await wb.xlsx.writeBuffer();
    expect(strFromU8(unzipSync(data)[sheetPath])).to.match(/<sheetFormatPr [^>]*customHeight="1"/);
    expect((await load(data)).properties.defaultRowHeight).to.equal(25);
  });

  it('keeps styled streaming columns visible without an explicit width (#458)', async () => {
    const writer = new ExcelJS.stream.xlsx.WorkbookWriter({useStyles: true});
    const sheet = writer.addWorksheet('Sheet');
    sheet.columns = [{header: 'one'}, {header: 'two', style: {numFmt: '#,##0'}}];
    sheet.addRow([1, 2]);
    await writer.commit();
    const col = (await load(writer.stream.read())).getColumn(2);
    expect(col.width).to.be.above(0);
    expect(col.hidden).to.equal(false);
  });

  it('loads a missing shared string as an empty cell (#2220)', async () => {
    const files = unzipSync(await wb.xlsx.writeBuffer());
    files[sheetPath] = strToU8(strFromU8(files[sheetPath]).replace('<v>0</v>', '<v>42</v>'));
    const sheet = await load(zipSync(files));
    expect(sheet.getCell('A1').value).to.equal(null);
    await sheet.workbook.xlsx.writeBuffer();
  });

  it('reads notes from a comments subdirectory (#2797)', async () => {
    ws.getCell('A1').note = 'note';
    const files = unzipSync(await wb.xlsx.writeBuffer());
    files['xl/comments/comment1.xml'] = files['xl/comments1.xml'];
    delete files['xl/comments1.xml'];
    files[relsPath] = strToU8(strFromU8(files[relsPath]).replace('../comments1.xml', '/xl/comments/comment1.xml'));
    expect((await load(zipSync(files))).getCell('A1').note).to.equal('note');
  });

  for (const part of ['xl/comments1.xml', 'xl/drawings/vmlDrawing1.vml']) {
    it(`loads notes with missing ${part} (#2797)`, async () => {
      ws.getCell('A1').note = 'note';
      const files = unzipSync(await wb.xlsx.writeBuffer());
      delete files[part];
      const cell = (await load(zipSync(files))).getCell('A1');
      expect(cell.value).to.equal('text');
      if (part.endsWith('.vml')) expect(cell.note).to.equal('note');
    });
  }

  for (const streaming of [false, true]) {
    it(`orders note drawings before backgrounds (streaming=${streaming}, #2771)`, async () => {
      const book = streaming ? new ExcelJS.stream.xlsx.WorkbookWriter() : wb;
      const sheet = streaming ? book.addWorksheet('Sheet') : ws;
      sheet.addBackgroundImage(book.addImage({filename: `${__dirname}/../data/image.png`, extension: 'png'}));
      sheet.getCell('A1').value = 'text';
      sheet.getCell('A1').note = 'note';
      if (streaming) await book.commit();
      const data = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
      const xml = strFromU8(unzipSync(data)[sheetPath]);
      expect(xml).to.match(/<legacyDrawing [^>]*\/><picture /);
      const loaded = await load(data);
      expect(loaded.getBackgroundImageId()).to.equal(0);
      expect(loaded.getCell('A1').note).to.equal('note');
    });
  }

  it('accepts HTML line breaks in VML text boxes (#1958)', async () => {
    ws.getCell('A1').note = 'note';
    const files = unzipSync(await wb.xlsx.writeBuffer());
    const path = 'xl/drawings/vmlDrawing1.vml';
    files[path] = strToU8(strFromU8(files[path]).replace('</v:textbox>', '<div>Button<br>text</div></v:textbox>'));
    expect((await load(zipSync(files))).getCell('A1').note).to.equal('note');
  });

  it('reads ISO dates and formula results in both readers (#2695)', async () => {
    ws.getCell('B1').value = 1;
    ws.getCell('B1').numFmt = 'yyyy-mm-dd';
    const files = unzipSync(await wb.xlsx.writeBuffer());
    files[sheetPath] = strToU8(strFromU8(files[sheetPath])
      .replace('t="s"><v>0</v>', 't="d"><v>2024-02-09</v>')
      .replace('><v>1</v>', ' t="d"><f>A1+0.5</f><v>2024-02-09T12:00:00</v>'));
    const data = zipSync(files);
    const rows = [(await load(data)).getRow(1)];
    const reader = new ExcelJS.stream.xlsx.WorkbookReader(Readable.from([data]), {styles: 'cache'});
    for await (const sheet of reader) {
      for await (const row of sheet) rows.push(row);
    }
    expect(rows).to.have.length(2);
    for (const row of rows) {
      expect(row.getCell(1).value).to.deep.equal(new Date('2024-02-09T00:00:00Z'));
      expect(row.getCell(2).result).to.deep.equal(new Date('2024-02-09T12:00:00Z'));
    }
  });

  for (const streaming of [false, true]) {
    it(`writes URL fragments as worksheet locations (streaming=${streaming}, #1084)`, async () => {
      const book = streaming ? new ExcelJS.stream.xlsx.WorkbookWriter() : wb;
      const sheet = streaming ? book.addWorksheet('Sheet') : ws;
      const hyperlink = 'https://example.org/ui/#/case/2007';
      sheet.getCell('A1').value = {text: 'link', hyperlink};
      if (streaming) await book.commit();
      const data = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
      const files = unzipSync(data);
      expect(strFromU8(files[relsPath])).to.include('Target="https://example.org/ui/"');
      expect(strFromU8(files[sheetPath])).to.include('location="/case/2007"');
      expect((await load(data)).getCell('A1').hyperlink).to.equal(hyperlink);
    });
  }

  it('preserves external hyperlink locations (#1084)', async () => {
    const hyperlink = 'https://example.org/ui/#/case/2007';
    ws.getCell('A1').value = {text: 'link', hyperlink: 'https://example.org/ui/'};
    const files = unzipSync(await wb.xlsx.writeBuffer());
    files[sheetPath] = strToU8(strFromU8(files[sheetPath]).replace('<hyperlink ', '<hyperlink location="/case/2007" '));
    expect((await load(zipSync(files))).getCell('A1').hyperlink).to.equal(hyperlink);
  });
});
