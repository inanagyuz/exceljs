import { PassThrough } from 'stream';

import { expect } from 'chai';
import ExcelJS from '../../index';

describe('typescript', () => {
  it('accepts partial column definitions', () => {
    const ws = new ExcelJS.Workbook().addWorksheet();
    ws.columns = [{header: 'Id', key: 'id', width: 10}];
    expect(ws.columns[0].key).to.equal('id');
  });
  it('accepts individual outline settings', () => {
    const ws = new ExcelJS.Workbook().addWorksheet();
    ws.properties.outlineProperties = {summaryBelow: false};
    expect(ws.properties.outlineProperties.summaryBelow).to.equal(false);
    ws.properties.outlineProperties = {summaryRight: false};
    expect(ws.properties.outlineProperties.summaryRight).to.equal(false);
  });
  it('accepts formulas without date1904', () => {
    const formula: ExcelJS.CellFormulaValue = {formula: '1+1'};
    const shared: ExcelJS.CellSharedFormulaValue = {sharedFormula: 'A1'};
    expect(formula.date1904).to.be.undefined;
    expect(shared.date1904).to.be.undefined;
  });
  it('accepts rich text in hyperlink cell values', () => {
    const ws = new ExcelJS.Workbook().addWorksheet();
    const link: ExcelJS.CellHyperlinkValue = {
      text: {richText: [{text: 'Example', font: {bold: true}}]},
      hyperlink: 'https://example.com',
    };
    ws.getCell('A1').value = link;
    const val = ws.getCell('A1').value as ExcelJS.CellHyperlinkValue;
    expect(val.hyperlink).to.equal('https://example.com');
    expect(typeof val.text === 'string' ? val.text : val.text.richText[0].text).to.equal('Example');
  });
  it('accepts plain col/row anchors in addImage', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet();
    const imageId = wb.addImage({
      base64: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
      extension: 'png',
    });
    const range: ExcelJS.ImageRange = {
      tl: {col: 0, row: 1},
      br: {col: 2, row: 3},
    };
    ws.addImage(imageId, range);
    ws.addImage(imageId, {
      tl: {col: 0.5, row: 1.5},
      br: {col: 2.5, row: 3.5},
      editAs: 'oneCell',
    });
    const images = ws.getImages();
    expect(images).to.have.length(2);
    expect(images[0].range.tl.nativeCol).to.equal(0);
    expect(images[0].range.br.nativeRow).to.equal(3);
  });
  it('exposes dataValidations on Worksheet', () => {
    const ws = new ExcelJS.Workbook().addWorksheet();
    const rule: ExcelJS.DataValidation = {
      type: 'list',
      allowBlank: false,
      formulae: ['"A,B,C"'],
    };
    ws.dataValidations.add('A1:A10', rule);
    expect(ws.dataValidations.find('A1:A10')).to.deep.equal(rule);
    ws.dataValidations.remove('A1:A10');
    expect(ws.dataValidations.find('A1:A10')).to.be.undefined;
  });
  it('exposes forEachAddress on Range', () => {
    const ws = new ExcelJS.Workbook().addWorksheet();
    ws.getCell('A1').value = 1;
    ws.getCell('B2').value = 2;
    const visited: Array<[string, number, number]> = [];
    ws.dimensions.forEachAddress((address, row, col) => {
      visited.push([address, row, col]);
    });
    expect(visited).to.deep.equal([
      ['A1', 1, 1],
      ['A2', 2, 1],
      ['B1', 1, 2],
      ['B2', 2, 2],
    ]);
  });
  it('async-iterates WorkbookReader and WorksheetReader', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('stream-test');
    ws.getCell('A1').value = 'ok';
    const buffer = await wb.xlsx.writeBuffer();
    const stream = new PassThrough();
    stream.end(buffer);

    const reader = new ExcelJS.stream.xlsx.WorkbookReader(stream, {});
    const wsIter: AsyncIterableIterator<ExcelJS.stream.xlsx.WorksheetReader> = reader[Symbol.asyncIterator]();
    const values: ExcelJS.CellValue[] = [];
    for await (const sheet of wsIter) {
      const rowIter: AsyncIterableIterator<ExcelJS.Row> = sheet[Symbol.asyncIterator]();
      for await (const row of rowIter) {
        values.push(row.getCell(1).value);
      }
    }
    expect(values).to.deep.equal(['ok']);
  });
  it('can create and buffer xlsx', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('blort');
    ws.getCell('A1').value = 7;
    const buffer = await wb.xlsx.writeBuffer({
      useStyles: true,
      useSharedStrings: true,
    });

    const wb2 = new ExcelJS.Workbook();
    await wb2.xlsx.load(buffer);
    const ws2 = wb2.getWorksheet('blort');
    expect(ws2.getCell('A1').value).to.equal(7);
  });
  it('can create and stream xlsx', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('blort');
    ws.getCell('A1').value = 7;

    const wb2 = new ExcelJS.Workbook();
    const stream = new PassThrough();
    await Promise.all([wb2.xlsx.read(stream), wb.xlsx.write(stream)]);
    expect(wb2.getWorksheet('blort').getCell('A1').value).to.equal(7);
  });
});
