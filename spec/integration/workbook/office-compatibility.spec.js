const {Readable} = require('stream');
const fs = require('fs/promises');
const {strFromU8, strToU8, unzipSync, zipSync} = require('fflate');
const ExcelJS = verquire('exceljs');

describe('Office compatibility', () => {
  let wb;
  let sheet;
  beforeEach(() => {
    wb = new ExcelJS.Workbook();
    sheet = wb.addWorksheet('First');
  });

  const load = buffer => new ExcelJS.Workbook().xlsx.load(buffer);
  const roundTrip = async () => load(await wb.xlsx.writeBuffer());
  const addTable = (name, header = 'Item') =>
    sheet.addTable({
      name,
      ref: 'A1',
      headerRow: true,
      columns: [
        {name: header, filterButton: false},
        {name: 'Price', filterButton: false},
      ],
      rows: [['Apple', 2]],
    });

  it('rejects illegal table names before writing cells', () => {
    for (const name of [
      'bad-name',
      'bad name',
      '2nd',
      'A1',
      'xfd1048576',
      'R1C1',
      'r',
      'C',
      'a'.repeat(256),
    ]) {
      expect(() => addTable(name)).to.throw(/table name/i);
    }
    expect(sheet.rowCount).to.equal(0);
    addTable('Ürün_1.Ç');
  });

  it('rejects duplicate table names across worksheets', () => {
    addTable('Items');
    sheet = wb.addWorksheet('Second');
    expect(() => addTable('ITEMS')).to.throw(/table name/i);
  });

  it('keeps multiline table names identical to header text', async () => {
    addTable('Items', 'First\r\nSecond\nThird');
    const ws = (await roundTrip()).worksheets[0];
    expect(ws.getTable('Items').getColumn(0).name).to.equal('First\nSecond\nThird');
    expect(ws.getCell('A1').value).to.equal('First\nSecond\nThird');
  });

  async function transformTable(transform) {
    addTable('Items');
    const files = unzipSync(await wb.xlsx.writeBuffer());
    const path = 'xl/tables/table1.xml';
    files[path] = strToU8(transform(strFromU8(files[path])));
    return (await load(zipSync(files))).worksheets[0].getTable('Items');
  }

  it('reads hidden filter buttons with calculated columns', async () => {
    const table = await transformTable(xml =>
      xml.replace(
        /(<tableColumn id="1"[^>]*)\/>/,
        '$1><calculatedColumnFormula>1+1</calculatedColumnFormula></tableColumn>'
      )
    );
    expect(table.getColumn(1).name).to.equal('Price');
    expect(table.getColumn(1).filterButton).to.equal(false);
  });

  it('does not invent an autoFilter without a range when saving a table', async () => {
    const table = await transformTable(xml => xml.replace(/<autoFilter .*?<\/autoFilter>/, ''));
    const files = unzipSync(await table.worksheet.workbook.xlsx.writeBuffer());
    expect(strFromU8(files['xl/tables/table1.xml'])).not.to.include('<autoFilter');
  });

  it('skips unsupported filter types and sort state', async () => {
    const table = await transformTable(xml =>
      xml
        .replace(
          /(<filterColumn colId="0"[^>]*)\/>/,
          '$1><dynamicFilter type="aboveAverage"/></filterColumn>'
        )
        .replace('</autoFilter>', '<sortState><sortCondition/></sortState></autoFilter>')
    );
    expect(table.getColumn(1).filterButton).to.equal(false);
  });

  it('reads hidden buttons by column id when Excel omits default filters', async () => {
    const table = await transformTable(xml => xml.replace(/<filterColumn colId="0"[^>]*\/>/, ''));
    expect(table.getColumn(0).filterButton).to.equal(true);
    expect(table.getColumn(1).filterButton).to.equal(false);
  });

  it('writes a note drawing before table parts', async () => {
    addTable('Items');
    sheet.getCell('B2').note = 'Price note';
    const buffer = await wb.xlsx.writeBuffer();
    expect(strFromU8(unzipSync(buffer)['xl/worksheets/sheet1.xml'])).to.match(
      /<legacyDrawing .*<tableParts /
    );
    const ws = (await load(buffer)).worksheets[0];
    expect(ws.getCell('B2').note).to.equal('Price note');
    expect(ws.getTable('Items').rows).to.deep.equal([['Apple', 2]]);
  });

  it('keeps local names separate from each other and global names', async () => {
    wb.addWorksheet('Second');
    const names = [
      {name: 'Input', ranges: ['First!$B$1']},
      {name: 'Input', ranges: ['First!$A$1'], localSheetId: 0},
      {name: 'Input', ranges: ['Second!$A$1'], localSheetId: 1},
    ];
    wb.definedNames.model = names;
    const loaded = await roundTrip();
    expect(loaded.definedNames.model).to.have.deep.members(names);
    expect(loaded.definedNames.getRanges('Input').ranges).to.deep.equal(['First!$B$1']);
    loaded.worksheets.forEach(ws => expect(ws.getCell('A1').names).to.deep.equal(['Input']));
  });

  it('writes one absolute print area name with several ranges', async () => {
    sheet.pageSetup.printArea = 'A1:B3&&D5:E6';
    const buffer = await wb.xlsx.writeBuffer();
    const xml = strFromU8(unzipSync(buffer)['xl/workbook.xml']);
    expect(xml.match(/_xlnm.Print_Area/g)).to.have.length(1);
    expect(xml).to.include('&apos;First&apos;!$A$1:$B$3,&apos;First&apos;!$D$5:$E$6');
    expect((await load(buffer)).worksheets[0].pageSetup.printArea).to.equal(
      sheet.pageSetup.printArea
    );
  });

  for (const [type, formula] of [
    ['custom', 'ISNUMBER(A1)'],
    ['list', 'IF(A1="fruits",$AB$1:$AB$3,$AC$1:$AC$3)'],
    ['date', 'NOW()'],
    ['date', 'TODAY()-1'],
    ['date', "'NOW()'"],
    ['decimal', '1+A1'],
    ['whole', '$A$1'],
    ['textLength', 'LEN(A1)'],
  ]) {
    it(`round trips a ${type} validation formula ${formula}`, async () => {
      sheet.getCell('B1').dataValidation = {type, formulae: [formula]};
      const ws = (await roundTrip()).worksheets[0];
      expect(ws.getCell('B1').dataValidation.formulae).to.deep.equal([formula]);
    });
  }

  it('writes default data bar thresholds and color', async () => {
    sheet.addConditionalFormatting({ref: 'A1:A10', rules: [{type: 'dataBar', priority: 1}]});
    const buffer = await wb.xlsx.writeBuffer();
    const xml = strFromU8(unzipSync(buffer)['xl/worksheets/sheet1.xml']);
    expect(xml).to.include('<cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/>');
    expect(xml).not.to.include('x14:id');
    expect((await load(buffer)).worksheets[0].conditionalFormattings[0].rules[0].type).to.equal(
      'dataBar'
    );
  });

  it('links solid data bars to x14 and keeps automatic thresholds out of base XML', async () => {
    sheet.addConditionalFormatting({
      ref: 'A1:A10',
      rules: [
        {
          type: 'dataBar',
          gradient: false,
          minLength: 5,
          maxLength: 95,
          cfvo: [{type: 'autoMin'}, {type: 'autoMax'}],
        },
      ],
    });
    const buffer = await wb.xlsx.writeBuffer();
    const xml = strFromU8(unzipSync(buffer)['xl/worksheets/sheet1.xml']);
    expect(xml).to.include('<cfvo type="min"/><cfvo type="max"/>');
    expect(xml).to.include('<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>');
    const id = xml.match(/<x14:id>([^<]+)/)[1];
    expect(xml).to.include(`<x14:cfRule type="dataBar" id="${id}"`);
    const ws = (await load(buffer)).worksheets[0];
    expect(ws.conditionalFormattings[0].rules).to.have.length(1);
    expect(ws.conditionalFormattings[0].rules[0].gradient).to.equal(false);
  });

  it('keeps a single conditional formatting rule for multiple ranges', async () => {
    sheet.addConditionalFormatting({
      ref: 'A1:A5 C1:C5',
      rules: [
        {
          type: 'colorScale',
          cfvo: [{type: 'min'}, {type: 'max'}],
          color: [{argb: 'FF77F22C'}, {argb: 'FFDA3F2A'}],
        },
      ],
    });
    const ws = (await roundTrip()).worksheets[0];
    expect(ws.conditionalFormattings[0].ref).to.equal('A1:A5 C1:C5');
    expect(ws.conditionalFormattings[0].rules[0].type).to.equal('colorScale');
  });

  it('maps CSV values in header order even for numeric column names', async () => {
    const ws = await wb.csv.read(Readable.from(['item,2,1\napple,4,5']), {
      parserOptions: {headers: true},
      map: (value, index) => (index ? Number(value) : value),
    });
    expect(ws.getRow(1).values.slice(1)).to.deep.equal(['apple', 4, 5]);
  });

  it('formats CSV dates in files and buffers', async () => {
    sheet.getCell('A1').value = new Date(2018, 0, 5);
    const options = {dateFormat: 'MM/DD/YYYY'};
    expect((await wb.csv.writeBuffer(options)).toString()).to.equal('01/05/2018');
    const file = './spec/out/date-format.csv';
    await wb.csv.writeFile(file, options);
    expect(await fs.readFile(file, 'utf8')).to.equal('01/05/2018');
  });
});
