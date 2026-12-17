const {strFromU8, strToU8, unzipSync, zipSync} = require('fflate');
const ExcelJS = verquire('exceljs');

describe('Loaded tables', () => {
  it('defaults to a header when headerRowCount is omitted', async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet('Sheet').addTable({
      name: 'Items',
      ref: 'B2',
      columns: [{name: 'Item'}],
      rows: [['Apple']],
    });
    const files = unzipSync(await wb.xlsx.writeBuffer());
    const path = 'xl/tables/table1.xml';
    files[path] = strToU8(strFromU8(files[path]).replace(' headerRowCount="1"', ''));
    const loaded = await new ExcelJS.Workbook().xlsx.load(zipSync(files));
    const table = loaded.worksheets[0].getTable('Items');
    expect(table.rows).to.deep.equal([['Apple']]);
    table.addRow(['Pear']);
    table.commit();
    expect(table.model.tableRef).to.equal('B2:B4');
    expect(loaded.worksheets[0].getCell('B4').value).to.equal('Pear');
  });

  [true, false].forEach(headerRow => {
    it(`reads and appends rows ${headerRow ? 'with' : 'without'} a header`, async () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet');
      ws.addTable({
        name: 'Items',
        ref: 'AA3',
        headerRow,
        totalsRow: true,
        columns: [{name: 'Item'}, {name: 'Count', totalsRowFunction: 'sum'}],
        rows: [['Apple', 2], [null, 3]],
      });
      const loaded = await new ExcelJS.Workbook().xlsx.load(await wb.xlsx.writeBuffer());
      const table = loaded.worksheets[0].getTable('Items');
      table.addRow(['Pear', 4]);
      table.commit();
      const saved = await new ExcelJS.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
      const sheet = saved.worksheets[0];
      const items = sheet.getTable('Items');
      const last = headerRow ? 6 : 5;
      expect(items.ref).to.equal('AA3');
      expect(items.model.tableRef).to.equal(`AA3:AB${last + 1}`);
      expect(items.model.autoFilterRef).to.equal(`AA3:AB${last}`);
      expect(items.rows).to.deep.equal([['Apple', 2], [null, 3], ['Pear', 4]]);
      expect(sheet.getCell(`AA${last}`).value).to.equal('Pear');
      expect(sheet.getCell(`AB${last}`).value).to.equal(4);
      expect(sheet.getCell(`AB${last + 1}`).formula).to.equal('SUBTOTAL(109,Items[Count])');
    });
  });
});
