const {strFromU8, strToU8, unzipSync, zipSync} = require('fflate');
const fs = require('fs');
const {promisify} = require('util');

const ExcelJS = verquire('exceljs');

const IMAGE_FILENAME = `${__dirname}/../data/image.png`;
const TEST_XLSX_FILE_NAME = './spec/out/wb.test.xlsx';
const fsReadFileAsync = promisify(fs.readFile);

// =============================================================================
// Tests

describe('Workbook', () => {
  describe('Images', () => {
    it('preserves explicit and omitted editAs on two-cell anchors', async () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet');
      const id = wb.addImage({filename: IMAGE_FILENAME, extension: 'png'});
      const range = {tl: {col: 0, row: 0}, br: {col: 1, row: 1}};
      ws.addImage(id, range);
      const modes = [undefined, 'twoCell', 'oneCell', 'absolute'];
      modes.forEach(editAs => ws.addImage(id, {...range, editAs}));
      const check = buffer => {
        const xml = strFromU8(unzipSync(buffer)['xl/drawings/drawing1.xml']);
        expect(xml.match(/<xdr:twoCellAnchor[^>]*>/g)).to.deep.equal([
          '<xdr:twoCellAnchor editAs="oneCell">',
          '<xdr:twoCellAnchor>',
          '<xdr:twoCellAnchor editAs="twoCell">',
          '<xdr:twoCellAnchor editAs="oneCell">',
          '<xdr:twoCellAnchor editAs="absolute">',
        ]);
      };
      const buffer = await wb.xlsx.writeBuffer();
      check(buffer);
      const loaded = await new ExcelJS.Workbook().xlsx.load(buffer);
      expect(loaded.worksheets[0].getImages().map(image => image.range.editAs)).to.deep.equal(['oneCell', ...modes]);
      check(await loaded.xlsx.writeBuffer());
    });

    it('writes fractional image coordinates as EMU offsets', async () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet');
      ws.columns = [{width: 10}, {width: 100}, {width: 50}];
      ws.getRow(3).height = 24;
      ws.getRow(4).height = 30;
      const id = wb.addImage({filename: IMAGE_FILENAME, extension: 'png'});
      ws.addImage(id, {tl: {col: 1.5, row: 2.25}, br: {col: 2.5, row: 3.5}});

      const buffer = await wb.xlsx.writeBuffer();
      const xml = strFromU8(unzipSync(buffer)['xl/drawings/drawing1.xml']);
      expect(xml).to.include(
        '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>3333750</xdr:colOff>' +
          '<xdr:row>2</xdr:row><xdr:rowOff>76200</xdr:rowOff></xdr:from>'
      );
      expect(xml).to.include(
        '<xdr:to><xdr:col>2</xdr:col><xdr:colOff>1666875</xdr:colOff>' +
          '<xdr:row>3</xdr:row><xdr:rowOff>190500</xdr:rowOff></xdr:to>'
      );

      const loaded = new ExcelJS.Workbook();
      await loaded.xlsx.load(buffer);
      const {tl, br} = loaded.getWorksheet('Sheet').getImages()[0].range;
      expect([tl.col, tl.row, br.col, br.row]).to.deep.equal([1.5, 2.25, 2.5, 3.5]);
    });

    for (const missing of [true, false]) {
      it(`loads cells with ${missing ? 'a missing' : 'an unsupported'} drawing`, async () => {
        const wb = new ExcelJS.Workbook();
        const ws = wb.addWorksheet('Sheet');
        ws.getCell('A1').value = 'intact';
        const id = wb.addImage({filename: IMAGE_FILENAME, extension: 'png'});
        ws.addImage(id, 'B2:C3');
        const files = unzipSync(await wb.xlsx.writeBuffer());
        const part = 'xl/drawings/drawing1.xml';
        if (missing) {
          delete files[part];
        } else {
          files[part] = strToU8('<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>');
        }

        const loaded = new ExcelJS.Workbook();
        await loaded.xlsx.load(zipSync(files));
        const sheet = loaded.getWorksheet('Sheet');
        expect(sheet.getCell('A1').value).to.equal('intact');
        expect(sheet.getImages()).to.be.empty;
      });
    }

    it('stores background image', () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('blort');
      let wb2;
      let ws2;
      const imageId = wb.addImage({
        filename: IMAGE_FILENAME,
        extension: 'jpeg',
      });

      ws.getCell('A1').value = 'Hello, World!';
      ws.addBackgroundImage(imageId);

      return wb.xlsx
        .writeFile(TEST_XLSX_FILE_NAME)
        .then(() => {
          wb2 = new ExcelJS.Workbook();
          return wb2.xlsx.readFile(TEST_XLSX_FILE_NAME);
        })
        .then(() => {
          ws2 = wb2.getWorksheet('blort');
          expect(ws2).to.not.be.undefined();

          return fsReadFileAsync(IMAGE_FILENAME);
        })
        .then(imageData => {
          const backgroundId2 = ws2.getBackgroundImageId();
          const image = wb2.getImage(backgroundId2);

          expect(Buffer.compare(imageData, image.buffer)).to.equal(0);
        });
    });

    it('stores embedded image and hyperlink', () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('blort');
      let wb2;
      let ws2;

      const imageId = wb.addImage({
        filename: IMAGE_FILENAME,
        extension: 'jpeg',
      });

      ws.getCell('A1').value = 'Hello, World!';
      ws.getCell('A2').value = {
        hyperlink: 'http://www.somewhere.com',
        text: 'www.somewhere.com',
      };
      ws.addImage(imageId, 'C3:E6');

      return wb.xlsx
        .writeFile(TEST_XLSX_FILE_NAME)
        .then(() => {
          wb2 = new ExcelJS.Workbook();
          return wb2.xlsx.readFile(TEST_XLSX_FILE_NAME);
        })
        .then(() => {
          ws2 = wb2.getWorksheet('blort');
          expect(ws2).to.not.be.undefined();

          expect(ws.getCell('A1').value).to.equal('Hello, World!');
          expect(ws.getCell('A2').value).to.deep.equal({
            hyperlink: 'http://www.somewhere.com',
            text: 'www.somewhere.com',
          });

          return fsReadFileAsync(IMAGE_FILENAME);
        })
        .then(imageData => {
          const images = ws2.getImages();
          expect(images.length).to.equal(1);

          const imageDesc = images[0];
          expect(imageDesc.range.tl.col).to.equal(2);
          expect(imageDesc.range.tl.row).to.equal(2);
          expect(imageDesc.range.br.col).to.equal(5);
          expect(imageDesc.range.br.row).to.equal(6);

          const image = wb2.getImage(imageDesc.imageId);
          expect(Buffer.compare(imageData, image.buffer)).to.equal(0);
        });
    });

    it('stores embedded image with oneCell', () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('blort');
      let wb2;
      let ws2;

      const imageId = wb.addImage({
        filename: IMAGE_FILENAME,
        extension: 'jpeg',
      });

      ws.addImage(imageId, {
        tl: {col: 0.1125, row: 0.4},
        br: {col: 2.101046875, row: 3.4},
        editAs: 'oneCell',
      });

      return wb.xlsx
        .writeFile(TEST_XLSX_FILE_NAME)
        .then(() => {
          wb2 = new ExcelJS.Workbook();
          return wb2.xlsx.readFile(TEST_XLSX_FILE_NAME);
        })
        .then(() => {
          ws2 = wb2.getWorksheet('blort');
          expect(ws2).to.not.be.undefined();

          return fsReadFileAsync(IMAGE_FILENAME);
        })
        .then(imageData => {
          const images = ws2.getImages();
          expect(images.length).to.equal(1);

          const imageDesc = images[0];
          expect(imageDesc.range.editAs).to.equal('oneCell');

          const image = wb2.getImage(imageDesc.imageId);
          expect(Buffer.compare(imageData, image.buffer)).to.equal(0);
        });
    });

    it('stores embedded image with one-cell-anchor', () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('blort');
      let wb2;
      let ws2;

      const imageId = wb.addImage({
        filename: IMAGE_FILENAME,
        extension: 'jpeg',
      });

      ws.addImage(imageId, {
        tl: {col: 0.1125, row: 0.4},
        ext: {width: 100, height: 100},
        editAs: 'oneCell',
      });

      return wb.xlsx
        .writeFile(TEST_XLSX_FILE_NAME)
        .then(() => {
          wb2 = new ExcelJS.Workbook();
          return wb2.xlsx.readFile(TEST_XLSX_FILE_NAME);
        })
        .then(() => {
          ws2 = wb2.getWorksheet('blort');
          expect(ws2).to.not.be.undefined();

          return fsReadFileAsync(IMAGE_FILENAME);
        })
        .then(imageData => {
          const images = ws2.getImages();
          expect(images.length).to.equal(1);

          const imageDesc = images[0];
          expect(imageDesc.range.editAs).to.equal('oneCell');
          expect(imageDesc.range.ext.width).to.equal(100);
          expect(imageDesc.range.ext.height).to.equal(100);

          const image = wb2.getImage(imageDesc.imageId);
          expect(Buffer.compare(imageData, image.buffer)).to.equal(0);
        });
    });

    it('stores embedded image with hyperlinks', () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('blort');
      let wb2;
      let ws2;

      const imageId = wb.addImage({
        filename: IMAGE_FILENAME,
        extension: 'jpeg',
      });

      ws.addImage(imageId, {
        tl: {col: 0.1125, row: 0.4},
        ext: {width: 100, height: 100},
        editAs: 'absolute',
        hyperlinks: {
          hyperlink: 'http://www.somewhere.com',
          tooltip: 'www.somewhere.com',
        },
      });

      return wb.xlsx
        .writeFile(TEST_XLSX_FILE_NAME)
        .then(() => {
          wb2 = new ExcelJS.Workbook();
          return wb2.xlsx.readFile(TEST_XLSX_FILE_NAME);
        })
        .then(() => {
          ws2 = wb2.getWorksheet('blort');
          expect(ws2).to.not.be.undefined();

          return fsReadFileAsync(IMAGE_FILENAME);
        })
        .then(imageData => {
          const images = ws2.getImages();
          expect(images.length).to.equal(1);

          const imageDesc = images[0];
          expect(imageDesc.range.editAs).to.equal('absolute');
          expect(imageDesc.range.ext.width).to.equal(100);
          expect(imageDesc.range.ext.height).to.equal(100);

          expect(imageDesc.range.hyperlinks).to.deep.equal({
            hyperlink: 'http://www.somewhere.com',
            tooltip: 'www.somewhere.com',
          });

          const image = wb2.getImage(imageDesc.imageId);
          expect(Buffer.compare(imageData, image.buffer)).to.equal(0);
        });
    });

    it('image extensions should not be case sensitive', () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('blort');
      let wb2;
      let ws2;

      const imageId1 = wb.addImage({
        filename: IMAGE_FILENAME,
        extension: 'PNG',
      });

      const imageId2 = wb.addImage({
        filename: IMAGE_FILENAME,
        extension: 'JPEG',
      });

      ws.addImage(imageId1, {
        tl: {col: 0.1125, row: 0.4},
        ext: {width: 100, height: 100},
      });

      ws.addImage(imageId2, {
        tl: {col: 0.1125, row: 0.4},
        br: {col: 2.101046875, row: 3.4},
        editAs: 'oneCell',
      });

      return wb.xlsx
        .writeFile(TEST_XLSX_FILE_NAME)
        .then(() => {
          wb2 = new ExcelJS.Workbook();
          return wb2.xlsx.readFile(TEST_XLSX_FILE_NAME);
        })
        .then(() => {
          ws2 = wb2.getWorksheet('blort');
          expect(ws2).to.not.be.undefined();

          return fsReadFileAsync(IMAGE_FILENAME);
        })
        .then(imageData => {
          const images = ws2.getImages();
          expect(images.length).to.equal(2);

          const imageDesc1 = images[0];
          expect(imageDesc1.range.ext.width).to.equal(100);
          expect(imageDesc1.range.ext.height).to.equal(100);
          const image1 = wb2.getImage(imageDesc1.imageId);

          const imageDesc2 = images[1];
          expect(imageDesc2.range.editAs).to.equal('oneCell');

          const image2 = wb2.getImage(imageDesc1.imageId);

          expect(Buffer.compare(imageData, image1.buffer)).to.equal(0);
          expect(Buffer.compare(imageData, image2.buffer)).to.equal(0);
        });
    });
  });
});
