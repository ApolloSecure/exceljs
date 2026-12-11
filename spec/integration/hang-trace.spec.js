const fs = require('fs');
const os = require('os');
const path = require('path');
const ExcelJS = require('../../lib/exceljs.nodejs');

describe('File import with data validation', function() {
  this.timeout(20000);

  it('reads a workbook with a validation range using explicit worksheet limits', async function() {
    const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'exceljs-validation-'));
    try {
      const filePath = path.join(directory, 'validation.xlsx');
      const source = new ExcelJS.Workbook();
      const sheet = source.addWorksheet('Validation');
      const rule = {type: 'list', formulae: ['"Yes,No"']};
      sheet.dataValidations.add('B2:E8', rule);
      sheet.getCell('E8').value = 'Yes';
      await source.xlsx.writeFile(filePath);

      const opened = new ExcelJS.Workbook();
      await opened.xlsx.readFile(filePath, {maxRows: 8, maxCols: 5});
      const imported = opened.getWorksheet('Validation');
      expect(imported.getCell('B2').dataValidation).to.deep.equal(rule);
      expect(imported.getCell('E8').dataValidation).to.deep.equal(rule);
      expect(imported.getCell('E8').value).to.equal('Yes');
    } finally {
      fs.rmSync(directory, {recursive: true, force: true});
    }
  });
});
