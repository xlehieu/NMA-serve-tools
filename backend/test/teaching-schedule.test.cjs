const assert = require('node:assert/strict');
const { test } = require('node:test');
const XLSX = require('xlsx');
const JSZip = require('jszip');
const { ExcelReaderService } = require('../src/modules/excel/excel-reader.service');
const { ExcelTeachingScheduleService } = require('../src/modules/teaching-schedule/excel-teaching-schedule.service');

const service = new ExcelTeachingScheduleService(new ExcelReaderService());
const mappings = { '["NGỮ VĂN","11A1"]': 'NGỮ VĂN 11NC' };

async function schedule({ previous = false, stale = false, invalid = false } = {}) {
  const rows = [
    ['Lịch báo giảng'],
    [previous ? 'Tuần 19' : 'Tuần 20'],
    ['STT', 'Thứ', 'Buổi học', 'Tiết học TKB', 'Kiểu giảng dạy', 'Môn học', 'Lớp học', 'Tiết theo PPCT', 'Ghi chú'],
  ];
  for (let day = 2; day <= 7; day++) {
    for (const session of ['SANG', 'CHIEU']) {
      for (let period = 1; period <= 5; period++) {
        rows.push([rows.length - 2, day, session, period]);
      }
    }
  }
  rows[3].push('Lên lớp', previous ? 'NGỮ VĂN 11NC' : 'Ngữ Văn', '11A1', previous ? 108 : '');
  rows[53].push('Lên lớp', previous ? 'NGỮ VĂN 11NC' : 'Ngữ Văn', '11A1', previous ? 109 : '');
  rows[54].push('Lên lớp', previous ? 'NGỮ VĂN 11NC' : 'Ngữ Văn', '11A1', previous ? (invalid ? 'sai' : 110) : '');
  rows[55].push('Lên lớp', 'GDĐP', '10A3', previous ? 19 : '');
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), 'Sheet1');
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([
    ['STT', 'Tên môn học'], [1, 'NGỮ VĂN 11NC'], [2, 'GDĐP'],
  ]), 'MonHoc');
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([
    ['STT', 'Lớp học'], [1, '11A1'], [2, '10A3'],
  ]), 'LopHoc');
  const buffer = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
  if (!stale) return buffer;

  // Reproduce the source files: XML contains all rows, but dimension is stale.
  const zip = await JSZip.loadAsync(buffer);
  for (const [sheet, ref] of [[1, 'A1:N52'], [2, 'A1:B1'], [3, 'A1:B1']]) {
    const filename = `xl/worksheets/sheet${sheet}.xml`;
    const xml = await zip.file(filename).async('string');
    zip.file(filename, xml.replace(/<dimension ref="[^"]*"\s*\/>/, `<dimension ref="${ref}"/>`));
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}

test('subject selection includes a subject/class found only on Saturday', async () => {
  const result = service.getSubjectChoices(await schedule({ stale: true }), await schedule({ previous: true }));
  assert.deepEqual(result.lessons, [
    { subject: 'Ngữ Văn', className: '11A1' },
    { subject: 'GDĐP', className: '10A3' },
  ]);
});

test('subject choices are read beyond stale dimensions even without a fallback', async () => {
  const result = service.getSubjectChoices(await schedule({ stale: true }), await schedule({ previous: true, stale: true }));
  assert.deepEqual(result.choices, ['NGỮ VĂN 11NC', 'GDĐP']);
});

for (const format of ['xlsx', 'xls']) {
  test(`${format} export keeps all 60 slots and continues PPCT after the previous Saturday`, async () => {
    const output = service.updatePeriods(
      await schedule({ previous: true, stale: true }),
      await schedule({ stale: true }), format, mappings,
    );
    const workbook = XLSX.read(output, { type: 'buffer' });
    const sheet = workbook.Sheets.Sheet1;
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, blankrows: true });
    assert.equal(rows.length, 63);
    assert.equal(rows.filter(row => String(row[1]) === '7').length, 10);
    assert.equal(sheet.A53.v, 50);
    assert.equal(sheet.A63.v, 60);
    assert.equal(sheet.D63.v, 5);
    assert.equal(sheet.F54.v, 'NGỮ VĂN 11NC');
    assert.equal(sheet.H4.v, 111);
    assert.equal(sheet.H54.v, 112);
    assert.equal(sheet.H55.v, 113);
    assert.equal(sheet.H56.v, 20);
    assert.equal(workbook.Sheets.MonHoc.B3.v, 'GDĐP');
    assert.equal(workbook.Sheets.LopHoc.B3.v, '10A3');
  });
}

test('validates previous PPCT cells on Saturday beyond a stale dimension', async () => {
  const previous = await schedule({ previous: true, stale: true, invalid: true });
  const current = await schedule();
  assert.throws(() => service.updatePeriods(previous, current, 'xlsx', mappings), /Ô H55/);
});

test('files with correct dimensions retain their schedule and PPCT behavior', async () => {
  const output = service.updatePeriods(await schedule({ previous: true }), await schedule(), 'xlsx', mappings);
  const sheet = XLSX.read(output, { type: 'buffer' }).Sheets.Sheet1;
  assert.equal(sheet['!ref'], 'A1:I63');
  assert.equal(sheet.H4.v, 111);
  assert.equal(sheet.H56.v, 20);
  assert.equal(sheet.A63.v, 60);
});
