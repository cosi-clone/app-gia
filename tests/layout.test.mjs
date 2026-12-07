import test from 'node:test';
import assert from 'node:assert/strict';
import '../public/workbook.js';
import '../public/layout.js';

const { ExcelLayout } = globalThis;

function makeSheet({ maxR, maxC = 4, dataRows, hiddenRows = [], merges = [], zerosAfter = [] }) {
  const cells = new Map();
  const rows = new Map();
  const cols = new Map();
  for (let c = 1; c <= maxC; c++) cols.set(c, { width: 80, hidden: false, style: 0 });
  for (let r = 1; r <= maxR; r++) {
    rows.set(r, { height: 15, hidden: hiddenRows.includes(r), style: 0 });
  }
  const activeRows = dataRows ?? Array.from({ length: maxR }, (_, i) => i + 1);
  for (const r of activeRows) {
    cells.set(`A${r}`, { value: `Code-${r}`, style: 1 });
    cells.set(`B${r}`, { value: `Desc-${r}`, style: 2 });
    cells.set(`C${r}`, { value: `${r * 100}`, style: 3 });
  }
  for (const r of zerosAfter) {
    cells.set(`C${r}`, { value: '0', style: 3 });
  }
  return { name: 'Sheet1', cells, rows, cols, merges, maxR, maxC, headerRow: 1 };
}

test('story fits inside original rows: no duplication', () => {
  const sheet = makeSheet({ maxR: 20 });
  const chunks = Array.from({ length: 10 }, (_, i) => `Story ${i + 1}`);
  const plan = ExcelLayout.makePlan({ sheets: [sheet] }, 0, 2, 2, chunks);

  assert.equal(plan.endRow, 20);
  assert.equal(plan.totalRows, 20);
  assert.equal(plan.addedRows, 0);
  assert.equal(plan.storyRows.length, 10);
  assert.equal(plan.storyRows[0], 2);
  assert.equal(plan.storyRows[9], 11);
});

test('story exceeds original rows: duplicates only enough rows to fit', () => {
  const sheet = makeSheet({ maxR: 10 }); // startRow=2..10 -> 9 eligible rows
  const chunks = Array.from({ length: 12 }, (_, i) => `Story ${i + 1}`);
  const plan = ExcelLayout.makePlan({ sheets: [sheet] }, 0, 2, 2, chunks);

  assert.equal(plan.endRow, 10);
  assert.equal(plan.totalRows, 13); // 10 original + 3 duplicated (NOT 19!)
  assert.equal(plan.addedRows, 3);
  assert.equal(plan.storyRows.length, 12);
  assert.equal(plan.storyRows[11], 13);

  // Check duplicated rows copy data from rows 2, 3, 4
  assert.equal(ExcelLayout.sourceRow(sheet, plan, 11), 2);
  assert.equal(ExcelLayout.sourceRow(sheet, plan, 12), 3);
  assert.equal(ExcelLayout.sourceRow(sheet, plan, 13), 4);

  // Column A has duplicated original data, Column B has story chunks
  assert.equal(ExcelLayout.cellAt(sheet, plan, chunks, 11, 1).value, 'Code-2');
  assert.equal(ExcelLayout.cellAt(sheet, plan, chunks, 11, 2).value, 'Story 10');
  assert.equal(ExcelLayout.cellAt(sheet, plan, chunks, 13, 1).value, 'Code-4');
  assert.equal(ExcelLayout.cellAt(sheet, plan, chunks, 13, 2).value, 'Story 12');

  // Boss key mode (column = -1) shows duplicated original data in column B too
  assert.equal(ExcelLayout.cellAt(sheet, { ...plan, column: -1 }, chunks, 13, 2).value, 'Desc-4');
});

test('trailing empty or zero-only rows do not prevent duplicating real data rows', () => {
  const dataRows = Array.from({ length: 10 }, (_, i) => i + 1);
  const zerosAfter = Array.from({ length: 50 }, (_, i) => i + 11);
  const sheet = makeSheet({ maxR: 100, dataRows, zerosAfter });
  const chunks = Array.from({ length: 15 }, (_, i) => `Line ${i + 1}`);
  const plan = ExcelLayout.makePlan({ sheets: [sheet] }, 0, 2, 2, chunks);

  assert.equal(plan.endRow, 10);
  assert.equal(plan.totalRows, 16); // 9 original eligible (2..10) + 6 duplicated (11..16)
  assert.equal(plan.addedRows, 6);
  assert.equal(ExcelLayout.cellAt(sheet, plan, chunks, 11, 1).value, 'Code-2');
  assert.equal(ExcelLayout.cellAt(sheet, plan, chunks, 16, 1).value, 'Code-7');
  assert.equal(ExcelLayout.cellAt(sheet, plan, chunks, 16, 2).value, 'Line 15');
});

test('hidden rows in data block are skipped and never copied into duplicated rows', () => {
  const sheet = makeSheet({ maxR: 6, hiddenRows: [4] }); // startRow=2..6, repeatRows=[2,3,5,6]
  const chunks = Array.from({ length: 7 }, (_, i) => `P${i + 1}`);
  const plan = ExcelLayout.makePlan({ sheets: [sheet] }, 0, 2, 2, chunks);

  // Copy 0: rows 2,3,5,6 (4 chunks). Copy 1: rows 7(->2), 8(->3), 9(->5) (3 chunks) — no hidden row copied!
  assert.deepEqual(plan.repeatRows, [2, 3, 5, 6]);
  assert.equal(plan.totalRows, 9);
  assert.equal(plan.addedRows, 3);
  assert.deepEqual(plan.storyRows, [2, 3, 5, 6, 7, 8, 9]);
  assert.equal(ExcelLayout.cellAt(sheet, plan, chunks, 9, 1).value, 'Code-5');
  assert.equal(ExcelLayout.cellAt(sheet, plan, chunks, 9, 2).value, 'P7');
});

test('blank rows and rows with only hidden-column values are never copied', () => {
  const sheet = makeSheet({
    maxR: 20,
    maxC: 4,
    dataRows: [1, 2, 3, 5, 6] // row 4 is blank, rows 7..20 are blank
  });
  // Hide column 4 and put helper values on blank rows 4 and 7..20
  sheet.cols.set(4, { width: 80, hidden: true, style: 0 });
  for (let r = 4; r <= 20; r++) {
    sheet.cells.set(`D${r}`, { value: `hidden-${r}`, style: 0 });
  }

  const chunks = Array.from({ length: 7 }, (_, i) => `S${i + 1}`);
  const plan = ExcelLayout.makePlan({ sheets: [sheet] }, 0, 2, 2, chunks);

  assert.equal(plan.endRow, 6);
  assert.deepEqual(plan.repeatRows, [2, 3, 5, 6]);
  assert.equal(plan.totalRows, 9);
  assert.equal(plan.addedRows, 3);
  assert.deepEqual(plan.storyRows, [2, 3, 5, 6, 7, 8, 9]);
  assert.equal(ExcelLayout.sourceRow(sheet, plan, 7), 2);
  assert.equal(ExcelLayout.sourceRow(sheet, plan, 8), 3);
  assert.equal(ExcelLayout.sourceRow(sheet, plan, 9), 5);
  assert.equal(ExcelLayout.cellAt(sheet, plan, chunks, 9, 1).value, 'Code-5');
  assert.equal(ExcelLayout.cellAt(sheet, plan, chunks, 9, 2).value, 'S7');
});

test('merged cell on another column at boundary extends totalRows cleanly', () => {
  const sheet = makeSheet({
    maxR: 6,
    merges: [{ a: { r: 2, c: 1 }, b: { r: 3, c: 1 } }] // A2:A3 merged
  });
  // startRow=2..6 (5 eligible rows in col 2). 6 chunks -> last story row is 7 (source row 2).
  // A7:A8 is merged, so totalRows should extend to 8 to avoid cutting the merge.
  const chunks = Array.from({ length: 6 }, (_, i) => `C${i + 1}`);
  const plan = ExcelLayout.makePlan({ sheets: [sheet] }, 0, 2, 2, chunks);

  assert.equal(plan.storyRows[5], 7);
  assert.equal(plan.totalRows, 8);
  assert.deepEqual(ExcelLayout.mergeAt(sheet, plan, 7, 1), {
    a: { r: 7, c: 1 },
    b: { r: 8, c: 1 }
  });
});
