(function(root) {
  'use strict';

  function repeatEnd(sheet, startRow) {
    const filledRows = new Set();

    for (const [ref, cell] of sheet.cells) {
      const value = String(cell.value ?? '').trim();

      if (!value || /^[+-]?0+(?:[.,]0+)?$/.test(value)) {
        continue;
      }

      const row = +(ref.match(/\d+$/)?.[0] || 0);

      if (row >= startRow && !sheet.rows.get(row)?.hidden) {
        filledRows.add(row);
      }
    }

    let lastDataRow = 0;

    for (let row = startRow; row <= sheet.maxR; row++) {
      if (sheet.rows.get(row)?.hidden) continue;

      if (filledRows.has(row)) {
        lastDataRow = row;
      } else if (lastDataRow) {
        return lastDataRow;
      }
    }

    return lastDataRow || sheet.maxR;
  }

  function makePlan(book, sheetIndex, column, startRow, chunks) {
    const sheet = book.sheets[sheetIndex];
    if (!sheet) throw Error('Chọn sheet hợp lệ.');
    if (!Number.isInteger(column) || column < 1 || column > sheet.maxC || sheet.cols.get(column)?.hidden) {
      throw Error('Chọn một cột đang hiển thị.');
    }
    if (!Number.isInteger(startRow) || startRow < 1 || startRow > sheet.maxR) {
      throw Error(`Dòng bắt đầu phải nằm trong 1–${sheet.maxR}.`);
    }
    if (!chunks.length) throw Error('Tải nội dung truyện từ file PDF trước.');
    if (chunks.length > 100000) throw Error('Truyện vượt giới hạn 100.000 đoạn.');
    if (sheet.merges.some(m => m.a.r < startRow && m.b.r >= startRow)) {
      throw Error('Dòng bắt đầu cắt ngang một vùng ô gộp. Chọn dòng đầu vùng gộp hoặc dòng ngay sau vùng đó.');
    }

    let endRow = repeatEnd(sheet, startRow);
    let expanded = true;
    while (expanded) {
      expanded = false;
      for (const m of sheet.merges) {
        if (m.a.r <= endRow && m.b.r > endRow) {
          endRow = m.b.r;
          expanded = true;
        }
      }
    }

    const eligible = [];
    for (let r = startRow; r <= endRow; r++) {
      if (sheet.rows.get(r)?.hidden) continue;
      if (sheet.merges.some(m => r >= m.a.r && r <= m.b.r && column >= m.a.c && column <= m.b.c)) continue;
      eligible.push(r);
    }
    if (!eligible.length) {
      throw Error('Vùng chọn không có ô phù hợp: các dòng đang ẩn hoặc cột nằm trong ô gộp.');
    }

    const blockLength = endRow - startRow + 1;
    const copies = Math.max(1, Math.ceil(chunks.length / eligible.length));
    const lastIndex = chunks.length - 1;
    const lastCopy = Math.floor(lastIndex / eligible.length);
    const lastStoryRow = eligible[lastIndex % eligible.length] + lastCopy * blockLength;

    let totalRows = Math.max(endRow, lastStoryRow);
    if (totalRows > endRow) {
      let extended = true;
      while (extended) {
        extended = false;
        const src = startRow + ((totalRows - endRow - 1) % blockLength);
        const offset = totalRows - src;
        for (const m of sheet.merges) {
          if (src >= m.a.r && src <= m.b.r) {
            const bottom = m.b.r + offset;
            if (bottom > totalRows) {
              totalRows = bottom;
              extended = true;
            }
          }
        }
      }
    }

    if (totalRows > 100000) {
      throw Error('Số hàng sau khi lặp vượt 100.000. Chọn vùng mẫu ngắn hơn hoặc chia truyện.');
    }

    const storyRows = [];
    const storyAt = new Map();
    for (let copy = 0; copy < copies; copy++) {
      for (const row of eligible) {
        if (storyRows.length >= chunks.length) break;
        const target = row + copy * blockLength;
        storyAt.set(target, storyRows.length);
        storyRows.push(target);
      }
    }

    return {
      layoutVersion: 4,
      sheetIndex,
      column,
      startRow,
      endRow,
      blockLength,
      copies,
      totalRows,
      addedRows: totalRows - endRow,
      storyRows,
      storyAt
    };
  }

  function sourceRow(sheet, plan, row) {
    const endRow = plan.endRow ?? sheet.maxR;
    if (row <= endRow) return row;
    return plan.startRow + ((row - endRow - 1) % plan.blockLength);
  }

  function mergeAt(sheet, plan, row, column) {
    const source = sourceRow(sheet, plan, row);
    const offset = row - source;
    const m = sheet.merges.find(
      item => source >= item.a.r && source <= item.b.r && column >= item.a.c && column <= item.b.c
    );
    return m ? { a: { r: m.a.r + offset, c: m.a.c }, b: { r: m.b.r + offset, c: m.b.c } } : null;
  }

  function cellAt(sheet, plan, chunks, row, column) {
    const source = sourceRow(sheet, plan, row);
    const ref = root.ExcelWorkbook.colName(column) + source;
    const cell = sheet.cells.get(ref) || { value: '', style: sheet.cols.get(column)?.style || 0 };
    if (column === plan.column && plan.storyAt.has(row)) {
      return { ...cell, value: chunks[plan.storyAt.get(row)], story: true };
    }
    return { ...cell, story: false };
  }

  const api = { makePlan, sourceRow, mergeAt, cellAt };
  root.ExcelLayout = api;
  if (typeof module !== 'undefined') module.exports = api;
})(typeof window === 'undefined' ? globalThis : window);
