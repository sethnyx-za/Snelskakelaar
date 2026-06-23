/* ============================================================
   Conversion + comparison core. Pure functions, no DOM.
   ============================================================ */

const DELIM = ';';

/**
 * Normalise a single cell to a safe output string.
 * "Strip/replace offenders": any in-cell semicolon, newline or
 * carriage-return is replaced with a single space so the column
 * count can never break. Runs of whitespace are collapsed and the
 * value is trimmed.
 *
 * @returns {{ value:string, modified:boolean, reasons:string[] }}
 */
function normalizeCell(raw) {
  let s = raw == null ? '' : String(raw);
  const original = s;
  const reasons = [];

  if (s.includes(DELIM)) reasons.push('semicolon');
  if (/[\r\n]/.test(s)) reasons.push('newline');
  if (/\t/.test(s)) reasons.push('tab');

  // Replace structural characters with a space.
  s = s.replace(/[;\r\n\t]+/g, ' ');
  // Collapse whitespace runs and trim.
  s = s.replace(/\s{2,}/g, ' ').trim();

  if (s !== original) {
    // It still counts as "modified" only if we changed something
    // meaningful (offenders) — plain trimming of stray spaces also
    // counts so the spot-check is honest about every transform.
    if (reasons.length === 0) reasons.push('whitespace');
  }

  return { value: s, modified: s !== original, reasons };
}

/**
 * Convert a grid (array of row arrays) into the delimited text plus
 * a detailed report used by the spot-check view.
 *
 * @param {any[][]} grid           raw parsed rows
 * @param {object}  opts
 * @param {boolean} opts.includeHeader  write row 0 into output
 * @param {boolean} opts.trailingDelim  append a ';' after the last column
 * @param {string}  opts.lineEnding     '\n' (LF) or '\r\n' (CRLF)
 * @returns {object} report
 */
function convertGrid(grid, opts) {
  const includeHeader = !!opts.includeHeader;
  const trailingDelim = !!opts.trailingDelim;
  const lineEnding = opts.lineEnding === 'crlf' ? '\r\n' : '\n';

  // Determine the maximum column count across all rows.
  let maxCols = 0;
  for (const row of grid) maxCols = Math.max(maxCols, row.length);

  const normRows = [];      // normalised string cells, full grid
  const modifiedCells = []; // {row, col, original, value, reasons}
  const raggedRows = [];    // rows whose populated col-count differs

  grid.forEach((row, r) => {
    const cells = [];
    let lastNonEmpty = -1;
    for (let c = 0; c < maxCols; c++) {
      const res = normalizeCell(row[c]);
      cells.push(res);
      if (res.value !== '') lastNonEmpty = c;
      if (res.modified) {
        modifiedCells.push({ row: r, col: c, original: row[c] == null ? '' : String(row[c]), value: res.value, reasons: res.reasons });
      }
    }
    normRows.push(cells);
    // record populated width for raggedness check
    cells._width = lastNonEmpty + 1;
  });

  // Header-aware data rows
  const dataStart = includeHeader ? 0 : 1;
  const outputRowIdx = [];
  for (let r = dataStart; r < normRows.length; r++) outputRowIdx.push(r);

  // Structural anomalies. Every output line is padded to the same
  // column count, so a differing *count* never happens — instead we
  // flag the two cases that signal genuine input problems:
  //   1. data spilling BEYOND the header's defined columns
  //      (a value in a column the header never named), and
  //   2. a wholly-empty row that would emit a blank line.
  // Trailing empty cells (header names a column the data leaves blank)
  // are normal and are NOT flagged.
  const headerWidth = normRows.length ? normRows[0]._width : maxCols;
  const blankRows = [];
  outputRowIdx.forEach(r => {
    const w = normRows[r]._width;
    if (w === 0) { blankRows.push({ row: r }); return; }
    if (headerWidth > 0 && w > headerWidth) {
      raggedRows.push({ row: r, width: w, expected: headerWidth });
    }
  });

  // Build output lines (every cell padded to maxCols so columns align).
  const lines = outputRowIdx.map(r => {
    let line = normRows[r].map(c => c.value).join(DELIM);
    if (trailingDelim) line += DELIM;
    return line;
  });
  const text = lines.join(lineEnding);

  // Count empties & non-empties in the output region.
  let emptyCells = 0, totalCells = 0;
  outputRowIdx.forEach(r => {
    normRows[r].forEach(c => { totalCells++; if (c.value === '') emptyCells++; });
  });

  return {
    text,
    lines,
    grid: normRows.map(row => row.map(c => c.value)),
    rawGrid: grid,
    maxCols,
    columnCount: maxCols,
    rowCount: outputRowIdx.length,
    totalRowsInSheet: grid.length,
    includeHeader,
    headerRow: grid.length ? grid[0].map(v => v == null ? '' : String(v)) : [],
    trailingDelim,
    lineEnding,
    modifiedCells,
    raggedRows,
    blankRows,
    headerWidth,
    emptyCells,
    totalCells,
    outputRowIdx,
  };
}

function mode(arr) {
  const counts = new Map();
  let best = arr[0], bestN = 0;
  for (const v of arr) {
    const n = (counts.get(v) || 0) + 1;
    counts.set(v, n);
    if (n > bestN) { bestN = n; best = v; }
  }
  return best;
}

/**
 * Read an .xlsx/.xls/.csv ArrayBuffer into a workbook and return a
 * list of sheet names + a function to extract a grid for a sheet.
 */
function parseWorkbook(arrayBuffer) {
  const wb = XLSX.read(arrayBuffer, { type: 'array', cellDates: true });
  return {
    sheetNames: wb.SheetNames,
    gridFor(name) {
      const ws = wb.Sheets[name];
      // raw:false -> use the value as displayed in Excel (formatted),
      // which is what users expect to land in the text file.
      const grid = XLSX.utils.sheet_to_json(ws, {
        header: 1,
        raw: false,
        defval: '',
        blankrows: false,
      });
      // Trim wholly-empty trailing rows.
      while (grid.length && grid[grid.length - 1].every(c => c === '' || c == null)) grid.pop();
      return grid;
    },
  };
}

/**
 * Compare generated lines against an expected text file.
 * Returns per-line verdicts plus a summary.
 */
function compareOutput(generatedLines, expectedText, cmpOpts) {
  const ignoreTrailingWs = cmpOpts && cmpOpts.ignoreTrailingWs;
  const norm = s => (s == null ? s : (ignoreTrailingWs ? s.replace(/[ \t]+$/, '') : s));

  const expectedLines = expectedText.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  // Drop a single trailing empty line (files commonly end with \n).
  if (expectedLines.length && expectedLines[expectedLines.length - 1] === '') expectedLines.pop();

  const n = Math.max(generatedLines.length, expectedLines.length);
  const rows = [];
  let mismatches = 0;
  for (let i = 0; i < n; i++) {
    const got = generatedLines[i];
    const exp = expectedLines[i];
    const match = (got == null || exp == null) ? false : norm(got) === norm(exp);
    if (!match) mismatches++;
    rows.push({
      line: i + 1,
      got: got == null ? null : got,
      exp: exp == null ? null : exp,
      match,
    });
  }
  return {
    rows,
    mismatches,
    generatedCount: generatedLines.length,
    expectedCount: expectedLines.length,
    perfect: mismatches === 0 && generatedLines.length === expectedLines.length,
  };
}
