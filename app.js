/* ============================================================
   UI controller — vanilla JS, no framework, no build step.
   Renders three views (Convert, Spot Check, About) and wires
   file handling, conversion, comparison and local persistence.
   ============================================================ */

const LS_KEY = 'column2txt.settings.v1';

const DEFAULTS = {
  includeHeader: true,     // your sample includes the header row
  trailingDelim: true,     // your sample ends every line with ';'
  lineEnding: 'crlf',      // your sample uses CRLF
  ignoreTrailingWs: true,  // tolerate the stray trailing tabs in reference files
  dark: false,
};
function loadSettings() {
  try {
    const raw = localStorage.getItem(LS_KEY);
    if (raw) return Object.assign({}, DEFAULTS, JSON.parse(raw));
  } catch (_) {}
  return Object.assign({}, DEFAULTS);
}
function saveSettings() {
  try { localStorage.setItem(LS_KEY, JSON.stringify(state.settings)); } catch (_) {}
}

const state = {
  view: 'convert',
  fileName: null,
  workbook: null,      // { sheetNames, gridFor }
  sheetName: null,
  grid: null,          // raw parsed grid for current sheet
  report: null,        // convertGrid() result
  settings: loadSettings(),
  expectedName: null,
  expectedText: null,
  compare: null,       // compareOutput() result
  focusRow: null,      // grid row index linked in the Spot Check inspector
};

/* ----------------------------- icons ----------------------------- */
const I = {
  upload: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="M17 8l-5-5-5 5"/><path d="M12 3v12"/>',
  download: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="m7 10 5 5 5-5"/><path d="M12 15V3"/>',
  copy: '<rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/>',
  check: '<path d="M20 6 9 17l-5-5"/>',
  alert: '<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3z"/><path d="M12 9v4"/><path d="M12 17h.01"/>',
  x: '<path d="M18 6 6 18"/><path d="m6 6 12 12"/>',
  refresh: '<path d="M3 12a9 9 0 0 1 9-9 9.75 9.75 0 0 1 6.74 2.74L21 8"/><path d="M21 3v5h-5"/><path d="M21 12a9 9 0 0 1-9 9 9.75 9.75 0 0 1-6.74-2.74L3 16"/><path d="M3 21v-5h5"/>',
};
function icon(name, size) {
  return `<svg viewBox="0 0 24 24" width="${size || 16}" height="${size || 16}" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${I[name]}</svg>`;
}
function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

/* ----------------------------- rendering ----------------------------- */
const root = document.getElementById('app-root');

function render() {
  // sidebar active state
  document.querySelectorAll('.nav-item[data-view]').forEach(b => {
    b.classList.toggle('active', b.dataset.view === state.view);
  });
  if (state.view === 'convert') renderConvert();
  else if (state.view === 'verify') renderVerify();
  else renderAbout();
}

/* ---------- Convert view ---------- */
function renderConvert() {
  const r = state.report;
  let html = `
    <div class="page-header"><h1>Convert</h1>${r ? chip('green', 'check', 'Converted') : chip('gray', null, 'No file')}</div>
    <p class="page-sub">Drop an Excel file. Every column is joined with a semicolon (<code>;</code>) and every row becomes one line. Nothing leaves your browser.</p>

    <div class="card">
      <div id="drop" class="dropzone">
        ${icon('upload', 32)}
        <div><strong>${state.fileName ? esc(state.fileName) : 'Click or drop an Excel file here'}</strong></div>
        <div class="hint">.xlsx, .xls or .csv — parsed entirely on this device</div>
        <input type="file" id="fileInput" accept=".xlsx,.xls,.csv" hidden />
      </div>
    </div>
  `;

  if (state.workbook) {
    html += `
      <div class="card">
        <div class="card-head">Options</div>
        <div class="grid-3">
          <div>
            <label class="field-label" for="sheetSel">Sheet</label>
            <select class="text-input" id="sheetSel">
              ${state.workbook.sheetNames.map(n => `<option value="${esc(n)}" ${n === state.sheetName ? 'selected' : ''}>${esc(n)}</option>`).join('')}
            </select>
          </div>
          <div>
            <label class="field-label" for="eolSel">Line ending</label>
            <select class="text-input" id="eolSel">
              <option value="crlf" ${state.settings.lineEnding === 'crlf' ? 'selected' : ''}>Windows (CRLF)</option>
              <option value="lf" ${state.settings.lineEnding === 'lf' ? 'selected' : ''}>Unix (LF)</option>
            </select>
          </div>
          <div style="align-self:end">
            <span class="field-label">In-cell <code>;</code> / line breaks</span>
            <span class="chip chip-amber">${icon('refresh', 13)} Replaced with space</span>
          </div>
          <div style="align-self:end">
            <label class="check-row">
              <input type="checkbox" id="hdrToggle" ${state.settings.includeHeader ? 'checked' : ''} />
              Include header row in output
            </label>
          </div>
          <div style="align-self:end">
            <label class="check-row">
              <input type="checkbox" id="trailToggle" ${state.settings.trailingDelim ? 'checked' : ''} />
              Trailing <code>;</code> after last column
            </label>
          </div>
        </div>
      </div>
    `;
  }

  if (r) {
    html += renderStats(r);
    html += renderWarnings(r);

    html += `
      <div class="grid-2">
        <div class="card-table">
          <div class="card-table-head">
            <span class="title">Parsed grid${r.includeHeader ? '' : ' — header row dimmed (excluded)'}</span>
            <span class="muted" style="font-size:0.78rem">${r.totalRowsInSheet} rows × ${r.columnCount} cols</span>
          </div>
          <div class="scrollx" style="max-height:360px;overflow-y:auto">
            ${renderGridTable(r)}
          </div>
        </div>

        <div class="card-table">
          <div class="card-table-head">
            <span class="title">Generated output (${r.rowCount} lines)</span>
            <div class="btn-row">
              <button class="btn btn-secondary" id="copyBtn">${icon('copy', 14)} Copy</button>
              <button class="btn btn-secondary" id="dlBtn">${icon('download', 14)} Download .txt</button>
            </div>
          </div>
          <div style="padding:1rem">
            <div class="output-box" id="outBox">${esc(previewText(r.text))}</div>
          </div>
        </div>
      </div>

      <div class="card-head" style="margin-top:0.5rem">
        <span></span>
        <button class="btn btn-secondary" id="toVerify">${icon('check', 14)} Spot check against expected file →</button>
      </div>
    `;
  }

  root.innerHTML = html;
  wireConvert();
}

function renderStats(r) {
  const issues = r.modifiedCells.length + r.raggedRows.length + r.blankRows.length;
  return `
    <div class="stats">
      <div class="stat"><div class="label">Output rows</div><div class="value">${r.rowCount}</div></div>
      <div class="stat"><div class="label">Columns</div><div class="value">${r.columnCount}</div></div>
      <div class="stat"><div class="label">Cells cleaned</div><div class="value">${r.modifiedCells.length}</div></div>
      <div class="stat"><div class="label">Empty cells</div><div class="value">${r.emptyCells}</div></div>
      <div class="stat"><div class="label">Integrity</div><div class="value">${issues === 0 ? '<span style="color:#15803d">OK</span>' : '<span style="color:#b45309">' + issues + ' flags</span>'}</div></div>
    </div>`;
}

function renderWarnings(r) {
  if (r.modifiedCells.length === 0 && r.raggedRows.length === 0 && r.blankRows.length === 0) {
    return `<div class="card"><div class="card-head">${chip('green', 'check', 'No issues detected')}</div><p class="muted" style="margin:0">Every cell mapped cleanly to one column. No semicolons or line breaks needed replacing, no row spills past the ${r.headerWidth} header column(s), and there are no blank rows.</p></div>`;
  }
  let html = `<div class="card"><div class="card-head">${chip('amber', 'alert', 'Spot-check flags')}</div><ul class="warn-list">`;
  if (r.raggedRows.length) {
    html += `<li><strong>${r.raggedRows.length} row(s)</strong> have data in more columns than the header defines (${r.headerWidth}) — possible stray value. Rows: ${r.raggedRows.slice(0, 12).map(x => x.row + 1).join(', ')}${r.raggedRows.length > 12 ? '…' : ''}.</li>`;
  }
  if (r.blankRows.length) {
    html += `<li><strong>${r.blankRows.length} blank row(s)</strong> will emit an empty line. Rows: ${r.blankRows.slice(0, 12).map(x => x.row + 1).join(', ')}${r.blankRows.length > 12 ? '…' : ''}.</li>`;
  }
  if (r.modifiedCells.length) {
    const sample = r.modifiedCells.slice(0, 8);
    html += `<li><strong>${r.modifiedCells.length} cell(s)</strong> contained characters that would break the layout and were cleaned (semicolon/line-break/tab → space):<ul style="margin-top:0.35rem">`;
    html += sample.map(m => `<li>R${m.row + 1}·C${m.col + 1} <span class="muted">(${m.reasons.join(', ')})</span>: “${esc(clip(m.original, 40))}” → “${esc(clip(m.value, 40))}”</li>`).join('');
    if (r.modifiedCells.length > sample.length) html += `<li class="muted">…and ${r.modifiedCells.length - sample.length} more.</li>`;
    html += `</ul></li>`;
  }
  html += `</ul></div>`;
  return html;
}

function renderGridTable(r) {
  const grid = r.grid;
  const maxRows = 200;
  const shown = Math.min(grid.length, maxRows);
  let html = '<table class="grid"><thead><tr><th class="rownum">#</th>';
  for (let c = 0; c < r.columnCount; c++) {
    const h = r.headerRow[c] != null ? r.headerRow[c] : '';
    html += `<th>${esc(h || 'C' + (c + 1))}</th>`;
  }
  html += '</tr></thead><tbody>';
  const modSet = new Set(r.modifiedCells.map(m => m.row + ':' + m.col));
  for (let rIdx = 0; rIdx < shown; rIdx++) {
    const excluded = !r.includeHeader && rIdx === 0;
    html += `<tr style="${excluded ? 'opacity:0.45' : ''}"><td class="rownum">${rIdx + 1}</td>`;
    for (let c = 0; c < r.columnCount; c++) {
      const mod = modSet.has(rIdx + ':' + c);
      html += `<td class="${mod ? 'cell-modified' : ''}">${esc(clip(grid[rIdx][c], 60))}</td>`;
    }
    html += '</tr>';
  }
  html += '</tbody></table>';
  if (grid.length > maxRows) html += `<div class="empty" style="padding:0.5rem 0.75rem">Showing first ${maxRows} of ${grid.length} rows.</div>`;
  return html;
}

/* ---------- Spot Check view ---------- */
function renderVerify() {
  const r = state.report;
  let html = `<div class="page-header"><h1>Spot Check</h1></div>
    <p class="page-sub">Click any Excel row to see exactly which line it becomes in the .txt (and click a .txt line to jump back to its Excel row). Optionally diff against an expected output file too.</p>`;

  if (!r) {
    html += `<div class="card"><div class="empty">Convert an Excel file first, then come back here to verify it.</div>
      <button class="btn btn-primary" id="goConvert">${icon('upload', 16)} Go to Convert</button></div>`;
    root.innerHTML = html;
    document.getElementById('goConvert')?.addEventListener('click', () => setView('convert'));
    return;
  }

  html += renderStats(r);

  // Interactive row inspector — the heart of the spot check.
  html += renderInspector(r);

  // Expected-file compare
  html += `
    <div class="card">
      <div class="card-head">Compare against expected output</div>
      <p class="muted" style="margin-top:0">Upload the .txt you expect (e.g. a known-good export). Each line is matched against the generated output and mismatches are highlighted.</p>
      <div id="expDrop" class="dropzone">
        ${icon('upload', 32)}
        <div><strong>${state.expectedName ? esc(state.expectedName) : 'Click or drop the expected .txt / .csv file'}</strong></div>
        <div class="hint">Compared locally — never uploaded</div>
        <input type="file" id="expInput" accept=".txt,.csv,.dat" hidden />
      </div>
    </div>`;

  if (state.compare) {
    const c = state.compare;
    html += `<div class="card"><div class="card-head">${
      c.perfect ? chip('green', 'check', 'Perfect match') : chip('red', 'alert', c.mismatches + ' mismatching line(s)')
    }<label class="check-row" style="font-size:0.8rem;font-weight:400"><input type="checkbox" id="ignoreWs" ${state.settings.ignoreTrailingWs ? 'checked' : ''}/> Ignore trailing spaces/tabs</label></div>
    <div class="stats" style="margin-bottom:0.5rem">
      <div class="stat"><div class="label">Generated lines</div><div class="value">${c.generatedCount}</div></div>
      <div class="stat"><div class="label">Expected lines</div><div class="value">${c.expectedCount}</div></div>
      <div class="stat"><div class="label">Mismatches</div><div class="value">${c.mismatches === 0 ? '<span style="color:#15803d">0</span>' : '<span style="color:#b91c1c">' + c.mismatches + '</span>'}</div></div>
    </div>`;
    if (c.generatedCount !== c.expectedCount) {
      html += `<p class="chip chip-amber" style="margin:0.25rem 0">${icon('alert', 13)} Line counts differ — extra/missing rows shown below.</p>`;
    }
    html += `</div>`;

    // Diff list (mismatches first, capped)
    const mism = c.rows.filter(x => !x.match);
    html += `<div class="card-table"><div class="card-table-head"><span class="title">Line-by-line diff</span>
      <label class="check-row" style="font-size:0.78rem"><input type="checkbox" id="onlyMism" ${mism.length ? 'checked' : ''}/> Only mismatches</label></div>
      <div id="diffArea" style="padding:0.75rem 1rem;max-height:420px;overflow:auto">${renderDiff(c, mism.length > 0)}</div></div>`;
  }

  root.innerHTML = html;
  wireVerify();
  // After paint, scroll the linked row/line into view within their panes.
  if (state.focusRow != null) {
    document.querySelector('#vGrid tr.row-focus')?.scrollIntoView({ block: 'nearest' });
    document.querySelector('#vOut .out-line.focus')?.scrollIntoView({ block: 'nearest' });
  }
}

/* Map a grid row index to its output line index (-1 if not emitted). */
function gridToLine(r, gridIdx) { return r.outputRowIdx.indexOf(gridIdx); }

/* ---------- Spot Check: interactive inspector ---------- */
function renderInspector(r) {
  const modSet = new Set(r.modifiedCells.map(m => m.row + ':' + m.col));
  const focus = state.focusRow;

  // Left pane: clickable Excel grid.
  const maxRows = 500;
  const shown = Math.min(r.grid.length, maxRows);
  let gridHtml = '<table class="grid link-grid"><thead><tr><th class="rownum">#</th>';
  for (let c = 0; c < r.columnCount; c++) gridHtml += `<th>${esc(r.headerRow[c] || 'C' + (c + 1))}</th>`;
  gridHtml += '</tr></thead><tbody>';
  for (let i = 0; i < shown; i++) {
    const excluded = !r.includeHeader && i === 0;
    const cls = (i === focus ? 'row-focus' : '') + (excluded ? ' row-excluded' : '');
    gridHtml += `<tr data-row="${i}" class="${cls}"><td class="rownum">${i + 1}</td>`;
    for (let c = 0; c < r.columnCount; c++) {
      const mod = modSet.has(i + ':' + c);
      gridHtml += `<td class="${mod ? 'cell-modified' : ''}">${esc(clip(r.grid[i][c], 60))}</td>`;
    }
    gridHtml += '</tr>';
  }
  gridHtml += '</tbody></table>';
  if (r.grid.length > maxRows) gridHtml += `<div class="empty" style="padding:0.5rem 0.75rem">Showing first ${maxRows} of ${r.grid.length} rows.</div>`;

  // Right pane: clickable generated lines.
  const capLines = 1000;
  let outHtml = '';
  const focusLine = focus != null ? gridToLine(r, focus) : -1;
  r.lines.slice(0, capLines).forEach((line, i) => {
    const cls = 'out-line' + (i === focusLine ? ' focus' : '');
    outHtml += `<div class="${cls}" data-line="${i}"><span class="ln">${i + 1}</span><span class="tx">${esc(line)}</span></div>`;
  });
  if (r.lines.length > capLines) outHtml += `<div class="empty" style="padding:0.5rem">Showing first ${capLines} of ${r.lines.length} lines.</div>`;

  let html = `
    <div class="grid-2">
      <div class="card-table">
        <div class="card-table-head"><span class="title">Excel rows — click one</span>
          <span class="muted" style="font-size:0.78rem">${r.totalRowsInSheet} rows × ${r.columnCount} cols</span></div>
        <div id="vGrid" class="scrollx" style="max-height:420px;overflow-y:auto">${gridHtml}</div>
      </div>
      <div class="card-table">
        <div class="card-table-head"><span class="title">Generated .txt — ${r.rowCount} lines</span>
          <div class="btn-row"><button class="btn btn-secondary" id="copyBtn2">${icon('copy', 14)} Copy</button>
          <button class="btn btn-secondary" id="dlBtn2">${icon('download', 14)} Download</button></div></div>
        <div id="vOut" style="max-height:420px;overflow:auto;padding:0.5rem">${outHtml}</div>
      </div>
    </div>`;

  html += renderFocusDetail(r);
  return html;
}

function renderFocusDetail(r) {
  const focus = state.focusRow;
  if (focus == null) {
    return `<div class="card"><div class="empty" style="padding:0.75rem 0">Select a row above to inspect its column-by-column mapping.</div></div>`;
  }
  const excluded = !r.includeHeader && focus === 0;
  if (excluded) {
    return `<div class="card"><div class="card-head">${chip('gray', null, 'Excel row 1 (header)')}</div>
      <p class="muted" style="margin:0">This is the header row and the “Include header row” option is off, so it is <strong>not written</strong> to the .txt. Turn the toggle on in Convert if you want it included.</p></div>`;
  }
  const lineIdx = gridToLine(r, focus);
  const modSet = new Set(r.modifiedCells.map(m => m.row + ':' + m.col));
  let rowsHtml = '';
  for (let c = 0; c < r.columnCount; c++) {
    const mod = modSet.has(focus + ':' + c);
    const raw = r.rawGrid[focus] ? r.rawGrid[focus][c] : '';
    const val = r.grid[focus][c];
    rowsHtml += `<tr class="${mod ? 'cell-modified-row' : ''}">
      <td class="rownum">${c + 1}</td>
      <td>${esc(r.headerRow[c] || 'C' + (c + 1))}</td>
      <td>${val === '' ? '<span class="muted">(empty)</span>' : esc(val)}</td>
      <td>${mod ? chip('amber', 'refresh', 'cleaned') : ''}</td>
    </tr>`;
  }
  return `
    <div class="card">
      <div class="card-head">
        <span>${chip('blue', null, 'Excel row ' + (focus + 1))} <span class="muted" style="font-size:0.85rem">maps to</span> ${chip('purple', null, '.txt line ' + (lineIdx + 1))}</span>
      </div>
      <div class="card-table" style="margin-bottom:0.75rem">
        <table class="grid"><thead><tr><th class="rownum">Col</th><th>Header</th><th>Value in output</th><th>Note</th></tr></thead>
        <tbody>${rowsHtml}</tbody></table>
      </div>
      <div class="field-label">Resulting line</div>
      <div class="output-box" style="white-space:pre-wrap;word-break:break-all">${esc(r.lines[lineIdx])}</div>
    </div>`;
}

function renderDiff(c, onlyMism) {
  const rows = onlyMism ? c.rows.filter(x => !x.match) : c.rows;
  if (rows.length === 0) return '<div class="empty">No lines to show.</div>';
  const cap = 500;
  let html = '';
  rows.slice(0, cap).forEach(x => {
    if (x.match) {
      html += `<div class="diff-line diff-match"><span class="ln">${x.line}</span><span class="tx">${esc(x.got)}</span></div>`;
    } else {
      html += `<div class="diff-line diff-mismatch"><span class="ln">${x.line}</span><span class="tx">`;
      html += `<span class="diff-sub exp">expected: ${x.exp == null ? '<em>(missing)</em>' : esc(x.exp)}</span>`;
      html += `<span class="diff-sub got">got&nbsp;&nbsp;&nbsp;&nbsp;: ${x.got == null ? '<em>(no line)</em>' : esc(x.got)}</span>`;
      html += `</span></div>`;
    }
  });
  if (rows.length > cap) html += `<div class="empty">Showing first ${cap} of ${rows.length} lines.</div>`;
  return html;
}

/* ---------- About view ---------- */
function renderAbout() {
  root.innerHTML = `
    <div class="page-header"><h1>About</h1></div>
    <div class="card">
      <div class="card-head">What this does</div>
      <p>INSS Snelskakelaar converts the columns of an Excel sheet into a plain-text file where every column is separated by a semicolon (<code>;</code>) and every row sits on its own line.</p>
      <ul class="warn-list">
        <li><strong>100% in-browser.</strong> Files are read with JavaScript on your device. Nothing is uploaded and there is no server.</li>
        <li><strong>Header toggle.</strong> Choose whether the first row (column titles) is written into the output.</li>
        <li><strong>Safe columns.</strong> If a cell itself contains a semicolon, tab or line break, it is replaced with a space so the column count can never break — and every such change is listed in the spot check.</li>
        <li><strong>Spot check.</strong> Review the parsed grid against the generated lines, and diff the result against an expected output file line-by-line.</li>
      </ul>
      <hr class="divider" />
      <div class="card-head">Your settings (saved in this browser)</div>
      <p class="muted" style="margin:0">Include header: <strong>${state.settings.includeHeader ? 'yes' : 'no'}</strong> · Trailing <code>;</code>: <strong>${state.settings.trailingDelim ? 'yes' : 'no'}</strong> · Line ending: <strong>${state.settings.lineEnding === 'crlf' ? 'CRLF' : 'LF'}</strong> · Theme: <strong>${state.settings.dark ? 'dark' : 'light'}</strong>. Stored locally via your browser's cache only.</p>
    </div>`;
}

/* ----------------------------- helpers ----------------------------- */
function chip(color, ic, label) {
  return `<span class="chip chip-${color}">${ic ? icon(ic, 13) : ''}${esc(label)}</span>`;
}
function clip(s, n) { s = s == null ? '' : String(s); return s.length > n ? s.slice(0, n) + '…' : s; }
function previewText(text) {
  const lines = text.split('\n');
  const cap = 500;
  if (lines.length <= cap) return text;
  return lines.slice(0, cap).join('\n') + `\n… (${lines.length - cap} more lines)`;
}

/* ----------------------------- conversion driver ----------------------------- */
function runConversion() {
  if (!state.grid) return;
  state.report = convertGrid(state.grid, {
    includeHeader: state.settings.includeHeader,
    trailingDelim: state.settings.trailingDelim,
    lineEnding: state.settings.lineEnding,
  });
  // re-run any existing comparison against the fresh output
  if (state.expectedText != null) {
    state.compare = compareOutput(state.report.lines, state.expectedText, { ignoreTrailingWs: state.settings.ignoreTrailingWs });
  } else {
    state.compare = null;
  }
}

function loadFile(file) {
  state.fileName = file.name;
  state.focusRow = null;
  const reader = new FileReader();
  reader.onload = e => {
    try {
      state.workbook = parseWorkbook(e.target.result);
      state.sheetName = state.workbook.sheetNames[0];
      state.grid = state.workbook.gridFor(state.sheetName);
      runConversion();
      render();
    } catch (err) {
      alert('Could not read that file: ' + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}

function downloadTxt() {
  if (!state.report) return;
  const blob = new Blob([state.report.text], { type: 'text/plain;charset=utf-8' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  const base = (state.fileName || 'output').replace(/\.[^.]+$/, '');
  a.download = base + '.txt';
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(a.href);
}

function copyOutput(btn) {
  if (!state.report) return;
  navigator.clipboard.writeText(state.report.text).then(() => {
    const old = btn.innerHTML;
    btn.innerHTML = icon('check', 14) + ' Copied';
    setTimeout(() => { btn.innerHTML = old; }, 1400);
  }).catch(() => alert('Copy failed — your browser may block clipboard on file:// pages. Use Download instead.'));
}

/* ----------------------------- wiring ----------------------------- */
function wireDrop(zoneId, inputId, onFile) {
  const zone = document.getElementById(zoneId);
  const input = document.getElementById(inputId);
  if (!zone || !input) return;
  zone.addEventListener('click', () => input.click());
  input.addEventListener('change', () => { if (input.files[0]) onFile(input.files[0]); });
  ['dragenter', 'dragover'].forEach(ev => zone.addEventListener(ev, e => { e.preventDefault(); zone.classList.add('drag'); }));
  ['dragleave', 'drop'].forEach(ev => zone.addEventListener(ev, e => { e.preventDefault(); zone.classList.remove('drag'); }));
  zone.addEventListener('drop', e => { const f = e.dataTransfer.files[0]; if (f) onFile(f); });
}

function wireConvert() {
  wireDrop('drop', 'fileInput', loadFile);

  document.getElementById('sheetSel')?.addEventListener('change', e => {
    state.sheetName = e.target.value;
    state.grid = state.workbook.gridFor(state.sheetName);
    state.focusRow = null;
    runConversion();
    render();
  });
  document.getElementById('hdrToggle')?.addEventListener('change', e => {
    state.settings.includeHeader = e.target.checked;
    saveSettings();
    runConversion();
    render();
  });
  document.getElementById('trailToggle')?.addEventListener('change', e => {
    state.settings.trailingDelim = e.target.checked;
    saveSettings();
    runConversion();
    render();
  });
  document.getElementById('eolSel')?.addEventListener('change', e => {
    state.settings.lineEnding = e.target.value;
    saveSettings();
    runConversion();
    render();
  });
  document.getElementById('dlBtn')?.addEventListener('click', downloadTxt);
  document.getElementById('copyBtn')?.addEventListener('click', e => copyOutput(e.currentTarget));
  document.getElementById('toVerify')?.addEventListener('click', () => setView('verify'));
}

function wireVerify() {
  wireDrop('expDrop', 'expInput', loadExpected);
  document.getElementById('dlBtn2')?.addEventListener('click', downloadTxt);
  document.getElementById('copyBtn2')?.addEventListener('click', e => copyOutput(e.currentTarget));

  // Click an Excel row -> link to its .txt line.
  document.getElementById('vGrid')?.addEventListener('click', e => {
    const tr = e.target.closest('tr[data-row]');
    if (!tr) return;
    state.focusRow = parseInt(tr.dataset.row, 10);
    render();
  });
  // Click a .txt line -> jump back to its Excel row.
  document.getElementById('vOut')?.addEventListener('click', e => {
    const ln = e.target.closest('.out-line[data-line]');
    if (!ln) return;
    const lineIdx = parseInt(ln.dataset.line, 10);
    state.focusRow = state.report.outputRowIdx[lineIdx];
    render();
  });
  document.getElementById('onlyMism')?.addEventListener('change', e => {
    document.getElementById('diffArea').innerHTML = renderDiff(state.compare, e.target.checked);
  });
  document.getElementById('ignoreWs')?.addEventListener('change', e => {
    state.settings.ignoreTrailingWs = e.target.checked;
    saveSettings();
    if (state.expectedText != null) {
      state.compare = compareOutput(state.report.lines, state.expectedText, { ignoreTrailingWs: state.settings.ignoreTrailingWs });
    }
    render();
  });
}

function loadExpected(file) {
  state.expectedName = file.name;
  const reader = new FileReader();
  reader.onload = e => {
    state.expectedText = e.target.result;
    state.compare = compareOutput(state.report.lines, state.expectedText, { ignoreTrailingWs: state.settings.ignoreTrailingWs });
    render();
  };
  reader.readAsText(file);
}

function setView(v) {
  state.view = v;
  closeDrawer();
  render();
}

/* ----------------------------- chrome ----------------------------- */
document.querySelectorAll('.nav-item[data-view]').forEach(b => {
  b.addEventListener('click', () => setView(b.dataset.view));
});

const sidebar = document.getElementById('sidebar');
const scrim = document.getElementById('scrim');
function openDrawer() { sidebar.classList.add('open'); scrim.classList.add('open'); }
function closeDrawer() { sidebar.classList.remove('open'); scrim.classList.remove('open'); }
document.getElementById('hamburger').addEventListener('click', openDrawer);
scrim.addEventListener('click', closeDrawer);

function applyTheme() { document.documentElement.classList.toggle('dark', !!state.settings.dark); }
document.getElementById('themeToggle').addEventListener('click', () => {
  state.settings.dark = !state.settings.dark;
  saveSettings();
  applyTheme();
});

/* ----------------------------- boot ----------------------------- */
applyTheme();
render();
