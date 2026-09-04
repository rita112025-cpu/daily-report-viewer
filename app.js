'use strict';

/* 設計原則
 *
 * 結構綁定（分頁名、表頭列、欄位名）要寬容——來源活頁簿會持續改版，
 * 綁死字串會讓工具在對方改名的當下就壞掉，而且壞得不好查。
 *
 * 資料值（日期能不能解析）維持嚴格——寧可整批不顯示，也不要顯示一半，
 * 讓人誤以為看到的是全部。
 *
 * 兩者性質不同：格式變了不該擋，資料錯了該擋。
 */

// 分頁：先試精確名稱，再試關鍵字，都不中就讓使用者自己選
const SHEET_EXACT = ['工作日報'];
const SHEET_HINTS = ['日報', '工作日誌', '日誌'];

// 欄位：以別名比對，不要求名稱完全一致
const FIELDS = [
  { key: 'date',     label: '日期',       required: true,
    aliases: ['日期', '工作日期'] },
  { key: 'item',     label: '工作項目',   required: true,
    aliases: ['工作項目', '工作內容', '項目', '事項'] },
  { key: 'progress', label: '進度',       required: false,
    aliases: ['進度', '狀態', '任務狀態', '完成度'] },
  { key: 'issue',    label: '問題／卡點', required: false,
    aliases: ['問題／卡點', '問題/卡點', '阻礙說明／需協助事項', '阻礙說明', '阻礙類型', '問題'] },
  { key: 'next',     label: '下一步',     required: false,
    aliases: ['下一步', '後續動作', '後續', '備註'] }
];

const HEADER_SCAN_ROWS = 10;   // 表頭可能不在第 1 列，往下掃這麼多列
const MIN_SANE_YEAR = 1990;
const MAX_SANE_YEAR = 2100;

// 只接受 4 位數年份 + 1~2 位月 + 1~2 位日，分隔符為 / 或 -（同一個字串裡分隔符須一致）
const TEXT_DATE_RE = /^(\d{4})([/-])(\d{1,2})\2(\d{1,2})$/;

const fileInput = document.getElementById('file-input');
const fileNameEl = document.getElementById('file-name');
const rowCountEl = document.getElementById('row-count');
const errorBox = document.getElementById('error-box');
const noticeBox = document.getElementById('notice-box');
const sheetRow = document.getElementById('sheet-row');
const sheetSelect = document.getElementById('sheet-select');
const tableWrap = document.getElementById('table-wrap');
const tableBody = document.querySelector('#report-table tbody');

let currentWorkbook = null;   // 保留在記憶體，供切換分頁時重新解析

fileInput.addEventListener('change', handleFileSelect);
sheetSelect.addEventListener('change', function () {
  if (currentWorkbook && sheetSelect.value) {
    renderSheet(currentWorkbook, sheetSelect.value, true);
  }
});

function handleFileSelect(event) {
  const file = event.target.files && event.target.files[0];
  if (!file) return;

  fileNameEl.textContent = file.name;
  clearAll();

  const reader = new FileReader();
  reader.onload = function (evt) {
    let workbook;
    try {
      const data = new Uint8Array(evt.target.result);
      workbook = XLSX.read(data, { type: 'array', cellDates: true });
    } catch (err) {
      showError(['檔案無法讀取，可能不是有效的 Excel 檔案（' + err.message + '）']);
      resetInput();
      return;
    }
    currentWorkbook = workbook;
    processWorkbook(workbook);
    resetInput();
  };
  reader.onerror = function () {
    showError(['讀取檔案時發生錯誤，請重新選擇檔案。']);
    resetInput();
  };
  reader.readAsArrayBuffer(file);
}

function resetInput() {
  // 允許重新選同一個檔案時仍會觸發 change 事件
  fileInput.value = '';
}

function processWorkbook(workbook) {
  const names = workbook.SheetNames || [];
  if (!names.length) {
    showError(['這個檔案裡沒有任何工作表。']);
    return;
  }

  populateSheetSelect(names);

  const picked = pickSheet(names);
  if (picked.name) {
    sheetSelect.value = picked.name;
    renderSheet(workbook, picked.name, false, picked.how);
  } else {
    // 找不到像日報的分頁：不要直接失敗，讓使用者自己挑
    sheetRow.hidden = false;
    showNotice([
      '找不到名稱像「工作日報」的工作表，請從上方下拉選單選擇要顯示的分頁。',
      '此檔案內的工作表：' + names.join('、')
    ]);
  }
}

// 回傳 { name, how }；how 用於告訴使用者是怎麼挑到的
function pickSheet(names) {
  for (let i = 0; i < SHEET_EXACT.length; i++) {
    if (names.indexOf(SHEET_EXACT[i]) !== -1) {
      return { name: SHEET_EXACT[i], how: 'exact' };
    }
  }
  const hits = names.filter(function (n) {
    return SHEET_HINTS.some(function (h) { return n.indexOf(h) !== -1; });
  });
  if (hits.length === 1) return { name: hits[0], how: 'fuzzy' };
  if (hits.length > 1)  return { name: hits[0], how: 'fuzzy-multi' };
  return { name: null, how: 'none' };
}

function populateSheetSelect(names) {
  sheetSelect.innerHTML = '';
  names.forEach(function (n) {
    const opt = document.createElement('option');
    opt.value = n;
    opt.textContent = n;
    sheetSelect.appendChild(opt);
  });
}

function renderSheet(workbook, sheetName, userPicked, how) {
  clearError();
  clearNotice();
  clearTable();

  const sheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null });

  if (!rows.length) {
    sheetRow.hidden = false;
    showError(['工作表「' + sheetName + '」是空的，找不到表頭列。']);
    return;
  }

  const found = findHeaderRow(rows);
  if (!found) {
    sheetRow.hidden = false;
    showError([
      '在工作表「' + sheetName + '」的前 ' + HEADER_SCAN_ROWS + ' 列中找不到表頭。',
      '表頭至少要有「日期」與「工作項目」兩欄（名稱可為別名，例如「工作內容」）。',
      '若這不是要看的分頁，請從上方下拉選單改選。'
    ]);
    return;
  }

  const records = [];
  const dateErrors = [];
  const dataRows = rows.slice(found.rowIndex + 1);

  dataRows.forEach(function (row, i) {
    const excelRowNum = found.rowIndex + 2 + i;   // 轉回 Excel 的 1-based 列號
    const r = row || [];

    const rawDate = r[found.map.date];
    const rawItem = r[found.map.item];
    if (isBlank(rawDate) && isBlank(rawItem)) return;   // 整列空白，略過

    const parsedDate = parseDateCell(rawDate);
    if (parsedDate === null) {
      dateErrors.push({ row: excelRowNum, raw: formatRawForError(rawDate) });
      return;
    }

    records.push({
      date: parsedDate,
      rowIndex: i,
      item:     pick(r, found.map.item),
      progress: pick(r, found.map.progress),
      issue:    pick(r, found.map.issue),
      next:     pick(r, found.map.next)
    });
  });

  // 資料值維持嚴格：有任何一列日期解析不了就整批不顯示
  if (dateErrors.length) {
    const lines = dateErrors.slice(0, 20).map(function (e) {
      return '第 ' + e.row + ' 列日期無法解析，原始內容：' + e.raw;
    });
    if (dateErrors.length > 20) {
      lines.push('（另有 ' + (dateErrors.length - 20) + ' 列同樣無法解析，未一一列出）');
    }
    sheetRow.hidden = false;
    showError(['以下資料列的日期無法解析，已停止匯入（未顯示任何資料）：'].concat(lines));
    return;
  }

  // 新到舊排序；同日資料維持 Excel 原始列順序（rowIndex 為次要排序鍵，保證穩定）
  records.sort(function (a, b) {
    const diff = b.date.getTime() - a.date.getTime();
    return diff !== 0 ? diff : a.rowIndex - b.rowIndex;
  });

  renderTable(records);
  sheetRow.hidden = false;
  showMappingNotice(sheetName, found, userPicked, how);
}

// 掃描前幾列，挑「命中欄位別名最多」的那一列當表頭。
// 必要欄位（日期、工作項目）都要命中才算數。
function findHeaderRow(rows) {
  let best = null;
  const limit = Math.min(HEADER_SCAN_ROWS, rows.length);

  for (let r = 0; r < limit; r++) {
    const map = mapColumns(rows[r]);
    const hasRequired = FIELDS.every(function (f) {
      return !f.required || map[f.key] !== -1;
    });
    if (!hasRequired) continue;

    const score = FIELDS.reduce(function (n, f) {
      return n + (map[f.key] !== -1 ? 1 : 0);
    }, 0);
    if (!best || score > best.score) {
      best = { rowIndex: r, map: map, score: score, header: rows[r] };
    }
  }
  return best;
}

// 把表頭列對應成 { date: 欄index, item: ..., ... }，找不到為 -1
function mapColumns(headerRow) {
  const norm = (headerRow || []).map(normalizeHeader);
  const map = {};
  FIELDS.forEach(function (f) {
    let idx = -1;
    for (let a = 0; a < f.aliases.length && idx === -1; a++) {
      idx = norm.indexOf(normalizeHeader(f.aliases[a]));
    }
    map[f.key] = idx;
    map[f.key + '_name'] = idx === -1 ? null : String(headerRow[idx]).trim();
  });
  return map;
}

// 比對前正規化：去空白、全形斜線統一
function normalizeHeader(v) {
  if (v === null || v === undefined) return '';
  return String(v).replace(/\s+/g, '').replace(/／/g, '/');
}

function pick(row, idx) {
  return idx === -1 ? '' : cellToText(row[idx]);
}

function isBlank(v) {
  return v === null || v === undefined || v === '';
}

function parseDateCell(cell) {
  if (isBlank(cell)) return null;

  if (cell instanceof Date) {
    if (isNaN(cell.getTime())) return null;
    return new Date(cell.getFullYear(), cell.getMonth(), cell.getDate());
  }
  if (typeof cell === 'number') return parseSerialNumber(cell);
  if (typeof cell === 'string') return parseDateText(cell.trim());
  return null;
}

function parseSerialNumber(n) {
  if (!Number.isFinite(n) || n <= 0) return null;
  const code = XLSX.SSF.parse_date_code(n);
  if (!code) return null;
  return buildStrictDate(code.y, code.m, code.d);
}

function parseDateText(s) {
  const m = TEXT_DATE_RE.exec(s);
  if (!m) return null;
  const y = parseInt(m[1], 10);
  const mo = parseInt(m[3], 10);
  const d = parseInt(m[4], 10);
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
  return buildStrictDate(y, mo, d);
}

// 建立日期後回頭核對年月日是否被 JS 自動進位（例如 2026/02/30 會被 Date 物件自動轉成 3/2），
// 一有進位就代表輸入本來就不是合法日期，回傳 null（不猜測、不修正）。
function buildStrictDate(y, mo, d) {
  if (!isSaneYear(y)) return null;
  const date = new Date(y, mo - 1, d);
  if (date.getFullYear() !== y || date.getMonth() !== mo - 1 || date.getDate() !== d) return null;
  return date;
}

function isSaneYear(y) {
  return y >= MIN_SANE_YEAR && y <= MAX_SANE_YEAR;
}

function cellToText(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return formatDisplayDate(v);
  return String(v);
}

function formatRawForError(cell) {
  if (isBlank(cell)) return '(空白)';
  if (cell instanceof Date) return '[日期物件] ' + cell.toString();
  return String(cell);
}

function formatDisplayDate(d) {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return y + '/' + m + '/' + day;
}

function renderTable(records) {
  tableBody.innerHTML = '';
  records.forEach(function (r) {
    const tr = document.createElement('tr');
    [formatDisplayDate(r.date), r.item, r.progress, r.issue, r.next].forEach(function (text) {
      const td = document.createElement('td');
      td.textContent = text;
      tr.appendChild(td);
    });
    tableBody.appendChild(tr);
  });
  tableWrap.hidden = false;
  rowCountEl.textContent = '共 ' + records.length + ' 筆';
}

// 明確說出「用了哪張分頁、表頭在第幾列、每個欄位對到誰」——
// 自動判斷一旦不出聲，使用者就無從察覺它對錯了。
function showMappingNotice(sheetName, found, userPicked, how) {
  const lines = [];

  if (userPicked) {
    lines.push('目前顯示：工作表「' + sheetName + '」（你手動選擇）。');
  } else if (how === 'exact') {
    lines.push('目前顯示：工作表「' + sheetName + '」。');
  } else if (how === 'fuzzy-multi') {
    lines.push('自動選用工作表「' + sheetName + '」（檔案中有多張名稱相近的分頁，如需其他請從上方改選）。');
  } else {
    lines.push('找不到名稱完全相同的「工作日報」，自動選用「' + sheetName + '」。如需其他分頁請從上方改選。');
  }

  lines.push('表頭位於第 ' + (found.rowIndex + 1) + ' 列，資料自第 ' + (found.rowIndex + 2) + ' 列起。');

  const mapped = [];
  const missing = [];
  FIELDS.forEach(function (f) {
    const name = found.map[f.key + '_name'];
    if (name) {
      mapped.push(f.label + ' ← ' + name);
    } else {
      missing.push(f.label);
    }
  });
  lines.push('欄位對應：' + mapped.join('、'));
  if (missing.length) {
    lines.push('此分頁沒有對應欄位（顯示為空白）：' + missing.join('、'));
  }

  showNotice(lines);
}

function clearAll() {
  clearError();
  clearNotice();
  clearTable();
  sheetRow.hidden = true;
}

function clearTable() {
  tableBody.innerHTML = '';
  tableWrap.hidden = true;
  rowCountEl.textContent = '';
}

function showError(lines) {
  errorBox.innerHTML = '<p class="box-title">匯入失敗，未顯示任何資料：</p><ul>' +
    lines.map(function (l) { return '<li>' + escapeHtml(l) + '</li>'; }).join('') +
    '</ul>';
  errorBox.hidden = false;
  tableWrap.hidden = true;
}

function clearError() {
  errorBox.hidden = true;
  errorBox.innerHTML = '';
}

function showNotice(lines) {
  noticeBox.innerHTML = '<ul>' +
    lines.map(function (l) { return '<li>' + escapeHtml(l) + '</li>'; }).join('') +
    '</ul>';
  noticeBox.hidden = false;
}

function clearNotice() {
  noticeBox.hidden = true;
  noticeBox.innerHTML = '';
}

function escapeHtml(s) {
  const div = document.createElement('div');
  div.textContent = s;
  return div.innerHTML;
}
