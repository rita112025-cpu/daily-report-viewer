'use strict';

const SHEET_NAME = '工作日報';
const REQUIRED_COLUMNS = ['日期', '工作項目', '進度', '問題／卡點', '下一步'];
const MIN_SANE_YEAR = 1990;
const MAX_SANE_YEAR = 2100;

// 只接受 4 位數年份 + 1~2 位月 + 1~2 位日，分隔符為 / 或 -（同一個字串裡分隔符須一致）
const TEXT_DATE_RE = /^(\d{4})([/-])(\d{1,2})\2(\d{1,2})$/;

const fileInput = document.getElementById('file-input');
const fileNameEl = document.getElementById('file-name');
const rowCountEl = document.getElementById('row-count');
const errorBox = document.getElementById('error-box');
const tableWrap = document.getElementById('table-wrap');
const tableBody = document.querySelector('#report-table tbody');

fileInput.addEventListener('change', handleFileSelect);

function handleFileSelect(event) {
  const file = event.target.files && event.target.files[0];
  if (!file) return;

  fileNameEl.textContent = file.name;
  clearError();
  clearTable();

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
  if (!workbook.SheetNames.includes(SHEET_NAME)) {
    const list = workbook.SheetNames.length ? workbook.SheetNames.join('、') : '（無工作表）';
    showError([
      '找不到工作表「' + SHEET_NAME + '」（比對名稱須完全相同）。',
      '此檔案內的工作表：' + list
    ]);
    return;
  }

  const sheet = workbook.Sheets[SHEET_NAME];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null });

  if (!rows.length) {
    showError(['工作表「' + SHEET_NAME + '」是空的，找不到表頭列。']);
    return;
  }

  const headerRow = rows[0];
  const colIndex = {};
  REQUIRED_COLUMNS.forEach(function (name) {
    colIndex[name] = headerRow.indexOf(name);
  });

  const missing = REQUIRED_COLUMNS.filter(function (name) {
    return colIndex[name] === -1;
  });
  if (missing.length) {
    const headerList = headerRow.map(function (h) { return h === null || h === undefined ? '(空白)' : String(h); }).join('、');
    showError([
      '缺少必要欄位：' + missing.join('、') + '（欄位名稱須完全一致）。',
      '第 1 列目前的表頭：' + headerList
    ]);
    return;
  }

  const dataRows = rows.slice(1);
  const dateErrors = [];
  const records = [];

  dataRows.forEach(function (row, i) {
    const excelRowNum = i + 2; // 第 1 列是表頭，資料從第 2 列開始
    const isEmptyRow = REQUIRED_COLUMNS.every(function (name) {
      const v = row[colIndex[name]];
      return v === null || v === undefined || v === '';
    });
    if (isEmptyRow) return; // 忽略整列都空白的列（常見於 Excel 尾端）

    const rawDate = row[colIndex['日期']];
    const parsedDate = parseDateCell(rawDate);
    if (parsedDate === null) {
      dateErrors.push({ row: excelRowNum, raw: formatRawForError(rawDate) });
      return;
    }

    records.push({
      date: parsedDate,
      rowIndex: i,
      item: cellToText(row[colIndex['工作項目']]),
      progress: cellToText(row[colIndex['進度']]),
      issue: cellToText(row[colIndex['問題／卡點']]),
      next: cellToText(row[colIndex['下一步']])
    });
  });

  if (dateErrors.length) {
    const lines = dateErrors.map(function (e) {
      return '第 ' + e.row + ' 列日期無法解析，原始內容：' + e.raw;
    });
    showError(['以下資料列的日期無法解析，已停止匯入（未顯示任何資料）：'].concat(lines));
    return;
  }

  // 新到舊排序；同日資料維持 Excel 原始列順序（rowIndex 為次要排序鍵，保證穩定）
  records.sort(function (a, b) {
    const diff = b.date.getTime() - a.date.getTime();
    return diff !== 0 ? diff : a.rowIndex - b.rowIndex;
  });

  renderTable(records);
}

function parseDateCell(cell) {
  if (cell === null || cell === undefined || cell === '') return null;

  if (cell instanceof Date) {
    if (isNaN(cell.getTime())) return null;
    return new Date(cell.getFullYear(), cell.getMonth(), cell.getDate());
  }

  if (typeof cell === 'number') {
    return parseSerialNumber(cell);
  }

  if (typeof cell === 'string') {
    return parseDateText(cell.trim());
  }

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
  if (v instanceof Date) return v.toLocaleString();
  return String(v);
}

function formatRawForError(cell) {
  if (cell === null || cell === undefined || cell === '') return '(空白)';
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

function clearTable() {
  tableBody.innerHTML = '';
  tableWrap.hidden = true;
  rowCountEl.textContent = '';
}

function showError(lines) {
  errorBox.innerHTML = '<p class="error-title">匯入失敗，未顯示任何資料：</p><ul>' +
    lines.map(function (l) { return '<li>' + escapeHtml(l) + '</li>'; }).join('') +
    '</ul>';
  errorBox.hidden = false;
  tableWrap.hidden = true;
}

function clearError() {
  errorBox.hidden = true;
  errorBox.innerHTML = '';
}

function escapeHtml(s) {
  const div = document.createElement('div');
  div.textContent = s;
  return div.innerHTML;
}
