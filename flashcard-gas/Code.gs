/**
 * 一問一答（単語帳型＋間隔反復）Webアプリ - サーバー側 (Google Apps Script)
 *
 * 管理用スプレッドシートにバインドして使用します。
 *  - 「教科一覧」シート: A列=教科名 / B列=スプレッドシートURLまたはID / C列=有効(TRUE/空欄=表示, FALSE=非表示)
 *  - 各教科の問題スプレッドシート: 各タブの1行目が見出し (A=空欄, B=答え, C=回)
 *    D〜H列 (次回出題日 / 連続正解数 / 間隔(日) / 不正解回数 / 要修正) は無ければ自動で追加します。
 *  - 管理用スプレッドシートの「学習記録」シートに日付×教科ごとの回答数を記録します（自動作成）。
 */

// ===================== 設定 =====================
const MASTER_SHEET_NAME = '教科一覧';
const TIMEZONE = 'Asia/Tokyo';
const APP_TITLE = '一問一答 復習';

const HEADER_QUESTION = '空欄';
const HEADER_ANSWER = '答え';
const HEADER_TAG = '回';
const HEADER_NEXT = '次回出題日';
const HEADER_STREAK = '連続正解数';
const HEADER_INTERVAL = '間隔(日)';
const HEADER_WRONG = '不正解回数';
const HEADER_FLAG = '要修正';
// D〜H列に置く復習管理列（無ければ自動追加）
const STATE_HEADERS = [HEADER_NEXT, HEADER_STREAK, HEADER_INTERVAL, HEADER_WRONG, HEADER_FLAG];
const LOG_SHEET_NAME = '学習記録';

// ===================== Webアプリ入口 =====================
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

// ===================== スプレッドシートのメニュー =====================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('一問一答')
    .addItem('「教科一覧」シートを作成/確認', 'setupMasterSheet')
    .addItem('全教科の復習管理列(D〜H)を一括追加', 'ensureAllSubjectHeaders')
    .addToUi();
}

/** 「教科一覧」シートが無ければ作成し、見出しを整えます（既存データは変更しません）。 */
function setupMasterSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(MASTER_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(MASTER_SHEET_NAME);
  }
  const head = sh.getRange(1, 1, 1, 3).getValues()[0];
  if (!String(head[0]).trim() && !String(head[1]).trim() && !String(head[2]).trim()) {
    sh.getRange(1, 1, 1, 3).setValues([['教科名', 'スプレッドシートURL', '有効']]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 180);
    sh.setColumnWidth(2, 480);
  }
  try {
    SpreadsheetApp.getUi().alert('「' + MASTER_SHEET_NAME + '」シートの準備ができました。2行目以降に教科を登録してください。');
  } catch (e) { /* UIなし実行時は無視 */ }
}

/** 登録済みの全教科に対してD〜H列の見出しを追加します（任意のメンテナンス用）。 */
function ensureAllSubjectHeaders() {
  const subjects = readMasterList_(true);
  const lines = [];
  subjects.forEach(function (s) {
    try {
      const ss = SpreadsheetApp.openById(s.id);
      let n = 0;
      ss.getSheets().forEach(function (sh) {
        if (isQuestionSheet_(sh)) { ensureStateColumns_(sh); n++; }
      });
      lines.push(s.name + ': ' + n + 'タブを確認');
    } catch (e) {
      lines.push(s.name + ': エラー (' + e.message + ')');
    }
  });
  try { SpreadsheetApp.getUi().alert(lines.join('\n') || '教科が登録されていません。'); } catch (e) { Logger.log(lines.join('\n')); }
}

// ===================== フロントエンドから呼ばれるAPI =====================

/** 有効な教科一覧を返します。 */
function getSubjects() {
  return {
    today: todayStr_(),
    subjects: readMasterList_(false).map(function (s) {
      return { id: s.id, name: s.name };
    })
  };
}

/**
 * 起動時に1回で「教科一覧」と「前回の教科の問題データ」をまとめて返します（通信1往復で済ませる）。
 * @param {string} lastSubjectId 前回選んでいた教科のID（なければ空）
 */
function getInitialData(lastSubjectId) {
  const subjects = readMasterList_(true);
  const enabled = subjects.filter(function (s) { return s.enabled; });
  let data = null;
  if (lastSubjectId && enabled.some(function (s) { return s.id === lastSubjectId; })) {
    try { data = buildSubjectData_(subjects.filter(function (s) { return s.id === lastSubjectId; })[0]); } catch (e) { data = null; }
  }
  return {
    today: todayStr_(),
    subjects: enabled.map(function (s) { return { id: s.id, name: s.name }; }),
    data: data
  };
}

/**
 * 教科の全単元・全問題を一括で返します。
 * 呼び出し時に各タブのD〜H列見出しを自動追加します。
 * @param {string} spreadsheetId
 */
function getSubjectData(spreadsheetId) {
  return buildSubjectData_(findSubject_(spreadsheetId));
}

/**
 * 高速化のため、各タブは getDataRange().getDisplayValues() の1回だけで読み込みます。
 * D〜H列の見出しが無いタブだけ、初回に書き込み処理が走ります。
 */
function buildSubjectData_(subject) {
  const ss = SpreadsheetApp.openById(subject.id);
  const units = [];

  ss.getSheets().forEach(function (sh) {
    const values = sh.getDataRange().getDisplayValues(); // 表示どおりの文字列（数字・年号の書式を保持）
    if (!values.length || !isQuestionHeader_(values[0])) return;

    let cols = findStateColumns_(values[0]);
    if (!cols) cols = ensureStateColumns_(sh); // 初回のみ（見出し追加）

    const questions = [];
    for (let i = 1; i < values.length; i++) {
      const r = values[i];
      const q = r[0] || '';
      const a = r[1] || '';
      if (!String(q).trim() && !String(a).trim()) continue; // 空行はスキップ
      questions.push({
        row: i + 1,
        q: q,
        a: a,
        tag: r[2] || '',
        next: normalizeDate_(r[cols.next - 1]),
        streak: toInt_(r[cols.streak - 1]),
        interval: toInt_(r[cols.interval - 1]),
        wrong: toInt_(r[cols.wrong - 1]),
        flag: String(r[cols.flag - 1] || '').trim() !== ''
      });
    }
    units.push({ name: sh.getName(), questions: questions });
  });

  return {
    id: subject.id,
    name: subject.name,
    today: todayStr_(),
    units: units
  };
}

/**
 * 学習結果をまとめて書き込みます（フロントエンドからバッチ送信）。
 * @param {Array<{id:string, sheet:string, row:number, q:string, a:string, next:string, streak:number, interval:number, wrong:number, flag:boolean}>} updates
 * @param {Array<{date:string, id:string, answered:number, correct:number}>} logs 学習記録（日付×教科ごとの回答数の増分）
 */
function saveResults(updates, logs) {
  updates = Array.isArray(updates) ? updates : [];
  logs = Array.isArray(logs) ? logs : [];
  if (updates.length === 0 && logs.length === 0) return { ok: true, saved: 0, skipped: [] };

  const allowed = {};
  readMasterList_(true).forEach(function (s) { allowed[s.id] = s.name; });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // スプレッドシート → シート ごとにグループ化
    const groups = {};
    updates.forEach(function (u) {
      if (!allowed[u.id]) throw new Error('教科一覧に登録されていないスプレッドシートです: ' + u.id);
      const key = u.id + '\u0000' + u.sheet;
      (groups[key] = groups[key] || []).push(u);
    });

    let saved = 0;
    const skipped = [];
    const ssCache = {};

    Object.keys(groups).forEach(function (key) {
      const list = groups[key];
      const id = list[0].id;
      const sheetName = list[0].sheet;
      const ss = ssCache[id] || (ssCache[id] = SpreadsheetApp.openById(id));
      const sh = ss.getSheetByName(sheetName);
      if (!sh) {
        list.forEach(function (u) { skipped.push(sheetName + ' / ' + u.q); });
        return;
      }
      const cols = ensureStateColumns_(sh);
      const lastRow = sh.getLastRow();
      if (lastRow < 2) {
        list.forEach(function (u) { skipped.push(sheetName + ' / ' + u.q); });
        return;
      }
      // 問題文・答え（行の照合用）を1回で読む
      const ab = sh.getRange(1, 1, lastRow, 2).getDisplayValues();
      const contiguous = cols.streak === cols.next + 1 && cols.interval === cols.next + 2 &&
        cols.wrong === cols.next + 3 && cols.flag === cols.next + 4;
      // 復習管理列（D〜H）も1回で読み、メモリ上で書き換えて最後に1回で書き戻す
      const block = contiguous ? sh.getRange(2, cols.next, lastRow - 1, 5).getValues() : null;
      let changed = false;

      list.forEach(function (u) {
        // 行番号の検証。問題文と答えの両方が一致しなければ、両方一致する行を探す（行の挿入・並べ替え対策）
        let row = Number(u.row);
        const same = function (i) {
          return ab[i] && ab[i][0] === u.q && (u.a === undefined || ab[i][1] === u.a);
        };
        if (!(row >= 2 && row <= lastRow && same(row - 1))) {
          row = -1;
          for (let i = 1; i < ab.length; i++) { if (same(i)) { row = i + 1; break; } }
        }
        if (row < 2) { skipped.push(sheetName + ' / ' + u.q); return; }

        const next = /^\d{4}-\d{2}-\d{2}$/.test(String(u.next)) ? String(u.next) : todayStr_();
        const values = [next, toInt_(u.streak), toInt_(u.interval), toInt_(u.wrong), u.flag ? '✓' : ''];

        if (contiguous) {
          block[row - 2] = values;
          changed = true;
        } else {
          sh.getRange(row, cols.next).setNumberFormat('@').setValue(values[0]);
          sh.getRange(row, cols.streak).setValue(values[1]);
          sh.getRange(row, cols.interval).setValue(values[2]);
          sh.getRange(row, cols.wrong).setValue(values[3]);
          sh.getRange(row, cols.flag).setNumberFormat('@').setValue(values[4]);
        }
        saved++;
      });

      if (changed) sh.getRange(2, cols.next, lastRow - 1, 5).setValues(block);
    });

    if (logs.length) writeLogs_(logs, allowed);

    SpreadsheetApp.flush();
    return { ok: true, saved: saved, skipped: skipped };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 学習記録（直近120日分）を返します。
 * @return {{today:string, rows:Array<{date:string, name:string, answered:number, correct:number}>}}
 */
function getStats() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG_SHEET_NAME);
  const rows = [];
  const today = todayStr_();
  if (sh && sh.getLastRow() >= 2) {
    const from = shiftDate_(today, -120);
    sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues().forEach(function (r) {
      const d = normalizeDate_(r[0]);
      if (!d || d < from) return;
      rows.push({ date: d, name: r[1], answered: toInt_(r[2]), correct: toInt_(r[3]) });
    });
  }
  return { today: today, rows: rows };
}

// ===================== 内部関数 =====================

/** 管理用スプレッドシートの「学習記録」シートに、日付×教科ごとの回答数を加算します。 */
function writeLogs_(logs, allowed) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(LOG_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(LOG_SHEET_NAME);
    sh.getRange(1, 1, 1, 4).setValues([['日付', '教科', '回答数', '正解数']]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
  }
  const lastRow = sh.getLastRow();
  const data = lastRow >= 2 ? sh.getRange(2, 1, lastRow - 1, 4).getDisplayValues() : [];
  const index = {};
  data.forEach(function (r, i) { index[normalizeDate_(r[0]) + '\u0000' + r[1]] = i; });

  // まずメモリ上で全部合算し、最後にまとめて書き込む（同じ日付×教科が複数あっても重複しない）
  const existing = data.length;
  const touched = {};
  logs.forEach(function (l) {
    const name = allowed[l.id];
    const date = normalizeDate_(l.date);
    if (!name || !date) return;
    const key = date + '\u0000' + name;
    let i = index[key];
    if (i === undefined) {
      i = index[key] = data.length;
      data.push([date, name, 0, 0]);
    }
    const r = data[i];
    r[2] = Math.max(0, toInt_(r[2]) + toSignedInt_(l.answered));
    r[3] = Math.max(0, toInt_(r[3]) + toSignedInt_(l.correct));
    if (i < existing) touched[i] = true;
  });
  Object.keys(touched).forEach(function (i) {
    i = Number(i);
    sh.getRange(i + 2, 3, 1, 2).setValues([[data[i][2], data[i][3]]]);
  });
  const appends = data.slice(existing);
  if (appends.length) {
    const start = lastRow + 1;
    sh.getRange(start, 1, appends.length, 1).setNumberFormat('@');
    sh.getRange(start, 1, appends.length, 4).setValues(appends);
  }
}

function shiftDate_(ymd, days) {
  const p = ymd.split('-');
  const d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + days));
  return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
}

function toSignedInt_(v) {
  const n = parseInt(v, 10);
  return isNaN(n) ? 0 : n;
}

/** 管理シートから教科一覧を読み込みます。includeDisabled=true で無効な教科も含めます。 */
function readMasterList_(includeDisabled) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MASTER_SHEET_NAME);
  if (!sh) throw new Error('管理用スプレッドシートに「' + MASTER_SHEET_NAME + '」シートがありません。');
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  const values = sh.getRange(2, 1, lastRow - 1, 3).getValues();
  const list = [];
  values.forEach(function (r) {
    const name = String(r[0]).trim();
    const id = extractSpreadsheetId_(r[1]);
    if (!name || !id) return;
    const enabled = isEnabled_(r[2]);
    if (!includeDisabled && !enabled) return;
    list.push({ name: name, id: id, enabled: enabled });
  });
  return list;
}

function findSubject_(spreadsheetId) {
  const s = readMasterList_(true).filter(function (x) { return x.id === spreadsheetId; })[0];
  if (!s) throw new Error('指定された教科が「' + MASTER_SHEET_NAME + '」に見つかりません。');
  return s;
}

/** TRUE または空欄 → 有効、FALSE → 無効 */
function isEnabled_(v) {
  if (v === false) return false;
  const s = String(v).trim().toUpperCase();
  return !(s === 'FALSE' || s === '0' || s === 'いいえ' || s === '無効');
}

/** URL・IDどちらが入力されてもスプレッドシートIDを取り出します。 */
function extractSpreadsheetId_(input) {
  const s = String(input || '').trim();
  if (!s) return '';
  let m = s.match(/\/spreadsheets\/(?:u\/\d+\/)?d\/([a-zA-Z0-9-_]+)/);
  if (m) return m[1];
  m = s.match(/[?&]id=([a-zA-Z0-9-_]+)/);
  if (m) return m[1];
  m = s.match(/^[a-zA-Z0-9-_]{25,}$/);
  return m ? m[0] : '';
}

/**
 * 問題タブかどうかを判定します。
 * 1行目のA列が「空欄」(または「問題」を含む) か、B列が「答え」(または「答」「解答」を含む) のタブを対象とします。
 */
function isQuestionSheet_(sh) {
  if (sh.getLastRow() < 1 || sh.getLastColumn() < 1) return false;
  return isQuestionHeader_(sh.getRange(1, 1, 1, Math.max(2, Math.min(sh.getLastColumn(), 3))).getDisplayValues()[0]);
}

function isQuestionHeader_(head) {
  const a = String(head[0] || '').trim();
  const b = String(head[1] || '').trim();
  return a === HEADER_QUESTION || a.indexOf('問題') >= 0 || b.indexOf('答') >= 0;
}

/** 見出し行から復習管理列を探します。3つ揃っていなければ null。 */
function findStateColumns_(head) {
  const h = head.map(function (v) { return String(v).trim(); });
  const c = STATE_HEADERS.map(function (name) { return h.indexOf(name) + 1; });
  return c.every(function (x) { return x > 0; }) ? colsObj_(c) : null;
}

/**
 * D〜H列の復習管理見出しを保証し、各列の列番号(1始まり)を返します。
 * - 見出しが既にどこかにあればその列を使用
 * - 無い場合は D〜H の空いている位置に追加、D〜Hが他の内容で埋まっていれば最終列の右に追加
 * A〜C列のデータは一切変更しません。
 */
function ensureStateColumns_(sh) {
  const lastCol = Math.max(sh.getLastColumn(), 3);
  const header = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function (v) { return String(v).trim(); });
  const found = STATE_HEADERS.map(function (h) {
    const idx = header.indexOf(h);
    return idx >= 0 ? idx + 1 : -1;
  });

  if (found.every(function (c) { return c > 0; })) {
    return colsObj_(found);
  }

  const cols = [];
  let appendAt = lastCol + 1;
  STATE_HEADERS.forEach(function (h, i) {
    if (found[i] > 0) { cols.push(found[i]); return; }
    const preferred = 4 + i; // D, E, F, G, H
    const preferredFree = !header[preferred - 1] && cols.indexOf(preferred) < 0 && isColumnEmpty_(sh, preferred);
    let col;
    if (preferredFree) {
      col = preferred;
    } else {
      while (cols.indexOf(appendAt) >= 0 || found.indexOf(appendAt) >= 0) appendAt++;
      col = appendAt++;
    }
    if (col > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
    sh.getRange(1, col).setValue(h).setFontWeight('bold');
    if (h === HEADER_NEXT || h === HEADER_FLAG) {
      // 日付の自動変換を防ぐため、次回出題日の列は書式なしテキストに
      sh.getRange(2, col, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    }
    cols.push(col);
  });
  return colsObj_(cols);
}

function colsObj_(c) {
  return { next: c[0], streak: c[1], interval: c[2], wrong: c[3], flag: c[4] };
}

function isColumnEmpty_(sh, col) {
  const lastRow = sh.getLastRow();
  if (col > sh.getLastColumn() || lastRow < 1) return true;
  const vals = sh.getRange(1, col, lastRow, 1).getDisplayValues();
  return vals.every(function (r) { return String(r[0]).trim() === ''; });
}

function todayStr_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
}

/** Date型・各種文字列を YYYY-MM-DD に正規化（空欄は ''） */
function normalizeDate_(v) {
  if (v === '' || v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, TIMEZONE, 'yyyy-MM-dd');
  }
  const m = String(v).trim().match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
  if (!m) return '';
  return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}

function toInt_(v) {
  const n = parseInt(v, 10);
  return isNaN(n) || n < 0 ? 0 : n;
}
