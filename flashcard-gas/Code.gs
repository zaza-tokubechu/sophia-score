/**
 * 一問一答（単語帳型＋間隔反復）Webアプリ - サーバー側 (Google Apps Script)
 *
 * 管理用スプレッドシートにバインドして使用します。
 *  - 「教科一覧」シート: A列=教科名 / B列=スプレッドシートURLまたはID / C列=有効(TRUE/空欄=表示, FALSE=非表示)
 *  - 各教科の問題スプレッドシート: 各タブの1行目が見出し (A=空欄, B=答え, C=回)
 *    D〜F列 (次回出題日 / 連続正解数 / 間隔(日)) は無ければ自動で追加します。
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
const STATE_HEADERS = [HEADER_NEXT, HEADER_STREAK, HEADER_INTERVAL];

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
    .addItem('全教科の復習管理列(D〜F)を一括追加', 'ensureAllSubjectHeaders')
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

/** 登録済みの全教科に対してD〜F列の見出しを追加します（任意のメンテナンス用）。 */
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
 * 呼び出し時に各タブのD〜F列見出しを自動追加します。
 * @param {string} spreadsheetId
 */
function getSubjectData(spreadsheetId) {
  return buildSubjectData_(findSubject_(spreadsheetId));
}

/**
 * 高速化のため、各タブは getDataRange().getDisplayValues() の1回だけで読み込みます。
 * D〜F列の見出しが無いタブだけ、初回に書き込み処理が走ります。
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
        interval: toInt_(r[cols.interval - 1])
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
 * @param {Array<{id:string, sheet:string, row:number, q:string, next:string, streak:number, interval:number}>} updates
 */
function saveResults(updates) {
  if (!Array.isArray(updates) || updates.length === 0) return { ok: true, saved: 0, skipped: [] };

  const allowed = {};
  readMasterList_(true).forEach(function (s) { allowed[s.id] = true; });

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
      const colA = sh.getRange(1, 1, lastRow, 1).getDisplayValues().map(function (r) { return r[0]; });

      list.forEach(function (u) {
        // 行番号の検証（問題文が一致しなければ同じ問題文の行を探す＝行の挿入・並べ替え対策）
        let row = Number(u.row);
        if (!(row >= 2 && row <= lastRow && colA[row - 1] === u.q)) {
          const idx = colA.indexOf(u.q, 1);
          row = idx >= 1 ? idx + 1 : -1;
        }
        if (row < 2) { skipped.push(sheetName + ' / ' + u.q); return; }

        const next = /^\d{4}-\d{2}-\d{2}$/.test(String(u.next)) ? String(u.next) : todayStr_();
        const streak = toInt_(u.streak);
        const interval = toInt_(u.interval);

        if (cols.streak === cols.next + 1 && cols.interval === cols.next + 2) {
          const r = sh.getRange(row, cols.next, 1, 3);
          r.setNumberFormats([['@', '0', '0']]);
          r.setValues([[next, streak, interval]]);
        } else {
          sh.getRange(row, cols.next).setNumberFormat('@').setValue(next);
          sh.getRange(row, cols.streak).setValue(streak);
          sh.getRange(row, cols.interval).setValue(interval);
        }
        saved++;
      });
    });

    SpreadsheetApp.flush();
    return { ok: true, saved: saved, skipped: skipped };
  } finally {
    lock.releaseLock();
  }
}

// ===================== 内部関数 =====================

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
  return c.every(function (x) { return x > 0; }) ? { next: c[0], streak: c[1], interval: c[2] } : null;
}

/**
 * D〜F列の復習管理見出しを保証し、各列の列番号(1始まり)を返します。
 * - 見出しが既にどこかにあればその列を使用
 * - 無い場合は D〜F の空いている位置に追加、D〜Fが他の内容で埋まっていれば最終列の右に追加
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
    return { next: found[0], streak: found[1], interval: found[2] };
  }

  const cols = [];
  let appendAt = lastCol + 1;
  STATE_HEADERS.forEach(function (h, i) {
    if (found[i] > 0) { cols.push(found[i]); return; }
    const preferred = 4 + i; // D, E, F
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
    if (h === HEADER_NEXT) {
      // 日付の自動変換を防ぐため、次回出題日の列は書式なしテキストに
      sh.getRange(2, col, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    }
    cols.push(col);
  });
  return { next: cols[0], streak: cols[1], interval: cols[2] };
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
