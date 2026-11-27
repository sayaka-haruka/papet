/**
 * パペットダンス課題：データ保存用 Apps Script
 *
 * 使い方（くわしくは README.md）
 *  1. Google スプレッドシートを新しく作り、「拡張機能 → Apps Script」を開く
 *  2. このファイルの中身をすべて貼り付けて保存する
 *  3. 関数「setup」を選んで実行する（初回は権限の許可を求められます）
 *     → 実行ログに「実験者用パスワード」が表示されるのでメモする
 *  4. 「デプロイ → 新しいデプロイ → 種類：ウェブアプリ」
 *     実行するユーザー：自分 ／ アクセスできるユーザー：全員
 *     → 表示された URL（…/exec）を実験者用ページに入力する
 *
 * シート
 *  settings    … 実験者用ページで保存した設定（1つのセルに JSON）
 *  data        … 参加者1人につき1行。質問項目の列は自動で増える
 *  motion      … 動きの時系列（参加条件のみ・設定で保存するときだけ）
 *  assignments … 条件の割り当て記録（自動割り当ての人数集計に使う）
 */

const SH = { settings: 'settings', data: 'data', motion: 'motion', assign: 'assignments' };
const ASSIGN_HEADER = ['session_id', 'assigned_at', 'participant', 'condition', 'cb_index', 'human_cb_index', 'mode', 'status'];
const PENDING_MIN = 60;
const TEXT_KEYS = ['participant', 'session_id']; // 「001」などが数値に変わらないよう文字列として書く
const asText_ = v => (v === '' || v === null || v === undefined) ? '' : "'" + String(v); // 割り当て後この分数以内で未完了のものも「進行中」として人数に数える

/* ---------- 初期設定 ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.values(SH).forEach(n => { if (!ss.getSheetByName(n)) ss.insertSheet(n); });
  const a = ss.getSheetByName(SH.assign);
  if (a.getLastRow() === 0) a.appendRow(ASSIGN_HEADER);
  const s = ss.getSheetByName(SH.settings);
  if (s.getLastRow() === 0) s.appendRow(['settings_json', '', 'updated']);
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('ADMIN_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, '').slice(0, 10); p.setProperty('ADMIN_KEY', k); }
  Logger.log('実験者用パスワード: ' + k);
  return k;
}

/** パスワードを自分で決めたいときは、下の文字列を書き換えてこの関数を実行する */
function setAdminKey() {
  const k = 'ここに新しいパスワード';
  PropertiesService.getScriptProperties().setProperty('ADMIN_KEY', k);
  Logger.log('実験者用パスワードを変更しました: ' + k);
}

/* ---------- 入口 ---------- */
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function isAdmin_(k) {
  const a = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  return !!a && String(k || '') === a;
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'settings') return out_({ ok: true, settings: getSettings_() });
    if (p.action === 'ping') return out_({ ok: true, admin: isAdmin_(p.key) });
    if (p.action === 'data') {
      if (!isAdmin_(p.key)) return out_({ ok: false, error: 'auth' });
      return out_(Object.assign({ ok: true }, readData_()));
    }
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, error: 'bad json' }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    if (b.action === 'saveSettings') {
      if (!isAdmin_(b.key)) return out_({ ok: false, error: 'auth' });
      return out_({ ok: true, updated: saveSettings_(b.settings) });
    }
    if (b.action === 'assign') return out_(Object.assign({ ok: true }, assign_(b)));
    if (b.action === 'submit') return out_(Object.assign({ ok: true }, submit_(b)));
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 設定 ---------- */
function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (name === SH.assign) sh.appendRow(ASSIGN_HEADER);
    if (name === SH.settings) sh.appendRow(['settings_json', '', 'updated']);
  }
  return sh;
}
function getSettings_() {
  const v = sheet_(SH.settings).getRange(1, 2).getValue();
  if (!v) return null;
  try { return JSON.parse(v); } catch (e) { return null; }
}
function saveSettings_(s) {
  const now = new Date().toISOString();
  s = s || {};
  s.updated = now;
  const sh = sheet_(SH.settings);
  sh.getRange(1, 1, 1, 3).setValues([['settings_json', JSON.stringify(s), now]]);
  return now;
}

/* ---------- 条件の割り当て ---------- */
function assign_(b) {
  const s = getSettings_() || {};
  const mode = b.mode || s.mode || 'experiment';
  const all = ['part_sync', 'part_dev', 'watch_sync', 'watch_dev'];
  let conds = s.assign === 'fixed' ? [s.fixedCond] : (s.conds || all);
  conds = conds.filter(c => all.indexOf(c) >= 0);
  if (!conds.length) conds = all;

  const sh = sheet_(SH.assign);
  const n = sh.getLastRow() - 1;
  const rows = n > 0 ? sh.getRange(2, 1, n, ASSIGN_HEADER.length).getValues() : [];
  const now = Date.now();
  const active = {}, everyone = {};
  let modeTotal = 0;
  rows.forEach(r => {
    if (r[6] !== mode) return;
    modeTotal++;
    everyone[r[3]] = (everyone[r[3]] || 0) + 1;
    const t = new Date(r[1]).getTime();
    if (r[7] === 'done' || (r[7] === 'started' && now - t < PENDING_MIN * 60000)) active[r[3]] = (active[r[3]] || 0) + 1;
  });
  // 完了＋進行中の人数がいちばん少ない条件（同数なら無作為）
  let min = Infinity, cand = [];
  conds.forEach(c => {
    const v = active[c] || 0;
    if (v < min) { min = v; cand = [c]; } else if (v === min) cand.push(c);
  });
  const cond = cand[Math.floor(Math.random() * cand.length)];
  const sid = 'S' + now.toString(36) + Math.floor(Math.random() * 1e6).toString(36);
  const k = everyone[cond] || 0;
  sh.appendRow([sid, new Date(now).toISOString(), asText_(b.pid), cond, k, modeTotal, mode, 'started']);
  return { session_id: sid, condition: cond, k: k, hk: modeTotal, settings: s };
}

/* ---------- データの書き込み ---------- */
function ensureHeader_(sh, keys) {
  const lastCol = sh.getLastColumn();
  let header = lastCol > 0 && sh.getLastRow() > 0 ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String) : [];
  const add = keys.filter(k => header.indexOf(k) < 0);
  if (add.length) {
    sh.getRange(1, header.length + 1, 1, add.length).setValues([add]);
    header = header.concat(add);
  }
  return header;
}
function submit_(b) {
  const rec = b.record || {};
  rec.received_at = new Date().toISOString();
  const dsh = sheet_(SH.data);
  const header = ensureHeader_(dsh, Object.keys(rec));
  dsh.appendRow(header.map(h => (rec[h] === undefined || rec[h] === null) ? '' : (TEXT_KEYS.indexOf(h) >= 0 ? asText_(rec[h]) : rec[h])));

  let motionRows = 0;
  if (Array.isArray(b.motion) && b.motion.length) {
    const msh = sheet_(SH.motion);
    const keys = Object.keys(b.motion[0]);
    const mh = ensureHeader_(msh, keys);
    const vals = b.motion.map(m => mh.map(h => (m[h] === undefined || m[h] === null) ? '' : (TEXT_KEYS.indexOf(h) >= 0 ? asText_(m[h]) : m[h])));
    msh.getRange(msh.getLastRow() + 1, 1, vals.length, mh.length).setValues(vals);
    motionRows = vals.length;
  }

  // 割り当て記録を「完了」にする
  if (rec.session_id) {
    const ash = sheet_(SH.assign);
    const n = ash.getLastRow() - 1;
    if (n > 0) {
      const ids = ash.getRange(2, 1, n, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]).replace(/^'/, '') === rec.session_id) { ash.getRange(i + 2, 8).setValue(rec.completed ? 'done' : 'aborted'); break; }
      }
    }
  }
  return { motion_rows: motionRows };
}

/* ---------- データの読み出し（実験者用） ---------- */
function readData_() {
  const sh = sheet_(SH.data);
  if (sh.getLastRow() < 1) return { header: [], rows: [] };
  const v = sh.getDataRange().getValues();
  const header = v[0].map(String);
  const rows = v.slice(1).map(r => r.map(x => x instanceof Date ? x.toISOString() : x));
  return { header: header, rows: rows };
}
