/**
 * QR提出チェック ⇔ Googleスプレッドシート 同期用プログラム
 *
 * 使い方（最初の1回だけ）
 *  1. 新しいGoogleスプレッドシートを作る（名前は自由。例：理科 提出物チェック）
 *  2. メニュー「拡張機能」→「Apps Script」を開く
 *  3. 最初から書いてあるコードを全部消して、このファイルの中身を全部貼り付けて保存
 *  4. 右上「デプロイ」→「新しいデプロイ」→ 歯車から「ウェブアプリ」を選ぶ
 *       次のユーザーとして実行：自分
 *       アクセスできるユーザー：全員
 *     →「デプロイ」→ 許可を求められたら自分のアカウントで許可
 *  5. 出てきた「ウェブアプリのURL」（…/exec で終わる）をコピーして、
 *     アプリの「書き出し」タブ →「スプレッドシートに保存・引き継ぎ」に貼って「つなぐ」
 *
 * シートの中身
 *  - 区分ごとのシート（基礎をきずく・ノート・ワーク…）：縦が整理番号、横が提出物。成績ファイルに貼る用
 *  - _記録：アプリとやりとりする元データ（さわらないでね）
 *  - _設定：提出物の一覧・名簿と、引き継ぎコード
 * 生徒の名前は一切入りません（整理番号と点数だけ）。
 */
const SHEET_LOG = '_記録';
const SHEET_CFG = '_設定';

function doGet() {
  return out_({ ok: true, app: 'qr-check' });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'badjson' }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const props = PropertiesService.getScriptProperties();
    const key = props.getProperty('KEY');
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (b.action === 'init') {
      if (key && key !== b.key) return out_({ ok: false, error: 'claimed' });
      if (!key) props.setProperty('KEY', b.key);
      writeCfg_(ss, b.cfg, b.code);
      writeLog_(ss, b.records || []);
      rebuild_(ss);
      return out_({ ok: true });
    }
    if (!key || b.key !== key) return out_({ ok: false, error: 'badkey' });

    if (b.action === 'pull') {
      return out_({ ok: true, cfg: readCfg_(ss), records: readLog_(ss) });
    }
    if (b.action === 'ops') {
      let cfg = null;
      const m = new Map(readLog_(ss).map(r => [r[0] + '|' + r[1], r]));
      (b.ops || []).forEach(o => {
        if (o.op === 'cfg') cfg = o.cfg;
        else if (o.op === 'set') m.set(o.i + '|' + o.s, [o.i, String(o.s), o.g, o.p, o.t]);
        else if (o.op === 'del') m.delete(o.i + '|' + o.s);
      });
      if (cfg !== null) writeCfg_(ss, cfg);
      writeLog_(ss, Array.from(m.values()));
      rebuild_(ss);
      return out_({ ok: true });
    }
    return out_({ ok: false, error: 'unknown' });
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function readCfg_(ss) {
  const sh = ss.getSheetByName(SHEET_CFG);
  return sh ? String(sh.getRange('A2').getValue() || '') : '';
}

function writeCfg_(ss, cfg, code) {
  const sh = sheet_(ss, SHEET_CFG);
  sh.getRange('A1').setValue('提出物の一覧と名簿（アプリが使うデータ。さわらないでね）');
  sh.getRange('A2').setValue(cfg || '');
  if (code) {
    sh.getRange('A4').setValue('引き継ぎコード（機種変更したら、アプリの「引き継ぐ」にこれを貼る。人に見せないでね）');
    sh.getRange('A5').setValue(code);
  }
}

function readLog_(ss) {
  const sh = ss.getSheetByName(SHEET_LOG);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues()
    .filter(r => r[0] !== '')
    .map(r => [String(r[0]), String(r[1]), String(r[2]), Number(r[3]), Number(r[4])]);
}

function writeLog_(ss, rows) {
  const sh = sheet_(ss, SHEET_LOG);
  sh.clearContents();
  const data = [['提出物ID', '整理番号', '評価', '点数', '時刻']].concat(
    rows.map(r => [r[0], String(r[1]), r[2], r[3], r[4]]));
  sh.getRange(1, 2, data.length, 1).setNumberFormat('@');
  sh.getRange(1, 1, data.length, 5).setValues(data);
}

// 区分ごとに、成績ファイルと同じ形（縦：整理番号／横：提出物）の表を作り直す
function rebuild_(ss) {
  let cfg;
  try { cfg = JSON.parse(readCfg_(ss)); } catch (e) { return; }
  if (!cfg || !cfg.items) return;
  const rec = {};
  readLog_(ss).forEach(r => { (rec[r[0]] = rec[r[0]] || {})[r[1]] = r[3]; });
  const roster = cfg.roster || [];
  const groups = [];
  cfg.items.forEach(it => { const g = it.group || 'その他'; if (groups.indexOf(g) < 0) groups.push(g); });
  groups.forEach(g => {
    const its = cfg.items.filter(it => (it.group || 'その他') === g);
    const name = g.replace(/[\\\/\?\*\[\]:]/g, '').slice(0, 90) || 'シート';
    const sh = sheet_(ss, name);
    sh.clearContents();
    const data = [['整理番号'].concat(its.map(it => it.name))];
    roster.forEach(id => {
      data.push([id].concat(its.map(it => (rec[it.id] && rec[it.id][id] != null) ? rec[it.id][id] : 0)));
    });
    sh.getRange(1, 1, data.length, data[0].length).setValues(data);
    sh.setFrozenRows(1);
    sh.setFrozenColumns(1);
  });
}
