/**
 * LINE 問い合わせ記録・集計（Google Apps Script）
 *
 * 新しいスプレッドシートに貼り付けて使う（既存の「便利屋Formzu」には書き込まない）。
 * Cloudflare Worker から匿名化済みの行を受け取り、次の3シートを作る。
 *   LINE_events    : Webhook イベントの生ログ（匿名化済み）
 *   LINE_inquiries : 問い合わせ単位（同じ人の連続メッセージを1件にまとめたもの）
 *   LINE_monthly   : 店舗×月の集計
 *
 * スクリプトプロパティ:
 *   SHARED_TOKEN : Worker の GAS_TOKEN と同じ値
 *   GAP_DAYS     : 何日空いたら別の問い合わせとみなすか（未設定なら 7）
 *   START_DATE   : 記録開始日 yyyy-MM-dd（新規/リピーター判定の注記に使う）
 */

const EVENT_HEADERS = [
  'received_at', 'store_id', 'event_type', 'message_type', 'user_hash', 'source_type',
  'text_masked', 'text_length', 'postback_data', 'webhook_event_id', 'is_redelivery',
];

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  const props = PropertiesService.getScriptProperties();
  if (!body.token || body.token !== props.getProperty('SHARED_TOKEN')) {
    return json_({ ok: false });
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_('LINE_events', EVENT_HEADERS);
    // 再送（isRedelivery）による二重記録を防ぐ：直近 2000 行の webhook_event_id と照合
    const idCol = EVENT_HEADERS.indexOf('webhook_event_id') + 1;
    const last = sh.getLastRow();
    const from = Math.max(2, last - 1999);
    const seen = new Set(last >= 2
      ? sh.getRange(from, idCol, last - from + 1, 1).getValues().map((r) => r[0])
      : []);
    const rows = (body.rows || [])
      .filter((r) => !r.webhook_event_id || !seen.has(r.webhook_event_id))
      .map((r) => EVENT_HEADERS.map((h) => (r[h] === undefined ? '' : r[h])));
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, EVENT_HEADERS.length).setValues(rows);
    return json_({ ok: true, added: rows.length });
  } finally {
    lock.releaseLock();
  }
}

/**
 * 問い合わせ単位・月次集計を作り直す。時間主導型トリガーで毎日1回実行する想定。
 *
 * 定義:
 *   受信メッセージ数 : 1:1 トークで顧客が送ったメッセージ数（スタンプ含む）
 *   問い合わせ       : 同じ人のメッセージで、前回から GAP_DAYS 日以上空いたら新しい1件。
 *                      スタンプだけのやり取りは問い合わせに数えない
 *   問い合わせ人数   : その月に問い合わせが1件以上あった人数（ユニーク）
 *   新規 / リピーター: 記録開始以降で初めての問い合わせ月なら新規、それ以前にもあればリピーター。
 *                      記録開始前の履歴は分からないため、開始直後の月は新規が多めに出る
 */
function rebuildAggregates() {
  const props = PropertiesService.getScriptProperties();
  const gapMs = Number(props.getProperty('GAP_DAYS') || 7) * 86400000;
  const startDate = props.getProperty('START_DATE') || '';

  const events = sheet_('LINE_events', EVENT_HEADERS).getDataRange().getValues().slice(1)
    .map((r) => Object.fromEntries(EVENT_HEADERS.map((h, i) => [h, r[i]])))
    .filter((r) => r.event_type === 'message' && r.source_type === 'user' && r.user_hash);

  const byUser = {};
  events.forEach((r) => {
    const t = toMs_(r.received_at);
    const key = r.store_id + '|' + r.user_hash;
    (byUser[key] = byUser[key] || []).push({ ...r, t });
  });

  const inquiries = [];
  Object.values(byUser).forEach((list) => {
    list.sort((a, b) => a.t - b.t);
    let cur = null;
    list.forEach((m) => {
      if (!cur || m.t - cur.lastT >= gapMs) {
        cur = { store: m.store_id, user: m.user_hash, startT: m.t, lastT: m.t, msgs: 0, substantive: false, texts: [] };
        inquiries.push(cur);
      }
      cur.lastT = m.t;
      cur.msgs++;
      if (m.message_type !== 'sticker') cur.substantive = true;
      if (m.text_masked) cur.texts.push(m.text_masked);
    });
  });
  const valid = inquiries.filter((q) => q.substantive).sort((a, b) => a.startT - b.startT);

  // 問い合わせ単位シート（category は AI 分類・手入力用に空けておき、既存の値は引き継ぐ）
  const inqHeaders = ['inquiry_key', 'store_id', 'month', 'started_at', 'user_hash', 'customer_type',
    'message_count', 'text_masked', 'category', 'contracted', 'sales'];
  const inqSh = sheet_('LINE_inquiries', inqHeaders);
  const keep = {};
  inqSh.getDataRange().getValues().slice(1).forEach((r) => { keep[r[0]] = [r[8], r[9], r[10]]; });

  const firstMonth = {};
  const tz = 'Asia/Tokyo';
  const inqRows = valid.map((q) => {
    const month = Utilities.formatDate(new Date(q.startT), tz, 'yyyy-MM');
    const uk = q.store + '|' + q.user;
    if (!firstMonth[uk]) firstMonth[uk] = month;
    const type = firstMonth[uk] === month ? '新規' : 'リピーター';
    const key = uk + '|' + q.startT;
    const kept = keep[key] || ['', '', ''];
    return [key, q.store, month, Utilities.formatDate(new Date(q.startT), tz, 'yyyy-MM-dd HH:mm'),
      q.user, type, q.msgs, q.texts.join(' / ').slice(0, 1000), kept[0], kept[1], kept[2]];
  });
  writeAll_(inqSh, inqHeaders, inqRows);

  // 店舗×月集計
  const agg = {};
  events.forEach((r) => {
    const month = Utilities.formatDate(new Date(toMs_(r.received_at)), 'Asia/Tokyo', 'yyyy-MM');
    const k = r.store_id + '|' + month;
    agg[k] = agg[k] || { msgs: 0, inq: 0, users: new Set(), newU: new Set(), repU: new Set() };
    agg[k].msgs++;
  });
  inqRows.forEach((r) => {
    const k = r[1] + '|' + r[2];
    agg[k] = agg[k] || { msgs: 0, inq: 0, users: new Set(), newU: new Set(), repU: new Set() };
    agg[k].inq++;
    agg[k].users.add(r[4]);
    (r[5] === '新規' ? agg[k].newU : agg[k].repU).add(r[4]);
  });
  const monHeaders = ['store_id', 'month', '受信メッセージ数', '問い合わせ件数', '問い合わせ人数',
    '新規人数', 'リピーター人数', '注記'];
  const monRows = Object.keys(agg).sort().map((k) => {
    const [store, month] = k.split('|');
    const a = agg[k];
    const note = startDate && month === startDate.slice(0, 7)
      ? '記録開始月（月の途中から計測・新規が多めに出る）' : '';
    return [store, month, a.msgs, a.inq, a.users.size, a.newU.size, a.repU.size, note];
  });
  writeAll_(sheet_('LINE_monthly', monHeaders), monHeaders, monRows);
}

// シートが日時文字列を自動で日付型に変えた場合にも対応する
function toMs_(v) {
  if (v instanceof Date) return v.getTime();
  return new Date(String(v).replace(' ', 'T') + '+09:00').getTime();
}

function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function writeAll_(sh, headers, rows) {
  sh.clearContents();
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (rows.length) sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
