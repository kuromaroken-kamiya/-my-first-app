/**
 * LINE Webhook 受信用 Cloudflare Worker（複数店舗対応）
 *
 * 役割:
 *   1. 店舗ごとの URL（/webhook/<店舗ID>）で LINE の Webhook を受ける
 *   2. x-line-signature を店舗ごとのチャネルシークレットで検証する
 *   3. userId をハッシュ化し、本文の電話番号・メール・郵便番号・番地を伏せる
 *   4. 匿名化した行だけを GAS（スプレッドシート）へ転送する
 *
 * 返信は一切しない（既存のチャット運用・自動応答に影響を与えないため）。
 *
 * 必要な設定（wrangler secret / vars）:
 *   STORES       : {"shonan":"SECRET_SHONAN"}  店舗ID → チャネルシークレットを入れた変数名
 *   SECRET_SHONAN: 湘南くらしの本舗の Messaging API チャネルシークレット（secret）
 *   HASH_SALT    : userId ハッシュ化用のランダム文字列（secret）
 *   GAS_URL      : GAS Web アプリの URL（secret）
 *   GAS_TOKEN    : GAS 側と共有する合言葉（secret）
 */

export default {
  async fetch(request, env, ctx) {
    const url = new URL(request.url);
    const m = url.pathname.match(/^\/webhook\/([a-z0-9_-]+)$/);
    if (request.method !== 'POST' || !m) return new Response('not found', { status: 404 });

    const storeId = m[1];
    const stores = JSON.parse(env.STORES || '{}');
    const secret = stores[storeId] && env[stores[storeId]];
    if (!secret) return new Response('not found', { status: 404 });

    // 署名検証は「加工前の生ボディ」で行う
    const body = await request.text();
    const signature = request.headers.get('x-line-signature') || '';
    if (!(await verifySignature(body, signature, secret))) {
      return new Response('invalid signature', { status: 401 });
    }

    const payload = JSON.parse(body);
    const rows = [];
    for (const ev of payload.events || []) {
      rows.push(await toRow(ev, storeId, env.HASH_SALT || ''));
    }

    // LINE へはすぐ 200 を返し、転送はバックグラウンドで行う
    if (rows.length) ctx.waitUntil(forwardToGas(env, rows));
    return new Response('ok');
  },
};

async function verifySignature(body, signature, secret) {
  const enc = new TextEncoder();
  const key = await crypto.subtle.importKey(
    'raw', enc.encode(secret), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign'],
  );
  const mac = await crypto.subtle.sign('HMAC', key, enc.encode(body));
  const expected = btoa(String.fromCharCode(...new Uint8Array(mac)));
  if (expected.length !== signature.length) return false;
  let diff = 0;
  for (let i = 0; i < expected.length; i++) diff |= expected.charCodeAt(i) ^ signature.charCodeAt(i);
  return diff === 0;
}

async function toRow(ev, storeId, salt) {
  const userId = (ev.source && ev.source.userId) || '';
  const msg = ev.message || {};
  const text = msg.type === 'text' ? maskPii(msg.text || '') : '';
  return {
    received_at: toJst(ev.timestamp),
    store_id: storeId,
    event_type: ev.type || '',                       // message / follow / unfollow / postback など
    message_type: msg.type || '',                    // text / image / sticker など
    user_hash: userId ? await hashUser(salt, storeId, userId) : '',
    source_type: (ev.source && ev.source.type) || '', // user / group / room
    text_masked: text,
    text_length: msg.type === 'text' ? (msg.text || '').length : '',
    postback_data: (ev.postback && ev.postback.data) || '',
    webhook_event_id: ev.webhookEventId || '',
    is_redelivery: !!(ev.deliveryContext && ev.deliveryContext.isRedelivery),
  };
}

async function hashUser(salt, storeId, userId) {
  const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(`${salt}:${storeId}:${userId}`));
  return [...new Uint8Array(buf)].slice(0, 8).map((b) => b.toString(16).padStart(2, '0')).join('');
}

/** 正規表現による簡易マスキング。氏名や自由記述の住所は完全には伏せられない点に注意。 */
function maskPii(raw) {
  let s = raw.normalize('NFKC');
  s = s.replace(/[\w.+-]+@[\w-]+(\.[\w-]+)+/g, '[メール]');
  s = s.replace(/(\+81|0)\d{1,4}[-\s]?\d{1,4}[-\s]?\d{3,4}/g, '[電話番号]');
  s = s.replace(/〒?\s?\d{3}-?\d{4}(?![\d-])/g, '[郵便番号]');
  s = s.replace(/\d+丁目\d*(番地?\d*号?)?|\d+-\d+(-\d+)?/g, '[番地]');
  return s;
}

function toJst(ms) {
  const d = new Date((ms || Date.now()) + 9 * 3600 * 1000);
  return d.toISOString().replace('T', ' ').slice(0, 19);
}

async function forwardToGas(env, rows) {
  await fetch(env.GAS_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ token: env.GAS_TOKEN, rows }),
  });
}
