/**
 * me-uru 予約フォーム受付（Google Apps Script）
 * - スプレッドシートに予約を1行追加（A:申込日時 / B:お名前 / C:メールアドレス / D:希望商品 / E:配送先住所）
 * - 予約した人のメールアドレスへ確認メールを送信
 *
 * 使い方：スプレッドシートの「拡張機能 → Apps Script」にこのコードを貼り付け、
 * 「デプロイ → 新しいデプロイ → ウェブアプリ（実行：自分／アクセス：全員）」で公開します。
 */

// ===== 設定 =====
const SHEET_NAME   = '予約一覧';                 // 無ければ自動作成されます
const SENDER_NAME  = 'me-uru（ミウル）';
const REPLY_TO     = 'info@gallery-dot.jp';      // 返信先
const ADMIN_EMAIL  = '';                         // 予約のたびに控えを受け取りたい場合だけ入力（例：'you@example.com'）
const HEADERS      = ['申込日時', 'お名前', 'メールアドレス', '希望商品', '配送先住所'];
const ALLOWED_PRODUCTS = [                       // フォームの選択肢と同じ文言にしてください
  '14日分（28粒）｜初回限定 2,000円（税込）・送料無料',
  '30日分（60粒）｜初回限定 4,000円（税込）・送料無料'
];

// ===== 受付 =====
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // 迷惑投稿対策（ハニーポット：人は入力しない欄）
    if (d.website) return json_({ ok: true });

    const name    = clean_(d.name, 50);
    const email   = clean_(d.email, 254);
    const product = clean_(d.product, 100);
    const address = clean_(d.address, 300);

    if (!name || !address || address.length < 8) return json_({ ok: false, error: 'invalid' });
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return json_({ ok: false, error: 'invalid_email' });
    if (ALLOWED_PRODUCTS.indexOf(product) === -1) return json_({ ok: false, error: 'invalid_product' });

    const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');

    // 1) スプレッドシートへ記録
    const sheet = getSheet_();
    sheet.appendRow([now, safe_(name), safe_(email), safe_(product), safe_(address)]);

    // 2) 予約した人へ確認メール
    MailApp.sendEmail({
      to: email,
      subject: '【me-uru】ご予約ありがとうございます（確認メール）',
      body: buildBody_(now, name, email, product, address),
      name: SENDER_NAME,
      replyTo: REPLY_TO,
      bcc: ADMIN_EMAIL || undefined
    });

    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'server' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

// ブラウザで開いたときの動作確認用
function doGet() {
  return ContentService.createTextOutput('me-uru reserve endpoint: OK');
}

// ===== 内部関数 =====
function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  const head = sh.getRange(1, 1, 1, HEADERS.length);
  if (head.getValues()[0].join('') === '') {          // 1行目が空なら見出しを入れる
    head.setValues([HEADERS]).setFontWeight('bold').setBackground('#E4EC9E');
    sh.setFrozenRows(1);
  }
  return sh;
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max);
}

// 「=」「+」「-」「@」で始まる入力が数式として実行されるのを防ぐ
function safe_(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function buildBody_(now, name, email, product, address) {
  return [
    name + ' 様',
    '',
    'このたびは me-uru（ミウル）にご予約いただき、ありがとうございます。',
    '以下の内容でご予約を受け付けました。',
    '',
    '━━━━━━━━━━━━━━━━━━',
    '■ 申込日時　　' + now,
    '■ お名前　　　' + name,
    '■ メールアドレス　' + email,
    '■ 希望商品　　' + product,
    '■ 配送先住所',
    address,
    '━━━━━━━━━━━━━━━━━━',
    '',
    '【ご案内】',
    '・定期購入ではありません',
    '・配送は通常配送のみです',
    '・お支払いはクレジットカード払いのみです',
    '',
    '※ご入力内容に誤りがある場合や、このメールにお心当たりがない場合は、',
    '　下記までご連絡ください。',
    '',
    '──────────────────',
    '株式会社 Lino Botanics（リノ・ボタニクス）',
    '〒104-0001 東京都中央区銀座3-1-1',
    'MAIL：info@gallery-dot.jp　TEL：03-0000-0000',
    '──────────────────'
  ].join('\n');
}
