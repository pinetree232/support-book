/**
 * サポートブック 集約用 Google Apps Script
 * ─────────────────────────────────────
 * 株式会社 Lean on Me
 *
 * 【使い方】
 * 1. Google スプレッドシートを新規作成（例：「サポートブック集約」）
 * 2. メニュー「拡張機能」→「Apps Script」を開く
 * 3. このファイルの中身をすべてコピーして貼り付け
 * 4. 上部の「デプロイ」→「新しいデプロイ」→種類「ウェブアプリ」を選択
 *    - 実行ユーザー：自分
 *    - アクセスできるユーザー：全員
 * 5. デプロイ後に表示される「ウェブアプリ URL」をコピー
 * 6. サポートブックアプリの「設定」画面で、その URL を「Webhook URL」に貼り付け
 *
 * 【シート構造】
 * - 「提出一覧」シート：1行 = 1サポートブック（要約）
 * - 「全データ_JSON」シート：1行 = 1サポートブック（JSON形式の生データ）
 */

const SHEET_SUMMARY = '提出一覧';
const SHEET_JSON    = '全データ_JSON';

/** ウェブアプリからの POST 受信 */
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    appendSummary_(ss, payload);
    appendJson_(ss, payload);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/** 動作確認用（ブラウザで URL を直接開くと文字列が返る） */
function doGet() {
  return ContentService.createTextOutput('Lean on Me サポートブック集約 API です。POST を受け付けます。');
}

/* ─────────────────────────────────────
   要約シートに追記
   ───────────────────────────────────── */
function appendSummary_(ss, payload) {
  let sh = ss.getSheetByName(SHEET_SUMMARY);
  if (!sh) {
    sh = ss.insertSheet(SHEET_SUMMARY);
    sh.appendRow([
      '受信日時',
      'お名前',
      '生年月日',
      '年齢',
      '記入者',
      '主たる障がい・疾病',
      '療育手帳',
      '身体障害者手帳',
      '精神障害者保健福祉手帳',
      'てんかん',
      '住居',
      '電話番号',
      '入力進捗(%)'
    ]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 13).setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
  }
  const d = payload.data || {};
  const submittedAt = payload.submittedAt ? new Date(payload.submittedAt) : new Date();

  let age = '';
  if (d.birthDate) {
    const b = new Date(d.birthDate);
    const today = new Date();
    age = today.getFullYear() - b.getFullYear();
    const m = today.getMonth() - b.getMonth();
    if (m < 0 || (m === 0 && today.getDate() < b.getDate())) age--;
  }

  sh.appendRow([
    submittedAt,
    d.fullName || '',
    d.birthDate || '',
    age,
    payload.ownerName || '',
    formatValue_(d.mainDisability),
    d.ryoiku || '',
    d.shintai === 'あり' ? (d.shintaiDetail || 'あり') : (d.shintai || ''),
    d.seishin || '',
    d.epilepsy || '',
    d.residenceName || '',
    d.tel || '',
    estimateProgress_(d)
  ]);
}

/** 配列は「、」区切り、その他はそのまま文字列に */
function formatValue_(v) {
  if (v === null || v === undefined) return '';
  if (Array.isArray(v)) return v.join('、');
  return String(v);
}

/* ─────────────────────────────────────
   JSON シートに追記（全データの生記録）
   ───────────────────────────────────── */
function appendJson_(ss, payload) {
  let sh = ss.getSheetByName(SHEET_JSON);
  if (!sh) {
    sh = ss.insertSheet(SHEET_JSON);
    sh.appendRow(['受信日時', 'お名前', '記入者', 'JSON']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
  }
  const d = payload.data || {};
  const submittedAt = payload.submittedAt ? new Date(payload.submittedAt) : new Date();
  sh.appendRow([
    submittedAt,
    d.fullName || '',
    payload.ownerName || '',
    JSON.stringify(payload, null, 2)
  ]);
}

/* ─────────────────────────────────────
   進捗の簡易推計（おおよその入力済み割合）
   ───────────────────────────────────── */
function estimateProgress_(d) {
  const keys = Object.keys(d);
  let filled = 0;
  keys.forEach(k => {
    const v = d[k];
    if (v === null || v === undefined || v === '') return;
    if (Array.isArray(v) && v.length === 0) return;
    if (typeof v === 'object' && !Array.isArray(v) && Object.keys(v).length === 0) return;
    filled++;
  });
  // スキーマ上の項目数（おおよそ150項目）に対する割合
  const total = 150;
  return Math.min(100, Math.round((filled / total) * 100));
}
