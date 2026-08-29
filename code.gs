/** =========================
 *  Googleフォーム回答のスコアリング＋結果配信
 *  - 送信 → GASでスコア算出＆タイプ判定（A/B/C）
 *  - タイプ別の内容をメール送信
 *  - 結果ページ（固定URL）からも閲覧可能（トークン or メールアドレス）
 *
 *  ※ 実案件で構築したものを、設問・文面・URL をサンプルに差し替えて公開しています。
 *     処理ロジックは実際に運用していたものと同じです。
 * ========================= */

function norm_(s) {
  // 全角スペース→半角、連続スペース圧縮、前後trim
  return String(s || '').replace(/　/g, ' ').replace(/\s+/g, ' ').trim();
}

function canonEmail_(s) {
  // 大文字小文字/空白を正規化。gmail系は「+以降を削除」「ドット無視」で同一視
  const raw = String(s || '').trim().toLowerCase();
  const m = raw.match(/^([^@]+)@(.+)$/);
  if (!m) return raw;
  let local = m[1], domain = m[2];
  if (domain === 'gmail.com' || domain === 'googlemail.com') {
    local = local.split('+')[0].replace(/\./g, '');
  }
  return local + '@' + domain;
}


const CONFIG = {
  // ▼ デプロイ後に差し替え（例: https://script.google.com/macros/s/XXXX/exec）
  WEB_APP_URL: 'https://script.google.com/macros/s/XXXXXXXXXXXXXXXXXXXXXXXX/exec',

  // ▼ 結果メールに載せる導線（申込ページ等）
  CTA_URL: 'https://example.com/contact',

  // ▼ スコア対象の設問タイトル（シート1行目の見出しと完全一致で）
  //    Yes=1, No=0 の質問だけを並べてください。
  QUESTIONS: [
    '毎回ほぼ同じ手順で行っている手作業がありますか？',
    'その作業に週1時間以上かかっていますか？',
    '作業の手順は、他の人に説明できる形で決まっていますか？',
    '扱っているデータは、スプレッドシートやフォームなどに入っていますか？',
    'これまでに自動化ツールを試したことがありますか？',
  ],

  // ▼ メール列の見出し候補（自動収集 or 質問いずれにも対応）
  EMAIL_HEADER_CANDIDATES: ['Email Address', 'メールアドレス', 'メール'],

  // ▼ 判定ルール（0–1=C / 2–3=B / 4–5=A）
  RULES: [
    { min: 4, max: 5, type: 'A' },
    { min: 2, max: 3, type: 'B' },
    { min: 0, max: 1, type: 'C' },
  ],

  // ▼ 結果メッセージ（HTML可）
  MESSAGES: {
    A: `
<h2>すぐに着手できる状態です</h2>
<p>手順が決まっていて、データも扱える形で残っている。この2つが揃っているので、自動化の効果がそのまま出ます。</p>
<p><strong>この状態で先に決めておくとよいこと</strong></p>
<ul>
  <li>どの作業から自動化するか（頻度 × 1回あたりの時間で選ぶ）</li>
  <li>失敗したときに手作業へ戻せる導線を残すか</li>
  <li>作った後、誰が直せる状態にしておくか</li>
</ul>
<p>作ること自体より、運用が続く形にすることのほうが難しくなります。</p>
    `,
    B: `
<h2>整理すれば効果が出ます</h2>
<p>自動化する余地は十分にあります。ただ、手順やデータの形が固まりきっていないため、先に整理したほうが結果的に早く進みます。</p>
<p><strong>先に手をつけるとよいところ</strong></p>
<ul>
  <li>手順を書き出して、例外がどこで起きるかを洗い出す</li>
  <li>データの置き場所を1つにまとめる</li>
  <li>まず1工程だけ自動化して、効果を測る</li>
</ul>
<p>全部を一度に変えようとすると、たいてい途中で止まります。</p>
    `,
    C: `
<h2>まず現状を測るところから</h2>
<p>いきなりツールを入れるより、どの作業にどれだけ時間がかかっているかを把握するほうが先です。ここを飛ばすと、効果の薄いところを自動化してしまいます。</p>
<p><strong>最初の一歩</strong></p>
<ul>
  <li>1週間、作業と所要時間を記録する</li>
  <li>「毎回同じ」と「毎回違う」を分ける</li>
  <li>同じもののうち、最も回数が多いものを1つ選ぶ</li>
</ul>
<p>測ってから決めるほうが、結局は近道になります。</p>
    `,
  },

  // ▼ メタ列
  META_HEADERS: ['Score', 'Type', 'Token', 'ResultURL'],
};

// ====== ユーティリティ ======

function yesNoToPoint(v) {
  if (v === undefined || v === null) return 0;
  const s = String(v).trim().toLowerCase();
  const yes = ['yes', 'y', 'true', 'はい', '○', '〇'];
  const no  = ['no', 'n', 'false', 'いいえ', '×'];
  if (yes.some(k => s.indexOf(k) !== -1)) return 1;
  if (no.some(k => s.indexOf(k) !== -1)) return 0;
  return 0; // 未定義は0点
}

function decideType_(score) {
  const r = CONFIG.RULES.find(r => score >= r.min && score <= r.max);
  return r ? r.type : 'C';
}

function getResponseSheet_() {
  const ss = SpreadsheetApp.getActive();
  const names = ['フォームの回答 1', 'Form Responses 1'];
  for (const n of names) {
    const s = ss.getSheetByName(n);
    if (s) return s;
  }
  // メタ列を持つシートを探索
  const targets = ['Score','Type','Token','ResultURL'];
  const found = ss.getSheets().find(sh => {
    const hdr = sh.getRange(1,1,1,Math.max(1, sh.getLastColumn())).getValues()[0];
    return targets.every(t => hdr.includes(t));
  });
  return found || ss.getSheets()[0];
}

function ensureMetaColumns_(sheet, headers) {
  const meta = CONFIG.META_HEADERS;
  const missing = meta.filter(h => !headers.includes(h));
  if (missing.length > 0) {
    sheet.insertColumnsAfter(sheet.getLastColumn(), missing.length);
    const startCol = sheet.getLastColumn() - missing.length + 1;
    sheet.getRange(1, startCol, 1, missing.length).setValues([missing]);
  }
}

function getMetaMap_(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  CONFIG.META_HEADERS.forEach(h => map[h] = headers.indexOf(h) + 1);
  return map;
}

function findEmailCol_(headers) {
  const cands = CONFIG.EMAIL_HEADER_CANDIDATES.map(s => norm_(s).toLowerCase());
  for (let i = 0; i < headers.length; i++) {
    const h = norm_((headers[i])).toLowerCase();
    if (cands.some(c => h.includes(c))) return i + 1; // 1-based
  }
  return -1;
}


// ====== メイン処理 ======

function onFormSubmit(e) {
  // ヘッダ比較を頑丈にする正規化ヘルパ（全角→半角、連続空白圧縮、trim）
  const norm_ = s => String(s || '').replace(/　/g, ' ').replace(/\s+/g, ' ').trim();

  const sheet = e && e.range ? e.range.getSheet() : getResponseSheet_();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

  // メタ列（Score/Type/Token/ResultURL）を保証
  ensureMetaColumns_(sheet, headers);

  // ---- メール列を特定（見出しの空白差異も許容） ----
  const emailHeaderCands = CONFIG.EMAIL_HEADER_CANDIDATES.map(s => norm_(s).toLowerCase());
  let emailCol = -1;
  for (let i = 0; i < headers.length; i++) {
    const h = norm_(headers[i]).toLowerCase();
    if (emailHeaderCands.some(c => h.includes(c))) { emailCol = i + 1; break; }
  }
  if (emailCol === -1) throw new Error('メールアドレス列が見つかりません。フォームの「メールアドレスを収集」をONにするか、メール質問を作成してください。');

  // ---- 設問ヘッダの妥当性チェック（空白差異も許容）----
  const headersNorm = headers.map(norm_);
  const qKeys = CONFIG.QUESTIONS.map(norm_);
  for (const h of qKeys) {
    if (!headersNorm.includes(h)) {
      throw new Error('設問ヘッダが見つかりません: ' + h + '（シート1行目と完全一致させてください）');
    }
  }

  // ---- 回答行の値取得 ----
  const row = e && e.range ? e.range.getRow() : sheet.getLastRow();
  const rowVals = sheet.getRange(row, 1, 1, lastCol).getValues()[0];

  // 見出し（正規化）→ 値 の辞書化
  const named = {};
  headers.forEach((h, i) => { named[norm_(h)] = rowVals[i]; });

  // ---- スコア算出（YES=1 / NO=0）----
  let score = 0;
  CONFIG.QUESTIONS.forEach(h => { score += yesNoToPoint(named[norm_(h)]); });

  // ---- タイプ判定 ----
  const type = decideType_(score);

  // ---- トークン & 結果URL ----
  const token = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  const base = (CONFIG.WEB_APP_URL || '').replace(/\/$/, '');
  const resultUrl = base ? base + '?t=' + encodeURIComponent(token) : '';

  // ---- メタ列へ書き込み ----
  const metaMap = getMetaMap_(sheet); // {Score, Type, Token, ResultURL} → 列番号
  sheet.getRange(row, metaMap.Score).setValue(score);
  sheet.getRange(row, metaMap.Type).setValue(type);
  sheet.getRange(row, metaMap.Token).setValue(token);
  sheet.getRange(row, metaMap.ResultURL).setValue(resultUrl);

  // 日本語「スコア」列が存在すればミラー書き込み（任意）
  const jaScoreCol = headers.indexOf('スコア') + 1;
  if (jaScoreCol > 0) sheet.getRange(row, jaScoreCol).setValue(score);

  // ---- メール送信 ----
  const email = rowVals[emailCol - 1];
  if (email) sendResultEmail_(email, score, type, resultUrl);
}


function sendResultEmail_(to, score, type, url) {
  const subject = '診断結果のお知らせ（' + type + 'タイプ）';
  const body = buildEmailHtml_(score, type, url);
  MailApp.sendEmail(to, subject, 'HTMLメール対応環境でご確認ください。', { htmlBody: body });
}

function buildEmailHtml_(score, type, url) {
  const msg = CONFIG.MESSAGES[type] || '';
  const cta = CONFIG.CTA_URL;
  const urlPart = url
    ? `<p style="margin-top:12px;">結果ページはこちら：<a href="${url}" target="_blank">${url}</a></p>`
    : '';
  return `
  <div style="font-family: system-ui, -apple-system, Segoe UI, Roboto; line-height:1.7;">
    <p>ご回答ありがとうございました。</p>
    <p><strong>総合スコア：${score}点 ／ タイプ：${type}</strong></p>
    <hr />
    ${msg}
    <p style="margin-top:16px;">
      <a href="${cta}" target="_blank" style="display:inline-block;padding:12px 16px;text-decoration:none;border:1px solid #222;border-radius:8px;">詳しいご案内を見る</a>
    </p>
    ${urlPart}
  </div>`;
}

// ===== Webアプリ（結果ページ） =====

function doGet(e) {
  const t = (e && e.parameter && e.parameter.t) ? e.parameter.t : null;
  const emailRaw = (e && e.parameter && e.parameter.email) ? e.parameter.email : null;

  let record = null;
  let debug = { email: emailRaw || '', candidates: [], found: false };

  if (t) {
    record = findByToken_(t);
  } else if (emailRaw) {
    // 候補列の可視化用に、内部で使う列インデックスを取得
    const sheet = getResponseSheet_();
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1,1,1,lastCol).getValues()[0];

    const headerStr = (s)=> String(s||'').toLowerCase();
    const isEmailHeader = (h) => {
      const x = headerStr(h);
      return x.includes('mail') || x.includes('メール') || x.includes('e-mail') || x.includes('email');
    };
    const candidateCols = [];
    for (let i=0;i<headers.length;i++){
      if (isEmailHeader(headers[i])) candidateCols.push(i+1);
    }
    // @頻出列も追加
    const sampleVals = (lastRow>1) ? sheet.getRange(2,1,Math.min(30, lastRow-1), lastCol).getValues() : [];
    for (let c=1;c<=lastCol;c++){
      if (!candidateCols.includes(c)) {
        let atCount = 0;
        for (let r=0;r<sampleVals.length;r++){
          if (String(sampleVals[r][c-1]||'').indexOf('@') !== -1) { atCount++; }
        }
        if (atCount >= 3) candidateCols.push(c);
      }
    }

    debug.candidates = candidateCols.map(i => headers[i-1]);

    // 実検索
    record = findLatestByEmail_(emailRaw);
    debug.found = !!record;
  }

  const tpl = HtmlService.createTemplateFromFile('Index');
  tpl.DATA = record ? {
    hasData: true,
    score: record.score,
    type: record.type,
    html: CONFIG.MESSAGES[record.type] || '',
    cta: CONFIG.CTA_URL
  } : {
    hasData: false,
    cta: CONFIG.CTA_URL,
    debug: debug
  };
  return tpl.evaluate().setTitle('診断結果ページ');
}


function findByToken_(token) {
  const sheet = getResponseSheet_();
  const map = getMetaMap_(sheet);
  if (!map.Token) return null;
  const vals = sheet.getRange(2, 1, Math.max(0, sheet.getLastRow() - 1), sheet.getLastColumn()).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][map.Token - 1]) === token) {
      return { score: vals[i][map.Score - 1], type: vals[i][map.Type - 1] };
    }
  }
  return null;
}

function findLatestByEmail_(email) {
  const target = canonEmail_(email);
  const sheet = getResponseSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;

  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1,1,1,lastCol).getValues()[0];

  // 1) ヘッダ名からメールっぽい列を候補抽出（日本語/英語/表記ゆれ）
  const headerStr = (s)=> String(s||'').toLowerCase();
  const isEmailHeader = (h) => {
    const x = headerStr(h);
    return x.includes('mail') || x.includes('メール') || x.includes('e-mail') || x.includes('email');
  };

  const candidateCols = [];
  for (let i=0;i<headers.length;i++){
    if (isEmailHeader(headers[i])) candidateCols.push(i+1); // 1-based
  }

  // 2) データも見て補強：どの列か分からなくても、値に「@」が頻出する列を追加
  const sampleVals = sheet.getRange(2,1,Math.min(30, lastRow-1), lastCol).getValues(); // 先頭〜30行をサンプル
  for (let c=1;c<=lastCol;c++){
    if (!candidateCols.includes(c)) {
      let atCount = 0;
      for (let r=0;r<sampleVals.length;r++){
        if (String(sampleVals[r][c-1]||'').indexOf('@') !== -1) { atCount++; }
      }
      if (atCount >= 3) candidateCols.push(c);
    }
  }
  if (candidateCols.length === 0) return null;

  // 3) 下から上へスキャンして、正規化後に一致した最新行を返す
  const vals = sheet.getRange(2,1,lastRow-1,lastCol).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    for (const c of candidateCols) {
      const cell = canonEmail_(vals[i][c-1]);
      if (cell && cell === target) {
        const metaMap = getMetaMap_(sheet);
        return {
          score: vals[i][metaMap.Score - 1],
          type : vals[i][metaMap.Type  - 1],
        };
      }
    }
  }
  return null;
}


// ===== デバッグ補助 =====

function logHeaders() {
  const sh = getResponseSheet_();
  const headers = sh.getRange(1,1,1,Math.max(1, sh.getLastColumn())).getValues()[0];
  Logger.log(headers);
}

// 既存回答の全行を再計算してメタ列を書き込む（手動復旧用）
function recalcAll() {
  const norm_ = s => String(s || '').replace(/　/g, ' ').replace(/\s+/g, ' ').trim();
  const sheet = getResponseSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1,1,1,lastCol).getValues()[0];
  ensureMetaColumns_(sheet, headers);
  const headersNorm = headers.map(norm_);
  const metaMap = getMetaMap_(sheet);

  const vals = sheet.getRange(2,1,lastRow-1,lastCol).getValues();
  for (let i = 0; i < vals.length; i++) {
    const rowVals = vals[i];
    const named = {};
    headers.forEach((h, j) => { named[norm_(h)] = rowVals[j]; });

    let score = 0;
    CONFIG.QUESTIONS.forEach(h => score += yesNoToPoint(named[norm_(h)]));
    const type = decideType_(score);

    let token = rowVals[metaMap.Token - 1];
    if (!token) token = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    const base = (CONFIG.WEB_APP_URL || '').replace(/\/$/, '');
    const resultUrl = base ? base + '?t=' + encodeURIComponent(token) : '';

    sheet.getRange(i+2, metaMap.Score).setValue(score);
    sheet.getRange(i+2, metaMap.Type).setValue(type);
    sheet.getRange(i+2, metaMap.Token).setValue(token);
    sheet.getRange(i+2, metaMap.ResultURL).setValue(resultUrl);

    // 日本語「スコア」にも反映（あれば）
    const jaScoreCol = headers.indexOf('スコア') + 1;
    if (jaScoreCol > 0) sheet.getRange(i+2, jaScoreCol).setValue(score);
  }
}

function diag() {
  const sh = getResponseSheet_();
  const headers = sh.getRange(1,1,1,Math.max(1, sh.getLastColumn())).getValues()[0];
  console.log('Headers:', JSON.stringify(headers));

  // Webテンプレ存在確認
  try { HtmlService.createTemplateFromFile('Index'); console.log('Index: OK'); }
  catch(e){ console.log('Index: MISSING'); }

  // トリガー確認
  const ts = ScriptApp.getProjectTriggers()
    .map(t => ({fn:t.getHandlerFunction(), type:String(t.getEventType()), src:String(t.getTriggerSource())}));
  console.log('Triggers:', JSON.stringify(ts));

  console.log('WEB_APP_URL:', CONFIG.WEB_APP_URL);
}
