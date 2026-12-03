/**
 * 宇宙職業診断 受信処理（Google Apps Script）
 * 役割：診断ページからの送信を受け取り、スプレッドシートへ記録し、
 *       結果のPDFを作ってお礼メールで送る。保存期間（診断のみ1年／キャリア情報・第三者提供を希望した方は
 *       最終利用日または継続意思確認日から3年）を過ぎた個人情報は毎日自動削除する。
 *
 * 初回だけ setup() を実行し、その後「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *   実行ユーザー：自分　／　アクセスできるユーザー：全員　で公開する。
 */

const CONFIG = {
  SHEET_ID: '',                         // 回答記録用スプレッドシートのID（URLの /d/ と /edit の間）
  SENDER_NAME: '宇宙職業診断',
  REPLY_TO: 'kenshiro.s00@easy-a.jp',   // 相談の返信先（送信元と同じアドレス）
  PRIVACY_URL: 'https://space.kenshirosatoh.jp/privacy.html',                       // 公開したプライバシーポリシーのURL
  RETENTION_DAYS: 365,                   // 診断のみの方の保存期間（取得日から）
  RETENTION_DAYS_OPTIN: 1095,            // キャリア情報・第三者提供を希望した方の保存期間（最終利用日／継続意思確認日から）
  DAILY_LIMIT: 1000,                     // 1日の送信上限（Workspaceの上限 約1,500通より低く）
  PER_EMAIL_MINUTES: 10,                 // 同じアドレスからの連続送信を受け付けない時間
  LINKEDIN_URL: 'https://www.linkedin.com/in/ken4ro3'   // 運営者のLinkedIn
};

const PROFILE = [
  '運営：宇宙職業診断／佐藤剣士郎（HRX Engineer）',
  '宇宙スタートアップで人事を担当し、採用と人事の仕組みづくりに取り組んでいます。',
  '人事×AI実装の実践者「HRX Engineer」として、ニュースレター「HRX：人事×AI実装記」を発信中です（LinkedIn／note／Medium／X @ken4ro3）。',
  '本診断は、宇宙業界に挑戦する仲間を増やすために運営しています。宇宙業界はまだ黎明期にあり、企業同士が協力し合いながら産業をつくっています。ここで生まれたひとつのつながりが、あなたのこれからのキャリアにつながれば幸いです。'
];

const SHEET_PII = '個人情報';
const SHEET_STATS = '統計';
const SHEET_PROVIDE = '第三者提供記録';
// 列の順番を変えないこと（cleanup が列番号で読む）。撤回日・最終利用日・継続意思確認日は運営者が手入力する。
const HEAD_PII = ['受付日時', '受付ID', '氏名', 'メール', 'モード', '職歴・活動', '経歴要約・自己PR', '最上位職種',
  '年齢区分', '保護者同意', '必須同意', 'キャリア情報の受信希望', '第三者提供への同意', '同意文面の版', 'プライバシーポリシーの版',
  'キャリア情報 撤回日', '第三者提供 撤回日', '最終利用日', '継続意思確認日'];
const COL = { ts: 0, info: 11, third: 12, infoOff: 15, thirdOff: 16, lastUse: 17, confirm: 18 };
const HEAD_PROVIDE = ['提供日', '受付ID', '氏名', '提供先', '提供先の住所・代表者', '提供した情報の項目', '本人同意の日時', '同意文面の版', '備考'];
const HEAD_STATS = ['受付日時', '受付ID', 'モード', '業界・職種・期間', '学年・専攻', '設問回答', '志向', '希望勤務地', '希望規模', '最上位職種', '適応度', '上位10職種', '表示した上位10社'];

/* ===== 初期設定（初回に1回だけ実行） ===== */
function setup() {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  [[SHEET_PII, HEAD_PII], [SHEET_STATS, HEAD_STATS], [SHEET_PROVIDE, HEAD_PROVIDE]].forEach(([name, head]) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(head);
    sh.setFrozenRows(1);
  });
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'cleanup').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('cleanup').timeBased().everyDays(1).atHour(3).create();
}

/* ===== 受信 ===== */
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) return out_('ok');                                   // ボット対策（隠し項目に入力があれば破棄）
    const email = String(d.email || '').trim();
    const name = String(d.name || '').trim().slice(0, 60);
    if (!d.consent || !name || !d.result) return out_('invalid');
    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return out_('invalid');   // メールアドレスは任意
    if (d.minor && !d.guardian) return out_('invalid');
    if (d.minor) d.optThird = false;                                    // 18歳未満は第三者提供の対象外

    const cache = CacheService.getScriptCache();
    const ck = email ? 'em_' + Utilities.base64EncodeWebSafe(email.toLowerCase()) : '';
    if (ck && cache.get(ck)) return out_('too_soon');
    const props = PropertiesService.getScriptProperties();
    const dk = 'cnt_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
    const n = Number(props.getProperty(dk) || 0);
    if (n >= CONFIG.DAILY_LIMIT) return out_('daily_limit');

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    const id = Utilities.getUuid().slice(0, 8);
    const now = new Date();
    try { record_(d, id, now, name, email); props.setProperty(dk, String(n + 1)); }
    finally { lock.releaseLock(); }
    if (!email) return out_('ok');                                      // メールアドレスがなければ記録のみ
    cache.put(ck, '1', CONFIG.PER_EMAIL_MINUTES * 60);

    const pdf = Utilities.newBlob(pdfHtml_(d, name, now), MimeType.HTML, 'result.html')
      .getAs(MimeType.PDF).setName('宇宙職業診断_結果_' + Utilities.formatDate(now, 'Asia/Tokyo', 'yyyyMMdd') + '.pdf');
    const mail = mailBody_(d, name);
    GmailApp.sendEmail(email, '【宇宙職業診断】診断結果をお送りします', mail.text, {
      htmlBody: mail.html, attachments: [pdf], name: CONFIG.SENDER_NAME, replyTo: CONFIG.REPLY_TO
    });
    return out_('ok');
  } catch (err) {
    console.error(err);
    return out_('error');
  }
}

function out_(s) { return ContentService.createTextOutput(JSON.stringify({ status: s })).setMimeType(ContentService.MimeType.JSON); }

/* ===== 記録（個人情報と統計を別シートに） ===== */
function record_(d, id, now, name, email) {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  const r = d.result, stu = d.mode === 'stu';
  const careersPII = (d.careers || []).map(c => [c.co, c.ind || c.type, c.job, c.dur].filter(Boolean).join('／')).join('\n');
  const careersStat = (d.careers || []).map(c => [c.ind || c.type, c.job, c.dur, c.space ? '宇宙関連' : ''].filter(Boolean).join('／')).join('\n');
  ss.getSheetByName(SHEET_PII).appendRow([now, id, name, email, stu ? '学生' : '社会人', careersPII, (d.careerText || '') + (d.student && d.student.theme ? '\n研究：' + d.student.theme : ''), r.top.name,
    d.minor === undefined ? '未確認' : (d.minor ? '18歳未満' : '18歳以上'), d.minor ? (d.guardian ? 'あり' : 'なし') : '', d.consent ? '同意' : '',
    d.optInfo ? '希望' : '', d.optThird ? '同意' : '', d.consentVer || '', d.ppVer || '', '', '', '', '']);
  ss.getSheetByName(SHEET_STATS).appendRow([now, id, stu ? '学生' : '社会人', careersStat,
    d.student ? d.student.grade + '／' + d.student.major : '', (d.answers || []).join(','), (d.interests || []).join(','),
    d.loc || 'こだわらない', d.size || 'こだわらない', r.top.name, r.top.pct,
    r.roles.map(x => x.name + ' ' + x.pct).join('\n'), r.companies.map(c => c.name).join('\n')]);
}

/* ===== 保存期間を過ぎた個人情報の削除（毎日実行） =====
 * キャリア情報の受信希望または第三者提供への同意が有効（撤回日が空欄）な方：
 *   受付日時・最終利用日・継続意思確認日のうち最も新しい日から3年
 * それ以外の方（診断のみ、または両方を撤回）：取得日から1年
 * 「第三者提供記録」シートは法令上の保存義務があるため自動削除しない。 */
function cleanup() {
  const sh = SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName(SHEET_PII);
  const last = sh.getLastRow();
  if (last < 2) return;
  const rows = sh.getRange(2, 1, last - 1, HEAD_PII.length).getValues();
  const now = Date.now(), t = v => (v ? new Date(v).getTime() || 0 : 0);
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i], got = t(r[COL.ts]);
    if (!got) continue;
    const optin = (r[COL.info] && !r[COL.infoOff]) || (r[COL.third] && !r[COL.thirdOff]);
    const expire = optin
      ? Math.max(got, t(r[COL.lastUse]), t(r[COL.confirm])) + CONFIG.RETENTION_DAYS_OPTIN * 864e5
      : got + CONFIG.RETENTION_DAYS * 864e5;
    if (expire < now) sh.deleteRow(i + 2);
  }
}

/* ===== メール本文 ===== */
function mailBody_(d, name) {
  const r = d.result;
  const lines = [
    name + ' 様', '',
    '宇宙職業診断をご利用いただき、ありがとうございました。',
    '診断結果と学習ロードマップをPDFにまとめて添付しました。', '',
    'あなたにいちばん近い職種：' + r.top.name + '（' + (r.top.pct < 30 ? '30%未満' : r.top.pct + '%') + '）',
    r.cheer, '',
    'このメールにそのまま返信いただければ、運営者が個別に相談に乗ります。', '',
    '――――――――――', PROFILE.join('\n'), 'LinkedIn：' + CONFIG.LINKEDIN_URL, '',
    'ご登録の情報の削除をご希望の場合も、このメールに返信してください。',
    CONFIG.PRIVACY_URL ? 'プライバシーポリシー：' + CONFIG.PRIVACY_URL : ''
  ];
  const text = lines.join('\n');
  const html = '<div style="font-family:sans-serif;line-height:1.7">' + lines.map(l => esc_(l)).join('<br>') + '</div>';
  return { text: text, html: html };
}

/* ===== PDF（HTMLからPDFへ変換） ===== */
function pdfHtml_(d, name, now) {
  const r = d.result, stu = d.mode === 'stu';
  const pct = p => p < 30 ? '30%未満' : p + '%';
  const bar = p => '<div style="background:#e4e8f0;height:8px;border-radius:4px"><div style="background:#2f63d6;height:8px;border-radius:4px;width:' + Math.max(2, p) + '%"></div></div>';
  let h = '<html><head><meta charset="utf-8"><style>'
    + 'body{font-family:"Noto Sans JP","Hiragino Sans",sans-serif;color:#0e1424;font-size:11pt;line-height:1.6;margin:24px}'
    + 'h1{font-size:20pt;margin:0 0 4px}h2{font-size:14pt;border-bottom:2px solid #ff5b2e;padding-bottom:4px;margin:22px 0 10px}h3{font-size:12pt;margin:14px 0 4px}'
    + 'table{width:100%;border-collapse:collapse}td,th{border-bottom:1px solid #dfe3ec;padding:5px 6px;text-align:left;vertical-align:top;font-size:10pt}th{color:#5a6378;font-weight:normal}'
    + '.big{font-size:28pt;color:#ff5b2e;font-weight:bold}.mute{color:#5a6378;font-size:9.5pt}.box{background:#f2f5fa;padding:10px 12px;border-radius:6px}.pri{color:#ff5b2e;font-weight:bold;font-size:9.5pt}'
    + '</style></head><body>';
  h += '<div class="mute">宇宙職業診断　診断結果　' + Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy年M月d日') + '</div>';
  h += '<h1>' + esc_(name) + ' 様</h1>';
  h += '<p>いちばん近い職種</p><div style="font-size:16pt;font-weight:bold">' + esc_(r.top.name) + '</div><div class="big">' + pct(r.top.pct) + '</div>';
  h += '<div class="mute">' + esc_(r.top.path) + '／根拠：' + esc_(r.top.tier) + '</div><p class="box">' + esc_(r.cheer) + '</p>';

  h += '<h2>大分類（5区分）</h2><table>' + r.majors.map(m => '<tr><td style="width:45%">' + esc_(m.name) + '</td><td>' + bar(m.pct) + '</td><td style="width:15%;text-align:right">' + pct(m.pct) + '</td></tr>').join('') + '</table>';
  h += '<h2>中分類（上位5系統）</h2><table>' + r.mids.map(m => '<tr><td>' + esc_(m.name) + '</td><td style="text-align:right">' + pct(m.pct) + '</td></tr>').join('') + '</table>';
  h += '<h2>小分類（上位10職種）</h2><table><tr><th>職種</th><th>根拠</th><th style="text-align:right">適応度</th></tr>' + r.roles.map(x => '<tr><td>' + esc_(x.name) + '</td><td class="mute">' + esc_(x.tier) + '</td><td style="text-align:right">' + pct(x.pct) + '</td></tr>').join('') + '</table>';

  h += '<h2>上位3職種と学習ロードマップ</h2><p class="mute">宇宙スキル標準のスキルレベルのうち、「自力で業務を行える」水準（レベル3）の目安です。</p>';
  r.top3.forEach(x => {
    h += '<h3>' + esc_(x.name) + '（' + pct(x.pct) + '）</h3><p style="font-size:10pt">' + esc_(String(x.role || '').replace(/・/g, '').slice(0, 260)) + '</p>';
    h += '<table><tr><th style="width:24%">スキル</th><th>レベル3の目安</th><th style="width:30%">関連資格・学問</th></tr>'
      + x.roadmap.map(s => '<tr><td><b>' + esc_(s.skill) + '</b></td><td>' + esc_(s.lv3) + '</td><td class="mute">' + esc_([s.cert, s.acad].filter(Boolean).join('／') || '—') + '</td></tr>').join('') + '</table>';
  });
  if (r.gap && r.gap.length) h += '<h3>補うとよい領域</h3><p>' + esc_(r.gap.join('、')) + '</p>';
  if (r.programs && r.programs.length) h += '<h3>スキルを身につける参考プログラム</h3><ul>' + r.programs.map(p => '<li>' + esc_(p.name) + '：' + esc_(p.sum) + (p.url ? '<br><span class="mute">' + esc_(p.url) + '</span>' : '') + '</li>').join('') + '</ul>';

  h += '<h2>あなたに合う企業（上位' + r.companies.length + '社）</h2>';
  h += stu ? '<p class="mute">学生の方には求人ではなく、企業の事業内容と公式サイトを紹介しています。</p>' : '<p class="mute">診断結果の上位3系統と企業の職種タグを照合し、月1回の採用ページの観測で確認した募集状況も反映して、マッチ率の高い順に並べています。表示している企業が、現在その職種を募集しているとは限りません。募集状況は月1回、採用ページを自動で確認した結果で、誤りを含むことがあります。</p>';
  h += '<table>' + r.companies.map(c => '<tr><td style="width:32%"><b>' + esc_(c.name) + '</b><br><span class="mute">' + esc_(c.type) + '／マッチ率 ' + (c.pct < 30 ? '30%未満' : c.pct + '%') + '</span>'
    + (c.priority ? '<br><span class="pri">優先表示：' + esc_(c.priority) + '</span>' : '') + '</td><td>' + esc_(c.desc)
    + '<br><span class="mute">一致：' + esc_(c.reasons.join('、')) + '</span>' + (c.open ? '<br><span class="mute">' + esc_(c.open) + '</span>' : '') + (c.url ? '<br><span class="mute">' + esc_(c.url) + '</span>' : '') + '</td></tr>').join('') + '</table>';
  h += '<p class="mute">マッチ率は全企業に同じルールで計算しています。マッチ率が同じ企業の並び順は原則ランダムです。イベント出展企業など、運営者が選んだ一部の企業を優先して表示する場合があり、その企業には理由を表示しています。運営者は、企業から掲載料や紹介料を受け取っていません。</p>';

  h += '<h2>相談したい方へ</h2><p>このPDFが添付されたメールにそのまま返信いただければ、運営者が個別に相談に乗ります。挑戦の門戸はいつでも開いていて、何度でも挑戦できます。</p>';
  h += '<p class="box" style="font-size:9.5pt">' + PROFILE.map(esc_).join('<br>') + '<br>LinkedIn：<a href="' + esc_(CONFIG.LINKEDIN_URL) + '">' + esc_(CONFIG.LINKEDIN_URL) + '</a></p>';
  h += '<p class="mute">職種体系は内閣府「宇宙スキル標準」（令和8年2月27日）の主要ロール例をもとにしています。対象企業は、運営者が各社の公開情報をもとに独自に調査・選定しています。適応度は自己申告にもとづく目安で、採否や能力を保証するものではありません。</p>';
  return h + '</body></html>';
}

function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }

/* ===== 動作確認用：ダミーデータでPDFとメールを自分宛てに送る ===== */
function testSend() {
  const d = {
    name: 'テスト', email: CONFIG.REPLY_TO, consent: true, minor: false, optInfo: true, optThird: false, consentVer: 'CF-2026-12-02', ppVer: 'PP-2026-12-02', mode: 'pro', careers: [{ co: 'テスト社', ind: '自動車・機械・重工', job: '機械設計', dur: '5〜10年' }],
    answers: [], interests: ['make'], result: {
      top: { name: '機構系設計エンジニア', pct: 88, tier: '同職種の経験', path: '宇宙機エンジニアリング ＞ システム・構造・機構・熱' }, cheer: '挑戦の門戸はいつでも開いていて、何度でも挑戦できます。',
      majors: [{ name: 'B 宇宙機エンジニアリング', pct: 80 }], mids: [{ name: 'システム・構造・機構・熱', pct: 85 }], roles: [{ name: '機構系設計エンジニア', pct: 88, tier: '同職種の経験' }],
      top3: [{ name: '機構系設計エンジニア', pct: 88, role: '機構の設計を担う。', roadmap: [{ skill: '機構設計・解析', lv3: '自力で設計・解析を行うことができる。', cert: '機械設計技術者試験', acad: '機械工学' }] }],
      gap: [], programs: [], companies: [{ name: 'テスト株式会社', type: 'スタートアップ', desc: '小型衛星を開発する。', url: 'https://example.com', pct: 100, reasons: ['システム・構造・機構・熱（主力）'], priority: '' }]
    }
  };
  const now = new Date();
  const pdf = Utilities.newBlob(pdfHtml_(d, d.name, now), MimeType.HTML, 'r.html').getAs(MimeType.PDF).setName('test.pdf');
  const mail = mailBody_(d, d.name);
  GmailApp.sendEmail(d.email, '【宇宙職業診断】テスト送信', mail.text, { htmlBody: mail.html, attachments: [pdf], name: CONFIG.SENDER_NAME, replyTo: CONFIG.REPLY_TO });
}
