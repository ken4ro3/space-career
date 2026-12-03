/**
 * 求人の定点観測（月1回・AIを使わない）
 * 公開中の companies.json を読み、各社の採用ページ（なければ公式サイト）を取得して、
 * ページ内の職種名らしき文字列を15系統に振り分け、「求人観測」シートに記録する。
 * 診断ページは doGet（?type=openings）でこの結果を読み、企業カードに表示する。並び順には使わない。
 *
 * 初回：setupOpenings() を実行（毎月1日の朝に自動実行する設定と、シートを作る）。
 * 手動で今すぐ観測したいとき：runOpenings() を実行。
 * 自動で読めなかった企業は「目視確認」シートに積まれる。運営者が採用ページを見て、確認日・状態・系統を入力すると、
 * 次に診断ページが読み込んだとき（最長6時間後。すぐ反映したいときは clearOpeningsCache() を実行）から反映される。
 */

const OBS = {
  PAGE_URL: '',            // 診断ページの公開URL（末尾に / を付ける）例：https://xxxx.github.io/space-career/
  SHEET: '求人観測',
  MANUAL: '目視確認',       // 自動で読めなかった企業を運営者が目で確かめて入力するシート
  MANUAL_DAYS: 45,          // 目視確認の結果を有効とみなす日数
  BATCH: 20,               // 同時に取得する件数
  MAX_TITLES: 5            // 記録する職種名の数（1社あたり）
};

/* 系統ごとのキーワード（職種名に含まれていれば、その系統の募集とみなす） */
const TAG_WORDS = {
  A1: ['事業開発', '経営企画', '新規事業', '事業企画', '事業戦略', 'Business Development', 'BizDev'],
  A2: ['プロジェクトマネ', 'PMO', '品質保証', '品質管理', 'QA', '試験', '検査', '調達', '購買', 'Project Manager'],
  A3: ['営業', 'セールス', 'Sales', '広報', 'PR', 'マーケ', 'Marketing', 'IR', 'ブランド', 'カスタマーサクセス'],
  B1: ['システムエンジニア', 'システムズエンジニア', 'Systems Engineer', '構造', '機構', '熱設計', '熱解析', 'メカ', '機械設計', 'Mechanical'],
  B2: ['推進', 'エンジン', 'スラスタ', '姿勢制御', '誘導', 'GNC', 'AOCS', '制御設計', 'Propulsion'],
  B3: ['電気', '電子', '回路', '電源', '通信', 'RF', '無線', 'アビオ', 'FPGA', '組込', '組み込み', 'ファームウェア', 'フライトソフト', 'Electrical', 'Embedded', 'Avionics'],
  C1: ['製造', '生産', '組立', '加工', '技能', '溶接', 'Manufacturing'],
  C2: ['射場', '打上', '打ち上げ', '射点', '飛行安全', 'Launch'],
  C3: ['地上局', '設備', '施設', '建築', 'アンテナ', 'Ground Station'],
  D1: ['衛星運用', '運用エンジニア', '管制', 'オペレーター', 'Operation', '軌道'],
  D2: ['データサイエン', 'データ解析', 'データアナリ', 'AI', '機械学習', '画像解析', '画像処理', 'リモートセンシング', 'SAR', 'Data Scien', 'Machine Learning'],
  D3: ['アプリ', 'Web', 'フロントエンド', 'バックエンド', 'SRE', 'インフラ', '情報システム', 'セキュリティ', 'クラウド', 'ソフトウェアエンジニア', 'Software Engineer', 'Frontend', 'Backend'],
  E1: ['法務', '知財', '特許', 'Legal'],
  E2: ['人事', '採用担当', 'リクルーター', '労務', '総務', 'HR'],
  E3: ['経理', '財務', '会計', 'ファイナンス', 'Finance', 'FP&A']
};
/* 職種名らしさの判定（これを含む短い文字列だけを職種名候補にする） */
const JOB_WORDS = /(エンジニア|担当|マネージャ|マネジャー|リーダー|スタッフ|職|募集|技術者|オペレーター|デザイナー|アナリスト|研究員|スペシャリスト|Engineer|Manager|Specialist|Lead|Analyst|Designer)/i;

function setupOpenings() {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  const sh = ss.getSheetByName(OBS.SHEET) || ss.insertSheet(OBS.SHEET);
  if (sh.getLastRow() === 0) sh.appendRow(['観測日', '企業ID', '企業名', '確認したURL', '状態', '募集を確認した系統', '職種名の例']);
  sh.setFrozenRows(1);
  const mh = ss.getSheetByName(OBS.MANUAL) || ss.insertSheet(OBS.MANUAL);
  if (mh.getLastRow() === 0) {
    mh.appendRow(['企業ID', '企業名', '採用ページURL', '自動観測の状態', '自動観測日', '【入力】確認日', '【入力】状態', '【入力】募集を確認した系統（例：B1,C1）', '【入力】メモ']);
    mh.getRange('F1:I1').setBackground('#fff0ea');
  }
  mh.setFrozenRows(1);
  mh.getRange('G2:G').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['募集を確認', '募集なし'], true).build());
  mh.getRange('F2:F').setNumberFormat('yyyy-mm-dd');
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'runOpenings').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('runOpenings').timeBased().onMonthDay(1).atHour(6).create();
}

function runOpenings() {
  const list = JSON.parse(UrlFetchApp.fetch(OBS.PAGE_URL + 'companies.json').getContentText());
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  const rows = [];
  for (let i = 0; i < list.length; i += OBS.BATCH) {
    const part = list.slice(i, i + OBS.BATCH);
    const reqs = part.map(c => ({ url: c.rec || c.url || 'about:blank', muteHttpExceptions: true, followRedirects: true,
      headers: { 'User-Agent': 'Mozilla/5.0 (compatible; SpaceCareerCheck/1.0)' } }));
    let res = [];
    try { res = UrlFetchApp.fetchAll(reqs.filter(r => r.url !== 'about:blank')); } catch (e) { res = []; }
    let k = 0;
    part.forEach(c => {
      const url = c.rec || c.url || '';
      if (!url) { rows.push([today, c.id, c.n, '', 'URLなし', '', '']); return; }
      const r = res[k++];
      if (!r || r.getResponseCode() >= 400) { rows.push([today, c.id, c.n, url, '取得失敗', '', '']); return; }
      const titles = extractTitles_(r.getContentText());
      const tags = tagTitles_(titles);
      rows.push([today, c.id, c.n, url, titles.length ? (tags.length ? '募集を確認' : '系統不明の募集あり') : '確認できず', tags.join(','), titles.slice(0, OBS.MAX_TITLES).join('／')]);
    });
    Utilities.sleep(500);
  }
  const sh = SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName(OBS.SHEET);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  addManualTodo_(rows);
  CacheService.getScriptCache().remove('openings');
}

/* 自動で読めなかった企業を「目視確認」シートに積む（同じ月に積んだ企業は重複させない） */
function addManualTodo_(rows) {
  const mh = SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName(OBS.MANUAL);
  if (!mh) return;
  const month = rows.length ? String(rows[0][0]).slice(0, 7) : '';
  const have = new Set(mh.getLastRow() > 1 ? mh.getRange(2, 1, mh.getLastRow() - 1, 5).getValues()
    .filter(r => String(Utilities.formatDate(new Date(r[4]), 'Asia/Tokyo', 'yyyy-MM')) === month).map(r => r[0]) : []);
  const todo = rows.filter(r => ['確認できず', '取得失敗', '系統不明の募集あり'].includes(r[4]) && r[3] && !have.has(r[1]))
    .map(r => [r[1], r[2], r[3], r[4], r[0], '', '', '', '']);
  if (todo.length) mh.getRange(mh.getLastRow() + 1, 1, todo.length, todo[0].length).setValues(todo);
}

/* 目視確認の入力を読む（確認日と状態が入っている行だけ。系統は A1〜E3 のみ受け付ける） */
function readManual_() {
  const mh = SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName(OBS.MANUAL);
  const out = {};
  if (!mh || mh.getLastRow() < 2) return out;
  const limit = Date.now() - OBS.MANUAL_DAYS * 864e5;
  mh.getRange(2, 1, mh.getLastRow() - 1, 9).getValues().forEach(r => {
    const id = r[0], when = r[5] ? new Date(r[5]) : null, st = r[6];
    if (!id || !when || isNaN(when) || when.getTime() < limit || !['募集を確認', '募集なし'].includes(st)) return;
    const d = Utilities.formatDate(when, 'Asia/Tokyo', 'yyyy-MM-dd');
    const tags = String(r[7] || '').toUpperCase().split(/[,、\s]+/).filter(t => /^[A-E][1-3]$/.test(t));
    if (st === '募集を確認' && !tags.length) return;            // 系統の入っていない「募集を確認」は無効
    if (!out[id] || out[id].d <= d) out[id] = { d: d, st: st, tags: st === '募集なし' ? [] : tags, src: 'manual' };
  });
  return out;
}

/* HTMLから職種名らしき短い文字列を取り出す */
function extractTitles_(html) {
  const body = html.replace(/<script[\s\S]*?<\/script>/gi, ' ').replace(/<style[\s\S]*?<\/style>/gi, ' ');
  const found = new Set();
  const re = /<(a|h1|h2|h3|h4|li|dt|td|span|p)[^>]*>([\s\S]*?)<\/\1>/gi;
  let m;
  while ((m = re.exec(body)) !== null) {
    const t = m[2].replace(/<[^>]+>/g, ' ').replace(/&nbsp;|&amp;/g, ' ').replace(/\s+/g, ' ').trim();
    if (t.length >= 4 && t.length <= 60 && JOB_WORDS.test(t) && !/(ログイン|プライバシー|ニュース|お問い合わせ|会社概要|cookie)/i.test(t)) found.add(t);
    if (found.size >= 60) break;
  }
  return [...found];
}

function tagTitles_(titles) {
  const hit = new Set();
  titles.forEach(t => Object.entries(TAG_WORDS).forEach(([tag, words]) => { if (words.some(w => t.toLowerCase().includes(w.toLowerCase()))) hit.add(tag); }));
  return [...hit].sort();
}

/* 診断ページからの読み込み：最新の観測結果を返す（6時間キャッシュ） */
function doGet(e) {
  if (!e || !e.parameter || e.parameter.type !== 'openings') return ContentService.createTextOutput('ok');
  const cache = CacheService.getScriptCache();
  let json = cache.get('openings');
  if (!json) {
    const sh = SpreadsheetApp.openById(CONFIG.SHEET_ID).getSheetByName(OBS.SHEET);
    const items = {};
    let updated = '';
    if (sh && sh.getLastRow() > 1) {
      const v = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
      v.forEach(r => {
        const d = Utilities.formatDate(new Date(r[0]), 'Asia/Tokyo', 'yyyy-MM-dd');
        if (!items[r[1]] || items[r[1]].d <= d) items[r[1]] = { d: d, st: r[4], tags: String(r[5] || '').split(',').filter(Boolean) };
        if (d > updated) updated = d;
      });
    }
    // 目視確認の反映：自動観測より新しいか、自動観測が読めていない企業は、目視確認の結果を使う
    const manual = readManual_();
    Object.keys(manual).forEach(id => {
      const a = items[id], m = manual[id];
      if (!a || m.d >= a.d || a.st !== '募集を確認') items[id] = m;
    });
    json = JSON.stringify({ updated: updated, items: items });
    cache.put('openings', json, 6 * 3600);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/* 目視確認を入力した直後に反映したいときに実行する */
function clearOpeningsCache() { CacheService.getScriptCache().remove('openings'); }
