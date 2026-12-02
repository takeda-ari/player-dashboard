/**
 * 所属選手ページ（roster.html）用の読み取り専用 API
 *
 * 管理ダッシュボード用の既存 Apps Script とは別プロジェクトとしてデプロイする。
 * このスクリプトはシートを読むだけで、書き込み・削除は一切しない。
 *
 * デプロイ手順:
 *   1. https://script.google.com で「新しいプロジェクト」を作り、このファイルの中身を貼り付ける
 *   2. 「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *        次のユーザーとして実行: 自分
 *        アクセスできるユーザー: 全員
 *   3. 発行された URL（…/exec）を roster.html の ROSTER_API_URL に貼る
 *
 * 返すもの:
 *   キーなし        … 部門・選手の公開情報と SNS 数値、プラン名（金額なし）
 *   ?key=有効なキー … 上記 + そのクライアントの掛け率を反映したプラン料金
 */

const SPREADSHEET_ID = '1bG1R-Cl9d0z1o4Py92rrdanJEFNZPY4LSp02xI0dXPU';
const CACHE_SECONDS = 300; // 公開データは5分キャッシュ（料金は毎回シートを見る）
const TREND_POINTS = 8;    // 推移グラフに使う直近の取得回数
const TZ = 'Asia/Tokyo';

function doGet(e) {
  const key = String((e && e.parameter && e.parameter.key) || '').trim();
  let out;
  try {
    const base = getPublicData_();
    out = key ? withPrices_(base, key) : base;
  } catch (err) {
    out = { error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 公開データ ---------- */

function getPublicData_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('public-v1');
  if (hit) return JSON.parse(hit);
  const data = buildPublicData_();
  const s = JSON.stringify(data);
  if (s.length < 95000) cache.put('public-v1', s, CACHE_SECONDS);
  return data;
}

function buildPublicData_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const snapshots = readTable_(ss, 'Players');
  const roster = readTable_(ss, 'ロスター');
  const divRows = readTable_(ss, '部門');
  const planRows = readTable_(ss, '料金プラン');

  // 選手ID → { 'yyyy-MM-dd': その日の最新行 }
  const hist = {};
  snapshots.forEach(r => {
    const id = str_(r.id);
    const d = dateKey_(r.lastUpdated);
    if (!id || !d) return;
    const h = hist[id] || (hist[id] = {});
    if (!h[d] || time_(r.lastUpdated) >= time_(h[d].lastUpdated)) h[d] = r;
  });

  let latestDate = '';
  const players = roster
    .filter(r => str_(r['選手ID']) && isTrue_(r['公開']))
    .map(r => {
      const id = str_(r['選手ID']);
      const h = hist[id] || {};
      const dates = Object.keys(h).sort();
      const lastDate = dates[dates.length - 1] || '';
      const last = h[lastDate] || {};
      if (lastDate > latestDate) latestDate = lastDate;
      return {
        id: id,
        name: str_(r['表示名']) || str_(last.name),
        div: str_(r['部門ID']),
        sub: str_(r['サブ分類']),
        role: str_(r['役割']),
        rank: str_(r['ランク']).toUpperCase(),
        order: num_(r['表示順']),
        image: str_(r['画像URL']),
        intro: str_(r['紹介文']),
        x: num_(last.xFollowers),
        yt: num_(last.ytSubscribers),
        ytViews: num_(last.ytViews),
        tw: num_(last.twitchFollowers),
        xHandle: str_(last.xHandle),
        ytChannel: str_(last.ytChannel),
        twitchName: str_(last.twitchName),
        updated: lastDate,
        trend: dates.slice(-TREND_POINTS).map(d => ({
          date: d,
          x: num_(h[d].xFollowers),
          yt: num_(h[d].ytSubscribers),
          tw: num_(h[d].twitchFollowers)
        })),
        genres: list_(r['得意ジャンル']),
        titles: list_(r['得意タイトル']),
        style: list_(r['配信スタイル']),
        fit: list_(r['相性の良い商材']),
        achievements: list_(r['主な実績']),
        fans: {
          age: ['ファン_10代', 'ファン_20代前半', 'ファン_20代後半', 'ファン_30代以上'].map(k => pct_(r[k])),
          female: pct_(r['ファン_女性比率']),
          tags: list_(r['ファンの特徴'])
        }
      };
    });

  const divisions = divRows
    .filter(r => str_(r['部門ID']))
    .map(r => ({
      id: str_(r['部門ID']),
      name: str_(r['部門名']),
      intro: str_(r['紹介文']),
      order: num_(r['表示順']),
      hue: num_(r['色相']),
      packDiscount: pct_(r['まとめ起用割引率'])
    }));

  const plans = planRows
    .filter(r => str_(r['プランID']))
    .map(r => ({ id: str_(r['プランID']), name: str_(r['プラン名']), unit: str_(r['単位']), desc: str_(r['内容']) }));

  return { updated: latestDate, divisions: divisions, players: players, plans: plans };
}

/* ---------- 料金（キーがあるときだけ） ---------- */

function withPrices_(base, key) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const row = readTable_(ss, '共有キー').find(k => str_(k['キー']) === key);
  if (!row || !isTrue_(row['有効'])) return Object.assign({}, base, { accessError: 'このURLのキーは無効です' });
  const exp = row['有効期限'];
  if (exp && dateKey_(exp) && dateKey_(exp) < dateKey_(new Date())) {
    return Object.assign({}, base, { accessError: 'このURLの有効期限が切れています' });
  }
  const rate = num_(row['掛け率']) || 1;
  const yen = v => (v == null ? null : Math.round(v * rate / 1000) * 1000);
  const plans = readTable_(ss, '料金プラン')
    .filter(r => str_(r['プランID']))
    .map(r => ({
      id: str_(r['プランID']), name: str_(r['プラン名']), unit: str_(r['単位']), desc: str_(r['内容']),
      prices: { S: yen(num_(r.S)), A: yen(num_(r.A)), B: yen(num_(r.B)) },
      // 割引のときだけ標準価格も返す（取り消し線表示用）
      list: rate < 1 ? { S: num_(r.S), A: num_(r.A), B: num_(r.B) } : null
    }));
  return Object.assign({}, base, { plans: plans, access: { client: str_(row['クライアント名']), rate: rate } });
}

/* ---------- helpers ---------- */

function readTable_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) return [];
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const head = values[0].map(h => String(h).trim());
  return values.slice(1).map(row => {
    const o = {};
    head.forEach((h, i) => { if (h) o[h] = row[i]; });
    return o;
  });
}
function str_(v) { return v == null ? '' : String(v).trim(); }
function num_(v) {
  if (v === '' || v == null) return null;
  if (typeof v === 'number') return v;
  const n = Number(String(v).replace(/[,\s%¥円]/g, ''));
  return isNaN(n) ? null : n;
}
// 30 / "30%" / 0.3（パーセント書式）のどれで入力しても 30 を返す
function pct_(v) {
  const n = num_(v);
  if (n == null) return null;
  return (typeof v === 'number' && n <= 1) ? Math.round(n * 1000) / 10 : n;
}
function list_(v) { return str_(v).split(/[、,，\n]/).map(s => s.trim()).filter(Boolean); }
function isTrue_(v) { return v === true || /^(true|yes|1|○|◯|公開)$/i.test(str_(v)); }
function time_(v) { const t = new Date(v).getTime(); return isNaN(t) ? 0 : t; }
function dateKey_(v) {
  if (!v) return '';
  const d = v instanceof Date ? v : new Date(v);
  return isNaN(d.getTime()) ? '' : Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

/** エディタから実行して、返るデータを確認する用 */
function testOutput() {
  const d = buildPublicData_();
  Logger.log('players=%s divisions=%s updated=%s', d.players.length, d.divisions.length, d.updated);
  Logger.log(JSON.stringify(d.players[0], null, 2));
}
