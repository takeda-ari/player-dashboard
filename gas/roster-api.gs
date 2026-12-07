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
// 選手アイコン（icon_{ゲーム}_{名前}.png）を置いている Drive フォルダ。サブフォルダも探す
// 案件単価表（選手/ストリーマースポット案件価格表）。「案件価格表_sinceYYYYMMDD」のうち一番新しいタブを使う。
// 選手との突き合わせは X アカウント（D列）で行う。
const PRICE_SHEET_ID = '1cR31lKZdqGsqaDMt0MrcNbeOK0HWnGAJe6d8VmN87Co';
const PRICE_FIRST_ROW = 4; // 4行目から選手データ
const PRICE_X_COL = 'D';

// タイアップ案件の管理表。「FYxx_案件一覧」タブ（7行目から）を読み、選手ごとの受注件数を数える。
// 年度は6月始まり（FY27 = 2026年6月〜2027年5月）。
const DEAL_SHEET_ID = '1icEOLek4hd2MX8WI5US1iqn5lUN5tInN2s08F3al_qw';
const DEAL_FIRST_ROW = 7;
const HOT_MONTHS = 3; // 直近何か月（今月を含む。先の予定も含む）
const HOT_MIN = 3;    // その間の受注が何件以上で HOT にするか

// アイコンを探すフォルダ（サブフォルダも含む）。同じ名前のファイルは上のフォルダを優先する。
const ICON_FOLDER_IDS = [
  '1y5PmgrWIkzimd1XkhFYoG_qdRTSllpSw', // 選手アイコン
  '1Lw8A04LlURr4Tq8u_d-Afg8H8DtzdaiA', // VALORANT
  '1wWrHh4BqdOsWUKN2CXDwYkN1T3ICHa7T', // KEI.B
  '1QrFHkXgdnFmxiqZaq1DK-vtR4aDfevRt', // シャドウバース
  '1T3hdfecSB9oNK4vDnnAfIxDJTaLs02zI', // ストリーマー（顔出しなし）
];
// 所属タレント台帳（このスプレッドシートの「台帳」タブ）。5行目が見出し、4行目が公開区分、6行目からデータ。
// 4行目が「社外OK」の列だけをページに出す。選手との突き合わせは X URL（なければ活動名）で行う。
const LEDGER_TAB = '台帳';
const LEDGER_HEAD_ROW = 5;
const LEDGER_FLAG_ROW = 4;
const LEDGER_PUBLIC = '社外OK';
// 社外OKでも、ページの別の場所（SNS欄など）に出している列はプロフィール欄に重ねて出さない
const LEDGER_SKIP = ['ID', '活動名', '区分', '部門', 'X URL', 'Xフォロワー', 'YouTube URL', 'YouTube 登録者', 'Twitch URL', 'Twitch フォロワー', 'Twitch平均同接（30日）', '数値の取得日'];
const ICON_CACHE_SECONDS = 21600; // アイコンの一覧と縮小画像は6時間キャッシュ

function doGet(e) {
  const p = (e && e.parameter) || {};
  const key = String(p.key || '').trim();
  let out;
  try {
    const base = getPublicData_();
    if (p.action === 'images') out = getImages_(base);
    else out = key ? withPrices_(base, key) : base;
  } catch (err) {
    out = { error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 公開データ ---------- */

function getPublicData_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('public-v5');
  if (hit) return JSON.parse(hit);
  const data = buildPublicData_();
  const s = JSON.stringify(data);
  if (s.length < 95000) cache.put('public-v5', s, CACHE_SECONDS);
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

  // 部門ごとのファン層（アンケート）。選手の行に値があればそちらを優先する
  const divFans = {};
  divRows.forEach(r => { const id = str_(r['部門ID']); if (id) divFans[id] = fansOf_(r, null, 'ファン_特徴'); });

  const ledger = ledgerIndex_(ss);
  const icons = iconIndex_();
  const deals = dealStats_();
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
      const p = {
        id: id,
        name: str_(r['表示名']) || str_(last.name),
        div: str_(r['部門ID']),
        sub: str_(r['サブ分類']),
        role: str_(r['役割']),
        rank: str_(r['ランク']).toUpperCase(),
        order: num_(r['表示順']),
        image: str_(r['画像URL']),
        deals: dealsFor_(deals, [str_(r['表示名']), str_(last.name)].concat(list_(r['案件シートの名前']))),
        imageId: str_(r['画像URL']) ? '' : findIcon_(icons, r['画像ファイル名'], str_(r['表示名']) || str_(last.name)),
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
        fans: fansOf_(r, divFans[str_(r['部門ID'])], 'ファンの特徴')
      };
      // 台帳の社外OK項目
      const lg = ledgerFor_(ledger, last.xHandle, [str_(r['表示名']), str_(last.name)]);
      p.profile = lg ? lg.profile : [];
      p.twAvg = lg ? lg.twAvg : null;
      return p;
    });

  const divisions = divRows
    .filter(r => str_(r['部門ID']))
    .map(r => ({
      id: str_(r['部門ID']),
      name: str_(r['部門名']),
      intro: str_(r['紹介文']),
      order: num_(r['表示順']),
      hue: num_(r['色相']),
      packDiscount: pct_(r['まとめ起用割引率']),
      fans: divFans[str_(r['部門ID'])]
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

  // プランごとに「価格表の列」を読む
  const plans = readTable_(ss, '料金プラン')
    .filter(r => str_(r['プランID']) && str_(r['価格表の列']))
    .map(r => ({ id: str_(r['プランID']), name: str_(r['プラン名']), unit: str_(r['単位']), desc: str_(r['内容']), col: colIndex_(r['価格表の列']) }));

  // X アカウント → 価格表の行
  const table = priceTable_();
  const byHandle = {};
  table.forEach(r => { const h = xHandle_(r[colIndex_(PRICE_X_COL)]); if (h) byHandle[h] = r; });

  const rates = {}, listRates = {};
  base.players.forEach(p => {
    const r = byHandle[xHandle_(p.xHandle)];
    if (!r) return;
    const one = {}, list = {};
    plans.forEach(pl => {
      const v = num_(r[pl.col]);
      if (v) { one[pl.id] = yen(v); list[pl.id] = v; }
    });
    rates[p.id] = one;
    if (rate < 1) listRates[p.id] = list; // 割引のときだけ標準価格も返す（取り消し線表示用）
  });
  return Object.assign({}, base, {
    plans: plans.map(pl => ({ id: pl.id, name: pl.name, unit: pl.unit, desc: pl.desc })),
    rates: rates,
    listRates: rate < 1 ? listRates : null,
    access: { client: str_(row['クライアント名']), rate: rate }
  });
}
// 単価表の一番新しい「案件価格表_since…」タブの選手行
function priceTable_() {
  const book = SpreadsheetApp.openById(PRICE_SHEET_ID);
  const tabs = book.getSheets()
    .map(sh => ({ sh: sh, m: /案件価格表_since(\d{8})/.exec(sh.getName()) }))
    .filter(t => t.m)
    .sort((a, b) => b.m[1].localeCompare(a.m[1]));
  if (!tabs.length) return [];
  return tabs[0].sh.getDataRange().getValues().slice(PRICE_FIRST_ROW - 1);
}
function colIndex_(letter) {
  return str_(letter).toUpperCase().split('').reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
}
// https://x.com/Foo や @Foo や Foo → foo
function xHandle_(v) {
  return str_(v).replace(/[?#].*$/, '').replace(/\/+$/, '').split('/').pop().replace(/^@/, '').toLowerCase();
}

/* ---------- 台帳 ---------- */

// 台帳タブ → { byX: {handle: entry}, byName: {name: entry} }。entry = { profile: [{label, value}], twAvg }
function ledgerIndex_(ss) {
  const out = { byX: {}, byName: {} };
  const sh = ss.getSheetByName(LEDGER_TAB);
  if (!sh) return out;
  const values = sh.getDataRange().getValues();
  if (values.length < LEDGER_HEAD_ROW) return out;
  const head = values[LEDGER_HEAD_ROW - 1].map(h => str_(h));
  const flag = values[LEDGER_FLAG_ROW - 1].map(v => str_(v));
  const ok = i => head[i] && flag[i] === LEDGER_PUBLIC; // 公開区分が社外OKの列だけ
  const col = name => head.indexOf(name);
  const cX = col('X URL'), cName = col('活動名'), cAvg = col('Twitch平均同接（30日）');
  values.slice(LEDGER_HEAD_ROW).forEach(row => {
    const name = cName >= 0 ? str_(row[cName]) : '';
    if (!name) return;
    const profile = [];
    head.forEach((h, i) => {
      if (!ok(i) || LEDGER_SKIP.indexOf(h) >= 0) return;
      const v = ledgerValue_(row[i]);
      if (v) profile.push({ label: h, value: v });
    });
    const e = { profile: profile, twAvg: cAvg >= 0 && ok(cAvg) ? num_(row[cAvg]) : null };
    const x = cX >= 0 ? xHandle_(row[cX]) : '';
    if (x) out.byX[x] = e;
    out.byName[normName_(name)] = e;
  });
  return out;
}
function ledgerValue_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy/MM/dd');
  const s = str_(v);
  return s === '-' ? '' : s;
}
function ledgerFor_(ledger, xh, names) {
  const x = xHandle_(xh);
  if (x && ledger.byX[x]) return ledger.byX[x];
  for (const n of names) { const k = normName_(n); if (k && ledger.byName[k]) return ledger.byName[k]; }
  return null;
}

/* ---------- ファン層 ---------- */

const FAN_AGES = ['13〜17歳', '18〜24歳', '25〜34歳', '35〜44歳', '45〜54歳'];
// 行（ロスターまたは部門）からファン層を読む。
// fallback（その選手の部門の値）があれば、選手の行で空いている項目をそれで埋める。
function fansOf_(r, fallback, tagCol) {
  const age = FAN_AGES.map(a => pct_(r['ファン_' + a]));
  const own = {
    age: age.some(v => v != null) ? age : null,
    male: pct_(r['ファン_男性比率']),
    female: pct_(r['ファン_女性比率']),
    keywords: list_(r['ファン_キーワード']),
    tags: list_(r[tagCol]),
    n: num_(r['ファン_回答数']),
    source: str_(r['ファン_出典'])
  };
  const ownGender = own.male != null || own.female != null;
  const fb = fallback || {};
  const out = {
    labels: FAN_AGES,
    age: own.age || fb.age || null,
    male: ownGender ? own.male : (fb.male == null ? null : fb.male),
    female: ownGender ? own.female : (fb.female == null ? null : fb.female),
    keywords: own.keywords.length ? own.keywords : (fb.keywords || []),
    tags: own.tags.length ? own.tags : (fb.tags || []),
    n: own.n || fb.n || null,
    source: own.source || '',
    notes: []
  };
  // どの項目がどこから来たかの注記
  const fbNote = fb.source ? '部門の応援者アンケート（' + fb.source + (fb.n ? '、回答' + fb.n + '人' : '') + '）' : '';
  if (!fallback) {
    if (own.source) out.notes.push(own.source);
  } else if (ownGender && !own.age) {
    if (own.source) out.notes.push('男女比：' + own.source);
    if (fbNote) out.notes.push('年齢層・特徴：' + fbNote);
  } else if (own.age || ownGender || own.tags.length) {
    if (own.source) out.notes.push(own.source);
  } else if (fbNote) {
    out.notes.push(fbNote);
  }
  const any = out.age || out.male != null || out.female != null || out.tags.length || out.keywords.length;
  return any ? out : null;
}

/* ---------- 案件実績 ---------- */

// 名前（正規化）→ { fy: 今期の受注件数, recent: 直近 HOT_MONTHS か月の受注件数 }
// 同じ案件名が月ごとに分かれている行は1件と数える。
function dealStats_() {
  let book;
  try { book = SpreadsheetApp.openById(DEAL_SHEET_ID); } catch (err) { return {}; }
  const tabs = book.getSheets()
    .map(sh => ({ sh: sh, m: /^FY(\d{2})_案件一覧$/.exec(sh.getName().trim()) }))
    .filter(t => t.m)
    .sort((a, b) => Number(b.m[1]) - Number(a.m[1]))
    .slice(0, 2); // 今期と前期（年度の変わり目でも直近3か月を数えられるように）
  if (!tabs.length) return {};
  const now = new Date();
  const nowIdx = now.getFullYear() * 12 + now.getMonth(); // 月の通し番号
  const curFy = Number(tabs[0].m[1]);
  const seen = {}, out = {};
  tabs.forEach(t => {
    const fy = Number(t.m[1]);
    t.sh.getDataRange().getValues().slice(DEAL_FIRST_ROW - 1).forEach(r => {
      if (str_(r[2]) !== '受注済み') return;
      const title = str_(r[3]), who = normName_(r[4]);
      const mm = /(\d{1,2})\s*月/.exec(str_(r[5]));
      if (!title || !who) return;
      const o = out[who] || (out[who] = { fy: 0, recent: 0 });
      const key = who + '|' + title.replace(/[（(]?\d{1,2}月[)）]?/g, '').trim();
      if (fy === curFy && !seen['fy|' + key]) { seen['fy|' + key] = 1; o.fy++; }
      if (mm) {
        const m = Number(mm[1]);
        const y = 2000 + fy - (m >= 6 ? 1 : 0);
        const idx = y * 12 + (m - 1);
        if (idx >= nowIdx - (HOT_MONTHS - 1) && !seen['r|' + key]) { seen['r|' + key] = 1; o.recent++; }
      }
    });
  });
  return out;
}
function dealsFor_(deals, names) {
  const hit = names.map(normName_).filter(Boolean).map(n => deals[n]).find(Boolean);
  if (!hit) return null;
  // 件数はページに出さない（HOT かどうかだけ返す）
  return { hot: hit.recent >= HOT_MIN };
}
function normName_(v) {
  return str_(v).normalize('NFKC').toLowerCase().replace(/[\s.・_\-]/g, '');
}

/* ---------- アイコン画像 ---------- */

// フォルダ内の画像を「icon_ を除いた小文字のファイル名（拡張子なし）」→ ファイルID の表にする。
// 同じ名前が複数あるときは、先のフォルダ → 更新日時が新しいほうを使う。
function iconIndex_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('icons-v2');
  if (hit) return JSON.parse(hit);
  const index = {};
  const walk = (folder, fi) => {
    const files = folder.getFiles();
    while (files.hasNext()) {
      const f = files.next();
      if (!/^image\//.test(f.getMimeType())) continue;
      const k = iconKey_(f.getName());
      const t = f.getLastUpdated().getTime();
      const cur = index[k];
      if (k && (!cur || (cur.f === fi && cur.t < t))) index[k] = { id: f.getId(), t: t, f: fi };
    }
    const subs = folder.getFolders();
    while (subs.hasNext()) walk(subs.next(), fi);
  };
  ICON_FOLDER_IDS.forEach((id, fi) => {
    try { walk(DriveApp.getFolderById(id), fi); } catch (err) { /* 見られないフォルダは飛ばす */ }
  });
  const s = JSON.stringify(index);
  if (s.length < 95000) cache.put('icons-v2', s, ICON_CACHE_SECONDS);
  return index;
}
function iconKey_(name) {
  return str_(name).toLowerCase().replace(/\.(png|jpe?g|webp|gif)$/, '').replace(/^icon_/, '');
}
// 「画像ファイル名」列があればそれを使う。なければ表示名で探す：
// ファイル名がそのまま一致 → 最後の _ 区切りが一致 → どこかの _ 区切りが一致（sf6_keib_v2 など）の順。
function findIcon_(icons, fileName, displayName) {
  // Drive のリンク（…/file/d/ID/…）やファイルID をそのまま書いてもよい
  const link = /\/d\/([\w-]{20,})/.exec(str_(fileName)) || /^([\w-]{25,})$/.exec(str_(fileName));
  if (link) return link[1];
  const explicit = iconKey_(fileName);
  if (explicit) return icons[explicit] ? icons[explicit].id : '';
  const n = str_(displayName).toLowerCase().replace(/[^a-z0-9]/g, '');
  if (!n) return '';
  const norm = x => x.replace(/[^a-z0-9]/g, '');
  const keys = Object.keys(icons).sort((a, b) => icons[a].f - icons[b].f);
  const k = keys.find(k => norm(k) === n)
    || keys.find(k => norm(k.split('_').pop()) === n)
    || keys.find(k => k.split('_').some(seg => norm(seg) === n));
  return k ? icons[k].id : '';
}
// 公開選手のアイコンを Drive のサムネイル（縮小画像）にして data URL で返す。
// Drive の共有設定は変えずに済む。
function getImages_(base) {
  const cache = CacheService.getScriptCache();
  const out = {};
  base.players.forEach(p => {
    if (!p.imageId || out[p.imageId]) return;
    const ck = 'img-' + p.imageId;
    let url = cache.get(ck);
    if (!url) {
      try {
        const blob = smallThumb_(p.imageId);
        if (!blob) return;
        url = 'data:' + (blob.getContentType() || 'image/png') + ';base64,' + Utilities.base64Encode(blob.getBytes());
      } catch (err) { return; }
      if (url.length > 95000) return; // 縮小できなかった大きい画像は返さない（ページが重くなるため）
      cache.put(ck, url, ICON_CACHE_SECONDS);
    }
    out[p.imageId] = url;
  });
  return { images: out };
}

// Drive が作る縮小画像（thumbnailLink）を WebP で取得する。
// キャッシュに入る大きさ（約70KB以下）になるまでサイズを下げて試す。
const ICON_SIZES = ['=s200-rw', '=s140-rw', '=s200'];
function smallThumb_(id) {
  const auth = { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
  const meta = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '?fields=thumbnailLink&supportsAllDrives=true', auth);
  if (meta.getResponseCode() !== 200) return null;
  const link = JSON.parse(meta.getContentText()).thumbnailLink;
  if (!link) return null;
  const base = link.replace(/=s\d+[^/]*$/, '');
  for (const opt of ICON_SIZES) {
    const res = UrlFetchApp.fetch(base + opt, auth);
    if (res.getResponseCode() === 200 && res.getBlob().getBytes().length < 70000) return res.getBlob();
  }
  return null;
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
  const noIcon = d.players.filter(p => !p.image && !p.imageId).map(p => p.name);
  Logger.log('アイコンあり=%s / アイコンなし: %s', d.players.length - noIcon.length, noIcon.join(', '));
  const first = d.players.find(p => p.imageId);
  if (first) {
    const b = smallThumb_(first.imageId);
    Logger.log('縮小アイコンの確認（%s）: %s', first.name, b ? Math.round(b.getBytes().length / 1024) + 'KB' : '取得できませんでした');
  }
  Logger.log(JSON.stringify(d.players[0], null, 2));
}
