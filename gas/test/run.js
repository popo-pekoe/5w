// GAS(gas/Code.gs)のロジックを、Google側をモックにして確認するテスト。
//   使い方: node gas/test/run.js     (Node.js のみ。外部ライブラリ・APIキーは不要)
//   確認する内容: 登録時の重複/保留の判定 / 取り込み / 「取り込みを進める」の段階判定 / 作業シートの後片付け / 写真の保存先・タブ別フォルダの整理
'use strict';
const fs = require('fs');
const path = require('path');
const assert = require('assert');

const SRC = fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8').replace(/^const /gm, 'var ');

// ---- シートのモック(1始まりの2次元配列) ----
class Sheet {
  constructor(name, rows) { this.name = name; this.g = rows.map(r => r.slice()); }
  getName() { return this.name; }
  getLastRow() { return this.g.length; }
  getMaxRows() { return Math.max(this.g.length, 1000); }
  getMaxColumns() { return 26; }
  getLastColumn() { return Math.max(1, ...this.g.map(r => r.length)); }
  insertColumnsAfter() {}
  setFrozenRows() {}
  clearContents() { this.g = []; }
  appendRow(r) { this.g.push(r.slice()); }
  getRange(r, c, nr = 1, nc = 1) {
    const t = this;
    return {
      getValues() {
        const out = [];
        for (let i = 0; i < nr; i++) {
          const row = [];
          for (let j = 0; j < nc; j++) {
            const v = (t.g[r - 1 + i] || [])[c - 1 + j];
            row.push(v === undefined ? '' : v);
          }
          out.push(row);
        }
        return out;
      },
      getValue() { const v = (t.g[r - 1] || [])[c - 1]; return v === undefined ? '' : v; },
      setValues(a) {
        a.forEach((row, i) => row.forEach((v, j) => {
          while (t.g.length < r + i) t.g.push([]);
          t.g[r - 1 + i][c - 1 + j] = v;
        }));
      },
      setValue(v) { while (t.g.length < r) t.g.push([]); t.g[r - 1][c - 1] = v; },
      clearContent() { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) if (t.g[r - 1 + i]) t.g[r - 1 + i][c - 1 + j] = ''; },
      setDataValidation() {}
    };
  }
}

const H = ['type', 'title', 'img', 'category', 'comment', 'website', 'address', 'hide', 'map_url', 'age_limit', 'gtypes', 'status', 'lat', 'lng'];
const HS = H.concat(['登録状態']);
const IH = ['タイトル', 'メモ', 'URL', 'タグ', 'コメント', '取込状態'];
const mk = (o) => {
  const a = new Array(15).fill('');
  for (const k of Object.keys(o)) a[k === 'reg' ? 14 : H.indexOf(k)] = o[k];
  return a;
};
const fid = (x, name = 'n') => `https://www.google.com/maps/place/${name}/data=!4m2!3m1!1s0x1:0x${x}`;
const dLat = (m) => m / 111320; // メートル → 緯度の度数

// ---- ドライブのモック(フォルダの入れ子・移動・持ち主つき) ----
//   newId(blob): createFile で作るファイルのID(例外を投げれば保存失敗)。drive.files / drive.folders で中身を確認できる
function mockDrive(newId) {
  const iter = (a) => { let i = 0; return { hasNext: () => i < a.length, next: () => a[i++] }; };
  const folders = [], files = [];
  let seq = 0;
  const mkFolder = (name, parent) => {
    const f = {
      id: 'FD' + (seq++), name, parent, owner: 'me',
      getId() { return this.id; }, getName() { return this.name; },
      getOwner() { const e = this.owner; return { getEmail: () => e }; },
      getFoldersByName: (n) => iter(folders.filter(x => x.parent === f && x.name === n)),
      createFolder: (n) => mkFolder(n, f),
      createFile: (blob) => addFile({ id: newId ? newId(blob) : 'NEW' + files.length, name: blob && blob.name, mime: 'image/jpeg' }, f),
      getFiles: () => iter(files.filter(x => x.parents.includes(f)))
    };
    folders.push(f);
    return f;
  };
  const addFile = (o, parent) => {
    const file = Object.assign({ owner: 'me', trashed: false, mime: 'image/jpeg' }, o, {
      parents: parent ? [parent] : [],
      getId() { return this.id; }, getName() { return this.name; }, getMimeType() { return this.mime; },
      isTrashed() { return this.trashed; }, setSharing() {},
      getOwner() { const e = this.owner; return { getEmail: () => e }; },
      getParents() { return iter(this.parents.slice()); },
      moveTo(f) { if (this.failMove) throw new Error('move failed'); this.parents = [f]; }
    });
    files.push(file);
    return file;
  };
  const myDrive = mkFolder('マイドライブ', null);
  return {
    files, folders, myDrive, addFile, mkFolder,
    folderOf: (file) => file.parents.map(p => (p.parent && p.parent !== myDrive ? p.parent.name + '/' : '') + p.name).join(','),
    Access: { ANYONE_WITH_LINK: 'A' }, Permission: { VIEW: 'V' },
    getRootFolder: () => myDrive,
    getFoldersByName: (n) => iter(folders.filter(x => x.parent === myDrive && x.name === n)),
    createFolder: (n) => mkFolder(n, myDrive),
    getFolderById: (id) => { const f = folders.find(x => x.id === id); if (!f) throw new Error('not found'); return f; },
    getFileById: (id) => { const f = files.find(x => x.id === id); if (!f) throw new Error('not found'); return f; }
  };
}
const thumb = (id) => 'https://drive.google.com/thumbnail?sz=w800&id=' + id;

// ---- GAS 環境をモックにして Code.gs を読み込む ----
function load(sheets, ui = {}) {
  const log = [];
  const env = {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: n => sheets[n] || null,
        getActiveSheet: () => { const sh = sheets[ui.active.sheet]; sh.getActiveRange = () => ({ getRow: () => ui.active.row }); return sh; },
        insertSheet: n => (sheets[n] = new Sheet(n, [])),
        toast: m => log.push('toast:' + m)
      }),
      flush() {},
      newDataValidation: () => ({ requireValueInList: () => ({ build: () => ({}) }) }),
      getUi: () => { if (ui.noUi) throw new Error('Cannot call SpreadsheetApp.getUi() from this context.'); return {
        alert: (t, m) => { log.push('alert:' + t); if (typeof m === 'string') log.push('alertBody:' + m); return ui.answer || 'YES'; },
        showModalDialog: (out, title) => { log.push('dialog:' + title); log.html = out.html; },
        ButtonSet: { YES_NO: 1, OK: 0 }, Button: { YES: 'YES' }
      }; }
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => (k === 'MAPS_API_KEY' ? 'K' : null), setProperty() {}, deleteProperty() {} }) },
    ScriptApp: { getProjectTriggers: () => [], deleteTrigger() {}, newTrigger: (h) => ({ timeBased: () => ({ after: (ms) => ({ create() { log.push('trigger:' + h + ':' + ms); } }) }) }) },
    Utilities: { sleep() {} },
    UrlFetchApp: {
      fetch: (u, o) => (ui.fetch ? ui.fetch(u, o) : { getResponseCode: () => 200, getHeaders: () => ({}), getContentText: () => '{}' }),
      fetchAll: (reqs) => reqs.map(q => ui.fetch(q.url, q))
    },
    DriveApp: ui.drive || {},
    Session: { getEffectiveUser: () => ({ getEmail: () => 'me' }) },
    HtmlService: { createHtmlOutput: h => ({ html: h, setWidth() { return this; }, setHeight() { return this; } }) },
    Browser: { msgBox: m => log.push('msg:' + m) },
    hooks: ui.hooks || null
  };
  const stubs = ui.hooks
    ? Object.keys(ui.hooks).map(k => `${k}=hooks.${k};`).join('\n')
    : '';
  const fn = new Function(...Object.keys(env),
    SRC + '\n' + stubs + '\nreturn {registerFromSorting, importSavedList, importWizard, clearWorkSheets, findImageCandidates, saveSelectedImages, extractImageUrls_, resolveUrl_, openPhotoPicker, buildPhotoPickerHtml_, restoreCommentsFromImport, joinComment_, migratePhotosToDrive, fetchPlaceData, organizePhotosByType, onFormSubmit, buildOrganizePlan_};');
  return { api: fn(...Object.values(env)), log };
}

let passed = 0;
function test(name, f) { f(); passed++; console.log('  ok  ' + name); }

// ================= 登録(③)の重複・保留の判定 =================
test('③ 登録: ID一致・同名の距離判定(50m)と保留', () => {
  const main = new Sheet('シート1', [H,
    mk({ type: 'eat_out', title: 'ラーメン太郎', img: 'https://i/1', map_url: fid('aaa'), status: '成功', lat: 35.0, lng: 139.0 }),
    mk({ type: 'eat_out', title: 'ラーメン次郎', img: 'https://i/2', map_url: 'https://example.com/none', status: '成功' }),
    mk({ type: 'eat_out', title: '既存の店', img: 'https://i/3', map_url: fid('bbb'), status: '成功', lat: 35.1, lng: 139.1 })]);
  const ok = (o) => mk(Object.assign({ type: 'eat_out', img: 'https://i/x', status: '成功' }, o));
  const sort = new Sheet('仕分け', [HS,
    ok({ title: 'ユニーク店', map_url: fid('c1'), lat: 36, lng: 140 }),                                  // 登録済
    ok({ title: 'IDは同じで遠い', map_url: fid('bbb'), lat: 36, lng: 140 }),                              // 登録済(IDが同じでも50m以上)
    ok({ title: 'IDは同じで30m', map_url: fid('bbb'), lat: 35.1 + dLat(30), lng: 139.1 }),                // 重複(ID)
    ok({ title: 'IDは同じ座標なし', map_url: fid('bbb') }),                                              // 重複(ID・座標不明)
    ok({ title: 'ラーメン太郎', map_url: fid('c2'), lat: 35.0 + dLat(40), lng: 139.0 }),                  // 重複(同名)
    ok({ title: 'ラーメン太郎', map_url: fid('c3'), lat: 35.0 + dLat(300), lng: 139.0 }),                 // 登録済
    ok({ title: 'ラーメン次郎', map_url: fid('c4'), lat: 35.5, lng: 139.5 }),                             // 保留(既存の座標が不明)
    ok({ type: '', title: 'type未設定', map_url: fid('c5') }),                                           // 保留
    ok({ type: 'go_out', title: '写真なし店', img: '写真なし', map_url: fid('c6'), status: '成功(写真なし)' }), // 保留
    ok({ type: 'go_out', title: 'ラーメン太郎', map_url: fid('c7'), lat: 35.0 + dLat(49), lng: 139.0 }),  // 重複(49m)
    ok({ type: 'go_out', title: 'ラーメン太郎', map_url: fid('c8'), lat: 35.0 + dLat(51), lng: 139.0 })   // 登録済(51m)
  ]);
  const { api } = load({ 'シート1': main, '仕分け': sort });
  api.registerFromSorting();
  // 「登録状態」は ':' より前だけ比べる(後ろは相手の行番号など)
  const reg = sort.g.slice(1).map(r => String(r[14]).split(':')[0]);
  assert.deepStrictEqual(reg, [
    '登録済', '登録済', '重複(ID・30m', '重複(ID・座標不明', '重複(同名・40m', '登録済',
    '保留', '保留', '保留', '重複(同名・49m', '登録済'
  ]);
  assert.strictEqual(main.g.length - 1, 3 + 4); // 既存3 + 登録4
});

// ================= 取り込み(①) =================
test('① 取り込み: 同じURLだけ除外・IDが同じでURLが違えば読み込む', () => {
  const main = new Sheet('シート1', [H, mk({ type: 'eat_out', title: '既存', img: 'https://i', map_url: fid('aaa'), status: '成功' })]);
  const imp = new Sheet('取り込み', [IH, [],
    ['既存と同URL', '', fid('aaa')],
    ['IDだけ同じ', 'メモ1', fid('aaa', '別名')],
    ['新規', 'メモ2', fid('zzz')],
    ['新規と同URL', '', fid('zzz')]]);
  const sheets = { 'シート1': main, '取り込み': imp };
  const { api } = load(sheets);
  api.importSavedList();
  const marks = imp.g.slice(1).map(r => r[5] || '');
  assert.strictEqual(marks[1], '重複(URL:シート1 2行目)');
  assert.strictEqual(marks[2], '取込済');
  assert.strictEqual(marks[3], '取込済');
  assert.strictEqual(marks[4], '重複(URL:取り込み 5行目)');
  const sortTitles = sheets['仕分け'].g.slice(1).map(r => [r[1], r[4]]);
  assert.deepStrictEqual(sortTitles, [['IDだけ同じ', 'メモ1'], ['新規', 'メモ2']]);
  assert.strictEqual(main.g.length, 2); // シート1は変わらない
});

// ================= 取り込みを進める(段階の判定) =================
const wizardCases = [
  ['未読み込みあり', [IH, ['店', '', 'u1']], [HS], 'importSavedList'],
  ['取得待ちあり', [IH, ['店', '', 'u1', '', '', '取込済']], [HS, mk({ title: '店', map_url: 'u' })], 'fetchPlaceData'],
  ['登録待ち(未判定)', [IH, ['店', '', 'u1', '', '', '取込済']], [HS, mk({ title: '店', img: 'https://i', map_url: 'u', status: '成功' })], 'registerFromSorting'],
  ['保留のみ', [IH], [HS, mk({ title: '店', img: 'https://i', map_url: 'u', status: '成功', reg: '保留:typeが未設定' })], 'registerFromSorting'],
  ['すべて解決済み', [IH, ['店', '', 'u1', '', '', '取込済']], [HS, mk({ title: '店', img: 'https://i', map_url: 'u', status: '成功', reg: '登録済' }), mk({ title: '店2', img: 'https://i', map_url: 'u2', status: '成功', reg: '重複(ID・30m:x)' })], 'clearWorkSheets'],
  ['取り込みだけ残っている', [IH, ['店', '', 'u1', '', '', '取込済']], [HS], 'clearWorkSheets'],
  ['未読み込み+仕分け途中は読み込みが先', [IH, ['店', '', 'u1']], [HS, mk({ title: '店', img: 'https://i', map_url: 'u', status: '成功' })], 'importSavedList'],
  ['両方空', [IH], [HS], null],
  ['見出しなし', [['a', 'b'], ['x', 'y']], [HS], null]
];
for (const [name, impRows, sortRows, expected] of wizardCases) {
  test(`▶ 取り込みを進める: ${name}`, () => {
    const called = [];
    const hooks = {};
    for (const k of ['importSavedList', 'fetchPlaceData', 'registerFromSorting', 'clearWorkSheets']) hooks[k] = () => called.push(k);
    const sheets = { '取り込み': new Sheet('取り込み', impRows), '仕分け': new Sheet('仕分け', sortRows), 'シート1': new Sheet('シート1', [H]) };
    const { api } = load(sheets, { hooks });
    api.importWizard();
    assert.deepStrictEqual(called, expected ? [expected] : []);
  });
}

// ================= 後片付け(④) =================
test('④ 後片付け: 取り込みは見出しごと、仕分けは見出し行を残して空にする(未解決は2回確認)', () => {
  const sheets = {
    '取り込み': new Sheet('取り込み', [IH, ['店', '', 'u1', '', '', '取込済']]),
    '仕分け': new Sheet('仕分け', [HS, mk({ title: '店', img: 'https://i', map_url: 'u', status: '成功' })])
  };
  const { api, log } = load(sheets);
  api.clearWorkSheets();
  assert.strictEqual(sheets['取り込み'].g.length, 0);
  assert.strictEqual(sheets['仕分け'].g[0][0], 'type');
  assert.ok(sheets['仕分け'].g[1].every(v => v === ''));
  assert.strictEqual(log.filter(l => l.startsWith('alert:')).length, 2);
});

test('④ 後片付け: 「いいえ」なら何も消さない', () => {
  const sheets = {
    '取り込み': new Sheet('取り込み', [IH, ['店', '', 'u1']]),
    '仕分け': new Sheet('仕分け', [HS, mk({ title: '店', map_url: 'u', reg: '登録済' })])
  };
  const { api } = load(sheets, { answer: 'NO' });
  api.clearWorkSheets();
  assert.strictEqual(sheets['取り込み'].g.length, 2);
  assert.strictEqual(sheets['仕分け'].g[1][1], '店');
});


// ================= 写真を探す =================
const PAGE = `<html><head>
<meta property="og:image" content="/img/top.jpg?a=1&amp;b=2">
<meta name="twitter:image" content="https://cdn.example.com/tw.png">
<link rel="image_src" href="../rel/linked.jpg">
<script type="application/ld+json">{"@type":"Restaurant","image":["https://cdn.example.com/ld1.jpg",{"url":"https://cdn.example.com/ld2.jpg"}]}</script>
</head><body>
<img src="/assets/logo.png" width="300" height="80">
<img src="/small.jpg" width="40" height="40">
<img src="/photos/a.jpg" srcset="/photos/a-480.jpg 480w, /photos/a-960.jpg 960w">
<img data-src="/lazy/b.jpg" src="/placeholder.gif">
<img src="/icons/star.svg">
<img src="/photos/a-960.jpg">
</body></html>`;

test('写真: 相対URLの解決', () => {
  const { api } = load({});
  const b = 'https://shop.example.com/menu/index.html?x=1';
  assert.strictEqual(api.resolveUrl_(b, 'https://a.com/x.jpg'), 'https://a.com/x.jpg');
  assert.strictEqual(api.resolveUrl_(b, '//cdn.com/x.jpg'), 'https://cdn.com/x.jpg');
  assert.strictEqual(api.resolveUrl_(b, '/img/x.jpg'), 'https://shop.example.com/img/x.jpg');
  assert.strictEqual(api.resolveUrl_(b, 'x.jpg'), 'https://shop.example.com/menu/x.jpg');
  assert.strictEqual(api.resolveUrl_(b, '../x.jpg'), 'https://shop.example.com/x.jpg');
  assert.strictEqual(api.resolveUrl_(b, 'data:image/png;base64,AAAA'), '');
});

test('写真: ページから画像の候補を集める(og → JSON-LD → img、ロゴ・小さい画像・重複は除く)', () => {
  const { api } = load({});
  const urls = api.extractImageUrls_(PAGE, 'https://shop.example.com/menu/index.html').map(c => c.url);
  assert.deepStrictEqual(urls, [
    'https://shop.example.com/img/top.jpg?a=1&b=2',   // og:image(&amp; は戻す)
    'https://cdn.example.com/tw.png',                 // twitter:image
    'https://shop.example.com/rel/linked.jpg',        // link rel=image_src
    'https://cdn.example.com/ld1.jpg',                // JSON-LD
    'https://cdn.example.com/ld2.jpg',
    'https://shop.example.com/photos/a-960.jpg',      // srcset は一番大きいもの(重複する単独のimgは除く)
    'https://shop.example.com/lazy/b.jpg'             // data-src を優先
  ]);
});

test('写真: 候補の取得(ドライブのリンク・画像そのもの・HTTPエラー・画像なし)', () => {
  const resp = (code, headers, body) => ({ getResponseCode: () => code, getHeaders: () => headers, getContentText: () => body });
  const { api } = load({}, { fetch: u => {
    if (u.includes('image.jpg')) return resp(200, { 'Content-Type': 'image/jpeg' }, '');
    if (u.includes('forbidden')) return resp(403, {}, '');
    if (u.includes('empty')) return resp(200, { 'Content-Type': 'text/html' }, '<html></html>');
    return resp(200, { 'Content-Type': 'text/html' }, PAGE);
  } });
  assert.deepStrictEqual(api.findImageCandidates('https://drive.google.com/file/d/1AbCdEfGhIjKlMnOp/view'), [{ url: 'https://drive.google.com/thumbnail?sz=w800&id=1AbCdEfGhIjKlMnOp', source: 'drive' }]);
  assert.deepStrictEqual(api.findImageCandidates('https://x.com/image.jpg'), [{ url: 'https://x.com/image.jpg', source: 'direct' }]);
  assert.ok(api.findImageCandidates('https://shop.example.com/').length >= 5);
  assert.throws(() => api.findImageCandidates('https://x.com/forbidden'), /HTTP 403/);
  assert.throws(() => api.findImageCandidates('https://x.com/empty'), /見つかりませんでした/);
  assert.throws(() => api.findImageCandidates('ftp://x'), /http/);
});

test('写真: 選んだ画像をドライブに保存し、画像欄とstatusを更新する(置き換え/追加)', () => {
  let n = 0;
  const drive = mockDrive(() => 'FILE' + (n++));
  const blobOf = (type, size) => ({ getContentType: () => type, getBytes: () => new Array(size), setName(n) { this.name = n; }, get name() { return this._n; }, set name(v) { this._n = v; } });
  const fetch = (u) => {
    if (u.includes('ok')) return { getResponseCode: () => 200, getBlob: () => blobOf('image/jpeg', 20000) };
    if (u.includes('tiny')) return { getResponseCode: () => 200, getBlob: () => blobOf('image/png', 100) };
    if (u.includes('html')) return { getResponseCode: () => 200, getBlob: () => blobOf('text/html', 20000) };
    return { getResponseCode: () => 404, getBlob: () => blobOf('', 0) };
  };
  const sort = new Sheet('仕分け', [HS, mk({ type: 'eat_out', title: '写真なし店', img: '写真なし', map_url: fid('p1'), status: '失敗:場所を特定できず' })]);
  const { api } = load({ '仕分け': sort }, { fetch, drive });
  const r = api.saveSelectedImages('仕分け', 2, ['https://x.com/ok1.jpg', 'https://x.com/tiny.png', 'https://x.com/html', 'https://x.com/missing', 'ftp://bad'], 'replace');
  assert.strictEqual(r.saved, 1);
  assert.strictEqual(r.failed.length, 3);
  assert.strictEqual(sort.g[1][2], 'https://drive.google.com/thumbnail?sz=w800&id=FILE0');
  assert.strictEqual(sort.g[1][11], '成功(写真を手動で追加)'); // 「失敗」で始まらない → ③で消されない
  assert.strictEqual(drive.folderOf(drive.files[0]), 'えらんで_写真/eat_out', '行のtypeのフォルダに保存');
  // 追加モード
  const r2 = api.saveSelectedImages('仕分け', 2, ['https://x.com/ok2.jpg'], 'append');
  assert.strictEqual(sort.g[1][2].split(',').length, 2);
  assert.strictEqual(r2.saved, 1);
  // 不正な入力
  assert.throws(() => api.saveSelectedImages('別シート', 2, ['https://x.com/ok.jpg'], 'replace'), /シート/);
  assert.throws(() => api.saveSelectedImages('仕分け', 1, ['https://x.com/ok.jpg'], 'replace'), /行/);
  assert.throws(() => api.saveSelectedImages('仕分け', 2, [], 'replace'), /選ばれていません/);
});

test('写真: 選択画面を開く(対象の行の情報が入る・画面のスクリプトが構文として正しい)', () => {
  const main = new Sheet('シート1', [H, mk({ type: 'go_out', title: '</script>危ない"名前', website: 'https://shop.example.com/', img: '写真なし' })]);
  const { api, log } = load({ 'シート1': main }, { active: { sheet: 'シート1', row: 2 } });
  api.openPhotoPicker();
  assert.ok(log.includes('dialog:写真を探す'));
  const html = log.html;
  assert.ok(!/<\/script>危ない/.test(html), 'タイトル内の </script> でHTMLが壊れないこと');
  const script = html.match(/<script>([\s\S]*)<\/script>/)[1];
  new Function('document', 'google', script); // 構文チェック(実行はしない)
  assert.ok(html.includes('"hasPhoto":false'));
  // 対象外のシート・見出し行
  const { api: api2, log: log2 } = load({ '取り込み': new Sheet('取り込み', [IH]) }, { active: { sheet: '取り込み', row: 2 } });
  api2.openPhotoPicker();
  assert.ok(log2.some(l => l.startsWith('alert:')) && !log2.some(l => l.startsWith('dialog:')));
});


// ================= メモ+コメント =================
test('メモ+コメント: 取り込みでは「メモ / コメント」でつなげる', () => {
  const { api } = load({});
  assert.strictEqual(api.joinComment_('淡麗系', '行列あり'), '淡麗系 / 行列あり');
  assert.strictEqual(api.joinComment_('淡麗系', ''), '淡麗系');
  assert.strictEqual(api.joinComment_('', '行列あり'), '行列あり');
  assert.strictEqual(api.joinComment_('同じ', '同じ'), '同じ');

  const main = new Sheet('シート1', [H]);
  const imp = new Sheet('取り込み', [IH, ['店A', 'メモA', fid('a1'), 'タグ', 'コメントA'], ['店B', '', fid('b1'), '', 'コメントB']]);
  const sheets = { 'シート1': main, '取り込み': imp };
  load(sheets).api.importSavedList();
  assert.deepStrictEqual(sheets['仕分け'].g.slice(1).map(r => r[4]), ['メモA / コメントA', 'コメントB']);
});

test('コメント補完: 「メモだけ」になっている行を直し、手で直した行・他の行は触らない', () => {
  const imp = new Sheet('取り込み', [IH,
    ['店A', 'メモA', fid('a1'), '', 'コメントA', '取込済'],
    ['店B', 'メモB', fid('b1'), '', 'コメントB', '取込済'],
    ['店C', 'メモC', fid('c1'), '', '', '取込済'],          // コメントなし → 対象外
    ['店D', 'メモD', fid('d1'), '', 'コメントD', '取込済']]);  // シート1側
  const sort = new Sheet('仕分け', [HS,
    mk({ title: '店A', comment: 'メモA', map_url: fid('a1') }),           // 補完される
    mk({ title: '店B', comment: '自分で書き換えた', map_url: fid('b1') }), // 触らない
    mk({ title: '店C', comment: 'メモC', map_url: fid('c1') })]);        // 触らない
  const main = new Sheet('シート1', [H, mk({ type: 'eat_out', title: '店D', comment: 'メモD', img: 'https://i', map_url: fid('d1') })]);
  const { api } = load({ '取り込み': imp, '仕分け': sort, 'シート1': main });
  api.restoreCommentsFromImport();
  assert.strictEqual(sort.g[1][4], 'メモA / コメントA');
  assert.strictEqual(sort.g[2][4], '自分で書き換えた');
  assert.strictEqual(sort.g[3][4], 'メモC');
  assert.strictEqual(main.g[1][4], 'メモD / コメントD');
  // 2回目は何も変わらない
  api.restoreCommentsFromImport();
  assert.strictEqual(sort.g[1][4], 'メモA / コメントA');
});

// ================= Googleの写真URL → ドライブ移行 =================
test('写真移行: lh3のURLをドライブに保存して置き換え、消えたURLは外し、一時エラーは残す', () => {
  const G = (n) => `https://lh3.googleusercontent.com/grass-cs/${n}=s1600-w800`;
  const big = (ct) => ({ getContentType: () => ct, getBytes: () => new Array(20000), setName(n) { this.name = n; } });
  const fetch = (u) => {
    if (u.includes('/ok')) return { getResponseCode: () => 200, getBlob: () => big('image/jpeg') };
    if (u.includes('/gone')) return { getResponseCode: () => 400 };
    if (u.includes('/busy')) return { getResponseCode: () => 503 };
    return { getResponseCode: () => 200, getBlob: () => big('image/jpeg') };
  };
  let n = 0;
  const drive = mockDrive(() => 'F' + (n++));
  const files = drive.files;
  const main = new Sheet('シート1', [H,
    mk({ type: 'go_out', title: 'A', img: [G('ok1'), G('gone1'), 'https://drive.google.com/thumbnail?sz=w800&id=KEEP', G('ok2')].join(','), status: '成功' }), // 1,2,4番目だけ対象
    mk({ type: 'go_out', title: 'B', img: [G('gone2'), G('gone3')].join(','), status: '成功' }),                                                           // 全部消えた
    mk({ type: 'go_out', title: 'C', img: G('busy1'), status: '成功' }),                                                                                  // 一時エラー → そのまま
    mk({ type: 'go_out', title: 'D', img: 'https://example.com/x.jpg', status: '成功' }),                                                                 // 対象外
    mk({ type: 'go_out', title: 'E', img: '写真なし', status: '成功(写真なし)' })]);
  const sort = new Sheet('仕分け', [HS, mk({ title: 'F', img: G('ok3'), status: '成功' })]);
  const { api, log } = load({ 'シート1': main, '仕分け': sort }, { fetch, drive });
  api.migratePhotosToDrive();
  assert.strictEqual(main.g[1][2], 'https://drive.google.com/thumbnail?sz=w800&id=F0,https://drive.google.com/thumbnail?sz=w800&id=KEEP,https://drive.google.com/thumbnail?sz=w800&id=F1');
  assert.strictEqual(main.g[2][2], '写真なし');
  assert.strictEqual(main.g[2][11], '成功(写真なし)');
  assert.strictEqual(main.g[3][2], G('busy1'));
  assert.strictEqual(main.g[4][2], 'https://example.com/x.jpg');
  assert.strictEqual(main.g[5][2], '写真なし');
  assert.strictEqual(sort.g[1][2], 'https://drive.google.com/thumbnail?sz=w800&id=F2');
  assert.strictEqual(files.length, 3);
  assert.deepStrictEqual(files.map(drive.folderOf), ['えらんで_写真/go_out', 'えらんで_写真/go_out', 'えらんで_写真'], 'typeのフォルダ(typeが空の仕分けの行は直下)');
  assert.ok(log.some(l => l.startsWith('msg:移行 3枚 / 消えていた 3枚 / 一時エラー 1枚 / 残り 1行')), log.join('|'));
});

test('写真移行: ドライブの容量不足・1日の上限は見分けて即停止(元のURLは残る・続き実行は作らない)', () => {
  const G = (n) => `https://lh3.googleusercontent.com/grass-cs/${n}=s1600-w800`;
  const blob = () => ({ getContentType: () => 'image/jpeg', getBytes: () => new Array(20000), setName() {} });
  const fetch = () => ({ getResponseCode: () => 200, getBlob: blob });
  for (const [errMsg, expect] of [['Exception: Not enough storage space', 'ドライブの容量が足りません'], ['Service invoked too many times for one day: drive.', '1日の上限']]) {
    let made = 0, triggers = 0;
    const drive = mockDrive(() => { if (made++ >= 1) throw new Error(errMsg); return 'OKF'; });
    const main = new Sheet('シート1', [H,
      mk({ type: 'go_out', title: 'A', img: G('a') + ',' + G('b'), status: '成功' }),
      mk({ type: 'go_out', title: 'B', img: G('c'), status: '成功' })]);
    const { api, log } = load({ 'シート1': main }, { fetch, drive, hooks: null });
    api.migratePhotosToDrive();
    assert.strictEqual(main.g[1][2], 'https://drive.google.com/thumbnail?sz=w800&id=OKF,' + G('b'), '1枚目だけ置き換わり、失敗した分は元のURLのまま');
    assert.strictEqual(main.g[2][2], G('c'), '以降の行は触らない');
    assert.ok(log.some(l => l.startsWith('msg:') && l.includes(expect)), log.join('|'));
  }
});

test('新規取得: Places の写真をその場でドライブに保存(失敗したらGoogleのURLにフォールバック)', () => {
  const big = () => ({ getContentType: () => 'image/jpeg', getBytes: () => new Array(20000), setName() {} });
  const fetchFor = (failImage) => (u) => {
    const js = (o) => ({ getResponseCode: () => 200, getContentText: () => JSON.stringify(o), getHeaders: () => ({}) });
    if (u.includes('/nearbysearch/') || u.includes('/textsearch/')) return js({ status: 'OK', results: [{ place_id: 'P1', name: '公園', geometry: { location: { lat: 35, lng: 139 } } }] });
    if (u.includes('/details/')) return js({ status: 'OK', result: { name: '公園', types: ['park'], formatted_address: '日本、神奈川県横浜市中区1-1', geometry: { location: { lat: 35, lng: 139 } },
      photos: [{ photo_reference: 'R1' }, { photo_reference: 'R2' }, { photo_reference: 'R3' }] } });
    if (u.includes('/place/photo')) { const n = u.match(/photoreference=(\w+)/)[1]; return { getResponseCode: () => 302, getHeaders: () => ({ Location: 'https://lh3.googleusercontent.com/grass-cs/' + n + '=s1600-w800' }) }; }
    if (u.includes('googleusercontent.com')) return failImage && u.includes('R2') ? { getResponseCode: () => 503 } : { getResponseCode: () => 200, getBlob: big };
    return js({});
  };
  const run = (failImage) => {
    let n = 0;
    const drive = mockDrive(() => 'D' + (n++));
    const main = new Sheet('シート1', [H, mk({ type: 'go_out', title: '公園', map_url: 'https://www.google.com/maps/place/x/@35,139,15z' })]);
    const { api } = load({ 'シート1': main }, { fetch: fetchFor(failImage), drive });
    api.fetchPlaceData();
    return { img: main.g[1][2], status: main.g[1][11], files: drive.files.map(drive.folderOf) };
  };
  const ok = run(false);
  assert.strictEqual(ok.img, 'https://drive.google.com/thumbnail?sz=w800&id=D0,https://drive.google.com/thumbnail?sz=w800&id=D1,https://drive.google.com/thumbnail?sz=w800&id=D2');
  assert.strictEqual(ok.status, '成功');
  assert.deepStrictEqual(ok.files, ['えらんで_写真/go_out', 'えらんで_写真/go_out', 'えらんで_写真/go_out']);
  // 2枚目の保存に失敗 → その1枚だけGoogleのURLのまま(あとで移行メニューで拾える)
  const part = run(true);
  assert.strictEqual(part.img, 'https://drive.google.com/thumbnail?sz=w800&id=D0,https://lh3.googleusercontent.com/grass-cs/R2=s1600-w800,https://drive.google.com/thumbnail?sz=w800&id=D1');
});

test('写真移行: トリガー(画面なし)実行でも動く・開始時に保険のトリガーを予約する', () => {
  const G = 'https://lh3.googleusercontent.com/grass-cs/ok1=s1600-w800';
  const blob = () => ({ getContentType: () => 'image/jpeg', getBytes: () => new Array(20000), setName() {} });
  const drive = mockDrive(() => 'BG1');
  const main = new Sheet('シート1', [H, mk({ type: 'go_out', title: 'A', img: G, status: '成功' })]);
  const { api, log } = load({ 'シート1': main }, { fetch: () => ({ getResponseCode: () => 200, getBlob: blob }), drive, noUi: true });
  api.migratePhotosToDrive(true); // migratePhotosContinue と同じ呼び方
  assert.strictEqual(main.g[1][2], 'https://drive.google.com/thumbnail?sz=w800&id=BG1');
  assert.ok(log.includes('trigger:migratePhotosContinue:480000'), '開始時に保険のトリガーを予約: ' + log.join('|'));
  assert.ok(!log.some(l => l.endsWith(':60000')), '終わったので1分後の続きは作らない');
});

test('写真移行: 対象がなければ何もしない', () => {
  const main = new Sheet('シート1', [H, mk({ type: 'go_out', title: 'A', img: 'https://drive.google.com/thumbnail?sz=w800&id=X', status: '成功' })]);
  const { api, log } = load({ 'シート1': main }, {});
  api.migratePhotosToDrive();
  assert.ok(log.some(l => l.includes('移行する写真')));
  assert.strictEqual(main.g[1][2], 'https://drive.google.com/thumbnail?sz=w800&id=X');
});

// ================= 写真をタブ別フォルダに整理 =================
// えらんで_写真(直下に古い写真)・フォームのアップロード先・マイドライブ直下・他の人のファイル が混ざった状態を作る
function organizeFixture() {
  const drive = mockDrive();
  const root = drive.mkFolder('えらんで_写真', drive.myDrive);
  const form = drive.mkFolder('写真 (File responses)', drive.myDrive);
  const goOut = drive.mkFolder('go_out', root);                         // 一部だけ整理済み
  const f = (id, parent, extra) => drive.addFile(Object.assign({ id, name: id + '.jpg' }, extra || {}), parent);
  f('A1_0123456789', root); f('A2_0123456789', root); f('A3_0123456789', goOut);                       // go_out の行(A3は整理済み)
  f('B1_0123456789', form);                                                       // eat の行(フォームから)
  f('C1_0123456789', drive.myDrive);                                              // lunch の行(マイドライブ直下にある)
  f('U1_0123456789', root); f('U2_0123456789', form);                                        // どの行からも使われていない
  f('U3_0123456789', drive.myDrive);                                              // 使われていないが、マイドライブ直下なので触らない
  f('DOC_0123456789', form, { mime: 'application/pdf' });                         // 画像でないので触らない
  f('OTHER_0123456789', form, { owner: 'someone' });                              // 他の人の画像(参照あり)
  f('S1_0123456789', root);                                                       // 仕分けの type が空の行
  f('S2_0123456789', root);                                                       // 仕分けの eat_out の行(シート1では type 空)
  const shared = drive.mkFolder('家族のアルバム(共有)', drive.myDrive); shared.owner = 'someone';
  f('P1_0123456789', shared); f('P2_0123456789', shared);                        // 他の人のフォルダ: P1は使われている(移す)・P2は未使用でも触らない
  const main = new Sheet('シート1', [H,
    mk({ type: 'go_out', title: 'あ', img: [thumb('A1_0123456789'), thumb('A2_0123456789'), thumb('A3_0123456789')].join(',') }),
    mk({ type: 'eat', title: 'い', img: 'https://drive.google.com/open?id=B1_0123456789' }),
    mk({ type: 'lunch', title: 'う', img: thumb('C1_0123456789') + ',https://example.com/x.jpg' }),
    mk({ type: 'eat', title: 'え', img: thumb('A1_0123456789') }),                 // 同じ画像 → 最初の go_out
    mk({ type: 'eat_out', title: 'お', img: thumb('OTHER_0123456789') + ',' + thumb('GONE_0123456789') }),
    mk({ type: '', title: 'か', img: thumb('S2_0123456789') }),
    mk({ type: 'other', title: 'け', img: thumb('P1_0123456789') })]);
  const sort = new Sheet('仕分け', [HS,
    mk({ type: '', title: 'き', img: thumb('S1_0123456789') }),
    mk({ type: 'eat_out', title: 'く', img: thumb('S2_0123456789') })]);
  return { drive, main, sort, byId: (id) => drive.folderOf(drive.files.find(x => x.id === id)) };
}

test('写真の整理: 確認画面で「いいえ」なら何も動かさず、フォルダも作らない', () => {
  const fx = organizeFixture();
  const before = fx.drive.files.map(fx.drive.folderOf);
  const nFolders = fx.drive.folders.length;
  const { api, log } = load({ 'シート1': fx.main, '仕分け': fx.sort }, { drive: fx.drive, answer: 'NO' });
  api.organizePhotosByType();
  assert.deepStrictEqual(fx.drive.files.map(fx.drive.folderOf), before);
  assert.strictEqual(fx.drive.folders.length, nFolders);
  const body = log.find(l => l.startsWith('alertBody:'));
  assert.ok(body.includes('go_out 2枚 / eat_out 1枚 / eat 1枚 / lunch 1枚 / other 1枚'), body);
  assert.ok(body.includes('【未使用へ移動】2枚'), body);
  assert.ok(body.includes('えらんで_写真: 1枚') && body.includes('写真 (File responses): 1枚'), body);
  assert.ok(body.includes('すでに正しい場所 1枚 / typeが空の行の画像 1枚 / 自分のファイルでない 1枚 / 見つからない・ゴミ箱 1枚'), body);
});

test('写真の整理: 「はい」でタブ別・未使用へ移し、シートは書き換えない', () => {
  const fx = organizeFixture();
  const imgs = fx.main.g.map(r => r[2]).concat(fx.sort.g.map(r => r[2]));
  const { api, log } = load({ 'シート1': fx.main, '仕分け': fx.sort }, { drive: fx.drive, answer: 'YES' });
  api.organizePhotosByType();
  const want = {
    'A1_0123456789': 'えらんで_写真/go_out', 'A2_0123456789': 'えらんで_写真/go_out', 'A3_0123456789': 'えらんで_写真/go_out',
    'B1_0123456789': 'えらんで_写真/eat', 'C1_0123456789': 'えらんで_写真/lunch', 'S2_0123456789': 'えらんで_写真/eat_out',
    'U1_0123456789': 'えらんで_写真/未使用', 'U2_0123456789': 'えらんで_写真/未使用',
    'P1_0123456789': 'えらんで_写真/other', 'P2_0123456789': '家族のアルバム(共有)',
    'U3_0123456789': 'マイドライブ', 'DOC_0123456789': '写真 (File responses)', 'OTHER_0123456789': '写真 (File responses)', 'S1_0123456789': 'えらんで_写真'
  };
  for (const id of Object.keys(want)) assert.strictEqual(fx.byId(id), want[id], id);
  assert.deepStrictEqual(fx.main.g.map(r => r[2]).concat(fx.sort.g.map(r => r[2])), imgs, 'シートは変えない');
  assert.ok(log.some(l => l.startsWith('msg:移動 8枚 / 移動できなかった 0枚 / 残り 0枚')), log.join('|'));
  assert.ok(!log.some(l => l.endsWith(':60000')), '終わったので続き実行は作らない');
  // 2回目は何もしない。整理済みの画像は1枚ずつ問い合わせない(6分を超えないように)
  let lookups = 0;
  const orig = fx.drive.getFileById;
  fx.drive.getFileById = (id) => { lookups++; return orig(id); };
  const { api: api2, log: log2 } = load({ 'シート1': fx.main, '仕分け': fx.sort }, { drive: fx.drive });
  api2.organizePhotosByType();
  assert.ok(log2.some(l => l.startsWith('alertBody:移動するものはありませんでした(整理は完了しています)')), log2.join('|'));
  assert.ok(lookups <= 2, '問い合わせはえらんで_写真の外の画像だけ(他人の画像・消えた画像): ' + lookups);
});

test('写真の整理: 計画の時間を過ぎたら途中で打ち切り、未使用の判定はしない', () => {
  const fx = organizeFixture();
  const { api } = load({ 'シート1': fx.main, '仕分け': fx.sort }, { drive: fx.drive });
  const plan = api.buildOrganizePlan_(Date.now() - 1);
  assert.strictEqual(plan.partial, true);
  assert.ok(!plan.moves.some(m => m.to === '未使用'), '使われている画像を調べ終わる前に未使用を決めない');
  const full = api.buildOrganizePlan_(Date.now() + 60000);
  assert.strictEqual(full.partial, false);
  assert.strictEqual(full.moves.filter(m => m.to === '未使用').length, 2);
});

test('写真の整理: 移動に失敗したものは数えて、他は続ける', () => {
  const fx = organizeFixture();
  fx.drive.files.find(x => x.id === 'A2_0123456789').failMove = true;
  const { api, log } = load({ 'シート1': fx.main, '仕分け': fx.sort }, { drive: fx.drive });
  const original = console.error; console.error = () => {};
  try { api.organizePhotosByType(); } finally { console.error = original; }
  assert.strictEqual(fx.byId('A2_0123456789'), 'えらんで_写真');
  assert.strictEqual(fx.byId('B1_0123456789'), 'えらんで_写真/eat');
  assert.ok(log.some(l => l.startsWith('msg:移動 7枚 / 移動できなかった 1枚')), log.join('|'));
});

test('写真の整理: 確認画面を待つ間にシートで使われ始めた画像は「未使用」へ動かさない', () => {
  const fx = organizeFixture();
  const { api, log } = load({ 'シート1': fx.main, '仕分け': fx.sort }, { drive: fx.drive });
  // 確認画面の間に U1 がシートに追加されたことにする
  const origLog = log.push.bind(log);
  log.push = (x) => { if (String(x).startsWith('alertBody:')) fx.main.g.push(mk({ type: '', title: 'こ', img: thumb('U1_0123456789') })); return origLog(x); };
  api.organizePhotosByType();
  assert.strictEqual(fx.byId('U1_0123456789'), 'えらんで_写真');
  assert.strictEqual(fx.byId('U2_0123456789'), 'えらんで_写真/未使用');
  assert.ok(log.some(l => l.includes('使われ始めたので未使用へ動かさなかった 1枚')), log.join('|'));
});

test('写真の整理: ③の登録・フォーム送信でも、画像をtypeのフォルダへ移す', () => {
  const drive = mockDrive();
  const root = drive.mkFolder('えらんで_写真', drive.myDrive);
  const form = drive.mkFolder('写真 (File responses)', drive.myDrive);
  drive.addFile({ id: 'R1_0123456789', name: 'r1.jpg' }, root);
  drive.addFile({ id: 'FM1_0123456789', name: 'fm1.jpg' }, form);
  const main = new Sheet('シート1', [H]);
  const sort = new Sheet('仕分け', [HS, mk({ type: 'go_out', title: '新しい公園', img: thumb('R1_0123456789'), map_url: fid('r1'), status: '成功', lat: 35, lng: 139 })]);
  const { api } = load({ 'シート1': main, '仕分け': sort }, { drive });
  api.registerFromSorting();
  assert.strictEqual(sort.g[1][14], '登録済');
  assert.strictEqual(drive.folderOf(drive.files.find(x => x.id === 'R1_0123456789')), 'えらんで_写真/go_out');

  api.onFormSubmit({ namedValues: { '種類': ['🍱 昼食'], 'なまえ': ['おにぎり'], '写真': ['https://drive.google.com/open?id=FM1_0123456789'] } });
  assert.strictEqual(main.g[main.g.length - 1][2], thumb('FM1_0123456789'));
  assert.strictEqual(drive.folderOf(drive.files.find(x => x.id === 'FM1_0123456789')), 'えらんで_写真/lunch');
});

// ================= 自動取得のエラー処理 =================
function geocodeRun(geocodeStatus) {
  const place = 'https://www.google.com/maps/place/n/data=!3d35.4!4d139.6';
  const main = new Sheet('シート1', [H,
    mk({ type: 'go_out', title: '見つからない店A', map_url: place }),
    mk({ type: 'go_out', title: '見つからない店B', map_url: place })]);
  const json = (o) => ({ getContentText: () => JSON.stringify(o), getHeaders: () => ({}) });
  const fetch = (u) => json(u.includes('/geocode/') ? { status: geocodeStatus, results: [] } : { status: 'ZERO_RESULTS', results: [] });
  const { api } = load({ 'シート1': main }, { fetch });
  const original = console.error;
  console.error = () => {};
  try { api.fetchPlaceData(true); } finally { console.error = original; }
  return main.g.slice(1).map(r => r[11]);
}

test('自動取得: Geocodingが未許可でも止めず、次の行も処理する', () => {
  assert.deepStrictEqual(geocodeRun('REQUEST_DENIED'), ['失敗:場所を特定できず', '失敗:場所を特定できず']);
});

test('自動取得: Geocodingの上限超過では処理を止める', () => {
  assert.deepStrictEqual(geocodeRun('OVER_QUERY_LIMIT'), ['', '']);
});

console.log(`\n${passed} tests passed`);
