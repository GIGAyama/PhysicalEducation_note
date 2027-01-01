// 体育ノートの、画面とサーバーの約束を確かめる（Google の部品だけを偽物にして、本物の code.gs を動かす）。
//   node scripts/test-app.mjs
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const read = (name) => fs.readFileSync(new URL('../' + name, import.meta.url), 'utf8');
const code = read('code.gs'); const js = read('js.html'); const page = read('index.html');

// ---- 偽のスプレッドシート。持ち主と、共有してもらった人だけが開ける ----
const teacher = 'teacher@example.com', aoi = 'aoi@example.com', banri = 'banri@example.com', newcomer = 'new@example.com';
const sharedWith = new Set([aoi, banri]);
const properties = new Map(); const books = new Map(); let me = '';
const cosmetic = (api) => new Proxy(api, { get: (t, k) => (k in t ? t[k] : () => cosmetic(api)) }); // 太字などは何もしない
const newSheet = () => {
  const rows = [];
  const lastCol = () => rows.reduce((max, r) => Math.max(max, r.length), 0);
  const range = (row, col, h = 1, w = 1) => cosmetic({
    getValues: () => Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => (rows[row - 1 + i] || [])[col - 1 + j] ?? '')),
    setValue: (v) => { while (rows.length < row) rows.push([]); rows[row - 1][col - 1] = v; },
  });
  return cosmetic({ getLastRow: () => rows.length, getLastColumn: lastCol, appendRow: (r) => { rows.push([...r]); }, getRange: range, getDataRange: () => range(1, 1, Math.max(1, rows.length), Math.max(1, lastCol())) });
};
const createBook = () => {
  const id = 'book' + (books.size + 1); const sheets = new Map(); const owner = me;
  const api = { getId: () => id, getUrl: () => 'https://example.com/' + id, getSheetByName: (n) => sheets.get(n) || null, insertSheet: (n) => { sheets.set(n, newSheet()); return sheets.get(n); }, deleteSheet() {} };
  books.set(id, { api, owner }); return api;
};
const two = (n) => String(n).padStart(2, '0');
const server = vm.createContext({
  PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => properties.get(k) ?? null, setProperty: (k, v) => { properties.set(k, v); } }) },
  Session: { getActiveUser: () => ({ getEmail: () => me }), getScriptTimeZone: () => 'Asia/Tokyo' },
  SpreadsheetApp: {
    create: createBook,
    openById: (id) => { const b = books.get(id); if (!b || (me !== b.owner && !sharedWith.has(me))) throw new Error('You do not have permission to access the requested document.'); return b.api; },
  },
  DriveApp: { createFolder: () => ({ getId: () => 'folder' }) },
  ScriptApp: { getService: () => ({ getUrl: () => '' }) },
  Logger: { log() {} },
  Utilities: { formatDate: (d, _tz, f) => f.replace('yyyy', d.getFullYear()).replace('MM', two(d.getMonth() + 1)).replace('dd', two(d.getDate())) },
});
vm.runInContext(code, server, { filename: 'code.gs' });
const as = (email, fn) => { me = email; return fn(server); };
// 別の vm で作られた配列は、型がちがうと見なされる。JSON を通して同じ形にする（本物の google.script.run も同じ）
const plain = (v) => JSON.parse(JSON.stringify(v));

as(teacher, (s) => assert.equal(s.initializeSetup().success, true));
const roster = books.get(properties.get('SPREADSHEET_ID')).api.getSheetByName('名簿');
[[aoi, 1, 'あおい', 'student'], [banri, 2, 'ばんり', 'student'], [newcomer, 3, 'ちはる', 'student']].forEach((r) => roster.appendRow(r));

// ---- 1. 画面が読む欄は、どれも実際にある ----
// 無い欄を読むと、ボタンを押しても何も起きない（サンクスカードは、これで送れなくなっていた）
const fields = new Set([...page.matchAll(/\bid="([^"]+)"/g)].map((m) => m[1]));
const wanted = [...js.matchAll(/getElementById\(\s*(['"`])([^'"`$]+)\1\s*\)/g)].map((m) => m[2]);
const sends = [...js.matchAll(/^\s*submitLog\(([^)]*)\);/gm)].map((m) => m[1].split(',').map((x) => x.trim()));
for (const [, , , form, alert] of sends) wanted.push(form.slice(1, -1), ...(alert === 'null' ? [] : [alert.slice(1, -1)]));
assert.ok(wanted.length > 30, '画面の欄を読みとれていない');
assert.deepEqual([...new Set(wanted)].filter((id) => !fields.has(id)), [], 'js.html が、index.html に無い欄を読んでいる');

// ---- 2. 画面が付ける記録の名前を、サーバーが知っている ----
const types = sends.map(([type]) => type.slice(1, -1));
assert.equal(types.length, 3);
const [goal, reflect, card] = types;
as(aoi, (s) => s.saveLog(aoi, goal, 'する', '', '', 'マット', 'U-1', '1'));
as(aoi, (s) => s.saveLog(aoi, reflect, '見る', 'こしを高くした', '', 'マット', 'U-1', '1'));
as(aoi, (s) => s.saveLog(aoi, card, '支える', 'ありがとう', banri, 'マット', 'U-1', '1'));
const sender = plain(as(aoi, (s) => s.getStudentData(aoi)));
assert.deepEqual([sender.hasTodayGoal, sender.hasTodayReflect], [true, true], '目標と振り返りが「入力ずみ」にならない');
assert.deepEqual(sender.radarData, [0, 1, 1, 0], 'カードは、自分の観点のグラフに数えない');
assert.deepEqual(plain(as(banri, (s) => s.getStudentData(banri))).receivedThanks.map((c) => [c.senderName, c.comment]), [['あおい', 'ありがとう']], 'カードが相手に届かない');
assert.equal(as(teacher, (s) => s.getStudentDetailForTeacher(banri)).receivedThanks.length, 1, 'カードが先生の個人カルテに出ない');

// ---- 3. 共有してもらっていない子が開いても、学級の記録の置き場所は変わらない ----
const before = properties.get('SPREADSHEET_ID');
assert.throws(() => as(newcomer, (s) => s.getUserInfo()), /共有/, '先生が何を直せばよいかが出ない');
assert.deepEqual([properties.get('SPREADSHEET_ID'), books.size], [before, 1], '記録の置き場所が、開いた子の空の表に変わった');
assert.equal(as(teacher, (s) => s.getTeacherData()).students.length, 3);

// ---- 4. 公開アドレスの一番上を開いた人は、案内のページへ送られる ----
// index.html は GAS の型紙なので、GitHub Pages からそのまま開くと、飾りも動きも無い画面が出る。
// ⚠️ 送る 1 行が囲みの外に出ると、GAS の画面まで送られて、だれもアプリを開けなくなる。
const onGas = page.replace(/<\? if \(false\) \{ \?>.*?<\? \} \?>/, '');
assert.match(page, /location\.replace\('about\.html'\)/, '案内のページへ送る 1 行が無い');
assert.ok(fs.existsSync(new URL('../about.html', import.meta.url)), '送り先の about.html が無い');
assert.doesNotMatch(onGas, /location\.replace/, 'GAS の画面まで、案内のページへ送られてしまう');

console.log('体育ノートのテスト: ok');
