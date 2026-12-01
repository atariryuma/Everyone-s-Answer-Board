/**
 * 2026-12-02: 公開授業 (2026-11-25) のあとに直すとした信頼性の候補の回帰テスト。
 *   候補 3 (二重の追記) と 6 (記録の取り損ね) は lesson.nativeMode.test.cjs の授業の器で確かめる。
 * データはすべてダミー (example.com のメール)。
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { gasResponseStubs } = require('./_helpers.cjs');

const src = (name) => fs.readFileSync(path.resolve(__dirname, '../src', name), 'utf8');
const quiet = { log: () => {}, warn: () => {}, error: () => {} };

function load(files, globals) {
  const context = { console: quiet, URL, ...gasResponseStubs(), ...globals };
  vm.createContext(context);
  for (const f of files) vm.runInContext(src(f), context, { filename: f });
  return context;
}

// ---------------------------------------------------------------- 候補 5 (DataService.js)
test('候補 5: 回答の削除は、行を消したことを確定してから「行の並び」の lock を放す', () => {
  const events = [];
  const data = [['タイムスタンプ', 'メールアドレス'], [new Date('2026-05-01T00:00:00Z'), 'child1@example.com']];
  const sheet = {
    getName: () => 'Sheet1', getParent: () => ({ getId: () => 'ss-1' }),
    getLastRow: () => data.length, getLastColumn: () => 2,
    getRange: (row, col, nr, nc) => ({ getValues: () => data.slice(row - 1, row - 1 + nr).map((r) => r.slice(col - 1, col - 1 + nc)) }),
    deleteRows: (start) => { events.push('delete'); data.splice(start - 1, 1); }
  };
  const ctx = load(['DataService.js'], {
    getCurrentEmail: () => 'teacher@example.com',
    findUserById_: () => ({ userId: 'u1', userEmail: 'teacher@example.com' }),
    isAdministrator: () => false,
    getUserConfig: () => ({ success: true, config: { spreadsheetId: 'ss-1', sheetName: 'Sheet1' } }),
    openSpreadsheet: () => ({ spreadsheet: { getSheetByName: () => sheet } }),
    getSheetInfo: () => ({ lastCol: 2 }),
    invalidateSheetRowCountCache_: () => {},
    answerSheetStructLockKey_: () => 'struct',
    acquireCacheLock_: () => 'tok',
    releaseCacheLock_: () => events.push('release'),
    SpreadsheetApp: { flush: () => events.push('flush') },
    CacheService: { getScriptCache: () => ({ get: () => null, put() {}, remove() {} }) },
    Utilities: { sleep: () => {} }
  });
  const res = ctx.deleteAnswerRow('u1', 2);
  assert.equal(res.success, true, JSON.stringify(res));
  assert.deepEqual(events, ['delete', 'flush', 'release'],
    '確定前に放すと、待っていた置き直しが削除前の行番号で別の児童の行を上書きしうる');
});

// ---------------------------------------------------------------- 候補 4 (ConfigService.js)
function loadConfigContext(persistedConfig, lessons = {}) {
  let saved = null;
  const user = { userId: 'u1', userEmail: 'teacher@example.com', configJson: JSON.stringify(persistedConfig) };
  const ctx = load(['ConfigService.js'], {
    CacheService: { getScriptCache: () => ({ removeAll() {}, remove() {}, get: () => null, put() {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null, setProperty() {} }) },
    SYSTEM_LIMITS: { DEFAULT_PAGE_SIZE: 20, MAX_PAGE_SIZE: 100, CONFIG_JSON_MAX_CHARS: 32768, RADIX_DECIMAL: 10 },
    DEFAULT_DISPLAY_SETTINGS: { showNames: false, showReactions: true, theme: 'default', pageSize: 20 },
    Utilities: { getUuid: () => 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee' },
    logError_: () => {},
    getCachedProperty_: () => null,
    getCurrentEmail: () => 'teacher@example.com',
    isAdministrator: () => false,
    findUserById_: () => user,
    validateConfigUserId: () => true,
    validateConfig: (cfg) => ({ isValid: true, errors: [], warnings: [], sanitized: { ...cfg } }),
    updateUser_: (_id, patch) => { saved = patch.configJson; return { success: true }; },
    __findLessonByIdCached_: (id) => (lessons[id] ? { lesson: lessons[id] } : { notFound: true })
  });
  return { ctx, saved: () => (saved ? JSON.parse(saved) : null) };
}

// 管理パネルの画面が送る形 (getConfig): シート・列・表示だけ。授業の印は持っていない。
const PANEL_CONFIG = { spreadsheetId: 'ss-1', sheetName: '授業｜1 考える', columnMapping: { answer: 4 }, displaySettings: { showNames: false } };

test('候補 4: 授業を終えたあとの管理パネルの保存は、授業の印 (activeLessonId) を消さない', () => {
  const persisted = { ...PANEL_CONFIG, activeLessonId: 'L1', currentLessonStartedAt: '2026-12-01T00:00:00.000Z' };
  const { ctx, saved } = loadConfigContext(persisted, { L1: { state: 'completed' } });
  const res = ctx.saveUserConfig_('u1', { ...PANEL_CONFIG, displaySettings: { showNames: true } }, { isDraft: true, clientSave: true });
  assert.equal(res.success, true, JSON.stringify(res));
  assert.equal(saved().activeLessonId, 'L1',
    '消えると、終えた授業の回答を児童に隠す働き (12-01 の直し) が外れる');
  assert.equal(saved().currentLessonStartedAt, '2026-12-01T00:00:00.000Z');
  assert.equal(saved().displaySettings.showNames, true, '先生が変えた項目は保存する');
});

test('候補 4: 画面から授業の印を書き換えることはできない (印はサーバだけが書く)', () => {
  const { ctx, saved } = loadConfigContext({ ...PANEL_CONFIG }, {});
  const res = ctx.saveUserConfig_('u1', { ...PANEL_CONFIG, activeLessonId: 'forged' }, { isDraft: true, clientSave: true });
  assert.equal(res.success, true);
  assert.equal(saved().activeLessonId, undefined);
});

test('候補 4: ボードにつながった授業の実行中は、管理パネルの保存を断る (古い画面がボードを前のシートへ戻さない)', () => {
  const persisted = { ...PANEL_CONFIG, activeLessonId: 'L1' };
  const { ctx, saved } = loadConfigContext(persisted, { L1: { state: 'active' } });
  const res = ctx.saveUserConfig_('u1', { ...PANEL_CONFIG, sheetName: '前のフォームの回答' }, { isDraft: true, clientSave: true });
  assert.equal(res.success, false);
  assert.equal(res.error, 'LESSON_ACTIVE');
  assert.equal(saved(), null, '書いていない');
});

test('候補 4: 授業が読めないときは断らない (印は引き継ぐ)', () => {
  const persisted = { ...PANEL_CONFIG, activeLessonId: 'L1' };
  const { ctx, saved } = loadConfigContext(persisted);
  ctx.__findLessonByIdCached_ = () => { throw new Error('429'); };
  const res = ctx.saveUserConfig_('u1', { ...PANEL_CONFIG }, { isDraft: true, clientSave: true });
  assert.equal(res.success, true);
  assert.equal(saved().activeLessonId, 'L1');
});

test('候補 4: 授業が読めないときは、ボードが読むシート・列を変える保存だけを断る (授業中かもしれない)', () => {
  const persisted = { ...PANEL_CONFIG, activeLessonId: 'L1' };
  const { ctx, saved } = loadConfigContext(persisted);
  ctx.__findLessonByIdCached_ = () => { throw new Error('429'); };
  const res = ctx.saveUserConfig_('u1', { ...PANEL_CONFIG, sheetName: '前のフォームの回答' }, { isDraft: true, clientSave: true });
  assert.equal(res.success, false);
  assert.equal(res.error, 'LESSON_STATE_UNKNOWN');
  assert.equal(saved(), null);
  // 消した授業 (notFound = 読めている) なら、シートを変えてよい
  const r2 = loadConfigContext(persisted, {});
  assert.equal(r2.ctx.saveUserConfig_('u1', { ...PANEL_CONFIG, sheetName: '別のシート' }, { isDraft: true, clientSave: true }).success, true);
});

test('候補 4: 授業の側の保存 (clientSave なし) は今までどおり印を消せる', () => {
  // deleteLesson は applyConfigPatch_ で activeLessonId を null にする (deepMerge_ でキーが消えた config が来る)。
  const { ctx, saved } = loadConfigContext({ ...PANEL_CONFIG, activeLessonId: 'L1' }, { L1: { state: 'active' } });
  const res = ctx.saveUserConfig_('u1', { ...PANEL_CONFIG }, { isMainConfig: true });
  assert.equal(res.success, true);
  assert.equal(saved().activeLessonId, undefined);
});

test('候補 4: saveConfig (画面の入口) は clientSave を付けて保存する・画面は断られた理由で表示を分ける', () => {
  assert.match(src('DataApis.js'), /\{ isDraft: true, clientSave: true \}/);
  assert.match(src('DataApis.js'), /\{ isMainConfig: true, clientSave: true \}/);
  const panel = src('AdminPanel.js.html');
  assert.match(panel, /code === 'LESSON_ACTIVE'[\s\S]{0,200}授業中は保存しません/);
});

// ---------------------------------------------------------------- 候補 6 (AdminPanel.js.html)
test('候補 6: 管理パネルは切替・終了の応答の RECORD_CAPTURE_FAILED を先生に知らせる (投影のボードには出さない)', () => {
  const panel = src('AdminPanel.js.html');
  assert.match(panel, /function warnIfRecordMissed\(res\)[\s\S]{0,200}RECORD_CAPTURE_FAILED/);
  const advance = panel.slice(panel.indexOf('function lessonAdvance('), panel.indexOf('window.lessonAdvance = lessonAdvance;'));
  assert.match(advance, /warnIfRecordMissed\(res\)/);
  const end = panel.slice(panel.indexOf('function lessonEnd()'), panel.indexOf('window.lessonEnd = lessonEnd;'));
  assert.match(end, /warnIfRecordMissed\(res\)/);
  assert.doesNotMatch(src('page.js.html'), /RECORD_CAPTURE_FAILED/, '投影のボードは児童も読むので出さない');
});

// ---------------------------------------------------------------- 候補 7 (SharedUtilities.html / page.js.html)
// SharedUtilities.html から runServer の部分だけを取り出して動かす (DOM を要らない)。
function loadRunServer(runImpl) {
  const html = src('SharedUtilities.html');
  const start = html.indexOf('const RUN_SERVER_DEFAULT_TIMEOUT_MS');
  const end = html.indexOf('window.runServerWithin = function');
  assert.ok(start > 0 && end > start, 'runServer の部分が見つからない');
  const block = html.slice(start, html.indexOf('};', end) + 2);
  const timers = [];
  const window = {};
  const context = {
    window,
    google: { script: { run: runImpl } },
    setTimeout: (fn, ms) => { timers.push({ fn, ms }); return timers.length; },
    clearTimeout: (id) => { if (timers[id - 1]) timers[id - 1].cleared = true; }
  };
  vm.createContext(context);
  vm.runInContext(block, context);
  return { window, timers };
}

// 成功も失敗も呼ばない google.script.run (通信が途中で切れたときの形)。
function silentRun() {
  const runner = {
    withSuccessHandler() { return runner; },
    withFailureHandler() { return runner; },
    getNotificationUpdate() { /* 返事は来ない */ }
  };
  return runner;
}

test('候補 7: 返事の来ない呼び出しは、時間が来たら timeout で失敗にする (待ち続けない)', async () => {
  const { window, timers } = loadRunServer(silentRun());
  const p = window.runServerWithin(90000, 'getNotificationUpdate', 'u1');
  assert.equal(timers.length, 1);
  assert.equal(timers[0].ms, 90000);
  timers[0].fn();
  await assert.rejects(p, /timeout/, "文言に 'timeout' を含める (自動の再送をしない)");
});

test('候補 7: runServer の既定でも、Apps Script の実行の上限 (6 分) を過ぎたら失敗にする', async () => {
  const { window, timers } = loadRunServer(silentRun());
  const p = window.runServer('getNotificationUpdate', 'u1');
  assert.ok(timers[0].ms > 360000, '6 分より長く待つ (まだ動いている実行を見切らない)');
  timers[0].fn();
  await assert.rejects(p, /timeout/);
});

test('候補 7: 返事が来たら時間切れの見張りを止め、あとから来た時間切れは無視する', async () => {
  let succeed = null;
  const runner = {
    withSuccessHandler(fn) { succeed = fn; return runner; },
    withFailureHandler() { return runner; },
    getNotificationUpdate() { succeed({ success: true }); }
  };
  const { window, timers } = loadRunServer(runner);
  const res = await window.runServerWithin(90000, 'getNotificationUpdate', 'u1');
  assert.equal(res.success, true);
  assert.equal(timers[0].cleared, true);
  timers[0].fn();   // 消し損ねても 2 回目の決着は起きない
});

test('候補 7: 呼び出しそのものが投げたら、すぐ失敗にして見張りも止める', async () => {
  const runner = {
    withSuccessHandler() { return runner; },
    withFailureHandler() { return runner; },
    getNotificationUpdate() { throw new Error('送れない引数'); }
  };
  const { window, timers } = loadRunServer(runner);
  await assert.rejects(window.runServerWithin(90000, 'getNotificationUpdate', 'u1'), /送れない引数/);
  assert.equal(timers[0].cleared, true);
});

test('候補 6: 知らせは、取り損ねたフェーズの名前を出す (recordPhaseIndex)', () => {
  const panel = src('AdminPanel.js.html');
  assert.match(panel, /phases\[res\.recordPhaseIndex\]/);
});

test('候補 7: 児童の画面の読み (runGas) は 90 秒で見切り、送信は既定のまま', () => {
  const page = src('page.js.html');
  const runGas = page.slice(page.indexOf('    runGas(funcName, ...args) {'), page.indexOf('    __retryBudgetFor(funcName) {'));
  assert.match(runGas, /isStateChanging\s*\?\s*window\.runServer\(funcName, \.\.\.mappedArgs\)\s*:\s*window\.runServerWithin\(StudyQuestApp\.CONSTANTS\.READ_TIMEOUT_MS/);
  assert.match(page, /READ_TIMEOUT_MS: 90000/);
});
