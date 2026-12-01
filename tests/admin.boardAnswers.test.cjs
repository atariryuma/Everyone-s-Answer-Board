/**
 * 管理パネルの「回答の一覧」(フォームのボード) のサーバ側。
 *
 * Why: ボードの管理モード (歯車) をやめて、名前・リアクションの数・見せない・削除を管理パネルへ移した
 *   (2026-11-17 のオーナーの決定)。ここは先生の権限で動くので、持ち主と管理者以外を通さないこと、
 *   一覧が見ていたシートと違うシートの行を書き換えないことを固定する。
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { gasResponseStubs } = require('./_helpers.cjs');

function load(overrides = {}) {
  const calls = { del: [], hide: [], read: [] };
  const context = {
    console: { log: () => {}, warn: () => {}, error: () => {} },
    ...gasResponseStubs(),
    getCurrentEmail: () => 'teacher@example.com',
    isAdministrator: () => false,
    sameEmail_: (a, b) => String(a || '').trim().toLowerCase() === String(b || '').trim().toLowerCase(),
    findUserById_: () => ({ userId: 'u1', userEmail: 'teacher@example.com' }),
    getUserConfig: () => ({ success: true, config: { spreadsheetId: 'ss1', sheetName: 'フォームの回答 1' } }),
    getUserSheetData_: (uid, opts, user, config) => {
      calls.read.push({ uid, opts, config });
      return {
        success: true,
        data: [
          { rowIndex: 3, timestamp: new Date('2026-12-01T01:00:00Z'), name: 'ダミー太郎', email: 'c1@example.com',
            class: '1組', answer: 'こたえ', reason: 'りゆう', highlight: true, hidden: false,
            reactions: { LIKE: { count: 2, reacted: false, voters: ['x'] }, UNDERSTAND: { count: 1 }, CURIOUS: { count: 0 } } },
          { rowIndex: 2, timestamp: '2026-12-01T00:00:00.000Z', name: '', email: 'c2@example.com',
            class: '', answer: 'べつ', reason: '', highlight: false, hidden: true, reactions: {} }
        ]
      };
    },
    deleteAnswerRow: (...args) => { calls.del.push(args); return { success: true }; },
    toggleAnswerHidden_: (uid, row, expect) => { calls.hide.push([uid, row, expect]); return { success: true, hidden: true }; },
    ...overrides
  };
  vm.createContext(context);
  vm.runInContext(fs.readFileSync(path.resolve(__dirname, '../src/AdminApis.js'), 'utf8'), context, { filename: 'AdminApis.js' });
  return { ctx: context, calls };
}

test('board.answers: 持ち主には、名前・リアクションの数・見せないの印つきで全行を返す (投票者は返さない)', () => {
  const { ctx, calls } = load();
  const res = ctx.dispatchAdminOperation('board.answers', { userId: 'u1' });
  assert.equal(res.success, true, res.message);
  assert.equal(res.data.connected, true);
  assert.equal(res.data.sheetName, 'フォームの回答 1');
  assert.equal(res.data.spreadsheetId, 'ss1');
  assert.equal(res.data.rows.length, 2, '見せないにした回答も返す (戻せるように)');
  const [a, b] = res.data.rows;
  assert.deepEqual(JSON.parse(JSON.stringify(a)), {
    rowIndex: 3, timestamp: '2026-12-01T01:00:00.000Z', name: 'ダミー太郎', email: 'c1@example.com', class: '1組',
    answer: 'こたえ', reason: 'りゆう', highlight: true, hidden: false,
    reactions: { LIKE: 2, UNDERSTAND: 1, CURIOUS: 0 }
  });
  assert.equal(b.hidden, true);
  assert.deepEqual(JSON.parse(JSON.stringify(b.reactions)), { LIKE: 0, UNDERSTAND: 0, CURIOUS: 0 });
  assert.equal(calls.read[0].opts.adminMode, true);
});

test('board.answers: 持ち主でも管理者でもない人 (児童・ほかの先生) には返さない', () => {
  const { ctx, calls } = load({ getCurrentEmail: () => 'child@example.com' });
  const res = ctx.dispatchAdminOperation('board.answers', { userId: 'u1' });
  assert.equal(res.success, false);
  assert.equal(res.error, 'FORBIDDEN');
  assert.equal(calls.read.length, 0, 'シートを読まない');
});

test('board.answers: 管理者は持ち主でなくても読める', () => {
  const { ctx } = load({ getCurrentEmail: () => 'admin@example.com', isAdministrator: () => true });
  assert.equal(ctx.dispatchAdminOperation('board.answers', { userId: 'u1' }).success, true);
});

test('board.answers: フォームがつながっていなければ空 (connected=false)', () => {
  const { ctx, calls } = load({ getUserConfig: () => ({ success: true, config: {} }) });
  const res = ctx.dispatchAdminOperation('board.answers', { userId: 'u1' });
  assert.equal(res.success, true);
  assert.equal(res.data.connected, false);
  assert.equal(calls.read.length, 0);
});

test('board.toggleHidden: 時刻で行を照合させ、ボードのシートを確かめて toggleAnswerHidden_ に委ねる', () => {
  const { ctx, calls } = load();
  const res = ctx.dispatchAdminOperation('board.toggleHidden', {
    userId: 'u1', rowIndex: 3, spreadsheetId: 'ss1', sheetName: 'フォームの回答 1', expectedTimestamp: '2026-12-01T01:00:00.000Z', expectedEmail: 'c1@example.com'
  });
  assert.equal(res.success, true, res.message);
  const [uid, row, expect] = calls.hide[0];
  assert.equal(uid, 'u1');
  assert.equal(row, 3);
  assert.equal(expect.expectedSpreadsheetId, 'ss1');
  assert.equal(expect.expectedSheetName, 'フォームの回答 1');
  assert.deepEqual(JSON.parse(JSON.stringify(expect.rowIdentity)), { field: 'timestamp', value: '2026-12-01T01:00:00.000Z' });
  assert.equal(expect.noteEmail, 'c1@example.com');
});

test('board.toggleHidden / deleteAnswer: 一覧のシートがボードのシートと違えば書かない (SHEET_CHANGED)', () => {
  const { ctx, calls } = load();
  // タブ名が違う / タブ名は同じでも別のスプレッドシート (別のフォームの「フォームの回答 1」)
  for (const where of [{ spreadsheetId: 'ss1', sheetName: '授業｜1 考える' }, { spreadsheetId: 'ss2', sheetName: 'フォームの回答 1' }]) {
    const p = Object.assign({ userId: 'u1', rowIndex: 3, expectedTimestamp: 't' }, where);
    assert.equal(ctx.dispatchAdminOperation('board.toggleHidden', p).error, 'SHEET_CHANGED');
    assert.equal(ctx.dispatchAdminOperation('board.deleteAnswer', p).error, 'SHEET_CHANGED');
  }
  assert.equal(calls.hide.length + calls.del.length, 0);
});

test('board.answers: 設定を読めないときは「つながっていない」ではなく失敗を返す', () => {
  const { ctx } = load({ getUserConfig: () => ({ success: false, message: 'x' }) });
  assert.equal(ctx.dispatchAdminOperation('board.answers', { userId: 'u1' }).success, false);
});

test('board.deleteAnswer: 行と時刻を deleteAnswerRow に渡す', () => {
  const { ctx, calls } = load();
  const res = ctx.dispatchAdminOperation('board.deleteAnswer', {
    userId: 'u1', rowIndex: 2, spreadsheetId: 'ss1', sheetName: 'フォームの回答 1', expectedTimestamp: '2026-12-01T00:00:00.000Z'
  });
  assert.equal(res.success, true, res.message);
  assert.deepEqual(calls.del[0], ['u1', 2, '2026-12-01T00:00:00.000Z']);
});

test('board.toggleHidden / deleteAnswer: 時刻が無い・行番号が不正・持ち主でない、はどれも書かない', () => {
  const base = { userId: 'u1', rowIndex: 3, spreadsheetId: 'ss1', sheetName: 'フォームの回答 1', expectedTimestamp: 't' };
  for (const op of ['board.toggleHidden', 'board.deleteAnswer']) {
    const { ctx, calls } = load();
    assert.equal(ctx.dispatchAdminOperation(op, Object.assign({}, base, { expectedTimestamp: '' })).success, false);
    assert.equal(ctx.dispatchAdminOperation(op, Object.assign({}, base, { rowIndex: 1 })).error, 'INVALID_ROW_INDEX');
    const other = load({ getCurrentEmail: () => 'child@example.com' });
    assert.equal(other.ctx.dispatchAdminOperation(op, base).error, 'FORBIDDEN');
    assert.equal(calls.hide.length + calls.del.length + other.calls.hide.length + other.calls.del.length, 0, op);
  }
});
