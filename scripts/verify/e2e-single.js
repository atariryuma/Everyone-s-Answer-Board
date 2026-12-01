#!/usr/bin/env node
/**
 * 先生専用の配置で、画面の機能を端から端まで一通り動かす (検証用の配置でだけ流す)。
 *
 * 前提: single-tenants.json の対象に extraFiles: ["scripts/verify/DevInvoke.js"] が付いていて
 *   (dev.invoke が使える)、先生が 1 度開いて許可済み。本番の先生には流さない (フォームや授業を作る)。
 *
 * 先生の操作は API キー経路 (= 先生)、児童の操作は dev.invoke の as で児童のふりをして呼ぶ。
 * 出すのは成否と件数だけ。作ったフォーム・授業は名前に【検証】を付ける。
 *
 *   node scripts/verify/e2e-single.js --name <検証用の名前>
 */
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');
const { getAccessToken, postJSONSync } = require(path.join(__dirname, '..', 'lib', 'gas-auth'));

const CONFIG = path.join(__dirname, '..', 'single-tenants.json');
const args = process.argv.slice(2);
const name = args[args.indexOf('--name') + 1];
const cfgAll = JSON.parse(fs.readFileSync(CONFIG, 'utf8'));
const tn = cfgAll.tenants.find((t) => t.name === name);
if (!tn) throw new Error('--name の配置がありません');
if (!(tn.extraFiles || []).some((f) => /DevInvoke\.js$/.test(f))) throw new Error('検証用の配置 (extraFiles に DevInvoke.js) でだけ流せます');

const domain = tn.adminEmail.split('@')[1];
const url = `https://script.google.com/a/macros/${domain}/s/${tn.deploymentId}/exec`;
const tok = getAccessToken(tn.user || 'organization');
if (!tn.apiKey) {
  const key = crypto.randomBytes(24).toString('base64url');
  const r = postJSONSync(url, { action: 'setupApiKey', apiKey: key }, tok);
  if (!r || !r.success) throw new Error('API キーを設定できませんでした (先生が 1 度開いて許可しましたか?): ' + JSON.stringify(r).slice(0, 200));
  tn.apiKey = key;
  fs.writeFileSync(CONFIG, JSON.stringify(cfgAll, null, 2) + '\n');
}
const op = (operation, params) => postJSONSync(url, { action: 'adminApi', apiKey: tn.apiKey, operation, params: params || {} }, tok);
const inv = (fn, fnArgs, as) => {
  const r = op('dev.invoke', { fn, args: fnArgs || [], as });
  if (!r || r.success === false) return r || { success: false, message: 'no response' };
  return r.devResult;
};
const STUDENT = [1, 2].map((i) => `verify-student-${i}@${domain}`);
const CLS = '6年9組';

const results = [];
const ok = (r) => Boolean(r && r.success !== false && !(r.error && r.success !== true));
const text = (r) => String((r && (r.message || r.error)) || '').replace(/[\w.+-]+@[\w.-]+/g, '<email>').slice(0, 140);
function check(area, label, fn) {
  let pass = false;
  let note = '';
  try {
    const out = fn();
    pass = out === true || (out && out.pass === true);
    note = (out && out.note) || '';
  } catch (e) {
    note = '例外: ' + text(e);
  }
  results.push({ area, label, pass, note });
  console.log(`${pass ? '✓' : '✗'}  [${area}] ${label}${note ? '  — ' + note : ''}`);
  return pass;
}
const rowsOf = (r) => (r && (r.data || r.rows)) || [];

const userId = (op('getUsers').users || []).find((u) => String(u.userEmail).toLowerCase() === tn.adminEmail)?.userId;
if (!userId) throw new Error('先生が登録されていません (管理パネルを 1 度開いてください)');

// ---------------- 先生の画面: 掲示板モード ----------------
let form = null;
let sheet = null;
check('掲示板', '管理パネルを開く (getBatchedAdminData)', () => ({ pass: ok(inv('getBatchedAdminData', [userId])) }));
check('掲示板', '自分のフォーム一覧 (getForms)', () => { const r = inv('getForms'); return { pass: ok(r), note: ok(r) ? `${(r.forms || r.data || []).length} 件` : text(r) }; });
check('掲示板', 'テンプレートからフォームを作る (createTemplateForm: matrix)', () => {
  // 名前は lessonName で付ける (title は受け付けない)。【検証】で始めて dev.trashTestFiles で片付けられるように
  form = inv('createTemplateForm', ['matrix', { lessonName: '【検証】マトリクス（消してよい）' }]);
  return { pass: ok(form) && Boolean(form.spreadsheetId), note: ok(form) ? '' : text(form) };
});
// 管理パネルと同じ順番: 作ったフォームの回答先を設定に下書き保存してから (自動保存)、URL の読み込み → 接続 → 列の推定。
//   回答シートは「どれかのボードの設定に入っている」ときだけ開ける (validateServiceAccountUsage)。
check('掲示板', '作ったフォームを設定に下書き保存する (saveConfig 自動保存)', () => {
  sheet = { id: form.spreadsheetId, name: form.sheetName };
  const r = inv('saveConfig', [{ spreadsheetId: sheet.id, sheetName: sheet.name, formUrl: form.formUrl, formTitle: form.formTitle }, { isDraft: true }]);
  return { pass: ok(r), note: ok(r) ? '' : text(r) };
});
check('掲示板', 'フォームの URL を読み込む (processFormUrlInput)', () => {
  const r = inv('processFormUrlInput', [form.editUrl]);
  return { pass: ok(r) && r.spreadsheetId === sheet.id, note: ok(r) ? '' : text(r) };
});
check('掲示板', 'データソースをつなぐ (connectDataSource)', () => {
  const ops = ['validateAccess', 'getFormInfo', 'connectDataSource'].map((type) => ({ type, spreadsheetId: sheet.id, sheetName: sheet.name }));
  const r = inv('connectDataSource', [sheet.id, sheet.name, ops]);
  return { pass: ok(r), note: ok(r) ? '' : text(r) };
});
let analysis = null;
check('掲示板', '列の自動推定 (回答 0 件 = 見出しだけ)', () => {
  analysis = inv('getColumnAnalysis', [sheet.id, sheet.name]);
  return { pass: ok(analysis) && (analysis.headers || []).length > 0, note: ok(analysis) ? `見出し ${(analysis.headers || []).length} 列` : text(analysis) };
});
check('掲示板', 'フォームの情報 (getFormInfo)', () => { const r = inv('getFormInfo', [sheet.id, sheet.name]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
check('掲示板', '再回答の許可を切り替える (setFormAllowResubmit)', () => { const r = inv('setFormAllowResubmit', [form.formId, true]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });

// 回答 0 件では軸の列 (X軸 / Y軸) を数値の列と推定できない (値の形も手がかりにするため)。実際の授業と同じく、
//   児童の回答が入ってから推定し直す。フォームの回答のかわりに、見出しに合わせた行を足す。
const headers = (analysis && analysis.headers) || [];
check('掲示板', '児童の回答を入れる (フォームの回答のかわりに行を足す)', () => {
  const rows = STUDENT.map((email, i) => headers.map((h) => {
    // フォームの回答と同じく時刻を入れる (管理パネルの見せない・削除は時刻で行を照合する)。
    if (/タイムスタンプ/.test(h)) return new Date(Date.now() - (STUDENT.length - i) * 60000).toISOString();
    if (/メール/.test(h)) return email;
    if (/クラス/.test(h)) return CLS;
    if (/名前/.test(h)) return `けんしょう${i + 1}`;
    if (/理由|意見|考え/.test(h)) return `検証の理由 ${i + 1}`;
    if (/^(UNDERSTAND|LIKE|CURIOUS|HIGHLIGHT)$/.test(h)) return '';
    return 2 + i;
  }));
  const r = op('appendRows', { spreadsheetId: sheet.id, sheetName: sheet.name, rows });
  return { pass: ok(r), note: ok(r) ? `${rows.length} 行` : text(r) };
});
check('掲示板', '列の自動推定 (回答が入ったあと)', () => {
  analysis = inv('getColumnAnalysis', [sheet.id, sheet.name]);
  const m = (analysis && analysis.mapping) || {};
  return { pass: ok(analysis) && m.numericX !== undefined && m.numericY !== undefined, note: ok(analysis) ? `推定した列: ${Object.keys(m).join(',')}` : text(analysis) };
});
const boardConfig = {
  spreadsheetId: sheet.id, sheetName: sheet.name, formUrl: form.formUrl, formTitle: form.formTitle,
  columnMapping: (analysis && analysis.mapping) || {}, displaySettings: { boardMode: 'matrix', showNames: false, reactionMode: 'count' }
};
check('掲示板', '設定を保存する (saveConfig 下書き)', () => { const r = inv('saveConfig', [boardConfig, { isDraft: true }]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
check('掲示板', '公開する (publishApp)', () => {
  const cur = op('getUserConfig', { userId }).data.config;
  const r = inv('publishApp', [Object.assign({}, boardConfig, { etag: cur.etag })]);
  return { pass: ok(r), note: ok(r) ? '' : text(r) };
});

// ---------------- 児童の画面: 掲示板モード ----------------
check('児童(掲示板)', 'ボードを読む (getPublishedSheetData)', () => { const r = inv('getPublishedSheetData', [null, 'newest', false, userId], STUDENT[0]); return { pass: ok(r) && rowsOf(r).length === 2, note: ok(r) ? `${rowsOf(r).length} 行` : text(r) }; });
check('児童(掲示板)', '更新を確かめる (getNotificationUpdate)', () => { const r = inv('getNotificationUpdate', [userId, {}], STUDENT[0]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
check('児童(掲示板)', 'ログイン確認 (checkUserAuthentication)', () => { const r = inv('checkUserAuthentication', [], STUDENT[0]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
check('児童(掲示板)', '先生ではない (isAdmin = false)', () => { const r = inv('isAdmin', [], STUDENT[0]); return { pass: r === false || (r && r.isAdmin === false), note: JSON.stringify(r).slice(0, 60) }; });
check('児童(掲示板)', 'フォームの情報 (getActiveFormInfo)', () => { const r = inv('getActiveFormInfo', [userId], STUDENT[0]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
let firstRow = null;
check('児童(掲示板)', 'リアクションを付ける (addReaction)', () => {
  const b = inv('getPublishedSheetData', [null, 'newest', false, userId], STUDENT[0]);
  firstRow = rowsOf(b)[0];
  const r = inv('addReaction', [userId, firstRow.rowIndex, 'LIKE'], STUDENT[1]);
  return { pass: ok(r), note: ok(r) ? '' : text(r) };
});
check('先生(掲示板)', 'ハイライト (toggleHighlight)', () => { const r = inv('toggleHighlight', [userId, firstRow.rowIndex]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
check('先生(掲示板)', '見出しの確認 (validateHeaderIntegrity)', () => { const r = inv('validateHeaderIntegrity', [userId]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
// 管理パネルの回答一覧 (ボードの管理モードを移したもの。2026-12-01)。名前・リアクションの数・見せない・削除。
const panel = (operation, params, as) => inv('dispatchAdminOperation', [operation, Object.assign({ userId }, params || {})], as);
let panelRows = [];
check('先生(管理パネル)', '回答の一覧 (board.answers): 名前とリアクションの数が見える', () => {
  const r = panel('board.answers');
  panelRows = (ok(r) && r.data && r.data.rows) || [];
  const liked = panelRows.find((x) => x.rowIndex === firstRow.rowIndex);
  return { pass: ok(r) && panelRows.length === 2 && panelRows.every((x) => x.name || x.email) && liked && liked.reactions.LIKE >= 1,
    note: ok(r) ? `${panelRows.length} 件・いいね ${liked ? liked.reactions.LIKE : '-'}` : text(r) };
});
check('児童(管理パネル)', '児童は回答の一覧・見せない・削除を呼べない', () => {
  const row = panelRows[0] || {};
  const p = { rowIndex: row.rowIndex, spreadsheetId: sheet.id, sheetName: sheet.name, expectedTimestamp: String(row.timestamp || 't') };
  const res = [panel('board.answers', {}, STUDENT[0]), panel('board.toggleHidden', p, STUDENT[0]), panel('board.deleteAnswer', p, STUDENT[0])];
  // 通信の失敗で合格にしない: 断られた理由が「持ち主でない」(FORBIDDEN) であることまで見る。
  return { pass: res.every((x) => x && x.success === false && x.error === 'FORBIDDEN'), note: res.map(text).join(' / ') };
});
check('先生(管理パネル)', '見せないにすると、児童のボードから外れる (board.toggleHidden)', () => {
  const last = panelRows[panelRows.length - 1];
  const r = panel('board.toggleHidden', { rowIndex: last.rowIndex, spreadsheetId: sheet.id, sheetName: sheet.name, expectedTimestamp: last.timestamp, expectedEmail: last.email });
  const seen = rowsOf(inv('getPublishedSheetData', [null, 'newest', false, userId], STUDENT[1])).length;
  return { pass: ok(r) && r.hidden === true && seen === 1, note: ok(r) ? `児童に見える行 ${seen}` : text(r) };
});
check('先生(管理パネル)', '見せないにした回答を削除する (board.deleteAnswer)', () => {
  const last = panelRows[panelRows.length - 1];
  const r = panel('board.deleteAnswer', { rowIndex: last.rowIndex, spreadsheetId: sheet.id, sheetName: sheet.name, expectedTimestamp: last.timestamp });
  const after = ((panel('board.answers').data || {}).rows || []).length;
  const seen = rowsOf(inv('getPublishedSheetData', [null, 'newest', false, userId], STUDENT[0])).length;
  return { pass: ok(r) && after === 1 && seen === 1, note: ok(r) ? `一覧 ${after} 件・児童 ${seen} 行` : text(r) };
});
check('先生(掲示板)', '公開を終了する → 児童は読めない (unpublishBoard)', () => {
  const r = inv('unpublishBoard', [userId]);
  const s = inv('getPublishedSheetData', [null, 'newest', false, userId], STUDENT[0]);
  return { pass: ok(r) && !ok(s), note: ok(r) ? `児童: ${text(s) || '読めた (!!)'}` : text(r) };
});
check('先生(掲示板)', '再び公開する → 児童が読める (republishMyBoard)', () => {
  const r = inv('republishMyBoard', [{}]);
  const s = inv('getPublishedSheetData', [null, 'newest', false, userId], STUDENT[0]);
  return { pass: ok(r) && ok(s), note: ok(r) ? '' : text(r) };
});

// ---------------- 児童が管理の処理を直接呼んでも断られる (先生として実行なので大事) ----------------
for (const [fn, fnArgs] of [
  ['getForms', []], ['createTemplateForm', ['board', {}]], ['processFormUrlInput', [form.editUrl]],
  ['setFormAllowResubmit', [form.formId, false]], ['connectDataSource', [sheet.id, sheet.name]],
  ['getColumnAnalysis', [sheet.id, sheet.name]], ['getFormInfo', [sheet.id, sheet.name]],
  ['uploadLessonImage', ['data:image/png;base64,iVBORw0KGgo=', 'x.png']], ['processLoginAction', []]
]) {
  check('児童(権限)', `${fn} を児童が呼ぶと断られる`, () => {
    const r = inv(fn, fnArgs, STUDENT[0]);
    return { pass: Boolean(r) && r.success === false, note: text(r) };
  });
}

// ---------------- 授業モード (native) ----------------
let lessonId = null;
const nativeIds = [];
check('授業', '授業を作る (lesson.create)', () => {
  const r = op('lesson.create', { userId, name: '【検証】授業モード（消してよい）', template: 'dialogue-reconsider-5phase' });
  lessonId = r.data && (r.data.lessonId || (r.data.lesson && r.data.lesson.lessonId));
  if (lessonId) nativeIds.push(lessonId);
  return { pass: Boolean(lessonId), note: lessonId ? '' : text(r) };
});
check('授業', '学級と問いを書く (lesson.updateDraft)', () => {
  const etag = op('lesson.review', { userId, lessonId }).data.lesson.etag;
  const r1 = op('lesson.updateDraft', { userId, lessonId, fieldPath: 'classes', value: [CLS], expectedEtag: etag });
  const etag2 = op('lesson.review', { userId, lessonId }).data.lesson.etag;
  const r2 = op('lesson.updateDraft', { userId, lessonId, fieldPath: 'phases[0].question', value: '検証の問い', expectedEtag: etag2 });
  return { pass: ok(r1) && ok(r2), note: ok(r1) && ok(r2) ? '' : text(ok(r1) ? r2 : r1) };
});
check('授業', '画像をのせる (uploadLessonImage)', () => {
  const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  const r = inv('uploadLessonImage', [png, '【検証】1px.png']);
  return { pass: ok(r), note: ok(r) ? '' : text(r) };
});
check('授業', '授業を始める → ボードが授業に (lesson.start)', () => {
  const r = op('lesson.start', { userId, lessonId });
  const cfg = op('getUserConfig', { userId }).data.config;
  return { pass: ok(r) && cfg.activeLessonId === lessonId, note: ok(r) ? '' : text(r) };
});
check('授業', 'ボードを公開した状態にする (republishMyBoard)', () => { const cfg = op('getUserConfig', { userId }).data.config; const r = cfg.isPublished ? { success: true } : inv('republishMyBoard', [{}]); return { pass: ok(r), note: cfg.isPublished ? 'もともと公開中' : (ok(r) ? '' : text(r)) }; });
check('授業', '授業のナビ (getActiveLessonNav)', () => { const r = inv('getActiveLessonNav', [userId]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
// 名前は児童ごとに変える (ほかのメールにひも付いた名前では送れない: NAME_TAKEN)。
const submit = (who, phaseIndex, x, y) => inv('submitLessonAnswer', [userId, { lessonId, phaseIndex, numericX: x, numericY: y, reason: `検証 ${phaseIndex}`, class: CLS, name: `けんしょう${STUDENT.indexOf(who) + 1}` }], who);
check('児童(授業)', '「考える」で送る (submitLessonAnswer × 2 人)', () => { const a = submit(STUDENT[0], 0, 2, 4); const b = submit(STUDENT[1], 0, 4, 2); return { pass: ok(a) && ok(b), note: ok(a) && ok(b) ? '' : text(ok(a) ? b : a) }; });
check('児童(授業)', '「考える」の間は他の子の回答が見えない', () => { const r = inv('getPublishedSheetData', [null, 'newest', false, userId], STUDENT[0]); return { pass: ok(r) && rowsOf(r).length === 1, note: ok(r) ? `見えた行 ${rowsOf(r).length}` : text(r) }; });
const spotOf = (row) => `${row.numericX},${row.numericY}`;
check('児童(授業)', '同じフェーズで送り直すと行が増えず、新しい位置になる', () => {
  submit(STUDENT[0], 0, 3, 3);
  const r = op('lesson.liveAnswers', { userId, lessonId });
  const spots = ((r.data && r.data.rows) || []).map(spotOf);
  return { pass: ok(r) && spots.length === 2 && spots.includes('3,3') && !spots.includes('2,4'), note: ok(r) ? `先生の一覧 ${spots.length} 行` : text(r) };
});
check('先生(授業)', '注目する言葉を入れると、おすすめに理由つきで出る (lesson.updateDraft focusWords)', () => {
  const u = op('lesson.updateDraft', { userId, lessonId, fieldPath: 'focusWords', value: ['検証'] });
  const live = op('lesson.liveAnswers', { userId, lessonId }).data || {};
  const rec = live.recommend || [];
  const hit = rec.filter((x) => (x.reasons || []).some((w) => w.kind === 'word' && String(w.label).includes('検証')));
  return { pass: ok(u) && (live.focusWords || []).join() === '検証' && hit.length >= 1, note: ok(u) ? `おすすめ ${rec.length} 件 (言葉 ${hit.length})` : text(u) };
});
check('先生(授業)', 'ハイライト (lesson.toggleHighlight)', () => {
  const live = op('lesson.liveAnswers', { userId, lessonId }).data;
  const row = (live.rows || [])[0];
  const r = op('lesson.toggleHighlight', { userId, lessonId, rowIndex: row.rowIndex, sheetName: (live.phase && live.phase.sourceSheetName) || '', expectedEmail: row.email || '' });
  return { pass: ok(r), note: ok(r) ? '' : text(r) };
});
check('先生(授業)', 'フェーズを進める: 出会う (advanceLessonPhase)', () => { const r = inv('advanceLessonPhase', [userId, lessonId, 'next', null]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
check('児童(授業)', '「出会う」で全員の回答が見え、名前は出ない', () => {
  const r = inv('getPublishedSheetData', [null, 'newest', false, userId], STUDENT[0]);
  const named = rowsOf(r).filter((x) => x.name).length;
  return { pass: ok(r) && rowsOf(r).length === 2 && named === 0, note: ok(r) ? `見えた行 ${rowsOf(r).length}・名前つき ${named}` : text(r) };
});
check('先生(授業)', 'ほかの児童に見せない (lesson.toggleHidden): 本人には残り、ほかの児童と先生のボードから消え、戻せる', () => {
  const live = () => op('lesson.liveAnswers', { userId, lessonId }).data;
  const before = live();
  const src = (before.phase && before.phase.sourceSheetName) || '';
  const row = (before.rows || []).find((x) => x.email === STUDENT[1]);
  if (!row) return { pass: false, note: '一覧に 2 人目の回答がありません' };
  const toggle = () => op('lesson.toggleHidden', { userId, lessonId, rowIndex: row.rowIndex, sheetName: src, expectedEmail: row.email });
  const seen = (as) => rowsOf(inv('getPublishedSheetData', [null, 'newest', false, userId], as)).length;
  const all = seen(STUDENT[0]);
  const on = toggle();
  const other = seen(STUDENT[0]);
  const self = seen(STUDENT[1]);
  const teacher = seen();
  const listed = (live().rows || []).filter((x) => x.hidden).length;
  const off = toggle();
  const back = seen(STUDENT[0]);
  const pass = ok(on) && on.hidden === true && other === all - 1 && self === all && teacher === all - 1
    && listed === 1 && ok(off) && off.hidden === false && back === all;
  return { pass, note: ok(on) ? `ほかの児童 ${all}→${other}→${back} 行 / 本人 ${self} 行 / 先生のボード ${teacher} 行 / 一覧の印 ${listed}` : text(on) };
});
check('児童(授業)', '「出会う」の間は送れない (サーバが断る)', () => { const r = submit(STUDENT[0], 1, 1, 1); return { pass: !ok(r), note: text(r) }; });
// 投稿フェーズへ戻して置き直す流れ: 他の子はまた見えなくなり、行も記録も増えず、最新の位置だけが残る
check('先生(授業)', '「考える」へ戻すと、他の子の回答はまた見えない', () => {
  const a = inv('advanceLessonPhase', [userId, lessonId, 'previous', null]);
  const r = inv('getPublishedSheetData', [null, 'newest', false, userId], STUDENT[0]);
  return { pass: ok(a) && ok(r) && rowsOf(r).length === 1, note: ok(a) ? `見えた行 ${rowsOf(r).length}` : text(a) };
});
check('児童(授業)', '出会うのあとで考えるへ戻しても、送ってある子は置き直せない (REPLACE_LOCKED)', () => {
  const a = submit(STUDENT[0], 0, 5, 1);
  const r = op('lesson.liveAnswers', { userId, lessonId });
  const spots = ((r.data && r.data.rows) || []).map(spotOf);
  return { pass: !ok(a) && a.error === 'REPLACE_LOCKED' && ok(r) && spots.length === 2 && spots.includes('3,3') && !spots.includes('5,1'), note: `${text(a)} / 先生の一覧 ${spots.length} 行` };
});
check('先生(授業)', 'もう一度「出会う」へ進むと、記録は倍にならない', () => {
  const a = inv('advanceLessonPhase', [userId, lessonId, 'next', null]);
  const snaps = (op('lesson.review', { userId, lessonId }).data.lesson.lessonJson.snapshots || []).filter((s) => s.phaseIndex === 0);
  return { pass: ok(a) && snaps.length === 1 && snaps[0].rowCount === 2, note: ok(a) ? `記録 ${snaps.length} 件・${snaps[0] ? snaps[0].rowCount : 0} 行` : text(a) };
});
check('児童(授業)', '「出会う」では、戻す前の位置のまま見える', () => {
  const r = inv('getPublishedSheetData', [null, 'newest', false, userId], STUDENT[1]);
  const spots = rowsOf(r).map(spotOf);
  return { pass: ok(r) && spots.length === 2 && spots.includes('3,3') && !spots.includes('5,1'), note: ok(r) ? `見えた行 ${spots.length}` : text(r) };
});
// 出会うの間に、まだ「考える」を送っていない子 (3 人目) は、送ってから見る (2026-11-20)。
const LATE = `verify-student-3@${domain}`;
const seenBy = (as) => rowsOf(inv('getPublishedSheetData', [null, 'newest', false, userId], as)).length;
check('児童(授業)', '「出会う」で、まだ送っていない子には他の子の回答が見えない', () => {
  const n = seenBy(LATE);
  return { pass: n === 0, note: `見えた行 ${n}` };
});
check('児童(授業)', '「出会う」で、まだ送っていない子は「考える」に送れて、送ったら全員が見える', () => {
  const a = inv('submitLessonAnswer', [userId, { lessonId, phaseIndex: 0, numericX: 1, numericY: 5, reason: '検証 遅れて送る', class: CLS, name: 'けんしょう3' }], LATE);
  const n = seenBy(LATE);
  return { pass: ok(a) && n === 3, note: ok(a) ? `見えた行 ${n}` : text(a) };
});
check('児童(授業)', '「出会う」では、送ってあった子は置き直せない (もう送ってあります)', () => {
  const a = submit(STUDENT[0], 0, 1, 1);
  const b = inv('submitLessonAnswer', [userId, { lessonId, phaseIndex: 0, numericX: 3, numericY: 3, reason: '見てから変えた', class: CLS, name: 'けんしょう3' }], LATE);
  return { pass: !ok(a) && a.error === 'ALREADY_SENT' && !ok(b) && b.error === 'ALREADY_SENT', note: `${text(a)} / ${text(b)}` };
});
check('先生(授業)', 'フェーズを進める: 議論する', () => { const r = inv('advanceLessonPhase', [userId, lessonId, 'next', null]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
check('児童(授業)', '「議論する」では送れない (サーバが断る)', () => { const r = submit(STUDENT[0], 2, 1, 1); return { pass: !ok(r), note: text(r) }; });
check('先生(授業)', 'フェーズを進める: もう一度考える', () => { const r = inv('advanceLessonPhase', [userId, lessonId, 'next', null]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
check('児童(授業)', '「もう一度考える」で送る', () => { const a = submit(STUDENT[0], 3, 5, 5); return { pass: ok(a), note: ok(a) ? '' : text(a) }; });
// 2 人目も送る (授業を終えたあとのボードに、ほかの児童の行が残るようにする。下の「終えたあと」の確かめ用)。
check('児童(授業)', '「もう一度考える」で 2 人目も送る', () => { const a = submit(STUDENT[1], 3, 4, 2); return { pass: ok(a), note: ok(a) ? '' : text(a) }; });
check('児童(授業)', '自分の考えの移り変わり (getMyLessonTrajectory)', () => { const r = inv('getMyLessonTrajectory', [userId], STUDENT[0]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
check('児童(授業)', '更新を確かめる (getNotificationUpdate, 授業中)', () => { const r = inv('getNotificationUpdate', [userId, {}], STUDENT[1]); return { pass: ok(r) && r.lessonPhase !== undefined, note: ok(r) ? `フェーズ ${r.lessonPhase && r.lessonPhase.phaseIndex}` : text(r) }; });
check('授業', 'アーカイブを取り直す (lesson.recaptureArchive, いま映しているフェーズ)', () => { const r = op('lesson.recaptureArchive', { userId, lessonId, phaseIndex: 3 }); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
check('先生(授業)', '回答を消す (lesson.deleteAnswer): 古いシート名では消さず、いまのシートなら消える', () => {
  const live = op('lesson.liveAnswers', { userId, lessonId }).data;
  const src = (live.phase && live.phase.sourceSheetName) || '';
  const row = (live.rows || [])[0];
  if (!row) return { pass: false, note: '一覧に回答がありません' };
  const stale = op('lesson.deleteAnswer', { userId, lessonId, rowIndex: row.rowIndex, sheetName: src + '_old', expectedTimestamp: row.timestamp, expectedEmail: row.email });
  const r = op('lesson.deleteAnswer', { userId, lessonId, rowIndex: row.rowIndex, sheetName: src, expectedTimestamp: row.timestamp, expectedEmail: row.email });
  const after = (op('lesson.liveAnswers', { userId, lessonId }).data.rows || []).length;
  return { pass: !ok(stale) && ok(r) && after === (live.rows || []).length - 1, note: ok(r) ? `${(live.rows || []).length} 行 → ${after} 行` : text(r) };
});
check('先生(授業)', 'フェーズを進める: ふりかえる', () => { const r = inv('advanceLessonPhase', [userId, lessonId, 'next', null]); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
check('授業', '授業を終える → アーカイブ (lesson.end)', () => { const r = op('lesson.end', { userId, lessonId }); return { pass: ok(r), note: ok(r) ? '' : text(r) }; });
// 終えてもボードは公開のまま、終えた授業のシートを指す。まだその授業をしていない学級の児童に、
//   前の学級の回答を見せない (自分の行だけ)。先生には全員が見える (2026-12-01)。
const NEXT_CLASS = `verify-student-4@${domain}`;
check('児童(授業)', '授業を終えたあと、送っていない児童にはほかの子の回答が見えない (先生には見える)', () => {
  const t = inv('getPublishedSheetData', [null, 'newest', false, userId]);
  const n = seenBy(NEXT_CLASS);
  const teacherRows = rowsOf(t).length;
  // 送った児童には自分の行だけ (0 か 1 行)。2 人の分を足すと先生の行数になる (自分の行まで消えていない)。
  const own = STUDENT.map(seenBy);
  const ownOk = own.every((k) => k <= 1) && own[0] + own[1] === teacherRows;
  return { pass: ok(t) && teacherRows >= 1 && n === 0 && ownOk, note: `先生 ${teacherRows} 行・送っていない児童 ${n} 行・送った児童 ${own.join('/')} 行` };
});
check('授業', 'ふりかえり (lesson.review)', () => {
  const r = op('lesson.review', { userId, lessonId });
  const snaps = (r.data && r.data.lesson && r.data.lesson.lessonJson.snapshots) || [];
  return { pass: ok(r) && snaps.length > 0, note: ok(r) ? `アーカイブ ${snaps.length} フェーズ・${snaps.reduce((n, s) => n + (Number(s.rowCount) || (s.rows || []).length), 0)} 行` : text(r) };
});
check('授業', '見取りグリッド (lesson.reviewGrid)', () => { const r = op('lesson.reviewGrid', { userId, lessonId }); return { pass: ok(r) && (r.data.students || []).length === 3, note: ok(r) ? `児童 ${(r.data.students || []).length} 人` : text(r) }; });
check('授業', '再開する → もう一度終える (lesson.reopen / end)', () => { const a = op('lesson.reopen', { userId, lessonId }); const b = op('lesson.end', { userId, lessonId }); return { pass: ok(a) && ok(b), note: ok(a) && ok(b) ? '' : text(ok(a) ? b : a) }; });
check('授業', '複製する (lesson.duplicate)', () => { const r = op('lesson.duplicate', { userId, lessonId, options: {} }); const id = r.data && (r.data.lessonId || (r.data.lesson && r.data.lesson.lessonId)); if (id) nativeIds.push(id); return { pass: Boolean(id), note: id ? '' : text(r) }; });

// ---------------- フォームを使う授業 ----------------
check('授業(フォーム)', 'フォームを使うひな形で作って始める (lesson.create / start)', () => {
  const tpls = op('lesson.templates', { userId }).data;
  const list = Array.isArray(tpls) ? tpls : (tpls.templates || []);
  const formTpl = list.find((t) => t && t.inputMode === 'form');
  if (!formTpl) return { pass: false, note: 'フォームを使うひな形が見つかりません' };
  const c = op('lesson.create', { userId, name: '【検証】フォームの授業（消してよい）', template: formTpl.key });
  const id = c.data && (c.data.lessonId || (c.data.lesson && c.data.lesson.lessonId));
  if (!id) return { pass: false, note: text(c) };
  nativeIds.push(id);
  const etag = op('lesson.review', { userId, lessonId: id }).data.lesson.etag;
  op('lesson.updateDraft', { userId, lessonId: id, fieldPath: 'classes', value: [CLS], expectedEtag: etag });
  const s = op('lesson.start', { userId, lessonId: id });
  return { pass: ok(s), note: ok(s) ? `ひな形 ${formTpl.key}` : text(s) };
});
check('授業(フォーム)', 'フォームを閉じる → 終える (lesson.closeForms / end)', () => {
  const id = nativeIds[nativeIds.length - 1];
  const a = op('lesson.closeForms', { userId, lessonId: id });
  const b = op('lesson.end', { userId, lessonId: id });
  return { pass: ok(a) && ok(b), note: ok(a) && ok(b) ? '' : text(ok(a) ? b : a) };
});

// ---------------- 後片付け (授業は消し、作ったフォーム・シート・画像はゴミ箱へ) ----------------
nativeIds.forEach((id, i) => check('後片付け', `授業を消す ${i + 1} (lesson.delete)`, () => { const r = op('lesson.delete', { userId, lessonId: id }); return { pass: ok(r), note: ok(r) ? '' : text(r) }; }));
check('後片付け', '作ったフォーム・シート・画像をゴミ箱へ (dev.trashTestFiles)', () => {
  const r = op('dev.trashTestFiles', {});
  return { pass: ok(r) && r.count > 0, note: ok(r) ? `${r.count} 件` : text(r) };
});

const failed = results.filter((r) => !r.pass);
console.log(`\n${results.length - failed.length} / ${results.length} 項目 OK`);
if (failed.length) process.exit(1);
