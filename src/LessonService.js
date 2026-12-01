/**
 * @fileoverview LessonService - 授業 (lesson) の作成・進行・archive。
 *   状態機械: draft (wizard 編集中) → active (Form 生成済み・授業中) → completed (archive 済み)
 *   owner-only auth (管理者は listLessons のみ全件取得可)。
 */

/* global acquireCacheLock_, releaseCacheLock_, answerSheetStructLockKey_, openDatabase, openSpreadsheet, getCurrentEmail, isAdministrator, findUserByEmail_, findUserById_, getUserConfig, findPublishedBoardOwner_, createTemplateForm, applyConfigPatch_, getPublishedSheetData, getPublishedSheetDataForProfile_, getAllUsers_, getConfigOrDefault, getCachedProperty_, bumpBoardDataVersion_, emailToShortHash_, LESSONS_SHEET_HEADERS, LESSON_RESPONSES_SHEET_HEADERS, deepClone, createSuccessResponse, createErrorResponse, createExceptionResponse, createUserNotFoundError, createAuthError, isBoardCollaborator_, logError_, sanitizeQuadrantLabels, saveToCacheWithSizeCheck_, withStampedeGuard_, packJsonForCache_, unpackJsonFromCache_, prewarmBoardDataCache_, getColumnAnalysis, invalidateSheetRowCountCache_, formatTimestamp, clearDatabaseUserCache_ */

// schemaVersion を bump するときは migration 計画を必ず書く。Phase 1 = 1。
const LESSON_SCHEMA_VERSION = 1;
// Sheets 1 cell 文字数上限 50000 に対する defensive cap。lessonJson が超えるなら save reject。
//   回答アーカイブは lesson_responses シートに分離済みなので、ここに残るのは
//   定義 + 遷移履歴 + 範囲ポインタ (~4KB) のみ。この guard は通常発火しない。
const LESSON_JSON_MAX_BYTES = 45000;
// 回答アーカイブの置き場所。1 回答 = 1 行 (schema は LESSON_RESPONSES_SHEET_HEADERS)。
//   snapshot ポインタは sheet 名を持つので、将来 lesson_responses_2027 のような
//   年次シートへ移行しても過去ポインタはそのまま読める。
const LESSON_RESPONSES_SHEET = 'lesson_responses';
// startLesson 内部の double-click 防止 lock。
const LESSON_START_LOCK_TIMEOUT_MS = 5000;

// ----- 授業モード (native 入力) -----
//
// Google Form を経由せず、回答ボードの画面から直接投稿する phase の入力経路。
// Why Form を使わないか: 「最初の自分を見ながら、もう一度置く」体験は Form では作れない
//   (Form 画面に自分の過去は存在しない)。児童の同定も Form の氏名欄ではなく
//   Session の email で行うため、表記ゆれによる突合ミスが原理的に起きない。
//
// 回答シートの列は Form 回答シートと同じ形に揃える。こうすることで
// getPublishedSheetData / renderMatrix / snapshot capture が一切の分岐なしに動く。
const LESSON_NATIVE_SHEET_HEADERS = [
  'タイムスタンプ', 'メールアドレス', 'クラス', '名前', '横軸', '縦軸', '理由', '加わったこと'
];
// 列推定 (inferColumnRoles) を通さず、この固定 index を columnMapping に直接入れる。
//   native シートは我々が作るので、列の意味は最初から確定している。
// native phase の columnMapping。
//   validateMapping の規約に合わせる (実際に稼働している matrix ボードと同じ形):
//     - answer は必須列
//     - numericX / numericY だけ重複が免除される (「立場」列を answer としても
//       numericX としても見る、という設計が意図されている)
//     - answer と reason が同じ列だと「列インデックスに重複があります」で
//       config 保存が落ちる = 教師が「開始」を押した瞬間に失敗する
//   matrix / numberline は「回答 = 座標」なので answer を軸列に、本文は reason。
//   board / pie は自由記述そのものが回答なので answer を本文列に置く。
function __nativeColumnMapping_(formTemplate) {
  const base = { email: 1, class: 2, name: 3 };
  if (formTemplate === 'board' || formTemplate === 'pie') {
    return Object.assign({}, base, { answer: 6 });
  }
  const m = Object.assign({}, base, { numericX: 4, answer: 4, reason: 6 });
  if (formTemplate === 'matrix') m.numericY = 5;
  return m;
}

const LESSON_NATIVE_COL_EMAIL = 2;   // 1-based (getRange 用)
const LESSON_NATIVE_COL_NAME = 4;    // 1-based

// 画面の権能。教師のフェーズ送りが、全児童の画面で「何ができるか」を決める。
//   Why 権能を phase に持たせるか: 「アプリが議論を代替しない」「先入観より先に自分の考えを持つ」
//   は機能の有無では守れない。見えるもの・できることをフェーズが制御して初めて構造で保証される。
const LESSON_SCREEN_ROLES = Object.freeze({
  INPUT: 'input',       // 自分の考えを入力。他者は見えない (先入観の遮断)
  BROWSE: 'browse',     // 学級の分布と理由を読む。入力はロック
  DISCUSS: 'discuss',   // 端末は停止。対話の時間 (アプリが黙る)
  REINPUT: 'reinput',   // 自分の ● を見ながら ★ を置き直す + 加わったことを書く
  REFLECT: 'reflect'    // 自分の航跡と自分の言葉だけ。学級の分布は出さない
});
const LESSON_INPUT_ROLES = [LESSON_SCREEN_ROLES.INPUT, LESSON_SCREEN_ROLES.REINPUT];
// 理由 / 加わったこと の文字数上限 (Sheets セル上限ではなく、児童が書く現実的な長さ)。
const LESSON_ANSWER_TEXT_MAX = 500;
// Auto-archive thresholds (unpublishBoard hook)。
const LESSON_AUTO_ARCHIVE_MIN_MS = 5 * 60 * 1000;        // < 5 分 = テスト操作とみなして skip
const LESSON_AUTO_ARCHIVE_MIN_RESPONSES = 1;             // 0 回答 = 授業として成立してない

// ----- 内部 CRUD: lessons シートに対する row-level 操作 -----

// Why: SA-backed spreadsheet proxy の getSheetByName('lessons') は sheet 不存在でも
//   proxy オブジェクトを返してしまい、実際に getValues() するまで失敗を検出できない。
//   getSheets() で実存をチェックしてから handle を返す。
// 「DB にこのシートがあるか」は一度 true になれば変わらない (削除は運用で起きない)。
//   getSheets は Sheets API の metadata read 1 回で、児童の polling ごとに払うと quota を食う。
//   true だけを 10 分 cache し、false は cache しない (作成直後に読めるように)。
const DB_SHEET_EXISTS_TTL_S = 600;
function __dbSheetExists_(spreadsheet, name) {
  const cacheKey = 'db_sheet_exists_' + name;
  if (typeof CacheService !== 'undefined') {
    try {
      if (CacheService.getScriptCache().get(cacheKey) === '1') return true;
    } catch (_) { /* cache 不通は機能的に無害 (下で実体を読む) */ }
  }
  try {
    const sheets = (spreadsheet.getSheets ? spreadsheet.getSheets() : []) || [];
    const exists = sheets.some(s => {
      try { return s.getName && s.getName() === name; }
      catch (_) { return false; }
    });
    if (exists && typeof CacheService !== 'undefined') {
      try { CacheService.getScriptCache().put(cacheKey, '1', DB_SHEET_EXISTS_TTL_S); }
      catch (_) { /* cache 不通は機能的に無害 (次回また読む) */ }
    }
    return exists;
  } catch (_) { return false; }
}

function __lessonsSheetExists_(spreadsheet) {
  return __dbSheetExists_(spreadsheet, 'lessons');
}

// 回答アーカイブシートの handle。__getLessonsSheet_ と同じ lazy bootstrap 方式。
//   (ensureDeploymentBootstrap_ が配置の初回にそろえるので、実運用で作る側が走ることは稀)。
function __getResponsesSheet_(opts) {
  const spreadsheet = openDatabase();
  if (!spreadsheet) return null;
  if (!__dbSheetExists_(spreadsheet, LESSON_RESPONSES_SHEET)) {
    if (!opts || !opts.createIfMissing) return null;
    try {
      const newSheet = spreadsheet.insertSheet(LESSON_RESPONSES_SHEET);
      if (newSheet && newSheet.appendRow) newSheet.appendRow(LESSON_RESPONSES_SHEET_HEADERS);
    } catch (createErr) {
      logError_('__getResponsesSheet_:create', createErr);
      return null;
    }
  }
  return spreadsheet.getSheetByName(LESSON_RESPONSES_SHEET) || null;
}

/**
 * 回答アーカイブを lesson_responses へ「連続した行範囲」として追記し、ポインタを返す。
 *
 * @param {string} lessonId
 * @param {number} phaseIndex
 * @param {Array} projectedRows - __projectBoardRowForExport_ 済みの行 (PII なし)
 * @returns {Object|null} { sheet, startRow, rowCount } / 書けなければ null
 *
 * 整合性の要:
 *   - 追記は 1 回の setValues で行う (getLastRow の次の行から連続した範囲)。
 *   - 再 capture 時に旧範囲の行は残る (孤児行)。ポインタが差し替わるだけなので無害で、
 *     読み出しは lessonId + phaseIndex を照合するため誤読もしない。
 */
function __writeArchiveRows_(lessonId, phaseIndex, projectedRows) {
  if (!projectedRows || projectedRows.length === 0) {
    return { sheet: null, startRow: -1, rowCount: 0 };
  }
  const sheet = __getResponsesSheet_({ createIfMissing: true });
  if (!sheet) return null;
  const values = projectedRows.map(r => [
    lessonId,
    phaseIndex,
    (typeof r.rowIndex === 'number') ? r.rowIndex : '',
    r.timestamp || '',
    r.class || '',
    (r.answer === null || r.answer === undefined) ? '' : r.answer,
    (r.reason === null || r.reason === undefined) ? '' : r.reason,
    (typeof r.numericX === 'number') ? r.numericX : '',
    (typeof r.numericY === 'number') ? r.numericY : ''
  ]);
  // 行を決めて書く間だけ key の lock を取る (フェーズ送り・終了・取り直しが重なっても範囲がかぶらない)。
  //   __withLessonLock_ (ScriptLock) の中からは呼ばないこと: acquireCacheLock_ も check+put のために
  //   ScriptLock を一瞬取って外すので、外側の ScriptLock まで外れてしまう。
  const lockToken = (typeof acquireCacheLock_ === 'function')
    ? acquireCacheLock_(LESSON_RESPONSES_APPEND_LOCK_, { ttlSec: 30, waitMs: 10000 })
    : 'nolock';
  if (!lockToken) {
    console.warn('__writeArchiveRows_: 追記の順番待ちが長すぎて書けませんでした', { lessonId, phaseIndex });
    return null;
  }
  try {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, values.length, values[0].length).setValues(values);
    return { sheet: LESSON_RESPONSES_SHEET, startRow, rowCount: values.length };
  } catch (err) {
    logError_('__writeArchiveRows_', err);
    return null;
  } finally {
    if (typeof releaseCacheLock_ === 'function') releaseCacheLock_(LESSON_RESPONSES_APPEND_LOCK_, lockToken);
  }
}
const LESSON_RESPONSES_APPEND_LOCK_ = 'lesson_responses_append_lock';

function __getLessonsSheet_(opts) {
  const spreadsheet = openDatabase();
  if (!spreadsheet) return null;
  const exists = __lessonsSheetExists_(spreadsheet);
  if (!exists) {
    if (!opts || !opts.createIfMissing) return null;
    // Lazy bootstrap: DB に lessons sheet が無いとき、初回 write 時に作る。
    try {
      const dbId = typeof getCachedProperty_ === 'function' ? getCachedProperty_('DATABASE_SPREADSHEET_ID') : null;
      if (!dbId) return null;
      const ss = SpreadsheetApp.openById(dbId);
      const newSheet = ss.insertSheet('lessons');
      newSheet.appendRow(LESSONS_SHEET_HEADERS);
    } catch (createErr) {
      logError_('__getLessonsSheet_:create', createErr);
      return null;
    }
  }
  return spreadsheet.getSheetByName('lessons') || null;
}

// シートの列インデックス map を生成 (header 行を読んで {col → index})。
function __lessonColumns_(sheet) {
  const headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  headerRow.forEach((h, i) => { map[String(h)] = i; });
  return map;
}

function __rowToLesson_(row, cols) {
  const lessonJsonRaw = row[cols.lessonJson];
  let lessonJson = {};
  let parseError = null;
  try { lessonJson = lessonJsonRaw ? JSON.parse(lessonJsonRaw) : {}; }
  catch (parseErr) {
    // Why parseError exposure: 旧コードは parse 失敗を {} で隠していたため、callers が
    //   その lesson を save-back すると corrupted-but-recoverable な lessonJson を {} で
    //   全上書きする data-loss 経路があった。parseError を露出させ、上位の __updateLessonRow_
    //   等が「parse 失敗 lesson は save しない」判定を入れられるようにする。
    logError_('__rowToLesson_:parseLessonJson', parseErr);
    parseError = parseErr.message || String(parseErr);
    lessonJson = {};
  }
  return {
    lessonId: row[cols.lessonId],
    userId: row[cols.userId],
    name: row[cols.name],
    state: row[cols.state],
    createdAt: row[cols.createdAt],
    startedAt: row[cols.startedAt] || null,
    endedAt: row[cols.endedAt] || null,
    schemaVersion: Number(row[cols.schemaVersion]) || LESSON_SCHEMA_VERSION,
    sizeBytes: Number(row[cols.sizeBytes]) || 0,
    etag: row[cols.etag] || null,
    lessonJson,
    parseError
  };
}

/**
 * lessons シートを 1 回の読みで丸ごと取る (header + 全行)。
 *
 * Why 1 回か: 以前は getLastRow (寸法) + TextFinder + header + 該当行 の 4 呼び出しで
 *   1 件を引いていた。lessons はテナントあたり数十行なので、全行を 1 回で読んで
 *   メモリ上で探す方が Sheets API の read 回数が 1/4 になる (quota は read 回数で数える)。
 * @returns {{sheet:Object, cols:Object, rows:Array}|null} rows[i] はシートの i+2 行目
 */
function __readLessonsTable_() {
  const sheet = __getLessonsSheet_();
  if (!sheet) return null;
  const data = (sheet.getDataRange ? sheet.getDataRange().getValues() : []) || [];
  const header = data[0] || [];
  const cols = {};
  header.forEach((h, i) => { cols[String(h)] = i; });
  return { sheet, cols, rows: data.slice(1) };
}

function __findLessonById_(lessonId) {
  try {
    const table = __readLessonsTable_();
    // 表が読めなかった (sheet 無し / 429 で見出しすら無い) は null = 「分からない」。
    if (!table || !table.cols || Object.keys(table.cols).length === 0) return null;
    const idCol = table.cols.lessonId != null ? table.cols.lessonId : 0;
    for (let i = 0; i < table.rows.length; i++) {
      if (table.rows[i][idCol] === lessonId) {
        return { rowIndex: i + 2, lesson: __rowToLesson_(table.rows[i], table.cols), cols: table.cols, sheet: table.sheet };
      }
    }
    // 表は読めたが居ない = 削除済。「分からない」(null) と区別して返す。
    //   Why: config.activeLessonId が消えた授業を指したままだと、児童の poll ごとに
    //   「行が無い → cache しない → lessons シートを丸ごと読む」が続き、quota を焼いていた。
    return { notFound: true, lesson: null };
  } catch (error) {
    logError_('__findLessonById_', error);
    return null;
  }
}

// viewer (児童) の読み経路が使う lesson 行の短期 cache。
//   Why: 「考える」で 30 人が投稿し、「出会う」「ふりかえる」で 30 人が自分の記録を読むたびに
//   lessons シート全体を Sheets API で読んでいた (投稿 1 件 = lessons 2 read)。フェーズは
//   教師が進めたときにしか変わらないので、短期 cache + 書き込み側の明示 invalidate で足りる。
//   write 経路 (__updateLessonRow_ / __deleteLessonRow_) は rowIndex が要るので常に実読み。
// Why 60 秒か: 行を書く経路はすべて __invalidateLessonRecord_ を通るので、TTL は鮮度ではなく
//   「書き込みが無いときの読み直し間隔」だけを決める。15 秒だと教師の回答一覧 (10 秒 polling) が
//   2 回に 1 回 miss し、そのたびに lessons シート全体を読んでいた。
const LESSON_RECORD_CACHE_TTL_S = 60;
const LESSON_RECORD_LATEST_TTL_S = 120;
// key に版番号を含める (board data cache と同じ方式)。
//   Why remove だけでは足りないか: 教師の setValues の直前に読み始めた児童の loader が、
//   remove の「後」に古い行を put し直すと、古いフェーズが 60 秒固定される (投稿が前の
//   フェーズのシートに受理される)。版を上げれば古い loader が書く key は誰も読まない。
function __lessonRecordVersion_(lessonId) {
  if (typeof CacheService === 'undefined') return '0';
  try { return String(CacheService.getScriptCache().get('lesson_rec_ver_' + lessonId) || '0'); }
  catch (_) { return '0'; }
}
function __lessonRecordCacheKey_(lessonId) {
  return 'lesson_rec_' + lessonId + ':v' + __lessonRecordVersion_(lessonId);
}

// lesson 行を書いた側が呼ぶ (__updateLessonRow_ / __deleteLessonRow_ に集約済)。
function __invalidateLessonRecord_(lessonId) {
  if (!lessonId || typeof CacheService === 'undefined') return;
  try {
    const cache = CacheService.getScriptCache();
    const key = __lessonRecordCacheKey_(lessonId);
    cache.remove(key);
    cache.remove(key + ':latest');
    const cur = Number(cache.get('lesson_rec_ver_' + lessonId) || 0);
    cache.put('lesson_rec_ver_' + lessonId, String(cur + 1), 21600);
  } catch (_) { /* cache 不通は機能的に無害 (TTL 60 秒で切れる) */ }
}

/**
 * 読み経路用: lesson 行を短期 cache 越しに引く。戻り値は { lesson } だけ
 * (sheet / rowIndex / cols は write の関心事で、cache すると古い rowIndex に書く事故になる)。
 * 同時 miss は withStampedeGuard_ が 1 件に絞る (フェーズ切替直後の 30 人同時読みが対象)。
 *
 * @param {string} lessonId
 * @param {Object} [opts]
 * @param {boolean} [opts.noStale] - flight 中でも直前の結果を返さない (投稿の権能検証用)
 * @returns {{lesson:Object}|null}
 */
function __findLessonByIdCached_(lessonId, opts) {
  if (!lessonId) return null;
  const load = () => {
    const found = __findLessonById_(lessonId);
    if (found && found.notFound) return { lesson: null, notFound: true };   // 削除済 (cache する)
    return found && found.lesson ? { lesson: found.lesson } : null;
  };
  if (typeof withStampedeGuard_ !== 'function') return load();
  const key = __lessonRecordCacheKey_(lessonId);
  return withStampedeGuard_({
    key,
    ttl: LESSON_RECORD_CACHE_TTL_S,
    loader: load,
    // parse に失敗した行は cache しない (壊れた lessonJson を 15 秒固定しない)。
    //   「居ない」(notFound) は cache する: 消した授業を 30 人が 5 秒ごとに探し続けない。
    isCacheable: (v) => Boolean(v && ((v.lesson && !v.lesson.parseError) || v.notFound)),
    latestKey: key + ':latest',
    latestTtl: LESSON_RECORD_LATEST_TTL_S,
    allowStale: !(opts && opts.noStale),
    waitMs: 300,
    waitTries: 3
  });
}

// lessonJson を 1 回 stringify して json / sizeBytes / etag を返す。
//   sizeBytes は char-based (Sheets cell 上限 50000 char に対する defensive cap)。
//   etag は ConfigService と同じ ISO+uuid 形式 (時刻ベース optimistic lock)。
function __serializeLessonJson_(lessonJson) {
  const json = JSON.stringify(lessonJson || {});
  const sizeBytes = json.length;
  if (sizeBytes > LESSON_JSON_MAX_BYTES) {
    throw new Error(`LESSON_TOO_LARGE: ${sizeBytes} chars > ${LESSON_JSON_MAX_BYTES} (Sheets cell 50000 char 上限対策)`);
  }
  const etag = new Date().toISOString() + '_' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  return { json, sizeBytes, etag };
}

function __buildLessonRow_(record, cols, serialized) {
  const row = new Array(Object.keys(cols).length).fill('');
  row[cols.lessonId] = record.lessonId;
  row[cols.userId] = record.userId;
  row[cols.name] = record.name;
  row[cols.state] = record.state;
  row[cols.createdAt] = record.createdAt;
  row[cols.startedAt] = record.startedAt || '';
  row[cols.endedAt] = record.endedAt || '';
  row[cols.schemaVersion] = LESSON_SCHEMA_VERSION;
  row[cols.sizeBytes] = serialized.sizeBytes;
  row[cols.etag] = serialized.etag;
  row[cols.lessonJson] = serialized.json;
  return row;
}

function __createLessonRow_(record) {
  // write path: 既存 DB に lessons sheet が無ければ lazy bootstrap で作成。
  const sheet = __getLessonsSheet_({ createIfMissing: true });
  if (!sheet) return createErrorResponse('lessons sheet not initialized');
  const cols = __lessonColumns_(sheet);
  const serialized = __serializeLessonJson_(record.lessonJson);
  sheet.appendRow(__buildLessonRow_(record, cols, serialized));
  return { ...record, sizeBytes: serialized.sizeBytes, etag: serialized.etag, schemaVersion: LESSON_SCHEMA_VERSION };
}

// 全 lesson sheet write を serialize する ScriptLock wrapper。
//   GAS LockService は per-key lock 非対応なので script-wide が唯一の選択。
//   acquire / 5s timeout / finally-release の boilerplate を 1 箇所に集約し、
//   __updateLessonRow_ / __deleteLessonRow_ は body だけ lambda で渡す。
function __withLessonLock_(fn) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    locked = lock.tryLock(5000);
    if (!locked) {
      return createErrorResponse('別の処理が実行中です。少し待ってから再試行してください。', null, { error: 'LOCK_TIMEOUT' });
    }
    return fn();
  } finally {
    if (locked) {
      try { lock.releaseLock(); } catch (e) { console.warn('__withLessonLock_ releaseLock failed:', e.message); }
    }
  }
}

// 既存 row を patch。patch は {state?, name?, startedAt?, endedAt?, lessonJson?}。
//   batch write: 1 setValues 呼び出しで完結 (CLAUDE.md batch ルール)。
//   lessonJson 含む patch なら etag / sizeBytes も更新、そうでないなら lessonJson 列は触らず etag のみ。
//
//   Why LockService: 旧コードは read-modify-write を unlocked で行っていたため、
//   advanceLessonPhase / endLesson / updateLessonDraft の同時クリックで write が lost
//   する data-loss race があった。__withLessonLock_ で lessons sheet 全体を serialize する。
function __updateLessonRow_(lessonId, patch, expectedEtag) {
  return __withLessonLock_(() => {
    const found = __findLessonById_(lessonId);
    if (!found || !found.lesson) return createErrorResponse('lesson not found', null, { error: 'LESSON_NOT_FOUND' });
    if (expectedEtag && found.lesson.etag && found.lesson.etag !== expectedEtag) {
      // Why lowercase: ConfigService.saveUserConfig_ / AdminApis.__applyPublishStateChange_ と
      //   同じ 'etag_mismatch' code に統一。frontend (AdminPanel.js.html) も 1 種類の
      //   コードのみ判定すれば良い (Error envelope audit recommendation #2)。
      return {
        success: false,
        error: 'etag_mismatch',
        message: '別タブで lesson が更新されています。再読込してください。',
        currentEtag: found.lesson.etag
      };
    }
    const { sheet, cols, rowIndex } = found;
    const lessonJson = patch.lessonJson !== undefined ? patch.lessonJson : found.lesson.lessonJson;
    const serialized = __serializeLessonJson_(lessonJson);

    const merged = {
      lessonId: found.lesson.lessonId,
      userId: found.lesson.userId,
      name: patch.name !== undefined ? patch.name : found.lesson.name,
      state: patch.state !== undefined ? patch.state : found.lesson.state,
      createdAt: found.lesson.createdAt,
      startedAt: patch.startedAt !== undefined ? patch.startedAt : found.lesson.startedAt,
      endedAt: patch.endedAt !== undefined ? patch.endedAt : found.lesson.endedAt
    };
    const row = __buildLessonRow_(merged, cols, serialized);
    sheet.getRange(rowIndex, 1, 1, row.length).setValues([row]);
    // 児童の読み経路 (__findLessonByIdCached_) が古いフェーズを返さないよう、書いた直後に捨てる。
    __invalidateLessonRecord_(lessonId);

    return {
      success: true,
      lesson: { ...found.lesson, ...patch, lessonJson, sizeBytes: serialized.sizeBytes, etag: serialized.etag }
    };
  });
}

function __listLessonsForUser_(userId, options = {}) {
  // Read path は sheet 不存在 / API エラーで silently empty を返す (= まだレッスン無し扱い)。
  try {
    const table = __readLessonsTable_();
    if (!table || !table.rows.length) return [];
    const results = [];
    for (let i = 0; i < table.rows.length; i++) {
      const row = table.rows[i];
      if (!options.allUsers && row[table.cols.userId] !== userId) continue;
      results.push(__rowToLesson_(row, table.cols));
    }
    results.sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)));
    return results;
  } catch (error) {
    logError_('__listLessonsForUser_', error);
    return [];
  }
}

function __deleteLessonRow_(lessonId) {
  // Why ScriptLock: deleteRow は行 index を shift する。同時に動いている __updateLessonRow_
  //   は事前に findLessonById_ で取得した rowIndex を保持しているので、その index に対する
  //   setValues が「別の lesson 行」を書き換える data-loss を起こす。__withLessonLock_ で
  //   __updateLessonRow_ と同じ ScriptLock を共有し serialize する。
  return __withLessonLock_(() => {
    try {
      const found = __findLessonById_(lessonId);
      if (!found || !found.lesson) return createErrorResponse('LESSON_NOT_FOUND');
      found.sheet.deleteRow(found.rowIndex);
      __invalidateLessonRecord_(lessonId);
      return { success: true };
    } catch (error) {
      logError_('__deleteLessonRow_', error);
      return createErrorResponse(error && error.message, null, { error: 'DELETE_FAILED' });
    }
  });
}

// ----- Authorization: owner OR admin (write) / owner OR admin OR collaborator (read) -----
// Why admin allowed: listLessons / getKnownClassesForUser など他の lesson read ops は
//   admin に許可しているのに、advance / end / delete / updateDraft だけ admin 拒否すると
//   admin API 経由のサポート操作 (生徒の質問対応や授業データ修復) ができない。SSOT で揃える。
// Why collaborator (v2855+): ボード SS の editor として共有された共同教師は read 用途
//   (getLessonForReview 等) なら lesson を閲覧してよい。 write 用途 (advance/end/delete/
//   updateDraft) は引き続き owner / admin のみ — allowCollaborator=true で明示的に opt-in。

function __requireLessonOwner_(userId, lessonId, options) {
  const allowCollaborator = !!(options && options.allowCollaborator);
  const email = getCurrentEmail();
  if (!email) return { error: createAuthError() };

  const callerUser = findUserByEmail_(email, { requestingUser: email });
  if (!callerUser) return { error: createUserNotFoundError() };

  const isAdmin = isAdministrator(email);
  let isCollaborator = false;
  if (!isAdmin && callerUser.userId !== userId) {
    if (allowCollaborator) {
      const targetUser = (typeof findUserById_ === 'function') ? findUserById_(userId) : null;
      if (targetUser && typeof isBoardCollaborator_ === 'function'
          && isBoardCollaborator_(targetUser, email)) {
        isCollaborator = true;
      }
    }
    if (!isCollaborator) {
      const resourceLabel = (options && options.resourceLabel) || 'lesson';
      return { error: createErrorResponse(`他ユーザーの ${resourceLabel} にはアクセスできません`) };
    }
  }

  if (!lessonId) return { callerUser, isAdmin, isCollaborator };

  // cachedLesson: 読み専用の polling 経路 (授業中の回答一覧) 用。lessons シートを毎回読まない。
  //   戻りの found は { lesson } だけ (rowIndex / sheet を持たない) なので、write 経路では使わない。
  const found = (options && options.cachedLesson)
    ? __findLessonByIdCached_(lessonId)
    : __findLessonById_(lessonId);
  if (!found || !found.lesson) return { error: createErrorResponse('lesson が見つかりません') };
  if (found.lesson.userId !== userId) {
    return { error: createErrorResponse('lesson の所有者が一致しません') };
  }
  return { callerUser, found, isAdmin, isCollaborator };
}

// ----- Lesson テンプレート (Phase 1 は 1 種類固定) -----

// 児童・教師どちらが画面を見ても自然な命名にする。
//
// 設計指針 (2026-05-16 更新):
//   - phase 名は「教師の指導案語」ではなく「児童が黒板で見る語」に揃える。
//     例: 「本時」「導入」「終末」(指導案語) → 「めあて」「みんなで考える」「ふりかえり」(児童語)。
//   - 道徳科学習指導要領も「めあて」「振り返り」を板書に出すことを推奨 (光村図書 / 沖縄県教委)。
//   - このアプリは道徳に限らず全教科 (国語/算数/社会/外国語/総合等) で使われる前提なので、
//     "定番" テンプレは教科ニュートラルにする (旧「道徳・定番」→「授業の定番」)。
//   - 内部 key (doutoku-3phase) は backward-compat のため残置 (UI には出ない slug)。
//
// 出典: 田村学「カリキュラム・マネジメント」(探究3段階) / 光村図書 道徳 Q&A「めあてと振り返り」/
//       沖縄県教委 R4「めあて・振り返り」資料 / 文科省 特別の教科 道徳編。
const LESSON_TEMPLATES = {
  // ---------- 授業モード (画面から直接送る。Form を作らない) ----------
  //
  // Why 4 象限で固定か: 授業を通して 1 つの座標系に揃えると、● 最初 → ★ いま の比較が
  //   位置として成立する。フェーズごとに可視化を変えると変化が追えない。
  // Why 縦軸の既定が「迷い」か: 立場の正誤を軸にすると多数派が正解に見える。確信度を縦に
  //   取ると「立場は同じだが迷いが増えた」という深まりも位置として現れ、かつ優劣がつかない。
  //   横軸は教材で決まるので空欄 (教師が書く)。
  'dialogue-reconsider-5phase': {
    label: '考え、議論する道徳（5段階）',
    description: '考える → 出会う → 議論する → もう一度考える → ふりかえる',
    inputMode: 'native',
    phases: [
      {
        name: '考える', formTemplate: 'matrix', screenRole: LESSON_SCREEN_ROLES.INPUT,
        question: 'いまのあなたの考えは、どこにありますか？',
        templateOptions: { xLow: '', xHigh: '', yLow: '迷いあり', yHigh: '迷いなし' }
      },
      {
        name: '出会う', formTemplate: 'matrix', screenRole: LESSON_SCREEN_ROLES.BROWSE,
        question: '友達はどこに、なぜ置いたのだろう。自分とちがう考えを読んでみよう'
      },
      {
        name: '議論する', formTemplate: 'matrix', screenRole: LESSON_SCREEN_ROLES.DISCUSS,
        question: '考えがちがう友達と、理由をくらべて話そう'
      },
      {
        name: 'もう一度考える', formTemplate: 'matrix', screenRole: LESSON_SCREEN_ROLES.REINPUT,
        question: '話し合ったいま、あなたはどこに立ちますか？'
      },
      {
        name: 'ふりかえる', formTemplate: 'matrix', screenRole: LESSON_SCREEN_ROLES.REFLECT,
        question: '自分の考えは、どう変わった／変わらなかった？'
      }
    ]
  },
  // 短時間版。議論は画面の外で行う前提で「出会う」の中に含める。
  'dialogue-3phase': {
    label: '考え、議論する道徳（3段階・短時間）',
    description: '考える → 出会う → もう一度考える',
    inputMode: 'native',
    phases: [
      {
        name: '考える', formTemplate: 'matrix', screenRole: LESSON_SCREEN_ROLES.INPUT,
        question: 'いまのあなたの考えは、どこにありますか？',
        templateOptions: { xLow: '', xHigh: '', yLow: '迷いあり', yHigh: '迷いなし' }
      },
      {
        name: '出会う', formTemplate: 'matrix', screenRole: LESSON_SCREEN_ROLES.BROWSE,
        question: '友達はどこに、なぜ置いたのだろう。理由を読んで、話してみよう'
      },
      {
        name: 'もう一度考える', formTemplate: 'matrix', screenRole: LESSON_SCREEN_ROLES.REINPUT,
        question: '話し合ったいま、あなたはどこに立ちますか？'
      }
    ]
  },
  // 前後比較だけを取る最小構成。出会う時間は教師が口頭で進める (分布は教師の投影で見せる)。
  'dialogue-2phase': {
    label: '考えの変化（2段階）',
    description: '考える → もう一度考える',
    inputMode: 'native',
    phases: [
      {
        name: '考える', formTemplate: 'matrix', screenRole: LESSON_SCREEN_ROLES.INPUT,
        question: 'いまのあなたの考えは、どこにありますか？',
        templateOptions: { xLow: '', xHigh: '', yLow: '迷いあり', yHigh: '迷いなし' }
      },
      {
        name: 'もう一度考える', formTemplate: 'matrix', screenRole: LESSON_SCREEN_ROLES.REINPUT,
        question: '話し合ったいま、あなたはどこに立ちますか？'
      }
    ]
  },

  // ---------- Google フォーム経由 (集計向け) ----------
  //
  // Why 残すか: 数直線 (1 次元) の立場や、円グラフ / 掲示板の集計は授業モードの 4 象限では
  //   扱えない。フォームは児童の手数が多いので、変化を追う授業は上の授業モードを使う。
  //   フォーム系は各テンプレ内で可視化を 1 種類に揃える (フェーズ間で比較できるように)。
  'before-after-2phase': {
    label: '立場の変化（数直線・2段階）',
    description: '議論のまえ → 議論のあと',
    phases: [
      { name: '議論のまえ', formTemplate: 'numberline', question: 'いまのあなたの立場は？' },
      { name: '議論のあと', formTemplate: 'numberline', question: '議論をしたあと、いまの立場は？' }
    ]
  },
  // 旧名 (doutoku-3phase) を残置。tests と既存 lessonJson の template 参照との互換のため。
  //   実体は「数直線で 3 回立場を取る」構成に揃えた (旧: 数直線 → 4 象限 → 数直線 で比較不能)。
  'doutoku-3phase': {
    label: '立場の変化（数直線・3段階）',
    description: 'はじめの考え → 話し合いのあと → ふりかえり',
    phases: [
      { name: 'はじめの考え', formTemplate: 'numberline', question: 'いまの自分の考えは？' },
      { name: '話し合いのあと', formTemplate: 'numberline', question: '話し合って、いまの考えは？' },
      { name: 'ふりかえり', formTemplate: 'numberline', question: '授業を終えて、いまの考えは？' }
    ]
  },
  'survey-pie': {
    label: 'アンケート（円グラフ）',
    description: '選択肢を 1 回集めて割合を見る',
    phases: [
      { name: 'アンケート', formTemplate: 'pie', question: 'あなたはどれ？' }
    ]
  },
  'survey-board': {
    label: '意見を集める（掲示板）',
    description: '自由記述を 1 回集めて一覧にする',
    phases: [
      { name: '意見', formTemplate: 'board', question: '今日のテーマについて、あなたの考えは？' }
    ]
  }
};

// phase が native 入力かを判定する。phase 個別指定 > lesson 全体の順で解決する。
function __isNativePhase_(phase, lessonJson) {
  if (phase && phase.inputMode) return phase.inputMode === 'native';
  return Boolean(lessonJson && lessonJson.inputMode === 'native');
}

// phase の画面権能。未指定なら 'browse' (= 見るだけ) に倒す。
//   Why 既定を browse にするか: 権能の指定漏れが「誰でも書ける」に倒れると、
//   議論中に投稿できてしまう等、授業の構造が静かに壊れる。安全側は「書けない」。
function __phaseScreenRole_(phase) {
  const role = phase && phase.screenRole;
  const known = Object.keys(LESSON_SCREEN_ROLES).map(k => LESSON_SCREEN_ROLES[k]);
  return known.indexOf(role) >= 0 ? role : LESSON_SCREEN_ROLES.BROWSE;
}

// public: フロントから利用可能なテンプレ一覧を返す (creation dropdown 用)
function listLessonTemplates() {
  return createSuccessResponse('listed', {
    templates: Object.keys(LESSON_TEMPLATES).map((key) => ({
      key,
      label: LESSON_TEMPLATES[key].label,
      description: LESSON_TEMPLATES[key].description,
      phaseCount: LESSON_TEMPLATES[key].phases.length,
      // 選ぶ画面で「画面から直接送る」か「Google フォーム経由」かを見せるため。
      inputMode: LESSON_TEMPLATES[key].inputMode || 'form',
      group: LESSON_TEMPLATES[key].inputMode === 'native' ? 'native' : 'form'
    }))
  });
}

// ----- 公開 API (dispatchAdminOperation 経由) -----

function createLessonDraft(userId, name, template) {
  try {
    const auth = __requireLessonOwner_(userId, null);
    if (auth.error) return auth.error;

    const templateKey = template || 'doutoku-3phase';
    const tpl = LESSON_TEMPLATES[templateKey];
    if (!tpl) return createErrorResponse(`未知のテンプレート: ${templateKey}`);

    const lessonId = 'lesson_' + Utilities.getUuid().slice(0, 12);
    const now = new Date().toISOString();
    const lessonJson = {
      template: templateKey,
      classes: [],
      // 'native' なら Form を作らず画面から直接投稿する (授業モード)。
      inputMode: tpl.inputMode || 'form',
      phases: tpl.phases.map(p => ({
        name: p.name,
        formTemplate: p.formTemplate,
        question: p.question,
        // 画面の権能 (input/browse/discuss/reinput/reflect)。native テンプレのみ持つ。
        screenRole: p.screenRole || '',
        // テンプレートが持つ既定の軸ラベル等 (授業モードの縦軸「迷い」など)。
        templateOptions: p.templateOptions ? deepClone(p.templateOptions) : undefined,
        // Form 生成は startLesson で行うので、draft 時点では空。
        formId: '',
        formUrl: '',
        spreadsheetId: '',
        sheetName: '',
        columnMapping: {},
        displaySettings: {}
      })),
      profileTransitions: [],
      snapshots: [],
      meta: { schemaVersion: LESSON_SCHEMA_VERSION }
    };

    const record = {
      lessonId, userId,
      name: String(name || '').slice(0, 100) || '新しい授業',
      state: 'draft',
      createdAt: now, startedAt: null, endedAt: null,
      lessonJson
    };
    const written = __createLessonRow_(record);
    return createSuccessResponse('lesson draft を作成しました', { lesson: written });
  } catch (error) {
    logError_('createLessonDraft', error);
    return createExceptionResponse(error);
  }
}

// fieldPath ('name', 'classes', 'phases[1].question' 等) を lessonJson にセット。
//   bracket / dot 表記の両方を受け付ける。
function __setByPath_(obj, fieldPath, value) {
  const parts = String(fieldPath).match(/[^.[\]]+/g);
  if (!parts || parts.length === 0) return;
  let cur = obj;
  for (let i = 0; i < parts.length - 1; i++) {
    const key = parts[i];
    const nextKey = parts[i + 1];
    const nextIsIndex = /^\d+$/.test(nextKey);
    if (cur[key] == null || typeof cur[key] !== 'object') {
      cur[key] = nextIsIndex ? [] : {};
    }
    cur = cur[key];
  }
  cur[parts[parts.length - 1]] = value;
}

function updateLessonDraft(userId, lessonId, fieldPath, value, expectedEtag) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;
    const { found } = auth;

    // 実行中でも直してよい項目: 授業モード (native) の classes と、各フェーズの問いの文。
    //   Why: native の classes は児童がクラスを選ぶための選択肢で、回答シートや Form の
    //   構造には関わらない (シートは授業ごと、クラス列は文字列)。問いの文も児童画面が
    //   phase 応答のたびに lessonJson から読むだけで、回答の列や集計には関わらない。
    //   複数学級で 1 つの授業を回すとき、1 学級目の反省で次の学級の問いを直せるようにする。
    //   Form 経由の授業は Form 作成時に焼き込むので、開始後の変更は Form に届かない = 従来どおり draft のみ。
    const activeEditable = found.lesson.state === 'active'
      && (fieldPath === 'classes' || fieldPath === 'focusWords'
        || /^phases(?:\.|\[)\d+\]?\.question$/.test(String(fieldPath)))
      && __isNativePhase_({}, found.lesson.lessonJson || {});
    if (found.lesson.state !== 'draft' && !activeEditable) {
      return createErrorResponse('FORBIDDEN_STATE: draft 状態でのみ編集できます');
    }

    // top-level の name 列はシート列としても保持しているので別ルートで反映。
    const isNameField = fieldPath === 'name';
    const newName = isNameField
      ? (String(value || '').slice(0, 100) || '新しい授業')
      : found.lesson.name;
    const lessonJson = isNameField
      ? { ...found.lesson.lessonJson }
      : deepClone(found.lesson.lessonJson || {});
    // 注目する言葉は、形をここで整える (配列・重複なし・数と長さの上限)。先生の一覧の「おすすめ」
    //   にしか使わないので、実行中でも直せる (児童の画面にも回答シートにも関わらない)。
    if (!isNameField) __setByPath_(lessonJson, fieldPath, fieldPath === 'focusWords' ? __normalizeFocusWords_(value) : value);
    // 対象の学級を変えた時刻。学級ごとに「出会うへ進んだあと」を数え直す (__lessonInputLockedAfterBrowse_)。
    if (fieldPath === 'classes'
        && JSON.stringify((found.lesson.lessonJson || {}).classes || []) !== JSON.stringify(lessonJson.classes || [])) {
      lessonJson.classesChangedAt = new Date().toISOString();
    }

    // Why: IME 入力中など、同じ値が複数回送られてくるケースがある。
    //   既存値と一致するなら sheet 書き込みを skip して I/O と etag 進行を抑制。
    const beforeJson = JSON.stringify(found.lesson.lessonJson || {});
    const afterJson = JSON.stringify(lessonJson);
    if (beforeJson === afterJson && (!isNameField || newName === found.lesson.name)) {
      return createSuccessResponse('unchanged', { lesson: found.lesson });
    }

    const patch = isNameField ? { lessonJson, name: newName } : { lessonJson };
    const result = __updateLessonRow_(lessonId, patch, expectedEtag);
    if (!result.success) return createErrorResponse(result.message || result.error, null, { error: result.error });
    // 実行中の classes・問いの変更は児童の phase 応答に載るので、cache を捨てて次の polling で届ける。
    if (activeEditable) __invalidateViewerLessonPhase_(userId);
    return createSuccessResponse('updated', { lesson: result.lesson });
  } catch (error) {
    logError_('updateLessonDraft', error);
    return createExceptionResponse(error);
  }
}

/**
 * 回答ボード (mode=view) の phase pill 用に、実行中の授業の最小情報だけを返す。
 *
 * Why 専用 API: 生徒は 5 秒ごとに getPublishedSheetData を叩く。そこへ授業情報を
 *   相乗りさせると、生徒に不要なデータを配りながら lessons シートを 5 秒ごとに読む
 *   ことになる。教師が明示的に呼ぶ経路として切り出す。
 * Why owner 限定: 切替は授業の進行そのもの。閲覧者に見せる情報ではない。
 *
 * @returns {Object} 実行中の授業が無ければ data フィールドを付けない (これは正常系)
 */
function getActiveLessonNav(targetUserId) {
  try {
    const userId = targetUserId || null;
    if (!userId) return createErrorResponse('userId is required');
    // lessonId を渡さない = 「この user の lesson を触る権限があるか」だけを見る。
    const auth = __requireLessonOwner_(userId, null);
    if (auth.error) return auth.error;

    // 一覧の行は lessonJson を含むので、active の行をそのまま使う。
    //   Why: 以前は listLessons (lessons シート 1 読み) のあと __findLessonById_ でもう 1 回
    //   同じシートを読んでいた。教師のボードはこれを polling ごとに呼ぶので、授業中の教師 1 人が
    //   児童 2 人分の read quota を使っていた (2026-10 監査)。
    const lessons = __listLessonsForUser_(userId);
    // ボードのフェーズ表示が操作するのは、ボードにつながっている授業だけ。開始中の授業が
    //   2 つあるとき「新しい方」を返すと、ボードが映す授業と違う授業を送ってしまう。
    //   config を読めないときだけ従来どおり新しい方を返す (表示を消さない。送ればサーバが断る)。
    const boardLessonId = __boardLessonId_(userId);
    const active = (boardLessonId === null)
      ? lessons.find(l => l && l.state === 'active')
      : lessons.find(l => l && l.state === 'active' && l.lessonId === boardLessonId);
    if (!active) return createSuccessResponse('no active lesson', null);
    const lessonJson = active.lessonJson || {};
    const phases = Array.isArray(lessonJson.phases) ? lessonJson.phases : [];

    return createSuccessResponse('loaded', {
      lessonId: active.lessonId,
      name: active.name || '',
      activePhaseIndex: __activePhaseIndex_(lessonJson),
      phases: phases.map((p, i) => ({
        index: i,
        name: (p && p.name) || ('フェーズ ' + (i + 1)),
        formTemplate: (p && p.formTemplate) || '',
        // ボード上の切替直後に、polling を待たず教師の画面を新フェーズに合わせるため。
        screenRole: __phaseScreenRole_(p || {}),
        question: (p && p.question) || ''
      }))
    });
  } catch (error) {
    logError_('getActiveLessonNav', error);
    return createExceptionResponse(error);
  }
}

function listLessons(userId) {
  try {
    const access = __requireLessonOwner_(userId, null, { resourceLabel: 'lesson 一覧' });
    if (access.error) return access.error;

    const lessons = __listLessonsForUser_(userId);
    // 開始中の授業が 2 つあるとき、どちらがボードにつながっているかを一覧で見せる (null = 不明)。
    const boardLessonId = __boardLessonId_(userId);
    // 軽量化: 一覧では heavy な snapshots / profileTransitions は除外。
    const summaries = lessons.map(l => ({
      lessonId: l.lessonId,
      name: l.name,
      state: l.state,
      createdAt: l.createdAt,
      startedAt: l.startedAt,
      endedAt: l.endedAt,
      classes: (l.lessonJson && l.lessonJson.classes) || [],
      phaseCount: (l.lessonJson && Array.isArray(l.lessonJson.phases)) ? l.lessonJson.phases.length : 0,
      // 一覧で「実行中 · 考える」と現在地を出すため。授業モードかどうかも一覧の文言で使う。
      inputMode: (l.lessonJson && l.lessonJson.inputMode) || 'form',
      activePhaseIndex: __activePhaseIndex_(l.lessonJson || {}),
      currentPhaseName: (() => {
        const ph = (l.lessonJson && Array.isArray(l.lessonJson.phases)) ? l.lessonJson.phases : [];
        const cur = ph[__activePhaseIndex_(l.lessonJson || {})];
        return (cur && cur.name) || '';
      })(),
      onBoard: boardLessonId !== null && l.state === 'active' && l.lessonId === boardLessonId,
      etag: l.etag
    }));
    return createSuccessResponse('listed', { lessons: summaries, boardLessonId });
  } catch (error) {
    logError_('listLessons', error);
    return createExceptionResponse(error);
  }
}

/**
 * 過去レッスンの classes フィールドを集約して unique class 名を返す。
 * Wizard UI が「以前使ったクラス」候補を出すために使う (= テキスト入力を最小化)。
 * createdAt 降順で見て、新しい順で重複排除 → 直近で使ったクラスが先頭に並ぶ。
 */
function getKnownClassesForUser(userId) {
  try {
    const access = __requireLessonOwner_(userId, null, { resourceLabel: 'class 一覧' });
    if (access.error) return access.error;

    const lessons = __listLessonsForUser_(userId); // createdAt 降順済
    const seen = new Set();
    const classes = [];
    lessons.forEach((lesson) => {
      const list = (lesson.lessonJson && lesson.lessonJson.classes) || [];
      list.forEach((c) => {
        const key = String(c || '').trim();
        if (!key || seen.has(key)) return;
        seen.add(key);
        classes.push(key);
      });
    });
    return createSuccessResponse('listed', { classes });
  } catch (error) {
    logError_('getKnownClassesForUser', error);
    return createExceptionResponse(error);
  }
}

function getLessonForReview(userId, lessonId) {
  try {
    // read 用途なので collaborator (ボード SS editor) にも許可 (v2855+)。
    const auth = __requireLessonOwner_(userId, lessonId, { allowCollaborator: true });
    if (auth.error) return auth.error;
    // active / completed どちらも review 可。draft は wizard で開く方が自然。
    // アーカイブ行はポインタ経由で読み戻す (クライアントは rows が埋まった snapshot を期待する)。
    __hydrateLessonSnapshots_(auth.found.lesson);
    // 授業中の画面 (管理パネル) が「この授業はボードにつながっているか」を出すため (null = 不明)。
    return createSuccessResponse('loaded', {
      lesson: auth.found.lesson,
      boardLessonId: auth.found.lesson.state === 'active' ? __boardLessonId_(userId) : null
    });
  } catch (error) {
    logError_('getLessonForReview', error);
    return createExceptionResponse(error);
  }
}

/**
 * snapshot のポインタ {sheet, startRow, rowCount} から lesson_responses の行を読み戻し、
 * snapshots[].rows を埋める (in-place)。旧形式 (rows 同居) の snapshot は触らない。
 *
 * 読み取り量はポインタの範囲だけ (1 フェーズ ≈ 数百セル)。シート全件は読まない。
 * Why 照合ガード: 行の物理削除やシートの手編集でポインタがずれた場合、範囲読みは
 *   「別の授業の行」を返しうる。lessonId + phaseIndex を各行で照合し、他授業の回答を
 *   振り返りに混ぜる事故を構造的に塞ぐ (ずれた行は静かに落ち、rows が減るだけ)。
 */
function __hydrateLessonSnapshots_(lesson) {
  const lessonJson = lesson && lesson.lessonJson;
  const snaps = (lessonJson && Array.isArray(lessonJson.snapshots)) ? lessonJson.snapshots : [];
  const targets = snaps.filter(sn => sn && sn.sheet && sn.startRow > 0 && sn.rowCount > 0
    && (!Array.isArray(sn.rows) || sn.rows.length === 0));
  if (targets.length === 0) return;

  const spreadsheet = openDatabase();
  if (!spreadsheet) return;

  for (const sn of targets) {
    try {
      const sheet = spreadsheet.getSheetByName(sn.sheet);
      if (!sheet) { sn.reason = 'ARCHIVE_SHEET_MISSING:' + sn.sheet; continue; }
      const values = sheet.getRange(sn.startRow, 1, sn.rowCount, __archiveReadWidth_(sheet)).getValues() || [];
      __useShownArchiveTimestamps_(sheet, sn.startRow, values);
      sn.rows = values
        .filter(v => String(v[0]) === String(lesson.lessonId) && Number(v[1]) === Number(sn.phaseIndex))
        .map(__archiveValuesToRow_);
      if (sn.rows.length !== sn.rowCount) {
        sn.reason = 'ARCHIVE_POINTER_DRIFT:' + sn.rows.length + '/' + sn.rowCount;
      }
    } catch (err) {
      logError_('__hydrateLessonSnapshots_', err);
      sn.reason = 'ARCHIVE_READ_FAILED';
      sn.rows = [];
    }
  }
}

/**
 * 過去レッスンを「テンプレ的に複製」して新規 draft を作る。
 *   - phases の構造 (name / formTemplate / question / screenRole / templateOptions) と
 *     lessonJson.inputMode は引き継ぐ (授業モードの授業が Form の授業にならないように)
 *   - Form / SS / native の回答先 / classes / snapshots / profileTransitions は strip (新規授業 = 別の回答先)
 *   - 旧版のクラス構成は明示的に引き継ぎたいケースもあるので options.copyClasses=true で復元
 *   - name は元 name + " (コピー)"。ユーザーは Step 1 で書き換えられる。
 */
function duplicateLesson(userId, sourceLessonId, options) {
  try {
    const auth = __requireLessonOwner_(userId, sourceLessonId);
    if (auth.error) return auth.error;
    const src = auth.found.lesson;
    const opts = options || {};

    const srcPhases = (src.lessonJson && src.lessonJson.phases) || [];
    const newPhases = srcPhases.map((p) => ({
      name: p.name,
      formTemplate: p.formTemplate,
      question: p.question,
      // 画面の権能 (input/browse/discuss/reinput/reflect)。落とすと授業モードの児童画面が
      //   何もできなくなり、submitLessonAnswer のサーバ検証も通らない。
      screenRole: p.screenRole || '',
      // phase 個別の入力方式 (__isNativePhase_ が lesson 全体より先に見る)。持つ時だけ写す。
      ...(p.inputMode ? { inputMode: p.inputMode } : {}),
      // templateOptions (軸ラベル / 選択肢) は教師の意図そのものなので必ず引き継ぐ
      templateOptions: p.templateOptions ? deepClone(p.templateOptions) : {},
      // 以下は「新しい Form を作る」ために必ず空にする
      formId: '', formUrl: '', spreadsheetId: '', sheetName: '',
      columnMapping: {}, displaySettings: {}
    }));

    const newLessonId = 'lesson_' + Utilities.getUuid().slice(0, 12);
    const now = new Date().toISOString();
    const lessonJson = {
      template: src.lessonJson && src.lessonJson.template || 'doutoku-3phase',
      classes: opts.copyClasses ? ((src.lessonJson && src.lessonJson.classes) || []).slice() : [],
      // 'native' (授業モード) を落とすと Form の授業として扱われる。createLessonDraft と同じ形。
      //   回答先 (nativeSpreadsheetId / nativeSheetPrefix) は写さない: 新しい授業は別のシートに書く。
      inputMode: (src.lessonJson && src.lessonJson.inputMode) || 'form',
      phases: newPhases,
      profileTransitions: [],
      snapshots: [],
      meta: { schemaVersion: LESSON_SCHEMA_VERSION, duplicatedFrom: sourceLessonId }
    };
    const baseName = String(src.name || '新しい授業').slice(0, 80);
    const record = {
      lessonId: newLessonId, userId,
      name: baseName + ' (コピー)',
      state: 'draft',
      createdAt: now, startedAt: null, endedAt: null,
      lessonJson
    };
    // Why: __createLessonRow_ は record そのもの (etag/sizeBytes 付加) を返し、success フラグは無い。
    //   失敗時は {success:false, message:...} を返すケースのみ。createLessonDraft と同じ慣用。
    const written = __createLessonRow_(record);
    if (written && written.success === false) {
      return createErrorResponse(written.message || 'lesson 作成失敗');
    }
    return createSuccessResponse('duplicated', { lesson: written });
  } catch (error) {
    logError_('duplicateLesson', error);
    return createExceptionResponse(error);
  }
}


// ボード行を「実践報告書 / 過去授業 archive 用」の slim row に整形する。
//   個人特定可能フィールド (name / email / emailHash / reactions / highlight / opinion / id) は除外。
//   `includeName: true` で名前列も残せる (校内資料用)。
//   exportBoardData (AdminApis.js) と snapshot capture (__captureSnapshot_ / import) で共用。
function __projectBoardRowForExport_(row, options) {
  const includeName = options && options.includeName === true;
  const out = {
    rowIndex: row.rowIndex,
    timestamp: row.formattedTimestamp || row.timestamp || '',
    class: row.class || '',
    answer: row.answer,
    reason: row.reason,
    numericX: row.numericX,
    numericY: row.numericY
  };
  if (includeName) out.name = row.name || '';
  return out;
}


function deleteLesson(userId, lessonId) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;

    if (auth.found.lesson.state === 'active') {
      return createErrorResponse('実行中の lesson は削除できません。先に「終了」してください。');
    }
    const result = __deleteLessonRow_(lessonId);
    if (!result.success) return createErrorResponse(result.message || result.error || 'delete failed', null, result.error ? { error: result.error } : null);
    // config がこの授業を指したままなら外す。残すと児童の poll が「無い授業」を探し続ける。
    try {
      const cfg = getConfigOrDefault(userId);
      if (cfg && cfg.activeLessonId === lessonId && typeof applyConfigPatch_ === 'function') {
        applyConfigPatch_(userId, { activeLessonId: null, currentLessonStartedAt: null }, { publish: false });
      }
    } catch (markerErr) {
      console.warn('deleteLesson: activeLessonId marker clear failed:', markerErr && markerErr.message);
    }
    __invalidateViewerLessonPhase_(userId);
    return createSuccessResponse('deleted', { lessonId });
  } catch (error) {
    logError_('deleteLesson', error);
    return createExceptionResponse(error);
  }
}

/**
 * 終わった授業を、回答ごと消す (管理用の API だけから。名前が _ で終わるので画面からは呼べない)。
 *   消すもの: この授業のフェーズが持つ回答シートのタブ・lesson_responses の記録の行・授業の行。
 * Why: 授業の削除 (deleteLesson) は授業の行だけを消し、児童の回答の入ったタブと記録が残る。
 *   試しに作った授業を消すとき (2026-11-21、6年3組の試し) に、回答まで消す手段が無かった。
 * 間違って消さないための確かめ: 終わった授業だけ・ボードにつながっていない・授業名の一致。
 *   ほかの授業も同じタブを指していたら、そのタブは消さない。dryRun なら数えるだけ。
 *
 * @returns {Object} { sheets: [{name, removed}], archiveRows, lessonRow }
 */
function purgeLessonData_(userId, lessonId, confirmName, options) {
  try {
    const dryRun = Boolean(options && options.dryRun);
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;
    const lesson = auth.found.lesson;
    if (lesson.state === 'active') {
      return createErrorResponse('実行中の授業は消せません。先に「終了」してください');
    }
    if (String(confirmName || '') !== String(lesson.name || '')) {
      return createErrorResponse('授業名が一致しません (間違って消さないための確かめ。--confirmName に授業名をそのまま渡す)');
    }
    const boardId = __boardLessonId_(userId);
    if (boardId === null) return createErrorResponse('ボードの設定を読めませんでした。少し待ってから、もう一度');
    if (boardId === lessonId) return createErrorResponse('ボードがこの授業につながっています。先にほかの授業へ切り替えてください');

    // 1. 回答シートのタブ (この授業のフェーズが指すものだけ。ほかの授業も指していれば残す)
    const key = (ss, name) => String(ss) + '\u0000' + String(name);
    const shared = new Set();
    __listLessonsForUser_(userId).forEach((l) => {
      if (!l || l.lessonId === lessonId) return;
      ((l.lessonJson && l.lessonJson.phases) || []).forEach((ph) => {
        if (ph && ph.spreadsheetId && ph.sheetName) shared.add(key(ph.spreadsheetId, ph.sheetName));
      });
    });
    const targets = [];
    ((lesson.lessonJson && lesson.lessonJson.phases) || []).forEach((ph) => {
      if (!ph || !ph.spreadsheetId || !ph.sheetName) return;
      const k = key(ph.spreadsheetId, ph.sheetName);
      if (targets.some((t) => t.k === k)) return;
      targets.push({ k, spreadsheetId: ph.spreadsheetId, name: ph.sheetName, shared: shared.has(k) });
    });
    const sheets = targets.map((t) => {
      if (t.shared) return { name: t.name, removed: false, reason: 'ほかの授業も使っている' };
      const access = openSpreadsheet(t.spreadsheetId, { context: 'lesson_purge' });
      const sh = access && access.getSheet(t.name);
      if (!sh) return { name: t.name, removed: false, reason: '見つからない' };
      if (!dryRun) access.spreadsheet.deleteSheet(sh);
      return { name: t.name, removed: !dryRun };
    });

    // 2. 記録 (lesson_responses) の行。下から、続いた範囲ごとに消す。
    let archiveRows = 0;
    const rs = __getResponsesSheet_();
    if (rs) {
      const values = rs.getDataRange().getValues();
      const rows = [];
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]) === String(lessonId)) rows.push(i + 1);
      }
      archiveRows = rows.length;
      if (!dryRun && rows.length) {
        let end = rows.length - 1;
        while (end >= 0) {
          let start = end;
          while (start > 0 && rows[start - 1] === rows[start] - 1) start--;
          rs.deleteRows(rows[start], end - start + 1);
          end = start - 1;
        }
      }
    }

    // 3. 授業の行
    let lessonRow = false;
    if (!dryRun) {
      const del = __deleteLessonRow_(lessonId);
      if (!del.success) {
        return createErrorResponse('回答と記録は消しましたが、授業の行を消せませんでした: ' + (del.message || del.error || ''),
          { sheets, archiveRows });
      }
      lessonRow = true;
      __invalidateViewerLessonPhase_(userId);
    }
    console.log('[lesson/purge]', JSON.stringify({ lessonId, dryRun, sheets: sheets.map((x) => x.removed), archiveRows, lessonRow }));
    return createSuccessResponse(dryRun ? '消すものを数えました (まだ消していません)' : '授業を回答ごと消しました',
      { dryRun, sheets, archiveRows, lessonRow });
  } catch (error) {
    logError_('purgeLessonData_', error);
    return createExceptionResponse(error);
  }
}

// ----- Lifecycle: startLesson / advanceLessonPhase / endLesson -----

// ----- ボードにつながっている授業 -----
//
// 児童のボードが映す授業は config.activeLessonId の 1 つだけ。開始中 (active) の授業は 2 つ以上
//   あってよい (1 つの授業を学級ごとに日を分けて使い、その間に別の授業をする) が、フェーズを
//   送る・終了するのはボードにつながっている授業だけにする。
// Why: つながっていない授業を送ると、その授業へボードがつなぎ直され、児童の画面が知らせなく
//   別の授業に変わる (2026-10-28、理科の授業中に道徳の授業を送り、ボードが 10 分道徳になった)。
//   しかも送るときの記録 (__captureSnapshot_) はボードが映しているデータを写すので、
//   つながっていない授業の記録が別の授業の回答で上書きされる。
// 切り替えるときは options.switchBoard で明示させ、記録を取る前にボードをつなぎ直す。

/**
 * @returns {string|null} ボードにつながっている lessonId。'' = どれにもつながっていない、
 *   null = config を読めなかった (呼び出し側が「分からない」として扱う)
 */
function __boardLessonId_(userId) {
  try {
    const cur = getUserConfig(userId);
    if (!cur || !cur.success) return null;
    return String((cur.config && cur.config.activeLessonId) || '');
  } catch (error) {
    console.warn('__boardLessonId_: config を読めませんでした:', error && error.message);
    return null;
  }
}

// つながっていない授業を操作しようとしたときの応答。
function __notOnBoardResponse_(boardLessonId) {
  if (boardLessonId === null) {
    return createErrorResponse('ボードの設定を読めませんでした。少し待ってから、もう一度押してください');
  }
  const found = boardLessonId ? __findLessonByIdCached_(boardLessonId) : null;
  const name = (found && found.lesson && found.lesson.state === 'active') ? found.lesson.name : '';
  const message = name
    ? `児童のボードはいま「${name}」につながっています。この授業を操作するには、先に「この授業にボードを切り替える」を押してください`
    : '児童のボードはこの授業につながっていません。先に「この授業にボードを切り替える」を押してください';
  return createErrorResponse(message, null, { error: 'NOT_ON_BOARD', boardLessonId: boardLessonId || null });
}

// ボードを、この授業のいまのフェーズにつなぐ (= そのフェーズの config を再適用する)。
//   掲示板データの cache は、読む先 (シート / 列) が変わった保存で saveUserConfig_ が版を上げて捨てる。
function __attachBoardToLessonPhase_(userId, lessonId, lessonJson, phaseIdx) {
  const phase = (lessonJson.phases || [])[phaseIdx];
  __setFormAcceptingResponses_(phase, true);
  const result = applyConfigPatch_(userId, __boardPatchForPhase_(phase, lessonJson, lessonId), { publish: false, replaceKeys: ['columnMapping'] });
  if (!result.success) return result;
  __invalidateViewerLessonPhase_(userId);
  return result;
}

/**
 * phase の Form を開く。開けなければ null。
 *
 * Why 2 経路あるか: profiles から移行した授業 (meta.importedFromProfiles) は
 *   formId に**公開 URL 側の ID** (`1FAIpQLS...`) が入っている。これは
 *   FormApp.openById が受け付けない (編集用 ID とは別物) ため、移行由来の授業では
 *   フェーズごとの Form 開閉が最初から効いていなかった。
 *   回答スプレッドシートは編集用 URL を知っている (getFormUrl) ので、そこから復旧する。
 *
 * 復旧できたら phase.formId を編集用 ID に**書き直す** (呼び出し元が lessonJson を
 * 保存すれば次回から 1 発で開く)。
 */
function __openLessonForm_(phase) {
  if (typeof FormApp === 'undefined') return null;
  const formId = phase && phase.formId;
  if (formId && FormApp.openById) {
    try {
      return FormApp.openById(formId);
    } catch (_) {
      // 公開 URL 側の ID だった可能性がある。下の SS 経由へ。
    }
  }
  const ssId = phase && phase.spreadsheetId;
  if (!ssId || typeof SpreadsheetApp === 'undefined' || !FormApp.openByUrl) return null;
  try {
    const editUrl = SpreadsheetApp.openById(ssId).getFormUrl();
    if (!editUrl) return null;
    const form = FormApp.openByUrl(editUrl);
    // 復旧した編集用 ID を phase に書き戻す (次回以降は 1 発で開く)。
    if (form && form.getId) phase.formId = form.getId();
    return form;
  } catch (error) {
    logError_('__openLessonForm_', error);
    return null;
  }
}

// Form の回答受付を on/off。テスト sandbox では FormApp が無いので silently fall through。
//   phase オブジェクトを渡すと、移行由来の授業でも SS 経由で Form を解決する。
function __setFormAcceptingResponses_(phaseOrFormId, accepting) {
  const phase = (phaseOrFormId && typeof phaseOrFormId === 'object')
    ? phaseOrFormId
    : { formId: phaseOrFormId };
  if (!phase.formId && !phase.spreadsheetId) return false;
  try {
    const form = __openLessonForm_(phase);
    if (!form) return false;
    form.setAcceptingResponses(Boolean(accepting));
    return true;
  } catch (error) {
    logError_('__setFormAcceptingResponses_', error);
    return false;
  }
}

// startLesson / advanceLessonPhase の両方で使う「user config に phase を適用する」 patch shape。
//   activeLessonId は後段 (autosave / publishApp) が lesson 駆動を判別するためのマーカー。
// formTemplate ('pie' / 'board' 等) → boardMode マップ。
//   numberline / matrix は linearScale 列を含むので auto 検出で動くが、
//   pie / board は同じ多肢選択データ形なので明示指定しないと判別不可。
function __templateToBoardMode_(formTemplate) {
  if (formTemplate === 'pie') return 'pie';
  if (formTemplate === 'numberline') return 'numberline';
  if (formTemplate === 'matrix') return 'matrix';
  if (formTemplate === 'board') return 'board';
  return 'auto';
}

/**
 * native phase 用の回答シートを用意する。
 *
 * 授業ごとにスプレッドシートを作らず、先生のスプレッドシート (DATABASE_SPREADSHEET_ID) に
 * 「授業名｜番号 フェーズ名」のシートを足す (1 フェーズ = 1 シート)。
 * Why フェーズごとにシートを分けるか: 「最初の考え」と「いまの考え」は別の記録であって
 *   同じ列の上書きではない。分けておけば片方が消えることがなく、フェーズ内では
 *   1 児童 1 行が保証されるので突合も単純になる。
 * Why 先生のスプレッドシートに入れるか: 先生が自分の授業の記録を 1 つのファイルで見渡せる
 *   (ユーザー要望 2026-10-29)。実行者 = 先生 = 持ち主なので共有設定も addEditor も要らない。
 *
 * @returns {{spreadsheetId:string, sheetName:string}|null}
 */
function __ensureNativeAnswerSheet_(lessonJson, phaseIdx, lessonName) {
  const ssId = getCachedProperty_('DATABASE_SPREADSHEET_ID');
  if (!ssId) return null;
  const ss = SpreadsheetApp.openById(ssId);
  lessonJson.nativeSpreadsheetId = ssId;
  const sheetName = __nativeSheetName_(ss, lessonJson, phaseIdx, lessonName);
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    // appendRow は表の範囲を推定して列がずれることがあるので、1 行目に直接書く。
    sheet.getRange(1, 1, 1, LESSON_NATIVE_SHEET_HEADERS.length).setValues([LESSON_NATIVE_SHEET_HEADERS]);
  }
  return { spreadsheetId: ssId, sheetName };
}

/**
 * 先生専用の配置で、授業のフェーズのシート名「授業名｜番号 フェーズ名」を決める。
 * 授業名の部分 (nativeSheetPrefix) は授業に 1 回だけ決めて lessonJson に残す。
 * 本体からの引っ越し (Migration.js) も同じ名前の付け方を使う。
 */
function __nativeSheetName_(ss, lessonJson, phaseIdx, lessonName) {
  // シート名に使えない文字 ([ ] * ? / \ :) を外し、長さも抑える (シート名の上限は 100 文字)。
  const clean = (s) => String(s || '').replace(/[[\]*?/\\:]/g, ' ').replace(/\s+/g, ' ').trim();
  let prefix = lessonJson.nativeSheetPrefix || '';
  if (!prefix) {
    const base = clean(lessonName || '授業').slice(0, 40) || '授業';
    const used = ss.getSheets().map((s) => s.getName());
    prefix = base;
    for (let n = 2; used.some((name) => name.indexOf(prefix + '｜') === 0); n++) {
      prefix = base + '（' + n + '）';
    }
    lessonJson.nativeSheetPrefix = prefix;
  }
  const phases = Array.isArray(lessonJson.phases) ? lessonJson.phases : [];
  const phaseName = clean((phases[phaseIdx] && phases[phaseIdx].name) || ('フェーズ' + (phaseIdx + 1)));
  return (prefix + '｜' + (phaseIdx + 1) + ' ' + phaseName).slice(0, 100);
}

/**
 * native phase が「どのシートのデータを見せるか」を決める。
 *
 * 入力フェーズ (考える / もう一度考える) は自分のシート。
 * 投稿を受け付けないフェーズ (出会う / 議論する / ふりかえる) は、直前の入力フェーズの
 * シートを見る。「出会う」で見るのは「考える」で集まった考えだから。
 *
 * @returns {Object|null} 参照先の phase / 自分のシートでよければ null
 */
function __nativeDataSourcePhase_(phase, lessonJson) {
  const phases = (lessonJson && Array.isArray(lessonJson.phases)) ? lessonJson.phases : [];
  if (LESSON_INPUT_ROLES.indexOf(__phaseScreenRole_(phase)) >= 0) return null;
  const idx = phases.indexOf(phase);
  if (idx < 0) return null;
  for (let i = idx - 1; i >= 0; i--) {
    const p = phases[i];
    if (LESSON_INPUT_ROLES.indexOf(__phaseScreenRole_(p)) >= 0 && p.sheetName) return p;
  }
  return null;  // まだ入力フェーズを通っていない (授業の冒頭) = 空でよい
}

/**
 * 「出会う」(browse) の間に、まだ送っていない児童が送れる「考える」(input) フェーズ。
 *
 * Why: 30 人だと送るのが早い子と遅い子がいる。全員を待つと時間がかかるので、教師は考える時間を
 *   取ったら「出会う」へ進める。遅い子の考えを捨てないよう、出会うの間だけ、まだ送っていない子は
 *   考えるに送れる。送るまで他の児童の回答は返さない (DataApis の __maskOthersDuringInputPhase_)。
 *   送った子が見たあとで置き直すのは認めない (1 回だけ。submitLessonAnswer が既にある行を断る)。
 *   「考える」の間は送っても分布を見せない: 見たいがために、考えずに早く送るのを防ぐ (2026-11-20)。
 * 「もう一度考える」(reinput) の後の出会うには付けない (最初の考えを持つ時間ではない)。
 *
 * @returns {Object|null} { phaseIndex, phaseName, question, formTemplate }
 */
function __lessonLateInputOf_(phase, lessonJson) {
  if (__phaseScreenRole_(phase) !== LESSON_SCREEN_ROLES.BROWSE) return null;
  const src = __nativeDataSourcePhase_(phase, lessonJson);
  if (!src || __phaseScreenRole_(src) !== LESSON_SCREEN_ROLES.INPUT) return null;
  const phases = (lessonJson && Array.isArray(lessonJson.phases)) ? lessonJson.phases : [];
  return {
    phaseIndex: phases.indexOf(src),
    phaseName: src.name || '',
    question: src.question || '',
    formTemplate: src.formTemplate || 'matrix'
  };
}

/**
 * 「考える」(input) が、一度でもその後の「出会う」へ進んだか。
 *   進んだあとは、教師が考えるへ戻しても、送ってある児童は置き直せない (まだの子は送れる)。
 *   Why: 戻すと、出会うで分布を見た子が見たあとに考えを変えられた (2026-11-20 の 3組の試し)。
 */
function __lessonInputLockedAfterBrowse_(lessonJson, inputIdx) {
  const phases = (lessonJson && Array.isArray(lessonJson.phases)) ? lessonJson.phases : [];
  if (__phaseScreenRole_(phases[inputIdx]) !== LESSON_SCREEN_ROLES.INPUT) return false;
  const trans = (lessonJson && Array.isArray(lessonJson.profileTransitions)) ? lessonJson.profileTransitions : [];
  // 1 つの授業を学級ごとに回すので、対象の学級を変えたあとの切替だけを見る
  //   (前の学級で出会うへ進んだ記録で、次の学級の子の置き直しを止めない)。
  const since = (lessonJson && lessonJson.classesChangedAt) ? String(lessonJson.classesChangedAt) : '';
  return trans.some((t) => {
    if (since && !(t && String(t.ts || '') >= since)) return false;
    const to = Number(t && t.to);
    if (!Number.isInteger(to) || to === inputIdx) return false;
    const late = __lessonLateInputOf_(phases[to], lessonJson);
    return Boolean(late && late.phaseIndex === inputIdx);
  });
}

/**
 * 授業全体の座標系を決める phase (= 最初の入力フェーズ)。
 *
 * Why 授業で 1 つに揃えるか: ● 最初 → ★ いま の比較は、両方が同じ軸の上にあって
 *   初めて意味を持つ。「考える」と「もう一度考える」で軸ラベルが違うと、
 *   位置の変化が何を表すのか誰にも説明できなくなる。教師が軸を設定するのは 1 回でよい。
 */
function __nativeAxisPhase_(lessonJson) {
  const phases = (lessonJson && Array.isArray(lessonJson.phases)) ? lessonJson.phases : [];
  for (let i = 0; i < phases.length; i++) {
    if (LESSON_INPUT_ROLES.indexOf(__phaseScreenRole_(phases[i])) >= 0) return phases[i];
  }
  return null;
}

/**
 * ボードにかける (applyConfigPatch_ に渡す) ためのフェーズの patch。
 *
 * フォームのフェーズは、列の割り当てをそのときの回答シートから決め直してから組み立てる
 *   (getColumnAnalysis: 作ったフォームなら書き添えた種類、先生が質問を変えていれば推定)。
 *   Why: 開始時に覚えた割り当てをそのまま使うと、あとで customizeForm でフォームを変えたときに
 *   別の列を理由や軸として読む。決め直せないとき (読めない / 推定で answer が決まらない) は
 *   覚えた割り当てを使う。授業モードのシートは列が決まっているので決め直さない。
 */
function __boardPatchForPhase_(phase, lessonJson, lessonId) {
  if (!__isNativePhase_(phase, lessonJson) && phase && phase.spreadsheetId && phase.sheetName
      && typeof getColumnAnalysis === 'function') {
    try {
      const analysis = getColumnAnalysis(phase.spreadsheetId, phase.sheetName);
      const mapping = analysis && analysis.success ? analysis.mapping : null;
      if (mapping && mapping.answer !== undefined) phase.columnMapping = mapping;
    } catch (error) {
      console.warn('__boardPatchForPhase_: 列を決め直せませんでした (覚えた割り当てを使う):', error && error.message);
    }
  }
  return __buildPhaseConfigPatch_(phase, lessonJson, lessonId);
}

function __buildPhaseConfigPatch_(phase, lessonJson, lessonId) {
  // displaySettings が phase に明示指定されていればそれを優先、
  //   無ければ formTemplate から決定。templateOptions から axis ラベルも反映。
  const baseDisplay = phase.displaySettings || {};
  const isNative = __isNativePhase_(phase, lessonJson);
  // native の非入力フェーズは直前の入力フェーズのデータを表示する。
  const nativeSource = isNative ? __nativeDataSourcePhase_(phase, lessonJson) : null;
  // 軸ラベルは授業を通して 1 つの座標系に揃える (最初の入力フェーズのもの)。
  //   phase 個別に設定されていればそれを優先する (教師が意図的に変えた場合)。
  const axisPhase = isNative ? __nativeAxisPhase_(lessonJson) : null;
  const ownOpts = phase.templateOptions || {};
  const hasOwnAxis = Boolean(ownOpts.xLow || ownOpts.xHigh || ownOpts.yLow || ownOpts.yHigh);
  const opts = (!hasOwnAxis && axisPhase && axisPhase.templateOptions) || ownOpts;
  const displaySettings = Object.assign({}, baseDisplay);
  if (!displaySettings.boardMode) {
    displaySettings.boardMode = __templateToBoardMode_(phase.formTemplate);
  }
  // 軸ラベルは config の **トップレベル** (xAxisLabels / yAxisLabels) に格納する。
  //   これが canonical location: DataApis.getPublishedSheetData の axisConfig、
  //   ConfigService.validateAndSanitizeConfig、 sanitizeProfiles はいずれもトップレベルを参照する。
  //   旧実装は displaySettings.xAxisLabels (nested) に入れていたが、 sanitizeDisplaySettings の
  //   allowlist (showNames/showReactions/theme/pageSize/boardMode) で保存往復ごとに silently
  //   落ち、 board frontend に届かなかった (M1/M2 軸ラベル消失バグ)。
  //   nested で明示指定された legacy phase 互換のため baseDisplay からも拾う。
  let xAxisLabels = baseDisplay.xAxisLabels || null;
  let yAxisLabels = baseDisplay.yAxisLabels || null;
  if (phase.formTemplate === 'numberline' && (opts.lowLabel || opts.highLabel)) {
    xAxisLabels = { min: opts.lowLabel || '', max: opts.highLabel || '' };
  }
  if (phase.formTemplate === 'matrix') {
    if (opts.xLow || opts.xHigh) xAxisLabels = { min: opts.xLow || '', max: opts.xHigh || '' };
    if (opts.yLow || opts.yHigh) yAxisLabels = { min: opts.yLow || '', max: opts.yHigh || '' };
  }
  // nested に残すと sanitizeDisplaySettings が落とすだけで mismatch の温床になるため除去。
  delete displaySettings.xAxisLabels;
  delete displaySettings.yAxisLabels;
  // 揺らぎ追跡: phase or lesson レベルの allowResubmit を config.allowResubmit に反映する。
  //   これで board frontend (page.viz.js) が ghost dot / swing trace を描画する。
  const phaseAllowResubmit = opts.allowResubmit;
  const lessonAllowResubmit = Boolean(lessonJson && lessonJson.allowResubmit);
  const allowResubmit = phaseAllowResubmit != null ? Boolean(phaseAllowResubmit) : lessonAllowResubmit;
  const patch = {
    formUrl: phase.formUrl,
    spreadsheetId: phase.spreadsheetId,
    sheetName: phase.sheetName,
    formTitle: (lessonJson && lessonJson.name) || phase.name,
    displaySettings,
    allowResubmit,
    activeLessonId: lessonId
  };
  // 列の割り当ては、そのフェーズの回答シートの列の意味の組 (applyConfigPatch_ が丸ごと差し替える)。
  //   作ったフォームなら作った時点で決まっている (startLesson が createTemplateForm から受け取る)。
  //   持っていない古いフェーズだけ、いまの割り当てを残す (空の組で上書きすると保存が落ちる)。
  if (phase.columnMapping && Object.keys(phase.columnMapping).length) {
    patch.columnMapping = phase.columnMapping;
  }
  // native phase はシートを我々が作っているので列の意味が確定している。
  //   推定 (inferColumnRoles) を通さず固定 index を渡す = 推定ミスが起きない。
  if (__isNativePhase_(phase, lessonJson)) {
    patch.columnMapping = __nativeColumnMapping_(phase.formTemplate);
    // 児童は画面から投稿するので、Form へ誘導する導線は出さない。
    patch.formUrl = '';
    // 投稿を受け付けないフェーズ (出会う/議論する/ふりかえる) は自分のシートが空なので、
    //   直前の入力フェーズのシートを指す。これがないと「出会う」で分布が空になる
    //   = 他者の考えに出会えず、授業の中心が成立しない。
    if (nativeSource) {
      patch.spreadsheetId = nativeSource.spreadsheetId;
      patch.sheetName = nativeSource.sheetName;
    }
    // 児童同士には名前を見せない (既定)。
    //   Why 設計として固定するか: 授業モードは道徳的な立場を表明する場で、
    //   「誰の意見か」が見えると同調圧力が働く (Aさんが言うなら正しい/
    //   少数派だと分かると言い直す)。ボードの既存設定を引き継ぐ作りだと、
    //   教師が別の目的で名前表示を ON にしたときに、この授業の匿名性が
    //   静かに失われる。授業モードの側で既定を持つ。
    //   教師は isOwnBoard なのでこの設定に関わらず名前を見られる
    //   (buildSafePublishedDataResult_ の includeIdentity)。
    //   phase 側で明示的に true を指定した場合だけ従う。
    if (baseDisplay.showNames !== true) {
      displaySettings.showNames = false;
    }
    // リアクション (いいね等) も授業モードでは出さない。
    //   Why: 「いいね数で意見の価値が決まる」を避けるのが授業モードの設計 (少数の立場を
    //   表明する場)。これまではボード設定の showReactions を引き継いでいたので、教師が別の
    //   目的で ON にしていると「出会う」でリアクションが効いた。showNames と同じく、phase 側で
    //   明示的に true を指定した場合だけ従う。
    //   reactionMode も 'off' に揃える: patch はボード設定に deep merge されるので、
    //   ボード側に残った reactionMode ('count' 等) が showReactions を true に戻してしまう。
    if (baseDisplay.showReactions !== true) {
      displaySettings.showReactions = false;
      displaySettings.reactionMode = 'off';
    }
  }
  if (xAxisLabels) patch.xAxisLabels = xAxisLabels;
  if (yAxisLabels) patch.yAxisLabels = yAxisLabels;
  // 象限ラベルは phase が持つものだけを使い、無ければ config から消す (null = deepMerge_ の削除シグナル)。
  //   Why: これを触らないと、同じボードで前に使った授業の象限ラベル (「真実と思いやり」等) が
  //   別の教材の授業にそのまま出る。軸ラベルは phase が上書きするのに象限だけ残るのは矛盾。
  //   授業の作成 UI に象限ラベルの入力は無いので、通常は削除になる。
  const quadrantSource = (ownOpts.quadrantLabels && typeof ownOpts.quadrantLabels === 'object')
    ? ownOpts.quadrantLabels
    : (opts.quadrantLabels && typeof opts.quadrantLabels === 'object' ? opts.quadrantLabels : null);
  const quadrantLabels = quadrantSource
    ? (typeof sanitizeQuadrantLabels === 'function' ? sanitizeQuadrantLabels(quadrantSource) : quadrantSource)
    : null;
  patch.matrixQuadrantLabels = quadrantLabels || null;
  return patch;
}

/**
 * 現在の board データを凍結して snapshot を作る。
 *
 * 回答本文は lesson_responses シートへ 1 件 1 行で追記し、snapshot には範囲ポインタ
 * {sheet, startRow, rowCount} だけを残す。lessonJson は定義 + ポインタのみ (~4KB) になり、
 * Sheets 1 セル 50,000 字上限に触れない = 本文の切り詰めが不要になった。
 *
 * 行は __projectBoardRowForExport_ で PII (name / email / reactions) を落としてから書く。
 * Why: 旧実装は live capture だけ生 row を凍結しており、import 経路 (PII 除去済み) と
 *   非対称だった。アーカイブに児童の氏名・メールを持つ理由はない。
 *
 * 劣化系: fetch 失敗 / アーカイブ書込失敗時は rows 無しの snapshot に reason を残して返す
 * (授業の進行を止めない)。元データは先生の spreadsheet に残っているので、後から
 * lesson.recaptureArchive で焼き直せる。
 */
function __captureSnapshot_(userId, lessonJson, phaseIdx, lessonId) {
  const phases = (lessonJson && lessonJson.phases) || [];
  const phase = phases[phaseIdx] || {};
  const baseSnapshot = {
    phaseIndex: phaseIdx,
    phaseName: phase.name || '',
    capturedAt: new Date().toISOString(),
    boardMode: (phase.displaySettings && phase.displaySettings.boardMode) || 'auto',
    columnMapping: phase.columnMapping || {},
    displaySettings: phase.displaySettings || {},
    rows: [],
    rowCount: 0,
    truncated: false
  };

  let rawRows;
  try {
    // 記録は先生だけが見るので、「ほかの児童に見せない」にした回答も入れる (includeHidden)。
    const fetched = getPublishedSheetData(null, 'newest', true, userId, { includeHidden: true });
    if (!fetched || fetched.success === false || !Array.isArray(fetched.data)) {
      baseSnapshot.reason = 'CAPTURE_FAILED:' + ((fetched && fetched.error) || 'unknown');
      return baseSnapshot;
    }
    rawRows = fetched.data;
  } catch (error) {
    baseSnapshot.reason = 'CAPTURE_FAILED:' + (error && error.message ? error.message : 'exception');
    return baseSnapshot;
  }

  const projected = rawRows.map(r => __projectBoardRowForExport_(r));
  const pointer = __writeArchiveRows_(lessonId, phaseIdx, projected);
  if (!pointer) {
    baseSnapshot.reason = 'ARCHIVE_WRITE_FAILED';
    return baseSnapshot;
  }
  baseSnapshot.sheet = pointer.sheet;
  baseSnapshot.startRow = pointer.startRow;
  baseSnapshot.rowCount = pointer.rowCount;
  return baseSnapshot;
}

// snapshots[] への upsert: 同 phaseIndex があれば replace、なければ append。
//   phaseIndex 昇順を維持 (replay の slider が時系列で歩けるように)。
// 授業モードでは、投稿を持つのは入力フェーズ (考える / もう一度考える) だけ。
//   出会う / 議論する / ふりかえる の config は直前の入力フェーズのシートを指しているので、
//   そこで capture すると同じ行がもう一度アーカイブに積まれ (重複)、切替のたびに
//   ボード全体の読みと archive の書きを余分に払う (切替が遅くなる主因の 1 つ)。
//   Form 経由の授業はフェーズごとに Form とシートが違うので従来どおり全フェーズを capture する。
/**
 * フェーズを離れる (進む・戻る・終える) ときに記録を取り直すフェーズの番号。無ければ -1。
 *   入力フェーズはそのフェーズ。「考える」の後の「出会う」は「考える」を取り直す:
 *   出会うの間に、まだ送っていなかった児童が考えるに送れる (__lessonLateInputOf_) ので、
 *   考えるを離れたときの記録には、その分が入っていない。ボードは出会うの間も考えるのシートを
 *   映しているので、離れる直前に写せば遅れて届いた考えも入る (同じフェーズの記録は置き換え)。
 */
function __snapshotPhaseOnLeave_(lessonJson, phaseIdx) {
  if (__shouldSnapshotPhase_(lessonJson, phaseIdx)) return phaseIdx;
  if (!__isNativePhase_({}, lessonJson)) return -1;
  const late = __lessonLateInputOf_(((lessonJson && lessonJson.phases) || [])[phaseIdx], lessonJson);
  return late ? late.phaseIndex : -1;
}

function __shouldSnapshotPhase_(lessonJson, phaseIdx) {
  if (!__isNativePhase_({}, lessonJson)) return true;
  const phases = (lessonJson && lessonJson.phases) || [];
  return LESSON_INPUT_ROLES.indexOf(__phaseScreenRole_(phases[phaseIdx])) >= 0;
}

// フェーズを離れるときの記録を取り、授業に入れる。取り損ねたら console.warn を残し、
//   応答に載せる印 ({ reason, recordPhaseIndex }) を返す。取れたら null。
//   Why: 取り損ねても授業は止めない (__captureSnapshot_) が、以前は授業の中に reason が残るだけで、
//   先生は記録が欠けたことを授業のあとまで知らなかった。気づけば、その場で切り替え直すか、
//   あとで再開して記録を焼き直せる (lesson.recaptureArchive)。
function __captureLeavingSnapshot_(userId, lessonJson, phaseIdx, lessonId) {
  const snapshot = __captureSnapshot_(userId, lessonJson, phaseIdx, lessonId);
  __upsertSnapshot_(lessonJson, snapshot);
  if (!snapshot || !snapshot.reason) return null;
  console.warn('[lesson] 記録を取れませんでした', { lessonId, phaseIndex: phaseIdx, reason: snapshot.reason });
  return { reason: LESSON_RECORD_CAPTURE_FAILED, recordPhaseIndex: phaseIdx };
}
const LESSON_RECORD_CAPTURE_FAILED = 'RECORD_CAPTURE_FAILED';

function __upsertSnapshot_(lessonJson, snapshot) {
  // 失敗 capture (reason 付き・中身なし) で、データを持つ既存 snapshot を上書きしない。
  //   Why: 再開した授業のフェーズ切替中に一時的な read 失敗があっても、過去の正常な
  //   記録 (ポインタ or 旧形式 rows) が空の失敗記録に置き換わる事故を防ぐ。
  const existing = (lessonJson.snapshots || []).find(s => s && s.phaseIndex === snapshot.phaseIndex);
  const hasData = (sn) => !!sn && ((sn.rowCount > 0) || (Array.isArray(sn.rows) && sn.rows.length > 0));
  if (snapshot.reason && !hasData(snapshot) && hasData(existing)) {
    console.warn('__upsertSnapshot_: capture 失敗のため既存 snapshot を保持: phase '
      + snapshot.phaseIndex + ' (' + snapshot.reason + ')');
    return;
  }
  lessonJson.snapshots = (lessonJson.snapshots || [])
    .filter(s => s && s.phaseIndex !== snapshot.phaseIndex)
    .concat(snapshot)
    .sort((a, b) => Number(a.phaseIndex) - Number(b.phaseIndex));
}

// 現在 active なフェーズ index を profileTransitions の最新エントリから推定。
//   無ければ phase 0 を active とみなす。
function __activePhaseIndex_(lessonJson) {
  const trans = (lessonJson && Array.isArray(lessonJson.profileTransitions))
    ? lessonJson.profileTransitions
    : [];
  if (trans.length === 0) return 0;
  const last = trans[trans.length - 1];
  return Number(last.to) || 0;
}

/**
 * Lesson を draft → active に遷移させ、全 phase の Form を生成する。
 *
 * 設計:
 *   - LockService で double-click 6-form 防止
 *   - phases[i].formId が既にあれば skip (= partial failure 後の resume 可能)
 *   - Form 生成 1 回ごとに lessonJson に書き戻し (= 途中失敗でも進捗を失わない)
 *   - 全 phase 成功後に state='active' + phase 0 を user config に activate
 */
function startLesson(userId, lessonId) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;
    const { found } = auth;

    if (found.lesson.state === 'active') {
      return createSuccessResponse('already active', { lesson: found.lesson });
    }
    if (found.lesson.state !== 'draft') {
      return createErrorResponse('FORBIDDEN_STATE: lesson の状態が draft でないため開始できません');
    }

    const lessonJson = deepClone(found.lesson.lessonJson || {});
    const phases = Array.isArray(lessonJson.phases) ? lessonJson.phases : [];

    // Pre-flight 検証
    if (!Array.isArray(lessonJson.classes) || lessonJson.classes.length === 0) {
      return createErrorResponse('対象クラスを少なくとも 1 つ指定してください');
    }
    if (phases.length === 0) {
      return createErrorResponse('phase が定義されていません');
    }
    for (let i = 0; i < phases.length; i++) {
      const p = phases[i];
      if (!p || !p.name || !p.formTemplate) {
        return createErrorResponse(`phase ${i + 1} の必須項目 (name / formTemplate) が不足しています`);
      }
    }

    // double-click 6-form 防止 lock。失敗時は LESSON_BUSY を返す。
    //   授業 (lessonId) 単位の cache lock を使う。Form を N 個作る間 (数十秒) スクリプト全体の
    //   ScriptLock を握ると、同じテナントの別の教師の「次へ」「終了」が全部 LOCK_TIMEOUT になる。
    let lock = null;
    let startLockKey = null;
    let startLockToken = null;
    try {
      if (typeof acquireCacheLock_ === 'function') {
        startLockKey = 'lesson_start_lock:' + lessonId;
        startLockToken = acquireCacheLock_(startLockKey, { ttlSec: 180, waitMs: 0 });
        if (!startLockToken) {
          return createErrorResponse('LESSON_BUSY: 別の startLesson 処理が実行中です。少し待ってから再試行してください。');
        }
      } else if (typeof LockService !== 'undefined' && LockService.getScriptLock) {
        lock = LockService.getScriptLock();
        if (!lock.tryLock(LESSON_START_LOCK_TIMEOUT_MS)) {
          return createErrorResponse('LESSON_BUSY: 別の startLesson 処理が実行中です。少し待ってから再試行してください。');
        }
      }
    } catch (lockErr) {
      logError_('startLesson:lock', lockErr);
      // ロック失敗時も続行 (test sandbox 等で LockService が無いケース)
    }

    try {
      // Form 生成ループ (i=0..N-1)
      //   templateOptions には UI の wizard で教師が入力した値を 100% 流す:
      //     - lessonName + phaseName: Form タイトル "<lesson> / <phase>" に
      //     - question: Form 全体の description に + scaleTitle / choiceTitle の fallback
      //     - classChoices: クラス選択肢 (lesson.classes そのまま)
      //     - lowLabel/highLabel/xLow/xHigh/yLow/yHigh: 線形尺度の両端ラベル
      //     - choices: pie/board の選択肢
      const lessonName = (found && found.lesson && found.lesson.name) || '';
      const sharedClasses = (lessonJson && Array.isArray(lessonJson.classes)) ? lessonJson.classes : [];
      // 揺らぎ追跡: lesson レベルの allowResubmit を全 phase に適用 (議論前後の意見変化を取りたい)。
      //   phase 個別に templateOptions.allowResubmit があればそれを優先。
      const lessonAllowResubmit = Boolean(lessonJson && lessonJson.allowResubmit);
      // 授業モードは授業を通して 1 つの座標系。最初の入力フェーズの形式 (4 象限 / 数直線) を
      //   全フェーズに揃える。wizard も揃えて保存するが、API 経由の編集漏れをここで吸収する。
      if (__isNativePhase_({}, lessonJson)) {
        const axisPhase = __nativeAxisPhase_(lessonJson);
        const unified = (axisPhase && axisPhase.formTemplate === 'numberline') ? 'numberline' : 'matrix';
        for (let i = 0; i < phases.length; i++) {
          if (phases[i] && phases[i].formTemplate !== unified) phases[i].formTemplate = unified;
        }
      }
      for (let i = 0; i < phases.length; i++) {
        const phase = phases[i];

        // 授業モード (native): Form を作らず、回答シートだけ用意する。
        //   Why 全 phase に作るか: browse/discuss/reflect は投稿を受け付けないが、
        //   config が指す先が無いと board が「データソース未接続」になってしまう。
        //   フェーズの見え方 (何が描かれるか) は screenRole が決める。
        if (__isNativePhase_(phase, lessonJson)) {
          // 列マッピングは毎回作り直す (シート作成だけを skip する)。
          //   resume でここを飛ばすと、規約が変わったときに古い mapping が
          //   lessonJson に残り、読んだ人を誤解させる。
          phase.columnMapping = __nativeColumnMapping_(phase.formTemplate);
          if (phase.sheetName) continue; // resume: シートは作成済み
          try {
            const native = __ensureNativeAnswerSheet_(lessonJson, i, lessonName);
            phase.spreadsheetId = native.spreadsheetId;
            phase.sheetName = native.sheetName;
            phase.columnMapping = __nativeColumnMapping_(phase.formTemplate);
          } catch (nativeErr) {
            logError_('startLesson:native', nativeErr);
            __updateLessonRow_(lessonId, { lessonJson });
            return createErrorResponse(
              `phase ${i + 1} (${phase.name}) の回答シート作成に失敗しました: ${nativeErr && nativeErr.message ? nativeErr.message : 'unknown'}`,
              null,
              { error: 'NATIVE_SHEET_CREATE_FAILED', completedPhases: i, lessonId }
            );
          }
          if (i < phases.length - 1) __updateLessonRow_(lessonId, { lessonJson });
          continue;
        }

        if (phase.formId) continue; // resume: 既に作成済みは skip

        const phaseAllowResubmit = phase.templateOptions && phase.templateOptions.allowResubmit;
        const formOpts = Object.assign({}, phase.templateOptions || {}, {
          lessonName,
          phaseName: phase.name || '',
          question: phase.question || '',
          classChoices: sharedClasses,
          allowResubmit: phaseAllowResubmit != null ? Boolean(phaseAllowResubmit) : lessonAllowResubmit
        });
        const formResult = createTemplateForm(phase.formTemplate, formOpts);
        if (!formResult || !formResult.success) {
          // Partial failure: ここまでの進捗を draft のまま保存して resumable に。
          __updateLessonRow_(lessonId, { lessonJson });
          return createErrorResponse(
            `phase ${i + 1} (${phase.name}) の Form 作成に失敗しました: ${(formResult && (formResult.error || formResult.message)) || 'unknown'}`,
            null,
            { error: 'FORM_CREATE_FAILED', completedPhases: i, lessonId }
          );
        }

        phase.formId = formResult.formId || formResult.formData?.formId || '';
        phase.formUrl = formResult.formUrl || formResult.formData?.formUrl || '';
        phase.spreadsheetId = formResult.spreadsheetId || '';
        phase.sheetName = formResult.sheetName || 'フォームの回答 1';
        // 作ったフォームの列の意味は決まっている (推定しない = 回答 0 件でもボードに出せる)。
        if (formResult.columnMapping) phase.columnMapping = formResult.columnMapping;

        // Form を「受付中」にするのは phase 0 のみ。i>0 は close。
        __setFormAcceptingResponses_(phase, i === 0);

        // 進捗を逐次永続化 (次クリックで resume 可能)。
        //   最後の phase は次の applyConfigPatch_ + state=active の write でまとめて書くので skip。
        if (i < phases.length - 1) {
          __updateLessonRow_(lessonId, { lessonJson });
        }
      }

      // Phase 0 を user config に反映 → 既存 view 経路で即座に board 表示可能。
      //   publishApp を呼ばず applyConfigPatch_ で直接 merge (高速 + lifecycle 干渉なし)。
      const patchResult = applyConfigPatch_(userId, __boardPatchForPhase_(phases[0], lessonJson, lessonId), { publish: false, replaceKeys: ['columnMapping'] });
      if (!patchResult.success) {
        // Patch 失敗時も Form は既に作成済み。state は draft のまま、lessonJson は最新で書く。
        __updateLessonRow_(lessonId, { lessonJson });
        return createErrorResponse(
          `phase 0 の active 化に失敗しました: ${patchResult.message || 'unknown'}`,
          null,
          { error: 'PHASE_ACTIVATE_FAILED', lessonId }
        );
      }

      // 初回 transition を記録 (phase 0 開始)
      lessonJson.profileTransitions = lessonJson.profileTransitions || [];
      lessonJson.profileTransitions.push({ ts: new Date().toISOString(), from: null, to: 0 });

      // state を active に遷移 + startedAt 記録
      const startedAt = new Date().toISOString();
      const finalResult = __updateLessonRow_(lessonId, {
        state: 'active',
        startedAt,
        lessonJson
      });
      if (!finalResult.success) {
        return createErrorResponse(finalResult.message || finalResult.error);
      }
      __invalidateViewerLessonPhase_(userId);
      return createSuccessResponse('lesson 開始しました', { lesson: finalResult.lesson });
    } finally {
      if (startLockKey && typeof releaseCacheLock_ === 'function') releaseCacheLock_(startLockKey, startLockToken);
      if (lock && lock.releaseLock) {
        try { lock.releaseLock(); } catch (_) { /* lock は TTL で自動解放される */ }
      }
    }
  } catch (error) {
    logError_('startLesson', error);
    return createExceptionResponse(error);
  }
}

/**
 * フェーズを 1 つ進める/戻す。
 *   - 累積回答は削除しない (= 戻して再進行で同じ Form が再開する)
 *   - publishApp は呼ばず applyConfigPatch_ で user config を直接書き換える
 *   - ボードにつながっていない授業は送らない。options.switchBoard なら先につなぎ直す
 *     (「ボードにつながっている授業」の Why)
 */
function advanceLessonPhase(userId, lessonId, direction, targetIndex, options) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;
    const { found } = auth;

    if (found.lesson.state !== 'active') {
      return createErrorResponse('FORBIDDEN_STATE: lesson が active でないため進められません');
    }

    const lessonJson = deepClone(found.lesson.lessonJson || {});
    const phases = lessonJson.phases || [];
    const fromIdx = __activePhaseIndex_(lessonJson);

    // targetIndex を渡せば任意 phase へ直接ジャンプできる。
    //   Why: 回答ボード側の phase pill は「今どこにいるか」を全 phase 並べて見せるので、
    //   隣以外を押せてしまう。±1 しか無いと押しても何も起きない死んだ UI になる。
    //   遷移の中身 (snapshot → row write → Form 開閉 → config patch) は from/to が
    //   何であっても同じなので、経路は 1 本のまま添字の決め方だけを分ける。
    let toIdx;
    if (targetIndex !== undefined && targetIndex !== null && targetIndex !== '') {
      toIdx = Number(targetIndex);
      if (!Number.isInteger(toIdx)) return createErrorResponse('targetIndex が不正です');
    } else {
      toIdx = direction === 'previous' ? fromIdx - 1 : fromIdx + 1;
    }
    // 同じフェーズへの切替 = config の再適用 (自己修復)。
    //   Why: 切替は「lesson row を先に確定 → config patch」の順で、row 成功後に
    //   config patch が落ちる (429 で users シートが読めない等) と、授業は次フェーズ、
    //   ボード config は前フェーズのまま止まる。教師がもう一度同じフェーズを押したとき
    //   「既にそのフェーズです」で弾くと、直す手段が無くなる。冪等なので再適用でよい。
    const isReapply = toIdx === fromIdx;
    if (isReapply) {
      if (toIdx < 0 || toIdx >= phases.length) return createErrorResponse('targetIndex が不正です');
    } else {
      if (toIdx < 0) return createErrorResponse('既に最初のフェーズです');
      if (toIdx >= phases.length) return createErrorResponse('既に最後のフェーズです (終了するには「⏹ 終了」を押してください)');
    }

    const boardLessonId = __boardLessonId_(userId);
    const onBoard = boardLessonId === lessonId;
    if (!onBoard && !(options && options.switchBoard)) return __notOnBoardResponse_(boardLessonId);

    // つながっていなければ、記録 (snapshot) を取る前にボードをこの授業へつなぎ直す。
    //   記録はボードが映しているデータを写すので、先に取ると別の授業の回答が入る。
    if (isReapply || !onBoard) {
      const reapply = __attachBoardToLessonPhase_(userId, lessonId, lessonJson, fromIdx);
      if (!reapply.success) {
        return createErrorResponse(`フェーズ設定の再適用に失敗しました: ${reapply.message || 'unknown'}`);
      }
      if (isReapply) {
        return createSuccessResponse(`フェーズ ${toIdx + 1}: ${phases[toIdx].name} の設定を再適用しました`, {
          lesson: found.lesson,
          activePhaseIndex: toIdx,
          reapplied: true,
          switchedBoard: !onBoard
        });
      }
    }

    // Why: 移行 *前* に outgoing phase の rows を freeze する。順序を逆にすると
    //   user config が次 phase の columnMapping を指した状態で capture することになり、
    //   replay が破綻する。capture は config 切替より前 (= 現状 fromIdx) で行う。
    const leaveSnapIdx = __snapshotPhaseOnLeave_(lessonJson, fromIdx);
    // 取り損ねた印は、切替の成功の応答に載せる (reason: success の応答の診断コード)。
    const recordFailure = leaveSnapIdx >= 0
      ? (__captureLeavingSnapshot_(userId, lessonJson, leaveSnapIdx, lessonId) || {})
      : {};

    lessonJson.profileTransitions = lessonJson.profileTransitions || [];
    lessonJson.profileTransitions.push({ ts: new Date().toISOString(), from: fromIdx, to: toIdx });

    // Why この順序: lesson row (= 「今どのフェーズか」 の真実) を etag 検証付きで *先に* 確定する。
    //   旧実装は Form/config を先に切替えてから row write していたため、 最後の write が
    //   etag_mismatch で失敗すると「config は次 phase・lessonJson は前 phase」 の不整合が残り
    //   __activePhaseIndex_ がズレた。 row write を concurrency gate にし、 成功後に
    //   *冪等な* 副作用 (Form open/close, config patch — 二重適用しても無害) を適用する。
    // 読んだときの etag を渡す (compare-and-set)。二重クリックや別タブ、unpublish の自動終了と
    //   同時に走ったとき、後の書き込みが前の snapshots / 遷移履歴を飲み込まないようにする。
    const result = __updateLessonRow_(lessonId, { lessonJson }, found.lesson.etag || undefined);
    if (!result.success) {
      // Why error preservation: __updateLessonRow_ は 'etag_mismatch' を error フィールドで返す。
      //   旧来は createErrorResponse(message || error) のみで wrap し error code を捨てて
      //   いたため、frontend の auto-retry-on-mismatch ロジックが triggers されなかった
      //   (Error envelope audit F4)。
      return createErrorResponse(result.message || result.error, null,
        result.error ? { error: result.error, currentEtag: result.currentEtag } : null);
    }
    __invalidateViewerLessonPhase_(userId);

    // 現フェーズ Form を close、次フェーズ Form を open (冪等)。
    __setFormAcceptingResponses_(phases[fromIdx], false);
    __setFormAcceptingResponses_(phases[toIdx], true);

    // user config を次フェーズに切替 (board が即座に新フェーズに対応; 冪等)
    const target = phases[toIdx];
    let patchResult = applyConfigPatch_(userId, __boardPatchForPhase_(target, lessonJson, lessonId), { publish: false, replaceKeys: ['columnMapping'] });
    // ボードの設定の保存が、別の保存と重なって断られた (etag_mismatch)。
    //   Why: 2026-11-20 の 3組の試しで、続けて切り替えると「Configuration has been modified by another user」が
    //   出た (授業は進んでいるのに、ボードの設定だけが前のまま)。重なったのは切替どうし (押し直し・別の端末) で、
    //   どちらも同じ「授業のフェーズに合わせる」書き込み。授業がまだ toIdx にいるときだけ、users の cache を
    //   古くして読み直し、1 回だけかけ直す。もう別のフェーズへ進んでいたら、後の切替の設定を上書きしない。
    if (!patchResult.success && patchResult.error === 'etag_mismatch') {
      const now = __findLessonByIdCached_(lessonId, { noStale: true });
      const nowIdx = (now && now.lesson) ? __activePhaseIndex_(now.lesson.lessonJson || {}) : -1;
      if (nowIdx !== toIdx) {
        console.warn('[lesson/advance] config patch superseded by a later switch', { lessonId, toIdx, nowIdx });
        return createSuccessResponse(`フェーズ ${toIdx + 1}: ${target.name} に切替えたあと、別の切替が行われました`, {
          lesson: (now && now.lesson) || result.lesson,
          activePhaseIndex: nowIdx >= 0 ? nowIdx : toIdx,
          superseded: true
        }, recordFailure);
      }
      if (typeof clearDatabaseUserCache_ === 'function') clearDatabaseUserCache_();
      patchResult = applyConfigPatch_(userId, __boardPatchForPhase_(target, lessonJson, lessonId), { publish: false, replaceKeys: ['columnMapping'] });
      if (patchResult.success) console.warn('[lesson/advance] config patch retried after etag_mismatch', { lessonId, toIdx });
    }
    if (!patchResult.success) {
      // 授業 (lesson row) は既に次フェーズ。もう一度同じフェーズを押せば config だけ再適用される。
      return createErrorResponse(
        `フェーズ切替に失敗しました: ${patchResult.message || 'unknown'}。もう一度「${target.name}」を押すと設定を再適用します`,
        null,
        { error: 'PHASE_CONFIG_PATCH_FAILED', activePhaseIndex: toIdx }
      );
    }

    // 「出会う」に入る前に、児童が最初の poll で読むボードの cache を温める。
    //   Why: 「考える」の間は誰もボードを読まないので直前の結果が無く、切替の直後に学級全員が
    //   同時に読んで 429 になった (2026-09-30)。教師の 1 実行がクラスごとに読んでおけば、
    //   児童は全員 cache hit で入れる。失敗しても切替は成立している (児童は次の poll で読み直す)。
    if (target.screenRole === LESSON_SCREEN_ROLES.BROWSE && typeof prewarmBoardDataCache_ === 'function') {
      try {
        const warm = prewarmBoardDataCache_(userId, getCurrentEmail(), lessonJson.classes);
        if (warm.failed > 0) console.warn(`[lesson/advance] board cache prewarm failed=${warm.failed} warmed=${warm.warmed}`);
      } catch (e) {
        console.warn('[lesson/advance] board cache prewarm error:', e && e.message);
      }
    }

    return createSuccessResponse(`フェーズ ${toIdx + 1}: ${target.name} に切替えました`, {
      lesson: result.lesson,
      activePhaseIndex: toIdx
    }, recordFailure);
  } catch (error) {
    logError_('advanceLessonPhase', error);
    return createExceptionResponse(error);
  }
}

/**
 * 完了した授業を再開する (completed → active)。
 *
 * Why: 「翌日に続きを受け付けたい」「終了操作が早すぎた」を救う逆遷移。
 *   再開位置は profileTransitions の最終 to (= 終了時に active だった phase)。
 *
 * 順序は advanceLessonPhase と同じ思想: lesson row (真実) を先に確定し、
 * 冪等な副作用 (Form 受付再開 / config patch) を後に適用する。
 * snapshot は触らない — 次にフェーズを離れるとき通常経路で焼き直され、
 * 読めなかった場合も __upsertSnapshot_ のガードが既存記録を守る。
 */
function reopenLesson(userId, lessonId) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;
    const { found } = auth;

    if (found.lesson.state === 'active') {
      return createSuccessResponse('already active', { lesson: found.lesson });
    }
    if (found.lesson.state !== 'completed') {
      return createErrorResponse('FORBIDDEN_STATE: 完了した授業のみ再開できます');
    }

    const lessonJson = deepClone(found.lesson.lessonJson || {});
    const phases = Array.isArray(lessonJson.phases) ? lessonJson.phases : [];
    if (phases.length === 0) return createErrorResponse('phase が定義されていません');
    const idx = Math.min(__activePhaseIndex_(lessonJson), phases.length - 1);

    const result = __updateLessonRow_(lessonId, { state: 'active', endedAt: '', lessonJson }, found.lesson.etag || undefined);
    if (!result.success) {
      return createErrorResponse(result.message || result.error, null,
        result.error ? { error: result.error, currentEtag: result.currentEtag } : null);
    }
    __invalidateViewerLessonPhase_(userId);

    // 再開 phase の Form だけ受付再開 (他 phase は advance が通過時に開閉する)。
    __setFormAcceptingResponses_(phases[idx], true);

    // config を再開 phase に合わせる + auto-archive の safety net marker を立てる
    //   (通常は publishApp が立てるが、再開はボード公開済みのまま行われうる)。
    const patch = Object.assign(
      __boardPatchForPhase_(phases[idx], lessonJson, lessonId),
      { currentLessonStartedAt: new Date().toISOString() }
    );
    const patchResult = applyConfigPatch_(userId, patch, { publish: false, replaceKeys: ['columnMapping'] });
    if (!patchResult.success) {
      return createErrorResponse(`再開しましたが board 設定の切替に失敗しました: ${patchResult.message || 'unknown'}`);
    }

    return createSuccessResponse(`授業を再開しました (フェーズ ${idx + 1}: ${phases[idx].name})`, {
      lesson: result.lesson,
      activePhaseIndex: idx
    });
  } catch (error) {
    logError_('reopenLesson', error);
    return createExceptionResponse(error);
  }
}

/**
 * Lesson を completed に遷移し、最終 snapshot を archive。
 *   - 全 phase Form を close
 *   - 現フェーズの rows を snapshots[currentPhase] に保存
 *   - user config の formUrl 等は触らない (viewer URL は引き続き読める)
 */
function endLesson(userId, lessonId, options) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;
    const { found } = auth;

    if (found.lesson.state !== 'active') {
      return createErrorResponse('FORBIDDEN_STATE: lesson が active でないため終了できません');
    }

    const lessonJson = deepClone(found.lesson.lessonJson || {});
    const phases = lessonJson.phases || [];
    const currentIdx = __activePhaseIndex_(lessonJson);

    // 終了のときも現フェーズの記録を取るので、ボードにつながっている授業だけにする
    //   (advanceLessonPhase と同じ。つながっていない授業の記録は別の授業の回答になる)。
    const boardLessonId = __boardLessonId_(userId);
    if (boardLessonId !== lessonId) {
      if (!(options && options.switchBoard)) return __notOnBoardResponse_(boardLessonId);
      const attached = __attachBoardToLessonPhase_(userId, lessonId, lessonJson, currentIdx);
      if (!attached.success) {
        return createErrorResponse(`ボードの切替に失敗しました: ${attached.message || 'unknown'}`);
      }
    }

    // 全 phase Form を close (締切)
    phases.forEach(p => __setFormAcceptingResponses_(p, false));

    // 現フェーズの rows を freeze して snapshots に upsert。capture 失敗時は reason 付き空 snapshot
    //   が積まれ、endLesson 自体は成功する (lesson は必ず completed に遷移する原則)。
    const endSnapIdx = __snapshotPhaseOnLeave_(lessonJson, currentIdx);
    const recordFailure = endSnapIdx >= 0
      ? (__captureLeavingSnapshot_(userId, lessonJson, endSnapIdx, lessonId) || {})
      : {};

    const endedAt = new Date().toISOString();
    const result = __updateLessonRow_(lessonId, {
      state: 'completed',
      endedAt,
      lessonJson
    }, found.lesson.etag || undefined);
    if (!result.success) {
      // Why: etag_mismatch などの error code を捨てず propagate (Error envelope audit F4)
      return createErrorResponse(result.message || result.error, null,
        result.error ? { error: result.error, currentEtag: result.currentEtag } : null);
    }
    __invalidateViewerLessonPhase_(userId);
    return createSuccessResponse('lesson を終了しました。振り返り画面でいつでも再生できます。', {
      lesson: result.lesson,
      reviewUrl: '?mode=review&lessonId=' + encodeURIComponent(lessonId)
    }, recordFailure);
  } catch (error) {
    logError_('endLesson', error);
    return createExceptionResponse(error);
  }
}

/**
 * 授業の全 Form の回答受付を締め切る (状態を問わず実行できる)。
 *
 * Why endLesson と別に要るか: endLesson は active な授業しか対象にできない。
 *   すでに completed の授業で Form が開いたままなら、締め切る手段が
 *   「Google フォームを開いて 1 つずつ」しかなくなる。教師をアプリの外に出さない。
 *
 * Why 教師本人が実行する必要があるか: FormApp は Form の所有者の権限で動く。
 *   API キー経由 (管理者) では他人の Form を開けないので、管理パネルから
 *   本人が実行する導線として用意する。
 *
 * @returns {Object} { closed, failed, repaired, total }
 */
function closeLessonForms(userId, lessonId) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;
    const { found } = auth;

    const lessonJson = deepClone(found.lesson.lessonJson || {});
    const phases = Array.isArray(lessonJson.phases) ? lessonJson.phases : [];
    if (phases.length === 0) {
      return createErrorResponse('フェーズがありません');
    }
    if (__isNativePhase_({}, lessonJson)) {
      return createSuccessResponse('この授業は Google フォームを使っていません', {
        closed: 0, failed: 0, repaired: 0, total: 0
      });
    }

    let closed = 0, failed = 0, repaired = 0;
    const failedPhases = [];
    for (let i = 0; i < phases.length; i++) {
      const before = phases[i].formId;
      if (__setFormAcceptingResponses_(phases[i], false)) {
        closed++;
        // __openLessonForm_ が編集用 ID に直していたら記録する。
        if (phases[i].formId !== before) repaired++;
      } else {
        failed++;
        failedPhases.push(phases[i].name || ('フェーズ ' + (i + 1)));
      }
    }

    // 復旧した formId を永続化する (次回は 1 発で開く)。
    if (repaired > 0) __updateLessonRow_(lessonId, { lessonJson });

    const msg = failed === 0
      ? `${closed} 件のフォームを締め切りました`
      : `${closed} 件を締め切り、${failed} 件は開けませんでした (${failedPhases.join(' / ')})`;
    return createSuccessResponse(msg, { closed, failed, repaired, total: phases.length });
  } catch (error) {
    logError_('closeLessonForms', error);
    return createExceptionResponse(error);
  }
}

// ----- Auto-archive (unpublishBoard hook + 23:00 cron sweep) -----

/**
 * unpublishBoard 経由で呼ばれる auto-archive 判定 + 実行。
 *
 * Why: 教師が「公開を終了」した瞬間 = 授業終了の意思表示。
 *   下記条件を満たすときだけ endLesson を実行し、archive する。
 *   - currentLessonStartedAt から 5 分以上経過 (< 5 分はデモ操作とみなして skip)
 *   - 回答が 1 件以上 (0 件 = 授業として成立してない)
 *
 *   __applyPublishStateChange_ の同 save 内で呼ばれ、archived=true なら
 *   呼び出し側で activeLessonId / currentLessonStartedAt をクリアする。
 *
 * @returns {Object} { archived: boolean, lessonId?: string, reason?: string }
 */
function __maybeAutoArchiveLesson_(targetUser, currentConfig) {
  try {
    const activeLessonId = currentConfig.activeLessonId;
    const startedAt = currentConfig.currentLessonStartedAt;
    if (!activeLessonId || !startedAt) return { archived: false, reason: 'no_active_lesson' };
    if (__isManualEndLesson_(activeLessonId)) return { archived: false, reason: 'manual_end_only' };

    const elapsedMs = Date.now() - new Date(startedAt).getTime();
    if (!(elapsedMs >= LESSON_AUTO_ARCHIVE_MIN_MS)) {
      return { archived: false, reason: 'too_short' };
    }

    let responseCount = 0;
    try {
      const data = getPublishedSheetData(null, 'newest', true, targetUser.userId);
      responseCount = (data && Array.isArray(data.data)) ? data.data.length : 0;
    } catch (fetchErr) {
      logError_('__maybeAutoArchiveLesson_:fetchCount', fetchErr);
      return { archived: false, reason: 'fetch_failed' };
    }
    if (responseCount < LESSON_AUTO_ARCHIVE_MIN_RESPONSES) {
      return { archived: false, reason: 'no_responses' };
    }

    const endResult = endLesson(targetUser.userId, activeLessonId);
    if (!endResult || !endResult.success) {
      logError_('__maybeAutoArchiveLesson_:endLesson', new Error(endResult && endResult.message));
      return { archived: false, reason: 'end_failed' };
    }
    return { archived: true, lessonId: activeLessonId };
  } catch (error) {
    logError_('__maybeAutoArchiveLesson_', error);
    return { archived: false, reason: 'exception' };
  }
}

/**
 * 自動アーカイブの対象外か (= 教師が「授業終了」を押すまで終わらない授業か)。
 *
 * Why 授業モードを対象外にするか: 実態は 1 つの授業を複数クラス × 複数日で使う
 *   (2026-09 は 4 クラス 3 週間)。「ボードを非公開にしたら終了」の safety net は Form 経由の
 *   1 コマ授業を想定したもので、授業モードに当たると授業が勝手に終わっていて、児童の ● → ★ の
 *   続きが取れなくなる。
 *   lesson 行が読めない (429 等) ときも対象外に倒す: 読めないときに終了させる理由はない。
 */
function __isManualEndLesson_(lessonId) {
  try {
    const found = __findLessonByIdCached_(lessonId);
    if (!found || !found.lesson) return true;
    return __isNativePhase_({}, found.lesson.lessonJson || {});
  } catch (error) {
    logError_('__isManualEndLesson_', error);
    return true;
  }
}

/**
 * phase の並び順を入れ替える (保守オペレーション)。
 *
 * Why: v2894 の profiles 取り込みは「保存順」を phase 順として引き継いだため、
 *   実際の授業順 (遷移ログ) と配列順が食い違う lesson が存在する。pill は配列順で
 *   並ぶので、教師には「導入より本時が先」に見える。
 *
 * 整合性: phaseIndex は 3 箇所に現れる — phases 配列 / snapshots / lesson_responses の
 *   行 (hydrate の照合キー)。行は in-place 編集せず、hydrate で読み戻してから新しい
 *   phaseIndex で追記し直し、ポインタを差し替える (旧範囲は孤児 = 無害)。
 *
 * @param {number[]} order - 新しい並び。旧 index の列挙 (例 [1,0,2] = 旧1 が先頭へ)
 */
function reorderLessonPhases(userId, lessonId, order) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;
    const { found } = auth;
    const lessonJson = deepClone(found.lesson.lessonJson || {});
    const phases = Array.isArray(lessonJson.phases) ? lessonJson.phases : [];

    // order は 0..n-1 の順列であること
    if (!Array.isArray(order) || order.length !== phases.length
        || [...order].sort((a, b) => a - b).some((v, i) => v !== i)) {
      return createErrorResponse('order は phase 数と同じ長さの順列で指定してください');
    }
    if (order.every((v, i) => v === i)) {
      return createSuccessResponse('並び順は既にその通りです', { changed: false });
    }
    const newIndexOf = [];            // 旧 index → 新 index
    order.forEach((oldIdx, newIdx) => { newIndexOf[oldIdx] = newIdx; });

    // アーカイブ行の phaseIndex を新順序で書き直すため、先に読み戻す
    __hydrateLessonSnapshots_({ lessonId, lessonJson });

    lessonJson.phases = order.map(i => phases[i]);
    lessonJson.profileTransitions = (lessonJson.profileTransitions || []).map(t => ({
      ...t,
      from: (t.from === null || t.from === undefined) ? t.from : newIndexOf[t.from],
      to: newIndexOf[t.to]
    }));
    if (lessonJson.meta && Array.isArray(lessonJson.meta.profileNames)) {
      lessonJson.meta.profileNames = lessonJson.phases.map(p => p.name);
    }

    lessonJson.snapshots = (lessonJson.snapshots || []).map(sn => {
      const newIdx = newIndexOf[sn.phaseIndex];
      const rows = Array.isArray(sn.rows) ? sn.rows : [];
      if (rows.length > 0) {
        const pointer = __writeArchiveRows_(lessonId, newIdx, rows);
        if (pointer) {
          return { ...sn, phaseIndex: newIdx, rows: [],
            sheet: pointer.sheet, startRow: pointer.startRow, rowCount: pointer.rowCount };
        }
        // 書き直せなければ旧ポインタを捨てて inline のまま保持 (データ喪失より整合性劣化を選ぶ)
        return { ...sn, phaseIndex: newIdx, sheet: null, startRow: -1, rowCount: rows.length, rows };
      }
      return { ...sn, phaseIndex: newIdx };
    }).sort((a, b) => Number(a.phaseIndex) - Number(b.phaseIndex));

    const result = __updateLessonRow_(lessonId, { lessonJson });
    if (!result.success) return createErrorResponse(result.message || result.error);
    return createSuccessResponse('phase の並び順を変更しました', {
      changed: true,
      phases: lessonJson.phases.map((p, i) => i + ':' + p.name),
      activePhaseIndex: __activePhaseIndex_(lessonJson)
    });
  } catch (error) {
    logError_('reorderLessonPhases', error);
    return createExceptionResponse(error);
  }
}

/**
 * 指定 phase のアーカイブを「現在の公開ボード」から焼き直す。
 * 用途: 移行時に本文が切り詰められていた phase を、元 SS が読める状態で全文化する。
 *   config.spreadsheetId が対象 phase の SS を指していることは呼び出し側の責任
 *   (previewBoard で件数を確認してから呼ぶ)。
 */
function recaptureLessonArchive(userId, lessonId, phaseIndex) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;
    const { found } = auth;
    const idx = Number(phaseIndex);
    const lessonJson = deepClone(found.lesson.lessonJson || {});
    const phases = Array.isArray(lessonJson.phases) ? lessonJson.phases : [];
    if (!Number.isInteger(idx) || idx < 0 || idx >= phases.length) {
      return createErrorResponse('phaseIndex が不正です');
    }
    // 記録はボードが映しているデータを写すので、ボードがこの授業のこのフェーズを映している
    //   ときだけ焼き直す。それ以外で取ると、別の授業・別のフェーズの回答が記録になる。
    if (__boardLessonId_(userId) !== lessonId || idx !== __activePhaseIndex_(lessonJson)) {
      return createErrorResponse('焼き直しは、ボードがこの授業のそのフェーズを映しているときだけできます', null, { error: 'NOT_ON_BOARD' });
    }
    const snapshot = __captureSnapshot_(userId, lessonJson, idx, lessonId);
    if (snapshot.reason) {
      return createErrorResponse('再取得失敗: ' + snapshot.reason);
    }
    __upsertSnapshot_(lessonJson, snapshot);
    const result = __updateLessonRow_(lessonId, { lessonJson });
    if (!result.success) return createErrorResponse(result.message || result.error);
    return createSuccessResponse('phase ' + idx + ' を全文で焼き直しました', {
      phaseIndex: idx, rowCount: snapshot.rowCount, startRow: snapshot.startRow
    });
  } catch (error) {
    logError_('recaptureLessonArchive', error);
    return createExceptionResponse(error);
  }
}

// アーカイブの 1 行を振り返りの行に戻す。10〜13 列 (リアクションの数・ハイライト) は、
//   lesson.backfillReactions で足した授業だけが持つ。無ければ項目ごと付けない。
function __archiveValuesToRow_(v) {
  const row = {
    rowIndex: __cellToNumOrNull_(v[2]),
    timestamp: String(v[3] || ''),
    class: String(v[4] || ''),
    answer: v[5],
    reason: v[6],
    numericX: __cellToNumOrNull_(v[7]),
    numericY: __cellToNumOrNull_(v[8])
  };
  const counts = { UNDERSTAND: __cellToNumOrNull_(v[9]) || 0, LIKE: __cellToNumOrNull_(v[10]) || 0, CURIOUS: __cellToNumOrNull_(v[11]) || 0 };
  if (counts.UNDERSTAND || counts.LIKE || counts.CURIOUS) row.reactions = counts;
  if (v[12] === true || /^true$/i.test(String(v[12] || '').trim())) row.highlight = true;
  return row;
}

// 時刻の列 (4 列目) はセルの見えている文字で読む (values を書き換える)。
//   Why: 記録は時刻を「yyyy/MM/dd HH:mm」の文字で書くが、シートがそれを日付に読み替える。DB の
//   タイムゾーン (配置の DB は America/Los_Angeles だった) とスクリプトのタイムゾーンが違うと、
//   値で読み戻した時刻がずれた (2026-05 の授業が 9 時間後の英語表記で振り返りに出ていた)。
//   見えている文字は書いたときのまま。
function __useShownArchiveTimestamps_(sheet, startRow, values) {
  if (!values.length) return;
  const range = sheet.getRange(startRow, 4, values.length, 1);
  if (typeof range.getDisplayValues !== 'function') return;
  const shown = range.getDisplayValues() || [];
  values.forEach((v, i) => { if (shown[i]) v[3] = shown[i][0]; });
}

// 読む列数。9 列だった頃のシートを列数が足りないまま読んで落ちないよう、シートの列数で頭打ちにする。
function __archiveReadWidth_(sheet) {
  const width = LESSON_RESPONSES_SHEET_HEADERS.length;
  return (sheet && typeof sheet.getMaxColumns === 'function') ? Math.min(width, sheet.getMaxColumns()) : width;
}

/**
 * 終わった授業の記録に、元の回答シートのリアクションの数とハイライトの有無を足す (保守オペレーション)。
 *
 * Why: 記録は答え・理由・位置・クラス・時刻だけを残してきた (v2738〜)。リアクションのセルは
 *   押した人のメールなので残さないが、数とハイライトの有無は個人を特定しない。元の回答シートが
 *   残っていれば、記録の行番号の行から読める。
 * 照合: 記録の行番号の行と時刻 (分まで) が一致する行にだけ足す。行を消して行がずれていたら、
 *   別の回答に付けないよう足さない (unmatched の数だけ返す)。
 * 授業中の授業は対象外 (フェーズの記録を取り直すと、この 4 列は無い行になる)。
 *
 * @param {Object} [opts] - { dryRun } 数えるだけで書かない
 * @returns フェーズごとの件数だけ (行の中身は返さない)
 */
function __backfillArchiveReactions_(userId, lessonId, opts) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;
    const lesson = auth.found.lesson;
    if (lesson.state === 'active') {
      return createErrorResponse('授業中の授業には足せません。終えてから実行してください');
    }
    const lessonJson = lesson.lessonJson || {};
    const phases = Array.isArray(lessonJson.phases) ? lessonJson.phases : [];
    const snaps = (Array.isArray(lessonJson.snapshots) ? lessonJson.snapshots : [])
      .filter(sn => sn && sn.sheet && sn.startRow > 0 && sn.rowCount > 0);
    const dryRun = Boolean(opts && opts.dryRun);
    const db = openDatabase();
    if (!db) return createErrorResponse('DB を開けませんでした');
    const extraHeaders = LESSON_RESPONSES_SHEET_HEADERS.slice(9);
    const minuteKey = (value) => {
      const k = (value === '' || value === null || value === undefined) ? '-' : formatTimestamp(value);
      return k === '-' ? null : k;
    };
    const phaseResults = [];

    for (const sn of snaps) {
      const phase = phases[sn.phaseIndex] || {};
      const out = { phaseIndex: sn.phaseIndex, name: phase.name || '', rows: 0, matched: 0, unmatched: 0,
        withReactions: 0, highlighted: 0, totals: { UNDERSTAND: 0, LIKE: 0, CURIOUS: 0 } };
      phaseResults.push(out);
      if (!phase.spreadsheetId || !phase.sheetName) { out.skipped = 'NO_SOURCE_SHEET'; continue; }
      const src = openSpreadsheet(phase.spreadsheetId, { context: 'lesson_backfill' });
      const srcSheet = src && src.getSheet(phase.sheetName);
      if (!srcSheet) { out.skipped = 'SOURCE_SHEET_MISSING'; continue; }
      const archive = db.getSheetByName(sn.sheet);
      if (!archive) { out.skipped = 'ARCHIVE_SHEET_MISSING'; continue; }
      if (archive.getMaxColumns() < LESSON_RESPONSES_SHEET_HEADERS.length) {
        archive.insertColumnsAfter(archive.getMaxColumns(), LESSON_RESPONSES_SHEET_HEADERS.length - archive.getMaxColumns());
      }

      const srcValues = srcSheet.getDataRange().getValues();
      const head = (srcValues[0] || []).map(h => String(h || '').trim());
      const tsCol = head.findIndex(h => /^(timestamp|タイムスタンプ)$/i.test(h));
      const col = { UNDERSTAND: head.indexOf('UNDERSTAND'), LIKE: head.indexOf('LIKE'), CURIOUS: head.indexOf('CURIOUS'), HIGHLIGHT: head.indexOf('HIGHLIGHT') };
      const count = (srcRow, key) => (col[key] < 0 ? 0 : String(srcRow[col[key]] || '').split('|').filter(e => e.trim()).length);

      const values = archive.getRange(sn.startRow, 1, sn.rowCount, LESSON_RESPONSES_SHEET_HEADERS.length).getValues();
      __useShownArchiveTimestamps_(archive, sn.startRow, values);
      const extra = values.map((v) => {
        const keep = [v[9], v[10], v[11], v[12]];
        // 他の授業の行 (ポインタのずれ) は触らない
        if (String(v[0]) !== String(lessonId) || Number(v[1]) !== Number(sn.phaseIndex)) return keep;
        out.rows++;
        const srcRow = srcValues[Number(v[2]) - 1];
        const key = minuteKey(v[3]);
        if (!srcRow || tsCol < 0 || !key || minuteKey(srcRow[tsCol]) !== key) { out.unmatched++; return keep; }
        out.matched++;
        const u = count(srcRow, 'UNDERSTAND'), l = count(srcRow, 'LIKE'), c = count(srcRow, 'CURIOUS');
        const h = col.HIGHLIGHT >= 0 && (srcRow[col.HIGHLIGHT] === true || /^true$/i.test(String(srcRow[col.HIGHLIGHT] || '').trim()));
        if (u || l || c) out.withReactions++;
        if (h) out.highlighted++;
        out.totals.UNDERSTAND += u; out.totals.LIKE += l; out.totals.CURIOUS += c;
        return [u || '', l || '', c || '', h ? true : ''];
      });
      if (!dryRun && out.matched > 0) {
        archive.getRange(1, 10, 1, extraHeaders.length).setValues([extraHeaders]);
        archive.getRange(sn.startRow, 10, extra.length, extraHeaders.length).setValues(extra);
      }
    }
    return createSuccessResponse(dryRun ? '数えました (書いていません)' : 'リアクションの数とハイライトを足しました',
      { lessonId, dryRun, phases: phaseResults });
  } catch (error) {
    logError_('__backfillArchiveReactions_', error);
    return createExceptionResponse(error);
  }
}

// =====================================================================
// 授業モード (native 入力) の公開 API
//
// 児童の端末から直接呼ばれる。owner 限定の管理 API とは別経路で、認可は
// 「公開中のボードを見ている本人」であること (リアクションと同じ基準)。
// =====================================================================

/**
 * 児童が見ている授業の「今のフェーズ」を返す。
 *
 * getActiveLessonNav (owner 限定・全フェーズ一覧) とは別物。こちらは閲覧者に見せてよい
 * 最小限 = 今どのフェーズで、画面で何ができて、問いは何か、だけを返す。
 * Why 分けるか: 児童に未来のフェーズの問いや構成を先に見せない。
 *
 * @param {string} targetUserId - ボード所有者 (教師) の userId
 * @returns {Object|null} 授業中でなければ null
 */
/**
 * 児童 (viewer) 視点でボード所有者の config を読む。
 *
 * Why getConfigOrDefault(targetUserId) を直接呼ばないか: 中の findUserById_ は
 *   owner/admin 専用の厳格 ACL で、児童が他人のボードを見ると Access denied → 空 config
 *   になる。すると activeLessonId が消え、「授業なし」= 通常ボード (4 象限) が児童に出て
 *   入力画面が出ない・入力フェーズの他者マスクも効かない・投稿も拒否される、が同時に起きた
 *   (教師には正しく見えるので気付きにくい)。公開ボードは findPublishedBoardOwner_ で引く。
 *   併せて、拒否経路は cache に乗らず polling ごとに users シートを読んでいたので、
 *   429 の誘発源でもあった。
 */
function __viewerBoardConfig_(targetUserId) {
  if (!targetUserId) return {};
  if (typeof findPublishedBoardOwner_ === 'function') {
    const owner = findPublishedBoardOwner_(targetUserId, getCurrentEmail());
    if (!owner) return {};
    return getConfigOrDefault(owner.userId, owner);
  }
  return getConfigOrDefault(targetUserId);
}

// 児童の polling (5 秒間隔 × 学級人数) が毎回 lessons シートを Sheets API で読むと
//   (getSheets + getLastRow + TextFinder + header + row = 5 call/poll) 429 quota に当たる。
//   フェーズは教師が進めたときにしか変わらないので、短期 cache + 変更時の明示 invalidate で足りる。
const LESSON_PHASE_CACHE_TTL_S = 10;
// 読み込みに失敗した poll に返す「直前のフェーズ」の保持時間 (授業 1 コマ分)。
const LESSON_PHASE_LAST_TTL_S = 3600;
function __viewerLessonPhaseCacheKey_(targetUserId) {
  // v2: 値に ended (終えた授業につながったまま) の印が入る形。前の版が置いた { phase: null } は
  //   印を持たないので読まない (読むと、終えた授業で他の児童の行が見える。:last は 1 時間残る)。
  return 'lesson_phase_v2_' + targetUserId;
}

// フェーズ / 状態を変えた側 (start / advance / resume / end / delete) が呼ぶ。
//   これを忘れると児童は最大 10 秒古いフェーズを見る (機能的には次の TTL 切れで直る)。
function __invalidateViewerLessonPhase_(targetUserId) {
  if (!targetUserId || typeof CacheService === 'undefined') return;
  try {
    CacheService.getScriptCache().remove(__viewerLessonPhaseCacheKey_(targetUserId));
  } catch (_) { /* cache 不通は機能的に無害 (TTL 10 秒で自然に切れる) */ }
}

/**
 * @param {string} targetUserId
 * @param {Object} [opts]
 * @param {boolean} [opts.fresh] - true なら cache を読まない (submitLessonAnswer の権能検証用。
 *   フェーズ切替直後の投稿を、古い cache で受理しないため)
 */
// この実行の中で「授業のフェーズを判定できなかった」ボード (targetUserId → true)。
//   判定できないときの null は「授業中でない」と区別がつかないので、他の児童の行を隠す側
//   (__maskOthersDuringInputPhase_) がこれを見て、自分の行だけを返す。
const LESSON_PHASE_UNKNOWN_ = {};
function __lessonPhaseUnknown_(targetUserId) {
  return Boolean(targetUserId && LESSON_PHASE_UNKNOWN_[targetUserId]);
}

// この実行の中で「ボードが、終えた授業 (completed) のシートにつながったまま」と分かったボード
//   (targetUserId → true)。フェーズは null (授業中でない) と同じに返すが、他の児童の行を隠す側
//   (__maskOthersDuringInputPhase_) がこれを見て、児童には自分の行だけを返す。
//   Why: 授業を終えてもボードは公開のまま同じシートを指す。null のままだと学級の絞り込みが外れ、
//   まだその授業をしていない学級の児童に、前の学級の回答が見えていた (2026-10-30 に分かった不具合)。
//   終えたら非公開にする案は、再開のたびに公開し直す手間が増えるので採らない。
const LESSON_ENDED_ON_BOARD_ = {};
function __viewerOnEndedLesson_(targetUserId) {
  return Boolean(targetUserId && LESSON_ENDED_ON_BOARD_[targetUserId]);
}

function __getViewerLessonPhase_(targetUserId, opts) {
  try {
    if (!targetUserId) return null;
    delete LESSON_PHASE_UNKNOWN_[targetUserId];
    delete LESSON_ENDED_ON_BOARD_[targetUserId];
    const fresh = Boolean(opts && opts.fresh);
    const cacheKey = __viewerLessonPhaseCacheKey_(targetUserId);
    // cache の値 { phase, ended } を読む。ended は「終えた授業につながったまま」の印。
    const fromCached = (parsed) => {
      if (parsed && parsed.ended) LESSON_ENDED_ON_BOARD_[targetUserId] = true;
      return parsed && parsed.phase ? parsed.phase : null;
    };
    if (!fresh && typeof CacheService !== 'undefined') {
      try {
        const hit = CacheService.getScriptCache().get(cacheKey);
        if (hit) return fromCached(JSON.parse(hit));
      } catch (_) { /* cache 不通 / 壊れた値は再計算で回復する */ }
    }
    const computed = __computeViewerLessonPhase_(targetUserId, { fresh });
    // 終えた授業につながったまま: フェーズは null (授業中でない) として返し、印だけ立てる。
    const ended = Boolean(computed && computed.endedLessonOnBoard);
    const phase = ended ? null : computed;
    if (ended) LESSON_ENDED_ON_BOARD_[targetUserId] = true;
    if (phase === undefined) {
      // 読み込み失敗 (429 等)。「授業なし」を返すと児童の画面が授業から外れ、書きかけの入力が
      //   消える。polling 用には直前に分かっていたフェーズを返し、失敗は cache しない。
      //   投稿の検証 (fresh) は古いフェーズで受理しないよう null (= 受け付けない) のまま。
      if (fresh) return null;
      try {
        const last = CacheService.getScriptCache().get(cacheKey + ':last');
        if (last) return fromCached(JSON.parse(last));
      } catch (_) { /* 直前の値も読めない: 下で「判定できない」として返す */ }
      // 直前の値も無い: 授業を指しているのにフェーズが分からない。「授業なし」(null) を返すが、
      //   他の児童の行を隠す判定には「分からない」と伝える (考えるの最中に他人の回答を出さない)。
      LESSON_PHASE_UNKNOWN_[targetUserId] = true;
      return null;
    }
    if (typeof saveToCacheWithSizeCheck_ === 'function') {
      // null (授業中でない) も cache する。掲示板モードの polling で毎回 config を読まないため。
      const entry = ended ? { phase: null, ended: true } : { phase };
      if (!fresh) saveToCacheWithSizeCheck_(cacheKey, entry, LESSON_PHASE_CACHE_TTL_S);
      // 読み込み失敗時の代わりに返す「直前に分かっていたフェーズ」。
      saveToCacheWithSizeCheck_(cacheKey + ':last', entry, LESSON_PHASE_LAST_TTL_S);
    }
    return phase;
  } catch (error) {
    logError_('__getViewerLessonPhase_', error);
    if (targetUserId) LESSON_PHASE_UNKNOWN_[targetUserId] = true;   // 判定できない (他の児童の行は隠す)
    return null;
  }
}

// ボードがいま読むシートが、この授業のフェーズのシートか。
//   Why: 授業を終えたあと、先生がボードをふつうの掲示板 (別のシート) に戻しても activeLessonId は
//   残ることがある。そのときまで児童の回答を隠すと、掲示板が自分の回答だけになって壊れる。
function __boardShowsLessonSheet_(config, lessonJson) {
  const sheetName = String((config && config.sheetName) || '');
  if (!sheetName) return false;
  const phases = (lessonJson && Array.isArray(lessonJson.phases)) ? lessonJson.phases : [];
  return phases.some(p => p && String(p.sheetName || '') === sheetName);
}

/**
 * @param {string} targetUserId
 * @param {Object} [opts]
 * @param {boolean} [opts.fresh] - true なら lesson 行の stale 応答 (stampede 中の直前値) を受けない
 * @returns {Object|null|undefined} フェーズ / null = 授業中でない / undefined = 読み込み失敗 /
 *   { endedLessonOnBoard: true } = 終えた授業のシートにつながったまま (__getViewerLessonPhase_ だけが受ける)
 */
function __computeViewerLessonPhase_(targetUserId, opts) {
  try {
    const config = __viewerBoardConfig_(targetUserId);
    const lessonId = config && config.activeLessonId;
    if (!lessonId) return null;

    const found = __findLessonByIdCached_(lessonId, { noStale: Boolean(opts && opts.fresh) });
    // 表は読めたが行が無い = 削除済の授業を config が指している。「授業なし」(null, 10 秒 cache)。
    if (found && found.notFound) return null;
    // config が授業を指しているのに行が引けない = lessons シートの読み込み失敗 (429 等)。
    if (!found || !found.lesson) return undefined;
    const lessonJson = found.lesson.lessonJson || {};
    if (found.lesson.state !== 'active') {
      // 終えた授業 (native) のシートをボードが指したまま = 公開のまま前の学級の回答が残っている。
      //   児童には自分の行だけを返すための印を返す (__getViewerLessonPhase_ が null に直す)。
      if (found.lesson.state === 'completed' && __isNativePhase_({}, lessonJson)
          && __boardShowsLessonSheet_(config, lessonJson)) {
        return { endedLessonOnBoard: true };
      }
      return null;
    }

    if (!__isNativePhase_({}, lessonJson)) return null;  // Form 経由の授業では使わない

    const phases = Array.isArray(lessonJson.phases) ? lessonJson.phases : [];
    const idx = __activePhaseIndex_(lessonJson);
    const phase = phases[idx];
    if (!phase) return null;

    return {
      lessonId,
      phaseIndex: idx,
      phaseName: phase.name || '',
      screenRole: __phaseScreenRole_(phase),
      question: phase.question || '',
      phaseCount: phases.length,
      // 座標系: 'matrix' (4 象限) か 'numberline' (数直線)。児童画面の入力 UI を決める。
      formTemplate: phase.formTemplate || 'matrix',
      // 児童が自分のクラスを選ぶための選択肢。1 つなら画面は聞かずに自動で入れる。
      //   Why: 児童の画面はボードのクラスフィルタが入力画面の下に隠れていて選べず、
      //   全員がクラス空欄で記録されていた (教師のクラス絞り込みが効かない)。
      // 対象クラス。児童のボードで見せる範囲 (__limitRowsToLessonClasses_) もこれで決まる。
      classes: __lessonTargetClasses_(lessonJson),
      // 「出会う」の間だけ、まだ「考える」を送っていない児童が送れる先 (無ければ null)。
      lateInput: __lessonLateInputOf_(phase, lessonJson),
      // 一度出会うへ進んだ考える: 送ってある児童は置き直せない (画面は置き直すを出さない)。
      replaceLocked: __lessonInputLockedAfterBrowse_(lessonJson, idx)
    };
  } catch (error) {
    logError_('__computeViewerLessonPhase_', error);
    return undefined;
  }
}

// 線形尺度の範囲。投稿の検証と、教師の回答一覧が返す軸の範囲の両方がここを見る。
const LESSON_SCALE_MIN = 1;
const LESSON_SCALE_MAX = 5;

// 線形尺度 (LESSON_SCALE_MIN〜MAX) の検証。範囲外・非数値は null。
function __validateLessonScale_(value) {
  const n = Number(value);
  if (!Number.isFinite(n)) return null;
  const rounded = Math.round(n);
  if (rounded < LESSON_SCALE_MIN || rounded > LESSON_SCALE_MAX) return null;
  return rounded;
}

// シートに書く児童の文。= + - @ で始まると Sheets が数式として扱うので、頭に ' を付けて文字として書く
//   (読むときは ' が付かない)。Why: 理由欄に =IMAGE("https://…"&TEXTJOIN(…B2:D200)) と書くと、先生が
//   シートを開いたときに学級全員のメール・名前を外へ送れた (2026-10-29 のレビュー)。
function __plainTextCell_(value) {
  const s = String(value == null ? '' : value);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// 児童が書くテキストの正規化。制御文字を落とし、長さで切る。
function __sanitizeLessonText_(value, maxLen) {
  if (value === null || value === undefined) return '';
  const limit = maxLen || LESSON_ANSWER_TEXT_MAX;
  return String(value)
    .replace(/[\u0000-\u001f\u007f]/g, ' ')
    .trim()
    .slice(0, limit);
}

// 同一フェーズ内の自分の行番号 (1-based) を返す。無ければ -1。
//   全行を 1 回で読む (行は 1 児童 1 行 = 数十行なので、寸法と email 列を別々に読むより安い)。
//   capture を渡すと、読んだ全行を capture.data に入れる (名前の照合が同じシートをもう 1 回読まないため)。
function __findOwnLessonRow_(sheet, actorEmail, capture) {
  try {
    const data = (sheet.getDataRange ? sheet.getDataRange().getValues() : []) || [];
    if (capture) capture.data = data;
    const target = String(actorEmail || '').trim().toLowerCase();
    // 同じ児童の行が複数あれば最後の行 (最新の送信) を採用する。読む側 (__readOwnLessonAnswer_) と
    //   揃える。復旧で行を移した直後など、重複行が残っていても置き直しが最新に当たるように。
    // 見出し行すら無い = 読めなかった。「自分の行は無い」と混同して
    //   appendRow すると、既に送っていた児童の行が 2 つになる (分布に点が 2 つ出る)。
    if (data.length === 0) return LESSON_ROW_READ_FAILED;
    let found = -1;
    for (let i = 1; i < data.length; i++) {
      const email = (data[i] || [])[LESSON_NATIVE_COL_EMAIL - 1];
      if (String(email || '').trim().toLowerCase() === target) found = i + 1;
    }
    return found;
  } catch (error) {
    logError_('__findOwnLessonRow_', error);
    return LESSON_ROW_READ_FAILED;
  }
}
const LESSON_ROW_READ_FAILED = -2;

/**
 * 児童の投稿を受け付ける (doPost: submitLessonAnswer)。
 *
 * 権能の最終防衛線: 画面側で入力 UI を隠していても、フェーズが input/reinput でなければ
 * サーバが拒否する。「議論中は投稿できない」は UI ではなくここで保証される。
 *
 * 1 フェーズ 1 児童 1 行。同じフェーズ内の置き直しは既存行を更新する
 * (「送ったけれど、やっぱり違う」を許す)。フェーズをまたぐ差分だけが航跡になる。
 *
 * @param {string} targetUserId
 * @param {Object} payload - { lessonId, phaseIndex, numericX, numericY, reason, addedInsight, class, name }
 */
/**
 * 投稿に記録するクラス。対象クラスが 1 つの授業では、端末の申告ではなくサーバがそれを入れる。
 *
 * Why: 見せる範囲 (対象クラスの行だけ) はこの class 列で決まる。端末の localStorage に前の授業の
 *   クラスが残っていたり、送信時に空だったりすると、その児童の回答が自分の学級の分布から消える。
 *   対象が複数のときだけ、児童が選んだ値 (画面で選ばせている) を使う。
 */
function __resolveSubmitClass_(clientClass, lessonJson) {
  const targets = __lessonTargetClasses_(lessonJson);
  if (targets.length === 1) return targets[0];
  return __sanitizeLessonText_(clientClass, 50);
}

/**
 * 名前を比べるための形にそろえる (シートに書く値ではない)。
 *
 * Why: 空白を足す・全角半角を変える・ひらがなをカタカナにする・記号を足す、だけで「別の名前」と
 *   扱うと、ほかの児童の名前をそのまま名乗れてしまう。漢字とかなの違いまでは名簿が無いと分からない。
 *   画面に出ない文字 (異体字セレクタ・ゼロ幅の文字・向きを変える制御文字など) も同じ:
 *   足しても見た目は変わらないので、必ず除いてから比べる。
 */
function __lessonNameKey_(name) {
  let s = String(name == null ? '' : name);
  try { s = s.normalize('NFKC'); } catch (_) { /* normalize が無い実行環境では、そろえずに比べる */ }
  // 画面に出ない文字を先に除く (先頭の ' の後ろや、記号だけの名前の中に挟まれても効くように)
  s = s.replace(LESSON_NAME_INVISIBLE_RE, '');
  // シートに ' 付きで書いた名前 (= + - @ で始まる) は、読むと ' が付かない。どちらで来ても同じにする。
  s = s.replace(/^'(?=[=+\-@])/, '').toLowerCase();
  // カタカナ → ひらがな
  s = s.replace(/[ァ-ヶ]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0x60));
  const stripped = s.replace(/[\s\p{P}\p{S}]/gu, '');
  // 記号だけの名前は、空白だけ除いた形で比べる (全部が同じ名前にならないように)
  return stripped || s.replace(/\s/g, '');
}

// 画面に出ない文字: 制御文字 (Cc)・書式文字 (Cf: ゼロ幅・向きの制御など)・
//   「無いものとして表示する」と決められた文字 (異体字セレクタ U+FE00–FE0F / U+E0100–E01EF、ハングルの埋め草など)。
const LESSON_NAME_INVISIBLE_RE = /[\p{Cc}\p{Cf}\p{Default_Ignorable_Code_Point}]/gu;

// 回答シートの生の全行 (見出しつき) から [メール, 名前] の組を取り出す。
function __lessonNamePairsFromSheetData_(data) {
  const out = [];
  for (let i = 1; i < (data || []).length; i++) {
    const r = data[i] || [];
    const email = String(r[LESSON_NATIVE_COL_EMAIL - 1] || '').trim().toLowerCase();
    const name = String(r[LESSON_NATIVE_COL_NAME - 1] == null ? '' : r[LESSON_NATIVE_COL_NAME - 1]).trim();
    if (email && name) out.push([email, name]);
  }
  return out;
}

// 別フェーズの名前の覚え。回答シートの行 cache (投稿のたびに版が変わる) とは別に持つ。
const LESSON_NAME_PAIRS_CACHE_TTL_S = 300;
// フェーズが進んだ直後は、短くしか覚えない (下の __lessonNamePairsTtl_ の Why)。
const LESSON_NAME_PAIRS_SETTLE_MS = 120 * 1000;
const LESSON_NAME_PAIRS_SETTLING_TTL_S = 15;

/**
 * 別フェーズの名前を、いま読んだら何秒覚えてよいか。
 *
 * Why: フェーズが進む前に始まった送信は、進んだ後に前のフェーズのシートへ書かれることがある
 *   (送信はフェーズを最初に 1 回確かめるだけ)。進んだ直後に読んだ名前を 300 秒覚えると、その後に
 *   書かれた名前が覚えから漏れ、その間ほかのメールが同じ名前を名乗れた。進んでから 120 秒
 *   (送信の lock の寿命 30 秒より十分長い) は 15 秒しか覚えず、遅れて書かれた名前をすぐ拾い直す。
 *   読みは 1 シートあたり 15 秒に 1 回までなので、読み取り上限には当たらない。
 *   遷移の時刻が読めないときは、進んだ直後とみなす (短く覚える側に倒す)。
 */
function __lessonNamePairsTtl_(trans, nowMs) {
  const last = trans.length ? trans[trans.length - 1] : null;
  const switchedAt = last && last.ts ? Date.parse(last.ts) : NaN;
  const sinceSwitch = nowMs - switchedAt;
  // 未来の時刻 (時計のずれ) も「直後」に入れる
  return (isFinite(sinceSwitch) && sinceSwitch >= LESSON_NAME_PAIRS_SETTLE_MS)
    ? LESSON_NAME_PAIRS_CACHE_TTL_S
    : LESSON_NAME_PAIRS_SETTLING_TTL_S;
}

/**
 * この授業の、いまのフェーズ以外の入力フェーズに書かれている [メール, 名前] の組を返す。
 *
 * Why 別の cache か: 回答シートの行 cache は投稿のたびに版が上がる。それに乗ると、置き直しの
 *   フェーズで児童が送るたびに前のフェーズのシートを読み直し、30 人ぶんの読みが足されて
 *   Sheets の読み取り上限 (2026-09-30 の 429) に当たる。前のフェーズのシートは、いまのフェーズの
 *   間は (進む前に始まっていた送信を除いて) 書かれないので、フェーズが進むまで覚えてよい
 *   (key に進んだ回数を入れる。覚える長さは __lessonNamePairsTtl_)。
 *   最初の入力フェーズでは、ほかに見るシートが無いので何も読まない。
 *
 * @returns {Array|null} [メール, 名前] の配列。どれかのシートが読めなければ null (覚えない)。
 */
function __loadOtherPhaseLessonNames_(lessonId, lessonJson, phaseIndex, boardUserId) {
  const phases = (lessonJson && lessonJson.phases) || [];
  const current = phases[phaseIndex] || {};
  const trans = (lessonJson && Array.isArray(lessonJson.profileTransitions)) ? lessonJson.profileTransitions : [];
  const targets = [];
  for (let i = 0; i < phases.length; i++) {
    const def = phases[i];
    if (i === phaseIndex || !def || !def.spreadsheetId || !def.sheetName) continue;
    if (LESSON_INPUT_ROLES.indexOf(__phaseScreenRole_(def)) < 0) continue;
    if (def.spreadsheetId === current.spreadsheetId && def.sheetName === current.sheetName) continue;
    // 後ろのフェーズは、一度開いたもの (先生が戻ってきた) だけ。開いていないシートは空なので読まない。
    if (i > phaseIndex && !trans.some((t) => t && Number(t.to) === i)) continue;
    targets.push(def);
  }
  if (targets.length === 0) return [];

  const cacheKey = 'lesson_names_' + String(lessonId) + '_p' + phaseIndex + '_t' + trans.length;
  let cache = null;
  try {
    cache = (typeof CacheService !== 'undefined') ? CacheService.getScriptCache() : null;
    const hit = cache ? cache.get(cacheKey) : null;
    if (hit) { const parsed = JSON.parse(hit); if (Array.isArray(parsed)) return parsed; }
  } catch (_) { /* cache が使えない・壊れた値は、下でシートから読み直して回復する */ }

  // 覚える長さは、読む前の時刻で決める (読んだ後に書かれた行は、この覚えに入らないため)
  const ttl = __lessonNamePairsTtl_(trans, Date.now());
  const pairs = [];
  for (let k = 0; k < targets.length; k++) {
    const rows = __readAllLessonRows_(targets[k], { boardUserId, nullOnFail: true });
    if (!Array.isArray(rows)) return null;
    rows.forEach((r) => { if (r && r.email && r.name) pairs.push([r.email, String(r.name).trim()]); });
  }
  if (cache && typeof saveToCacheWithSizeCheck_ === 'function') {
    saveToCacheWithSizeCheck_(cacheKey, pairs, ttl);
  }
  return pairs;
}

/**
 * 投稿に記録する名前を、サーバが決める。端末が送ってきた名前は「初めて名乗るときの希望」としてだけ使う。
 *
 * Why: 名前は児童が打った文字をそのまま書いていたので、ほかの児童の名前で投稿できた
 *   (名前を出す設定のボードや先生の一覧で、その子の考えとして見える)。名簿は無いので、
 *   この授業の回答シートにすでにある「メール → 名前」の対応を使う。
 *     1. 自分のメールにすでに名前がある → その名前 (端末の値は使わない。あとから変えられない)
 *     2. まだ無い → 端末の名前。ただし、ほかのメールの名前と同じなら断る
 *     3. 別フェーズのシートが読めず確かめられない → 名前は空で受け付ける (考えは失わせない。
 *        先生の一覧にはメールが出る。次に送ったときに名前が入る)
 *
 * @param {string} actorEmail - サーバが得たメール
 * @param {string} requestedName - 端末が送ってきた名前
 * @param {Array} currentPairs - いまのフェーズのシートの [メール, 名前]
 * @param {function(): (Array|null)} loadOtherPairs - 別フェーズの [メール, 名前] (読めなければ null)
 * @returns {{name: string, source: string}|{taken: boolean}}
 */
function __resolveLessonSubmitName_(actorEmail, requestedName, currentPairs, loadOtherPairs) {
  const me = String(actorEmail || '').trim().toLowerCase();
  // 同じ児童の行が複数あれば、後ろ (新しい方) の名前
  const ownIn = (pairs) => {
    let name = '';
    for (let i = 0; i < pairs.length; i++) if (pairs[i][0] === me && pairs[i][1]) name = pairs[i][1];
    return name;
  };
  const boundHere = ownIn(currentPairs);
  if (boundHere) return { name: boundHere, source: 'bound' };

  const otherPairs = loadOtherPairs();
  if (Array.isArray(otherPairs)) {
    const boundBefore = ownIn(otherPairs);
    if (boundBefore) return { name: boundBefore, source: 'bound' };
  }
  const requested = __sanitizeLessonText_(requestedName, 50);
  if (!requested) return { name: '', source: 'empty' };
  if (!Array.isArray(otherPairs)) return { name: '', source: 'unverified' };

  const key = __lessonNameKey_(requested);
  const taken = currentPairs.concat(otherPairs)
    .some((pair) => pair[0] !== me && __lessonNameKey_(pair[1]) === key);
  if (taken) return { taken: true };
  return { name: requested, source: 'claimed' };
}

function submitLessonAnswer(targetUserId, payload) {
  const startedAt = Date.now();
  // 断った送信は必ず 1 行残す (2026-09-29 の「送ったのに届かない」で、断った理由がどこにも無く
  //   原因を 3 時間追った)。文言は変えない (画面側はこの文言を出す)。機械コードは error に入れる。
  const p = payload || {};
  const ctx = { lesson: p.lessonId, clientPhase: p.phaseIndex, serverPhase: null, role: null, actor: null, cls: p.class };
  const refuse = (code, message) => __refuseLessonSubmit_(code, message, ctx, startedAt);
  try {
    const actorEmail = getCurrentEmail();
    ctx.actor = actorEmail;
    if (!actorEmail) return refuse('NO_EMAIL', 'ユーザー認証が必要です');

    const phase = __getViewerLessonPhase_(targetUserId, { fresh: true });
    if (!phase) return refuse('NO_ACTIVE_LESSON', 'この授業はいま投稿を受け付けていません');
    ctx.serverPhase = phase.phaseIndex;
    ctx.role = phase.screenRole;

    // client の lessonId / phaseIndex は「ズレの検出」にのみ使う。真実はサーバの active phase。
    //   フェーズ切替の直後に届いた投稿を、前のフェーズの行として書かないための照合。
    if (p.lessonId && String(p.lessonId) !== String(phase.lessonId)) {
      return refuse('LESSON_MISMATCH', 'PHASE_CHANGED: 授業が切り替わりました。画面を読み込み直してください');
    }
    // 「出会う」の間だけ、まだ送っていない児童は「考える」に送れる (__lessonLateInputOf_)。
    //   書き込む先は、端末が指したフェーズがサーバの決めた送り先と一致したときだけ変える。
    const lateIdx = (phase.screenRole === LESSON_SCREEN_ROLES.BROWSE && phase.lateInput)
      ? phase.lateInput.phaseIndex : null;
    const isLate = lateIdx !== null && p.phaseIndex !== undefined && p.phaseIndex !== null
      && Number(p.phaseIndex) === lateIdx;
    const writeIdx = isLate ? lateIdx : phase.phaseIndex;
    if (!isLate && p.phaseIndex !== undefined && p.phaseIndex !== null && Number(p.phaseIndex) !== phase.phaseIndex) {
      // 読み込み直しても前のフェーズには送れないので、読み込み直しは促さない
      //   (児童の画面はこの code で「書いたことは端末に残っている」と伝える)。
      return refuse('PHASE_MISMATCH', 'PHASE_CHANGED: 送る前にフェーズが進んだので、送れませんでした');
    }
    if (!isLate && LESSON_INPUT_ROLES.indexOf(phase.screenRole) < 0) {
      return refuse('NOT_INPUT_PHASE', 'いまは考えを送る時間ではありません');
    }

    // 直前の fresh 判定が埋めた cache を読む (以前はここで lessons シートをもう 1 回読んでいた)。
    const found = __findLessonByIdCached_(phase.lessonId, { noStale: true });
    if (!found || !found.lesson) return refuse('LESSON_NOT_FOUND', '授業が見つかりません');
    const lessonJson = found.lesson.lessonJson || {};
    const phaseDef = (lessonJson.phases || [])[writeIdx];
    if (!phaseDef || !phaseDef.spreadsheetId || !phaseDef.sheetName) {
      return refuse('SHEET_NOT_CONFIGURED', '回答シートが未設定です');
    }

    const isMatrix = phaseDef.formTemplate === 'matrix';
    const x = __validateLessonScale_(p.numericX);
    if (x === null) return refuse('INVALID_X', '横軸の値が不正です');
    const y = isMatrix ? __validateLessonScale_(p.numericY) : null;
    if (isMatrix && y === null) return refuse('INVALID_Y', '縦軸の値が不正です');

    const reason = __sanitizeLessonText_(p.reason);
    if (!reason) return refuse('EMPTY_REASON', '理由を書いてください');
    const addedInsight = __sanitizeLessonText_(p.addedInsight);

    // openSpreadsheet は { spreadsheet, getSheet(name) } を返す (開かせてよいかを判定済み)。
    const access = openSpreadsheet(phaseDef.spreadsheetId, { context: 'lesson_submit' });
    if (!access) return refuse('SHEET_OPEN_FAILED', '回答シートを開けませんでした');
    const sheet = access.getSheet(phaseDef.sheetName);
    if (!sheet) return refuse('SHEET_NOT_FOUND', '回答シートが見つかりません');

    const row = [
      new Date().toISOString(),
      actorEmail,
      __plainTextCell_(__resolveSubmitClass_(p.class, lessonJson)),
      '',   // 名前。下の lock の中で、サーバが決めた値を入れる (端末の値をそのまま書かない)
      x,
      (y === null) ? '' : y,
      __plainTextCell_(reason),
      __plainTextCell_(addedInsight)
    ];

    // 「自分の行を探す → 足すか書き換える」を、この授業・フェーズ・児童ごとの lock で包む。
    //   Why: 二重にタップすると、2 つの実行がどちらも「行が無い」と見て appendRow し、同じ児童の行が 2 つできた。
    //   回答の削除 (行が繰り上がる) の最中は書かない (blockedBy): 探した行番号が別の児童の行を指しうる。
    const submitLockKey = 'lesson_submit:' + String(phase.lessonId) + ':' + String(writeIdx) + ':' + String(actorEmail).trim().toLowerCase();
    const submitLock = (typeof acquireCacheLock_ === 'function')
      ? acquireCacheLock_(submitLockKey, {
        ttlSec: 30, waitMs: 8000,
        blockedBy: typeof answerSheetStructLockKey_ === 'function'
          ? [answerSheetStructLockKey_(phaseDef.spreadsheetId, phaseDef.sheetName)] : []
      })
      : 'nolock';   // helpers.js を読まない単体テストの経路
    if (!submitLock) {
      return refuse('SUBMIT_BUSY', 'いま混み合っています。少し待ってからもう一度送ってください');
    }
    // 名前ごとの lock。Why: 2 人が同じ名前を同時に初めて名乗ると、どちらも「まだ誰も使っていない」と
    //   見て両方に書かれる。同じ名前の照合 → 書き込みを 1 人ずつにする。名前を送ってこない投稿では取らない。
    const requestedNameKey = __lessonNameKey_(__sanitizeLessonText_(p.name, 50));
    const nameLockKey = requestedNameKey
      ? 'lesson_name:' + String(phase.lessonId) + ':' + requestedNameKey.slice(0, 80)
      : '';
    let nameLock = null;
    let existingRow;
    let writtenRow;
    try {
      if (nameLockKey && typeof acquireCacheLock_ === 'function') {
        nameLock = acquireCacheLock_(nameLockKey, { ttlSec: 30, waitMs: 4000 });
        if (!nameLock) {
          return refuse('SUBMIT_BUSY', 'いま混み合っています。少し待ってからもう一度送ってください');
        }
      }
      const sheetRead = {};
      existingRow = __findOwnLessonRow_(sheet, actorEmail, sheetRead);
      if (existingRow === LESSON_ROW_READ_FAILED) {
        return refuse('SHEET_READ_FAILED', 'いま混み合っています。少し待ってからもう一度送ってください');
      }
      // 出会うで送れるのは、まだ送っていない児童の 1 回だけ。送った子が分布を見たあとで置き直さない。
      if (isLate && existingRow > 0) {
        return refuse('ALREADY_SENT', 'もう送ってあります');
      }
      if (!isLate && existingRow > 0 && __lessonInputLockedAfterBrowse_(lessonJson, writeIdx)) {
        return refuse('REPLACE_LOCKED', 'みんなの考えを見る時間のあとなので、置き直しはできません');
      }
      const resolvedName = __resolveLessonSubmitName_(
        actorEmail, p.name, __lessonNamePairsFromSheetData_(sheetRead.data),
        () => __loadOtherPhaseLessonNames_(phase.lessonId, lessonJson, writeIdx, targetUserId)
      );
      if (resolvedName.taken) {
        return refuse('NAME_TAKEN', 'その名前は、ほかの人がもう使っています。名字もつけて入れ直してください（こまったら先生に知らせてください）');
      }
      if (resolvedName.source === 'unverified') {
        // 黙って落とさない: 名前が空の行ができる (先生の一覧にはメールが出る)。原因が追えるように残す。
        console.warn('[lesson/submit] name unverified (前のフェーズのシートが読めず、名前を空で受け付けた)',
          __lessonSubmitLogFields_(ctx));
      }
      row[LESSON_NATIVE_COL_NAME - 1] = __plainTextCell_(__sanitizeLessonText_(resolvedName.name, 50));
      writtenRow = existingRow;
      if (existingRow > 0) {
        sheet.getRange(existingRow, 1, 1, row.length).setValues([row]);
      } else {
        sheet.appendRow(row);
      }
      // lock を放す前に、書いた行をシートに確定させる。Why: Apps Script は書き込みを実行の終わりまで
      //   ためることがあり、確定前に lock を放すと、待っていた同じ児童の送り直し (端末の自動の再送など) が
      //   「まだ行が無い」と読んで 2 行目を足しうる。同じ名前の照合・回答の削除 (行が繰り上がる) も、
      //   確定した行を見る。以前は行番号の読み (getLastRow) と名前を初めて入れたときだけに頼っていた。
      if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp && typeof SpreadsheetApp.flush === 'function') {
        SpreadsheetApp.flush();
      }
      if (existingRow <= 0) writtenRow = __lessonAppendedRow_(sheet);
    } finally {
      if (typeof releaseCacheLock_ === 'function') {
        if (nameLock) releaseCacheLock_(nameLockKey, nameLock);
        releaseCacheLock_(submitLockKey, submitLock);
      }
    }
    // 受理した送信も 1 行残す (どのシートの何行目に書いたか)。行がずれて見えなくなる事故を、
    //   次は「送信完了なのに一覧に無い」の時点でログから突き止められるようにする。
    console.log('[lesson/submit] ok', __lessonSubmitLogFields_(Object.assign({}, ctx, {
      sheet: phaseDef.sheetName, row: writtenRow > 0 ? writtenRow : '?', mode: existingRow > 0 ? 'update' : 'append',
      ms: Date.now() - startedAt
    })));

    // 足した行がボードの読み取りに入るよう、行数の覚え (30 秒) も捨てる。Why: 版を上げても行数を
    //   古いまま覚えていると、新しい行の手前で読むのをやめ、送った回答が最大 30 秒ボードに出なかった。
    if (existingRow <= 0 && typeof invalidateSheetRowCountCache_ === 'function') {   // 行を足した (更新ではない)
      invalidateSheetRowCountCache_(phaseDef.spreadsheetId, phaseDef.sheetName);
    }
    // browse フェーズを見ている他の児童の画面に反映されるよう board cache を落とす。
    if (typeof bumpBoardDataVersion_ === 'function') {
      try {
        // 回答シートの行 cache も version を key に持つので、これ 1 つで一緒に新しくなる。
        bumpBoardDataVersion_(targetUserId);
      } catch (cacheErr) {
        // 黙って落とさない: cache version を上げ損ねると、他の児童のボードに
        //   古い分布が最大 12 秒残る。症状 (反映されない) だけが出て原因が
        //   追えなくなるので、必ず痕跡を残す。処理自体は続行してよい。
        console.warn('bumpBoardDataVersion_ failed (board may be stale up to 12s):',
          cacheErr && cacheErr.message);
      }
    }

    return createSuccessResponse('考えを送りました', {
      phaseIndex: writeIdx,
      updated: existingRow > 0
    });
  } catch (error) {
    logError_('submitLessonAnswer', error);
    return createExceptionResponse(error);
  }
}

// 送信を断ったときの記録 + 応答。文言はそのまま、機械コードは error に載せる。
function __refuseLessonSubmit_(code, message, ctx, startedAt) {
  console.warn('[lesson/submit] refused', __lessonSubmitLogFields_(Object.assign({}, ctx, {
    code, ms: Date.now() - (startedAt || Date.now())
  })));
  return createErrorResponse(message, null, { error: code });
}

// ログ 1 行分の `key=value` 列。児童のメールは先頭 3 文字だけ (誰か分かれば足りる)。
function __lessonSubmitLogFields_(f) {
  const actor = f.actor ? String(f.actor).replace(/^(.{0,3}).*@.*$/, '$1…@') : '-';
  const parts = [
    'lesson=' + (f.lesson || '-'),
    'clientPhase=' + (f.clientPhase === undefined || f.clientPhase === null ? '-' : f.clientPhase),
    'serverPhase=' + (f.serverPhase === null || f.serverPhase === undefined ? '-' : f.serverPhase),
    'role=' + (f.role || '-'),
    'actor=' + actor,
    'class=' + (f.cls || '-')
  ];
  if (f.code) parts.unshift('code=' + f.code);
  if (f.sheet) parts.push('sheet=' + f.sheet, 'row=' + f.row, 'mode=' + f.mode);
  if (f.ms !== undefined) parts.push('ms=' + f.ms);
  return parts.join(' ');
}

// appendRow の戻り (Sheet) から書いた行番号を取る (ログ用)。取れなければ -1。
function __lessonAppendedRow_(res) {
  try {
    if (res && typeof res.getLastRow === 'function') return res.getLastRow();
  } catch (_) { /* 行番号はログ用。取れなくても送信は成功している */ }
  return -1;
}

// 1 フェーズ分の自分の回答を読む。無ければ null。
function __readOwnLessonAnswer_(phaseDef, actorEmail, boardUserId) {
  try {
    // 全行 (10 秒 cache) から本人の行を抜く。以前は寸法 + email 列 + 該当行の 3 read を
    //   児童ごと・入力フェーズごとに払っていた。
    const rows = __readAllLessonRows_(phaseDef, { boardUserId });
    const me = String(actorEmail || '').trim().toLowerCase();
    // 同じ児童の行が複数あれば最後 (最新の送信) を採用する (__findOwnLessonRow_ と同じ規則)。
    let mine = null;
    for (let i = 0; i < rows.length; i++) if (rows[i].email === me) mine = rows[i];
    if (!mine) return null;
    return {
      numericX: mine.numericX,
      numericY: mine.numericY,
      reason: mine.reason || '',
      addedInsight: mine.addedInsight || ''
    };
  } catch (error) {
    logError_('__readOwnLessonAnswer_', error);
    return null;
  }
}

/**
 * 教師の見取りグリッド: 児童ごとの ● 最初 → ★ いま を一覧で返す。
 *
 * 授業「後」に読むための API。授業中の教師はフェーズ送りと投影に集中する想定で、
 * この画面は児童の顔を見ている時間には出さない。
 *
 * 並び順は移動距離の昇順 = 位置が動かなかった児童が先頭に来る。
 * Why: 「位置は変わらないが理由が深まった」学びは、移動量で並べると最後尾に沈む。
 *   教師が最初に読むべきものを最初に置く。深さの判定そのものはしない (教師がする)。
 *
 * @param {string} userId - 授業の所有者
 * @param {string} lessonId
 * @returns {Object} { students: [{ name, email, class, first, last, distance, moved }] }
 */
function getLessonReviewGrid(userId, lessonId) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;
    // ownerReview: 授業が終わっても回答シートを読めるようにする (__openEndedLessonSheet_)。
    const change = __buildLessonChangeStudents_((auth.found.lesson.lessonJson) || {}, userId, { ownerReview: true });
    return createSuccessResponse(change.phaseCount ? '見取りグリッド' : '入力フェーズなし', change);
  } catch (error) {
    logError_('getLessonReviewGrid', error);
    return createExceptionResponse(error);
  }
}

/**
 * 児童ごとの ● 最初 → ★ いま を組み立てる (CLI の lesson.reviewGrid と授業中の回答一覧で共用)。
 * 各回答には sheetName を付ける (一覧が「いまボードに出ている方」にだけ ☆ を出すため)。
 *
 * @param {Object} lessonJson
 * @param {string} boardUserId - 授業の所有者 (回答シートの行 cache の version を引く)
 * @param {Object} [opts] - { ownerReview: 授業後の振り返り (getLessonReviewGrid だけが渡す) }
 * @returns {{students: Array, phaseCount: number}}
 */
function __buildLessonChangeStudents_(lessonJson, boardUserId, opts) {
  const phases = Array.isArray(lessonJson && lessonJson.phases) ? lessonJson.phases : [];

  // 入力フェーズだけを時系列で読む (browse/discuss には投稿が存在しない)。
  const inputPhases = [];
  for (let i = 0; i < phases.length; i++) {
    if (LESSON_INPUT_ROLES.indexOf(__phaseScreenRole_(phases[i])) >= 0) {
      inputPhases.push({ index: i, def: phases[i] });
    }
  }
  if (inputPhases.length === 0) return { students: [], phaseCount: 0 };

  // email をキーに、フェーズごとの回答を集める。
  const byEmail = new Map();
  for (let p = 0; p < inputPhases.length; p++) {
    const def = inputPhases[p].def;
    const rows = __readAllLessonRows_(def, { boardUserId, ownerReview: Boolean(opts && opts.ownerReview) });
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!row.email) continue;
      const entry = byEmail.get(row.email) || { email: row.email, name: '', class: '', answers: [] };
      // 名前は後のフェーズで入力されることもあるので、空でなければ最新で更新する。
      if (row.name) entry.name = row.name;
      if (row.class) entry.class = row.class;
      entry.answers.push(Object.assign({ phaseIndex: inputPhases[p].index, sheetName: def.sheetName || '' }, row));
      byEmail.set(row.email, entry);
    }
  }

  const students = [];
  byEmail.forEach((entry) => {
    const answers = entry.answers.sort((a, b) => a.phaseIndex - b.phaseIndex);
    const first = answers[0] || null;
    const last = answers.length > 1 ? answers[answers.length - 1] : null;
    let distance = 0;
    if (first && last) {
      const dx = (Number(last.numericX) || 0) - (Number(first.numericX) || 0);
      const dy = (Number(last.numericY) || 0) - (Number(first.numericY) || 0);
      distance = Math.sqrt(dx * dx + dy * dy);
    }
    students.push({
      name: entry.name,
      email: entry.email,
      class: entry.class,
      first,
      last,
      distance,
      // 位置が動いたかどうかは事実として返すだけ。評価はしない。
      moved: distance > 0,
      answeredPhases: answers.length
    });
  });

  students.sort((a, b) => {
    // 未提出 (last なし) は最後に。それ以外は移動距離の小さい順。
    if (!a.last && b.last) return 1;
    if (a.last && !b.last) return -1;
    return a.distance - b.distance;
  });

  return { students, phaseCount: inputPhases.length };
}

/**
 * 授業中の回答一覧 (教師の手元用)。いまボードに出ている回答を 1 人 1 行で返す。
 *
 * 用途: 教師が管理パネルでフェーズを送りながら、誰がどこに・なぜ立っているかを
 *   リアルタイムに把握し、意図的指名とハイライトに使う。名前は教師にだけ見せる
 *   (児童のボードは showNames:false のまま)。
 *
 * どのシートを読むかはボードの config と同じ関数 (__buildPhaseConfigPatch_) で決める。
 * Why: 一覧とボードが別のシートを見ると、一覧で押したハイライトが別の児童の行に付く。
 *   「出会う」「議論する」は直前の入力フェーズのシート、入力フェーズは自分のシート。
 *
 * polling 前提なので、lesson 行・回答とも cache 越しに読む (429 storm の再発を避ける)。
 *   回答の行 cache はボードの data version を key に持つので、投稿・ハイライト・削除の
 *   どれでも次の polling で新しくなる。sinceSig が一致すれば rows を省いて返す。
 *
 * @param {string} userId - 授業の所有者
 * @param {string} lessonId
 * @param {Object} [options] - { sinceSig: 前回の sig, includeChange: ● → ★ も返す }
 * @returns {Object} { supported, sig, unchanged?, phase, axis, rows, pending, change }
 */
/**
 * 授業の「いまの対象クラス」(lessonJson.classes) を正規化して返す。空なら [] (= 絞らない)。
 *
 * 対象クラスは見せる範囲の唯一の定義: 児童のボード (__limitRowsToLessonClasses_) も、
 * 教師の回答一覧 (getLessonLiveAnswers) も、ここから決める。
 * Why 1 か所か: 2026-10-22、児童のボードは対象クラスに絞れていたのに、管理パネルの回答一覧と
 *   「未提出」は全学級を出していた。見せる範囲を場所ごとに決めると、こうしたずれが場所の数だけ出る。
 */
function __lessonTargetClasses_(lessonJson) {
  const list = (lessonJson && Array.isArray(lessonJson.classes)) ? lessonJson.classes : [];
  const out = [];
  list.forEach((c) => {
    const v = String(c == null ? '' : c).trim();
    if (v && out.indexOf(v) < 0) out.push(v);
  });
  return out;
}

// 対象クラスに入る行だけ (classes が空なら全行)。行の class は児童が送ったときの値。
function __rowsInClasses_(rows, classes) {
  const list = Array.isArray(rows) ? rows : [];
  if (!Array.isArray(classes) || classes.length === 0) return list;
  return list.filter(r => r && classes.indexOf(String(r.class || '').trim()) >= 0);
}

function getLessonLiveAnswers(userId, lessonId, options) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId, { allowCollaborator: true, cachedLesson: true });
    if (auth.error) return auth.error;
    const lesson = auth.found.lesson;
    const lessonJson = lesson.lessonJson || {};
    if (!__isNativePhase_({}, lessonJson)) {
      // Form 経由の授業は列の意味が授業ごとに違うので、この一覧は出さない。
      return createSuccessResponse('授業モードではありません', { supported: false });
    }
    // ボードにつながっていない授業のシートは読まない (読めない)。
    //   Why: その授業の回答シートはどのボードの config にも入っていないので、SA の検証で
    //   「Target user not found」になる。管理パネルは授業を開いた時点の判定で回答一覧を
    //   10 秒ごとに読み続けるため、開いたあとに授業がボードから外れる (切り替え / 終了) と、
    //   失敗と警告を積み続けていた (2026-10-28 の理科、約 13 秒おきに 2 時間半)。
    //   サーバが「つながっていない」と返せば、画面は読み込みをやめて案内を出す。
    //   config を読めない (null) ときは従来どおり読みにいく (止める根拠が無い)。
    const boardLessonId = __boardLessonId_(userId);
    if (boardLessonId !== null && boardLessonId !== lessonId) {
      return createSuccessResponse('この授業はボードにつながっていません', {
        supported: true, onBoard: false, boardLessonId: boardLessonId || null
      });
    }
    const phases = Array.isArray(lessonJson.phases) ? lessonJson.phases : [];
    const phaseIndex = __activePhaseIndex_(lessonJson);
    const phase = phases[phaseIndex];
    if (!phase) return createErrorResponse('現在のフェーズが見つかりません');

    const patch = __buildPhaseConfigPatch_(phase, lessonJson, lessonId);
    const source = { spreadsheetId: patch.spreadsheetId, sheetName: patch.sheetName };
    const allRows = __readAllLessonRows_(source, { boardUserId: userId });
    // 既定は対象クラスだけ。教師が「すべてのクラス」を選んだときだけ全学級 (options.allClasses)。
    //   回答シートは学級をまたいで共有なので、絞らないと前の学級の回答と「未提出」が混ざる。
    const targetClasses = __lessonTargetClasses_(lessonJson);
    const allClasses = Boolean(options && options.allClasses);
    const scopeClasses = allClasses ? [] : targetClasses;
    const rows = __rowsInClasses_(allRows, scopeClasses);
    // 選択肢用: データに出てくる学級 + 対象クラス (まだ誰も答えていない対象クラスも選べるように)。
    const classesInData = targetClasses.slice();
    allRows.forEach((r) => {
      const c = String(r.class || '').trim();
      if (c && classesInData.indexOf(c) < 0) classesInData.push(c);
    });

    // 前のフェーズのシートは、未提出とおすすめ (● からの動き) の両方が使う。同じシートを
    //   1 回の呼び出しで 2 度読まないよう、ここで覚える (読みは行 cache 越し)。
    const phaseRowsMemo = new Map();
    const readPhaseRows = (p) => {
      const key = String(p.spreadsheetId || '') + ':' + String(p.sheetName || '');
      if (!phaseRowsMemo.has(key)) phaseRowsMemo.set(key, __readAllLessonRows_(p, { boardUserId: userId }));
      return phaseRowsMemo.get(key);
    };

    // 未提出: 2 回目以降の入力フェーズだけ分かる (名簿は持たないので、前の入力フェーズに
    //   答えた児童を母集団にする)。最初の入力フェーズでは null = 「分からない」。
    const screenRole = __phaseScreenRole_(phase);
    let pending = null;
    if (LESSON_INPUT_ROLES.indexOf(screenRole) >= 0) {
      let prevInput = null;
      for (let i = phaseIndex - 1; i >= 0; i--) {
        if (LESSON_INPUT_ROLES.indexOf(__phaseScreenRole_(phases[i])) >= 0 && phases[i].sheetName) {
          prevInput = phases[i];
          break;
        }
      }
      if (prevInput) {
        const answered = new Set(rows.map(r => r.email));
        pending = __rowsInClasses_(readPhaseRows(prevInput), scopeClasses)
          .filter(r => !answered.has(r.email))
          .map(r => ({ name: r.name, email: r.email, class: r.class }));
      }
    }

    // 変化の検出用 sig。行の追加・置き直し・ハイライトのどれでも変わるよう、中身ごと hash する
    //   (timestamp だけだと同じ時刻の置き直しを見落とす。30 行 × 500 字でも hash は一瞬)。
    const rowsSig = (source.sheetName + '|' + phaseIndex + '|' + scopeClasses.join(',') + '|' + rows
      .map(r => [r.rowIndex, r.timestamp, r.name, r.class, r.numericX, r.numericY,
        r.reason, r.addedInsight, r.highlight ? 1 : 0, r.hidden ? 1 : 0].join('\u0001')).join('\u0002')
      + '|' + (pending ? pending.map(p => p.email).join(',') : '-'));
    const phaseInfo = {
      index: phaseIndex,
      count: phases.length,
      name: phase.name || '',
      screenRole,
      question: phase.question || '',
      // 一覧が「どのフェーズの回答か」を示すため (出会う = 考えるの回答)
      sourceSheetName: source.sheetName || ''
    };
    // ● → ★ を開いているときだけ、入力フェーズ全部を読んで児童ごとの変化を足す
    //   (どの読みも行 cache 越し。「もう一度考える」は pending で既に前のシートを読んでいる)。
    const changeAll = (options && options.includeChange) ? __buildLessonChangeStudents_(lessonJson, userId) : null;
    const change = changeAll
      ? Object.assign({}, changeAll, { students: __rowsInClasses_(changeAll.students, scopeClasses) })
      : null;
    // おすすめ: 先生が読む候補を言葉と位置から選ぶ (授業中の操作を ☆ だけにするため)。
    //   「もう一度考える」のシートを見ているときは、前の入力フェーズの位置も渡す (● からの動き)。
    const boardMode = (patch.displaySettings && patch.displaySettings.boardMode) || 'matrix';
    const focusWords = __normalizeFocusWords_(lessonJson.focusWords);
    const prevPhase = __prevInputPhaseForSource_(phases, phaseIndex, source.sheetName);
    const recommend = __recommendLessonAnswers_(rows, {
      focusWords,
      boardMode,
      prevByEmail: prevPhase ? __positionsByEmail_(readPhaseRows(prevPhase)) : null
    });
    const sig = __liveAnswersSig_(rowsSig + (change ? '|' + JSON.stringify(change.students) : '|-')
      + '|' + JSON.stringify(recommend) + '|' + focusWords.join('\u0001'));
    if (options && options.sinceSig && options.sinceSig === sig) {
      return createSuccessResponse('変更なし', { supported: true, unchanged: true, sig, phase: phaseInfo });
    }

    const axis = {
      boardMode,
      x: patch.xAxisLabels || { min: '', max: '' },
      y: boardMode === 'matrix' ? (patch.yAxisLabels || { min: '', max: '' }) : null,
      min: LESSON_SCALE_MIN,
      max: LESSON_SCALE_MAX
    };
    return createSuccessResponse('回答一覧', {
      supported: true,
      sig,
      phase: phaseInfo,
      classes: targetClasses,
      // 管理パネルのクラス選択用。対象クラス以外も含む (教師が他の学級を見ると決めたとき用)。
      classesInData,
      allClasses,
      axis,
      rows,
      pending,
      change,
      focusWords,
      recommend
    });
  } catch (error) {
    logError_('getLessonLiveAnswers', error);
    return createExceptionResponse(error);
  }
}

// ---------- おすすめ (先生が読む候補) ----------

const LESSON_FOCUS_WORDS_MAX = 15;
const LESSON_FOCUS_WORD_LEN = 20;
// 側ごとに返す候補の数。画面は各側の先頭 3 件を出す。多めに返すのは、画面でクラスを
//   絞り込んだときにも 3 件そろうようにするため。
const LESSON_RECOMMEND_PER_SIDE = 6;

// 注目する言葉を配列にそろえる (文字列ならカンマ・読点・改行で分ける)。重複と空を落とす。
function __normalizeFocusWords_(value) {
  const list = Array.isArray(value) ? value : String(value == null ? '' : value).split(/[,、\n]/);
  const out = [];
  list.forEach((w) => {
    const v = String(w == null ? '' : w).trim().slice(0, LESSON_FOCUS_WORD_LEN);
    if (v && out.indexOf(v) < 0 && out.length < LESSON_FOCUS_WORDS_MAX) out.push(v);
  });
  return out;
}

// 言葉の照合用: 全角半角・大文字小文字・空白の違いを無視する (ひらがなと漢字の違いは吸収しない)。
function __foldForMatch_(text) {
  return String(text == null ? '' : text).normalize('NFKC').toLowerCase().replace(/\s+/g, '');
}

/**
 * いま見ているシートが 2 回目以降の入力フェーズなら、その前の入力フェーズ (の定義) を返す。
 * 最初の入力フェーズ (前が無い) では null。シートは読まない (読むのは呼び出し側)。
 */
function __prevInputPhaseForSource_(phases, phaseIndex, sourceSheetName) {
  const list = Array.isArray(phases) ? phases : [];
  let srcIdx = -1;
  for (let i = 0; i < list.length; i++) {
    if (list[i] && list[i].sheetName && list[i].sheetName === sourceSheetName) { srcIdx = i; break; }
  }
  if (srcIdx < 0) srcIdx = phaseIndex;
  for (let i = srcIdx - 1; i >= 0; i--) {
    const p = list[i];
    if (p && p.sheetName && p.sheetName !== sourceSheetName
      && LESSON_INPUT_ROLES.indexOf(__phaseScreenRole_(p)) >= 0) return p;
  }
  return null;
}

// 回答の行から、email ごとの位置だけを取り出す (おすすめの「● からの動き」用)。
function __positionsByEmail_(rows) {
  const map = {};
  (Array.isArray(rows) ? rows : []).forEach((r) => {
    if (r && r.email) map[r.email] = { numericX: r.numericX, numericY: r.numericY };
  });
  return map;
}

/**
 * 先生が読む候補を選ぶ (純粋な計算。シートも cache も触らない)。
 *
 * 横軸の側 (low = 左寄り / mid = まん中 / high = 右寄り) ごとに、読む順に並べて返す。
 *   Why 側ごとか: 先生が授業中に決めたいのは「だれとだれを対比させるか」。総合順に並べると
 *   同じ側の回答が続き、指名の対比に使えない (2026-11-18、指導案に沿って流れを追って決めた)。
 * 側の中では、当てはまる基準が多い回答を先にする:
 *   - word  : 注目する言葉を理由か書き足しに含む (一番重い)
 *   - added : 書き足しがある
 *   - edge  : 横軸か縦軸の端にいる
 * どれにも当たらない回答は、理由の長い順に後ろへ続ける (detail)。
 *   Why: 対比には各側から 1 人要る。基準に当たる回答が無い側を空にしない。
 * 位置の動きは順位に使わない。事実として札に添えるだけ (moved / same)。
 *   Why: 「位置でなく理由で見取る」が授業の方針。動いた児童を上に出すと、動くことが
 *   良い例に見える。
 * ☆ を付けた回答も候補に入れる (2026-11-18 に持ち主が決めた: ☆ の有無で評価を変えない。
 *   外すと、良い回答ほど先に ☆ が付いておすすめから消え、残りだけの順位になる)。
 * 見せないにした回答は候補にしない。
 *
 * @param {Array<Object>} rows - 一覧の行 (__readAllLessonRows_ の形)
 * @param {Object} [opts] - { focusWords, boardMode, prevByEmail, perSide }
 * @returns {Array<Object>} [{ rowIndex, email, side, reasons: [{ kind, label }] }] 側ごとに読む順
 */
function __recommendLessonAnswers_(rows, opts) {
  const o = opts || {};
  const list = Array.isArray(rows) ? rows.filter(r => r && Number.isInteger(r.rowIndex)) : [];
  const perSide = Number.isInteger(o.perSide) ? o.perSide : LESSON_RECOMMEND_PER_SIDE;
  const mid = (LESSON_SCALE_MIN + LESSON_SCALE_MAX) / 2;
  const half = LESSON_SCALE_MAX - mid;
  const isMatrix = o.boardMode === 'matrix';
  const words = __normalizeFocusWords_(o.focusWords).map(w => ({ raw: w, folded: __foldForMatch_(w) }))
    .filter(w => w.folded);
  const prev = (o.prevByEmail && typeof o.prevByEmail === 'object') ? o.prevByEmail : null;
  const num = (v) => (v === null || v === undefined || v === '' || !Number.isFinite(Number(v))) ? null : Number(v);
  const sideOf = (r) => {
    const x = num(r.numericX);
    if (x === null || x === mid) return 'mid';
    return x < mid ? 'low' : 'high';
  };

  // 少数の側: 立場の分布そのものを見る (見せないにした回答も人数には数える)。
  const sideCount = { low: 0, mid: 0, high: 0 };
  list.forEach((r) => { sideCount[sideOf(r)] += 1; });
  const present = Object.keys(sideCount).filter(k => sideCount[k] > 0);
  let fewSide = null;
  if (present.length >= 2) {
    const sorted = present.slice().sort((a, b) => sideCount[a] - sideCount[b]);
    if (sideCount[sorted[0]] < sideCount[sorted[1]] && sideCount[sorted[0]] * 3 <= list.length) fewSide = sorted[0];
  }

  const infos = list.filter(r => !r.hidden).map((r) => {
    const text = __foldForMatch_(String(r.reason || '') + '\n' + String(r.addedInsight || ''));
    const hits = words.filter(w => text.indexOf(w.folded) >= 0).map(w => w.raw);
    const x = num(r.numericX);
    const y = isMatrix ? num(r.numericY) : null;
    const edge = (x !== null && Math.abs(x - mid) >= half) || (y !== null && Math.abs(y - mid) >= half);
    const added = String(r.addedInsight || '').trim().length > 0;
    const p = prev && r.email ? prev[r.email] : null;
    let movedFact = null;
    if (p && x !== null && num(p.numericX) !== null) {
      const sameY = !isMatrix || y === null || num(p.numericY) === null || y === num(p.numericY);
      movedFact = (x === num(p.numericX) && sameY) ? 'same' : 'moved';
    }
    const side = sideOf(r);
    return {
      row: r, side, hits, edge, added, movedFact,
      few: fewSide !== null && side === fewSide,
      len: __foldForMatch_(r.reason).length,
      // 言葉が一番重い (2 個め・3 個めは少しだけ足す)。少数の側は側の中で全員同じなので数えない。
      score: (hits.length ? 2 + Math.min(hits.length - 1, 2) * 0.5 : 0) + (added ? 1 : 0) + (edge ? 1 : 0)
    };
  });

  // 同じ強さなら先に届いた回答を先に (新着で並びが入れ替わりにくい)。
  const byArrival = (a, b) => String(a.row.timestamp || '').localeCompare(String(b.row.timestamp || ''))
    || (a.row.rowIndex - b.row.rowIndex);
  const reasonsOf = (i) => {
    const out = [];
    if (i.hits.length) out.push({ kind: 'word', label: '言葉：' + i.hits.join('・') });
    if (i.added) out.push({ kind: 'added', label: '書き足しあり' });
    if (i.edge) out.push({ kind: 'edge', label: '端の立場' });
    if (i.few) out.push({ kind: 'few', label: '少数の立場' });
    if (i.score === 0) out.push({ kind: 'detail', label: '理由がくわしい' });
    if (i.movedFact) out.push({ kind: i.movedFact, label: i.movedFact === 'moved' ? '● から動いた' : '● と同じ位置' });
    return out;
  };

  const out = [];
  ['low', 'mid', 'high'].forEach((side) => {
    infos.filter(i => i.side === side && (i.score > 0 || i.len > 0))
      .sort((a, b) => (b.score - a.score) || (a.score === 0 ? b.len - a.len : 0) || byArrival(a, b))
      .slice(0, perSide)
      .forEach((i) => out.push({ rowIndex: i.row.rowIndex, email: i.row.email || '', side, reasons: reasonsOf(i) }));
  });
  return out;
}

// 短い sig (djb2)。一覧の polling で「前回と同じか」だけを判定する。暗号用途ではない。
function __liveAnswersSig_(text) {
  let h = 5381;
  const s = String(text || '');
  for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0;
  return (h >>> 0).toString(36) + '_' + s.length.toString(36);
}

/**
 * 授業中の回答一覧からハイライトを切り替える。
 *
 * 書き込みはボードと同じ toggleHighlight (同じ HIGHLIGHT 列・同じ行ロック・同じ board
 * cache の無効化) に委ねる。ここで決めるのは「一覧が見ていたのはどのシートのどの行か」だけで、
 * 照合そのものは executeBoardRowOperation_ が自分の config 読みと行ロックの中で行う。
 * Why: toggleHighlight はボードの config が指すシートの行番号に書く。フェーズ切替の直後・
 *   config の再適用失敗・行の削除で番号がずれた状態で押すと、別の児童の行に付く。
 *
 * @param {string} userId
 * @param {string} lessonId
 * @param {number} rowIndex - __readAllLessonRows_ の rowIndex
 * @param {string} sheetName - 一覧が読んだシート (phase.sourceSheetName)
 * @param {string} [expectedEmail] - 一覧が見ていたその行の児童 (授業モードのシートは 1 児童 1 行)
 */
function toggleLessonHighlight(userId, lessonId, rowIndex, sheetName, expectedEmail) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId, { allowCollaborator: true, cachedLesson: true });
    if (auth.error) return auth.error;
    const lessonJson = auth.found.lesson.lessonJson || {};
    const phase = (lessonJson.phases || [])[__activePhaseIndex_(lessonJson)];
    if (!phase) return createErrorResponse('現在のフェーズが見つかりません');
    const patch = __buildPhaseConfigPatch_(phase, lessonJson, lessonId);
    if (String(sheetName || '') !== String(patch.sheetName || '')) {
      return createErrorResponse('PHASE_CHANGED: フェーズが切り替わりました。一覧を読み込み直します');
    }
    return toggleHighlight(userId, rowIndex, {
      expectedSpreadsheetId: patch.spreadsheetId,
      expectedSheetName: patch.sheetName,
      rowIdentity: expectedEmail ? { column: LESSON_NATIVE_COL_EMAIL, value: expectedEmail } : null
    });
  } catch (error) {
    logError_('toggleLessonHighlight', error);
    return createExceptionResponse(error);
  }
}

/**
 * 授業中の回答一覧から、回答を「ほかの児童に見せない」にする / 戻す。
 * toggleLessonHighlight と同じ照合 (一覧が見ていたシート・その行の児童) をして、
 * ボードの toggleAnswerHidden_ に委ねる。
 */
function toggleLessonHidden_(userId, lessonId, rowIndex, sheetName, expectedEmail) {
  try {
    const auth = __requireLessonOwner_(userId, lessonId, { allowCollaborator: true, cachedLesson: true });
    if (auth.error) return auth.error;
    const lessonJson = auth.found.lesson.lessonJson || {};
    const phase = (lessonJson.phases || [])[__activePhaseIndex_(lessonJson)];
    if (!phase) return createErrorResponse('現在のフェーズが見つかりません');
    const patch = __buildPhaseConfigPatch_(phase, lessonJson, lessonId);
    if (String(sheetName || '') !== String(patch.sheetName || '')) {
      return createErrorResponse('PHASE_CHANGED: フェーズが切り替わりました。一覧を読み込み直します');
    }
    if (!expectedEmail) {
      return createErrorResponse('ROW_CHANGED: 対象の回答を確かめられませんでした。一覧を読み込み直します');
    }
    return toggleAnswerHidden_(userId, rowIndex, {
      expectedSpreadsheetId: patch.spreadsheetId,
      expectedSheetName: patch.sheetName,
      rowIdentity: { column: LESSON_NATIVE_COL_EMAIL, value: expectedEmail }
    });
  } catch (error) {
    logError_('toggleLessonHidden_', error);
    return createExceptionResponse(error);
  }
}

/**
 * 授業中の回答一覧から、回答を 1 つ削除する (管理パネル。ボードの管理モードの削除と同じ処理)。
 *
 * 削除そのものはボードと同じ deleteAnswerRow (同じ行ロック・同じ cache の無効化) に委ねる。
 * ここで確かめるのは「一覧が見ていたシートが、いまボードの config が指すシートか」だけ。
 * Why: deleteAnswerRow はボードの config が指すシートの行番号を消す。フェーズ切替の直後に
 *   押すと、別のフェーズのシートの同じ行番号 (別の児童) を消す。
 * 名前が _ で終わるのは、画面から直接呼ばせないため (入口は dispatchAdminOperation だけ)。
 *
 * @param {string} userId
 * @param {string} lessonId
 * @param {number} rowIndex - __readAllLessonRows_ の rowIndex
 * @param {string} sheetName - 一覧が読んだシート (phase.sourceSheetName)
 * @param {string} expectedTimestamp - 一覧が見ていたその行の時刻 (必須。行がずれていたら消さない)
 * @param {string} expectedEmail - 一覧が見ていたその行の児童 (必須。授業モードのシートは 1 児童 1 行)
 */
function deleteLessonAnswer_(userId, lessonId, rowIndex, sheetName, expectedTimestamp, expectedEmail) {
  try {
    // 削除は所有者と管理者だけ (共同編集者は ☆ まで。ボードの削除と同じ線引き)。
    const auth = __requireLessonOwner_(userId, lessonId);
    if (auth.error) return auth.error;
    if (!auth.found || !auth.found.lesson) return createErrorResponse('授業が見つかりません');
    const lessonJson = auth.found.lesson.lessonJson || {};
    const phase = (lessonJson.phases || [])[__activePhaseIndex_(lessonJson)];
    if (!phase) return createErrorResponse('現在のフェーズが見つかりません');
    const patch = __buildPhaseConfigPatch_(phase, lessonJson, lessonId);
    const changed = () => createErrorResponse('PHASE_CHANGED: フェーズが切り替わりました。一覧を読み込み直します');
    if (String(sheetName || '') !== String(patch.sheetName || '')) return changed();
    const cfg = getUserConfig(userId);
    const config = (cfg && cfg.success && cfg.config) || null;
    if (!config || config.spreadsheetId !== patch.spreadsheetId || config.sheetName !== patch.sheetName) {
      return changed();
    }
    if (!expectedTimestamp) {
      return createErrorResponse('ROW_CHANGED: 対象の回答を確かめられませんでした。一覧を読み込み直します');
    }
    // 時刻に加えて、その行の児童 (メール) も行ロックの中で照合してもらう。
    //   Why: 時刻が同じ回答が 2 つあると、行が繰り上がったあとの別の児童の行でも時刻は一致する。
    if (!expectedEmail) {
      return createErrorResponse('ROW_CHANGED: 対象の回答を確かめられませんでした。一覧を読み込み直します');
    }
    return deleteAnswerRow(userId, rowIndex, expectedTimestamp, { column: LESSON_NATIVE_COL_EMAIL, value: expectedEmail });
  } catch (error) {
    logError_('deleteLessonAnswer_', error);
    return createExceptionResponse(error);
  }
}

// 1 フェーズ分の全回答を読む (航跡 / 見取り / 教師の回答一覧)。
// 回答シートの読みは cache し、key にボードの data version (getBoardDataVersion_) を含める。
//   Why cache か: 「ふりかえる」に入った瞬間、学級全員が同時に自分の航跡を読む (= 入力フェーズの
//   数 × 人数の read)。行は 1 児童 1 行で 30 行程度なので、全行を 1 回読んで cache し、本人分は
//   メモリで抜く。教師の回答一覧も 10 秒ごとにここを読む。
//   Why version を key にするか: 投稿・ハイライト・リアクション・削除はどれも
//   bumpBoardDataVersion_ を呼ぶので、書いた側がこの cache を個別に捨てなくても次の読みで
//   新しい key になる (削除で行番号がずれた直後に古い番号を返さない)。TTL は「書き込みが
//   無いときの読み直し間隔」だけを決めるので、polling (10 秒) より長くしてよい。
const LESSON_ROWS_CACHE_TTL_S = 60;
function __phaseRowsCacheKey_(phaseDef, boardUserId) {
  return 'lesson_rows_' + phaseDef.spreadsheetId + '_' + phaseDef.sheetName
    + '_v' + getBoardDataVersion_(boardUserId);
}

// 空セルを 0 と読まない (数直線の縦軸は空欄で書かれる)。非数値も null。
function __cellToNumOrNull_(cell) {
  if (cell === '' || cell === null || cell === undefined) return null;
  const n = Number(cell);
  return Number.isFinite(n) ? n : null;
}

/**
 * @param {Object} phaseDef - { spreadsheetId, sheetName }
 * @param {Object} opts - { boardUserId: 授業の所有者 (cache の version 用), fresh,
 *   ownerReview: 授業後の振り返り。通常の検証で開けなければ __openEndedLessonSheet_ で開く,
 *   nullOnFail: 読めなかったときに [] ではなく null を返す (「回答なし」と「読めない」を分けたい呼び出し用) }
 *   boardUserId が無ければ cache を使わない (version で捨てられない cache を作らない)。
 */
function __readAllLessonRows_(phaseDef, opts) {
  const failed = (opts && opts.nullOnFail) ? null : [];
  try {
    if (!phaseDef || !phaseDef.spreadsheetId || !phaseDef.sheetName) return [];
    const boardUserId = opts && opts.boardUserId;
    const useCache = !(opts && opts.fresh) && Boolean(boardUserId)
      && typeof CacheService !== 'undefined' && typeof getBoardDataVersion_ === 'function';
    if (!useCache) {
      const direct = __loadLessonRowsFromSheet_(phaseDef, opts);
      return direct ? direct : failed;
    }
    // 「ふりかえる」に入った瞬間、学級全員 (30〜100 人) が同時に自分の航跡を読みに来る。
    //   cache は最初の 1 件が埋めるが、シート読みには 1〜3 秒かかるので、その間に来た全員が
    //   cache miss で同じシートを読み、Sheets API の read quota (毎分/ユーザー) を焼く
    //   (2026-09-30 の 429 はここ)。client 側の 0〜2.5 秒のばらしだけでは足りない。
    //   withStampedeGuard_ で「読むのは 1 件、残りは埋まるのを待つ」にする。
    //   allowStale は使わない: version が変わった直後 (置き直しの直後) に 1 つ前の版を返すと、
    //   本人の ★ が航跡から欠ける。待っても埋まらなければ自分で読む (止まるより読む)。
    const cacheKey = __phaseRowsCacheKey_(phaseDef, boardUserId);
    if (typeof withStampedeGuard_ !== 'function') {
      // guard 無し (テスト等): 従来どおり cache get → 読み → put。
      try {
        const hit = CacheService.getScriptCache().get(cacheKey);
        if (hit) { const parsed = JSON.parse(hit); if (Array.isArray(parsed)) return parsed; }
      } catch (_) { /* 壊れた値は読み直しで回復する */ }
      const loaded = __loadLessonRowsFromSheet_(phaseDef, opts);
      if (Array.isArray(loaded) && typeof saveToCacheWithSizeCheck_ === 'function') {
        saveToCacheWithSizeCheck_(cacheKey, loaded, LESSON_ROWS_CACHE_TTL_S);
      }
      return Array.isArray(loaded) ? loaded : failed;
    }
    const guarded = withStampedeGuard_({
      key: cacheKey,
      ttl: LESSON_ROWS_CACHE_TTL_S,
      loader: () => __loadLessonRowsFromSheet_(phaseDef, opts),
      // 見出し行すら読めていない (429 等) は null で返し cache しない。
      //   空を cache すると 60 秒間「回答なし」に見える。
      isCacheable: (v) => Array.isArray(v),
      // gzip して入れる: 学級の人数ぶんの回答 (日本語) は 100KB を超えうる。超えると cache に入らず、
      //   「ふりかえる」に入った瞬間に全員がシートを読みに行く。
      pack: (typeof packJsonForCache_ === 'function') ? packJsonForCache_ : undefined,
      unpack: (typeof unpackJsonFromCache_ === 'function') ? unpackJsonFromCache_ : undefined,
      allowStale: false,
      waitMs: 500,
      waitTries: 4
    });
    return Array.isArray(guarded) ? guarded : failed;
  } catch (error) {
    logError_('__readAllLessonRows_', error);
    return failed;
  }
}

/**
 * 終わった授業の回答シートを開く。授業後の見取りグリッド専用。
 *
 * Why openSpreadsheet を通さないか: 授業が終わるとどのボードの設定もこのシートを指さなくなり、
 *   共同編集者 (ほかの先生) は checkSpreadsheetAccess_ で「どのボードにも入っていない」と
 *   断られる。見てよいかは呼び出し側の __requireLessonOwner_ が決めている。
 *
 * 前提: 呼び出し側が __requireLessonOwner_ を通し、spreadsheetId は lessonJson 由来
 *   (クライアント入力ではない)。名前が _ で終わるので google.script.run からは呼べない。
 *
 * @param {string} spreadsheetId
 * @returns {{getSheet: function(string): Object}|null}
 */
function __openEndedLessonSheet_(spreadsheetId) {
  try {
    // 先生として実行するので、先生のシートはどれも直接開ける。
    const ss = SpreadsheetApp.openById(spreadsheetId);
    return { getSheet: (name) => ss.getSheetByName(name) };
  } catch (error) {
    console.warn('[lesson/review] ended lesson sheet open failed:', error && error.message);
    return null;
  }
}

/**
 * シートから 1 フェーズ分の全行を読んで正規化する (cache を通さない実体)。
 * @param {Object} [opts] - { ownerReview } (__readAllLessonRows_ と同じ)
 * @returns {Array|null} 行の配列。見出し行すら読めなかった (429 等の読み込み失敗) なら null。
 */
function __loadLessonRowsFromSheet_(phaseDef, opts) {
  try {
    let access = openSpreadsheet(phaseDef.spreadsheetId, { context: 'lesson_rows' });
    if (!access && opts && opts.ownerReview) access = __openEndedLessonSheet_(phaseDef.spreadsheetId);
    if (!access) return null;
    const sheet = access.getSheet(phaseDef.sheetName);
    if (!sheet) return null;
    // 全行を 1 回で読む。
    const data = (sheet.getDataRange ? sheet.getDataRange().getValues() : []) || [];
    if (data.length === 0) return null;
    // HIGHLIGHT 列はボードのハイライト操作が初回に末尾へ足す (processHighlightDirect_) ので、
    //   固定 index ではなくヘッダー名で探す。値の読み方はボードと同じ extractHighlight に任せる。
    const header = data[0] || [];
    const highlightCol = header.findIndex(h => String(h).toUpperCase().trim() === 'HIGHLIGHT');
    // 「ほかの児童に見せない」の印 (HIDDEN 列。toggleAnswerHidden_ が初回に足す)。
    const hiddenCol = header.findIndex(h => String(h).toUpperCase().trim() === 'HIDDEN');
    const values = data.slice(1);
    const out = [];
    for (let i = 0; i < values.length; i++) {
      const v = values[i];
      const email = String(v[1] || '').trim().toLowerCase();
      if (!email) continue;
      const ts = v[0];
      out.push({
        // シート上の行番号 (1-based, ヘッダー込み)。ボードのハイライト操作が同じ番号で行を指す。
        rowIndex: i + 2,
        timestamp: (ts instanceof Date) ? ts.toISOString() : String(ts || ''),
        email,
        class: String(v[2] || ''),
        name: String(v[3] || ''),
        numericX: __cellToNumOrNull_(v[4]),
        numericY: __cellToNumOrNull_(v[5]),
        reason: String(v[6] || ''),
        addedInsight: String(v[7] || ''),
        highlight: extractHighlight(v, header, highlightCol),
        hidden: extractHighlight(v, header, hiddenCol)
      });
    }
    return out;
  } catch (error) {
    logError_('__loadLessonRowsFromSheet_', error);
    return null;
  }
}

/**
 * 自分の航跡 (● 最初の考え → ★ いまの考え) を返す。
 *
 * Why 本人にしか返さないか: 学級全体の分布に個人の変化を重ねると、誰がどう動いたかが
 * 教室で可視になり、移動そのものが評価に見える。変化は本人と (授業後に) 教師だけが見る。
 */
function getMyLessonTrajectory(targetUserId) {
  try {
    const actorEmail = getCurrentEmail();
    if (!actorEmail) return createAuthError();

    const config = __viewerBoardConfig_(targetUserId);
    const lessonId = config && config.activeLessonId;
    if (!lessonId) return createSuccessResponse('授業なし', { phases: [] });

    // 学級全員が同時に自分の記録を読む場面 (ふりかえり) なので、lesson 行は cache 越しに引く。
    const found = __findLessonByIdCached_(lessonId);
    if (!found || !found.lesson) return createSuccessResponse('授業なし', { phases: [] });
    const lessonJson = found.lesson.lessonJson || {};
    const phases = Array.isArray(lessonJson.phases) ? lessonJson.phases : [];
    const activeIdx = __activePhaseIndex_(lessonJson);

    const out = [];
    for (let i = 0; i <= activeIdx && i < phases.length; i++) {
      const ph = phases[i];
      // 入力フェーズだけが航跡の点になる (browse/discuss には投稿が存在しない)。
      if (LESSON_INPUT_ROLES.indexOf(__phaseScreenRole_(ph)) < 0) continue;
      const entry = __readOwnLessonAnswer_(ph, actorEmail, targetUserId);
      if (entry) out.push(Object.assign({ phaseIndex: i, phaseName: ph.name || '' }, entry));
    }
    return createSuccessResponse('自分の記録を取得しました', { phases: out });
  } catch (error) {
    logError_('getMyLessonTrajectory', error);
    return createExceptionResponse(error);
  }
}
