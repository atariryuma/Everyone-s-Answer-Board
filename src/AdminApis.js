/**
 * @fileoverview AdminApis - 管理者 API（ユーザー一覧、フォーム作成、ボード
 *   公開ライフサイクル、列マッピング診断など）。クロスファイル依存は下の
 *   global 宣言を参照。
 */

/* global TEMPLATE_BOARD_MODES, getCurrentEmail, isAdministrator, findUserById_, findUserByEmail_, findPublishedBoardOwner_, getAllUsers_, updateUser_, getUserConfig, saveUserConfig_, getColumnAnalysis, getPublishedSheetData, getPublishedSheetDataForProfile_, createTemplateForm, customizeForm_, setFormAllowResubmit, uploadLessonImage, processFormUrlInput, getForms, isValidFormUrl, bumpBoardDataVersion_, createAdminRequiredError, createAuthError, createUserNotFoundError, createErrorResponse, createSuccessResponse, createExceptionResponse, requireAdmin, getConfigOrDefault, isPlainObject, createLessonDraft, updateLessonDraft, startLesson, advanceLessonPhase, getActiveLessonNav, endLesson, reopenLesson, reorderLessonPhases, listLessons, getLessonForReview, getLessonReviewGrid, closeLessonForms, deleteLesson, getKnownClassesForUser, duplicateLesson, listLessonTemplates, recaptureLessonArchive, __backfillArchiveReactions_, __projectBoardRowForExport_, __maybeAutoArchiveLesson_, isBoardCollaborator_, logError_, safeJsonParse_, sameEmail_, migrateImportLesson_, migrateImportConfig_, migrateImportLessonAnswers_, purgeLessonData_, getUserSheetData_, deleteAnswerRow, toggleAnswerHidden_ */


// Admin API経由での読み書きから保護する Script Properties キー。
// APIキー漏洩時のブラスト半径を最小化する目的で、
// 認証情報系（substring match）と、攻撃者に差し替えられるとサービス乗っ取り/
// 偽DBへの誘導が可能になる基幹キーを明示的にブロックする。
// 'APP_DISABLED' substring は緊急停止フラグとその監査メタ (APP_DISABLED_REASON/BY/AT) を
//   一括ブロックする。 これらは enableApp/disableApp の専用 op (監査証跡付き) でのみ変更させ、
//   generic setProperty による証跡バイパスを防ぐ。
const PROTECTED_PROPERTY_SUBSTRINGS = ['KEY', 'CREDS', 'SECRET', 'TOKEN', 'PASSWORD', 'SALT', 'APP_DISABLED'];
const PROTECTED_PROPERTY_EXACT_KEYS = ['ADMIN_EMAIL', 'DATABASE_SPREADSHEET_ID', 'DEPLOYED_WEB_APP_URL'];

// Magic-number elimination (Clean Code: replace literal numbers with named constants).
const SHEET_NAME_MAX_LEN = 200;               // Forms / Sheets で実用的に許容される sheet 名長
const MAX_BULK_INSERT_ROWS = 500;             // bulkInsertRows API 1 回あたりの最大行数

function isProtectedPropertyKey(key) {
  if (typeof key !== 'string' || !key) return false;
  const upper = key.toUpperCase();
  if (PROTECTED_PROPERTY_EXACT_KEYS.includes(upper)) return true;
  return PROTECTED_PROPERTY_SUBSTRINGS.some((s) => upper.includes(s));
}

/**
 * 破壊的 admin op (setSheetHeader/clearDataRows/appendRows) が任意の spreadsheetId を
 * 受け取り、 deploy 主の OAuth で読み書きできてしまう blast radius を絞る。
 * app 管理下のボード SS、 または DB SS のみ許可する。
 * @returns {Object|null} 不許可なら error response、 許可なら null
 */
function assertManagedSpreadsheet_(spreadsheetId) {
  try {
    const dbId = getCachedProperty_('DATABASE_SPREADSHEET_ID');
    if (dbId && spreadsheetId === dbId) return null;
    if (__boardSpreadsheetIds_().indexOf(spreadsheetId) !== -1) return null;
    return createErrorResponse('指定された spreadsheetId は app 管理下のボードではありません (操作を拒否)');
  } catch (err) {
    logError_('assertManagedSpreadsheet_', err);
    // 検証自体が失敗したら安全側 (拒否) に倒す
    return createErrorResponse('spreadsheetId の検証に失敗しました');
  }
}

// ボードの設定 (いまのボードと保存したプロファイル) が指しているスプレッドシート。
function __boardSpreadsheetIds_() {
  const ids = new Set();
  (getAllUsers_({ activeOnly: false }, { systemLookup: true }) || []).forEach((u) => {
    const cfg = u && u.configJson ? safeJsonParse_(u.configJson, null) : null;
    if (!cfg) return;
    if (typeof cfg.spreadsheetId === 'string' && cfg.spreadsheetId) ids.add(cfg.spreadsheetId);
    (Array.isArray(cfg.profiles) ? cfg.profiles : []).forEach((p) => {
      if (p && typeof p.spreadsheetId === 'string' && p.spreadsheetId) ids.add(p.spreadsheetId);
    });
  });
  return Array.from(ids);
}

// admin API の対象ユーザー解決: params.userId 指定があればそのユーザー、無ければ
//   呼び出し元 (gcloud user) の userId に自動解決。見つからなければ null。
//   connectForm / createForm など「対象ユーザー特定」を 1 箇所に統一。
function resolveTargetUser_(params) {
  const targetUserId = (typeof params.userId === 'string' && params.userId) ? params.userId : null;
  if (targetUserId) {
    return findUserById_(targetUserId, { requestingUser: getCurrentEmail() });
  }
  const email = getCurrentEmail();
  return email ? findUserByEmail_(email, { requestingUser: email }) : null;
}

function getAdminUsers() {
  try {
    const auth = requireAdmin();
    if (!auth) return createAdminRequiredError();

    const users = getAllUsers_({ activeOnly: false }, { systemLookup: true });
    return {
      success: true,
      users: users || []
    };
  } catch (error) {
    logError_('getAdminUsers', error);
    return createExceptionResponse(error);
  }
}

// =====================================================================
// 公開ライフサイクル: __applyPublishStateChange_ を通じて isPublished を書く 3 操作
// （publishApp は SystemController.js 側）。詳細仕様: CLAUDE.md の同見出し節。
// =====================================================================

/**
 * 公開状態変更の統一ヘルパー。
 * publishedAt のセマンティクスを「常に現在の状態を反映」に統一する。
 *
 * @param {string|null} targetUserId - 対象ユーザーID（null = 現在のユーザー）
 * @param {boolean} newState - true=公開 / false=非公開
 * @param {Object} [options]
 * @param {string} [options.sourceEtag] - 楽観ロック用 etag。指定時は不一致で reject
 * @returns {Object} { success, message, userId, isPublished, publishedAt, etag, redirectUrl }
 */
function __applyPublishStateChange_(targetUserId, newState, options = {}) {
  const email = getCurrentEmail();
  if (!email) return createAuthError();

  // 対象ユーザーの特定（指定があればそれ、なければ自分）
  //
  // Why 見つからないときに自分へ差し替えないか: findUserById_ は admin/本人のみ通す strict ACL
  //   なので、collaborator が他人のボードを指定すると null になる。ここで自分の record に
  //   フォールバックすると「他人のボードを止めるつもりが自分のボードを止める」事故になる
  //   (collaborator の緊急停止は下の分岐で許可しているのに、対象がすり替わって無意味だった)。
  //   公開中のボードは findPublishedBoardOwner_ で引けるので、そちらで解決する。
  let targetUser;
  if (targetUserId) {
    targetUser = findUserById_(targetUserId, { requestingUser: email })
      || (typeof findPublishedBoardOwner_ === 'function'
        ? findPublishedBoardOwner_(targetUserId, email)
        : null);
  } else {
    targetUser = findUserByEmail_(email, { requestingUser: email });
  }
  if (!targetUser) return createUserNotFoundError();

  const isAdmin = isAdministrator(email);
  const isOwnBoard = sameEmail_(targetUser.userEmail, email);

  // v2855+: collaborator (ボード SS の editor) は unpublish (緊急停止) のみ許可。
  //   publish 再開は owner / admin のみ — 「閉じる方向」 だけ collaborator OK。
  if (!isAdmin && !isOwnBoard) {
    const isUnpublishingOnly = (newState === false)
      && typeof isBoardCollaborator_ === 'function'
      && isBoardCollaborator_(targetUser, email);
    if (!isUnpublishingOnly) {
      return createErrorResponse('ボードの公開状態を変更する権限がありません');
    }
  }

  // Why getUserConfig (not getConfigOrDefault): saveUserConfig_ 前の read で「failure を empty
  //   {} で隠す」は危険。findUserById_ が 429/cache miss を返すと {} になり、それを spread して
  //   saveUserConfig_ するとユーザーの profile/columnMapping/displaySettings を空で全上書きする
  //   (data-loss バグ)。getConfigOrDefault は read-only 用途のみで使う。
  const cfgResult = getUserConfig(targetUser.userId, targetUser);
  if (!cfgResult || !cfgResult.success) {
    return createErrorResponse(`設定の取得に失敗しました: ${(cfgResult && cfgResult.message) || '詳細不明'}`);
  }
  // 破損 config への publish 状態 write は {...currentConfig} で default を保存し原本を
  //   失うため中止する。
  if (cfgResult.corrupted) {
    return createErrorResponse('設定データが破損しているため公開状態を変更できません。設定の復旧が必要です。');
  }
  const currentConfig = cfgResult.config;

  // 楽観ロック: 呼び出し側が sourceEtag を渡したときだけ厳格チェック
  if (options.sourceEtag && currentConfig.etag && currentConfig.etag !== options.sourceEtag) {
    return {
      success: false,
      error: 'etag_mismatch',
      message: '設定が他の場所で更新されています。画面を再読み込みしてください。',
      currentEtag: currentConfig.etag,
      currentConfig
    };
  }

  // 目標状態の決定
  const targetIsPublished = Boolean(newState);
  const wasPublished = currentConfig.isPublished === true;
  const now = new Date().toISOString();

  const updatedConfig = { ...currentConfig };
  updatedConfig.isPublished = targetIsPublished;
  // publishedAt は「現在の状態の発生時刻」を反映。
  // 公開中は now、非公開化時は null。これにより 3 関数間でセマンティクスが揃う。
  updatedConfig.publishedAt = targetIsPublished ? now : null;
  updatedConfig.lastAccessedAt = now;

  // unpublishBoard 経由で呼ばれて、かつ lesson の auto-archive 条件を満たすなら
  //   この同じ save で endLesson + marker クリアを inline 実行 (一貫性のため同 write 内)。
  if (!targetIsPublished && options.triggerLessonAutoArchive && currentConfig.currentLessonStartedAt) {
    const archiveResult = __maybeAutoArchiveLesson_(targetUser, currentConfig);
    if (archiveResult.archived) {
      updatedConfig.currentLessonStartedAt = null;
      updatedConfig.activeLessonId = null;
    }
  }

  // saveUserConfig_ は updatedConfig が継承した currentConfig.etag で楽観ロックを行う
  //   (read=L158 と save の間に別 writer が config を変えていれば etag_mismatch)。
  //   この conflict を汎用エラーに埋もれさせず、 publishApp と同じく構造化して surface し、
  //   フロントが再読み込みを促せるようにする (caller に sourceEtag を強制せず非破壊で対称化)。
  // __allowPublishStateWrite: この関数は publish 状態を書き換える正規経路の 1 つ。
  //   saveUserConfig_ の publish-state ガードを通過させる (CLAUDE.md の 3 関数不変条件)。
  const saveResult = saveUserConfig_(targetUser.userId, updatedConfig, { __allowPublishStateWrite: true });
  if (!saveResult.success) {
    if (saveResult.error === 'etag_mismatch') {
      return {
        success: false,
        error: 'etag_mismatch',
        message: '設定が他の場所で更新されています。画面を再読み込みしてください。',
        currentEtag: (saveResult.currentConfig && saveResult.currentConfig.etag) || null,
        currentConfig: saveResult.currentConfig
      };
    }
    return createErrorResponse(`ボード状態の更新に失敗しました: ${saveResult.message || '詳細不明'}`);
  }

  // 2 階層の cache を即時 stale 化 (アクセス判定 60s + board data 12s)。 状態が実際に変わった
  //   ときのみ (変化なしで 100+ viewer の cache を捨てないため)。 mechanism は publishApp と
  //   共有の invalidateBoardCaches_ (DataApis.js)。 typeof guard は test 単独 load 吸収用。
  if (wasPublished !== targetIsPublished && typeof invalidateBoardCaches_ === 'function') {
    invalidateBoardCaches_(currentConfig, targetUser.userId);
  }

  const redirectUrl = getWebAppUrl() + '?mode=view&userId=' + targetUser.userId;
  return {
    success: true,
    message: targetIsPublished
      ? (wasPublished ? 'ボードを再び公開しました' : 'ボードを公開しました')
      : (wasPublished ? 'ボードの公開を終了しました' : 'ボードは既に公開されていません'),
    userId: targetUser.userId,
    isPublished: targetIsPublished,
    boardPublished: targetIsPublished,  // back-compat alias
    publishedAt: updatedConfig.publishedAt,
    etag: saveResult.etag || null,
    redirectUrl
  };
}

/**
 * 自分のボードを再公開（所有者用）。
 * @param {Object} [options] - { sourceEtag }
 * @returns {Object} __applyPublishStateChange_ の戻り値
 */
function republishMyBoard(options = {}) {
  try {
    return __applyPublishStateChange_(null, true, { sourceEtag: options.sourceEtag });
  } catch (error) {
    logError_('republishMyBoard', error);
    return createExceptionResponse(error);
  }
}

/**
 * ボードを非公開にする（所有者 or 管理者）。
 * @param {string} [targetUserId] - 対象ユーザーID（省略時は自分）
 * @param {Object} [options] - { sourceEtag }
 * @returns {Object} __applyPublishStateChange_ の戻り値
 */
function unpublishBoard(targetUserId, options = {}) {
  try {
    return __applyPublishStateChange_(targetUserId || null, false, {
      sourceEtag: options.sourceEtag,
      // unpublish 時 = 教師の「授業終了」意思表示。lesson auto-archive を同 save で実行する。
      triggerLessonAutoArchive: options.triggerLessonAutoArchive !== false
    });
  } catch (error) {
    logError_('unpublishBoard', error);
    return createExceptionResponse(error);
  }
}

// =====================================================================
// Profile (multi-board) shared core. AdminApis dispatcher cases と
// DataApis のオーナー向けラッパーが共通で使う実装。
// 直接呼ばず、必ず認可済みの userId を渡すこと。
// =====================================================================







// security_log_* を書き込む処理は無い (読むだけだった) ので、空の一覧を「異常なし」に見せず、見る場所を返す。
//   エラーの場所は ops-monitor の毎朝の報告 (src/OpsReport.js)、中身は Apps Script エディタの「実行数」で見る。
//   options は CLI (scripts/admin-api.js の --limit) との互換のために受けるだけ。
function getLogs(options = {}) {
  try {
    const auth = requireAdmin();
    if (!auth) return createAdminRequiredError();
    return {
      success: true,
      logs: [],
      count: 0,
      message: 'このアプリはセキュリティログを記録していません。エラーは ops-monitor の毎朝の報告と、Apps Script エディタの「実行数」で確認してください。'
    };
  } catch (error) {
    logError_('getLogs', error);
    return createExceptionResponse(error);
  }
}


/**
 * アプリ全体のアクセス制限状態をチェック
 * @returns {boolean} true: アプリ停止中, false: 正常運用中
 */
function checkAppAccessRestriction() {
  try {
    const props = PropertiesService.getScriptProperties();
    const appDisabled = props.getProperty('APP_DISABLED');
    return appDisabled === 'true';
  } catch (error) {
    logError_('checkAppAccessRestriction', error);
    return false;
  }
}

/**
 * アプリ全体のアクセスを停止する（管理者専用）
 * @param {string} reason - 停止理由
 * @returns {Object} 実行結果
 */
function disableAppAccess(reason = 'システムメンテナンス') {
  try {
    const auth = requireAdmin();
    if (!auth) return createAdminRequiredError();
    const currentEmail = auth.email;

    PropertiesService.getScriptProperties().setProperties({
      APP_DISABLED: 'true',
      APP_DISABLED_REASON: reason,
      APP_DISABLED_BY: currentEmail,
      APP_DISABLED_AT: new Date().toISOString()
    });

    return createSuccessResponse('アプリケーションを停止しました', {
      reason,
      disabledBy: currentEmail,
      timestamp: new Date().toISOString()
    });
  } catch (error) {
    logError_('disableAppAccess', error);
    return createExceptionResponse(error, 'アプリケーション停止処理');
  }
}

/**
 * アプリ全体のアクセス制限を解除する（管理者専用）
 * @returns {Object} 実行結果
 */
function enableAppAccess() {
  try {
    const auth = requireAdmin();
    if (!auth) return createAdminRequiredError();

    const props = PropertiesService.getScriptProperties();

    // Read all in one call, then mutate.
    const all = props.getProperties();
    const disabledReason = all.APP_DISABLED_REASON || '';
    const disabledBy = all.APP_DISABLED_BY || '';
    const disabledAt = all.APP_DISABLED_AT || '';

    // PropertiesService has no deleteProperties() batch method, so individual
    // calls are unavoidable, but skip the ones whose values are already absent.
    ['APP_DISABLED', 'APP_DISABLED_REASON', 'APP_DISABLED_BY', 'APP_DISABLED_AT'].forEach((key) => {
      if (all[key] !== undefined) props.deleteProperty(key);
    });

    props.setProperty('APP_ENABLED_AT', new Date().toISOString());

    return createSuccessResponse('アプリケーションを再開しました', {
      previousRestriction: {
        reason: disabledReason,
        disabledBy,
        disabledAt
      },
      timestamp: new Date().toISOString()
    });
  } catch (error) {
    logError_('enableAppAccess', error);
    return createExceptionResponse(error, 'アプリケーション再開処理');
  }
}

/**
 * アプリアクセス制限の状態情報を取得（管理者専用）
 * @returns {Object} アクセス制限状態の詳細情報
 */
function getAppAccessStatus() {
  try {
    const auth = requireAdmin();
    if (!auth) return createAdminRequiredError();

    // Why: 6回の個別 getProperty() でなく 1 回の getProperties() で全取得。
    // GAS の PropertiesService 呼出は 1 回あたり 50-100ms のため 500ms級の削減。
    const all = PropertiesService.getScriptProperties().getProperties();
    const isDisabled = all.APP_DISABLED === 'true';

    const status = {
      isDisabled,
      status: isDisabled ? 'disabled' : 'enabled',
      adminEmail: all.ADMIN_EMAIL || '',
      timestamp: new Date().toISOString()
    };

    if (isDisabled) {
      status.restriction = {
        reason: all.APP_DISABLED_REASON || '',
        disabledBy: all.APP_DISABLED_BY || '',
        disabledAt: all.APP_DISABLED_AT || ''
      };
    } else {
      status.lastEnabled = {
        enabledAt: all.APP_ENABLED_AT || ''
      };
    }

    return createSuccessResponse('アクセス制限状態を取得しました', status);
  } catch (error) {
    logError_('getAppAccessStatus', error);
    return createExceptionResponse(error, 'アクセス制限状態取得処理');
  }
}

/**
 * ウェルカムモーダルを既読にする
 * @returns {Object} 実行結果
 */
function markWelcomeSeen() {
  try {
    const email = getCurrentEmail();
    if (!email) {
      return createAuthError();
    }

    const currentUser = findUserByEmail_(email, { requestingUser: email });
    if (!currentUser) {
      return createUserNotFoundError('ユーザーが見つかりません');
    }

    // Why getUserConfig (not getConfigOrDefault): markWelcomeSeen は save パス。空 {} で
    //   全上書きすると profile/columnMapping を吹き飛ばす。read 失敗時は中断する。
    const cfgResult = getUserConfig(currentUser.userId);
    if (!cfgResult || !cfgResult.success) {
      return createErrorResponse(`設定の取得に失敗しました: ${(cfgResult && cfgResult.message) || '詳細不明'}`);
    }
    // 破損 config (parse 失敗で既定の値が返る) を保存すると、復旧できたはずの原本を既定の値で上書きする。
    if (cfgResult.corrupted) {
      return createErrorResponse('設定データが破損しているため保存を中止しました。設定の復旧が必要です。');
    }
    const config = cfgResult.config;
    config.hasSeenWelcome = true;

    const saveResult = saveUserConfig_(currentUser.userId, config);
    if (!saveResult.success) {
      return createErrorResponse('設定の保存に失敗しました');
    }

    return createSuccessResponse('ウェルカムモーダルを既読にしました', {
      userId: currentUser.userId,
      hasSeenWelcome: true
    });
  } catch (error) {
    logError_('markWelcomeSeen', error);
    return createExceptionResponse(error);
  }
}

/**
 * Admin API ディスパッチャー
 * doPost の adminApi アクションおよび google.script.run から呼び出される
 * @param {string} operation - 操作名
 * @param {Object} params - パラメータ
 * @returns {Object} 操作結果
 */
// frontend (google.script.run) から call できる「ユーザースコープ」ops の allowlist。
// これらの handler は内部で userId と caller の一致を verify するので admin でなくても呼べる。
// 上記以外のすべての op は admin 認証を要求する (API キー経路 = getCurrentEmail が
// ADMIN_EMAIL を返す経由でパス、フロントエンドからの直叩きは reject)。
const __FRONTEND_USER_DISPATCH_OPS = Object.freeze(new Set([
  'lesson.list', 'lesson.create', 'lesson.delete', 'lesson.duplicate',
  'lesson.templates', 'lesson.review', 'lesson.liveAnswers', 'lesson.toggleHighlight',
  'lesson.deleteAnswer', 'lesson.toggleHidden',
  // フォームのボードの回答一覧 (管理パネル)。中で所有者 / 管理者を確かめる。
  'board.answers', 'board.toggleHidden', 'board.deleteAnswer',
  'lesson.closeForms', 'lesson.updateDraft',
  'lesson.start', 'lesson.advance', 'lesson.end', 'lesson.knownClasses',
  // reopenLesson は内部で所有者 / 管理者を検証する。allowlist に無いと教師の「再開する」が
  //   「管理者権限が必要です」で必ず失敗していた。
  'lesson.reopen',
  'uploadLessonImage'
]));

function dispatchAdminOperation(operation, params) {
  if (!operation || typeof operation !== 'string') {
    return createErrorResponse('operation is required', null, { error: 'MISSING_OPERATION' });
  }
  // params 無し (google.script.run 経由で省略) で `params[key]` が TypeError にならないようにする。
  //   生の例外は GAS の失敗として画面に出る。
  if (!isPlainObject(params)) params = {};

  const op = operation.trim();

  // Why entry-level admin gate: dispatchAdminOperation は google.script.run 経由でも
  //   呼ばれる (AdminPanel lesson UI の gasRun ヘルパー)。frontend からの直叩きで
  //   setProperty / appendRows / previewBoard 等の admin-only op が呼ばれると
  //   privilege escalation になる。API キー経路では _apiKeyAdminEmail が立っていて
  //   getCurrentEmail() = ADMIN_EMAIL となり isAdministrator が true を返すので
  //   この gate を通過できる。
  if (!__FRONTEND_USER_DISPATCH_OPS.has(op)) {
    if (!isAdministrator(getCurrentEmail())) {
      return createAdminRequiredError();
    }
  }

  // case ブランチ冒頭の param 検証を一行に圧縮するためのヘルパー。
  //   `const e = reqStr('userId'); if (e) return e;` の形で使う。
  const reqStr = (key, label) => {
    if (!params[key] || typeof params[key] !== 'string') {
      return createErrorResponse((label || key) + ' is required');
    }
    return null;
  };
  const reqObj = (key, label) => {
    if (!isPlainObject(params[key])) {
      return createErrorResponse((label || (key + ' (object)')) + ' is required');
    }
    return null;
  };

  switch (op) {
    // --- User Management ---
    case 'getUsers':
      return getAdminUsers();

    // --- Board Publish Lifecycle (unified ops) ---
    // Why: CLI/Admin から個別操作を直接呼べるよう dispatcher 経由でも提供。
    //   publishApp は config 差し替えを伴うため main.js の専用 case で別ルート。
    case 'unpublishBoard':
      return unpublishBoard(
        typeof params.targetUserId === 'string' ? params.targetUserId : null,
        { sourceEtag: params.etag }
      );

    case 'republishMyBoard':
      return republishMyBoard({ sourceEtag: params.etag });

    // --- App Control ---
    case 'getLogs':
      return getLogs({ limit: Number(params.limit) || 50 });

    case 'disableApp':
      return disableAppAccess(typeof params.reason === 'string' ? params.reason : 'システムメンテナンス');

    case 'enableApp':
      return enableAppAccess();

    case 'getAppStatus':
      return getAppAccessStatus();

    // --- System Diagnostics ---
    case 'systemDiagnosis':
      return testSystemDiagnosis();

    case 'autoRepair':
      return performAutoRepair_();

    case 'cacheReset':
      return forceUrlSystemReset_();

    case 'perfMetrics': {
      const category = typeof params.category === 'string' ? params.category : 'all';
      return getPerformanceMetrics(category, params.options || {});
    }

    case 'perfDiagnosis':
      return diagnosePerformance(params.options || {});

    // --- Property Management ---
    case 'getProperty': {
      { const e = reqStr('key'); if (e) return e; }
      if (isProtectedPropertyKey(params.key)) {
        return createErrorResponse(`Property "${params.key}" is protected and cannot be read via admin API`, null, { error: 'PROTECTED_PROPERTY' });
      }
      // Why direct read (lint suppressed): admin "view raw property" 用途。getCachedProperty_
      //   は 30s cache が挟まるため、admin が値を更新した直後に古い値が見える事故になる。
      // lint-disable-next-line no-direct-property-fetch
      const value = PropertiesService.getScriptProperties().getProperty(params.key);
      return createSuccessResponse('Property retrieved', { key: params.key, value });
    }

    case 'setProperty': {
      { const e = reqStr('key'); if (e) return e; }
      if (typeof params.value !== 'string') {
        return createErrorResponse('value must be a string');
      }
      if (isProtectedPropertyKey(params.key)) {
        return createErrorResponse(`Property "${params.key}" is protected and cannot be modified via admin API. Use the GAS editor to rotate secrets.`, null, { error: 'PROTECTED_PROPERTY' });
      }
      PropertiesService.getScriptProperties().setProperty(params.key, params.value);
      return createSuccessResponse('Property set', { key: params.key });
    }

    case 'listProperties': {
      const allProps = PropertiesService.getScriptProperties().getProperties();
      const masked = {};
      for (const [k, v] of Object.entries(allProps)) {
        // 文字数も出さない (secret の長さは brute-force/形式推測のヒントになる)。
        masked[k] = isProtectedPropertyKey(k)
          ? '***redacted***'
          : v;
      }
      return createSuccessResponse('Properties listed', { properties: masked });
    }

    // --- User Config Operations ---
    // Why: 既存の getUsers は users 行を返すだけで、config JSON が文字列のまま。
    //      CLI から「ユーザー A の boardMode を numberline に」など個別操作するには
    //      parsed config を返す/受け取る API が必要。
    case 'findUser': {
      { const e = reqStr('email'); if (e) return e; }
      const user = findUserByEmail_(String(params.email).trim(), { requestingUser: getCurrentEmail() });
      if (!user) return createErrorResponse('User not found');
      return createSuccessResponse('User found', { user: redactUserForApi_(user) });
    }

    case 'getUserConfig': {
      { const e = reqStr('userId'); if (e) return e; }
      const result = getUserConfig(params.userId);
      if (!result.success) return createErrorResponse(result.message || 'getUserConfig failed');
      return createSuccessResponse('Config retrieved', {
        userId: params.userId,
        config: result.config
      });
    }

    case 'exportConfigs': {
      // Why: 全ユーザーの config を JSON でダンプ。バックアップや別環境への移行、
      //      差分管理、教師ごとの設定比較に使う。configJson 文字列をパース済みで返す。
      const usersResult = getAdminUsers();
      if (!usersResult.success) return usersResult;
      const exported = (usersResult.users || []).map(u => {
        let parsed = {};
        try {
          parsed = u.configJson ? JSON.parse(u.configJson) : {};
        } catch (parseErr) {
          // Why: 設定破損ユーザーを admin が後追いできるよう、どの user の config parse が失敗したかを
          //   ログに残す。空 {} で続行（exportConfigs 全体は止めない）。
          console.warn('exportConfigs: configJson parse failed', {
            userId: u.userId ? `${u.userId.substring(0, 8)}***` : 'N/A',
            error: parseErr.message
          });
          parsed = {};
        }
        return {
          userId: u.userId,
          userEmail: u.userEmail,
          isActive: u.isActive,
          createdAt: u.createdAt,
          lastModified: u.lastModified,
          config: parsed
        };
      });
      return createSuccessResponse('Configs exported', {
        count: exported.length,
        exportedAt: new Date().toISOString(),
        configs: exported
      });
    }

    case 'setUserConfig': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqObj('patch'); if (e) return e; }
      return applyConfigPatch_(params.userId, params.patch, {
        publish: Boolean(params.publish)
      });
    }

    case 'runColumnAnalysis': {
      // Why: フロントのみで実行できた列分析を CLI からも実行可能に。
      //      列マッピング自動検出 + numericScaleCandidates を CLI でレビューできる。
      if (!params.spreadsheetId || typeof params.spreadsheetId !== 'string') {
        // userId 指定なら、そのユーザーの config から取得
        if (params.userId && typeof params.userId === 'string') {
          const cfgRes = getUserConfig(params.userId);
          if (!cfgRes.success || !cfgRes.config?.spreadsheetId) {
            return createErrorResponse('User has no spreadsheet configured');
          }
          return getColumnAnalysis(cfgRes.config.spreadsheetId, cfgRes.config.sheetName);
        }
        return createErrorResponse('spreadsheetId or userId is required');
      }
      const sheetName = typeof params.sheetName === 'string' ? params.sheetName : 'フォームの回答 1';
      return getColumnAnalysis(params.spreadsheetId, sheetName);
    }

    // --- Form Operations ---
    // Why: 教師が CLI から「テンプレート Form 作成 → ユーザー設定に紐付け」「既存 Form
    //      URL を渡して config を一括セットアップ」「Drive 内の Form 一覧確認」を完結
    //      できるようにする。frontend ボタン経由と同じヘルパー (createTemplateForm /
    //      processFormUrlInput / getForms / isValidFormUrl) を再利用するので挙動は等価。
    //
    //      重要な制約: FormApp / DriveApp は GAS の executeAs: USER_ACCESSING 設定により
    //      「webapp にアクセスしたユーザー」のコンテキストで動く。adminApi 経由でも
    //      gcloud OAuth トークンの所有者が requester として認識されるので、結果として
    //      その所有者の Drive に Form / Spreadsheet が作成される。
    //      → 中先生が自分のアカウントで CLI を回す典型ケースでは正常に機能する。
    case 'listMyForms': {
      // 自分の Drive 内の Google Forms を最大 30 件返す（getForms の thin wrapper）
      return getForms();
    }

    case 'validateFormUrl': {
      { const e = reqStr('formUrl'); if (e) return e; }
      const trimmed = String(params.formUrl).trim();
      // Why: isValidFormUrl は new URL() ベースで実装されており、GAS V8 で URL constructor が
      //      期待通り動かないコンテキストがある（catch で false を返してしまう known issue）。
      //      CLI 経路では canonical truth として「FormApp.openByUrl で開けるか？」を直接試す。
      //      URL 形式は substring check で補助確認するのみ。
      const looksLikeFormUrl =
        trimmed.startsWith('https://') &&
        (trimmed.includes('docs.google.com/forms/') || trimmed.includes('forms.gle/'));

      if (!looksLikeFormUrl) {
        return createSuccessResponse('URL format check', {
          formUrl: trimmed,
          isValidFormUrl: false,
          reachable: false,
          reason: 'Not a Google Forms URL pattern'
        });
      }
      let reachable = false;
      let formTitle = null;
      let destinationSpreadsheetId = null;
      try {
        const form = FormApp.openByUrl(trimmed);
        reachable = true;
        formTitle = form.getTitle();
        // Why: form.getDestinationId() は destination 未設定時に "フォームに応答先がありません。"
        //   を throw する仕様なので、null と同じ扱いに変換する (誤って reachable=false 判定するのを防ぐ)。
        try {
          destinationSpreadsheetId = form.getDestinationId() || null;
        } catch (_) {
          destinationSpreadsheetId = null;
        }
      } catch (e) {
        return createSuccessResponse('Form URL reachability check', {
          formUrl: trimmed,
          isValidFormUrl: true,
          reachable: false,
          reason: e.message
        });
      }
      return createSuccessResponse('Form URL validated', {
        formUrl: trimmed,
        isValidFormUrl: true,
        reachable,
        formTitle,
        destinationSpreadsheetId
      });
    }

    case 'connectForm': {
      // Form URL を解決してユーザー config に紐付け。frontend の processFormUrlInput
      // と同じパイプライン（spreadsheet 自動作成・回答シート検出も含む）。
      // userId 省略時は requester (gcloud user) の userId に自動解決。
      { const e = reqStr('formUrl'); if (e) return e; }
      const user = resolveTargetUser_(params);
      if (!user) return createErrorResponse('User not found');

      const procResult = processFormUrlInput(params.formUrl);
      if (!procResult.success) return procResult;

      // config に formUrl / formTitle / spreadsheetId / sheetName を反映
      const patch = {
        formUrl: procResult.formUrl || procResult.publishedUrl || params.formUrl,
        formTitle: procResult.formTitle || '',
        spreadsheetId: procResult.spreadsheetId || '',
        sheetName: procResult.sheetName || 'フォームの回答 1'
      };
      // 列の割り当ても新しいシートのものに差し替える (前のボードの列を新しいシートに当てない)。
      //   決められなければ割り当てに触れない (空の組で上書きすると保存の検証で落ちる)。
      const analysis = getColumnAnalysis(patch.spreadsheetId, patch.sheetName);
      if (analysis && analysis.success && analysis.mapping && Object.keys(analysis.mapping).length) {
        patch.columnMapping = analysis.mapping;
      }
      const saveResult = applyConfigPatch_(user.userId, patch, { publish: false, replaceKeys: ['columnMapping'] });
      // config 保存が失敗したら全体を失敗として返す。 旧実装は top-level success:true で
      //   失敗を nested configSave に埋もれさせており、 .success を見る CLI が「接続済」と
      //   誤認していた。
      if (!saveResult.success) {
        return createErrorResponse(`Form の config 保存に失敗しました: ${saveResult.message || '詳細不明'}`, {
          userId: user.userId,
          applied: patch,
          formProcessing: procResult
        });
      }
      return createSuccessResponse('Form connected', {
        userId: user.userId,
        userEmail: user.userEmail,
        applied: patch,
        formProcessing: procResult,
        configSave: { success: saveResult.success, message: saveResult.message }
      });
    }

    case 'customizeForm': {
      // 既存 Form の質問項目をスキーマで完全置換。
      // CLI から授業用にカスタマイズしたいときに使う。回答 0 件の新規 Form 対象。
      if (!params.formId && !params.formUrl) {
        return createErrorResponse('formId or formUrl is required');
      }
      { const e = reqObj('schema'); if (e) return e; }
      return customizeForm_(params.formId || params.formUrl, params.schema);
    }

    case 'setFormAllowResubmit': {
      if (!params.formId && !params.formUrl) {
        return createErrorResponse('formId or formUrl is required');
      }
      return setFormAllowResubmit(params.formId || params.formUrl, Boolean(params.allowResubmit));
    }

    case 'repairFormEmailCollection': {
      // アプリにつながっているフォームのうち、メールが自己申告のものを確認済みに直す (一度きりの手当て)。
      //   apply: true を渡したときだけ変える。渡さなければ数えるだけ。
      return repairFormEmailCollection_({ apply: params.apply === true });
    }

    case 'uploadLessonImage': {
      { const e = reqStr('imageData'); if (e) return e; }
      return uploadLessonImage(params.imageData, params.filename || '');
    }

    case 'createForm': {
      // templateType の許可値は validators.js の BOARD_MODES から導出 (templateable な key)。
      const templateType = TEMPLATE_BOARD_MODES.includes(params.templateType)
        ? params.templateType : 'board';
      const user = resolveTargetUser_(params);
      if (!user) return createErrorResponse('User not found');

      const createResult = createTemplateForm(templateType, params.templateOptions || {});
      if (!createResult.success) return createResult;

      // config に紐付け。numberline/matrix の場合は boardMode も auto / 明示モードに揃える。
      const patch = {
        formUrl: createResult.formUrl || '',
        formTitle: createResult.formTitle || '',
        spreadsheetId: createResult.spreadsheetId || '',
        sheetName: createResult.sheetName || 'フォームの回答 1',
        columnMapping: createResult.columnMapping
      };
      if (templateType === 'numberline' || templateType === 'matrix' || templateType === 'pie') {
        patch.displaySettings = { boardMode: templateType };
      }
      const saveResult = applyConfigPatch_(user.userId, patch, { publish: false, replaceKeys: ['columnMapping'] });
      // Form は作成済だが config 保存が失敗した場合は全体を失敗として返す (created は同梱して
      //   作成済 Form URL を呼び出し側に残す)。 top-level success に保存結果を反映する。
      if (!saveResult.success) {
        return createErrorResponse(`Form は作成しましたが config 保存に失敗しました: ${saveResult.message || '詳細不明'}`, {
          userId: user.userId,
          templateType,
          created: createResult,
          applied: patch
        });
      }
      return createSuccessResponse('Form created and linked', {
        userId: user.userId,
        userEmail: user.userEmail,
        templateType,
        created: createResult,
        applied: patch,
        configSave: { success: saveResult.success, message: saveResult.message }
      });
    }

    case 'setSheetHeader': {
      // header 行 (row 1) の任意セルを書き換え。
      //   Why: createTemplateForm のデフォルト設問タイトル (「回答」「理由」等) は汎用的すぎて
      //        ボード上の headingLabel ("eab-question") が意味不明になる。授業ごとに
      //        「あなたが手品師なら、どちらを選ぶ？」のような具体的な問いに差し替えたい。
      //   Form item 側 (setTitle) は触らないので、既存 100+ 件の回答に影響しない。
      //   columnIndex は 0-based (admin api / columnMapping と一致)。
      { const e = reqStr('spreadsheetId'); if (e) return e; }
      { const e = reqStr('sheetName'); if (e) return e; }
      if (typeof params.columnIndex !== 'number' || !Number.isInteger(params.columnIndex) || params.columnIndex < 0) {
        return createErrorResponse('columnIndex (non-negative integer, 0-based) is required');
      }
      if (typeof params.newHeader !== 'string' || !params.newHeader.trim()) {
        return createErrorResponse('newHeader (non-empty string) is required');
      }
      { const denied = assertManagedSpreadsheet_(params.spreadsheetId); if (denied) return denied; }
      try {
        const ss = SpreadsheetApp.openById(params.spreadsheetId);
        const sheet = ss.getSheetByName(params.sheetName);
        if (!sheet) return createErrorResponse(`Sheet "${params.sheetName}" not found`);
        const colNum = params.columnIndex + 1;
        const lastCol = sheet.getLastColumn();
        if (colNum > lastCol) {
          return createErrorResponse(`columnIndex ${params.columnIndex} is out of range (lastColumn=${lastCol - 1})`);
        }
        const cell = sheet.getRange(1, colNum);
        const oldHeader = String(cell.getValue() || '');
        const cleanHeader = String(params.newHeader).trim().substring(0, 200);
        cell.setValue(cleanHeader);
        // Why: SHEET_HEADERS は 10 分 TTL でキャッシュされる (SystemController.DATABASE_LONG)。
        //   invalidate しないと getQuestionText_ が古い「回答」を返し続け、headingLabel が
        //   更新されない (CLAUDE.md: setupColumns 時は明示的に invalidate せよ規約と同じ)。
        try {
          if (typeof invalidateSheetHeadersCache_ === 'function') {
            invalidateSheetHeadersCache_(params.spreadsheetId, params.sheetName);
          }
        } catch (cacheErr) {
          console.warn('setSheetHeader: cache invalidate failed', cacheErr.message);
        }
        return createSuccessResponse('Header updated', {
          spreadsheetId: params.spreadsheetId,
          sheetName: params.sheetName,
          columnIndex: params.columnIndex,
          oldHeader,
          newHeader: cleanHeader
        });
      } catch (e) {
        return createExceptionResponse(e);
      }
    }

    case 'clearDataRows': {
      // データ行（2行目以降）を全削除して、ヘッダーだけ残す。
      // appendRows と組み合わせて「テストデータをきれいに作り直す」用途。
      // 本番運用では絶対に使わないこと（明示の確認フラグ params.confirm = "yes-i-mean-it" 必須）。
      { const e = reqStr('spreadsheetId'); if (e) return e; }
      { const e = reqStr('sheetName'); if (e) return e; }
      if (params.confirm !== 'yes-i-mean-it') {
        return createErrorResponse('confirm: "yes-i-mean-it" is required (safeguard against accidental data loss)');
      }
      { const denied = assertManagedSpreadsheet_(params.spreadsheetId); if (denied) return denied; }
      try {
        const ss = SpreadsheetApp.openById(params.spreadsheetId);
        const sheet = ss.getSheetByName(params.sheetName);
        if (!sheet) return createErrorResponse(`Sheet "${params.sheetName}" not found`);
        const lastRow = sheet.getLastRow();
        if (lastRow <= 1) {
          return createSuccessResponse('No data rows to clear', { deletedCount: 0 });
        }
        // Why clearContent (not deleteRows): Sheets は「sheet に行が 1 つも残らない」
        //   deleteRows を拒否し「固定されていない行をすべて削除することはできません」
        //   エラーになる (ヘッダー 1 行 + データ 100 行を deleteRows(2, 100) しても起こる)。
        //   clearContent で内容だけ消せば getLastRow() は 1 に戻り、appendRows が row 2
        //   から書ける。Reaction 列等の lazy provisioning ヘッダーも保持される。
        const lastCol = Math.max(1, sheet.getLastColumn());
        sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
        return createSuccessResponse('Data rows cleared', {
          spreadsheetId: params.spreadsheetId,
          sheetName: params.sheetName,
          deletedCount: lastRow - 1
        });
      } catch (e) {
        return createExceptionResponse(e);
      }
    }

    case 'renameDriveFile': {
      // Drive 上のファイル名を変更する（Form / Spreadsheet どちらも file.setName で OK）。
      // 主用途: customizeForm_ でタイトルを差し替えた既存 Form / SS の名前同期、
      //        または手動命名済の SS を後から命名し直す等。
      //
      //   注意: form.setTitle() は Forms 内部タイトル、SpreadsheetApp.create(name) や
      //         DriveApp.setName() は Drive 上の file name を別々に管理する。AdminPanel
      //         「一覧から選択」dropdown は file name を表示するので、両者を揃える必要がある。
      { const e = reqStr('fileId'); if (e) return e; }
      if (!params.newName || typeof params.newName !== 'string' || !params.newName.trim()) {
        return createErrorResponse('newName (non-empty string) is required');
      }
      try {
        const file = DriveApp.getFileById(params.fileId);
        const oldName = file.getName();
        const cleanName = String(params.newName).trim().substring(0, SHEET_NAME_MAX_LEN);
        file.setName(cleanName);
        return createSuccessResponse('Drive file renamed', {
          fileId: params.fileId,
          oldName,
          newName: cleanName,
          mimeType: file.getMimeType()
        });
      } catch (e) {
        return createExceptionResponse(e);
      }
    }

    case 'appendRows': {
      // Why: テストデータ投入用。Spreadsheet に複数 row を一括 append。
      //      Forms 経由ではなく直接書き込むので、本番運用では使わないこと。
      //      授業前の動作確認・デモ・空状態回避でのみ使う。
      //
      //   セーフガード:
      //   - 最大 500 row まで（巨大投入を防ぐ）
      //   - first col が null/'' なら自動で now() タイムスタンプ
      //   - 列数は既存ヘッダ幅に padding して整列
      { const e = reqStr('spreadsheetId'); if (e) return e; }
      { const e = reqStr('sheetName'); if (e) return e; }
      if (!Array.isArray(params.rows) || params.rows.length === 0) {
        return createErrorResponse('rows (non-empty array) is required');
      }
      if (params.rows.length > MAX_BULK_INSERT_ROWS) {
        return createErrorResponse(`rows array too large (max ${MAX_BULK_INSERT_ROWS})`);
      }
      { const denied = assertManagedSpreadsheet_(params.spreadsheetId); if (denied) return denied; }
      try {
        const ss = SpreadsheetApp.openById(params.spreadsheetId);
        const sheet = ss.getSheetByName(params.sheetName);
        if (!sheet) return createErrorResponse(`Sheet "${params.sheetName}" not found`);

        const now = new Date();
        const lastCol = Math.max(1, sheet.getLastColumn());
        const normalized = params.rows.map((row, idx) => {
          if (!Array.isArray(row)) return null;
          const r = row.slice();
          // first column を timestamp として扱う。
          //   - null / '' / undefined : 1 秒ずらしの auto-timestamp で並び順を安定化
          //   - string (ISO 8601 等) : Date オブジェクトに変換して Sheets に日付セルとして書く。
          //     Why: Sheets はテキスト ISO 文字列を「日付セル」として認識しないため、
          //          aggregator が new Date(r.timestamp) で NaN を出し buildHistoricalSnapshots が
          //          空配列を返す。Date 化することでフォーム自動入力と同じ型にそろう。
          //   - Date / number 等は素通し
          if (r[0] === null || r[0] === undefined || r[0] === '') {
            r[0] = new Date(now.getTime() + idx * 1000);
          } else if (typeof r[0] === 'string') {
            const parsed = new Date(r[0]);
            if (Number.isFinite(parsed.getTime())) r[0] = parsed;
          }
          return r;
        }).filter(Boolean);

        if (normalized.length === 0) {
          return createErrorResponse('no valid rows after normalization');
        }
        const maxLen = Math.max(lastCol, ...normalized.map(r => r.length));
        const padded = normalized.map(r => {
          const out = r.slice();
          while (out.length < maxLen) out.push('');
          return out;
        });

        const startRow = sheet.getLastRow() + 1;
        sheet.getRange(startRow, 1, padded.length, maxLen).setValues(padded);

        return createSuccessResponse('Rows appended', {
          spreadsheetId: params.spreadsheetId,
          sheetName: params.sheetName,
          appendedCount: padded.length,
          startRow,
          endRow: startRow + padded.length - 1
        });
      } catch (e) {
        return createExceptionResponse(e);
      }
    }

    case 'previewBoard': {
      // Why: 教師がボードを公開する前に「viewer から何が見えるか」を CLI で
      //      確認できる（プライバシー設定通りに匿名化されているか等）。
      { const e = reqStr('userId'); if (e) return e; }
      // getPublishedSheetData は admin/owner 判定のため getBatchedAdminAuth を内部で使う。
      // 本関数は API キー経路（既に admin と同等）なので、targetUserId を渡せば直接呼べる。
      const result = getPublishedSheetData(
        params.classFilter || null,
        params.sortOrder || 'newest',
        false,
        params.userId
      );
      // 大きい data 配列は CLI で扱いにくいので、件数だけ返してサンプル 3 件を見せる
      const trimmed = {
        success: result.success,
        header: result.header,
        sheetName: result.sheetName,
        displaySettings: result.displaySettings,
        axisConfig: result.axisConfig,
        // Why: CLI から profile / formMeta の状態確認をしたいケースが多い。
        //      ペイロードに含めても軽量なので preview にも乗せる。
        formMeta: result.formMeta || null,
        dataCount: Array.isArray(result.data) ? result.data.length : 0,
        // 既定 3 件。 検証等で多めに見たいときは --limit で最大 200 件まで。
        sampleData: Array.isArray(result.data)
          ? result.data.slice(0, Math.max(1, Math.min(Number(params.limit) || 3, 200)))
          : [],
        error: result.error
      };
      return createSuccessResponse('Board preview', trimmed);
    }

    case 'exportBoardData': {
      // 実践報告書 / 授業記録の作成用に、ボード公開済みの全件データを CLI から取得する。
      //   - profileName を渡せば「過去 phase」も読める（getPublishedSheetDataForProfile_ 経由）
      //   - 個人情報保護のため、デフォルトで `name` フィールドを除外する（stripName=false で残す）
      //   - reactions / emailHash / highlight / id / rowIndex は report 用には不要なので削ぎ落とす
      { const e = reqStr('userId'); if (e) return e; }
      const profileName = typeof params.profileName === 'string' && params.profileName ? params.profileName : null;
      const stripName = params.stripName !== false; // default true
      const result = profileName
        ? getPublishedSheetDataForProfile_(params.userId, profileName, params.classFilter || null, params.sortOrder || 'newest')
        : getPublishedSheetData(params.classFilter || null, params.sortOrder || 'newest', false, params.userId);
      const rows = Array.isArray(result.data) ? result.data : [];
      const slim = rows.map(r => __projectBoardRowForExport_(r, { includeName: !stripName }));
      return createSuccessResponse('Board data export', {
        success: result.success,
        header: result.header || '',
        sheetName: result.sheetName || '',
        boardMode: result?.displaySettings?.boardMode || null,
        axisConfig: result.axisConfig || null,
        profile: profileName,
        rowCount: slim.length,
        stripName,
        data: slim,
        error: result.error
      });
    }

    // --- Lessons (lesson archive + workspace) ---
    case 'lesson.create': {
      { const e = reqStr('userId'); if (e) return e; }
      return createLessonDraft(params.userId, params.name, params.template);
    }
    case 'lesson.updateDraft': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      { const e = reqStr('fieldPath'); if (e) return e; }
      return updateLessonDraft(params.userId, params.lessonId, params.fieldPath, params.value, params.expectedEtag);
    }
    case 'lesson.start': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      return startLesson(params.userId, params.lessonId);
    }
    case 'lesson.advance': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      { const e = reqStr('direction'); if (e) return e; }
      return advanceLessonPhase(params.userId, params.lessonId, params.direction, params.targetIndex,
        { switchBoard: params.switchBoard === true });
    }
    case 'lesson.end': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      return endLesson(params.userId, params.lessonId, { switchBoard: params.switchBoard === true });
    }
    case 'lesson.list': {
      { const e = reqStr('userId'); if (e) return e; }
      return listLessons(params.userId);
    }
    case 'lesson.knownClasses': {
      { const e = reqStr('userId'); if (e) return e; }
      return getKnownClassesForUser(params.userId);
    }
    case 'lesson.review': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      return getLessonForReview(params.userId, params.lessonId);
    }
    case 'lesson.closeForms': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      return closeLessonForms(params.userId, params.lessonId);
    }
    case 'lesson.reviewGrid': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      return getLessonReviewGrid(params.userId, params.lessonId);
    }
    case 'lesson.liveAnswers': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      const sinceSig = typeof params.sinceSig === 'string' ? params.sinceSig.slice(0, 64) : '';
      return getLessonLiveAnswers(params.userId, params.lessonId, {
        sinceSig, includeChange: params.includeChange === true, allClasses: params.allClasses === true
      });
    }
    case 'lesson.toggleHighlight': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      { const e = reqStr('sheetName'); if (e) return e; }
      const rowIndex = Number(params.rowIndex);
      if (!Number.isInteger(rowIndex) || rowIndex < 2) {
        return createErrorResponse('rowIndex が不正です', null, { error: 'INVALID_ROW_INDEX' });
      }
      const expectedEmail = typeof params.expectedEmail === 'string' ? params.expectedEmail.slice(0, 254) : '';
      return toggleLessonHighlight(params.userId, params.lessonId, rowIndex, params.sheetName, expectedEmail);
    }
    case 'lesson.toggleHidden': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      { const e = reqStr('sheetName'); if (e) return e; }
      const rowIndex = Number(params.rowIndex);
      if (!Number.isInteger(rowIndex) || rowIndex < 2) {
        return createErrorResponse('rowIndex が不正です', null, { error: 'INVALID_ROW_INDEX' });
      }
      // その行の児童の照合は必須 (☆ と違って省けない): 行がずれたまま別の児童を隠さないためと、
      //   隠した直後の覚え (noteRecentlyHidden_) がメールを鍵にするため。
      { const e = reqStr('expectedEmail'); if (e) return e; }
      const expectedEmail = String(params.expectedEmail).slice(0, 254);
      return toggleLessonHidden_(params.userId, params.lessonId, rowIndex, params.sheetName, expectedEmail);
    }
    case 'lesson.deleteAnswer': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      { const e = reqStr('sheetName'); if (e) return e; }
      { const e = reqStr('expectedTimestamp'); if (e) return e; }
      const rowIndex = Number(params.rowIndex);
      if (!Number.isInteger(rowIndex) || rowIndex < 2) {
        return createErrorResponse('rowIndex が不正です', null, { error: 'INVALID_ROW_INDEX' });
      }
      { const e = reqStr('expectedEmail'); if (e) return e; }
      return deleteLessonAnswer_(params.userId, params.lessonId, rowIndex, params.sheetName,
        String(params.expectedTimestamp).slice(0, 64), String(params.expectedEmail).slice(0, 254));
    }
    case 'board.answers': {
      { const e = reqStr('userId'); if (e) return e; }
      return getBoardAnswersForPanel_(params.userId);
    }
    case 'board.toggleHidden':
    case 'board.deleteAnswer': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('spreadsheetId'); if (e) return e; }
      { const e = reqStr('sheetName'); if (e) return e; }
      // 行の時刻の照合は必須 (行がずれたまま別の回答を隠す・消すのを防ぐ)。
      { const e = reqStr('expectedTimestamp'); if (e) return e; }
      const rowIndex = Number(params.rowIndex);
      if (!Number.isInteger(rowIndex) || rowIndex < 2) {
        return createErrorResponse('rowIndex が不正です', null, { error: 'INVALID_ROW_INDEX' });
      }
      const expectedEmail = typeof params.expectedEmail === 'string' ? params.expectedEmail.slice(0, 254) : '';
      const target = [params.userId, rowIndex, String(params.spreadsheetId).slice(0, 200), String(params.sheetName).slice(0, 200),
        String(params.expectedTimestamp).slice(0, 64)];
      return op === 'board.toggleHidden'
        ? toggleBoardAnswerHidden_(...target, expectedEmail)
        : deleteBoardAnswer_(...target);
    }
    case 'lesson.delete': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      return deleteLesson(params.userId, params.lessonId);
    }
    case 'lesson.duplicate': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      return duplicateLesson(params.userId, params.lessonId, params.options || {});
    }
    case 'lesson.templates': {
      return listLessonTemplates();
    }
    case 'lesson.reopen': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      return reopenLesson(params.userId, params.lessonId);
    }
    case 'lesson.reorderPhases': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      if (!Array.isArray(params.order)) return createErrorResponse('order (配列) が必要です');
      return reorderLessonPhases(params.userId, params.lessonId, params.order);
    }
    case 'lesson.recaptureArchive': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      if (!Number.isInteger(params.phaseIndex)) return createErrorResponse('phaseIndex (整数) が必要です');
      return recaptureLessonArchive(params.userId, params.lessonId, params.phaseIndex);
    }
    // 終わった授業の記録に、元の回答シートのリアクションの数とハイライトを足す (--dryRun で数えるだけ)
    case 'lesson.backfillReactions': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      return __backfillArchiveReactions_(params.userId, params.lessonId, { dryRun: params.dryRun === true || params.dryRun === 'true' });
    }
    // 終わった授業を回答ごと消す (回答シートのタブ・記録の行・授業の行)。--dryRun で数えるだけ
    case 'lesson.purge': {
      { const e = reqStr('userId'); if (e) return e; }
      { const e = reqStr('lessonId'); if (e) return e; }
      { const e = reqStr('confirmName'); if (e) return e; }
      return purgeLessonData_(params.userId, params.lessonId, params.confirmName,
        { dryRun: params.dryRun === true || params.dryRun === 'true' });
    }
    // 共有の本体から先生専用の配置への引っ越し (Migration.js / scripts/migrate-to-single.js)
    case 'migrate.importLesson': {
      { const e = reqObj('lesson'); if (e) return e; }
      return migrateImportLesson_(params.lesson);
    }
    case 'migrate.importConfig': {
      { const e = reqObj('config'); if (e) return e; }
      return migrateImportConfig_(params.config);
    }
    case 'migrate.importLessonAnswers': {
      { const e = reqStr('lessonId'); if (e) return e; }
      { const e = reqStr('sourceSpreadsheetId'); if (e) return e; }
      if (!Array.isArray(params.sheets) || !params.sheets.every(s => isPlainObject(s) && typeof s.sourceSheet === 'string' && Number.isInteger(s.phaseIndex))) {
        return createErrorResponse('sheets ([{ sourceSheet, phaseIndex }]) が必要です');
      }
      if (params.classMap !== undefined && !isPlainObject(params.classMap)) return createErrorResponse('classMap (object) が不正です');
      return migrateImportLessonAnswers_(params);
    }
    default:
      // 検証用の配置にだけ入る入口 (scripts/verify/DevInvoke.js を scripts/deploy-single.js の
      //   extraFiles で足す)。src には定義が無いので、本番では常に Unknown operation になる。
      if (typeof globalThis.__devAdminOperation_ === 'function') {
        const dev = globalThis.__devAdminOperation_(op, params);
        if (dev) return dev;
      }
      return createErrorResponse(`Unknown operation: ${op}`, null, { error: 'UNKNOWN_OPERATION' });
  }
}

// ----- 回答の一覧 (フォームのボード。管理パネルのボード設定タブ) -----
//   ボードの管理モード (歯車) を管理パネルへ移したもの (2026-11-17 のオーナーの決定)。
//   名前とリアクションの数はボード (電子黒板に映る) に出さず、ここで先生だけが見る。
//   使えるのはボードの所有者と管理者だけ (削除の deleteAnswerRow と同じ線引き)。

// 所有者か管理者か。違えば { error }、よければ { user, config }。
function __boardPanelAccess_(userId) {
  const email = getCurrentEmail();
  const user = findUserById_(userId, { requestingUser: email });
  // 持ち主・管理者でない人には findUserById_ が null を返す (厳格な ACL)。どちらも同じ拒否にする。
  if (!user) return { error: createErrorResponse('この操作はボードの持ち主だけができます', null, { error: 'FORBIDDEN' }) };
  if (!sameEmail_(user.userEmail, email) && !isAdministrator(email)) {
    return { error: createErrorResponse('この操作はボードの持ち主だけができます', null, { error: 'FORBIDDEN' }) };
  }
  const cfg = getUserConfig(userId);
  // 設定を読めないときは「つながっていない」と区別して失敗にする (再接続が要るように見せない)。
  if (!cfg || !cfg.success) return { error: createErrorResponse('ボードの設定を読めませんでした。少し待ってからもう一度開いてください') };
  return { user, config: cfg.config || {} };
}

// 一覧が見ていたシートが、いまボードの読むシートか。違えば (授業が始まった・別のフォームにつないだ) 書かない。
//   スプレッドシートも比べる (別のフォームの回答シートもタブ名は「フォームの回答 1」になりやすい)。
function __boardSheetChanged_(config, spreadsheetId, sheetName) {
  return String(spreadsheetId || '') !== String((config && config.spreadsheetId) || '')
    || String(sheetName || '') !== String((config && config.sheetName) || '');
}
function __boardSheetChangedResponse_() {
  return createErrorResponse('SHEET_CHANGED: ボードのシートが切り替わりました。一覧を読み込み直します', null, { error: 'SHEET_CHANGED' });
}

/**
 * 管理パネルの回答一覧。ボードのいまのシートの回答を、名前・リアクションの数・見せないの印つきで返す。
 * 「見せない」にした回答も返す (先生が戻せるように)。cache は使わない (押した直後の状態を見せる)。
 * @returns {Object} { success, data: { connected, sheetName, rows: [{ rowIndex, timestamp, name, email, class, answer, reason, highlight, hidden, reactions: { LIKE, UNDERSTAND, CURIOUS } }] } }
 */
function getBoardAnswersForPanel_(userId) {
  try {
    const access = __boardPanelAccess_(userId);
    if (access.error) return access.error;
    const { user, config } = access;
    if (!config.spreadsheetId || !config.sheetName) {
      return createSuccessResponse('', { connected: false, spreadsheetId: '', sheetName: '', rows: [] });
    }
    const options = { sortBy: 'newest', includeTimestamp: true, adminMode: true, requestingUser: getCurrentEmail() };
    const res = getUserSheetData_(userId, options, user, config);
    if (!res || !res.success) return createErrorResponse((res && res.message) || '回答を読めませんでした');
    const countOf = (r, key) => Number(r && r.reactions && r.reactions[key] && r.reactions[key].count) || 0;
    const rows = (Array.isArray(res.data) ? res.data : []).map((r) => ({
      rowIndex: r.rowIndex,
      timestamp: (Object.prototype.toString.call(r.timestamp) === '[object Date]' && !isNaN(r.timestamp.getTime())) ? r.timestamp.toISOString() : String(r.timestamp || ''),
      name: r.name || '',
      email: r.email || '',
      class: r.class || '',
      answer: r.answer == null ? '' : String(r.answer),
      reason: r.reason == null ? '' : String(r.reason),
      highlight: Boolean(r.highlight),
      hidden: Boolean(r.hidden),
      reactions: { LIKE: countOf(r, 'LIKE'), UNDERSTAND: countOf(r, 'UNDERSTAND'), CURIOUS: countOf(r, 'CURIOUS') }
    }));
    return createSuccessResponse('', { connected: true, spreadsheetId: config.spreadsheetId, sheetName: config.sheetName, rows });
  } catch (error) {
    logError_('getBoardAnswersForPanel_', error);
    return createExceptionResponse(error);
  }
}

/**
 * 回答を「ほかの児童に見せない」にする / 戻す (授業の toggleLessonHidden_ のフォームのボード版)。
 * 行の照合は時刻で行う (フォームの回答はメールを集めないことがある)。
 */
function toggleBoardAnswerHidden_(userId, rowIndex, spreadsheetId, sheetName, expectedTimestamp, expectedEmail) {
  try {
    const access = __boardPanelAccess_(userId);
    if (access.error) return access.error;
    const { config } = access;
    if (__boardSheetChanged_(config, spreadsheetId, sheetName)) return __boardSheetChangedResponse_();
    return toggleAnswerHidden_(userId, rowIndex, {
      expectedSpreadsheetId: config.spreadsheetId,
      expectedSheetName: config.sheetName,
      rowIdentity: { field: 'timestamp', value: expectedTimestamp },
      // 押した直後の覚え (noteRecentlyHidden_) はメールを鍵にする。メールの無い回答は覚えない。
      noteEmail: expectedEmail || ''
    });
  } catch (error) {
    logError_('toggleBoardAnswerHidden_', error);
    return createExceptionResponse(error);
  }
}

/**
 * 回答を 1 つ削除する (授業の deleteLessonAnswer_ のフォームのボード版)。
 * 削除そのものはボードと同じ deleteAnswerRow (行ロック・時刻の照合・cache の無効化) に委ねる。
 */
function deleteBoardAnswer_(userId, rowIndex, spreadsheetId, sheetName, expectedTimestamp) {
  try {
    const access = __boardPanelAccess_(userId);
    if (access.error) return access.error;
    if (__boardSheetChanged_(access.config, spreadsheetId, sheetName)) return __boardSheetChangedResponse_();
    // 照合は時刻 (行ロックの中で deleteAnswerRow がする)。ボードの削除と同じ。
    return deleteAnswerRow(userId, rowIndex, expectedTimestamp);
  } catch (error) {
    logError_('deleteBoardAnswer_', error);
    return createExceptionResponse(error);
  }
}

/**
 * users 行から API レスポンス向けの安全な表現に整形（configJson 文字列をパース）。
 * Why: getUsers は raw 行を返すが、CLI で扱いやすくパース済みオブジェクトに整形。
 */
function redactUserForApi_(user) {
  if (!user || typeof user !== 'object') return user;
  let config = null;
  try {
    config = user.configJson ? JSON.parse(user.configJson) : null;
  } catch (parseErr) {
    // Why: redactUserForApi_ は admin API レスポンスの一部。config parse 失敗は珍しい
    //   が起きると config-derived fields が null になるので、トラブルシュートのために残す。
    console.warn('redactUserForApi_: configJson parse failed', {
      userId: user.userId ? `${String(user.userId).substring(0, 8)}***` : 'N/A',
      error: parseErr.message
    });
  }
  return {
    userId: user.userId,
    userEmail: user.userEmail,
    googleId: user.googleId || null,
    isActive: !!user.isActive,
    createdAt: user.createdAt,
    lastModified: user.lastModified,
    config
  };
}


/**
 * 既存 config に patch を deep-merge して保存する。
 *
 * Why: CLI から `setUserConfig --patch '{"displaySettings":{"boardMode":"numberline"}}'`
 *      で部分更新できるようにするための内部実装。深いマージで他フィールドを保持。
 *
 *      sanitize は saveUserConfig_ が validateAndSanitizeConfig 経由で行うので、
 *      ここでは patch を merge するだけ。許可フィールドはバックエンドの sanitize
 *      関数の allowlist が最終ゲート。
 *
 *      protected fields (userId/userEmail/etag) は明示的に削除。
 */
function applyConfigPatch_(userId, patch, options) {
  if (!userId || typeof userId !== 'string') {
    return createErrorResponse('userId is required');
  }
  // isPublished/publishedAt は publish lifecycle (3 関数) だけが書き換えてよいので patch から除外。
  //   deepMerge_ が cur.config 側の現値を保持するため data-loss なし。最終 backstop は
  //   saveUserConfig_ の __allowPublishStateWrite ガード。
  const PROTECTED = ['userId', 'userEmail', 'googleId', 'createdAt', 'etag', 'isPublished', 'publishedAt'];
  // Clone & strip protected keys top-level
  const safePatch = {};
  for (const k of Object.keys(patch)) {
    if (PROTECTED.includes(k)) continue;
    safePatch[k] = patch[k];
  }

  // Load existing config
  const cur = getUserConfig(userId);
  if (!cur.success) return createErrorResponse(cur.message || 'getUserConfig failed');
  // 破損 config (parse 失敗で default fallback) への patch は復旧可能な原本を default で
  //   上書きしてしまうため中止する。
  if (cur.corrupted) {
    return createErrorResponse('設定データが破損しているため上書きを中止しました。設定の復旧が必要です。');
  }
  const merged = deepMerge_(cur.config || {}, safePatch);
  // options.replaceKeys の項目は混ぜずに丸ごと差し替える (別の回答シートへ切り替えるときの
  //   columnMapping)。Why: 列の割り当ては「その回答シートの列の意味」の組で、前のシートの列
  //   (matrix の numericY など) が残ると、新しいシートの別の列を縦軸として読んでしまう。
  //   CLI の setUserConfig は従来どおり部分更新 (null でその列だけ消す) なので既定では混ぜる。
  ((options && options.replaceKeys) || []).forEach((k) => {
    const v = safePatch[k];
    if (v && typeof v === 'object' && !Array.isArray(v)) merged[k] = { ...v };
  });
  merged.userId = userId;

  // Save through existing sanitizing pipeline (validateAndSanitizeConfig handles everything)
  const saveOptions = options && options.publish ? { isPublish: true } : { isMainConfig: true };
  const result = saveUserConfig_(userId, merged, saveOptions);
  return result;
}

/**
 * Deep merge: target に source を mutate せずマージ。
 * - plain object 同士は再帰
 * - 配列は置換（merge しない）
 * - source の null は target のキーを削除する明示シグナル
 */
function deepMerge_(target, source) {
  if (target === null || typeof target !== 'object' || Array.isArray(target)) {
    return source === undefined ? target : source;
  }
  const out = { ...target };
  for (const k of Object.keys(source)) {
    const v = source[k];
    if (v === null) {
      delete out[k];
    } else if (Array.isArray(v)) {
      out[k] = v.slice();
    } else if (typeof v === 'object') {
      out[k] = deepMerge_(target[k] || {}, v);
    } else {
      out[k] = v;
    }
  }
  return out;
}


