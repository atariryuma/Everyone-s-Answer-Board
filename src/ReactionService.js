/**
 * @fileoverview ReactionService - リアクション (UNDERSTAND/LIKE/CURIOUS) と
 *   ハイライト機能。viewer/editor で権限分離（canActOnTargetBoard_）。
 */

/* global answerSheetStructLockKey_, resolveColumnIndex, emailToShortHash_, boardHashScope_, __getViewerLessonPhase_, getCurrentEmail, findPublishedBoardOwner_, getConfigOrDefault, openSpreadsheet, createErrorResponse, createExceptionResponse, isAdministrator, invalidateSheetHeadersCache_, bumpBoardDataVersion_, isBoardCollaborator_, logError_, sameEmail_, resolveReactionMode */

// TTL は process() (sheet read→modify→write の RMW) の最悪ケースより長く取る。
// 旧値 10s は、 process 内の Sheets API が 429 backoff (最大 ~60s) を踏むと lock が
// 自然失効し、 同 row への並行 write が両方通って read-modify-write が lost する穴があった。
// 35s は通常 process(~200ms-2s)+1 retry を十分カバーしつつ、 6 分で execution が kill
// された場合でも遠からず自動失効する妥協点。
const ROW_LOCK_TTL_SECONDS = 35;
const ROW_LOCK_ACQUIRE_TIMEOUT_MS = 800;  // ScriptLock critical section の最大待機時間 (1 回分)
const ROW_LOCK_ACQUIRE_ATTEMPTS = 3;      // 取れないときの再試行回数 (合計 ~3 秒まで)
const ROW_LOCK_RETRY_SLEEP_MS = 200;

// email identity の正規化 (case-insensitive, trim)。 reaction の membership/removal/add/reacted
//   判定と canonical 保存はすべてこの 1 関数を通すことで「同一投票者」の定義を一致させる
//   (sameEmail_ と同じ規約 / M1)。 別 case の綴りが混入しても二重カウントしない。
function normalizeReactionEmail_(email) {
  return String(email == null ? '' : email).trim().toLowerCase();
}

/**
 * 見出しの右端に列を足す (リアクション 3 種・HIGHLIGHT の初回の用意) ところを、スクリプト全体の lock で包む。
 *   Why: リアクションとハイライトは別々の行 lock のまま、どちらも「1 行目を読み直す → 右端に足す」をする。
 *   同時に起きると同じ列に書いて見出しが 1 つ消えた。列を足すのはボードごとに最初の 1 回だけなので、
 *   ScriptLock を数百 ms 握っても他の処理はほぼ待たない。
 */
function withColumnProvisionLock_(fn) {
  let lock = null;
  let held = false;
  try {
    if (typeof LockService !== 'undefined' && LockService && LockService.getScriptLock) {
      lock = LockService.getScriptLock();
      held = lock.tryLock(5000);
    }
  } catch (_) { lock = null; /* LockService が使えなければ lock なしで進む (読み直しの確認は残る) */ }
  if (lock && !held) throw new Error('いま混み合っています。少し待ってからもう一度押してください');
  try {
    return fn();
  } finally {
    if (lock && held) { try { lock.releaseLock(); } catch (_) { /* ScriptLock は実行終了で必ず解放される */ } }
  }
}

/**
 * row 単位の lock を ScriptCache + 短い ScriptLock critical section で acquire する。
 *
 * 設計:
 *   - ScriptCache を「lock の真の保持者」 にし、 ScriptLock は単に
 *     「cache.get/cache.put をアトミックに実行する」 ためだけに使う
 *   - critical section は ~5-10ms (cache 2 操作のみ) なので、 1000+ req/sec を捌ける
 *   - 旧設計 (process() 内まで ScriptLock 保持) は ~200ms × N で全 board が serialize
 *
 * 戻り値: true で取得成功、 false で同 row 競合 (caller は error response を返す)
 */
function acquireRowLock_(cache, lockKey, actorEmail) {
  // Fast path: cache hit → 既に lock 中なので即 reject (ScriptLock 取得すらしない)
  if (cache.get(lockKey)) return false;

  // ScriptLock の critical section は数 ms だが、30 人が同時に押すと取得待ちが並ぶ。1 回で
  //   諦めると「同じ行の競合」ではないのに「同時リアクション処理中」で落ちる。短く数回試す。
  const lock = LockService.getScriptLock();
  const canSleep = typeof Utilities !== 'undefined' && Utilities && typeof Utilities.sleep === 'function';
  for (let attempt = 0; attempt < ROW_LOCK_ACQUIRE_ATTEMPTS; attempt++) {
    if (lock.tryLock(ROW_LOCK_ACQUIRE_TIMEOUT_MS)) {
      try {
        // ScriptLock 配下で再 check → put のアトミック実行
        if (cache.get(lockKey)) return false;
        // 値は固定文字列。誰が持つかは要らず、空文字 (falsy) が入ると lock が消えたように見える。
        cache.put(lockKey, '1', ROW_LOCK_TTL_SECONDS);
        return true;
      } finally {
        try { lock.releaseLock(); } catch (_) { /* ScriptLock は実行終了で必ず解放される */ }
      }
    }
    if (attempt < ROW_LOCK_ACQUIRE_ATTEMPTS - 1 && canSleep) Utilities.sleep(ROW_LOCK_RETRY_SLEEP_MS);
  }
  // ScriptLock が取れない = 他の critical section と競合し続けた。caller に reject させて retry を促す。
  return false;
}

/**
 * 押した側が送る「行の正体」を、どの列をどう比べるかに解決する。
 *   - { column, value }            : 列番号 (1-based) の文字列一致 (授業モードの email 列など、サーバ内の呼び出し)
 *   - { field: 'email', hash }     : 児童の画面が持つ emailHash (塩入りハッシュ) と、その行の email 列のハッシュを比べる
 *   - { field: 'timestamp', value }: email 列が無いボード用。timestamp 列を時刻として比べる
 *   列が見出しから解決できなければ null (照合しない = 従来どおり A 列の空判定だけ)。
 *   Why 生メールを送らせないか: 児童の画面には他の児童のメールが無い (emailHash だけ)。
 * @returns {{column:number, kind:string, matches:function(*):boolean}|null}
 */
function resolveRowIdentity_(rowIdentity, headers, config) {
  if (!rowIdentity || typeof rowIdentity !== 'object') return null;
  const norm = (v) => String(v === null || v === undefined ? '' : v).trim().toLowerCase();
  if (typeof rowIdentity.column === 'number' && rowIdentity.column >= 1 && rowIdentity.value) {
    return { column: rowIdentity.column, kind: 'column', matches: (actual) => norm(actual) === norm(rowIdentity.value) };
  }
  if (!Array.isArray(headers) || headers.length === 0) return null;
  const mapping = (config && config.columnMapping) || {};
  if (rowIdentity.field === 'email' && typeof rowIdentity.hash === 'string' && rowIdentity.hash) {
    if (typeof resolveColumnIndex !== 'function' || typeof emailToShortHash_ !== 'function') return null;
    const idx = resolveColumnIndex(headers, 'email', mapping).index;
    if (!(idx >= 0)) return null;
    return {
      column: idx + 1, kind: 'emailHash',
      matches: (actual) => {
        const h = emailToShortHash_(String(actual || ''), boardHashScope_(config));
        // 行に email が無い (匿名回答) ときは判定できないので通す
        return !h || h === rowIdentity.hash;
      }
    };
  }
  if (rowIdentity.field === 'timestamp' && rowIdentity.value) {
    const idx = headers.findIndex(h => /^(timestamp|タイムスタンプ)$/i.test(String(h || '').trim()));
    if (!(idx >= 0)) return null;
    const cmp = (v) => {
      if (v === null || v === undefined || v === '') return '';
      if (v instanceof Date) return String(v.getTime());
      const d = new Date(v);
      return isNaN(d.getTime()) ? String(v).trim() : String(d.getTime());
    };
    return { column: idx + 1, kind: 'timestamp', matches: (actual) => cmp(actual) === cmp(rowIdentity.value) };
  }
  return null;
}

// 児童の画面から来た expect は、列番号と値で比べる形 ({ column, value }) を受け付けない。
//   Why: 任意の列 (メール・名前) に値を当て、ROW_CHANGED かどうかで隠れた中身を確かめられる。
//   その形はサーバ内の呼び出し (授業モードのハイライト) だけが使う。
function __clientRowExpect_(expect) {
  if (!expect || typeof expect !== 'object' || !expect.rowIdentity || typeof expect.rowIdentity !== 'object') return expect;
  return Object.assign({}, expect, { rowIdentity: Object.assign({}, expect.rowIdentity, { column: undefined }) });
}

// 見出し行 (1 行目) だけを読む。getDataRange().getValues()[0] はシート全体を読むので、quota が
//   尽きているときほど重い読みを増やしていた。読めなければ [] (呼び出し側が「一時利用不可」にする)。
function readHeaderRowOnly_(sheet) {
  try {
    const lastCol = sheet.getLastColumn();
    if (!(lastCol > 0)) return [];
    const rows = sheet.getRange(1, 1, 1, lastCol).getValues() || [];
    return Array.isArray(rows[0]) ? rows[0] : [];
  } catch (error) {
    console.warn('readHeaderRowOnly_: header read failed:', error && error.message);
    return [];
  }
}

/**
 * 対象ボードに対する操作権限の検証（事前読み込みデータ版）
 *
 * 操作の性質で 2 種類の権限モデルを分離する:
 *   - viewer 操作（addReaction 等）: admin | owner | 公開ボードの閲覧者
 *   - editor 操作（toggleHighlight 等）: admin | owner のみ
 *
 * Why: 以前は両方とも「config.isPublished なら誰でも可」で、
 *      UI 側で highlight-btn を隠しているだけだった。生徒が
 *      google.script.run.toggleHighlight(...) を直接叩くと先生の
 *      ハイライトを自由に切り替えられる security bug を塞ぐ。
 *
 * Perf: isAdmin を options.isAdmin で受け取れるようにして、呼び出し側で
 *       既に計算済みの値を再利用する（isAdministrator のキャッシュヒットでも
 *       関数コール自体を省ける）。
 *
 * @param {string} actorEmail
 * @param {Object} targetUser
 * @param {Object} config
 * @param {Object} [options]
 * @param {boolean} [options.requireEditor=false] editor 権限を要求するか
 * @param {boolean} [options.isAdmin] 呼び出し側が計算済みの isAdmin（省略時は再計算）
 */
function canActOnTargetBoard_(actorEmail, targetUser, config, options = {}) {
  if (!actorEmail || !targetUser) return false;

  const isAdmin = typeof options.isAdmin === 'boolean'
    ? options.isAdmin
    : isAdministrator(actorEmail);
  if (isAdmin) return true;

  if (sameEmail_(targetUser.userEmail, actorEmail)) return true;

  // v2856+: collaborator check は editor 操作 (highlight 等) でのみ実行。
  //   viewer の通常リアクション (requireEditor!==true) では published flag だけで判定。
  //   これで 700 生徒 × polling の hot path で無駄な Drive API trigger を回避。
  if (options.requireEditor === true) {
    return typeof isBoardCollaborator_ === 'function'
      && isBoardCollaborator_(targetUser, actorEmail);
  }

  return Boolean(config && config.isPublished);
}

/**
 * リアクション処理。ヘッダー取得失敗時は graceful degradation
 * （`unavailable` レスポンスを返してリアクション機能だけ一時無効化）。
 * @param {Sheet} sheet
 * @param {number} rowNumber
 * @param {string} reactionType
 * @param {string} actorEmail
 * @param {Array} [preloadedHeaders] - 呼び出し側でキャッシュ済みなら渡す（再取得を回避）
 */
function processReactionDirect_(sheet, rowNumber, reactionType, actorEmail, preloadedHeaders) {
  const reactionTypes = ['UNDERSTAND', 'LIKE', 'CURIOUS'];

  if (!reactionTypes.includes(reactionType)) {
    throw new Error('Invalid reaction type');
  }

  // Why: ヘッダーはセッション中ほぼ変化しないため、呼び出し側がキャッシュしたものを
  //      渡してくれれば sheet.getDataRange().getValues() の全件読取を回避できる。
  //      preloadedHeaders 未指定時は従来通りシートから読む（互換動作）。
  const headers = Array.isArray(preloadedHeaders) && preloadedHeaders.length > 0
    ? preloadedHeaders
    : readHeaderRowOnly_(sheet);

  if (!headers || headers.length === 0) {
    console.warn(`⚠️ processReactionDirect_: Headers unavailable (likely due to API quota). Reaction feature temporarily disabled.`, {
      rowNumber,
      reactionType,
      context: 'graceful-degradation'
    });
    return {
      action: 'unavailable',
      userReaction: null,
      reactions: {
        UNDERSTAND: { count: 0, reacted: false },
        LIKE: { count: 0, reacted: false },
        CURIOUS: { count: 0, reacted: false }
      },
      message: 'リアクション機能が一時的に利用できません。しばらくしてから再度お試しください。'
    };
  }

  // Why (lazy provisioning, 2026-05-14):
  //   旧来は「列が無ければ throw → 教師にデータソース再接続を要求」する UX 破壊フロー。
  //   ログ調査 (12h で 10+ 件の UNDERSTAND not found エラー) で「新規シートに対する初回
  //   リアクションが必ず失敗」が判明。
  //   修正: 不足している reaction 列をその場で append し、headers を更新して処理続行。
  //   side-effect は新規列追加のみ（既存データには触れない）。冪等で何度呼んでも安全。
  const reactionColumns = {};
  let missingTypes = [];

  reactionTypes.forEach(type => {
    const colIndex = headers.findIndex(header => String(header).toUpperCase().trim() === type);
    if (colIndex === -1) {
      missingTypes.push(type);
    } else {
      reactionColumns[type] = colIndex + 1;
    }
  });

  // Why (scope): 「現在の操作に必要な列」だけを provision する。HIGHLIGHT は
  //   processHighlightDirect_ 側で別途 lazy-provision するので、ここでは reaction 3 種のみ。
  //   余計な provisioning は test の sheet._writes 期待値を壊し、生産現場でも不必要な書込み。
  const missingForProvision = missingTypes.slice();

  if (missingForProvision.length > 0) {
    withColumnProvisionLock_(() => {
      // Why fresh header re-read: 呼び出し側 (executeBoardRowOperation_) は preloadedHeaders
      // を 10 分 cache から取得していて、別スレッドが直前に provisioning 済みでも
      // cache が stale だと「missing」と誤判定し、重複列を append してしまう。
      // LockService 取得後にここを通るが、cache 上の headers は別途古いままなので
      // sheet から fresh に読み直して「本当に missing か」を再確認する。
      const freshHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0] || [];
      const reallyMissing = [];
      missingForProvision.forEach(type => {
        const freshIdx = freshHeaders.findIndex(h => String(h).toUpperCase().trim() === type);
        if (freshIdx === -1) {
          reallyMissing.push(type);
        } else {
          // 直前の thread が既に provision 済 → 既存列を使う
          reactionColumns[type] = freshIdx + 1;
          // local headers にも反映 (以降のロジックのため)
          while (headers.length <= freshIdx) headers.push('');
          headers[freshIdx] = type;
        }
      });

      if (reallyMissing.length > 0) {
        console.warn('processReactionDirect: lazy-provisioning reaction columns', {
          reallyMissing,
          currentHeaderCount: freshHeaders.length,
          rowNumber
        });
        try {
          // 既存最終列の右側に append。setValues 1 回で済むよう一括書き込み。
          const startCol = freshHeaders.length + 1;
          sheet.getRange(1, startCol, 1, reallyMissing.length)
               .setValues([reallyMissing]);
          // headers 配列も同期更新（同じ関数内の以降のロジックが反映を見られるように）
          reallyMissing.forEach((name, i) => {
            while (headers.length < startCol + i) headers.push('');
            headers.push(name);
            if (reactionTypes.includes(name)) {
              reactionColumns[name] = startCol + i;
            }
          });
          // ヘッダー cache を invalidate (他の concurrent callers が stale を見ないように)
          if (typeof invalidateSheetHeadersCache_ === 'function') {
            try { invalidateSheetHeadersCache_(sheet.getParent().getId(), sheet.getName()); }
            catch (_) { /* best effort */ }
          }
        } catch (provError) {
          logError_('processReactionDirect.provisioning', provError, { reallyMissing });
          throw new Error(`リアクション列の追加に失敗しました: ${provError.message}`);
        }
      }
    });
    // 不足解消したので missingTypes をクリア
    missingTypes = missingTypes.filter(t => reactionColumns[t] === undefined);
  }

  if (missingTypes.length > 0) {
    // ここに来るのは provisioning 後にも reactionColumns に欠けがある異常ケースのみ
    logError_('processReactionDirect', new Error('missing reaction columns after provisioning'), {
      missingTypes,
      availableHeaders: headers.map(h => String(h || '').trim()).filter(h => h).join(', ')
    });
    throw new Error(`リアクション列「${missingTypes[0]}」の作成に失敗しました。`);
  }

  const columnIndexes = Object.values(reactionColumns);
  const minCol = Math.min(...columnIndexes);
  const maxCol = Math.max(...columnIndexes);
  const [rowData = []] = sheet.getRange(rowNumber, minCol, 1, maxCol - minCol + 1).getValues();

  // Why (v2865 / M1): email identity は case-insensitive。 旧実装は完全一致 (includes/===) で、
  //   stored cell に別 case の綴りが混入すると同一ユーザーを別人扱いし、 (a) count 二重化
  //   (b) 自分の reaction を外せない、 という vote 破損を起こした。 membership/removal/add/reacted
  //   を normalizeReactionEmail_ 経由の比較に統一し、 保存も canonical (小文字) に揃える。
  const normEmail_ = normalizeReactionEmail_;
  const actorNorm = normEmail_(actorEmail);

  const currentReactions = {};
  const updatedReactions = {};
  let userCurrentReaction = null;

  reactionTypes.forEach(type => {
    const col = reactionColumns[type];
    const cellValue = rowData[col - minCol] || '';
    const cellString = String(cellValue);
    const users = cellString && cellString.trim()
      ? cellString.trim().split('|').filter(email => email.trim().length > 0)
      : [];

    currentReactions[type] = users;

    if (users.some(u => normEmail_(u) === actorNorm)) {
      userCurrentReaction = type;
    }
  });

  let action = 'added';
  let newUserReaction = reactionType;

  reactionTypes.forEach(type => {
    updatedReactions[type] = [...currentReactions[type]];
  });

  if (userCurrentReaction === reactionType) {
    // 別 case の重複も含めて actor の全エントリを除去。
    updatedReactions[reactionType] = updatedReactions[reactionType].filter(u => normEmail_(u) !== actorNorm);
    action = 'removed';
    newUserReaction = null;
  } else {
    if (userCurrentReaction) {
      updatedReactions[userCurrentReaction] = updatedReactions[userCurrentReaction].filter(u => normEmail_(u) !== actorNorm);
    }
    if (!updatedReactions[reactionType].some(u => normEmail_(u) === actorNorm)) {
      // canonical (正規化済) で保存し、 以後の case 揺れを断つ。
      updatedReactions[reactionType].push(actorNorm);
    }
  }

  // 変わったセルだけを書く。1 回の切替で変わるのは最大 2 セル (外す + 付ける) なので、
  //   3 列すべてを毎回 PUT していた旧実装 (1 クリック = 3 write) は無駄に quota を使っていた
  //   (30 人が一斉に押すと 90 write/分 = SA の write quota 60/分を超える)。
  //   変わった列が隣り合っていれば 1 回の setValues にまとめる。離れていれば個別に書く
  //   (間の非 reaction 列を read 時点の値で上書きしない)。
  const serialize = (users) => (Array.isArray(users) && users.length > 0
    ? users.filter(email => email && email.trim().length > 0).join('|')
    : '');
  const changed = reactionTypes
    .map(type => ({ col: reactionColumns[type], value: serialize(updatedReactions[type]), before: serialize(currentReactions[type]) }))
    .filter(c => c.value !== c.before)
    .sort((a, b) => a.col - b.col);
  if (changed.length === 2 && changed[1].col === changed[0].col + 1) {
    sheet.getRange(rowNumber, changed[0].col, 1, 2).setValues([[changed[0].value, changed[1].value]]);
  } else {
    changed.forEach(c => { sheet.getRange(rowNumber, c.col).setValue(c.value); });
  }

  const reactions = {};
  reactionTypes.forEach(type => {
    reactions[type] = {
      count: updatedReactions[type].length,
      reacted: updatedReactions[type].some(u => normEmail_(u) === actorNorm)
    };
  });

  return {
    action,
    userReaction: newUserReaction,
    reactions
  };
}

/**
 * ハイライト処理。ヘッダー取得失敗時は graceful degradation。
 * @param {Sheet} sheet
 * @param {number} rowNumber
 * @param {Array} [preloadedHeaders]
 * @param {string} [columnName] - 印を書く列の見出し (既定 'HIGHLIGHT')
 */
function processHighlightDirect_(sheet, rowNumber, preloadedHeaders, columnName) {
  // 印の列の名前。既定は HIGHLIGHT。「ほかの児童に見せない」は同じ作りで HIDDEN 列に書く。
  const flagColumn = columnName || 'HIGHLIGHT';
  const headers = Array.isArray(preloadedHeaders) && preloadedHeaders.length > 0
    ? preloadedHeaders
    : readHeaderRowOnly_(sheet);

  if (!headers || headers.length === 0) {
    console.warn(`⚠️ processHighlightDirect_: Headers unavailable (likely due to API quota). Highlight feature temporarily disabled.`, {
      rowNumber,
      context: 'graceful-degradation'
    });
    // 失敗として投げる。以前は { highlighted:false } を返していて、呼び出し側が success:true +
    //   「ハイライトを解除しました」に包むため、教師の画面では何も起きないのに成功扱いだった。
    throw new Error('ハイライト機能が一時的に利用できません。しばらくしてから再度お試しください。');
  }

  let provisioned = false;

  let highlightColIndex = headers.findIndex(header => String(header).toUpperCase().trim() === flagColumn);

  // Why (lazy provisioning): 旧来は throw して教師にデータソース再接続を強制していたが、
  //   新規ボードで初回 HIGHLIGHT 押下時に必ず失敗する UX 破壊フロー。
  //   processReactionDirect_ と同じ方針で missing column を sheet 末尾に append → 続行。
  if (highlightColIndex === -1) {
    withColumnProvisionLock_(() => {
      if (highlightColIndex === -1) {
        // 10 分 cache の見出しは古いことがある。同時に走ったリアクションが右端に UNDERSTAND/LIKE/CURIOUS
        //   を足した直後だと、同じ列に HIGHLIGHT を書いて見出しを潰す。書く前に 1 行目を読み直す。
        const freshHeaders = readHeaderRowOnly_(sheet);
        if (freshHeaders.length > 0) {
          const freshIdx = freshHeaders.findIndex(h => String(h).toUpperCase().trim() === flagColumn);
          if (freshIdx !== -1) {
            highlightColIndex = freshIdx;
          } else {
            headers.length = 0;
            freshHeaders.forEach(h => headers.push(h));
          }
        }
      }
      if (highlightColIndex === -1) {
        // 新しいボードで初めて ★ を押したときの正常な動き (WARN にしない)。
        console.log('processHighlightDirect: lazy-provisioning ' + flagColumn + ' column', {
          currentHeaderCount: headers.length,
          rowNumber
        });
        try {
          const newCol = headers.length + 1;
          sheet.getRange(1, newCol, 1, 1).setValues([[flagColumn]]);
          headers.push(flagColumn);
          highlightColIndex = newCol - 1;
          provisioned = true;
          if (typeof invalidateSheetHeadersCache_ === 'function') {
            try { invalidateSheetHeadersCache_(sheet.getParent().getId(), sheet.getName()); }
            catch (_) { /* cache 不通は機能的に無害 (10 分で切れる) */ }
          }
        } catch (provError) {
          logError_('processHighlightDirect.provisioning', provError);
          throw new Error(`ハイライト列の追加に失敗しました: ${provError.message}`);
        }
      }
    });
  }

  const highlightCol = highlightColIndex + 1;

  const highlightRange = sheet.getRange(rowNumber, highlightCol, 1, 1);
  // 読めなかった (429 で空配列) なら書かない: 空と見なして TRUE を書くと、意図と逆に倒れうる。
  const currentRow = (highlightRange.getValues() || [])[0];
  if (!currentRow) throw new Error('highlight cell read failed (quota?)');
  const currentValue = currentRow[0] === null || currentRow[0] === undefined ? '' : currentRow[0];
  const isHighlighted = String(currentValue).toUpperCase() === 'TRUE';
  const newValue = isHighlighted ? 'FALSE' : 'TRUE';

  highlightRange.setValues([[newValue]]);

  return {
    highlighted: newValue === 'TRUE',
    // 初回だけ列を作った。画面が「準備できた」ことを知らせるのに使う。
    provisioned
  };
}

/**
 * ヘッダー行から reaction / highlight 列のインデックスを 1 パスで解決する。
 *
 * Why (v2865 / M2): extractReactions/extractHighlight は列位置が batch 中不変なのに行ごとに
 *   headers.findIndex を 4 回 (UNDERSTAND/LIKE/CURIOUS/HIGHLIGHT) 走らせ、 700 row × 700 viewer の
 *   hot path で純粋に無駄だった。 batch の冒頭で 1 度だけ解決し、 各行へ index を渡す。
 *
 * @param {Array} headers
 * @returns {{UNDERSTAND:number, LIKE:number, CURIOUS:number, HIGHLIGHT:number}} 見つからない列は -1
 */
function resolveReactionColumns_(headers) {
  const map = { UNDERSTAND: -1, LIKE: -1, CURIOUS: -1, HIGHLIGHT: -1, HIDDEN: -1 };
  if (!Array.isArray(headers)) return map;
  for (let i = 0; i < headers.length; i++) {
    const h = String(headers[i] == null ? '' : headers[i]).toUpperCase().trim();
    if (h in map && map[h] === -1) map[h] = i;
  }
  return map;
}

/**
 * リアクション情報抽出
 * @param {Array} row - データ行
 * @param {Array} headers - ヘッダー行
 * @param {string} userEmail - ユーザーメール（オプション）
 * @param {Object} [precomputedIndices] - {UNDERSTAND,LIKE,CURIOUS} 列 index。未指定なら header 走査。
 * @returns {Object} リアクション情報
 */
function extractReactions(row, headers, userEmail = null, precomputedIndices = null, opts = null) {
  try {
    const reactions = {
      UNDERSTAND: { count: 0, reacted: false },
      LIKE: { count: 0, reacted: false },
      CURIOUS: { count: 0, reacted: false }
    };

    const reactionTypes = ['UNDERSTAND', 'LIKE', 'CURIOUS'];
    // email identity は case-insensitive (normalizeReactionEmail_ = sameEmail_ と同じ規約 / M1)。
    const viewerNorm = userEmail ? normalizeReactionEmail_(userEmail) : null;
    // includeVoters: 正規化済の投票者一覧を voters に残す (サーバ内の共有 cache 用。wire に載せる前に
    //   applyViewerReactions_ が閲覧者ごとの reacted に変換して落とす)。
    const includeVoters = Boolean(opts && opts.includeVoters);

    reactionTypes.forEach(reactionType => {
      const columnIndex = (precomputedIndices && typeof precomputedIndices[reactionType] === 'number')
        ? precomputedIndices[reactionType]
        : headers.findIndex(header => String(header).toUpperCase().trim() === reactionType);

      if (columnIndex !== -1) {
        const cellValue = row[columnIndex] || '';
        const reactionUsers = cellValue && typeof cellValue === 'string' && cellValue.trim()
          ? cellValue.trim().split('|').filter(email => email.trim().length > 0)
          : [];

        reactions[reactionType] = {
          count: reactionUsers.length,
          reacted: viewerNorm ? reactionUsers.some(u => normalizeReactionEmail_(u) === viewerNorm) : false
        };
        if (includeVoters) reactions[reactionType].voters = reactionUsers.map(normalizeReactionEmail_);
      }
    });

    return reactions;
  } catch (error) {
    console.warn('ReactionService.extractReactions: エラー', error.message);
    return {
      UNDERSTAND: { count: 0, reacted: false },
      LIKE: { count: 0, reacted: false },
      CURIOUS: { count: 0, reacted: false }
    };
  }
}

/**
 * 共有 cache の行 (voters 付き) を、閲覧者 1 人分の reacted に変換して voters を落とす。
 *   Why: ボードの読み結果は viewer 間で共有 cache される。読んだ人基準の reacted をそのまま配ると、
 *   最初に読んだ児童が押した 👍 が 30 人全員の画面で「押した状態」になり、押すと外れる。
 *   voters (メール一覧) はサーバ内だけに留め、wire には count と自分の reacted だけを載せる。
 * @param {Array} rows - 行の配列 (mutate しない。voters を持つ行だけ複製する)
 * @param {string|null} viewerEmail
 * @returns {Array}
 */
function applyViewerReactions_(rows, viewerEmail) {
  if (!Array.isArray(rows)) return rows;
  const viewerNorm = viewerEmail ? normalizeReactionEmail_(viewerEmail) : null;
  const types = ['UNDERSTAND', 'LIKE', 'CURIOUS'];
  return rows.map((item) => {
    if (!item || typeof item !== 'object' || !item.reactions || typeof item.reactions !== 'object') return item;
    let touched = false;
    const reactions = {};
    for (const type of Object.keys(item.reactions)) {
      const r = item.reactions[type];
      if (r && typeof r === 'object' && Array.isArray(r.voters)) {
        touched = true;
        reactions[type] = {
          count: r.voters.length,
          reacted: viewerNorm ? r.voters.indexOf(viewerNorm) !== -1 : false
        };
      } else {
        reactions[type] = r;
      }
    }
    if (!touched) return item;
    for (const type of types) if (!(type in reactions)) reactions[type] = { count: 0, reacted: false };
    return Object.assign({}, item, { reactions });
  });
}

/**
 * ハイライト情報抽出
 * @param {Array} row - データ行
 * @param {Array} headers - ヘッダー行
 * @param {number} [precomputedIndex] - HIGHLIGHT 列 index。未指定なら header 走査。
 * @returns {boolean} ハイライト状態
 */
function extractHighlight(row, headers, precomputedIndex = null) {
  try {
    const columnIndex = (typeof precomputedIndex === 'number')
      ? precomputedIndex
      : headers.findIndex(header => String(header).toUpperCase().trim() === 'HIGHLIGHT');

    if (columnIndex !== -1) {
      const value = String(row[columnIndex] || '').toUpperCase();
      return value === 'TRUE' || value === '1' || value === 'YES';
    }

    return false;
  } catch (error) {
    console.warn('ReactionService.extractHighlight: エラー', error.message);
    return false;
  }
}

/**
 * リアクション送信（マルチテナント対応）。
 * @param {string} targetUserId - ボード所有者の userId
 * @param {number|string} rowIndex - 行番号または 'row_#'
 * @param {string} reactionType
 */
// 授業モード (native の授業が実行中) ではリアクションが存在しない。
//   Why サーバでも止めるか: 画面から消しただけでは、古い画面や直接の呼び出しで書けてしまう。
//   「いいね数で意見の価値が決まる」を避けるのは授業モードの設計なので、権能として守る。
//   判定はフェーズ応答と同じ cache (10 秒) を使うので、投稿ごとの追加 read は無い。
//   判定できないとき (null) は従来どおり通す: 掲示板モードのボードを壊さない。
function __isLessonReactionsOff_(targetUserId) {
  try {
    if (typeof __getViewerLessonPhase_ !== 'function') return false;
    return Boolean(__getViewerLessonPhase_(targetUserId));
  } catch (error) {
    logError_('__isLessonReactionsOff_', error);
    return false;
  }
}

function addReaction(targetUserId, rowIndex, reactionType, expect) {
  if (__isLessonReactionsOff_(targetUserId)) {
    return createErrorResponse('授業中はリアクションを使えません', null, { error: 'LESSON_ACTIVE' });
  }
  return executeBoardRowOperation_({
    targetUserId,
    rowIndex,
    expect: __clientRowExpect_(expect),
    lockKeyPrefix: 'reaction',
    label: 'addReaction',
    openContext: 'reaction_processing',
    concurrentMessage: '同時リアクション処理中です。お待ちください。',
    // リアクションを「使わない」ボード (既定)。画面から消すだけでは古い画面や直接の
    //   呼び出しで書けてしまうので、授業モードと同じくサーバで拒否する。
    rejectIf: (config) => (resolveReactionMode(config.displaySettings) === 'off')
      ? createErrorResponse('このボードではリアクションを使いません', null, { error: 'REACTIONS_OFF' })
      : null,
    process: (sheet, rowNumber, actorEmail, preloadedHeaders) =>
      processReactionDirect_(sheet, rowNumber, reactionType, actorEmail, preloadedHeaders),
    formatSuccess: (result) => ({
      success: true,
      reactions: result.reactions,
      userReaction: result.userReaction,
      action: result.action,
      message: result.action === 'added' ? 'リアクションを追加しました' : 'リアクションを削除しました'
    })
  });
}

/**
 * ハイライト切り替え（マルチテナント対応）。
 * @param {string} targetUserId - ボード所有者の userId
 * @param {number|string} rowIndex - 行番号または 'row_#'
 * @param {Object} [expect] - 押した側が見ていた行の照合 (executeBoardRowOperation_ の expect)
 */
function toggleHighlight(targetUserId, rowIndex, expect) {
  return executeBoardRowOperation_({
    targetUserId,
    rowIndex,
    expect,
    lockKeyPrefix: 'highlight',
    label: 'toggleHighlight',
    openContext: 'highlight_processing',
    concurrentMessage: '同時ハイライト処理中です。お待ちください。',
    // Why: UI で highlight-btn を非エディターに出していないだけでは不十分。
    //      google.script.run を直接呼ばれると生徒がハイライトを操作できるので、
    //      サーバー側で editor 限定のゲートを張る。
    requireEditor: true,
    process: (sheet, rowNumber, _actorEmail, preloadedHeaders) =>
      processHighlightDirect_(sheet, rowNumber, preloadedHeaders),
    formatSuccess: (result) => ({
      success: true,
      highlighted: result.highlighted,
      provisioned: Boolean(result.provisioned),
      message: result.highlighted ? 'ハイライトしました' : 'ハイライトを解除しました'
    })
  });
}

/**
 * 回答を「ほかの児童に見せない」にする / 戻す (管理パネルの回答一覧から)。
 *
 * ハイライトと同じ作り: 回答シートの末尾の HIDDEN 列に TRUE / FALSE を書く (列は初回に足す)。
 * 行ロック・行の正体の照合・ボードの cache の無効化は executeBoardRowOperation_ が行う。
 * 読む側は buildSafePublishedDataResult_ が、本人以外に返す行から外す。回答そのものは消えない。
 * 名前が _ で終わるのは、画面から直接呼ばせないため (入口は dispatchAdminOperation だけ)。
 */
function toggleAnswerHidden_(targetUserId, rowIndex, expect) {
  const res = executeBoardRowOperation_({
    targetUserId,
    rowIndex,
    expect,
    lockKeyPrefix: 'hidden',
    label: 'toggleAnswerHidden_',
    openContext: 'hidden_processing',
    concurrentMessage: '同じ回答を処理中です。お待ちください。',
    requireEditor: true,
    process: (sheet, rowNumber, _actorEmail, preloadedHeaders) =>
      processHighlightDirect_(sheet, rowNumber, preloadedHeaders, 'HIDDEN'),
    formatSuccess: (result) => ({
      success: true,
      hidden: result.highlighted,
      message: result.highlighted ? 'ほかの児童に見えないようにしました' : 'ほかの児童にも見えるように戻しました'
    })
  });
  // 児童の読み込みが直前の結果 (押す前の行) を返す間も外せるよう、押した回答を短い間だけ覚える。
  //   鍵は児童のメール。行を列とメールで照合したとき (授業) はその値、時刻で照合したとき
  //   (フォームのボードの回答一覧) は noteEmail を使う。
  const identity = expect && expect.rowIdentity;
  const email = (expect && expect.noteEmail)
    || (identity && typeof identity.column === 'number' ? identity.value : '');
  const sheetName = expect && expect.expectedSheetName;
  if (res && res.success && email && sheetName && typeof noteRecentlyHidden_ === 'function') {
    noteRecentlyHidden_(targetUserId, sheetName, email, res.hidden === true);
  }
  return res;
}

/**
 * addReaction / toggleHighlight の共通実行フレーム。
 *
 * 1. 認証・ユーザー/設定/権限の検証
 * 2. rowIndex パース
 * 3. Spreadsheet をロック外でオープン（読取のみの重い処理を競合から外す）
 * 4. CacheService による同時実行の早期検出
 * 5. LockService.tryLock → process() → formatSuccess() → finally でロック/キャッシュ解放
 *
 * @param {Object} options
 * @param {string} options.targetUserId - ボード所有者のuserId
 * @param {number|string} options.rowIndex - 行番号または 'row_#' 形式
 * @param {string} options.lockKeyPrefix - キャッシュキーのプレフィックス ('reaction' | 'highlight')
 * @param {string} options.label - ログ/エラー文脈名（'addReaction' | 'toggleHighlight'）
 * @param {string} options.openContext - openSpreadsheet の context 識別子
 * @param {string} options.concurrentMessage - cache ヒット時に返すユーザー向けメッセージ
 * @param {function(sheet, rowNumber, actorEmail): Object} options.process - クリティカルセクション内で実行する処理
 * @param {function(result): Object} options.formatSuccess - process の戻り値から API レスポンスを組み立て
 * @param {boolean} [options.requireEditor] editor 権限を要求する（true: ハイライト等の editor-only 操作）
 * @param {function(config): ?Object} [options.rejectIf] - ボード設定を見て拒否するときにエラーレスポンスを返す
 *   (権限確認の直後・SS を開く前に呼ぶ。null なら続行)
 * @param {Object} [options.expect] - 押した側が見ていた行の照合。どれも省略可。
 *   { expectedSpreadsheetId, expectedSheetName, rowIdentity: { column, value } }
 *   rowIdentity: その行の column 列 (1-based) が value であること (大文字小文字・前後空白は無視)。
 *   Why ここで照合するか: 呼び出し側が別に config を読んで比べると、その後この関数が読む
 *   config との間に隙間ができる。行番号のずれ (削除で繰り上がる) は行ロックの中でしか確かめられない。
 *   Why timestamp でなく識別列か: timestamp は同じ児童の置き直しで変わる (同じ行なのに不一致になる)。
 *   不一致は ROW_CHANGED で返し、書かない (別の回答に付けない)。
 * @returns {Object} API レスポンス
 */
function executeBoardRowOperation_(options) {
  const {
    targetUserId, rowIndex, lockKeyPrefix, label, openContext,
    concurrentMessage, process, formatSuccess, requireEditor
  } = options;
  const expect = options.expect || {};
  const actorEmail = getCurrentEmail();

  try {
    const isAdmin = isAdministrator(actorEmail);
    const preloadedAuth = { email: actorEmail, isAdmin };

    const targetUser = findPublishedBoardOwner_(targetUserId, actorEmail, { preloadedAuth });
    if (!targetUser) return createErrorResponse('Target user not found');

    const config = getConfigOrDefault(targetUserId, targetUser);
    if (!config.spreadsheetId || !config.sheetName) {
      return createErrorResponse('Board configuration incomplete');
    }
    if ((expect.expectedSpreadsheetId && expect.expectedSpreadsheetId !== config.spreadsheetId)
        || (expect.expectedSheetName && expect.expectedSheetName !== config.sheetName)) {
      return createErrorResponse('ROW_CHANGED: ボードの表示が切り替わりました。画面を読み込み直してください');
    }

    if (!canActOnTargetBoard_(actorEmail, targetUser, config, {
      isAdmin,
      requireEditor: requireEditor === true
    })) {
      return createErrorResponse('Access denied to target board');
    }
    // 権限の確認の後に置く: 見られない人にボードの設定 (リアクションを使うか) を返さない。
    if (typeof options.rejectIf === 'function') {
      const rejected = options.rejectIf(config);
      if (rejected) return rejected;
    }

    const rowNumber = typeof rowIndex === 'string'
      ? parseInt(rowIndex.replace('row_', ''), 10)
      : parseInt(rowIndex, 10);
    if (!rowNumber || rowNumber < 2) return createErrorResponse('Invalid row ID');

    // Spreadsheetのオープンとシート取得は読取操作で競合しない。
    // ロック保持時間を最小化するためクリティカルセクション外で実行する。
    const dataAccess = openSpreadsheet(config.spreadsheetId, {
      context: openContext
    });
    if (!dataAccess) return createErrorResponse('Failed to access target spreadsheet');
    const sheet = dataAccess.spreadsheet.getSheetByName(config.sheetName);
    if (!sheet) return createErrorResponse('Target sheet not found');

    // Load sheet headers outside the lock using the cached helper.
    // Why: processReactionDirect_ / processHighlightDirect_ previously called
    //      sheet.getDataRange().getValues() every invocation — that reads the
    //      entire sheet just to get the header row. By resolving headers here
    //      (via getSheetHeaders, 10-minute cache) we pay that cost at most
    //      once per 10 minutes per sheet and keep the critical section lean.
    let preloadedHeaders = null;
    try {
      if (typeof getSheetHeaders === 'function') {
        const info = getSheetHeaders(sheet);
        preloadedHeaders = info && info.headers ? info.headers : null;
      }
    } catch (headerError) {
      // Fall back to process()'s built-in sheet read if the cache helper throws.
      console.warn(`${label}: getSheetHeaders failed, falling back to inline read:`, headerError.message);
    }

    // per-row lock (CAS-style)。 旧設計の `getScriptLock()` 全体 serialize は 700 人 burst で
    // 全 board がスタックする bottleneck。 新設計は:
    //   1) **ScriptLock を短い critical section** (cache check + put のみ ~5ms) で「同 row
    //      のロック取得」 をアトミックに行う
    //   2) 取得後は ScriptLock を **即座に release** し、 process() (~200ms) は lock 外で実行
    //   3) 異なる row 同士は完全並列、 同 row のみシリアライズ
    // 結果: throughput は ~5 req/sec (旧) → ~200 req/sec (新) に向上。
    const lockKey = `${lockKeyPrefix}_${config.spreadsheetId}_${rowNumber}`;
    const cache = CacheService.getScriptCache();

    const acquired = acquireRowLock_(cache, lockKey, actorEmail);
    if (!acquired) return createErrorResponse(concurrentMessage);

    try {
      // 回答の削除 (行が繰り上がる) の最中は書かない。行番号が別の児童の行を指しうる。
      if (typeof answerSheetStructLockKey_ === 'function') {
        let structBusy = false;
        try { structBusy = Boolean(cache.get(answerSheetStructLockKey_(config.spreadsheetId, config.sheetName))); } catch (_) { structBusy = false; /* cache 不通なら確かめずに進む (行の正体の照合は下で行う) */ }
        if (structBusy) {
          return createErrorResponse('いま混み合っています。少し待ってからもう一度押してください', null, { error: 'BUSY', busy: true });
        }
      }
      // Race protection: lock acquire 中に教師が unpublish した可能性がある。 lock 取得後
      // に publish 状態を再確認し、 viewer (= non-admin non-owner) からの write を再度 gate。
      // owner/admin は publish 状態に関わらず編集可能 (canActOnTargetBoard_ と同じ判定基準)。
      if (!isAdmin && !sameEmail_(targetUser.userEmail, actorEmail)) {
        const refreshedUser = findPublishedBoardOwner_(targetUserId, actorEmail, { preloadedAuth });
        if (!refreshedUser) {
          return createErrorResponse('ボードの公開が終了しました');
        }
      }
      // 回答の無い行 (A 列が空) には書かない。
      //   Why: フェーズ切替の直後、ボードには前のシートの行 (例: 77 行) が出たままで、設定は
      //   次のシート (例: 43 行) を指す。そこで押した 👍/★ は 45 行目以降の空行に書かれ、
      //   表から離れた孤立セルになる。以後の追記 (:append) はその孤立セルを「最後のテーブル」
      //   と見なしてその列から積むので、児童の回答がアプリから見えなくなる (2026-09-29)。
      // 読めなかった (429 で空配列が返る) ときは「空行」と混同せず、混雑として断る。
      //   Why: `const [[a]] = []` は TypeError になり、原因が 429 なのに「undefined is not
      //   iterable」として記録されていた (2026-09-30)。
      const anchorRow = (sheet.getRange(rowNumber, 1, 1, 1).getValues() || [])[0];
      if (!anchorRow) {
        console.warn(`${label}: anchor cell read failed (quota?)`, { targetUserId, rowNumber });
        return createErrorResponse('いま混み合っています。少し待ってからもう一度押してください', null, { error: 'BUSY', busy: true });
      }
      const anchorCell = anchorRow[0];
      if (String(anchorCell === null || anchorCell === undefined ? '' : anchorCell).trim() === '') {
        console.warn(`${label}: target row is empty (stale rowIndex?)`, { targetUserId, rowNumber });
        return createErrorResponse('ROW_CHANGED: 対象の回答が見つかりません。画面を読み込み直してください');
      }
      const identity = resolveRowIdentity_(expect.rowIdentity, preloadedHeaders, config);
      if (identity && identity.column >= 1) {
        const identityRow = (sheet.getRange(rowNumber, identity.column, 1, 1).getValues() || [])[0];
        if (!identityRow) {
          console.warn(`${label}: identity cell read failed (quota?)`, { targetUserId, rowNumber });
          return createErrorResponse('いま混み合っています。少し待ってからもう一度押してください', null, { error: 'BUSY', busy: true });
        }
        if (!identity.matches(identityRow[0])) {
          console.warn(`${label}: row identity mismatch (row shifted?)`, { targetUserId, rowNumber, kind: identity.kind });
          return createErrorResponse('ROW_CHANGED: 対象の回答が変わりました。画面を読み込み直してください', null, { error: 'ROW_CHANGED' });
        }
      }
      const result = process(sheet, rowNumber, actorEmail, preloadedHeaders);
      // board data cache を即時 stale 化 (viewer の次 polling で fresh fetch)。
      if (typeof bumpBoardDataVersion_ === 'function') {
        try {
          bumpBoardDataVersion_(targetUserId);
        } catch (cacheErr) {
          // 黙って落とさない: cache version を上げ損ねると、他の児童のボードに
          //   古い分布が最大 12 秒残る。症状 (反映されない) だけが出て原因が
          //   追えなくなるので、必ず痕跡を残す。処理自体は続行してよい。
          console.warn('bumpBoardDataVersion_ failed (board may be stale up to 12s):',
            cacheErr && cacheErr.message);
        }
      }
      return formatSuccess(result);
    } finally {
      try { cache.remove(lockKey); } catch (e) { console.warn(`${label}: Cache cleanup failed:`, e.message); }
    }
  } catch (error) {
    logError_(label, error);
    return createExceptionResponse(error);
  }
}
