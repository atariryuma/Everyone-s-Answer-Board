/**
 * @fileoverview DataService - スプレッドシートデータの取得・フィルタ・整形、
 *   シート寸法/ヘッダー取得（キャッシュ付き）、適応型バッチ読込。
 */

/* global acquireCacheLock_, releaseCacheLock_, answerSheetStructLockKey_, createErrorResponse, formatTimestamp, getQuestionText_, findUserById_, openSpreadsheet, getUserConfig, getConfigOrDefault, normalizeHeader, CACHE_DURATION, getCurrentEmail, isAdministrator, resolveColumnIndex, extractReactions, extractHighlight, createDataServiceErrorResponse, logError_, sameEmail_, bumpBoardDataVersion_, sheetsApiBackoffMs_ */

// 回答の削除で「行の並び」lock を取ったあと、lock を確かめる直前に書き始めていた処理
//   (授業の投稿の書き換え・リアクション) が書き終わるのを待つ時間。
const STRUCT_LOCK_SETTLE_MS = 1500;

/**
 * ユーザーのスプレッドシートデータ取得
 * @param {string} userId - ユーザーID
 * @param {Object} [options] - 取得オプション
 * @param {Object} [preloadedUser] - 既に取得済みの user (batch 呼び出しで重複 lookup を防ぐ)
 * @param {Object} [preloadedConfig] - 既に取得済みの config
 * @returns {Object} レスポンスオブジェクト
 */
function getUserSheetData_(userId, options = {}, preloadedUser = null, preloadedConfig = null) {
  const startTime = Date.now();

  let user = null;
  let config = null;

  try {

    user = preloadedUser || findUserById_(userId, { requestingUser: getCurrentEmail() });
    if (!user) {
      logError_('DataService.getUserSheetData', new Error('ユーザーが見つかりません'), { userId });
      return {
        success: false,
        message: 'ユーザーが見つかりません',
        data: [],
        header: '',
        sheetName: ''
      };
    }

    if (preloadedConfig) {
      config = preloadedConfig;
    } else {
      config = getConfigOrDefault(userId);
    }

    if (!config.spreadsheetId) {
      console.warn('[WARN] DataService.getUserSheetData_: Spreadsheet ID not configured', { userId });
      return {
        success: false,
        message: 'スプレッドシートが設定されていません',
        data: [],
        header: '',
        sheetName: ''
      };
    }

    const result = fetchSpreadsheetData_(config, options);

    if (result.success) {
      const preloadedHeaders = result.headers;
      const questionText = getQuestionText_(config, { targetUserEmail: user.userEmail }, preloadedHeaders);

      return {
        ...result,
        header: questionText || result.sheetName || '回答一覧',
        showDetails: config.showDetails !== false // デフォルトはtrue
      };
    }

    return result;
  } catch (error) {
    // Why: 失敗時の ERROR ログはここに集約する。下層は WARN or silent に降格済み。
    const executionTime = Date.now() - startTime;
    logError_('DataService.getUserSheetData', error, {
      userId,
      executionTime: `${executionTime}ms`,
      spreadsheetId: config?.spreadsheetId || 'undefined',
      sheetName: config?.sheetName || 'undefined',
      userEmail: user?.userEmail || 'undefined'
    });
    return createDataServiceErrorResponse(`データ取得エラー: ${error.message}`);
  }
}

/** Returns the index of the timestamp column, or -1 if not found. */
function resolveTimestampIndex(headers) {
  if (!Array.isArray(headers)) return -1;
  for (let i = 0; i < headers.length; i++) {
    const header = headers[i];
    if (!header || typeof header !== 'string') continue;
    const normalized = normalizeHeader(header);
    if (normalized.includes('タイムスタンプ') ||
        normalized.includes('timestamp') ||
        normalized.includes('日時') ||
        normalized.includes('日付')) {
      return i;
    }
  }
  return -1;
}

/**
 * config からスプレッドシートを開いて該当シートを返す。
 * @param {Object} config
 * @returns {{sheet:Sheet, spreadsheet:Spreadsheet}}
 */
function connectToSpreadsheetSheet_(config) {
  const dataAccess = openSpreadsheet(config.spreadsheetId, { context: 'connectToSpreadsheetSheet' });

  if (!dataAccess || !dataAccess.spreadsheet) {
    // Why: openSpreadsheet が既に WARN ログを出しているので二重ログしない。
    //      ここでは throw だけ行い、最上位（getUserSheetData_）の catch で
    //      1 行にまとめて ERROR ログを出す。
    throw new Error(`スプレッドシートアクセスに失敗しました: ${config.spreadsheetId}`);
  }

  const {spreadsheet} = dataAccess;
  const sheet = spreadsheet.getSheetByName(config.sheetName);

  if (!sheet) {
    const sheetName = config && config.sheetName ? config.sheetName : '不明';
    throw new Error(`シート '${sheetName}' が見つかりません`);
  }

  return { sheet, spreadsheet };
}

/**
 * ヘッダー情報取得（20分キャッシュ。新規投稿の即時反映は行数側 (`getSheetRowCount`) が担う）。
 * @param {Sheet} sheet
 * @returns {{lastCol:number, headers:Array}}
 */
function getSheetHeaders(sheet) {
  const spreadsheetId = sheet.getParent ? sheet.getParent().getId() : 'unknown';
  const sheetName = sheet.getName();
  const cacheKey = `sheet_headers_${spreadsheetId}_${sheetName}`;
  const cache = CacheService.getScriptCache();

  const cached = cache.get(cacheKey);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (parseError) {
      console.warn('getSheetHeaders: Cache parse failed, fetching fresh data');
    }
  }

  // Why: キャッシュミス時に sheet.getDataRange().getValues() で全件読むのは無駄。
  //      ヘッダ行は常に1行目の1..lastColumn なので、そこだけ取得する。
  //      getLastColumn() は寸法だけのメタ読みで安価。1000行のシートで数百ms削減。
  const lastCol = sheet.getLastColumn();
  const headers = lastCol > 0
    ? (sheet.getRange(1, 1, 1, lastCol).getValues()[0] || [])
    : [];

  const info = { lastCol, headers };

  // 空の見出しは cache しない。回答シートは必ず見出し行を持つので、空 = 読み込み失敗 (429 等)。
  //   cache すると、その間そのシートを見る全員のボードが長時間崩れる。
  if (headers.length > 0) {
    try {
      cache.put(cacheKey, JSON.stringify(info), CACHE_DURATION.DATABASE_LONG);
    } catch (cacheError) {
      console.warn('getSheetHeaders: Cache write failed:', cacheError.message);
    }
  }

  return info;
}

/**
 * ヘッダーキャッシュを明示的に無効化
 * 列追加・削除・リネーム後に呼び出し、次回リアクション処理等で最新ヘッダーを強制取得させる。
 * Why: getSheetHeadersは10分キャッシュするため、列セットアップ直後に新しい列が見えず
 *      「リアクション列が見つかりません」エラーが発生するのを防ぐ。
 */
function invalidateSheetHeadersCache_(spreadsheetId, sheetName) {
  if (!spreadsheetId || !sheetName) return;
  try {
    const cacheKey = `sheet_headers_${spreadsheetId}_${sheetName}`;
    CacheService.getScriptCache().remove(cacheKey);
  } catch (error) {
    console.warn('invalidateSheetHeadersCache: Cache remove failed:', error.message);
  }
}

function sheetRowCountCacheKey_(spreadsheetId, sheetName) {
  return `sheet_rows_${spreadsheetId}_${sheetName}`;
}

/**
 * 行数キャッシュを明示的に無効化 (行を削除した直後に呼ぶ)。
 * Why: 30 秒の行数 cache が残ると、削除直後の再読込が消えた行まで読みにいく。
 */
function invalidateSheetRowCountCache_(spreadsheetId, sheetName) {
  if (!spreadsheetId || !sheetName) return;
  try {
    CacheService.getScriptCache().remove(sheetRowCountCacheKey_(spreadsheetId, sheetName));
  } catch (error) {
    console.warn('invalidateSheetRowCountCache: Cache remove failed:', error.message);
  }
}

/**
 * シート行数取得（30秒キャッシュ — 新規フォーム投稿を即時反映するため短期）。
 * @param {Sheet} sheet
 * @returns {number} lastRow
 */
function getSheetRowCount(sheet) {
  const spreadsheetId = sheet.getParent ? sheet.getParent().getId() : 'unknown';
  const sheetName = sheet.getName();
  const cacheKey = sheetRowCountCacheKey_(spreadsheetId, sheetName);
  const cache = CacheService.getScriptCache();

  const cached = cache.get(cacheKey);
  if (cached) {
    try {
      const parsed = parseInt(cached, 10);
      if (!isNaN(parsed)) {
        return parsed;
      }
    } catch (parseError) {
      console.warn('getSheetRowCount: Cache parse failed, fetching fresh data');
    }
  }

  const lastRow = sheet.getLastRow();

  try {
    cache.put(cacheKey, String(lastRow), CACHE_DURATION.FORM_DATA);
  } catch (cacheError) {
    console.warn('getSheetRowCount: Cache write failed:', cacheError.message);
  }

  return lastRow;
}

/**
 * シート情報を一括取得（寸法 + ヘッダー）。ヘッダーは長期、行数は短期キャッシュ。
 * @param {Sheet} sheet
 * @returns {{lastRow:number, lastCol:number, headers:Array}}
 */
function getSheetInfo(sheet) {
  const headersInfo = getSheetHeaders(sheet);
  const lastRow = getSheetRowCount(sheet);
  return { lastRow, lastCol: headersInfo.lastCol, headers: headersInfo.headers };
}

// 1 回の読みで扱う行数の上限。values API は 1 応答で数千行を返せる (100KB の cache 上限は
//   saveToCacheWithSizeCheck_ が別途守る)。
const SINGLE_READ_MAX_ROWS = 2000;

// 読みの分割方針 (429 対策)。
//   Why 正常時は 1 回で全行か: バッチは「1 バッチ = 1 API 呼び出し」なので、100 行ずつに
//   分けると読み取り回数が行数 / 100 倍に膨らむ。授業モードの回答シートは作成時の既定
//   グリッド 1000 行が空のまま残るため、回答 1 件でも 10 回読んでいた (30 人同時で
//   quota 300 read/分を一撃で超える)。values API は空行を返さないので 1 回で十分。
//   429 を踏んだときだけ小さく分けて、どこまで読めたかを保てるようにする。
function getAdaptiveBatchSize(consecutiveErrors, totalDataRows) {
  if (consecutiveErrors === 0) {
    const n = Number(totalDataRows);
    return (Number.isFinite(n) && n > 0) ? Math.min(n, SINGLE_READ_MAX_ROWS) : 100;
  }
  if (consecutiveErrors === 1) return 100;
  return 50;
}

/**
 * バッチでシート行を読み出し、フィルタ・整形して返す。
 * 適応型バッチサイズで API quota 制限に追従。
 * @param {Sheet} sheet
 * @param {Array} headers
 * @param {number} lastRow
 * @param {number} lastCol
 * @param {Object} config
 * @param {Object} options
 * @param {Object} user
 * @param {number} startTime
 */
/**
 * @param {Object} ctx - {sheet, headers, lastRow, lastCol, config, options, startTime}
 */
function processBatchData_(ctx) {
  const { sheet, headers, lastRow, lastCol, config, options, startTime } = ctx;
  const MAX_EXECUTION_TIME = 20000;
  const MAX_CONSECUTIVE_ERRORS = 3;

  let processedData = [];
  let processedCount = 0;
  const totalDataRows = lastRow - 1;
  let consecutiveErrors = 0;

  // Headers don't change mid-batch, so resolve column indices once here
  // rather than per-row (resolveColumnIndex runs a full header scan on misses).
  const columnMapping = config.columnMapping || {};
  // Why: numericX/Y はパターン検出がない（教師が手動 or 列の推定 inferColumnRoles で選ぶ）。
  //      columnMapping に明示インデックスがあるときだけ取り込む。-1 のとき item は null を入れる。
  const fieldIndices = {
    answer: resolveColumnIndex(headers, 'answer', columnMapping).index,
    reason: resolveColumnIndex(headers, 'reason', columnMapping).index,
    class: resolveColumnIndex(headers, 'class', columnMapping).index,
    name: resolveColumnIndex(headers, 'name', columnMapping).index,
    email: resolveColumnIndex(headers, 'email', columnMapping).index,
    numericX: (typeof columnMapping.numericX === 'number' && columnMapping.numericX >= 0 && columnMapping.numericX < headers.length) ? columnMapping.numericX : -1,
    numericY: (typeof columnMapping.numericY === 'number' && columnMapping.numericY >= 0 && columnMapping.numericY < headers.length) ? columnMapping.numericY : -1
  };
  const tsIndex = resolveTimestampIndex(headers);
  // reaction/highlight 列も batch 中不変。 1 度だけ解決して全行へ渡す (M2)。 typeof guard は
  //   GAS single-file test load 時に ReactionService 未読込でも落ちないように (extract* は別途 stub)。
  const reactionIndices = (typeof resolveReactionColumns_ === 'function')
    ? resolveReactionColumns_(headers)
    : null;

  // 読めずに飛ばした行があれば呼び出し側へ伝える (ctx.readFailures)。
  //   「回答 0 件 / 一部欠け」を成功として cache すると、児童 30 人のボードが最大 60 秒
  //   空のまま止まる (2026-10 監査)。
  ctx.readFailures = 0;
  ctx.truncated = false;

  for (let startRow = 2; startRow <= lastRow; ) {
    const currentBatchSize = getAdaptiveBatchSize(consecutiveErrors, totalDataRows);
    const endRow = Math.min(startRow + currentBatchSize - 1, lastRow);
    const batchSize = endRow - startRow + 1;

    try {
      const batchRows = sheet.getRange(startRow, 1, batchSize, lastCol).getValues();
      const batchProcessed = processRawDataBatch({
        batchRows, headers, options,
        startOffset: startRow - 2,
        fieldIndices, tsIndex, reactionIndices
      });

      // push(...batchProcessed) は in-place で O(n)。concat は新 array を毎回作るので O(n²)。
      for (let i = 0; i < batchProcessed.length; i++) processedData.push(batchProcessed[i]);
      processedCount += batchSize;

      consecutiveErrors = 0;
      startRow += batchSize;

    } catch (batchError) {
      consecutiveErrors++;
      // batchError から message 文字列を取り出す。これを忘れると catch 自身が
      // ReferenceError を投げ、429 backoff / 永続エラースキップが一切動かなくなる。
      const errorMessage = batchError && batchError.message ? batchError.message : String(batchError);
      const isQuota = errorMessage.includes('429') || errorMessage.includes('Quota exceeded')
        || errorMessage.includes('quota') || errorMessage.includes('too many times');
      if (isQuota) {
        // quota は一時的な混雑で原因は明らか。ERROR で積まない (WARN に落として痕跡は残す)。
        console.warn('DataService.processBatchData_: read throttled', { startRow, endRow, consecutiveErrors, errorMessage });
      } else {
        logError_('DataService.processBatchData', batchError, {
          startRow,
          endRow,
          consecutiveErrors,
          nextBatchSize: getAdaptiveBatchSize(consecutiveErrors, totalDataRows)
        });
      }

      if (isQuota) {
        // 一時的な上限なので、Google が推奨する式 (2^n 秒 + 1 秒以内の乱数) で待つ。
        const backoffMs = (typeof sheetsApiBackoffMs_ === 'function')
          ? sheetsApiBackoffMs_(consecutiveErrors - 1, 8000)
          : Math.min(1000 * Math.pow(2, consecutiveErrors), 8000);
        // Why: sleep 込みで予算超過するなら、sleep すること自体がリソース浪費。
        //      30 人同時ポーリング時、全員が 14s ブロックして script-runtime quota を圧迫する問題を防ぐ。
        if (Date.now() - startTime + backoffMs > MAX_EXECUTION_TIME) {
          console.warn('⚠️ API quota exceeded, skipping backoff (would exceed budget)');
          break;
        }
        console.warn(`⚠️ API quota exceeded, backing off ${backoffMs}ms (errors: ${consecutiveErrors})`);
        Utilities.sleep(backoffMs);
      }

      const isPermanent = errorMessage.includes('not found') || errorMessage.includes('out of range');
      if (isPermanent || consecutiveErrors >= MAX_CONSECUTIVE_ERRORS) {
        console.warn(`⚠️ バッチスキップ: 行${startRow}-${endRow}（${isPermanent ? '永続エラー' : consecutiveErrors + '回連続エラー'}）`);
        ctx.readFailures++;
        startRow += batchSize;
      }
    }

    // Why: 時間チェックはバッチ試行の「後」に置く。以前は先頭に置いていたため、
    //      setup（openSpreadsheet / getSheetInfo）に時間が取られると 1 行も処理せず
    //      success:true, data:[] を返して「回答が 0 件」と誤表示していた。
    //      少なくとも 1 バッチは必ず試行する。
    //
    // Why (WARN 抑制): 全行処理済みで時間超過の場合は「中断」ではなく「完走後の時間超過」。
    //      processedCount >= totalDataRows なら break するが WARN は出さない。
    //      旧版は 42/42 完了時にも WARN を吐いて false-positive アラート扱いされていた。
    if (Date.now() - startTime > MAX_EXECUTION_TIME) {
      if (processedCount < totalDataRows) {
        console.warn('DataService.processBatchData_: 実行時間制限のため処理を中断', {
          processedRows: processedCount,
          totalRows: totalDataRows
        });
        ctx.truncated = true;
      }
      break;
    }
  }

  // Why: applySortAndLimit は sortBy と limit を独立に適用する。以前はここで
  //      `if (options.sortBy)` でガードしていたため、limit 単体を渡す caller が
  //      silently 無視されていた。limit も sortBy も未指定なら関数内で no-op。
  if (options.sortBy || options.limit) {
    processedData = applySortAndLimit(processedData, {
      sortBy: options.sortBy,
      limit: options.limit
    });
  }

  return processedData;
}

/**
 * config に従ってシートを開き、フィルタ・整形済みのデータ配列を返す。
 * @param {Object} config
 * @param {Object} options
 */
function fetchSpreadsheetData_(config, options = {}) {
  const startTime = Date.now();

  const { sheet } = connectToSpreadsheetSheet_(config);
  const { lastRow, lastCol, headers } = getSheetInfo(sheet);
  // 見出しが読めていない (429 で [] / 寸法の既定値だけ) なら、このボードを「空」と判定できない。
  //   回答シートは必ず見出し行を持つ (Form / 授業の両方が作る) ので、空の見出し = 読み込み失敗。
  //   BUSY (success:false) を返して cache させない。失敗は 8 秒覚えられ、児童は次の poll で読み直す。
  if (!Array.isArray(headers) || headers.length === 0) {
    console.warn('DataService.fetchSpreadsheetData_: headers unavailable (quota?)', { sheetName: config.sheetName });
    return busySheetDataResult_(config.sheetName);
  }
  const ctx = { sheet, headers, lastRow, lastCol, config, options, startTime };
  const processedData = processBatchData_(ctx);

  // 読めずに飛ばした範囲がある結果は「このボードの中身」ではない。成功として返すと cache に
  //   乗って全員に配られる。混雑として返し、次の poll で読み直させる。
  if (ctx.readFailures > 0) {
    console.warn('DataService.fetchSpreadsheetData_: partial read (skipped batches), returning BUSY', {
      sheetName: config.sheetName, readFailures: ctx.readFailures, rows: processedData.length
    });
    return busySheetDataResult_(config.sheetName);
  }

  return {
    success: true,
    data: processedData,
    headers,
    sheetName: config.sheetName,
    // 時間切れで途中までしか読めていない結果。cache しない (withBoardDataCache_ が見る)。
    ...(ctx.truncated ? { partial: true } : {})
  };
}

// 「読めなかった」結果。success:false + busy:true で、受け手 (DataApis / page.js) は失敗でなく
//   混雑として扱い、いまの表示を保って次の poll で読み直す。
function busySheetDataResult_(sheetName) {
  return createErrorResponse('いま混み合っています。数秒後にもう一度読み込みます', [],
    { error: 'BUSY', busy: true, headers: [], sheetName: sheetName || '', header: '' });
}

/**
 * バッチ処理用データ変換（メモリ効率重視）。
 * @param {Object} ctx - {batchRows, headers, options, startOffset, fieldIndices, tsIndex, reactionIndices}
 * @returns {Array} 処理済みバッチデータ
 */
function processRawDataBatch(ctx) {
  const { batchRows, headers, options, startOffset, fieldIndices, tsIndex, reactionIndices } = ctx;
  try {
    const processedBatch = [];
    // Normalize empty/missing cells to null to match the prior
    // extractFieldValueUnified contract (empty strings → value:null).
    const getCell = (row, idx) => {
      if (idx < 0 || idx >= row.length) return null;
      const v = row[idx];
      if (v === null || v === undefined) return null;
      if (typeof v === 'string' && v.trim() === '') return null;
      return v;
    };

    const viewerEmail = getCurrentEmail();

    batchRows.forEach((row, batchIndex) => {
      try {
        const globalIndex = startOffset + batchIndex;

        const answerValue = getCell(row, fieldIndices.answer);
        const reasonValue = getCell(row, fieldIndices.reason);
        const classValue = getCell(row, fieldIndices.class);
        const nameValue = getCell(row, fieldIndices.name);
        const emailValue = getCell(row, fieldIndices.email);

        // Why: numericX/Y は Forms「線形尺度」を想定。整数として正規化、
        //      非数値や空欄は null（描画側で除外判定に使う）。
        const toScaleNumber = (raw) => {
          if (raw === null || raw === undefined || raw === '') return null;
          const n = typeof raw === 'number' ? raw : Number(String(raw).trim());
          return Number.isFinite(n) ? n : null;
        };
        const numericXValue = fieldIndices.numericX >= 0 ? toScaleNumber(row[fieldIndices.numericX]) : null;
        const numericYValue = fieldIndices.numericY >= 0 ? toScaleNumber(row[fieldIndices.numericY]) : null;

        const tsValue = tsIndex >= 0 && tsIndex < row.length ? (row[tsIndex] || '') : '';

        const item = {
          id: `row_${globalIndex + 2}`,
          rowIndex: globalIndex + 2,
          timestamp: tsValue,
          email: emailValue || '',

          answer: answerValue || '',
          opinion: answerValue || '',
          reason: reasonValue || '',
          class: classValue || '',
          name: nameValue || '',
          numericX: numericXValue,
          numericY: numericYValue,

          formattedTimestamp: formatTimestamp(tsValue),
          isEmpty: isEmptyRow(row),

          // reacted は読んだ人 (viewerEmail) 基準。この結果は viewer 間で共有 cache されるので、
          //   API 層 (buildSafePublishedDataResult_) が voters から閲覧者ごとに reacted を付け直し、
          //   voters は wire に載せる前に落とす。付け直さないと最初に読んだ児童の 👍 が全員に出る。
          reactions: extractReactions(row, headers, viewerEmail, reactionIndices, { includeVoters: true }),
          highlight: extractHighlight(row, headers, reactionIndices ? reactionIndices.HIGHLIGHT : null),
          // 「ほかの児童に見せない」の印 (HIDDEN 列。無ければ false)。行を外すのは API 層
          //   (buildSafePublishedDataResult_) で、閲覧者ごとに決める。ここでは印を運ぶだけ。
          hidden: extractHighlight(row, headers, reactionIndices ? reactionIndices.HIDDEN : null)
        };

        // Why: answer/reason は board モードの必須コンテンツ。両方空ならスキップ。
        //      ただし numericX/Y が入っているならビジュアル化対象として残す
        //      （Forms 線形尺度のみで自由記述なし、もありうる）。
        const hasNumeric = numericXValue !== null || numericYValue !== null;
        if (!answerValue && !reasonValue && !hasNumeric) {
          return;
        }

        if (options.includeTimestamp === false) {
          delete item.timestamp;
          delete item.formattedTimestamp;
        }

        if (shouldIncludeRow(item, options)) {
          processedBatch.push(item);
        }
      } catch (rowError) {
        console.warn('DataService.processRawDataBatch: 行処理エラー', {
          batchIndex,
          globalIndex: startOffset + batchIndex,
          error: rowError.message
        });
      }
    });

    return processedBatch;
  } catch (error) {
    logError_('DataService.processRawDataBatch', error);
    return [];
  }
}

/**
 * 空行判定（null安全）
 * @param {Array} row - データ行
 * @returns {boolean} 空行かどうか
 */
function isEmptyRow(row) {
  if (!row || !Array.isArray(row) || row.length === 0) {
    return true;
  }

  return row.every(cell => {
    if (cell === null || cell === undefined) {
      return true;
    }
    const cellStr = String(cell).trim();
    return cellStr === '';
  });
}

// 行フィルタリング判定
function shouldIncludeRow(item, options = {}) {
  try {
    if (options.excludeEmpty !== false && item.isEmpty) {
      return false;
    }

    if (options.requireAnswer !== false) {
      const answerStr = item.answer ? String(item.answer).trim() : '';
      if (!answerStr) {
        return false;
      }
    }

    if ((options.dateFrom || options.dateTo) && item.timestamp) {
      const itemDate = new Date(item.timestamp);
      if (options.dateFrom && itemDate < new Date(options.dateFrom)) {
        return false;
      }
      if (options.dateTo && itemDate > new Date(options.dateTo)) {
        return false;
      }
    }

    if (options.classFilter && item.class !== options.classFilter) {
      return false;
    }

    return true;
  } catch (error) {
    console.warn('DataService.shouldIncludeRow: フィルタリングエラー', error.message);
    return true; // エラー時は含める
  }
}

/**
 * ソート・制限適用
 * @param {Array} data - データ配列
 * @param {Object} options - ソートオプション
 * @returns {Array} ソート済みデータ
 */
function applySortAndLimit(data, options = {}) {
  try {
    let sortedData = [...data];

    if (options.sortBy) {
      switch (options.sortBy) {
        case 'timestamp':
        case 'newest':
          sortedData.sort((a, b) => new Date(b.timestamp || 0) - new Date(a.timestamp || 0));
          break;
        case 'oldest':
          sortedData.sort((a, b) => new Date(a.timestamp || 0) - new Date(b.timestamp || 0));
          break;
        case 'class':
          sortedData.sort((a, b) => (a.class || '').localeCompare(b.class || ''));
          break;
        case 'name':
          sortedData.sort((a, b) => (a.name || '').localeCompare(b.name || ''));
          break;
        case 'score': {
          // Why: ハイライト＞リアクション合計数＞新着 の優先順位。スコアを事前計算
          //      しないと比較のたびに再計算され O(n log n) 回走ってしまう。
          const scored = sortedData.map((item) => {
            const r = item.reactions;
            return {
              item,
              highlight: item.highlight ? 1 : 0,
              score: (r?.LIKE?.count || 0) + (r?.UNDERSTAND?.count || 0) + (r?.CURIOUS?.count || 0),
              ts: new Date(item.timestamp || 0).getTime(),
            };
          });
          scored.sort((a, b) => (b.highlight - a.highlight) || (b.score - a.score) || (b.ts - a.ts));
          sortedData = scored.map((x) => x.item);
          break;
        }
        default:
          sortedData.sort((a, b) => new Date(b.timestamp || 0) - new Date(a.timestamp || 0));
      }
    }

    if (options.limit && typeof options.limit === 'number' && options.limit > 0) {
      sortedData = sortedData.slice(0, options.limit);
    }

    return sortedData;
  } catch (error) {
    logError_('DataService.applySortAndLimit', error);
    return data; // エラー時は元データを返す
  }
}

// timestamp 値を比較可能な正規形に揃える。 sheet cell は Date object、 client から戻る
//   値は google.script.run の JSON 化で ISO 文字列になるため、 両者を epoch ms 文字列に
//   正規化して同一瞬間かを判定する。 日付として解釈できない値はそのまま trim 比較。
function toComparableTimestamp_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date) return String(v.getTime());
  const d = new Date(v);
  if (!isNaN(d.getTime())) return String(d.getTime());
  return String(v).trim();
}

/**
 * 回答行を削除（編集者権限必須）
 * @param {string} userId - ユーザーID
 * @param {number} rowIndex - 削除対象の行インデックス（1-based, ヘッダー含む）
 * @param {string} [expectedTimestamp] - 削除対象として client が想定する行の timestamp。
 *   指定時、 削除直前に実シートの当該行 timestamp (列A) と照合し、 不一致なら abort する。
 *   deleteRows は後続行を 1 行ずつ繰り上げるため、 古い snapshot に基づく rowIndex で
 *   別の生徒の回答を誤削除する race を防ぐ (identity verification)。
 * @param {{column:number, value:string}} [expectedIdentity] - その行の column 列 (1-based) が value で
 *   あること (大文字小文字・前後空白は無視)。時刻が同じ回答が 2 つあっても別の行を消さないため。
 * @returns {Object} 削除結果
 */
function deleteAnswerRow(userId, rowIndex, expectedTimestamp, expectedIdentity) {
  try {
    const currentEmail = getCurrentEmail();
    const user = findUserById_(userId, { requestingUser: currentEmail });

    if (!user) {
      logError_('deleteAnswerRow', new Error('User not found'), { userId });
      return createDataServiceErrorResponse('ユーザーが見つかりません');
    }

    const isOwner = sameEmail_(user.userEmail, currentEmail);
    const isAdmin = isAdministrator(currentEmail);

    if (!isOwner && !isAdmin) {
      console.warn('deleteAnswerRow: Insufficient permissions:', { userId, viewer: (typeof maskEmailForLog_ === 'function' ? maskEmailForLog_(currentEmail) : '-') });
      return createDataServiceErrorResponse('削除権限がありません');
    }

    const config = getUserConfig(userId);
    if (!config.success || !config.config.spreadsheetId) {
      return createDataServiceErrorResponse('スプレッドシート設定が見つかりません');
    }

    const {spreadsheetId} = config.config;
    const sheetName = config.config.sheetName || 'フォームの回答 1';

    const dataAccess = openSpreadsheet(spreadsheetId, {
      targetUserEmail: user.userEmail,
      context: 'deleteAnswerRow'
    });

    if (!dataAccess || !dataAccess.spreadsheet) {
      return createDataServiceErrorResponse('スプレッドシートにアクセスできません');
    }

    const sheet = dataAccess.spreadsheet.getSheetByName(sheetName);
    if (!sheet) {
      return createDataServiceErrorResponse(`シート「${sheetName}」が見つかりません`);
    }

    // 行の並びを変える間は、行番号で書く処理 (授業の投稿・リアクション・ハイライト) を止める。
    //   Why: 削除で下の行が繰り上がる間に書かれると、別の児童の行を上書きする。
    const structKey = typeof answerSheetStructLockKey_ === 'function' ? answerSheetStructLockKey_(spreadsheetId, sheetName) : '';
    const structLock = (structKey && typeof acquireCacheLock_ === 'function')
      ? acquireCacheLock_(structKey, { ttlSec: 30, waitMs: 5000 })
      : 'nolock';   // helpers.js を読まない単体テストの経路
    if (!structLock) {
      return createDataServiceErrorResponse('いま混み合っています。少し待ってからもう一度お試しください。');
    }
    let rowData;
    try {
      // 行番号で書く処理が lock を確かめた直後に書き始めていた分を待つ (書き込み 1 回ぶん)。
      if (structLock !== 'nolock' && typeof Utilities !== 'undefined' && Utilities && typeof Utilities.sleep === 'function') {
        Utilities.sleep(STRUCT_LOCK_SETTLE_MS);
      }
      // bounds は **fresh** な getLastRow() で取る。 getSheetInfo の lastRow は
      //   getSheetRowCount の 30s cache 由来で、 新規投稿直後は stale になりうるため。
      const { lastCol } = getSheetInfo(sheet);
      const lastRow = sheet.getLastRow();
      if (rowIndex < 2 || rowIndex > lastRow) {
        return createDataServiceErrorResponse('無効な行番号です');
      }

      [rowData] = sheet.getRange(rowIndex, 1, 1, lastCol).getValues();

      // identity verification: client が想定した行と実シートの行が一致するか timestamp (列A) で確認。
      //   不一致 = snapshot 以降に行が削除/挿入され index がずれた = 別の回答を指している。
      //   誤削除を防ぐため abort し、 画面更新を促す。
      if (expectedTimestamp !== undefined && expectedTimestamp !== null && expectedTimestamp !== '') {
        const actual = toComparableTimestamp_(rowData[0]);
        const expected = toComparableTimestamp_(expectedTimestamp);
        if (actual && expected && actual !== expected) {
          console.warn('deleteAnswerRow: timestamp mismatch (row shifted?)', { userId, rowIndex });
          return createDataServiceErrorResponse('対象の回答が変更されています。画面を更新してからもう一度お試しください。');
        }
      }

      if (expectedIdentity && typeof expectedIdentity.column === 'number' && expectedIdentity.column >= 1 && expectedIdentity.value) {
        const norm = (v) => String(v === null || v === undefined ? '' : v).trim().toLowerCase();
        if (norm(rowData[expectedIdentity.column - 1]) !== norm(expectedIdentity.value)) {
          console.warn('deleteAnswerRow: row identity mismatch (row shifted?)', { userId, rowIndex });
          return createDataServiceErrorResponse('対象の回答が変更されています。画面を更新してからもう一度お試しください。');
        }
      }

      sheet.deleteRows(rowIndex, 1);
      // lock を放す前に削除をシートに確定させる。Why: Apps Script は書き込みを実行の終わりまで
      //   ためることがあり、確定前に lock を放すと、待っていた置き直し (行番号で書く) が削除前の
      //   並びを読んで、繰り上がった別の児童の行を上書きしうる (Google の LockService の例も同じ順)。
      if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp && typeof SpreadsheetApp.flush === 'function') {
        SpreadsheetApp.flush();
      }
    } finally {
      if (typeof releaseCacheLock_ === 'function') releaseCacheLock_(structKey, structLock);
    }

    // 削除で下の行が 1 つ繰り上がる。cache に古い行が残ると、次の読込が消えた行の番号で
    //   回答を持ち続け、2 個目の削除が「対象の回答が変更されています」で止まる (2026-09-08)。
    //   行数 cache (30 秒) とボード data cache (version) の両方を捨てる。
    invalidateSheetRowCountCache_(spreadsheetId, sheetName);
    if (typeof bumpBoardDataVersion_ === 'function') {
      try { bumpBoardDataVersion_(userId); }
      catch (cacheErr) {
        // 黙って落とさない: 落とし損ねると閲覧者のボードに消した回答が最大 12 秒残る。
        console.warn('bumpBoardDataVersion_ failed after delete (board may be stale up to 12s):',
          cacheErr && cacheErr.message);
      }
    }

    // Why: sheet.deleteRows だけでは Google Forms のレスポンスストアには残り、
    //      フォームの集計・再送信防止・回答編集 URL が実在する回答として扱われる。
    //      未リンク・権限不足は致命的ではないので best-effort でシート削除は成功扱い。
    deleteLinkedFormResponseByTimestamp_(sheet, rowData[0], rowEmailOf_(sheet, rowData));

    return {
      success: true,
      message: '回答を削除しました'
    };

  } catch (error) {
    logError_('deleteAnswerRow', error, { userId, rowIndex });
    return createDataServiceErrorResponse(`削除エラー: ${error.message}`);
  }
}

// 削除した行のメール (見出しが「メールアドレス」/ Email の列)。見つからなければ ''。
//   フォームの回答を時刻だけで探すと、同じ秒に送った別の児童の回答を消しうるので、照らし合わせに使う。
function rowEmailOf_(sheet, rowData) {
  try {
    const headers = (sheet.getRange(1, 1, 1, (rowData || []).length).getValues() || [])[0] || [];
    for (let i = 0; i < headers.length; i += 1) {
      const h = String(headers[i] || '').trim().toLowerCase();
      if (h === 'メールアドレス' || h === 'email address' || h === 'email' || h === 'メール') {
        return String(rowData[i] || '').trim().toLowerCase();
      }
    }
  } catch (_) { /* 見出しが読めなければメールなしで照らし合わせる (候補が 1 つのときだけ消す) */ }
  return '';
}

/**
 * シートにリンクされたフォームから、指定タイムスタンプのレスポンスを削除する（best-effort）。
 *
 * Why timestamp match: シートの 1 列目にはフォーム送信時の timestamp が入り、
 *   FormResponse.getTimestamp() と同じ値になる。ID 保持列を増やさずに突き合わせ可能。
 *
 * @param {Sheet} sheet
 * @param {Date} rowTimestamp - sheet.getRange(...).getValues() 由来なので常に Date
 * @param {string} [rowEmail] - 削除した行のメール。あれば回答者のメールとも照らし合わせる
 * @returns {{success:boolean, message?:string}}
 */
function deleteLinkedFormResponseByTimestamp_(sheet, rowTimestamp, rowEmail) {
  const TOLERANCE_MS = 1000;
  try {
    const formUrl = sheet.getFormUrl();
    if (!formUrl) {
      return createErrorResponse('no linked form');
    }

    // Why instanceof だけだと vm context 跨ぎのテスト用 Date で false 判定されるため duck-typing。
    //      production では sheet.getRange().getValues() は常に Date を返す。
    const targetTime = rowTimestamp && typeof rowTimestamp.getTime === 'function'
      ? rowTimestamp.getTime()
      : NaN;
    if (!Number.isFinite(targetTime)) {
      return createErrorResponse('invalid timestamp');
    }

    const form = FormApp.openByUrl(formUrl);
    // Why: 全件取得でなく target 以降に限定することで、長期運用フォーム（数千件）でも
    //      1 件取れば済む。FormApp.getResponses(timestamp) は「timestamp 以降」を返す。
    const responses = form.getResponses(new Date(targetTime - TOLERANCE_MS));
    const email = String(rowEmail || '').trim().toLowerCase();
    const candidates = [];
    for (let i = 0; i < responses.length; i += 1) {
      // Why: Sheet 側は秒精度、FormResponse 側はミリ秒精度のため完全一致しない。
      const respTime = responses[i].getTimestamp().getTime();
      if (Math.abs(respTime - targetTime) > TOLERANCE_MS) continue;
      if (email) {
        let respEmail = '';
        try { respEmail = String(responses[i].getRespondentEmail() || '').trim().toLowerCase(); } catch (_) { respEmail = ''; /* 集めていないフォーム */ }
        if (respEmail && respEmail !== email) continue;   // 同じ秒の別の児童の回答
      }
      candidates.push(responses[i]);
    }
    if (candidates.length === 0) return createErrorResponse('no matching form response');
    // 候補が複数 = どれが消した行の回答か決められない。別の児童の回答を消さないよう、消さずに止める。
    if (candidates.length > 1) {
      console.warn('deleteLinkedFormResponseByTimestamp: ambiguous', { count: candidates.length });
      return createErrorResponse('ambiguous form response');
    }
    form.deleteResponse(candidates[0].getId());
    return { success: true };
  } catch (error) {
    console.warn('deleteLinkedFormResponseByTimestamp: failed', {
      error: error.message
    });
    return createErrorResponse(error.message);
  }
}
