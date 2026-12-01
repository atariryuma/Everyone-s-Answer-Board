/**
 * @fileoverview DataApis - データ操作 API（公開ボードのデータ取得、列分析、
 *   フォルダ作成、リアクションのバッチ取得など）。クロスファイルの
 *   依存関係は下の global 宣言を参照。
 */

/* global __lessonPhaseUnknown_, __viewerOnEndedLesson_, applyViewerReactions_, formatTimestamp, gzipTextToBase64_, gunzipBase64ToText_, getCurrentEmail, isAdministrator, findUserById_, findUserByEmail_, findPublishedBoardOwner_, getUserConfig, getConfigOrDefault, DEFAULT_DISPLAY_SETTINGS, saveUserConfig_, openSpreadsheet, getSheetInfo, getUserSheetData_, getBatchedAdminAuth, getFormInfo, invalidateSheetHeadersCache_, performIntegratedColumnDiagnostics, createAuthError, createUserNotFoundError, createErrorResponse, createExceptionResponse, emailToShortHash_, boardHashScope_, sanitizeProfileHistory, safeJsonParse_, __getViewerLessonPhase_, withStampedeGuard_, __rowsInClasses_, teacherOnlyError_ */
// GAS built-ins (DriveApp, SpreadsheetApp, ScriptApp, URL, FormApp, UrlFetchApp, Utilities, Session)
// は eslint.config.js の globals に登録済み — ここで再宣言しない。

/**
 * ユーザー専用フォルダを作成
 * 各ユーザーのマイドライブに「みんなの回答ボード」フォルダを作成
 *
 * Why owner-filter: getFoldersByName() は共有されてきた同名フォルダも返すため、
 *   他人が共有した「みんなの回答ボード」が先にヒットすると新規ファイルがそこへ
 *   流れ込みプライバシー事故になりうる。getOwner().getEmail() == 自分 を必須にする。
 *
 * @returns {GoogleAppsScript.Drive.Folder|null} 作成/取得したフォルダ
 */
// 教材画像 (Form 添付用) のサイズ・形式ガード。
//   Drive にアップロード後に form.addImageItem で埋め込むので、
//   過大ファイルは reject (児童端末の通信負荷 + Forms 表示崩れ防止)。
const LESSON_IMAGE_MAX_BYTES = 5 * 1024 * 1024;  // 5 MB
const LESSON_IMAGE_ALLOWED_MIMES = Object.freeze({
  'image/png': 'png', 'image/jpeg': 'jpg', 'image/jpg': 'jpg',
  'image/gif': 'gif', 'image/webp': 'webp'
});

/**
 * 教材画像をユーザー Drive フォルダに保存し、後で Form 添付に使う fileId を返す。
 *   フロント (wizard) から drag&drop / file picker / paste で取得した画像を base64 で受け取り、
 *   Blob にデコードしてユーザーの Drive folder に保存する。教師は URL を一切意識しない。
 *
 * @param {string} base64Data - "data:image/png;base64,xxxx" 形式の data URL or 純粋な base64
 * @param {string} [filename] - 任意のファイル名 (省略時 image-<timestamp>.<ext>)
 * @returns {Object} { success, fileId, fileName, mimeType, size }
 */
function uploadLessonImage(base64Data, filename) {
  try {
    const email = getCurrentEmail();
    if (!email) return createAuthError();
    { const denied = teacherOnlyError_(); if (denied) return denied; }
    if (typeof base64Data !== 'string' || base64Data.length === 0) {
      return createErrorResponse('画像データが指定されていません');
    }
    // data URL prefix を剥がして MIME / payload を分離
    let mimeType = '';
    let payload = base64Data;
    const dataUrlMatch = base64Data.match(/^data:([\w\/\-+.]+);base64,(.+)$/);
    if (dataUrlMatch) {
      mimeType = dataUrlMatch[1].toLowerCase();
      payload = dataUrlMatch[2];
    }
    if (!mimeType || !LESSON_IMAGE_ALLOWED_MIMES[mimeType]) {
      return createErrorResponse('対応していない画像形式です (png/jpeg/gif/webp のみ)');
    }
    // base64 のおおよそのサイズ (4 文字 → 3 bytes)
    const approxBytes = Math.floor(payload.length * 3 / 4);
    if (approxBytes > LESSON_IMAGE_MAX_BYTES) {
      return createErrorResponse(`画像サイズが大きすぎます (${Math.round(approxBytes / 1024 / 1024)} MB) — 5 MB 以下にしてください`);
    }
    const bytes = Utilities.base64Decode(payload);
    const ext = LESSON_IMAGE_ALLOWED_MIMES[mimeType];
    // 許可文字: ASCII 英数記号 + Hiragana/Katakana/CJK Ideographs。
    //   範囲は ぁ (ぁ) から 鿿 (CJK 末端)。ASCII 制御文字や全角空白は除外。
    const safeName = (typeof filename === 'string' && filename.trim())
      ? filename.trim().slice(0, 80).replace(/[^a-zA-Z0-9._\-ぁ-鿿]/g, '_')
      : ('image-' + Date.now() + '.' + ext);
    const blob = Utilities.newBlob(bytes, mimeType, safeName);
    const folder = createUserFolder_();
    if (!folder) return createErrorResponse('Drive フォルダ作成に失敗しました');
    const file = folder.createFile(blob);
    return createSuccessResponse('uploaded', {
      fileId: file.getId(),
      fileName: file.getName(),
      mimeType,
      size: approxBytes
    });
  } catch (error) {
    logError_('uploadLessonImage', error);
    return createExceptionResponse(error);
  }
}

function createUserFolder_() {
  try {
    const folderName = 'みんなの回答ボード';
    const myEmail = Session.getActiveUser().getEmail();

    const folders = DriveApp.getFoldersByName(folderName);
    while (folders.hasNext()) {
      const f = folders.next();
      try {
        const owner = f.getOwner();
        if (owner && owner.getEmail && owner.getEmail() === myEmail) {
          return f;
        }
      } catch (ownerErr) {
        // getOwner() は権限不足で失敗しうる（共有ドライブ等）。その場合は無視して次へ。
      }
    }
    return DriveApp.createFolder(folderName);

  } catch (e) {
    logError_('createUserFolder', e);
    return null;
  }
}

/**
 * ファイルを指定フォルダへ移動（Drive 単一親モデル準拠）
 * Why: addFile/removeFile は multi-parent 時代の deprecated API。
 *      moveTo() は2020年以降の正式 API で、ルートフォルダからの除外も自動で行う。
 * @param {GoogleAppsScript.Drive.File} file
 * @param {GoogleAppsScript.Drive.Folder} folder
 * @private
 */
function moveFileToFolder_(file, folder) {
  if (!file || !folder) return;
  if (typeof file.moveTo === 'function') {
    file.moveTo(folder);
    return;
  }
  // 古い GAS 環境向けフォールバック（CI スタブ含む）
  folder.addFile(file);
  try {
    DriveApp.getRootFolder().removeFile(file);
  } catch (e) {
    // 既に root に無いなら無視
  }
}

/**
 * 自分がオーナーのGoogleフォームを30件取得
 * @returns {Object} フォーム一覧
 */
function getForms() {
  try {
    { const denied = teacherOnlyError_(); if (denied) return Object.assign(denied, { forms: [] }); }
    const files = DriveApp.getFilesByType('application/vnd.google-apps.form');
    const forms = [];

    while (files.hasNext() && forms.length < 30) {
      const file = files.next();
      forms.push({
        id: file.getId(),
        name: file.getName(),
        url: file.getUrl()
      });
    }

    return { success: true, forms };
  } catch (error) {
    logError_('getForms', error);
    return createErrorResponse(error.message, null, { forms: [] });
  }
}

// Why: 線形尺度の範囲は列の推定 (inferColumnRoles) の判定（0-10 の整数, レンジ 1-9）と
//      整合する必要がある。テンプレートと検出ロジックが乖離すると、テンプレートで作った
//      M1/M2 フォームの数値列が auto モードで検出されない事故になる。
const TEMPLATE_SCALE_MIN = 1;
// 児童の学年に合わせて選べる粒度 (Forms LinearScale の max は 1〜10、min は 0〜1)。
//   3 = 低学年向け (賛成 / どちらでもない / 反対)
//   5 = 既定 (中学年〜)
//   7 = 高学年向け (細かい揺らぎを表現)
const TEMPLATE_SCALE_POINTS_ALLOWED = Object.freeze([3, 5, 7]);
const TEMPLATE_SCALE_POINTS_DEFAULT = 5;

const TEMPLATE_LABELS = Object.freeze({
  board: '掲示板',
  numberline: '数直線',
  matrix: 'マトリクス',
  pie: '円グラフ'
});

function addScaleItemTo_(form, { title, helpText, lowLabel, highLabel, scalePoints }) {
  const points = TEMPLATE_SCALE_POINTS_ALLOWED.includes(scalePoints)
    ? scalePoints : TEMPLATE_SCALE_POINTS_DEFAULT;
  form.addScaleItem()
    .setTitle(title)
    .setRequired(true)
    .setHelpText(helpText)
    .setBounds(TEMPLATE_SCALE_MIN, points)
    .setLabels(lowLabel, highLabel);
}

/**
 * テンプレートフォームを作成
 *
 * templateType で生成されるフォームの形が変わる：
 *   - 'board'      (既定): クラス / 名前 / 回答(選択肢) / 理由            — 既存掲示板モード
 *   - 'numberline' (M1)  : クラス / 名前 / 立場(線形尺度1-5) / 理由       — 数直線可視化
 *   - 'matrix'     (M2)  : クラス / 名前 / X軸(線形尺度) / Y軸(線形尺度) / 理由 — 散布図
 *
 * Why M1/M2 テンプレートを用意するか: 列の推定は実データから
 *   線形尺度列を検出するが、空のフォームでは検出できないので教師に手動で
 *   ScaleItem を追加させる手間が残る。テンプレート時点で M1/M2 用の構造を作れば
 *   そのまま「✨ 自動判定」で boardMode=numberline/matrix に乗る。
 *
 * ベストプラクティス: https://developers.google.com/apps-script/reference/forms/form
 *
 * @param {string} [templateType='board'] - 'board' | 'numberline' | 'matrix'
 * @returns {Object} 作成結果（フォームURL、スプレッドシートID等）
 */
function createTemplateForm(templateType, templateOptions) {
  try {
    const currentEmail = getCurrentEmail();
    if (!currentEmail) return createAuthError();
    { const denied = teacherOnlyError_(); if (denied) return denied; }

    const type = TEMPLATE_LABELS[templateType] ? templateType : 'board';
    const opts = (templateOptions && typeof templateOptions === 'object') ? templateOptions : {};
    const safeStr = (v, fallback, max) => {
      const s = String(v == null ? '' : v).trim().slice(0, max || 40);
      return s || fallback;
    };
    // choices: 多肢選択用 (2〜8)。class 用には maxLength を上げた専用版を別途用意。
    const safeChoices = (arr, fallback) => {
      if (!Array.isArray(arr)) return fallback;
      const cleaned = arr.map((c) => String(c == null ? '' : c).trim().slice(0, 40)).filter(Boolean);
      if (cleaned.length < 2 || cleaned.length > 8) return fallback;
      return cleaned;
    };
    // クラス選択肢: 1 件以上 (1 クラスでも有効) / 最大 30 (学年×組で現実的に上限)。
    const safeClassChoices = (arr, fallback) => {
      if (!Array.isArray(arr)) return fallback;
      const cleaned = arr.map((c) => String(c == null ? '' : c).trim().slice(0, 30)).filter(Boolean);
      if (cleaned.length < 1 || cleaned.length > 30) return fallback;
      return cleaned;
    };

    // ----- タイトル: UI で指定された lesson 名 / phase 名を最優先 -----
    //   児童が Form 一覧で「何の Form か」を即判別できるようにするため、
    //   従来の "回答ボード [type] M/d HH:mm" は lessonName 未指定時のみ。
    const lessonName = safeStr(opts.lessonName, '', 60);
    const phaseName = safeStr(opts.phaseName, '', 30);
    let formTitle;
    if (lessonName && phaseName && lessonName !== phaseName) {
      formTitle = `${lessonName} / ${phaseName}`;
    } else if (lessonName) {
      formTitle = lessonName;
    } else if (phaseName) {
      formTitle = phaseName;
    } else {
      const now = new Date();
      const dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'M/d HH:mm');
      formTitle = `回答ボード [${TEMPLATE_LABELS[type]}] ${dateStr}`;
    }
    const form = FormApp.create(formTitle);

    // ----- フォーム全体の description: 教師が wizard で入れた question を出す -----
    //   児童は Form の冒頭にここを読む。テーマや問いを最初に提示できる。
    const question = safeStr(opts.question, '', 200);
    if (question) {
      try { form.setDescription(question); } catch (descErr) { logError_('createTemplateForm:setDescription', descErr); }
    }

    // Why VERIFIED via REST: Apps Script の setCollectEmail(true) では「回答者入力」モード
    // になりなりすまし可能。Forms REST API で emailCollectionType=VERIFIED を強制する。
    //   確認済みにできなかったら (自己申告のメールに落ちたら) 黙って成功にしない: 記録して画面にも伝える。
    const emailVerified = setFormEmailCollectionVerified_(form.getId());
    if (!emailVerified) {
      logError_('createTemplateForm:emailNotVerified', new Error('Forms API で確認済みメールの収集を設定できませんでした'));
    }

    // 1 回答制限: opts.allowResubmit=true なら OFF (揺らぎ追跡が有効)、それ以外は ON (既定)。
    //   UI の「再投稿を許可（揺らぎを追跡）」チェックボックスを反映。
    //   注: UI で後から allowResubmit を toggle した場合は Form 側を別経路で更新する必要がある。
    form.setLimitOneResponsePerUser(!opts.allowResubmit);

    // ----- クラス選択肢: UI で教師が選んだ classes を反映 -----
    //   児童は自分の所属クラスを Form 内で選ぶので、教師指定の一覧と完全一致させる。
    const classChoices = safeClassChoices(opts.classChoices, ['クラス1', 'クラス2', 'クラス3', 'クラス4']);
    form.addListItem()
      .setTitle('クラス')
      .setRequired(true)
      .setHelpText('自分のクラスを選んでください')
      .setChoiceValues(classChoices);
    form.addTextItem()
      .setTitle('名前')
      .setRequired(true)
      .setHelpText('名前を入力してください');

    // ----- 視覚区切り: ここから「今日のテーマ」セクション -----
    //   教師の問い (question) があれば SectionHeader として強調する。
    //   児童は description より SectionHeader title の方をスキャンしやすい (Forms の視覚階層)。
    if (question) {
      try {
        form.addSectionHeaderItem()
          .setTitle('今日のテーマ')
          .setHelpText(question);
      } catch (sectionErr) {
        logError_('createTemplateForm:addSectionHeaderItem', sectionErr);
      }
    }

    // ----- 教材画像: Drive fileId 経由 (推奨) または URL fetch (legacy) -----
    //   優先: opts.imageFileId (uploadLessonImage が返す Drive file ID)。
    //   フォールバック: opts.imageUrl (旧パス)。失敗は warning で fail-soft。
    //   児童は教材タブを行き来せずに Form 内で問題と画像を一緒に見られる。
    const imageFileId = safeStr(opts.imageFileId, '', 80);
    const imageUrl = safeStr(opts.imageUrl, '', 1024);
    if (imageFileId || imageUrl) {
      try {
        let blob = null;
        if (imageFileId) {
          blob = DriveApp.getFileById(imageFileId).getBlob();
        } else {
          blob = UrlFetchApp.fetch(imageUrl, { muteHttpExceptions: true }).getBlob();
        }
        const imgItem = form.addImageItem().setImage(blob);
        if (typeof imgItem.setTitle === 'function') imgItem.setTitle('教材');
      } catch (imgErr) {
        logError_('createTemplateForm:addImageItem', imgErr);
        console.warn('Form 画像埋め込みに失敗 (処理は続行):', imgErr && imgErr.message);
      }
    }

    const scalePoints = TEMPLATE_SCALE_POINTS_ALLOWED.includes(opts.scalePoints)
      ? opts.scalePoints : TEMPLATE_SCALE_POINTS_DEFAULT;

    if (type === 'numberline') {
      // scaleTitle は質問文 (UI の phase.question) を優先。短ければそのまま、長ければ phase 名にフォールバック。
      const numberlineTitle = safeStr(opts.scaleTitle, question || phaseName || '立場', 60);
      addScaleItemTo_(form, {
        title: numberlineTitle,
        helpText: 'あなたの考えにいちばん近いところを選んでください',
        lowLabel: safeStr(opts.lowLabel, 'そう思わない'),
        highLabel: safeStr(opts.highLabel, 'とてもそう思う'),
        scalePoints
      });
      form.addParagraphTextItem()
        .setTitle('理由')
        .setRequired(true)
        .setHelpText('そこを選んだ理由を書いてください');
    } else if (type === 'matrix') {
      // matrix は X / Y 2 軸が両方必要。各軸 title は教師指定 (xTitle/yTitle) を尊重し、
      //   空なら lowLabel↔highLabel から自動生成 (例: "効率↓↔効率↑")。
      const xAuto = (opts.xLow || opts.xHigh) ? `${safeStr(opts.xLow, '低い', 20)} ↔ ${safeStr(opts.xHigh, '高い', 20)}` : 'X軸';
      const yAuto = (opts.yLow || opts.yHigh) ? `${safeStr(opts.yLow, '低い', 20)} ↔ ${safeStr(opts.yHigh, '高い', 20)}` : 'Y軸';
      addScaleItemTo_(form, {
        title: safeStr(opts.xTitle, xAuto, 60),
        helpText: '横の軸であなたの考えにいちばん近いところを選んでください',
        lowLabel: safeStr(opts.xLow, '低い'),
        highLabel: safeStr(opts.xHigh, '高い'),
        scalePoints
      });
      addScaleItemTo_(form, {
        title: safeStr(opts.yTitle, yAuto, 60),
        helpText: '縦の軸であなたの考えにいちばん近いところを選んでください',
        lowLabel: safeStr(opts.yLow, '低い'),
        highLabel: safeStr(opts.yHigh, '高い'),
        scalePoints
      });
      form.addParagraphTextItem()
        .setTitle('理由')
        .setRequired(true)
        .setHelpText('そこを選んだ理由を書いてください');
    } else if (type === 'pie' || type === 'board') {
      // pie/board は構造同一 (多肢選択 + 理由)。違いは default title / choices / 理由 helpText のみ。
      const isPie = type === 'pie';
      const item = form.addMultipleChoiceItem()
        .setTitle(safeStr(opts.choiceTitle, question || phaseName || (isPie ? 'あなたの選択' : '回答'), 60))
        .setRequired(true)
        .setHelpText('選択肢から 1 つ選んでください')
        .setChoiceValues(safeChoices(opts.choices, isPie ? ['A', 'B', 'どちらとも言えない'] : ['賛成', '反対', 'どちらでもない']));
      if (opts.includeOther && typeof item.showOtherOption === 'function') {
        item.showOtherOption(true);
      }
      form.addParagraphTextItem()
        .setTitle('理由')
        .setRequired(true)
        .setHelpText(isPie ? 'そう選んだ理由を書いてください' : '選んだ理由を書いてください');
    }

    // ----- 送信後の確認メッセージ: 児童に達成感を与え、再投稿可否も伝える -----
    try {
      const confirmation = opts.allowResubmit
        ? 'ありがとう！意見が届いたよ。\nもう一度考えが変わったら、また回答できるよ。'
        : 'ありがとう！意見が届いたよ。';
      form.setConfirmationMessage(confirmation);
    } catch (confErr) {
      logError_('createTemplateForm:setConfirmationMessage', confErr);
    }

    const ss = SpreadsheetApp.create(formTitle + ' (回答)');
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    // 回答シートの列の並びはここで決めたので、種類を書き添えておく (getColumnAnalysis が読む)。
    try {
      ss.addDeveloperMetadata(TEMPLATE_DEVELOPER_METADATA_KEY_, type);
    } catch (metaErr) {
      logError_('createTemplateForm:addDeveloperMetadata', metaErr);
    }

    let folderUrl = '';
    try {
      const folder = createUserFolder_();
      if (folder) {
        folderUrl = folder.getUrl();
        moveFileToFolder_(DriveApp.getFileById(form.getId()), folder);
        moveFileToFolder_(DriveApp.getFileById(ss.getId()), folder);
      }
    } catch (folderError) {
      console.warn('フォルダ作成/移動エラー（処理は続行）:', folderError.message);
    }

    return {
      success: true,
      formUrl: form.getPublishedUrl(),
      editUrl: form.getEditUrl(),
      formId: form.getId(),
      formTitle: formTitle,
      templateType: type,
      columnMapping: templateColumnMapping_(type),
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      spreadsheetName: ss.getName(),
      sheetName: 'フォームの回答 1',
      folderUrl: folderUrl,
      wasCreated: true,
      emailVerified: emailVerified,
      // 確認済みにできなかった理由 (原因を追うため。画面には出さない)
      emailVerifyFailure: emailVerified ? null : __lastEmailVerifyFailure_,
      message: emailVerified
        ? `テンプレート（${TEMPLATE_LABELS[type]}）を作成しました`
        : `テンプレート（${TEMPLATE_LABELS[type]}）を作成しました。ただし回答者のメールを「確認済み」にできず、自己申告になっています。フォームの設定で「メールアドレスを収集する: 確認済み」にしてください`
    };

  } catch (error) {
    logError_('createTemplateForm', error);
    return createErrorResponse('フォーム作成に失敗しました: ' + error.message);
  }
}

// アプリが作ったフォーム (createTemplateForm) の回答シートの列の割り当て。
//   列の並びは createTemplateForm が決めている: 0 タイムスタンプ / 1 メールアドレス / 2 クラス /
//   3 名前 / 4〜 種類ごとの問い / その次が理由。推定に任せると、回答が 0〜数件のうちは尺度の列を
//   数値と見分けられず (2026-10-29 の検証)、公開もフォームの授業の開始もできなかった。
const TEMPLATE_DEVELOPER_METADATA_KEY_ = 'answerBoardTemplate';

function templateColumnMapping_(type) {
  const base = { email: 1, class: 2, name: 3 };
  if (type === 'matrix') return Object.assign(base, { answer: 4, numericX: 4, numericY: 5, reason: 6 });
  if (type === 'numberline') return Object.assign(base, { answer: 4, numericX: 4, reason: 5 });
  return Object.assign(base, { answer: 4, reason: 5 });   // board / pie: 選択 + 理由
}

// 回答シートに書き添えた種類から割り当てを返す。先生がフォームに質問を足して列がずれていたら
//   (見出しが上の並びと合わない) 使わない = 今までどおり推定する。
function readTemplateColumnMapping_(spreadsheet, headers) {
  try {
    if (!spreadsheet || typeof spreadsheet.getDeveloperMetadata !== 'function') return null;
    const meta = spreadsheet.getDeveloperMetadata().find(m => m.getKey() === TEMPLATE_DEVELOPER_METADATA_KEY_);
    const type = meta ? String(meta.getValue() || '') : '';
    if (!TEMPLATE_LABELS[type]) return null;
    const mapping = templateColumnMapping_(type);
    const h = (i) => String((headers || [])[i] == null ? '' : headers[i]).trim();
    const sameLayout = /メール/.test(h(1)) && h(2) === 'クラス' && h(3) === '名前' && h(mapping.reason) === '理由';
    return sameLayout ? mapping : null;
  } catch (error) {
    console.warn('readTemplateColumnMapping_: 書き添えた種類を読めませんでした (推定に回す):', error && error.message);
    return null;
  }
}

/**
 * 既存 Form の質問項目をスキーマで完全置換する。
 *
 * Why: CLI から授業用に Forms をカスタマイズしたい (4 クラス選択肢、線形尺度ラベル、
 *   設問文の書換等)。createTemplateForm は固定テンプレなので、その後の編集を
 *   automate する必要がある。
 *
 * 動作:
 *   1. 既存アイテム全削除（spreadsheet との紐付けは保たれる）
 *   2. schema.questions[] を順に addXxxItem() で再構築
 *   3. 任意で form の title/description も更新
 *
 *   注意: 既に回答が入っている Forms に対して実行すると、Spreadsheet の列構造が変わるため
 *   過去回答との対応が崩れる。新規作成直後（回答 0 件）の Forms に対してのみ使うべき。
 *
 * @param {string} formIdOrUrl - FormApp.openById|openByUrl 対応の id/URL
 * @param {Object} schema - { title?, description?, questions: [...] }
 *   各 question の shape:
 *     { type: 'list'|'text'|'multipleChoice'|'scale'|'paragraph',
 *       title: string, helpText?: string, required?: bool,
 *       choices?: string[], min?: number, max?: number, leftLabel?, rightLabel? }
 * @returns {Object} { success, formId, title, itemCount }
 */
/**
 * 既存 Form の「1 回答制限」を toggle する。
 *   再投稿許可 (= allowResubmit=true) なら setLimitOneResponsePerUser(false)。
 *   AdminPanel の「再投稿を許可（揺らぎを追跡）」チェックボックスから呼ばれる。
 *   Why 別関数: customizeForm_ は項目全削除を伴う破壊的 API。設定の 1 bit だけ
 *     触りたいケースでは使わない。回答が既に入っている Form でも安全に呼べる。
 * @param {string} formIdOrUrl
 * @param {boolean} allowResubmit
 * @returns {Object} { success, formId, allowResubmit }
 */
// formId / formUrl どちらでも開く共通ヘルパー。
//   失敗時は throw (呼び出し側で createErrorResponse に変換)。
function __openFormByIdOrUrl_(formIdOrUrl) {
  return formIdOrUrl.startsWith('http')
    ? FormApp.openByUrl(formIdOrUrl)
    : FormApp.openById(formIdOrUrl);
}

function setFormAllowResubmit(formIdOrUrl, allowResubmit) {
  try {
    { const denied = teacherOnlyError_(); if (denied) return denied; }
    if (!formIdOrUrl || typeof formIdOrUrl !== 'string') {
      return createErrorResponse('formId or formUrl is required');
    }
    let form;
    try {
      form = __openFormByIdOrUrl_(formIdOrUrl);
    } catch (e) {
      return createErrorResponse('Form を開けません: ' + e.message);
    }
    form.setLimitOneResponsePerUser(!allowResubmit);
    return createSuccessResponse('updated', {
      formId: form.getId(),
      allowResubmit: Boolean(allowResubmit)
    });
  } catch (error) {
    logError_('setFormAllowResubmit', error);
    return createExceptionResponse(error);
  }
}

function customizeForm_(formIdOrUrl, schema) {
  try {
    if (!formIdOrUrl || typeof formIdOrUrl !== 'string') {
      return createErrorResponse('formId or formUrl is required');
    }
    if (!schema || typeof schema !== 'object' || !Array.isArray(schema.questions)) {
      return createErrorResponse('schema.questions array is required');
    }
    if (schema.questions.length > 40) {
      // Why: 過大スキーマで Forms API limit に当たる前にガード（実用上 40 で十分）
      return createErrorResponse('too many questions (max 40)');
    }

    // 設問を全部確かめてから既存の設問を消す。Why: 先に消すと、未対応の型だけのスキーマでも
    //   「0 問で作り直しました」の成功になり、フォームが空になる。
    const SUPPORTED_QUESTION_TYPES = ['list', 'multipleChoice', 'text', 'paragraph', 'scale'];
    const invalidAt = schema.questions.findIndex((q) => !q || typeof q !== 'object' || !q.title
      || SUPPORTED_QUESTION_TYPES.indexOf(q.type) < 0);
    if (invalidAt >= 0) {
      return createErrorResponse(`unsupported or invalid question at index ${invalidAt}`);
    }
    if (schema.questions.length === 0) {
      return createErrorResponse('schema.questions must not be empty');
    }

    let form;
    try {
      form = __openFormByIdOrUrl_(formIdOrUrl);
    } catch (e) {
      return createErrorResponse('Form を開けません: ' + e.message);
    }

    // 既存項目を削除（後ろから消すと index ずれない）
    const existing = form.getItems();
    for (let i = existing.length - 1; i >= 0; i--) {
      try { form.deleteItem(existing[i]); } catch (_) { /* skip non-deletable */ }
    }

    // タイトル・説明
    //
    // Why: form.setTitle() は Forms 内部のタイトル（編集画面 / 回答画面に表示）を更新するが、
    //   Drive 上のファイル名は別管理で setName を呼ばないと変わらない。AdminPanel の
    //   「📋 一覧から選択」dropdown は DriveApp.getFiles() の name を表示するので、
    //   ここで file の name も同期しないと「タイトルは【導入】... なのに dropdown には
    //   "回答ボード [掲示板] 5/14 06:22" と出る」食い違いが起きる (2026-05-14 教師フィードバック)。
    if (typeof schema.title === 'string' && schema.title.trim()) {
      const cleanTitle = schema.title.trim().substring(0, 200);
      form.setTitle(cleanTitle);
      try {
        DriveApp.getFileById(form.getId()).setName(cleanTitle);
      } catch (renameErr) {
        // setName 失敗は致命的でない（権限不足等）。fall through して title だけ更新済の状態。
        console.warn('customizeForm: Drive file rename failed:', renameErr.message);
      }
    }
    if (typeof schema.description === 'string') {
      form.setDescription(schema.description.substring(0, 2000));
    }

    // 質問を順に追加
    let added = 0;
    for (const q of schema.questions) {
      if (!q || typeof q !== 'object' || !q.type || !q.title) continue;
      const title = String(q.title).substring(0, 200);
      const required = q.required !== false; // default true
      const helpText = q.helpText ? String(q.helpText).substring(0, 500) : '';
      const choices = Array.isArray(q.choices) ? q.choices.map(c => String(c).substring(0, 200)).filter(Boolean) : [];

      let item = null;
      switch (q.type) {
        case 'list':
          item = form.addListItem();
          if (choices.length) item.setChoiceValues(choices);
          break;
        case 'multipleChoice':
          item = form.addMultipleChoiceItem();
          if (choices.length) item.setChoiceValues(choices);
          break;
        case 'text':
          item = form.addTextItem();
          break;
        case 'paragraph':
          item = form.addParagraphTextItem();
          break;
        case 'scale': {
          item = form.addScaleItem();
          const min = Number.isFinite(q.min) ? q.min : 1;
          const max = Number.isFinite(q.max) ? q.max : 5;
          try { item.setBounds(min, max); } catch (e) {
            // setBounds は max-min >= 1, max <= 10 等の制約あり。失敗時はデフォルト 1-5。
            try { item.setBounds(1, 5); } catch (_) { /* give up */ }
          }
          const left = q.leftLabel ? String(q.leftLabel).substring(0, 100) : '';
          const right = q.rightLabel ? String(q.rightLabel).substring(0, 100) : '';
          if (left || right) item.setLabels(left, right);
          break;
        }
        default:
          continue; // unknown type → skip
      }
      if (!item) continue;

      item.setTitle(title);
      if (helpText) item.setHelpText(helpText);
      try { item.setRequired(required); } catch (_) { /* not all items support setRequired */ }
      added++;
    }

    // Why: Form の items を deleteItem → 再 addItem しても Spreadsheet 上の旧列は
    //      残り続け、新 items は別の新列として追加される。再 customize を繰り返すと
    //      列が累積する pathological bug。
    //
    //      根本解消策: destination Spreadsheet を新規作成し直す。Form は新しい SS に
    //      リンクされ、列は items の順序通りクリーンに構成される。旧 SS はトラッシュへ
    //      移動（即削除でなく猶予を与える）。
    //
    //      ただし「既に回答が入っている SS を捨てる」のはデータロスにつながるので、
    //      schema.resetDestination !== false（デフォルト true）のときのみ実行。
    //      回答済みのフォームを customize するなら明示的に { resetDestination: false } を渡す。
    let newSpreadsheetId = null;
    let trashedOldSpreadsheetId = null;
    const shouldReset = schema.resetDestination !== false;
    if (shouldReset) {
      try {
        const oldDestId = form.getDestinationId();
        // 旧 SS が空でない場合（既に回答あり）はリセットを諦めて警告
        //   読めない (権限・一時的な失敗) ときも「回答あり」と同じに扱う: 確かめられないまま作り直すと、
        //   回答の入った旧 SS をゴミ箱へ移してしまう (以前は例外を握りつぶして「回答なし」とみなしていた)。
        let hasResponses = false;
        let unverified = false;
        if (oldDestId) {
          try {
            const oldSs = SpreadsheetApp.openById(oldDestId);
            const sheets = oldSs.getSheets();
            for (const s of sheets) {
              if (s.getLastRow() > 1) { hasResponses = true; break; }
            }
          } catch (readErr) {
            unverified = true;
            console.warn('customizeForm: could not verify old destination; skip reset:', readErr && readErr.message);
          }
        }
        if (hasResponses || unverified) {
          if (hasResponses) console.warn('customizeForm: skipped destination reset (responses exist in old spreadsheet)');
        } else {
          // 新 SS を作って再リンク。リンク前後でファイル所有者は CLI ユーザー（Form と同じ）。
          const ssTitle = form.getTitle() + ' (回答)';
          const newSs = SpreadsheetApp.create(ssTitle);
          form.setDestination(FormApp.DestinationType.SPREADSHEET, newSs.getId());
          newSpreadsheetId = newSs.getId();


          // 旧 SS をトラッシュへ移動（即削除でなく Drive ゴミ箱経由で 30 日猶予）
          if (oldDestId && oldDestId !== newSpreadsheetId) {
            try {
              DriveApp.getFileById(oldDestId).setTrashed(true);
              trashedOldSpreadsheetId = oldDestId;
            } catch (_) { /* trash 失敗は致命的でない */ }
          }
        }
      } catch (e) {
        console.warn('customizeForm: destination reset failed:', e.message);
      }
    }

    // ヘッダーキャッシュ無効化（新 SS のキャッシュは未作成だが、安全のため旧キャッシュも消す）
    // Why (fail-soft): cache invalidation 失敗は customizeForm_ 全体を止める理由にならない。
    //   destination spreadsheet が trash 済 / アクセス権無し / cache 未初期化のいずれかが原因。
    //   次回 fetch 時にどちらにせよ headers は実際の sheet から取り直されるので無害。
    try {
      const destId = newSpreadsheetId || form.getDestinationId();
      if (destId && typeof invalidateSheetHeadersCache_ === 'function') {
        ['フォームの回答 1', 'Form Responses 1', 'Sheet1'].forEach(sn => {
          try { invalidateSheetHeadersCache_(destId, sn); } catch (cacheErr) {
            // sheet 名違いは normal: 配列の他要素で当たる
          }
        });
      }
    } catch (destErr) {
      // form.getDestinationId() の失敗は珍しいが致命的でない
    }

    return {
      success: true,
      formId: form.getId(),
      formUrl: form.getPublishedUrl(),
      editUrl: form.getEditUrl(),
      title: form.getTitle(),
      itemCount: added,
      newSpreadsheetId,
      trashedOldSpreadsheetId,
      message: `${added} 問の質問を再構築${newSpreadsheetId ? '・回答先 Spreadsheet を新規化' : ''}しました`
    };
  } catch (error) {
    logError_('customizeForm', error);
    return createErrorResponse(error.message);
  }
}

/**
 * フォームURLから回答ボード接続情報を取得
 * スプレッドシートがなければ新規作成してリンク
 * @param {string} formUrl - GoogleフォームURL
 * @returns {Object} 接続情報
 */
function processFormUrlInput(formUrl) {
  try {
    { const denied = teacherOnlyError_(); if (denied) return denied; }
    // 1. URL検証
    if (!formUrl || typeof formUrl !== 'string') {
      return createErrorResponse('GoogleフォームのURLを入力してください');
    }

    // フォームURL形式チェック (canonical: isValidFormUrl — protocol/host/path 完全チェック)
    if (!isValidFormUrl(formUrl)) {
      return createErrorResponse('GoogleフォームのURLを入力してください');
    }

    // 2. フォームを開く
    let form;
    try {
      form = FormApp.openByUrl(formUrl);
    } catch (e) {
      logError_('connectDataSource.FormApp.openByUrl', e);
      return createErrorResponse(`フォームにアクセスできません: ${e.message}`);
    }

    const formTitle = form.getTitle();
    const formId = form.getId();
    const publishedUrl = form.getPublishedUrl();

    // 3. 回答先スプレッドシートを検出
    //
    // Why try-catch: form.getDestinationId() は destination 未設定時に null を返さず、
    //   "フォームに応答先がありません。" という例外を投げる仕様 (Apps Script Forms API)。
    //   教師が手動で作った Form は典型的に destination が無いので、例外も null と同等扱いにして
    //   下の !spreadsheetId 分岐で auto-create に流す。
    let spreadsheetId = null;
    try {
      spreadsheetId = form.getDestinationId();
    } catch (noDestErr) {
      // expected: "フォームに応答先がありません。" — 未設定なので auto-create に進む
      spreadsheetId = null;
    }
    let wasCreated = false;
    let spreadsheetUrl = '';
    let ss;

    // 4. スプレッドシートがなければ新規作成
    if (!spreadsheetId) {
      try {
        ss = SpreadsheetApp.create(formTitle + ' (回答)');
        spreadsheetId = ss.getId();
        spreadsheetUrl = ss.getUrl();
        form.setDestination(FormApp.DestinationType.SPREADSHEET, spreadsheetId);
        wasCreated = true;

      } catch (e) {
        logError_('connectDataSource.SpreadsheetApp.create', e);
        return createErrorResponse('スプレッドシートの作成に失敗しました: ' + e.message);
      }
    } else {
      try {
        ss = SpreadsheetApp.openById(spreadsheetId);
        spreadsheetUrl = ss.getUrl();
      } catch (e) {
        logError_('connectDataSource.SpreadsheetApp.openById', e);
        return createErrorResponse(`回答先スプレッドシートにアクセスできません: ${e.message}`);
      }
    }

    // 5. 回答シート名を特定（新規作成時は「シート1」、既存は回答シート）
    const sheets = ss.getSheets();
    const responseSheet = sheets.find(s =>
      s.getName().includes('フォームの回答') ||
      s.getName().toLowerCase().includes('form response')
    ) || sheets[0];

    const sheetName = responseSheet.getName();

    return {
      success: true,
      formId,
      formTitle,
      formUrl: publishedUrl,
      spreadsheetId,
      spreadsheetUrl,
      spreadsheetName: ss.getName(),
      sheetName,
      wasCreated,
      message: wasCreated ? '回答先スプレッドシートを作成しました' : null
    };

  } catch (error) {
    logError_('processFormUrlInput', error);
    return createErrorResponse('予期しないエラーが発生しました');
  }
}

/**
 * Validate header integrity for user's active sheet
 * @param {string} targetUserId - 対象ユーザーID（省略可能）
 * @returns {Object} 検証結果
 */
function validateHeaderIntegrity(targetUserId) {
  try {
    const currentEmail = getCurrentEmail();
    let targetUser = targetUserId ? findUserById_(targetUserId, { requestingUser: currentEmail }) : null;
    if (!targetUser && currentEmail) {
      targetUser = findUserByEmail_(currentEmail, { requestingUser: currentEmail });
    }

    if (!targetUser) {
      return createUserNotFoundError();
    }

    const config = getConfigOrDefault(targetUser.userId);

    if (!config.spreadsheetId || !config.sheetName) {
      return {
        success: false,
        error: 'Spreadsheet configuration incomplete'
      };
    }

    const dataAccess = openSpreadsheet(config.spreadsheetId, { context: 'dataApis.config' });
    const sheet = dataAccess && dataAccess.getSheet ? dataAccess.getSheet(config.sheetName) : null;
    if (!sheet) {
      return {
        success: false,
        error: 'Sheet not found'
      };
    }

    const { headers } = getSheetInfo(sheet);
    const normalizedHeaders = headers.map(header => String(header || '').trim());
    const emptyHeaderCount = normalizedHeaders.filter(header => header.length === 0).length;
    const valid = normalizedHeaders.length > 0 && emptyHeaderCount < normalizedHeaders.length;

    return {
      success: valid,
      valid,
      headerCount: normalizedHeaders.length,
      emptyHeaderCount,
      headers: normalizedHeaders,
      error: valid ? null : 'ヘッダー情報が不完全です'
    };
  } catch (error) {
    logError_('validateHeaderIntegrity', error);
    return createExceptionResponse(error);
  }
}


// =====================================================================
// 呼び出し元 (Session 認証済みユーザー) 自身の userId を解決するヘルパー。
// =====================================================================






/**
 * Shape the sheet-data result into the JSON-safe envelope the frontend expects.
 * Date values (raw timestamps from Sheets) are converted to ISO strings;
 * everything else is already JSON-serializable by construction.
 *
 * Why strip identity fields: showNames:false is meant to be anonymous, but the
 * frontend only hides name/email in the UI — the payload still carried them,
 * so any viewer could read peers' emails via DevTools. We now filter on the
 * server so the wire never sees the identity when identity is not permitted.
 * Admins and board owners always see everything (they can see raw sheet anyway).
 */
// getUserSheetData_ 失敗時に viewer へ返す標準 empty-board response。
//   複数の read 経路で同一だったのを集約。
function buildSheetDataErrorResult_(result) {
  if (result && result.busy) return result;   // BUSY はそのまま (受け手が busy で見分ける)
  return {
    success: false,
    error: result?.message || 'データ取得エラー',
    data: [],
    sheetName: result?.sheetName || '',
    header: result?.header || '問題'
  };
}

/**
 * 授業モードの「考える」フェーズでは、児童に他者の回答を返さない。
 *
 * Why UI ではなくサーバで落とすか: 「先入観より先に自分の考えを持つ」は授業の構造そのもの。
 *   画面のオーバーレイで隠すだけだと、読み込みの一瞬や DevTools で分布が見えてしまい、
 *   構造の保証にならない。データを渡さないことで初めて保証になる。
 *
 * 教師 (own board) と管理者は対象外 = 分布を投影して授業を進められる。
 * 自分の回答は返す (送信済みかどうかを本人が確認できるように)。
 *
 * @returns {Object} 元の result、または data を絞った複製
 */
/**
 * 授業中はボードの見出しをフェーズの問いにする。
 *
 * Why: 見出しは「回答列のヘッダー」から作る (getQuestionText_) が、授業モードの回答シートは
 *   列名が「横軸」「縦軸」なので、ボードの上に「横軸」と出ていた。児童にも教師にも意味がない。
 *   授業中は問い (phase.question) が見出しの実体。無ければフェーズ名。
 *   授業中でなければ元の result を返す (掲示板モードに影響しない)。
 */
function __applyLessonHeader_(result, targetUserId, phaseArg) {
  try {
    if (!result || !result.success) return result;
    if (typeof __getViewerLessonPhase_ !== 'function') return result;
    const phase = (phaseArg !== undefined) ? phaseArg : __getViewerLessonPhase_(targetUserId);
    // lessonPhase を応答に載せる (null = 授業中でない)。
    //   Why: 初回表示で getNotificationUpdate を別に呼んでフェーズを取っていたが、
    //   同じ判定をここで既にしている。1 往復減り、軸ラベルとフェーズが同じ応答で届くので
    //   「フェーズが先に来て軸ラベルが空のまま描く」順序問題も消える。
    if (!phase) return Object.assign({}, result, { lessonPhase: null });
    const title = String(phase.question || phase.phaseName || '').trim();
    return Object.assign({}, result, { lessonPhase: phase }, title ? { header: title } : {});
  } catch (error) {
    // 見出しは装飾なので、判定できなければ元のまま出す。
    logError_('__applyLessonHeader_', error);
    return result;
  }
}

function __maskOthersDuringInputPhase_(result, targetUserId, viewerEmail, isOwnBoard, isAdmin, phaseArg) {
  try {
    if (isOwnBoard || isAdmin) return result;
    if (typeof __getViewerLessonPhase_ !== 'function') return result;
    const phase = (phaseArg !== undefined) ? phaseArg : __getViewerLessonPhase_(targetUserId);
    // フェーズを判定できなかった (読み込み失敗) ときは「授業中でない」と同じにせず、自分の行だけを返す。
    //   Why: 「考える」の最中に読みが失敗すると、他の児童の回答がそのまま見えていた。
    const unknown = !phase && typeof __lessonPhaseUnknown_ === 'function' && __lessonPhaseUnknown_(targetUserId);
    // 終えた授業のシートにボードがつながったまま (公開のまま) なら、自分の行だけを返す。
    //   Why: 終えると学級の絞り込みも外れ、まだその授業をしていない学級の児童に前の学級の回答が見えた。
    const ended = !phase && typeof __viewerOnEndedLesson_ === 'function' && __viewerOnEndedLesson_(targetUserId);
    if (ended) {
      const all = Array.isArray(result.data) ? result.data : [];
      const self = String(viewerEmail || '').trim().toLowerCase();
      return Object.assign({}, result, { data: all.filter(r => r && self && String(r.email || '').trim().toLowerCase() === self) });
    }
    // 「出会う」で、まだ「考える」を送っていない児童にも隠す (送ってから見る)。
    //   Why: 教師は全員を待たずに出会うへ進める。遅い子は出会うの間に送れる (__lessonLateInputOf_) ので、
    //   送る前に分布が見えると、他の考えに寄せて書けてしまう。出会うのボードは考えるのシートなので、
    //   自分の行があるか = 送ったか。
    const lateGate = !unknown && phase && phase.screenRole === 'browse' && phase.lateInput;
    if (!unknown && !lateGate && (!phase || (phase.screenRole !== 'input' && phase.screenRole !== 'reinput'))) return result;

    const rows = Array.isArray(result.data) ? result.data : [];
    const me = String(viewerEmail || '').trim().toLowerCase();
    const mine = rows.filter(r => r && String(r.email || '').trim().toLowerCase() === me);
    if (lateGate && mine.length > 0) return result;
    return Object.assign({}, result, { data: mine });
  } catch (error) {
    // 判定できないときは「見せない」側に倒さない: 授業モードでなければ通常のボードなので、
    //   ここで空配列を返すと掲示板が壊れる。元データをそのまま通す。
    logError_('__maskOthersDuringInputPhase_', error);
    return result;
  }
}

/**
 * 授業モード (native) の児童には、授業の対象クラスの回答だけを返す。
 *
 * Why: 1 つの授業・1 組の回答シートに 4 学級分がたまる運用で、児童はクラス選択で他の学級の
 *   位置と理由を見られた。後の学級は自分の授業の前に答えを見られ、「出会う」では議論の相手で
 *   ない 100 人分の多数派が見えた。見る範囲は児童の選択ではなくアプリが決める (見せない順序)。
 *   対象クラスは授業のクラス一覧 (ランナーで授業中にも直せる) を「今日の学級」として使う。
 *
 * 規則:
 *   - 教師 (own board) / 管理者には全学級を返す (見取り・投影はこれまでどおり)
 *   - 授業中でない / Form 経由の授業 / クラス一覧が空なら何もしない (掲示板モードは無変更)
 *   - 自分の行は対象クラス外でも返す (自分の記録が消えたように見せない)
 *   - クラス欄が空の行は返さない (どの学級のものか分からない回答を見せない)
 *
 * cache から取り出したあとに viewer ごとにかける (__maskOthersDuringInputPhase_ と同じ位置)。
 *   Sheets への読み取りは増えない。
 */
function __limitRowsToLessonClasses_(result, viewerEmail, isOwnBoard, isAdmin, phase) {
  try {
    if (isOwnBoard || isAdmin) return result;
    if (!result || !phase) return result;
    // phase.classes は __lessonTargetClasses_ で正規化済み (対象クラスの唯一の定義)。
    const classes = Array.isArray(phase.classes) ? phase.classes.map(c => String(c).trim()).filter(Boolean) : [];
    if (classes.length === 0) return result;
    const rows = Array.isArray(result.data) ? result.data : [];
    const me = String(viewerEmail || '').trim().toLowerCase();
    const isMine = (r) => Boolean(r && me && String(r.email || '').trim().toLowerCase() === me);
    // 対象クラスの行 (教師の回答一覧と同じ __rowsInClasses_) + 自分の行。順序は元のまま保つ。
    const inScope = new Set(typeof __rowsInClasses_ === 'function'
      ? __rowsInClasses_(rows, classes)
      : rows.filter(r => r && classes.indexOf(String(r.class || '').trim()) >= 0));
    const kept = rows.filter(r => r && (inScope.has(r) || isMine(r)));
    return Object.assign({}, result, { data: kept });
  } catch (error) {
    // 判定できないときは元のまま通す (__maskOthersDuringInputPhase_ と同じ方針。掲示板を壊さない)。
    logError_('__limitRowsToLessonClasses_', error);
    return result;
  }
}

// 「ほかの児童に見せない」を押したばかりの回答 (シート + 児童のメール) を、短い間だけ覚える。
//   Why: 児童の読み込みは、新しい版を読んでいる間・読みに失敗している間、直前の結果 (LATEST。
//   key に版が入らず 60 秒残る) を返す。それは押す前の行なので印が無く、絞り込みを通ってしまう。
//   直前の結果を返すときだけこの覚えを見て、印を付け直す (ふだんの読み込みでは cache を読まない)。
//   Why 回答ごとに 1 つの key か: 1 つの一覧を読んで書き戻すと、2 つを同時に押したとき片方を
//   取りこぼす。Why シートも key に入れるか: 次のフェーズ (別のシート) の回答まで隠さないため。
const RECENTLY_HIDDEN_TTL_SEC = 120;   // LATEST (60 秒) より長く
function recentlyHiddenKey_(userId, sheetName, email) {
  const text = String(sheetName || '') + '|' + String(email || '').trim().toLowerCase();
  let h = 5381;
  for (let i = 0; i < text.length; i++) h = ((h << 5) + h + text.charCodeAt(i)) | 0;
  return 'bhr_' + userId + '_' + (h >>> 0).toString(36) + '_' + text.length.toString(36);
}

function noteRecentlyHidden_(userId, sheetName, email, hidden) {
  if (!userId || !sheetName || !String(email || '').trim() || typeof CacheService === 'undefined') return;
  try {
    const cache = CacheService.getScriptCache();
    const key = recentlyHiddenKey_(userId, sheetName, email);
    if (hidden) cache.put(key, '1', RECENTLY_HIDDEN_TTL_SEC); else cache.remove(key);
  } catch (error) {
    // 黙って落とさない: 覚え損ねると、隠した回答が直前の結果からほかの児童に最大 60 秒出うる。
    console.warn('noteRecentlyHidden_ failed (a just-hidden answer may show from a stale board read):', error && error.message);
  }
}

function markRecentlyHiddenRows_(result, userId, sheetName) {
  try {
    if (!result || !Array.isArray(result.data) || !sheetName || typeof CacheService === 'undefined') return result;
    const keyOf = (r) => (r && r.email) ? recentlyHiddenKey_(userId, sheetName, r.email) : '';
    const keys = Array.from(new Set(result.data.map(keyOf).filter(Boolean)));
    if (keys.length === 0) return result;
    const found = CacheService.getScriptCache().getAll(keys) || {};
    if (Object.keys(found).length === 0) return result;
    return Object.assign({}, result, {
      data: result.data.map(r => (keyOf(r) && found[keyOf(r)]) ? Object.assign({}, r, { hidden: true }) : r)
    });
  } catch (error) {
    console.warn('markRecentlyHiddenRows_ failed (a just-hidden answer may show from a stale board read):', error && error.message);
    return result;
  }
}

function buildSafePublishedDataResult_(result, config, viewerContext = {}) {
  const displaySettings = (config && config.displaySettings) || DEFAULT_DISPLAY_SETTINGS;
  const includeIdentity = Boolean(
    viewerContext.isAdmin || viewerContext.isOwnBoard || displaySettings.showNames
  );
  // 共有 cache の行は voters (投票者一覧) を持つ。ここで閲覧者ごとの reacted に変換し、voters は落とす。
  const viewerRows = (typeof applyViewerReactions_ === 'function')
    ? applyViewerReactions_(Array.isArray(result.data) ? result.data : [], viewerContext.email || null)
    : (Array.isArray(result.data) ? result.data : []);
  // 「ほかの児童に見せない」にした回答 (hidden) は、本人以外には返さない。先生のボードにも返さない
  //   (電子黒板に映るため。先生は管理パネルの回答一覧で見る)。本人には今までどおり返し、
  //   印そのものは誰にも載せない (本人が気づく手がかりを画面に渡さない)。
  //   Why ここか: 行は閲覧者で共有する cache に全件入っている。ボードへ返す出口はここ 1 つ。
  const viewerKey = String(viewerContext.email || '').trim().toLowerCase();
  //   例外は授業の記録 (アーカイブ) を取るとき (viewerContext.includeHidden)。記録は先生だけが
  //   見るので全件を残す。getPublishedSheetData が所有者・管理者のときだけ立てる。
  const rows = (Array.isArray(viewerRows) ? viewerRows : []).filter(item =>
    viewerContext.includeHidden === true || !(item && item.hidden)
    || (Boolean(viewerKey) && String(item.email || '').trim().toLowerCase() === viewerKey));

  // Why: 可視化モード（M1/M2）で同一児童の再投稿を「揺らぎ」として追跡するために
  //      仮名化された emailHash を全モードで wire に乗せる。生メアドは showNames=false なら除去。
  //      includeIdentity=true のときも emailHash は重複して載せるが、ペイロード増は <10B/row なので無視できる。
  const hashScope = boardHashScope_(config);
  const safeData = rows.map(item => {
    if (typeof item !== 'object' || item === null) return item;
    const cleaned = {};
    const rawEmail = item.email;
    for (const key in item) {
      if (!includeIdentity && (key === 'email' || key === 'name')) continue;
      if (key === 'hidden') continue;
      const v = item[key];
      cleaned[key] = v instanceof Date ? v.toISOString() : v;
    }
    // emailHash は両モードで載せる（揺らぎ追跡のため）
    if (typeof rawEmail === 'string' && rawEmail) {
      cleaned.emailHash = emailToShortHash_(rawEmail, hashScope);
    }
    return cleaned;
  });

  // Why: boardMode='auto' のとき、columnMapping から最適モードを推論。
  //      これでフロントは 'board'/'numberline'/'matrix' のいずれかを必ず受け取れる。
  //      列構成が変わっても教師が再設定する必要がないようにする UX 配慮。
  const columnMapping = (config && config.columnMapping) || {};
  const hasNumericX = typeof columnMapping.numericX === 'number' && columnMapping.numericX >= 0;
  const hasNumericY = typeof columnMapping.numericY === 'number' && columnMapping.numericY >= 0;
  const rawMode = displaySettings.boardMode || 'auto';
  let effectiveMode;
  if (rawMode === 'auto') {
    if (hasNumericX && hasNumericY) effectiveMode = 'matrix';
    else if (hasNumericX) effectiveMode = 'numberline';
    else effectiveMode = 'board';
  } else {
    effectiveMode = rawMode;
  }

  // 軸ラベル・象限ラベル・揺らぎ追跡フラグを wire に同梱
  const axisConfig = {
    xAxisLabels: (config && config.xAxisLabels) || null,
    yAxisLabels: (config && config.yAxisLabels) || null,
    matrixQuadrantLabels: (config && config.matrixQuadrantLabels) || null,
    allowResubmit: Boolean(config && config.allowResubmit),
    // 数値レンジは列マッピングからは取れないので、表示側でデータから推定。
    // ただし min=1,max=5 の慣例値を default として送る（Forms 線形尺度の既定）。
    defaultMin: 1,
    defaultMax: 5
  };

  // 閲覧者が所有者/管理者かどうか。client の UI 表示判定に使う。
  const isPrivilegedViewer = Boolean(viewerContext.isAdmin || viewerContext.isOwnBoard);

  // viewer がティーチャー権限を持つかの最終フラグ。client 側で UI 表示判定に使う。
  // server 側で判定する方が改ざんに強い（client の window.isEditor は信用しない）。
  const viewerIsTeacher = isPrivilegedViewer;

  // Why: 生徒の「回答フォーム」ボタンを polling のたびに最新値に更新するため、
  //      formUrl と formTitle を wire に載せる。授業のフェーズが進んで config の
  //      formUrl が変わったとき、5 秒以内に生徒のボタンも切替わる（教師との同期）。
  //      formUrl は config に元から保存されている情報なので追加のセキュリティリスクなし。
  const formMeta = {
    formUrl: (config && typeof config.formUrl === 'string') ? config.formUrl : '',
    formTitle: (config && typeof config.formTitle === 'string') ? config.formTitle : ''
  };

  return {
    success: true,
    data: safeData,
    header: String(result.header || result.sheetName || '回答一覧'),
    sheetName: String(result.sheetName || 'Sheet1'),
    displaySettings: { ...displaySettings, boardMode: effectiveMode },
    axisConfig,
    formMeta,
    viewerIsTeacher,
    // 閲覧者自身の仮名 (行の emailHash と同じ salt)。児童が分布の中で自分の点を見つけるため。
    //   自分のハッシュだけなので他者の同定には使えない。行の hash と同じ関数を 1 回呼ぶだけ。
    viewerEmailHash: (viewerContext.email && typeof emailToShortHash_ === 'function')
      ? (emailToShortHash_(viewerContext.email, boardHashScope_(config)) || null) : null,
    // 授業中の現在フェーズ (null = 授業中でない)。undefined は「判定していない」(review 等)。
    ...(result.lessonPhase !== undefined ? { lessonPhase: result.lessonPhase } : {}),
    // stampede guard が「直前の結果」を返した (1 つ前の版)。受け手は読み直し保留を保つ。
    ...(result.stale === true ? { stale: true } : {})
  };
}

// =========================================================================
// board data cache (viewer 経路の SA トラフィック削減)
// =========================================================================
//
// 設計:
//   - viewer (= 非 admin 非 owner) の getPublishedSheetData 結果を 10 秒 cache
//   - reaction/highlight write 時に bumpBoardDataVersion_ で version をインクリメント
//     → 旧 version の cache key は即 stale (実質 invalidation)
//   - owner/admin はキャッシュせず (編集中の即時反映を優先)
//   - viewer のフィルタ/ソート違いは別 key で保存
//
// 効果: 700 viewer × 5s polling = 8400 req/min を ~700-800 req/min まで削減 (~10x)。

// 12 秒は polling 8 秒 (page.js.html) と整合させて、 1 polling 周期で最低 1 回は cache hit
// するよう設計。 viewer reaction の bumpBoardDataVersion_ で即時 invalidate されるので、
// 自分のリアクションが「TTL 待ち」 で消えない。
const BOARD_DATA_CACHE_TTL_SEC = 12;
// stampede 防止 (withStampedeGuard_): version が上がった瞬間の同時 miss で 1 件だけが読み、
//   残りは直前の結果 (LATEST, 60 秒) を返す。授業モードでは児童の投稿ごとに version が
//   上がるので、これが無いと投稿 1 件ごとに全員分の read が走る。
const BOARD_DATA_LATEST_TTL_SEC = 60;
const BOARD_DATA_FLIGHT_TTL_SEC = 8;
// 読みが失敗 (429 等) したあと、誰も読み直さない秒数。1 poll 周期 (5s) より長く、quota の
//   分単位の回復が少しでも進む長さ。長すぎると児童の「出会う」が空のまま止まる。
const BOARD_DATA_FAIL_TTL_SEC = 8;

// Board cache key prefixes (集約。 hardcoded string を排除して typo 防止)。
const BOARD_CACHE_KEYS_ = {
  DATA: 'board_data:',       // viewer ごとの board read 結果 (key: ssId + version + filter + sort)
  DATA_VERSION: 'board_data_ver:',  // ボード単位の cache invalidator (key: userId)
  LATEST: 'board_data_latest:',     // version に依らない直前の結果 (stampede 中の stale 応答用)
  FLIGHT: 'board_data_flight:'      // 「いま誰かが読んでいる」フラグ
};

// ---- cache 用の行表現 (wire の形は変えない) ----
// Why: ScriptCache は 1 value 100KB。行には answer と同じ値の opinion、常に false の isEmpty、
//   timestamp から作れる formattedTimestamp が載っていて、150〜250 行で JSON が 100KB を超え
//   「cache に入らない → 毎 poll が Sheets を読む」になっていた (2026-10 監査)。cache に書くときは
//   派生 3 項目を落として gzip+base64 にし、読むときに元の形へ戻す。受け手
//   (buildSafePublishedDataResult_ / page.js) は何も変わらない。
//   gzip が使えない環境 (test sandbox) では派生項目を落とすだけの形で書く。
function packBoardDataForCache_(res) {
  if (!res || typeof res !== 'object' || !Array.isArray(res.data)) return res;
  const rows = res.data.map((item) => {
    if (!item || typeof item !== 'object') return item;
    const out = {};
    for (const k in item) {
      if (k === 'opinion' && item.opinion === item.answer) continue;
      if (k === 'isEmpty' && item.isEmpty === false) continue;
      if (k === 'formattedTimestamp' && ('timestamp' in item)) continue;
      out[k] = item[k];
    }
    return out;
  });
  const slim = Object.assign({}, res, { data: rows });
  const gz = (typeof gzipTextToBase64_ === 'function') ? gzipTextToBase64_(JSON.stringify(slim)) : null;
  return gz ? { __boardGz: gz, rows: rows.length } : { __boardSlim: slim };
}

function unpackBoardDataFromCache_(cached) {
  if (!cached || typeof cached !== 'object') return cached;
  let slim = null;
  if (typeof cached.__boardGz === 'string') {
    const text = (typeof gunzipBase64ToText_ === 'function') ? gunzipBase64ToText_(cached.__boardGz) : null;
    slim = text ? safeJsonParse_(text, null) : null;
    if (!slim) return null; // 読めない値は miss 扱い (次の読みが書き直す)
  } else if (cached.__boardSlim && typeof cached.__boardSlim === 'object') {
    slim = cached.__boardSlim;
  } else {
    return cached; // 旧形式 (圧縮前のそのままの結果)。TTL 12 秒で自然に消える
  }
  if (!Array.isArray(slim.data)) return slim;
  const canFormat = typeof formatTimestamp === 'function';
  const rows = slim.data.map((item) => {
    if (!item || typeof item !== 'object') return item;
    const out = Object.assign({}, item);
    if (!('opinion' in out)) out.opinion = ('answer' in out) ? out.answer : '';
    if (!('isEmpty' in out)) out.isEmpty = false;
    if (('timestamp' in out) && !('formattedTimestamp' in out)) {
      out.formattedTimestamp = canFormat ? formatTimestamp(out.timestamp) : '';
    }
    return out;
  });
  return Object.assign({}, slim, { data: rows });
}

function getBoardDataVersion_(userId) {
  if (typeof CacheService === 'undefined') return '0';
  try {
    const cache = CacheService.getScriptCache();
    return String(cache.get(BOARD_CACHE_KEYS_.DATA_VERSION + userId) || '0');
  } catch (_) { return '0'; }
}

// email は大文字小文字を区別しない。 owner 判定 (isOwnBoard) で case 差により所有者を
// viewer と誤判定 → 非公開ボードで誤って deny するのを防ぐ。
function sameEmail_(a, b) {
  return String(a || '').toLowerCase().trim() === String(b || '').toLowerCase().trim();
}

function bumpBoardDataVersion_(userId) {
  if (!userId || typeof CacheService === 'undefined') return;
  // 番号を足すのではなく毎回新しい値にする。Why: 読んで +1 して書く形だと、児童の送信が重なったとき
  //   2 人とも同じ番号を書き、後の送信の前に読んだ人がその番号で古いボードを覚え続けた。比べるのは
  //   「前回と違うか」だけ (page.js.html __handleBoardVersion) なので、大小は要らない。
  try {
    CacheService.getScriptCache().put(BOARD_CACHE_KEYS_.DATA_VERSION + userId,
      Date.now().toString(36) + Math.random().toString(36).slice(2, 8), 3600);
  } catch (_) { /* 呼び出し側 (submit 等) が失敗を warn に残す。ここで投げると書き込み自体が失敗扱いになる */ }
}

/**
 * publish 状態遷移時の board 関連 cache を一括無効化する (v2865 DRY)。
 *   publishApp と __applyPublishStateChange_ の 2 経路が共有する mechanism。
 *   「いつ呼ぶか」(状態変化時のみ / publish 時のみ 等) は呼び出し側の policy で、 ここは
 *   「何を無効化するか」だけを持つ:
 *     - primary spreadsheetId + 旧 profiles の spreadsheetId のアクセス判定 cache
 *     - userId 単位の board data version (全 filter/sort を一度に stale 化)
 *   typeof guard は GAS multi-file 環境で別ファイルの helper が test 単独 load 時に未定義でも
 *   落ちないため (既存 bumpBoardDataVersion_ 呼び出しと同じ方針)。
 * @param {Object} config - 対象ボードの config (spreadsheetId / 旧 profiles を参照)
 * @param {string} userId
 */
function invalidateBoardCaches_(config, userId) {
  if (config && typeof invalidateAccessDecisionCache_ === 'function') {
    if (config.spreadsheetId) {
      try { invalidateAccessDecisionCache_(config.spreadsheetId); } catch (_) { /* ignore */ }
    }
    if (Array.isArray(config.profiles)) {
      for (const p of config.profiles) {
        if (p && p.spreadsheetId) {
          try { invalidateAccessDecisionCache_(p.spreadsheetId); } catch (_) { /* ignore */ }
        }
      }
    }
  }
  if (userId && typeof bumpBoardDataVersion_ === 'function') {
    try { bumpBoardDataVersion_(userId); } catch (_) { /* ignore */ }
  }
}

// 直前の結果 (LATEST) の key に入れる「接続先と設定の世代」。LATEST は version に依らないので、これが無いと
//   接続先のシートを切り替えた直後に、前のシートのデータを新しい設定 (たとえば showNames:true) のまま
//   児童に返しうる。config が無い呼び出しは空 (= 従来どおり)。
function boardSourceTag_(config) {
  const c = config || {};
  const src = String(c.spreadsheetId || '') + '|' + String(c.sheetName || '') + '|' + String(c.etag || '');
  if (src === '||') return '';
  try {
    const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, src, Utilities.Charset.UTF_8);
    let hex = '';
    for (let i = 0; i < 8; i++) {
      const b = bytes[i] & 0xff;
      hex += (b < 16 ? '0' : '') + b.toString(16);
    }
    return hex;
  } catch (_) {
    // digest が使えない (テスト単独 load 等) ときは素の値。cache key の長さ上限 (250) を超えないよう切る
    return src.slice(0, 120);
  }
}

function boardDataCacheKey_(userId, options) {
  const ver = getBoardDataVersion_(userId);
  const filter = options.classFilter || '_';
  const sort = options.sortBy || 'newest';
  return `${BOARD_CACHE_KEYS_.DATA}${userId}:${ver}:${filter}:${sort}`;
}

/**
 * @param {string} userId
 * @param {Object} options - classFilter / sortBy (cache key の一部)
 * @param {Function} loader
 * @param {Object} [guardOpts]
 * @param {Object} [guardOpts.config] - ボードの設定。直前の結果 (LATEST) を接続先と設定の世代で分ける
 * @param {boolean} [guardOpts.allowStale=true] - 他が読んでいる間に直前の結果を返してよいか。
 *   教師 (owner / admin) は false: 授業のフェーズ切替はこの応答を snapshot として凍結するので、
 *   投稿の直後に古い分布を掴んではいけない。児童の polling は true でよい。
 */
function withBoardDataCache_(userId, options, loader, guardOpts) {
  if (typeof CacheService === 'undefined') return loader();
  const allowStale = !(guardOpts && guardOpts.allowStale === false);
  const key = boardDataCacheKey_(userId, options);
  const filter = options.classFilter || '_';
  const sort = options.sortBy || 'newest';
  // ScriptCache の 100KB / value 制限超を防ぐのは helpers.js saveToCacheWithSizeCheck_ に集約。
  //   partial (時間切れで途中まで) は cache しない: 欠けた板を 12 秒間全員に配ってしまう。
  const isCacheable = (res) => Boolean(res && res.success && !res.partial);

  if (typeof withStampedeGuard_ !== 'function') {
    // test 単独 load (helpers.js 不在) のための素朴な経路。本番は必ず guard を通る。
    let cache = null;
    try { cache = CacheService.getScriptCache(); } catch (_) { /* cache 不通は機能的に無害 (次回再計算) */ }
    if (!cache) return loader();
    try {
      const parsed = unpackBoardDataFromCache_(safeJsonParse_(cache.get(key), null));
      if (parsed) return parsed;
    } catch (_) { /* 壊れた値は読み直しで回復する */ }
    const fresh = loader();
    if (isCacheable(fresh)) saveToCacheWithSizeCheck_(key, packBoardDataForCache_(fresh), BOARD_DATA_CACHE_TTL_SEC);
    return fresh;
  }

  // Why stale を許すか: viewer の polling は「新着があるか」を見るだけで、数秒古い分布を
  //   1 周期だけ見ても授業は壊れない。逆に 30 人が同時に実体を読むと quota が焼けて
  //   全員が止まる。待つ (waitMs) のは stale すら無い初回だけ。
  // Why busy を返すか: 待っても埋まらないとき「自分で読む」と、読みが 429 で失敗した瞬間に
  //   全員が読みに行って quota が戻らない (2026-09-30 の「出会う」5 分間 429)。混んでいる間は
  //   BUSY を返し、児童の画面は次の poll で読み直す (advanceLessonPhase が「出会う」に入る前に
  //   cache を温めるので、通常はここに来ない)。
  return withStampedeGuard_({
    key,
    ttl: BOARD_DATA_CACHE_TTL_SEC,
    loader,
    isCacheable,
    flightKey: `${BOARD_CACHE_KEYS_.FLIGHT}${userId}:${filter}:${sort}`,
    flightTtl: BOARD_DATA_FLIGHT_TTL_SEC,
    latestKey: `${BOARD_CACHE_KEYS_.LATEST}${userId}:${boardSourceTag_(guardOpts && guardOpts.config)}:${filter}:${sort}`,
    latestTtl: BOARD_DATA_LATEST_TTL_SEC,
    allowStale,
    waitMs: 500,
    waitTries: 6,
    failTtl: BOARD_DATA_FAIL_TTL_SEC,
    busyValue: boardDataBusyResult_(),
    pack: packBoardDataForCache_,
    unpack: unpackBoardDataFromCache_
  });
}

// 「いま混んでいる」応答。success:false だが読みの失敗ではないので、受け手は busy で見分けて
//   何も出さず次の poll で読み直す (page.js loadSheetData / __handleBoardVersion)。
function boardDataBusyResult_() {
  return createErrorResponse('いま混み合っています。数秒後にもう一度読み込みます', [],
    { error: 'BUSY', busy: true, sheetName: '', header: '' });
}

/**
 * 「出会う」に入る直前に、児童が最初の poll で読む cache を教師の実行で温める。
 *
 * Why: 「考える」の間は誰もボードを読まないので直前の結果 (latest) が無く、フェーズ切替の
 *   直後に 30 人が同時に miss して全員が読み、429 になっていた (2026-09-30)。教師の 1 実行が
 *   クラスごと (児童は自分のクラスで絞る) + 全体 (教師の電子黒板) を読んでおけば、児童は
 *   全員 cache hit で入れる。version は config patch で上がった後なので、ここで書いた key を
 *   児童がそのまま読む。失敗しても切替は成立している (児童側は BUSY → 次の poll で読み直す)。
 *
 * @param {string} userId - ボードの所有者 (教師)
 * @param {string} teacherEmail
 * @param {string[]} classes - 授業に登録されたクラス
 * @returns {{warmed: number, failed: number}}
 */
function prewarmBoardDataCache_(userId, teacherEmail, classes) {
  const out = { warmed: 0, failed: 0 };
  const access = resolveViewerBoardAccess_(userId, teacherEmail, false);
  if (!access.ok) return out;
  const { targetUser, config } = access;
  const filters = [undefined].concat((Array.isArray(classes) ? classes : []).map(String).filter(Boolean));
  for (const classFilter of filters) {
    const options = { classFilter, sortBy: 'newest', includeTimestamp: true, adminMode: true, requestingUser: teacherEmail };
    const res = withBoardDataCache_(userId, options, () =>
      getUserSheetData_(userId, options, targetUser, config), { allowStale: false, config });
    if (res && res.success) out.warmed++; else out.failed++;
  }
  return out;
}

/**
 * 公開ボード閲覧系エンドポイント (getPublishedSheetData / getNotificationUpdate) が共有する
 *   認可プリアンブル。 owner 解決 + config 取得 + 公開ゲートを 1 箇所に集約し、 endpoint 間の
 *   微妙な分岐差 (preloadedAuth 漏れ・公開判定漏れ等) を構造的に防ぐ (v2865 / DRY)。
 *   各 endpoint は ok=false の reason を見て自前の error envelope を組む。
 * @param {string} targetUserId
 * @param {string} email - 呼び出し元 (viewer) email
 * @param {boolean} isAdmin - システム管理者か (事前計算済を渡す)
 * @returns {{ok:true, targetUser:Object, config:Object, isOwnBoard:boolean} | {ok:false, reason:('not_found'|'denied')}}
 */
function resolveViewerBoardAccess_(targetUserId, email, isAdmin) {
  // accessProbe: 見つかったが見せられない (非公開 / 無効化) ときに denied が立つ。
  //   null の理由を分けるだけで、拒否したユーザーの中身は受け取らない。
  const accessProbe = {};
  const targetUser = findPublishedBoardOwner_(targetUserId, email, { preloadedAuth: { email, isAdmin }, accessProbe });
  if (!targetUser) return { ok: false, reason: accessProbe.denied ? 'denied' : 'not_found' };
  const config = getConfigOrDefault(targetUser.userId, targetUser);
  const isOwnBoard = sameEmail_(targetUser.userEmail, email);
  if (!isAdmin && !isOwnBoard && !config.isPublished) return { ok: false, reason: 'denied' };
  return { ok: true, targetUser, config, isOwnBoard };
}

/**
 * 統合API: フロントエンド用データ取得（最適化版・クロスユーザー対応）
 * @param {string} classFilter - クラスフィルター
 * @param {string} sortOrder - ソート順
 * @param {boolean} adminMode - 管理者モード
 * @param {string} targetUserId - 対象ユーザーID
 * @returns {Object} フロントエンド期待形式のデータ
 */
// cache key と filter に入る文字列の入口検証。長い / 文字列でない値は cache.put を throw させ
//   (黙って非 cache になる)、値の種類ごとに別 cache と別 Sheets read を生む。
const BOARD_SORT_ORDERS_ = Object.freeze(['newest', 'oldest', 'timestamp', 'random', 'score', 'class', 'name']);
function normalizeClassFilter_(v) {
  if (typeof v !== 'string') return null;
  const t = v.trim();
  if (!t || t.length > 50) return null;
  return t;
}
function normalizeSortOrder_(v) {
  return (typeof v === 'string' && BOARD_SORT_ORDERS_.indexOf(v) !== -1) ? v : 'newest';
}

/**
 * @param {Object} [internalOpts] - { includeHidden }: 「ほかの児童に見せない」にした回答も返す。
 *   授業の記録 (__captureSnapshot_) 用。所有者・管理者のときだけ効く (児童が渡しても無視する)。
 */
function getPublishedSheetData(classFilter, sortOrder, adminMode, targetUserId, internalOpts) {
  classFilter = normalizeClassFilter_(classFilter);
  sortOrder = normalizeSortOrder_(sortOrder);
  adminMode = adminMode || false;
  targetUserId = (typeof targetUserId === 'string' && targetUserId.trim()) ? targetUserId.trim() : null;

  try {
    const adminAuth = getBatchedAdminAuth({ allowNonAdmin: true });
    if (!adminAuth.success || !adminAuth.authenticated) {
      return {
        success: false,
        error: 'Authentication required',
        data: [],
        sheetName: '',
        header: '認証エラー'
      };
    }

    const { email: viewerEmail, isAdmin: isSystemAdmin } = adminAuth;

    if (targetUserId) {
      const access = resolveViewerBoardAccess_(targetUserId, viewerEmail, isSystemAdmin);
      if (!access.ok) {
        if (access.reason === 'not_found') {
          logError_('getPublishedSheetData', new Error('Target user not found'), { targetUserId, viewer: (typeof maskEmailForLog_ === 'function' ? maskEmailForLog_(viewerEmail) : '-') });
          return createErrorResponse('Target user not found', [], { sheetName: '', header: 'ユーザーエラー' });
        }
        return createErrorResponse('このボードは未公開です', [], { sheetName: '', header: '未公開' });
      }
      const { targetUser, config: targetUserConfig, isOwnBoard } = access;

      const options = {
        classFilter: classFilter !== 'すべて' ? classFilter : undefined,
        sortBy: sortOrder || 'newest',
        includeTimestamp: true,
        adminMode: isSystemAdmin || isOwnBoard,
        requestingUser: viewerEmail,
        preloadedAuth: { email: viewerEmail, isAdmin: isSystemAdmin }
      };

      // 授業のフェーズ判定は 1 回だけ (cache 可否 / mask / 見出し / 応答の lessonPhase で共有)。
      const lessonPhase = (typeof __getViewerLessonPhase_ === 'function')
        ? __getViewerLessonPhase_(targetUser.userId)
        : null;

      // viewer (= 非 admin かつ 非 owner) のみ board data を 10s 短期 cache。
      // 700 viewer × 5s polling = 8400 req/min を ~700-800 req/min まで圧縮する。
      // owner/admin はキャッシュせず (編集中の即時反映が必要)。 reaction/highlight write 後は
      // bumpBoardDataVersion_ で version が増え、 旧 cache key は自動 stale。
      // 授業モード (native 入力) 中は教師も cache を使う (getNotificationUpdate と同じ理由:
      //   投稿は submitLessonAnswer がアプリ内で version を上げるので、cache でも新着は即時に見える。
      //   電子黒板の教師画面が 5 秒ごとに実体を読み続けると、児童 30 人の送信集中と重なって焼ける)。
      const isViewerOnly = !isSystemAdmin && !isOwnBoard;
      const useCache = isViewerOnly || Boolean(lessonPhase);
      const cacheableResult = useCache
        ? withBoardDataCache_(targetUser.userId, options, () =>
            getUserSheetData_(targetUser.userId, options, targetUser, targetUserConfig),
            { allowStale: isViewerOnly, config: targetUserConfig })
        : getUserSheetData_(targetUser.userId, options, targetUser, targetUserConfig);

      // 直前の結果 (stale) は「見せない」を押す前の行かもしれない。押したばかりの回答には印を付け直す。
      const result = (cacheableResult && cacheableResult.stale)
        ? markRecentlyHiddenRows_(cacheableResult, targetUser.userId, targetUserConfig && targetUserConfig.sheetName)
        : cacheableResult;

      if (!result || !result.success) return buildSheetDataErrorResult_(result);

      return buildSafePublishedDataResult_(
        __applyLessonHeader_(
          __maskOthersDuringInputPhase_(
            __limitRowsToLessonClasses_(result, viewerEmail, isOwnBoard, isSystemAdmin, lessonPhase),
            targetUser.userId, viewerEmail, isOwnBoard, isSystemAdmin, lessonPhase),
          targetUser.userId,
          lessonPhase
        ),
        targetUserConfig,
        {
          isAdmin: isSystemAdmin, isOwnBoard, email: viewerEmail,
          includeHidden: Boolean(internalOpts && internalOpts.includeHidden === true) && (isSystemAdmin || isOwnBoard)
        }
      );
    }

    const user = findUserByEmail_(viewerEmail, {
      requestingUser: viewerEmail,
      adminMode: isSystemAdmin,
      ignorePermissions: isSystemAdmin,
      preloadedAuth: { email: viewerEmail, isAdmin: isSystemAdmin }
    });

    if (!user) {
      logError_('getPublishedSheetData', new Error('User not found (self-access)'), { viewer: (typeof maskEmailForLog_ === 'function' ? maskEmailForLog_(viewerEmail) : '-') });
      return {
        success: false,
        error: 'User not found',
        data: [],
        sheetName: '',
        header: 'ユーザーエラー'
      };
    }

    const userConfig = getConfigOrDefault(user.userId, user);

    const options = {
      classFilter: classFilter !== 'すべて' ? classFilter : undefined,
      sortBy: sortOrder || 'newest',
      includeTimestamp: true,
      adminMode: isSystemAdmin,
      requestingUser: viewerEmail,
      preloadedAuth: { email: viewerEmail, isAdmin: isSystemAdmin }
    };

    const result = getUserSheetData_(user.userId, options, user, userConfig);

    if (!result || !result.success) return buildSheetDataErrorResult_(result);

    return buildSafePublishedDataResult_(result, userConfig, {
      isAdmin: isSystemAdmin,
      isOwnBoard: true
    });
  } catch (error) {
    logError_('getPublishedSheetData', error, {
      stack: error?.stack, classFilter, sortOrder, adminMode, targetUserId,
      timestamp: new Date().toISOString()
    });
    return {
      success: false,
      error: error?.message || 'データ取得エラー',
      data: [],
      sheetName: '',
      header: '問題'
    };
  }
}

/**
 * Option B: 生徒が過去フェーズ (profileHistory に登録済) を read-only で閲覧するための API。
 *
 * Why: getPublishedSheetData は active config だけを見る。教師が active を「振り返り」に
 *   切替えてしまうと、生徒は「導入」での自分の答えを後から見直せない。
 *   このエンドポイントは config を書き換えずに指定 profile snapshot を合成して読むだけ。
 *
 *   security model:
 *     - 公開済ボード（または own/admin）でなければアクセス不可（getPublishedSheetData と同じ）
 *     - profileName は profileHistory に含まれている必要あり（未来 profile / 削除済の名前漏れを防ぐ）
 *     - 結果には viewingPastProfile=name を載せて client が read-only UI に切替えられるようにする
 *
 * @param {string} targetUserId
 * @param {string} profileName
 * @param {string} [classFilter]
 * @param {string} [sortOrder]
 * @returns {Object} buildSafePublishedDataResult_ 形式 + viewingPastProfile
 */
function getPublishedSheetDataForProfile_(targetUserId, profileName, classFilter, sortOrder) {
  try {
    if (!targetUserId || typeof targetUserId !== 'string') {
      return createErrorResponse('targetUserId is required', []);
    }
    if (!profileName || typeof profileName !== 'string') {
      return createErrorResponse('profileName is required', []);
    }

    const adminAuth = getBatchedAdminAuth({ allowNonAdmin: true });
    if (!adminAuth.success || !adminAuth.authenticated) {
      return createErrorResponse('Authentication required', []);
    }
    const { email: viewerEmail, isAdmin: isSystemAdmin } = adminAuth;

    // getPublishedSheetData / getNotificationUpdate と同じ認可プリアンブルを共有 (DRY)。
    const access = resolveViewerBoardAccess_(targetUserId, viewerEmail, isSystemAdmin);
    if (!access.ok) {
      return {
        success: false,
        error: access.reason === 'not_found' ? 'Target user not found' : 'このボードは未公開です',
        data: []
      };
    }
    const { targetUser, config: targetConfig, isOwnBoard } = access;

    // history gate: students (非 owner / 非 admin) は profileHistory にある名前のみ閲覧可。
    //   owner/admin は profiles[] にあれば全部読めるようにする（preview 用途）。
    // v2774: buildSafePublishedDataResult_ と同じく sanitizeProfileHistory 経由で参照する。
    //   storage に古い orphan が残っていても、ここで cross-ref 通過後の history のみ gate に使う。
    const profiles = Array.isArray(targetConfig.profiles) ? targetConfig.profiles : [];
    const history = (typeof sanitizeProfileHistory === 'function')
      ? sanitizeProfileHistory(targetConfig.profileHistory, profiles)
      : (Array.isArray(targetConfig.profileHistory) ? targetConfig.profileHistory : []);
    const inHistory = history.some(h => h && h.name === profileName);
    const isPrivileged = isSystemAdmin || isOwnBoard;
    if (!isPrivileged && !inHistory) {
      return createErrorResponse('このフェーズはまだ公開されていません', []);
    }

    const p = profiles.find(x => x && x.name === profileName);
    if (!p) {
      // history にはあるが profiles[] から消されているケース（削除済 profile）
      return createErrorResponse('指定されたフェーズの設定が見つかりません（削除済の可能性）', []);
    }

    if (!p.spreadsheetId) {
      return createErrorResponse('このフェーズはスプレッドシート未設定です', []);
    }

    // 合成 config: profile snapshot のフィールドを active 形に詰め替える。loadProfileForView と同じ
    //   semantics だが、こちらは「保存せず」一時的に getUserSheetData_ に渡すだけ。
    const synthesized = {
      ...targetConfig,  // isPublished / userId 等を継承
      formUrl: p.formUrl || '',
      formTitle: p.formTitle || '',
      spreadsheetId: p.spreadsheetId,
      sheetName: p.sheetName || '',
      columnMapping: p.columnMapping || {},
      displaySettings: p.displaySettings || (typeof DEFAULT_DISPLAY_SETTINGS !== 'undefined' ? DEFAULT_DISPLAY_SETTINGS : {}),
      xAxisLabels: p.xAxisLabels || null,
      yAxisLabels: p.yAxisLabels || null,
      matrixQuadrantLabels: p.matrixQuadrantLabels || null,
      allowResubmit: !!p.allowResubmit,
      // 検索用の anchor。active のままにしておくと「viewingPastProfile=null かつ active も同じ」と
      //   混乱するので、明示的に override する。
      activeProfile: targetConfig.activeProfile || null
    };

    const options = {
      classFilter: classFilter && classFilter !== 'すべて' ? classFilter : undefined,
      sortBy: sortOrder || 'newest',
      includeTimestamp: true,
      adminMode: isSystemAdmin || isOwnBoard,
      requestingUser: viewerEmail,
      preloadedAuth: { email: viewerEmail, isAdmin: isSystemAdmin }
    };

    const result = getUserSheetData_(targetUserId, options, targetUser, synthesized);
    if (!result || !result.success) return buildSheetDataErrorResult_(result);

    return buildSafePublishedDataResult_(result, synthesized, {
      isAdmin: isSystemAdmin,
      isOwnBoard,
      viewingPastProfile: profileName
    });
  } catch (error) {
    logError_('getPublishedSheetDataForProfile_', error);
    return {
      success: false,
      error: (error && error.message) || 'データ取得エラー',
      data: []
    };
  }
}

/**
 * GAS-Native統一設定保存API
 * @param {Object} config - 設定オブジェクト
 * @param {Object} options - 保存オプション { isDraft: boolean }
 * @returns {Object} 保存結果
 */
function saveConfig(config, options = {}) {
  const startTime = Date.now();

  try {
    const userEmail = getCurrentEmail();

    if (!userEmail) {
      return createAuthError();
    }

    const user = findUserByEmail_(userEmail, { requestingUser: userEmail });

    if (!user) {
      return createUserNotFoundError();
    }

    // clientSave: 画面から来た保存。授業だけが書く印を引き継ぎ、授業の実行中は断る (__guardClientConfigSave_)。
    const saveOptions = options.isDraft ?
      { isDraft: true, clientSave: true } :
      { isMainConfig: true, clientSave: true };

    const result = saveUserConfig_(user.userId, config, saveOptions);

    return result;

  } catch (error) {
    const duration = Date.now() - startTime;
    logError_('saveConfig', error, { durationMs: duration });
    return createErrorResponse(error.message || 'エラーが発生しました');
  }
}

/**
 * 時刻ベース統一新着通知システム - 全ユーザーロール対応
 * @param {string} targetUserId - 閲覧対象ユーザーID
 * @param {Object} options - オプション設定
 * @returns {Object} 時刻ベース統一通知更新結果
 */
function getNotificationUpdate(targetUserId, options = {}) {
  try {
    const email = getCurrentEmail();
    if (!email || !targetUserId) {
      return createErrorResponse('Invalid request');
    }

    // getPublishedSheetData と同じ認可プリアンブルを共有 (DRY / 分岐差の防止)。
    const isAdmin = isAdministrator(email);
    const access = resolveViewerBoardAccess_(targetUserId, email, isAdmin);
    if (!access.ok) {
      return createErrorResponse(access.reason === 'not_found' ? 'User not found' : 'Access denied');
    }
    const { targetUser, config: targetConfig, isOwnBoard } = access;

    // Why: 'すべて' はサーバーにとっては null と同義。生のまま渡すとクラス名として
      //      フィルタされて全件 0 にマッチしなくなる（getPublishedSheetData と同じ正規化）。
    const normalizedFilter = normalizeClassFilter_(options.classFilter);
    const classFilter = normalizedFilter && normalizedFilter !== 'すべて'
      ? normalizedFilter
      : undefined;
    const dataOptions = {
      includeTimestamp: true,
      classFilter,
      sortBy: normalizeSortOrder_(options.sortOrder),
      adminMode: isAdmin || isOwnBoard,
      requestingUser: email,
      targetUserEmail: targetUser.userEmail,
      preloadedAuth: { email, isAdmin }
    };

    // Why (v2865): viewer は getPublishedSheetData と同一 cache entry
    //   (key = userId:version:classFilter:sortBy) を共有する。 旧実装は毎 poll 無キャッシュで
    //   ボード全体を再読し、 getPublishedSheetData の board-data cache を相殺して 700 viewer 環境
    //   で 429 storm の主因になっていた。 owner/admin は編集中の即時反映が要るため非キャッシュ。
    const isViewerOnly = !isAdmin && !isOwnBoard;
    // 授業モード (native 入力) 中は、教師の polling も cache を使う。
    //   Why: 通常ボードで owner を非 cache にしているのは、Form 経由の投稿が
    //   アプリを通らず version を bump できないため。授業モードの投稿は
    //   submitLessonAnswer がアプリ内で bump するので、cache でも新着は即時に見える。
    //   教師のボードは電子黒板で開きっぱなし = 5 秒ごとに 3 read を払い続け、
    //   30 人の送信集中と重なると quota (300 read/分) を圧迫していた。
    const lessonPhase = (typeof __getViewerLessonPhase_ === 'function')
      ? __getViewerLessonPhase_(targetUserId)
      : null;

    // Why: 教師の profile 切替を生徒側 5 秒 polling で即時検知できるよう、
    //   formMeta (formUrl + formTitle) と activeProfile を載せる。生徒は前回値と
    //   比較して URL 変更を検知 → トースト + 自動データ再読込が走る。
    //   これがないと polling は「新着投稿」しか拾えず、profile 切替は気付かれない。
    const envelope = {
      success: true,
      hasNewContent: false,
      newItemsCount: 0,
      // ボードへの書き込み (投稿 / リアクション / ハイライト / 削除) のたびに上がる版番号。
      //   Why: hasNewContent は「新しい行」しか見ないので、ハイライトのように行が増えない
      //   変化は投影ボードに届かなかった。児童・教師の画面はこの番号が変われば読み直す。
      boardVersion: getBoardDataVersion_(targetUser.userId),
      formMeta: {
        formUrl: (targetConfig && typeof targetConfig.formUrl === 'string') ? targetConfig.formUrl : '',
        formTitle: (targetConfig && typeof targetConfig.formTitle === 'string') ? targetConfig.formTitle : ''
      },
      activeProfile: (targetConfig && targetConfig.activeProfile) || null,
      // 授業モード: 教師のフェーズ送りを児童の polling で検知する。
      //   Why formUrl 変化に頼らないか: native 入力の授業は Form を持たないので
      //   formUrl が常に空のまま = フェーズ切替が検知できない。
      //   授業中でなければ null (掲示板モードは何も変わらない)。
      lessonPhase
    };

    // 児童の画面が分布を映していないフェーズ (考える / 議論する / もう一度考える / ふりかえる)
    //   では、ボードのデータを読まない。児童はフェーズ専用の画面をかぶせていて、新着の有無を
    //   使わない (出会うフェーズに入った瞬間は __applyLessonPhase が自分で読み直す)。
    //   Why: 30 人 × 5 秒の polling が「考える」の間ずっと回答シートを読み、投稿ごとの
    //   version bump で全員が同時に cache miss → Sheets API の read quota が焼けて、
    //   投稿もフェーズ切替も通らなくなった (2026-09-08)。児童に要るのは lessonPhase だけ。
    if (isViewerOnly && lessonPhase && lessonPhase.screenRole !== 'browse') {
      return Object.assign(envelope, { boardReadSkipped: true });
    }

    const useCache = isViewerOnly || Boolean(lessonPhase);
    const userData = useCache
      ? withBoardDataCache_(targetUser.userId, dataOptions, () =>
          getUserSheetData_(targetUser.userId, dataOptions, targetUser, targetConfig),
          { allowStale: isViewerOnly, config: targetConfig })
      : getUserSheetData_(targetUser.userId, dataOptions, targetUser, targetConfig);

    // 混んでいる間は「新着なし」で返す (lessonPhase / boardVersion は届ける)。失敗にすると
    //   児童の polling が backoff に入り、フェーズ切替の通知まで遅れる。
    if (userData && userData.busy) {
      // 何 ms 後に来てほしいかを添える (HTTP の Retry-After 相当。google.script.run は
      //   ヘッダを渡せないので応答の項目で返す)。直前の失敗を覚えている間 (8 秒) に来ても、
      //   読まずに busy を返すだけなので、その間は問い合わせを控えてもらう。
      const retryAfterMs = BOARD_DATA_FAIL_TTL_SEC * 1000;
      return Object.assign(envelope, { hasNewContent: false, boardBusy: true, retryAfterMs });
    }
    if (userData && userData.stale) envelope.boardStale = true;
    if (!userData || !userData.success) {
      return createErrorResponse('Data access failed');
    }

    const lastUpdate = new Date(options.lastUpdateTime || 0);
    // 児童の「新着あり」も対象クラスの回答だけで数える (他の学級の投稿で読み直しを起こさない)。
    const visibleData = __limitRowsToLessonClasses_(userData, email, isOwnBoard, isAdmin, lessonPhase).data || [];
    const newItems = visibleData.filter(item => {
      const itemTime = new Date(item.timestamp || 0);
      return itemTime > lastUpdate;
    });

    return Object.assign(envelope, {
      hasNewContent: newItems.length > 0,
      newItemsCount: newItems.length
    });

  } catch (error) {
    logError_('getNotificationUpdate', error);
    return createErrorResponse(error.message);
  }
}

/**
 * Connect to data source - API Gateway function for DataService
 * @param {string} spreadsheetId - スプレッドシートID
 * @param {string} sheetName - シート名
 * @param {Array} batchOperations - バッチ操作
 * @returns {Object} 接続結果
 */
function connectDataSource(spreadsheetId, sheetName, batchOperations = null) {
  try {
    const email = getCurrentEmail();
    if (!email) {
      console.warn('connectDataSource: Unauthenticated access attempt');
      return createAuthError();
    }

    // 先生だけ: 先生として実行するので、呼び出し元を確かめないと児童の画面からも先生の
    //   スプレッドシートに列を足したり中身を読んだりできてしまう。
    { const denied = teacherOnlyError_(); if (denied) return denied; }

    if (batchOperations && Array.isArray(batchOperations)) {
      return processDataSourceOperations(spreadsheetId, sheetName, batchOperations);
    }

    return getColumnAnalysis(spreadsheetId, sheetName);

  } catch (error) {
    logError_('connectDataSource', error);
    return createExceptionResponse(error);
  }
}

/**
 * バッチ処理でデータソース操作を実行
 * @param {string} spreadsheetId - スプレッドシートID
 * @param {string} sheetName - シート名
 * @param {Array} operations - 操作配列
 * @returns {Object} バッチ処理結果
 */
function processDataSourceOperations(spreadsheetId, sheetName, operations) {
  try {
    const results = {
      success: true,
      batchResults: {},
      message: '統合処理完了'
    };

    let columnAnalysisResult = null;

    for (const operation of operations) {
      switch (operation.type) {
        case 'validateAccess':
          if (!columnAnalysisResult) {
            columnAnalysisResult = getColumnAnalysis(spreadsheetId, sheetName);
          }
          results.batchResults.validation = {
            success: columnAnalysisResult.success,
            details: {
              connectionVerified: columnAnalysisResult.success,
              connectionError: columnAnalysisResult.success ? null : columnAnalysisResult.message
            }
          };
          break;
        case 'getFormInfo':
          results.batchResults.formInfo = getFormInfo(spreadsheetId, sheetName);
          break;
        case 'connectDataSource': {
          if (!columnAnalysisResult) {
            columnAnalysisResult = getColumnAnalysis(spreadsheetId, sheetName);
          }

          if (columnAnalysisResult.success) {
            results.mapping = columnAnalysisResult.mapping;
            results.confidence = columnAnalysisResult.confidence;
            results.headers = columnAnalysisResult.headers;
            results.data = columnAnalysisResult.data;
            results.sheet = columnAnalysisResult.sheet;
          } else {
            results.success = false;
            results.error = columnAnalysisResult.errorResponse?.message || columnAnalysisResult.message;
          }
          break;
        }
      }
    }

    return results;
  } catch (error) {
    logError_('processDataSourceOperations', error);
    return createExceptionResponse(error);
  }
}

/**
 * 列分析 - API Gateway実装（既存サービス活用）
 *
 * inferColumnRoles (L1 ヘッダーパターン + L2 データ形状 + L3 表示モード) で
 * 役割マッピングと numericX/Y を 1 パスで推論する。boardMode はユーザー設定から
 * 取得して L3 bias を効かせる。
 *
 * @param {string} spreadsheetId
 * @param {string} sheetName
 * @param {Object} [options]
 * @param {string} [options.boardMode='auto'] - 表示モード (auto/board/pie/numberline/matrix/wordcloud)
 * @returns {Object} 列分析結果
 */
function getColumnAnalysis(spreadsheetId, sheetName, options = {}) {
  try {
    const email = getCurrentEmail();
    if (!email) {
      console.warn('getColumnAnalysis: Unauthenticated access attempt');
      return createAuthError();
    }

    // 先生だけ: 列分析は設定の操作。任意の SS の見出しと生のサンプル (email 列含む) を読むので、
    //   先生として実行する配置では呼び出し元を確かめないと児童からも読めてしまう。
    { const denied = teacherOnlyError_(); if (denied) return denied; }

    let dataAccess;
    try {
      dataAccess = openSpreadsheet(spreadsheetId, { context: 'getColumnAnalysis' });
      if (!dataAccess) {
        return {
          success: false,
          error: 'スプレッドシートを開けませんでした。フォームの回答先が削除されていないか確認してください。'
        };
      }
    } catch (accessError) {
      console.warn('getColumnAnalysis: Spreadsheet access failed for user:', `${email.split('@')[0]}@***`, accessError.message);
      return {
        success: false,
        error: 'スプレッドシートを開けませんでした。しばらくしてからもう一度お試しください。'
      };
    }

    const sheet = dataAccess.getSheet(sheetName);

    if (!sheet) {
      return createErrorResponse('Sheet not found');
    }

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    const headers = lastCol > 0
      ? (sheet.getRange(1, 1, 1, lastCol).getValues()[0] || [])
      : [];

    let sampleData = [];
    if (lastRow > 1 && lastCol > 0) {
      const sampleSize = Math.min(10, lastRow - 1);
      try {
        sampleData = sheet.getRange(2, 1, sampleSize, lastCol).getValues();
      } catch (sampleError) {
        console.warn('getColumnAnalysis: サンプルデータ取得失敗:', sampleError.message);
        sampleData = [];
      }
    }

    const boardMode = options.boardMode || 'auto';
    // includeNumericScale: true で線形尺度 (Forms「リニアスケール」) を mapping に取り込む。
    // 教師は明示設定なしで M1/M2 モードが使える。低信頼/欠落の場合は mapping に numericX/Y が
    // 入らないだけで auto モードは 'board' に fallback。
    const diagnostics = performIntegratedColumnDiagnostics(headers, {
      sampleData, boardMode, includeNumericScale: true
    });
    // アプリが作ったフォームなら列の意味は決まっている (推定より優先)。
    const templateMapping = readTemplateColumnMapping_(dataAccess.spreadsheet, headers);
    const mergedMapping = { ...(templateMapping || diagnostics.recommendedMapping || {}) };
    const mergedConfidence = { ...(diagnostics.confidence || {}) };
    if (templateMapping) Object.keys(templateMapping).forEach((k) => { mergedConfidence[k] = 100; });
    const numericCandidates = Array.isArray(diagnostics.numericScaleCandidates)
      ? diagnostics.numericScaleCandidates
      : [];

    let resultHeaders = headers;
    let columnsAdded = [];
    try {
      const columnSetupResult = setupReactionAndHighlightColumns_(spreadsheetId, sheetName, headers);
      if (columnSetupResult.columnsAdded && columnSetupResult.columnsAdded.length > 0) {
        columnsAdded = columnSetupResult.columnsAdded;
        resultHeaders = [...headers, ...columnsAdded];
      }
    } catch (columnError) {
      console.warn('getColumnAnalysis: Column setup failed:', columnError.message);
    }

    return {
      success: true,
      sheet,
      headers: resultHeaders,
      data: [],
      mapping: mergedMapping,
      confidence: mergedConfidence,
      numericScaleCandidates: numericCandidates,
      columnIntelligence: diagnostics.columnIntelligence || [],
      columnsAdded
    };
  } catch (error) {
    logError_('getColumnAnalysis', error);
    return createExceptionResponse(error);
  }
}

/**
 * リアクション列とハイライト列を事前セットアップ
 * @param {string} spreadsheetId - スプレッドシートID
 * @param {string} sheetName - シート名
 * @param {Array} currentHeaders - 現在のヘッダー配列
 * @returns {Object} 追加結果
 */
function setupReactionAndHighlightColumns_(spreadsheetId, sheetName, currentHeaders = []) {
  try {
    const requiredColumns = ['UNDERSTAND', 'LIKE', 'CURIOUS', 'HIGHLIGHT'];

    // Why strict equality: processReactionDirect_ looks up reaction columns with
    //   `header.trim() === 'UNDERSTAND'` etc. If this existence check is looser
    //   (e.g. substring), the two sides disagree and reactions break silently.
    const currentHeadersNormalized = currentHeaders.map(h => String(h || '').toUpperCase().trim());
    const columnsToAdd = requiredColumns.filter(c => !currentHeadersNormalized.includes(c));

    // 「追加不要 (全列存在)」の標準レスポンス。 pre-open short-circuit と lock 後 fresh recheck の
    //   2 箇所で同一なので集約。
    const alreadyCompleteResult = {
      success: true,
      columnsAdded: [],
      totalColumns: requiredColumns.length,
      alreadyExists: requiredColumns.length
    };

    // Why short-circuit before open: getColumnAnalysis 開示時はすでに spreadsheet を 1 回開いている。
    //   columnsToAdd=0 (リアクション列が全て存在する典型ケース) なら、2 回目の open は無駄。
    //   429 リスクと ~200-500ms の往復を回避する。
    if (columnsToAdd.length === 0) {
      return alreadyCompleteResult;
    }

    // Why ScriptLock: 2 つの concurrent getColumnAnalysis 呼び出しが同じ「missing」を見て
    //   両方とも provision を試みると、両方が `lastCol+1` の同一 startCol で setValues を
    //   実行し片方が上書きされる (UNDERSTAND/LIKE/CURIOUS が 4 列なのに 5+4=9 列追加される
    //   等の data-loss / 順序ずれ)。script-wide で serialize。
    const lock = LockService.getScriptLock();
    let locked = false;
    try {
      locked = lock.tryLock(5000);
      if (!locked) {
        // 失敗時は「短時間待ってリトライ」を促す。教師が「再度試す」が一般的。
        return {
          success: false,
          error: 'LOCK_TIMEOUT',
          message: 'リアクション列の追加処理が並行実行中です。少し待ってから再度お試しください。',
          columnsAdded: []
        };
      }

    // openSpreadsheet を通す: 開かせてよいか (checkSpreadsheetAccess_) を判定してから開く。
    const dataAccess = openSpreadsheet(spreadsheetId, { context: 'addReactionColumns' });
    if (!dataAccess) {
      throw new Error(`Cannot open spreadsheet ${spreadsheetId}`);
    }
    const { spreadsheet } = dataAccess;
    const sheet = spreadsheet.getSheetByName(sheetName);

    if (!sheet) {
      throw new Error(`Sheet '${sheetName}' not found`);
    }

    // Lock 取得後に「本当に missing か」を fresh で再確認。先行 thread がすでに append
    // 済みなら今回は no-op で返す (double-add 防止)。
    const freshHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0] || [];
    const freshNormalized = freshHeaders.map(h => String(h || '').toUpperCase().trim());
    const reallyMissing = columnsToAdd.filter(c => !freshNormalized.includes(c));
    if (reallyMissing.length === 0) {
      return alreadyCompleteResult;
    }

    const columnsAdded = [];

    {
      const { lastCol } = getSheetInfo(sheet);

      try {
        // バッチ処理: 全カラムを一度に追加（パフォーマンス最適化）
        const startCol = lastCol + 1;
        const values = [reallyMissing]; // 2D配列（1行 × n列）
        sheet.getRange(1, startCol, 1, reallyMissing.length).setValues(values);
        columnsAdded.push(...reallyMissing);
      } catch (colError) {
        logError_('setupReactionAndHighlightColumns.batchAdd', colError);
        // フォールバック: 個別追加を試行
        reallyMissing.forEach((columnName, index) => {
          try {
            sheet.getRange(1, lastCol + index + 1).setValue(columnName);
            columnsAdded.push(columnName);
          } catch (individualError) {
            logError_('setupReactionAndHighlightColumns.individualAdd', individualError, { columnName });
          }
        });
      }
    }

    if (columnsAdded.length > 0) {
      invalidateSheetHeadersCache_(spreadsheetId, sheetName);
    }

    return {
      success: true,
      columnsAdded,
      totalColumns: requiredColumns.length,
      alreadyExists: requiredColumns.length - reallyMissing.length
    };

    } finally {
      if (locked) {
        try { lock.releaseLock(); } catch (e) { console.warn('setupReactionAndHighlightColumns releaseLock failed:', e.message); }
      }
    }
  } catch (error) {
    logError_('setupReactionAndHighlightColumns', error);
    return {
      success: false,
      error: error.message,
      columnsAdded: []
    };
  }
}

/**
 * Get active form info - フロントエンドエラー修正用
 * @param {string} userId - ユーザーID
 * @returns {Object} フォーム情報
 */
function getActiveFormInfo(userId) {
  try {
    const currentEmail = getCurrentEmail();
    if (!currentEmail) {
      logError_('getActiveFormInfo', new Error('Authentication required'));
      return {
        success: false,
        message: 'Authentication required',
        formUrl: null,
        formTitle: null
      };
    }

    let targetUserId = userId;
    if (!targetUserId) {
      const currentUser = findUserByEmail_(currentEmail, { requestingUser: currentEmail });
      if (!currentUser) {
        logError_('getActiveFormInfo', new Error('Current user not found'), { viewer: (typeof maskEmailForLog_ === 'function' ? maskEmailForLog_(currentEmail) : '-') });
        return {
          success: false,
          message: 'User not found',
          formUrl: null,
          formTitle: null
        };
      }
      targetUserId = currentUser.userId;
    }

    // 生徒（non-editor, non-admin）でも公開ボードの formUrl を取得できるよう
    // viewer-path helper を使う。findUserById_ を直接使うと allowPublishedRead:true を
    // 渡し忘れて silent failure を起こしやすいので、この経路では helper 経由で統一。
    const targetUser = findPublishedBoardOwner_(targetUserId, currentEmail);
    const config = getConfigOrDefault(targetUserId, targetUser);

    const hasFormUrl = !!(config.formUrl && config.formUrl.trim());
    const isValidUrl = hasFormUrl && isValidFormUrl(config.formUrl);

    return {
      success: hasFormUrl,
      shouldShow: hasFormUrl,
      formUrl: hasFormUrl ? config.formUrl : null,
      formTitle: config.formTitle || 'フォーム',
      isValidUrl,
      message: hasFormUrl ?
        (isValidUrl ? 'Valid form found' : 'Form URL found but validation failed') :
        'No form URL configured'
    };
  } catch (error) {
    logError_('getActiveFormInfo', error);
    return {
      success: false,
      shouldShow: false,
      message: error.message,
      formUrl: null,
      formTitle: null
    };
  }
}

/**
 * Check if URL is valid Google Forms URL
 * @param {string} url - URL to validate
 * @returns {boolean} True if valid Google Forms URL
 */
function isValidFormUrl(url) {
  if (!url || typeof url !== 'string') {
    return false;
  }
  // URL クラスは使わない: Apps Script の V8 には無く、new URL が ReferenceError → catch で
  //   どんな URL も false になっていた (管理パネルにフォームの URL を貼ると必ず
  //   「GoogleフォームのURLを入力してください」。Node のテストには URL があるので通っていた)。
  const m = url.trim().match(/^https:\/\/([^/?#:@]+)(?::\d+)?(?=[/?#]|$)([^?#]*)/i);
  if (!m) {
    return false;
  }
  const hostname = m[1].toLowerCase();
  const pathname = m[2];
  if (hostname === 'docs.google.com') {
    return pathname.includes('/forms/') || pathname.includes('/viewform');
  }
  return hostname === 'forms.gle';
}

/**
 * アプリにつながっているフォームのうち、メールが「回答者の入力 (自己申告)」のものを「確認済み」に直す。
 *
 * Why: 2026-10-29 〜 2026-11-11 にアプリが作ったフォームは、確認済みにする設定が毎回断られ、
 *   自己申告のメールに落ちていた (setFormEmailCollectionVerified_ の Why)。回答者がほかの人の
 *   メールを名乗れるので、すでに作ったフォームも直す。admin API の repairFormEmailCollection から呼ぶ。
 *
 * 触るのは、利用者の設定 (いまのボード・保存してある profile) と授業のフェーズが指しているフォームだけ。
 *   先生の Drive にあるほかのフォームは見ない。「メールを集めない」にしてあるフォームは変えない
 *   (先生がそう決めたもの)。apply を渡さなければ数えるだけ (何も変えない)。
 *
 * 返すのは件数と、フォームごとの「どこから指されているか・ID の先頭 6 文字・状態」だけ。
 *   題名は返さない (学級名や児童の名前が入りうる)。
 *
 * @param {{apply?: boolean}} [options]
 */
function repairFormEmailCollection_(options) {
  const apply = Boolean(options && options.apply === true);
  const types = (typeof FormApp !== 'undefined') ? FormApp.EmailCollectionType : null;
  if (!types || !types.VERIFIED) {
    return createErrorResponse('この実行環境では、フォームのメールの集め方を読めません', null, { error: 'EMAIL_TYPE_UNSUPPORTED' });
  }

  // 1) フォームを指している場所を集める
  const sources = [];
  const addSource = (where, src) => {
    if (!src || typeof src !== 'object') return;
    const formId = typeof src.formId === 'string' ? src.formId : '';
    const formUrl = typeof src.formUrl === 'string' ? src.formUrl : '';
    const spreadsheetId = typeof src.spreadsheetId === 'string' ? src.spreadsheetId : '';
    if (formId || formUrl || spreadsheetId) sources.push({ where, formId, formUrl, spreadsheetId });
  };
  const users = getAllUsers_({ activeOnly: false }, { systemLookup: true }) || [];
  users.forEach((user) => {
    const config = safeJsonParse_(user && user.configJson, null);
    if (!config) return;
    addSource('config', config);
    if (Array.isArray(config.profiles)) config.profiles.forEach((p) => addSource('profile', p));
  });
  const lessons = (typeof __listLessonsForUser_ === 'function') ? __listLessonsForUser_(null, { allUsers: true }) : [];
  lessons.forEach((lesson) => {
    const phases = (lesson && lesson.lessonJson && Array.isArray(lesson.lessonJson.phases)) ? lesson.lessonJson.phases : [];
    phases.forEach((phase) => addSource('lesson', phase));
  });

  // 2) フォームを開く (同じフォームは 1 回だけ)
  const openForm = (src) => {
    // 授業のフェーズと同じ開き方 (編集用の ID → だめなら回答のスプレッドシートから)。写しを渡す (元を書き換えない)
    let form = (typeof __openLessonForm_ === 'function')
      ? __openLessonForm_({ formId: src.formId, spreadsheetId: src.spreadsheetId })
      : null;
    if (!form && src.formUrl && /\/edit(\?|#|$)/.test(src.formUrl)) {
      try { form = FormApp.openByUrl(src.formUrl); } catch (_) { form = null; }
    }
    return form;
  };
  // 開けなかった指し先を、理由で分ける (2026-11-11)。Why: 本番で 21 の指し先のうち 18 が「開けない」と
  //   出たが、フォームがもともと無い (授業モードの回答シート) のか、開けなかっただけなのかを
  //   見分けられず、「自己申告のフォームは残っていない」と言い切れなかった。
  //     noForm          … 回答のスプレッドシートは開けて、フォームがつながっていない (直す物が無い)
  //     sheetUnopenable … スプレッドシートを開けない (消した・ほかの人の物)
  //     formUnopenable  … フォームの ID・URL はあるが開けず、スプレッドシートからもたどれない
  const whyUnopened = (src) => {
    if (src.spreadsheetId && typeof SpreadsheetApp !== 'undefined') {
      let linked = null;
      try { linked = SpreadsheetApp.openById(src.spreadsheetId).getFormUrl(); } catch (_) { return 'sheetUnopenable'; }
      if (!linked) return 'noForm';
    }
    return 'formUnopenable';
  };
  const seen = {};
  const forms = [];
  let unopened = 0;
  const unopenedBy = {};
  sources.forEach((src) => {
    let form = null;
    try { form = openForm(src); } catch (_) { form = null; }
    if (!form) {
      unopened++;
      const key = src.where + '/' + whyUnopened(src);
      unopenedBy[key] = (unopenedBy[key] || 0) + 1;
      return;
    }
    const id = String(form.getId());
    if (seen[id]) return;
    seen[id] = true;
    forms.push({ where: src.where, id, form });
  });

  // 3) 自己申告のものだけ直す
  const counts = { verified: 0, selfReported: 0, notCollecting: 0, fixed: 0, failed: 0, unreadable: 0 };
  const list = forms.map((entry) => {
    const item = { where: entry.where, id: entry.id.slice(0, 6), state: '' };
    let before;
    try { before = entry.form.getEmailCollectionType(); } catch (_) { counts.unreadable++; item.state = 'unreadable'; return item; }
    if (before === types.VERIFIED) { counts.verified++; item.state = 'verified'; return item; }
    if (before !== types.RESPONDER_INPUT) { counts.notCollecting++; item.state = 'notCollecting'; return item; }
    counts.selfReported++;
    if (!apply) { item.state = 'selfReported'; return item; }
    try {
      entry.form.setEmailCollectionType(types.VERIFIED);
      // 読み戻して確かめる (設定したつもりで自己申告のまま、を直したと言わない)
      if (entry.form.getEmailCollectionType() === types.VERIFIED) { counts.fixed++; item.state = 'fixed'; }
      else { counts.failed++; item.state = 'failed'; }
    } catch (e) {
      counts.failed++;
      item.state = 'failed';
      logError_('repairFormEmailCollection', e);
    }
    return item;
  });

  return createSuccessResponse(apply ? '自己申告のフォームを確認済みに直しました' : '数えただけです (何も変えていません)', {
    applied: apply,
    sources: sources.length,
    forms: forms.length,
    unopened,
    unopenedBy,
    counts,
    list
  });
}

/**
 * Forms REST API を使用してメール収集設定を「確認済み（VERIFIED）」に設定
 * Apps Script の setCollectEmail(true) では「回答者入力」モードになるため、REST APIを使用
 * 参考: https://developers.google.com/forms/api/reference/rest/v1/forms/batchUpdate
 * @param {string} formId - フォームID
 * @private
 */
// 直前の setFormEmailCollectionVerified_ が失敗した理由 ({httpStatus, status, message})。成功なら null。
let __lastEmailVerifyFailure_ = null;

// Forms API の失敗の返事から、理由だけを取り出す (Google のエラーの種類と文面。長さは切る)。
function __formsApiFailureReason_(httpStatus, bodyText) {
  let status = '';
  let message = '';
  try {
    const err = (JSON.parse(String(bodyText || '')) || {}).error || {};
    status = String(err.status || '');
    message = String(err.message || '');
  } catch (_) { /* JSON でない返事 (HTML のエラーページなど) は番号だけ残す */ }
  return { httpStatus: Number(httpStatus) || 0, status: status.slice(0, 60), message: message.slice(0, 300) };
}

/**
 * Apps Script の FormApp だけで「確認済み」にする。できて、読み戻しても確認済みなら true。
 *
 * Why: 先生ごとの配置 (2026-10-29〜) は、スクリプトごとに既定の Google Cloud プロジェクトを持ち、
 *   そこでは Forms API が有効になっていない。REST は毎回 403 (PERMISSION_DENIED) で断られ、
 *   作ったフォームがすべて自己申告のメールに落ちていた (2026-11-11 に検証用の配置で確認)。
 *   FormApp.setEmailCollectionType は Cloud プロジェクトの設定に関係なく使える。
 *   使えない実行環境 (メソッドが無い・投げる) では false を返し、呼ぶ側が REST を試す。
 */
function __setEmailVerifiedViaFormApp_(formId) {
  try {
    const types = FormApp.EmailCollectionType;
    const form = FormApp.openById(formId);
    if (!types || !types.VERIFIED || typeof form.setEmailCollectionType !== 'function') return false;
    form.setEmailCollectionType(types.VERIFIED);
    // 読み戻して確かめる (設定したつもりで自己申告のまま、を成功と言わない)
    if (typeof form.getEmailCollectionType !== 'function') return false;
    return form.getEmailCollectionType() === types.VERIFIED;
  } catch (e) {
    console.warn('FormApp での確認済みメールの設定に失敗:', e && e.message);
    return false;
  }
}

function setFormEmailCollectionVerified_(formId) {
  __lastEmailVerifyFailure_ = null;
  if (__setEmailVerifiedViaFormApp_(formId)) return true;
  try {
    const url = `https://forms.googleapis.com/v1/forms/${formId}:batchUpdate`;
    const payload = {
      requests: [{
        updateSettings: {
          settings: {
            emailCollectionType: 'VERIFIED'
          },
          updateMask: 'emailCollectionType'
        }
      }]
    };

    const response = UrlFetchApp.fetch(url, {
      method: 'post',
      headers: {
        'Authorization': 'Bearer ' + ScriptApp.getOAuthToken()
      },
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const responseCode = response.getResponseCode();
    if (responseCode !== 200) {
      // 失敗の理由を残す (2026-11-11)。Why: 番号だけ console に出していたので、ops-monitor の報告には
      //   「設定できなかった」としか載らず、原因 (API が無効・権限・設定の形) を追えなかった。
      //   Google の返すエラーの種類と文面だけ。フォームの中身や回答者の情報は入らない。
      __lastEmailVerifyFailure_ = __formsApiFailureReason_(responseCode, response.getContentText());
      console.warn('Forms API emailCollectionType設定に失敗:', responseCode, __lastEmailVerifyFailure_.status);
      // フォールバック: Apps Script の setCollectEmail を使用 (自己申告。確認済みではない)
      const form = FormApp.openById(formId);
      form.setCollectEmail(true);
      return false;
    }
    return true;
  } catch (error) {
    __lastEmailVerifyFailure_ = { httpStatus: 0, status: 'FETCH_FAILED', message: '' };
    console.warn('Forms REST API呼び出しエラー（フォールバック実行）:', error.message);
    // フォールバック: Apps Script の setCollectEmail を使用
    try {
      const form = FormApp.openById(formId);
      form.setCollectEmail(true);
    } catch (fallbackError) {
      logError_('setEmailCollection.fallback', fallbackError);
    }
    return false;
  }
}

