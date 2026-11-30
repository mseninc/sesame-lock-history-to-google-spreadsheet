/*
 * SESAME ロック履歴を毎日取得してスプレッドシートへ追記する GAS
 * - Sesame API: https://doc.candyhouse.co/ja/SesameAPI
 *
 * 事前に Script Properties に以下を設定してください:
 *  - SESAME_NAME_LIST: ロックの識別名をカンマ (,) 区切りで指定
 *  - SESAME_識別名_DEVICE_ID: ロックのデバイス UUID
 *  - SESAME_識別名_API_KEY: ロックに対する API キー
 *  - BACKFILL_LOCK_NAME: 補完 (backfillDryRun / backfillExecute / resetBackfillProgress) の対象ロックの識別名
 *  - SESAME_識別名_STALE_DAYS: 履歴の停滞を検知する日数 (正の整数。未設定のロックは検知しない)
 *  - ALERT_EMAIL: 停滞の通知先メールアドレス (カンマ区切りで複数可。STALE_DAYS を設定したロックがある場合は必須)
 *  - SPREADSHEET_URL: 通知メールに載せる記録先スプレッドシートの URL (任意)
 *  - GAS_PROJECT_URL: 通知メールに載せるこの GAS プロジェクトの URL (任意)
 */

/* =========================
 * 定数
 * ========================= */

/** SESAME API base URL */
const API_BASE = 'https://app.candyhouse.co/api';

/** 1ページの取得件数（最新から50件ずつ） */
const PAGE_LIMIT = 50;

/** 日次処理で走査するページ数の上限 */
const MAX_PAGES_DAILY = 2000;

/** 補完で走査するページ数の上限 */
const MAX_PAGES_BACKFILL = 5000;

/** 補完で 1 回に追記するページ数 */
const BACKFILL_BATCH_PAGES = 20;

/** 補完の走査を打ち切る時間 (ms)。並べ替えのために GAS の 6 分制限まで余裕を残す */
const BACKFILL_SCAN_TIME_LIMIT_MS = 4 * 60 * 1000;

/** 1 日 (ms) */
const DAY_MS = 24 * 60 * 60 * 1000;

/** JST (UTC+9) のオフセット (ms) */
const JST_OFFSET_MS = 9 * 60 * 60 * 1000;

/** SESAME_識別名_STALE_DAYS として許容する値 (正の整数) */
const STALE_DAYS_PATTERN = /^[1-9][0-9]*$/;

/** スクリプトロックの取得待ち時間 (ms) */
const LOCK_WAIT_MS = 10 * 1000;

/** type 対応表（仕様に基づく） */
const TYPE_MAP = {
  0:  { typeKey: 'none',                   description: 'なし' },
  1:  { typeKey: 'bleLock',                description: '施錠 (BLE)' },
  2:  { typeKey: 'bleUnLock',              description: '解錠 (BLE)' },
  3:  { typeKey: 'timeChanged',            description: '内部時計校正' },
  4:  { typeKey: 'autoLockUpdated',        description: 'オートロック設定変更' },
  5:  { typeKey: 'mechSettingUpdated',     description: '施解錠角度設定変更' },
  6:  { typeKey: 'autoLock',               description: 'オートロック' },
  7:  { typeKey: 'manualLocked',           description: '施錠 (手動)' },
  8:  { typeKey: 'manualUnlocked',         description: '解錠 (手動)' },
  9:  { typeKey: 'manualElse',             description: '手動操作' },
  10: { typeKey: 'driveLocked',            description: 'モーターが確実に施錠' },
  11: { typeKey: 'driveUnlocked',          description: 'モーターが確実に解錠' },
  12: { typeKey: 'driveFailed',            description: 'モーターが施解錠の途中に失敗' },
  13: { typeKey: 'bleAdvParameterUpdated', description: 'BLEアドバタイズ設定変更' },
  14: { typeKey: 'wm2Lock',                description: '施錠 (WiFi Module2)' },
  15: { typeKey: 'wm2Unlock',              description: '解錠 (WiFi Module2)' },
  16: { typeKey: 'webLock',                description: '施錠 (Web API)' },
  17: { typeKey: 'webUnlock',              description: '解錠 (Web API)' },
  90: { typeKey: 'sensorOpen',             description: 'オープン' },
  91: { typeKey: 'sensorClose',            description: 'クローズ' },
};


/* =========================
 * エントリーポイント
 * ========================= */

function runDaily() {
  const lock = acquireScriptLock();
  if (!lock) return;

  const now = new Date();
  const stales = [];       // 停滞と判定したロック
  const configErrors = []; // 設定エラー (履歴の取得・追記は止めず、全ロックの処理後に例外として通知する)
  const postErrors = [];   // flush・メール送信の失敗
  let staleConfigured = false;
  let completed = false;
  let alertSettings = { recipients: [], links: {} };

  try {
    alertSettings = getAlertSettings();
    const sp = SpreadsheetApp.getActiveSpreadsheet();

    getLockNames().forEach((lockName) => {
      const config = getLockConfig(lockName);
      validateConfig(lockName, config);
      const sheet = ensureSheet(sp, lockName);
      const existingKeySet = buildExistingKeySet(sheet);
      const newRows = collectNewHistoryRows(config, existingKeySet);
      console.log({ message: 'runDaily', lockName, newRows: newRows.length });
      ensureCapacity(sheet, newRows.length);
      appendRows(sheet, newRows.reverse());

      const staleDays = parseStaleDays(getStaleDaysSetting(lockName));
      if (staleDays.configured) staleConfigured = true;
      if (staleDays.error) {
        configErrors.push(`${lockName}: ${staleDays.error}`);
        return;
      }
      if (staleDays.days === null) return;

      const latest = findLatestTimestamp(readTimestamps(sheet), now);
      const stale = evaluateStaleness(latest, now, staleDays.days);
      console.log({ message: 'stale check', lockName, latest: latest && formatJst(latest), thresholdDays: staleDays.days, elapsedDays: stale ? stale.elapsedDays : null, stale: !!stale });
      if (stale) stales.push({ lockName, latest, elapsedDays: stale.elapsedDays, thresholdDays: staleDays.days });
    });

    completed = true;
  } finally {
    // finally では例外を投げない (中断の原因となった元の例外を置き換えないため)
    try {
      // 中断した場合も、それまでに STALE_DAYS を検出していれば ALERT_EMAIL 未設定をログに残す
      if (staleConfigured && alertSettings.recipients.length === 0) {
        configErrors.push('SESAME_<識別名>_STALE_DAYS が設定されていますが、ALERT_EMAIL が未設定のため停滞を通知できません。Script Properties の ALERT_EMAIL を設定してください');
      }
      try {
        SpreadsheetApp.flush();
      } catch (e) {
        console.error({ message: 'flush に失敗しました', error: String(e) });
        postErrors.push(`flush に失敗しました: ${e && e.message ? e.message : e}`);
      }
      if (stales.length > 0 && alertSettings.recipients.length > 0) {
        try {
          sendStaleAlert(alertSettings, stales, now);
        } catch (e) {
          console.error({ message: '停滞の通知メールの送信に失敗しました', error: String(e) });
          postErrors.push(`停滞の通知メールの送信に失敗しました: ${e && e.message ? e.message : e}`);
        }
      }
      if (!completed && configErrors.length > 0) {
        console.error({ message: '処理が中断したため、設定エラーは例外にせずログに出力します', configErrors });
      }
    } finally {
      lock.releaseLock();
    }
  }

  const messages = configErrors.concat(postErrors);
  if (messages.length > 0) throw new Error(messages.join('\n'));
}

function createDailyTrigger() {
  const triggers = ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'runDaily' && t.getEventType() === ScriptApp.EventType.CLOCK);

  if (triggers.length > 0) return;

  ScriptApp.newTrigger('runDaily')
    .timeBased()
    .everyDays(1)
    .atHour(3)
    .create();
}

/* =========================
 * コアロジック
 * ========================= */

/**
 * シートに未記録の履歴を新しい順に収集する。
 * - シートの既存キー (existingKeySet) に当たったら、それ以降は取得しない
 * - 同一実行内で既に追加したキー (addedKeySet) に当たったら、その履歴だけ skip して継続する
 *   (ページ送り中にずれて同じ履歴が再出現しても、既存行と取り違えて停止しないため)
 */
function collectNewHistoryRows(cfg, existingKeySet) {
  const rows = [];
  const addedKeySet = new Set();
  let pageIndex = 0;
  let hitExisting = false;

  while (!hitExisting) {
    if (pageIndex >= MAX_PAGES_DAILY) {
      console.warn({ message: '日次処理の走査ページ数が上限に達しました', MAX_PAGES_DAILY });
      break;
    }
    const page = fetchHistoryPage(cfg.apiKey, cfg.deviceId, PAGE_LIMIT, pageIndex);
    if (!Array.isArray(page) || page.length === 0) break;

    for (const item of page) {
      const key = makeKey(item.recordID, item.timeStamp);
      if (key !== null) {
        if (existingKeySet.has(key)) {
          hitExisting = true;
          break;
        }
        if (addedKeySet.has(key)) continue;
        addedKeySet.add(key);
      }
      rows.push(historyToRow(item, decodeHistoryTag(item.historyTag)));
    }

    pageIndex += 1;
  }

  console.log({ message: 'collectNewHistoryRows', pages: pageIndex, hitExisting, newRows: rows.length });
  return rows;
}

function fetchHistoryPage(apiKey, deviceId, limit, page) {
  const url = `${API_BASE}/sesame2/${encodeURIComponent(deviceId)}/history?page=${page}&lg=${limit}`;
  const opts = {
    method: 'get',
    headers: { 'x-api-key': apiKey },
    muteHttpExceptions: true,
  };

  let lastError = null;
  for (let i = 0; i < 3; i++) {
    const attempt = i + 1;
    try {
      const res = UrlFetchApp.fetch(url, opts);
      const code = res.getResponseCode();
      if (code >= 200 && code < 300) {
        const text = res.getContentText();
        try {
          const json = JSON.parse(text || '[]');
          const items = Array.isArray(json) ? json : [];
          console.log({ message: 'SesameAPI response', deviceId, attempt, page, count: items.length, first: summarizeItem(items[0]), last: summarizeItem(items[items.length - 1]) });
          return items;
        } catch (parseErr) {
          logFetchException(url, attempt, parseErr, { snippet: text && text.slice(0, 500) });
          lastError = parseErr;
        }
      } else {
        logHttpError(url, attempt, code, res);
        lastError = new Error(`HTTP ${code}`);
      }
    } catch (err) {
      logFetchException(url, attempt, err);
      lastError = err;
    }
    Utilities.sleep(300 * attempt);
  }
  throw new Error(`Sesame API 呼び出し失敗: ${url} | lastError=${lastError && lastError.message ? lastError.message : 'Unknown'}`);
}

/** timeStamp (秒またはミリ秒) をミリ秒に変換する */
function timeStampToMs(timeStamp) {
  const tsNum = Number(timeStamp);
  return tsNum < 1e12 ? tsNum * 1000 : tsNum;
}

function historyToRow(item, decodedTag) {
  const parsed = new Date(timeStampToMs(item.timeStamp));
  const date = isNaN(parsed.getTime()) ? '' : parsed;
  const mapped = TYPE_MAP[item.type] || { description: String(item.type) };
  const rawStr = JSON.stringify(item);
  return [date, mapped.description, decodedTag, rawStr];
}

/* =========================
 * ヘルパー
 * ========================= */

function ensureSheet(sp, name) {
  const sheet = sp.getSheetByName(name) || sp.insertSheet(name);
  const hasHeader = sheet.getLastRow() > 0;
  if (!hasHeader) {
    sheet.appendRow(['timeStamp', 'type', 'historyTag', 'raw']);
    sheet.getRange(2, 1, Math.max(1, sheet.getMaxRows() - 1), 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }
  return sheet;
}

/**
 * 重複判定のキーを返す。recordID はロックの再起動で振り直されるため timeStamp と組み合わせる。
 * どちらかが null / undefined / 空白のみの文字列、または有限の数値にできない場合は null を返す。
 */
function makeKey(recordID, timeStamp) {
  const toNumber = (v) => {
    if (v === null || v === undefined) return null;
    if (typeof v === 'string' && v.trim() === '') return null;
    const n = Number(v);
    return Number.isFinite(n) ? n : null;
  };
  const r = toNumber(recordID);
  const t = toNumber(timeStamp);
  if (r === null || t === null) return null;
  return `${r}:${t}`;
}

function buildExistingKeySet(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return new Set();

  const values = sheet.getRange(2, 4, lastRow - 1, 1).getValues();
  return values.reduce((set, [rawJson]) => {
    try {
      const raw = JSON.parse(rawJson);
      const key = raw ? makeKey(raw.recordID, raw.timeStamp) : null;
      if (key !== null) set.add(key);
    } catch (e) {
      // skip
    }
    return set;
  }, new Set());
}

function appendRows(sheet, rows) {
  if (!rows || rows.length === 0) return;
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

/** 追記する行数がシートの最大行数を超える場合に、不足分の行を確保する */
function ensureCapacity(sheet, appendCount) {
  const shortage = sheet.getLastRow() + appendCount - sheet.getMaxRows();
  if (shortage > 0) sheet.insertRowsAfter(sheet.getMaxRows(), shortage);
}

/** 2 行目以降の A〜D 列を timeStamp (A 列) の昇順に並べ替える */
function sortSheet(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;
  sheet.getRange(2, 1, lastRow - 1, 4).sort({ column: 1, ascending: true });
}

/* =========================
 * 停滞の検知
 * ========================= */

/**
 * SESAME_識別名_STALE_DAYS の値を解釈する。
 * - 未設定・空白のみ: { configured: false, days: null, error: null } (検知しない)
 * - 正の整数: { configured: true, days: <数値>, error: null }
 * - それ以外: { configured: true, days: null, error: <メッセージ> }
 */
function parseStaleDays(raw) {
  const text = raw === null || raw === undefined ? '' : String(raw).trim();
  if (text === '') return { configured: false, days: null, error: null };
  if (!STALE_DAYS_PATTERN.test(text)) {
    return { configured: true, days: null, error: `STALE_DAYS は正の整数で指定してください (設定値: ${text})` };
  }
  return { configured: true, days: Number(text), error: null };
}

/** ALERT_EMAIL (カンマ区切り) を、前後の空白と空要素を除いた配列にする */
function parseAlertEmails(raw) {
  if (raw === null || raw === undefined) return [];
  return String(raw).split(',').map(v => v.trim()).filter(v => v);
}

/**
 * A 列の値 (2 次元配列) から、最終記録時刻を返す。
 * Date かつ有効 (Invalid Date でない) かつ now 以前の値の最大値。なければ null。
 */
function findLatestTimestamp(values, now) {
  const nowMs = now.getTime();
  let latest = null;
  for (const row of values) {
    const v = Array.isArray(row) ? row[0] : row;
    if (Object.prototype.toString.call(v) !== '[object Date]') continue;
    const ms = v.getTime();
    if (isNaN(ms) || ms > nowMs) continue;
    if (latest === null || ms > latest.getTime()) latest = v;
  }
  return latest;
}

/** 経過日数 (24 時間単位で切り捨て) が閾値を超えていれば { elapsedDays } を、そうでなければ null を返す */
function evaluateStaleness(latest, now, thresholdDays) {
  if (!latest) return null;
  const elapsedDays = Math.floor((now.getTime() - latest.getTime()) / DAY_MS);
  return elapsedDays > thresholdDays ? { elapsedDays } : null;
}

/** 日時を JST の yyyy-mm-dd hh:mm:ss にする (GAS 固有の API に依存しない) */
function formatJst(date) {
  const d = new Date(date.getTime() + JST_OFFSET_MS);
  const p2 = (n) => String(n).padStart(2, '0');
  return `${d.getUTCFullYear()}-${p2(d.getUTCMonth() + 1)}-${p2(d.getUTCDate())} ${p2(d.getUTCHours())}:${p2(d.getUTCMinutes())}:${p2(d.getUTCSeconds())}`;
}

/** 通知メールの件名 */
function buildStaleAlertSubject(stales) {
  return `[セサミロック履歴] 履歴が停滞しています (${stales.map(s => s.lockName).join(', ')})`;
}

/** 通知メールの本文。links = { spreadsheetUrl, gasProjectUrl } (空・未設定の行は省く) */
function buildStaleAlertBody(stales, now, links) {
  const lines = ['設定した日数を超えて、履歴が記録されていないロックがあります。', ''];
  stales.forEach((s) => {
    lines.push(`■ ${s.lockName}`);
    lines.push(`  最終記録: ${formatJst(s.latest)} (JST)`);
    lines.push(`  経過日数: ${s.elapsedDays} 日（閾値: ${s.thresholdDays} 日）`);
    lines.push('');
  });
  lines.push(
    '確認してください:',
    '- ロックと Wi-Fi モジュール（ハブ）の接続状態',
    '- Sesame API の稼働状況',
    '- 長期休暇などで実際に操作がなかった場合は、このメールは無視して構いません',
    '',
    '停滞が続く間は、日次処理の実行ごと（毎日）に送信されます。',
    '',
    `判定日時: ${formatJst(now)} (JST)`,
  );
  const l = links || {};
  if (l.spreadsheetUrl) lines.push(`スプレッドシート: ${l.spreadsheetUrl}`);
  if (l.gasProjectUrl) lines.push(`GAS プロジェクト: ${l.gasProjectUrl}`);
  return lines.join('\n');
}

/** シートの 2 行目以降の A 列を返す (ヘッダーのみ・空のシートは空配列) */
function readTimestamps(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  return sheet.getRange(2, 1, lastRow - 1, 1).getValues();
}

function getStaleDaysSetting(lockName) {
  return PropertiesService.getScriptProperties().getProperty(`SESAME_${lockName}_STALE_DAYS`);
}

/** 通知先・リンクの設定を Script Properties から読み取る */
function getAlertSettings() {
  const props = PropertiesService.getScriptProperties();
  const trimmed = (v) => (v === null || v === undefined ? '' : String(v).trim());
  return {
    recipients: parseAlertEmails(props.getProperty('ALERT_EMAIL')),
    links: {
      spreadsheetUrl: trimmed(props.getProperty('SPREADSHEET_URL')),
      gasProjectUrl: trimmed(props.getProperty('GAS_PROJECT_URL')),
    },
  };
}

function sendStaleAlert(settings, stales, now) {
  MailApp.sendEmail(
    settings.recipients.join(','),
    buildStaleAlertSubject(stales),
    buildStaleAlertBody(stales, now, settings.links),
  );
  console.log({ message: '停滞の通知メールを送信しました', locks: stales.map(s => s.lockName) });
}

/* =========================
 * 補完 (backfillAll)
 * ========================= */

/** GAS エディタから実行する: ドライラン（BACKFILL_LOCK_NAME のロックが対象。シートは変更しない） */
function backfillDryRun() {
  backfillAll(true, getBackfillLockName());
}

/** GAS エディタから実行する: 本実行（BACKFILL_LOCK_NAME のロックが対象） */
function backfillExecute() {
  backfillAll(false, getBackfillLockName());
}

/** GAS エディタから実行する: BACKFILL_LOCK_NAME のロックの補完の進捗（本実行・ドライラン）を削除する */
function resetBackfillProgress() {
  const lockName = getBackfillLockName();
  assertKnownLock(lockName);
  // 実行中の補完が進捗を保存した直後に削除してしまわないよう、補完と同じロックで排他する
  const lock = acquireScriptLock();
  if (!lock) return;
  try {
    const props = PropertiesService.getScriptProperties();
    props.deleteProperty(backfillProgressKey(false, lockName));
    props.deleteProperty(backfillProgressKey(true, lockName));
    console.log({ message: '補完の進捗を削除しました', lockName });
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}

/**
 * API が返す全履歴を走査し、シートに未記録のものを追記して timeStamp 昇順に並べ替える。
 * - dryRun = true: シートと本実行の進捗を変更せず、新規件数 (概数) と最古の時刻を出力する
 * - 6 分制限で途中終了しても、再実行で続きから走査する（進捗は Script Properties に保存）
 */
function backfillAll(dryRun = true, lockName) {
  assertKnownLock(lockName);
  const lock = acquireScriptLock();
  if (!lock) return;
  try {
    runBackfill_(dryRun, lockName);
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}

/** 補完の本体。直接実行せず、backfillDryRun / backfillExecute から実行する（末尾の _ でエディタの関数一覧に表示されない） */
function runBackfill_(dryRun, lockName) {
  const startedAt = Date.now();
  const props = PropertiesService.getScriptProperties();
  const config = getLockConfig(lockName);
  validateConfig(lockName, config);
  // ドライランではシートを作成・変更しない（未作成なら空のキー集合として扱う）
  const sp = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = dryRun ? sp.getSheetByName(lockName) : ensureSheet(sp, lockName);
  const progressKey = backfillProgressKey(dryRun, lockName);

  let progress = loadProgress(props, progressKey) || { phase: 'scan', nextPage: 0, newRows: 0, oldestFetched: null };

  // 前回、走査は完了したが並べ替えが終わらなかった場合は、並べ替えから再開する
  if (!dryRun && progress.phase === 'sort') {
    console.log({ message: '並べ替えから再開します', lockName });
    sortSheet(sheet);
    props.deleteProperty(progressKey);
    console.log({ message: '補完が完了しました', lockName });
    return;
  }

  if (progress.nextPage > 0) {
    console.log({ message: `続きから再開（page=${progress.nextPage}）`, lockName, dryRun });
  }

  const keys = sheet ? buildExistingKeySet(sheet) : new Set();
  let page = progress.nextPage;
  let rows = [];
  let batchPages = 0;
  let newRowsTotal = progress.newRows || 0;
  let oldestMs = progress.oldestFetched;
  let ended = null; // 'empty' | 'timeout' | 'maxPages'

  // 「追記 → 進捗保存」の順で行う。途中で落ちても、再実行時にキーで重複排除される
  const flush = () => {
    if (!dryRun) {
      ensureCapacity(sheet, rows.length);
      appendRows(sheet, rows);
    }
    newRowsTotal += rows.length;
    rows = [];
    batchPages = 0;
    saveProgress(props, progressKey, { phase: 'scan', nextPage: page, newRows: newRowsTotal, oldestFetched: oldestMs, savedAt: new Date().toISOString() });
  };

  while (true) {
    if (page >= MAX_PAGES_BACKFILL) { ended = 'maxPages'; break; }
    if (Date.now() - startedAt > BACKFILL_SCAN_TIME_LIMIT_MS) { ended = 'timeout'; break; }

    let items;
    try {
      items = fetchHistoryPage(config.apiKey, config.deviceId, PAGE_LIMIT, page);
    } catch (e) {
      console.error({ message: '履歴の取得に失敗したため中断しました。進捗 (直近のバッチまで) は保持されています。再実行してください', lockName, dryRun, page, error: String(e && e.message) });
      throw e;
    }
    if (!items.length) { ended = 'empty'; break; }

    for (const item of items) {
      const ms = timeStampToMs(item.timeStamp);
      if (!isNaN(ms) && (oldestMs === null || ms < oldestMs)) oldestMs = ms;
      const key = makeKey(item.recordID, item.timeStamp);
      if (key !== null) {
        if (keys.has(key)) continue;
        keys.add(key);
      }
      rows.push(historyToRow(item, decodeHistoryTag(item.historyTag)));
    }
    page += 1;
    batchPages += 1;
    if (batchPages >= BACKFILL_BATCH_PAGES) flush();
  }
  flush();

  const summary = {
    lockName,
    dryRun,
    newRows: newRowsTotal,
    oldestFetched: oldestMs === null ? null : Utilities.formatDate(new Date(oldestMs), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss'),
    scannedUntilPage: page,
  };

  if (ended === 'timeout') {
    console.log({ message: '時間制限のため中断しました。同じ関数を再実行してください', ...summary });
    return;
  }
  if (ended === 'maxPages') {
    console.warn({ message: '走査ページ数の上限に達しました。未完了です (進捗は保持)。MAX_PAGES_BACKFILL を引き上げて再実行してください', MAX_PAGES_BACKFILL, ...summary });
    return;
  }

  // 空ページに到達 = 全ページの走査が完了
  if (dryRun) {
    console.log({ message: 'ドライランが完了しました (newRows はページずれによる二重計上を含む概数です)', ...summary });
    props.deleteProperty(progressKey);
    return;
  }
  saveProgress(props, progressKey, { phase: 'sort', nextPage: page, newRows: newRowsTotal, oldestFetched: oldestMs, savedAt: new Date().toISOString() });
  sortSheet(sheet);
  props.deleteProperty(progressKey);
  console.log({ message: '補完が完了しました', ...summary });
}

function backfillProgressKey(dryRun, lockName) {
  return `SESAME_BACKFILL_${dryRun ? 'DRYRUN' : 'PROGRESS'}_${lockName}`;
}

function loadProgress(props, key) {
  const text = props.getProperty(key);
  if (!text) return null;
  try {
    return JSON.parse(text);
  } catch (e) {
    return null;
  }
}

function saveProgress(props, key, progress) {
  props.setProperty(key, JSON.stringify(progress));
}

function getBackfillLockName() {
  const lockName = PropertiesService.getScriptProperties().getProperty('BACKFILL_LOCK_NAME');
  if (!lockName) throw new Error('Script Properties に BACKFILL_LOCK_NAME (補完の対象ロックの識別名) を設定してください');
  return lockName;
}

function assertKnownLock(lockName) {
  if (!lockName) throw new Error('lockName を指定してください');
  if (getLockNames().indexOf(lockName) < 0) {
    throw new Error(`lockName "${lockName}" は SESAME_NAME_LIST に含まれていません`);
  }
}

/* =========================
 * ユーティリティ
 * ========================= */

function decodeHistoryTag(b64) {
  if (!b64) return '';
  const bytes = Utilities.base64Decode(b64);
  return Utilities.newBlob(bytes).getDataAsString('UTF-8');
}

function logHttpError(url, attempt, status, res) {
  const headers = (typeof res.getAllHeaders === 'function') ? res.getAllHeaders() : {};
  const reqId = headers['x-request-id'] || headers['X-Request-Id'] || headers['x-amzn-RequestId'] || headers['x-amz-request-id'] || '';
  let bodySnippet = '';
  try {
    const text = res.getContentText();
    bodySnippet = text ? text.substring(0, 500) : '';
  } catch (e) {
    try {
      bodySnippet = `<binary ${res.getContent().length} bytes>`;
    } catch (_) {
      bodySnippet = '<no-body>';
    }
  }
  console.error('[SesameAPI][HTTP_ERROR]', { attempt, status, url, requestId: String(reqId), headers, body: bodySnippet });
}

function logFetchException(url, attempt, err, extra) {
  const name = err && err.name ? err.name : 'Error';
  const message = err && err.message ? err.message : String(err);
  const stack = err && err.stack ? err.stack : '';
  const snippet = extra && extra.snippet ? extra.snippet : '';
  console.error('[SesameAPI][EXCEPTION]', { attempt, url, name, message, stack, snippet });
}

function summarizeItem(item) {
  return item ? { recordID: item.recordID, timeStamp: item.timeStamp } : null;
}

function getLockNames() {
  const list = PropertiesService.getScriptProperties().getProperty('SESAME_NAME_LIST') || '';
  const names = list.split(',').map(name => name.trim()).filter(name => name);
  if (names.length === 0) {
    throw new Error('Script Properties の SESAME_NAME_LIST (ロックの識別名をカンマ区切りで指定) を設定してください');
  }
  return names;
}

function getLockConfig(lockName) {
  const props = PropertiesService.getScriptProperties();
  return {
    apiKey: props.getProperty(`SESAME_${lockName}_API_KEY`),
    deviceId: props.getProperty(`SESAME_${lockName}_DEVICE_ID`),
  };
}

/** runDaily と backfillAll で共有するスクリプトロックを取得する。取得できなければ null を返す */
function acquireScriptLock() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_WAIT_MS)) {
    console.error('スクリプトロックを取得できませんでした。他の処理 (runDaily / backfillAll) が実行中のため終了します');
    return null;
  }
  return lock;
}

function validateConfig(lockName, cfg) {
  const missing = ['apiKey', 'deviceId'].filter(k => !cfg[k]);
  if (missing.length) {
    throw new Error(`${lockName} の設定不足: ${missing.join(', ')} を Script Properties に設定してください`);
  }
}
