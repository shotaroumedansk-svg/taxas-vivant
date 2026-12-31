/**
 * TAXAS TAC_問題マスター & 理論マスター 連携 API (Code.gs) - v3
 * 制限時間: 分 / 学習ログの所要時間: 秒
 * 計算系アクション: record / update / delete (従来通り)
 * 理論系GET: ?type=theory
 * 理論系アクション: theory_record / theory_undo / theory_memo
 */
const SHEET_MASTER = '問題マスター';
const SHEET_LOG = '学習ログ';
const SHEET_THEORY_MASTER = 'TheoryMaster';
const SHEET_THEORY_LOG = 'TheoryLogs';

function doGet(e) {
  try {
    const type = (e && e.parameter && e.parameter.type) ? String(e.parameter.type) : '';
    if (type === 'theory') {
      return handleTheoryGet();
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const mSheet = ss.getSheetByName(SHEET_MASTER);
    const lSheet = ss.getSheetByName(SHEET_LOG);

    if (!mSheet || !lSheet) {
      return jsonResponse({ ok: false, error: '「問題マスター」または「学習ログ」シートが見つかりません。' });
    }

    const todayStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd');
    const logValues = lSheet.getDataRange().getValues();

    const stats = {}; // 問題IDごとの集計
    const logs = [];  // 全履歴リスト
    let todayCount = 0;
    let todaySec = 0;

    // 学習ログ走査（古い順 → stats.recent が時系列順になる）
    for (let i = 1; i < logValues.length; i++) {
      const [logId, dt, qId, result, within, sec] = logValues[i];
      if (!logId && !qId) continue;

      const key = String(qId);
      const resStr = String(result || '');
      const secNum = Number(sec || 0);
      const withinBool = Boolean(within);
      const dtObj = dt ? new Date(dt) : null;
      const dateStr = dtObj && !isNaN(dtObj) ? Utilities.formatDate(dtObj, 'Asia/Tokyo', 'yyyy/MM/dd') : '';
      const dateTimeStr = dtObj && !isNaN(dtObj) ? Utilities.formatDate(dtObj, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm') : String(dt || '');

      if (dateStr === todayStr) {
        todayCount += 1;
        todaySec += secNum;
      }

      if (!stats[key]) {
        stats[key] = { count: 0, status: '', withinLimit: true, lastDate: '', lastSec: 0, history: [] };
      }
      stats[key].count += 1;
      stats[key].status = resStr;
      stats[key].withinLimit = withinBool;
      stats[key].lastSec = secNum;
      if (dateStr) stats[key].lastDate = dateStr;
      if (resStr) stats[key].history.push(resStr);

      logs.push({
        logId: String(logId || ''),
        dateTime: dateTimeStr,
        date: dateStr,
        id: key,
        status: resStr,
        withinLimit: withinBool,
        elapsedSec: secNum
      });
    }

    logs.reverse();

    const masterValues = mSheet.getDataRange().getValues();
    const tasks = [];
    for (let i = 1; i < masterValues.length; i++) {
      const r = masterValues[i];
      if (!r[0]) continue;
      const id = String(r[0]);
      const st = stats[id] || { count: 0, status: '', withinLimit: true, lastDate: '', lastSec: 0, history: [] };
      tasks.push({
        id: id,
        subject: String(r[1] || ''),
        course: String(r[2] || ''),
        material: String(r[3] || ''),
        unit: String(r[4] || ''),
        no: String(r[5] || ''),
        title: String(r[6] || ''),
        limitMin: Number(r[7] || 0),
        status: st.status,
        count: st.count,
        withinLimit: st.withinLimit,
        lastDate: st.lastDate,
        lastSec: st.lastSec,
        recent: st.history.slice(-3)
      });
    }

    return jsonResponse({
      ok: true,
      tasks,
      logs,
      todayStats: { count: todayCount, totalSec: todaySec }
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function handleTheoryGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tmSheet = ss.getSheetByName(SHEET_THEORY_MASTER);
  const tlSheet = ss.getSheetByName(SHEET_THEORY_LOG);

  if (!tmSheet || !tlSheet) {
    return jsonResponse({ ok: false, error: '「TheoryMaster」または「TheoryLogs」シートが見つかりません。' });
  }

  const mValues = tmSheet.getDataRange().getValues();
  const master = [];
  for (let i = 1; i < mValues.length; i++) {
    const r = mValues[i];
    if (!r[0]) continue;
    master.push({
      id: String(r[0]),
      no: String(r[1] || ''),
      title: String(r[2] || ''),
      rank: String(r[3] || ''),
      status: String(r[4] || ''),
      count: Number(r[5] || 0),
      lastDate: formatDateCell(r[6]),
      nextDate: formatDateCell(r[7]),
      memo: String(r[8] || '')
    });
  }

  const lValues = tlSheet.getDataRange().getValues();
  const logs = [];
  const activeDateSet = {};
  for (let i = 1; i < lValues.length; i++) {
    const r = lValues[i];
    if (!r[0] && !r[1]) continue;
    const dateStr = formatDateCell(r[3]);
    if (dateStr) activeDateSet[dateStr] = true;
    logs.push({
      logId: String(r[0] || ''),
      id: String(r[1] || ''),
      no: String(r[2] || ''),
      date: dateStr,
      status: String(r[4] || '')
    });
  }

  return jsonResponse({
    ok: true,
    master,
    logs,
    activeDates: Object.keys(activeDateSet).sort()
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // --- 理論系アクション ---
    if (body.action === 'theory_record' || body.action === 'theory_undo' || body.action === 'theory_memo') {
      return handleTheoryPost(ss, body);
    }

    // --- 以下、既存の計算系アクション ---
    const lSheet = ss.getSheetByName(SHEET_LOG);
    if (!lSheet) {
      return jsonResponse({ ok: false, error: '「学習ログ」シートが見つかりません。' });
    }

    if (body.action === 'record') {
      const now = new Date();
      const rand = Math.floor(Math.random() * 90 + 10);
      const logId = 'LOG-' + Utilities.formatDate(now, 'Asia/Tokyo', 'yyyyMMdd-HHmmss') + '-' + rand;
      const dtStr = Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
      const { id, status, withinLimit, elapsedSec } = body;

      lSheet.appendRow([
        logId,
        dtStr,
        String(id),
        String(status),
        Boolean(withinLimit),
        Number(elapsedSec || 0)
      ]);

      return jsonResponse({
        ok: true,
        logId,
        dateTime: Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'),
        date: Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd'),
        id: String(id),
        status: String(status),
        withinLimit: Boolean(withinLimit),
        elapsedSec: Number(elapsedSec || 0)
      });
    }

    if (body.action === 'update') {
      const { logId, status, withinLimit, elapsedSec } = body;
      const data = lSheet.getDataRange().getValues();
      let updated = false;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(logId)) {
          lSheet.getRange(i + 1, 4).setValue(String(status));
          lSheet.getRange(i + 1, 5).setValue(Boolean(withinLimit));
          lSheet.getRange(i + 1, 6).setValue(Number(elapsedSec || 0));
          updated = true;
          break;
        }
      }
      return jsonResponse({ ok: updated, logId, error: updated ? undefined : '対象ログが見つかりませんでした。' });
    }

    if (body.action === 'delete') {
      const { logId } = body;
      const data = lSheet.getDataRange().getValues();
      let deleted = false;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(logId)) {
          lSheet.deleteRow(i + 1);
          deleted = true;
          break;
        }
      }
      return jsonResponse({ ok: deleted, logId, error: deleted ? undefined : '対象ログが見つかりませんでした。' });
    }

    return jsonResponse({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function handleTheoryPost(ss, body) {
  const tmSheet = ss.getSheetByName(SHEET_THEORY_MASTER);
  const tlSheet = ss.getSheetByName(SHEET_THEORY_LOG);
  if (!tmSheet || !tlSheet) {
    return jsonResponse({ ok: false, error: '「TheoryMaster」または「TheoryLogs」シートが見つかりません。' });
  }

  // 1. 理論チェック新規記録
  if (body.action === 'theory_record') {
    const now = new Date();
    const rand = Math.floor(Math.random() * 90 + 10);
    const logId = 'TL-' + Utilities.formatDate(now, 'Asia/Tokyo', 'yyyyMMdd-HHmmss') + '-' + rand;
    const todayStr = body.date ? String(body.date) : Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy-MM-dd');
    const createdAt = Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    const status = String(body.status || '');
    const id = String(body.id || ('消-理-' + body.no));
    const no = String(body.no || '');

    tlSheet.appendRow([logId, id, no, todayStr, status, createdAt]);
    recalcTheoryMasterRow(tmSheet, tlSheet, id);

    return jsonResponse({ ok: true, logId, id, no, date: todayStr, status });
  }

  // 2. 理論ログ1件取り消し（削除）＆マスター再計算
  if (body.action === 'theory_undo') {
    const logId = String(body.logId || '');
    const data = tlSheet.getDataRange().getValues();
    let targetId = '';
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === logId) {
        targetId = String(data[i][1]);
        tlSheet.deleteRow(i + 1);
        break;
      }
    }
    if (!targetId) {
      return jsonResponse({ ok: false, error: '対象ログが見つかりませんでした。' });
    }
    recalcTheoryMasterRow(tmSheet, tlSheet, targetId);
    return jsonResponse({ ok: true, logId, id: targetId });
  }

  // 3. 1行メモ保存
  if (body.action === 'theory_memo') {
    const id = String(body.id || ('消-理-' + body.no));
    const memo = String(body.memo || '');
    const mData = tmSheet.getDataRange().getValues();
    for (let i = 1; i < mData.length; i++) {
      if (String(mData[i][0]) === id) {
        tmSheet.getRange(i + 1, 9).setValue(memo);
        return jsonResponse({ ok: true, id, memo });
      }
    }
    return jsonResponse({ ok: false, error: '対象理論が見つかりませんでした。' });
  }

  return jsonResponse({ ok: false, error: 'Unknown theory action' });
}

function recalcTheoryMasterRow(tmSheet, tlSheet, targetId) {
  const lData = tlSheet.getDataRange().getValues();
  let count = 0;
  let lastStatus = '';
  let lastDate = '';

  for (let i = 1; i < lData.length; i++) {
    if (String(lData[i][1]) === targetId) {
      count++;
      lastDate = formatDateCell(lData[i][3]);
      lastStatus = String(lData[i][4] || '');
    }
  }

  const nextDate = (lastDate && lastStatus) ? addDaysStr(lastDate, intervalByStatus(lastStatus)) : '';
  const mData = tmSheet.getDataRange().getValues();
  for (let i = 1; i < mData.length; i++) {
    if (String(mData[i][0]) === targetId) {
      // E:status(5), F:count(6), G:last_date(7), H:next_date(8)
      tmSheet.getRange(i + 1, 5, 1, 4).setValues([[lastStatus, count, lastDate, nextDate]]);
      break;
    }
  }
}

function intervalByStatus(status) {
  if (status === '〇') return 14;
  if (status === '△') return 5;
  return 2;
}

function addDaysStr(dateStr, days) {
  const parts = dateStr.split('-');
  if (parts.length !== 3) return '';
  const d = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  d.setDate(d.getDate() + days);
  return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd');
}

function formatDateCell(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val)) {
    return Utilities.formatDate(val, 'Asia/Tokyo', 'yyyy-MM-dd');
  }
  return String(val).replace(/\//g, '-').slice(0, 10);
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
