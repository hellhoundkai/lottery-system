/**
 * 闖關達標自助抽獎系統 — Google Apps Script 多台同步後端
 * 功能：
 * 1. 多台電腦／平板同時抽獎，透過 LockService 防止並發超發
 * 2. 所有抽獎紀錄即時寫入「抽獎紀錄」工作表，永久保存不遺失
 * 3. 條件一（過 7 關）與條件二（過 15 關）抽獎人數分開計算
 * 4. 支援雲端撤銷最新一筆、修改獎品設定、重置獎池
 */

const SHEET_LOG = '抽獎紀錄';
const SHEET_STATE = '系統狀態';

function doGet(e) {
  return handleRequest({ action: 'getState' });
}

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    return handleRequest(body);
  } catch (err) {
    return jsonResponse({ ok: false, error: '無效的請求格式：' + err.message });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getDefaultTier1Prizes() {
  const list = [];
  for (let i = 1; i <= 50; i++) {
    list.push('獎 ' + i);
  }
  return list;
}

function createInitialState(customConfig) {
  const config = customConfig || {
    title: '闖關達標自助抽獎系統',
    tier1Prizes: getDefaultTier1Prizes(),
    bonusCardName: '50分加分卡',
    bonusCardCount: 100,
    watchName: '智慧手環',
    watchCount: 3,
    tier2TotalTickets: 100,
    showWatchLeft: true,
    showComboCard: true,
    adminPassword: ''
  };

  const tier1Pool = (config.tier1Prizes || []).map(function(name, idx) {
    return {
      id: 'p_' + (idx + 1),
      name: String(name),
      type: 'special',
      drawn: false
    };
  });

  const watchCount = Math.max(1, parseInt(config.watchCount, 10) || 3);
  const totalT2 = Math.max(watchCount, parseInt(config.tier2TotalTickets, 10) || 100);

  return {
    config: config,
    tier1Pool: tier1Pool,
    tier1BonusLeft: Math.max(0, parseInt(config.bonusCardCount, 10) || 0),
    tier2WatchLeft: watchCount,
    tier2MissLeft: totalT2 - watchCount,
    logs: [],
    nextSeq: 1,
    soundEnabled: true
  };
}

function ensureSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let logSheet = ss.getSheetByName(SHEET_LOG);
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOG);
    logSheet.appendRow(['抽獎序號', '抽獎時間', '裝置名稱', '抽獎模式', '條件一結果', '條件二結果']);
    logSheet.getRange('A1:F1').setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    logSheet.setFrozenRows(1);
  }

  let stateSheet = ss.getSheetByName(SHEET_STATE);
  if (!stateSheet) {
    stateSheet = ss.insertSheet(SHEET_STATE);
    stateSheet.getRange('A1').setValue('STATE_JSON');
    stateSheet.getRange('B1').setValue(JSON.stringify(createInitialState()));
    stateSheet.getRange('A2').setValue('最後更新時間');
    stateSheet.getRange('B2').setValue(formatNow());
  }

  return { ss: ss, logSheet: logSheet, stateSheet: stateSheet };
}

function loadCloudState(stateSheet) {
  const raw = stateSheet.getRange('B1').getValue();
  if (raw) {
    try {
      const parsed = JSON.parse(raw);
      if (parsed && parsed.config && Array.isArray(parsed.tier1Pool)) {
        return parsed;
      }
    } catch (e) {}
  }
  const init = createInitialState();
  saveCloudState(stateSheet, init);
  return init;
}

function saveCloudState(stateSheet, state) {
  stateSheet.getRange('B1').setValue(JSON.stringify(state));
  stateSheet.getRange('B2').setValue(formatNow());
}

function formatNow() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
}

function formatTimeOnly() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Taipei', 'HH:mm:ss');
}

function drawFromTier1(state) {
  const availableSpecials = state.tier1Pool.filter(function(p) { return !p.drawn; });
  const totalLeft = availableSpecials.length + state.tier1BonusLeft;
  if (totalLeft <= 0) return null;

  const pick = Math.floor(Math.random() * totalLeft);
  if (pick < availableSpecials.length) {
    const prize = availableSpecials[pick];
    prize.drawn = true;
    return {
      type: 'special',
      id: prize.id,
      name: prize.name
    };
  } else {
    state.tier1BonusLeft -= 1;
    return {
      type: 'bonus',
      id: 'bonus_card',
      name: state.config.bonusCardName || '50分加分卡'
    };
  }
}

function drawFromTier2(state) {
  const totalLeft = state.tier2WatchLeft + state.tier2MissLeft;
  if (totalLeft <= 0) return null;

  const pick = Math.floor(Math.random() * totalLeft);
  if (pick < state.tier2WatchLeft) {
    state.tier2WatchLeft -= 1;
    return {
      type: 'grand',
      name: state.config.watchName || '智慧手環'
    };
  } else {
    state.tier2MissLeft -= 1;
    return {
      type: 'miss',
      name: '銘謝惠顧（再接再厲）'
    };
  }
}

function handleRequest(body) {
  const action = body.action || 'getState';

  // 純讀取不需要搶寫鎖，但仍確保工作表存在
  if (action === 'getState') {
    const sheets = ensureSheets();
    const state = loadCloudState(sheets.stateSheet);
    return jsonResponse({ ok: true, state: state });
  }

  // 所有會異動獎池與紀錄的操作，一律使用伺服器互斥鎖防止多台同時抽獎超發
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (e) {
    return jsonResponse({ ok: false, error: '目前太多人同時抽獎，請再試一次！' });
  }

  try {
    const sheets = ensureSheets();
    let state = loadCloudState(sheets.stateSheet);

    if (action === 'draw') {
      const mode = body.mode || 'tier1';
      const deviceName = String(body.deviceName || '未命名裝置').slice(0, 30);

      const t1Left = state.tier1Pool.filter(function(p) { return !p.drawn; }).length + state.tier1BonusLeft;
      const t2Left = state.tier2WatchLeft + state.tier2MissLeft;

      if (mode === 'tier1' && t1Left <= 0) {
        return jsonResponse({ ok: false, error: '條件一獎池已全部抽完！', state: state });
      }
      if (mode === 'tier2' && t2Left <= 0) {
        return jsonResponse({ ok: false, error: '條件二籤筒已全部抽完！', state: state });
      }
      if (mode === 'combo' && t1Left <= 0 && t2Left <= 0) {
        return jsonResponse({ ok: false, error: '兩個獎池皆已抽完！', state: state });
      }

      let t1Res = null;
      let t2Res = null;

      if (mode === 'tier1') {
        t1Res = drawFromTier1(state);
      } else if (mode === 'tier2') {
        t2Res = drawFromTier2(state);
      } else if (mode === 'combo') {
        if (t1Left > 0) t1Res = drawFromTier1(state);
        if (t2Left > 0) t2Res = drawFromTier2(state);
      }

      const seqNum = state.nextSeq++;
      const seqLabel = '#' + ('000' + seqNum).slice(-3);
      const timeStr = formatTimeOnly();
      const fullTimeStr = formatNow();
      const modeMap = { tier1: '條件一', tier2: '條件二', combo: '過15關雙抽' };

      const record = {
        seq: seqLabel,
        time: timeStr,
        device: deviceName,
        mode: mode,
        tier1: t1Res,
        tier2: t2Res
      };

      state.logs.unshift(record);
      saveCloudState(sheets.stateSheet, state);

      // 寫入 Google 試算表「抽獎紀錄」工作表
      sheets.logSheet.appendRow([
        seqLabel,
        fullTimeStr,
        deviceName,
        modeMap[mode] || mode,
        t1Res ? t1Res.name : '',
        t2Res ? t2Res.name : ''
      ]);

      return jsonResponse({ ok: true, record: record, state: state });
    }

    if (action === 'undo') {
      if (!state.logs || state.logs.length === 0) {
        return jsonResponse({ ok: false, error: '目前沒有可撤銷的紀錄', state: state });
      }
      const latest = state.logs[0];

      if (latest.tier1) {
        if (latest.tier1.type === 'bonus') {
          state.tier1BonusLeft += 1;
        } else if (latest.tier1.type === 'special') {
          const found = state.tier1Pool.find(function(p) { return p.id === latest.tier1.id; });
          if (found) found.drawn = false;
        }
      }
      if (latest.tier2) {
        if (latest.tier2.type === 'grand') {
          state.tier2WatchLeft += 1;
        } else {
          state.tier2MissLeft += 1;
        }
      }

      state.logs.shift();
      state.nextSeq = Math.max(1, state.nextSeq - 1);
      saveCloudState(sheets.stateSheet, state);

      // 同步刪除試算表最後一列紀錄
      const lastRow = sheets.logSheet.getLastRow();
      if (lastRow > 1) {
        const lastSeq = String(sheets.logSheet.getRange(lastRow, 1).getValue());
        if (lastSeq === latest.seq) {
          sheets.logSheet.deleteRow(lastRow);
        }
      }

      return jsonResponse({ ok: true, undoneSeq: latest.seq, state: state });
    }

    if (action === 'saveSettings') {
      const incomingConfig = body.config || {};
      const rebuildPool = !!body.rebuildPool;

      if (rebuildPool) {
        const newConfig = Object.assign({}, state.config, incomingConfig);
        state = createInitialState(newConfig);
        // 清空紀錄表（保留標題列）
        const lastRow = sheets.logSheet.getLastRow();
        if (lastRow > 1) {
          sheets.logSheet.deleteRows(2, lastRow - 1);
        }
      } else {
        state.config.title = incomingConfig.title || state.config.title;
        if (typeof incomingConfig.showWatchLeft === 'boolean') {
          state.config.showWatchLeft = incomingConfig.showWatchLeft;
        }
        if (typeof incomingConfig.showComboCard === 'boolean') {
          state.config.showComboCard = incomingConfig.showComboCard;
        }
        if (typeof incomingConfig.adminPassword === 'string') {
          state.config.adminPassword = incomingConfig.adminPassword;
        }
      }

      saveCloudState(sheets.stateSheet, state);
      return jsonResponse({ ok: true, state: state });
    }

    if (action === 'reset') {
      state = createInitialState(Object.assign({}, state.config));
      saveCloudState(sheets.stateSheet, state);
      const lastRow = sheets.logSheet.getLastRow();
      if (lastRow > 1) {
        sheets.logSheet.deleteRows(2, lastRow - 1);
      }
      return jsonResponse({ ok: true, state: state });
    }

    if (action === 'adjustTier2Miss') {
      const newMissLeft = Math.max(0, parseInt(body.newMissLeft, 10) || 0);
      const t2DrawnCount = (state.logs || []).filter(function(l) { return !!l.tier2; }).length;
      state.tier2MissLeft = newMissLeft;
      state.config.tier2TotalTickets = t2DrawnCount + state.tier2WatchLeft + newMissLeft;
      saveCloudState(sheets.stateSheet, state);
      return jsonResponse({ ok: true, state: state });
    }

    if (action === 'importState') {
      if (!body.state || !body.state.config || !Array.isArray(body.state.tier1Pool)) {
        return jsonResponse({ ok: false, error: '匯入資料格式錯誤' });
      }
      state = body.state;
      saveCloudState(sheets.stateSheet, state);

      // 重建試算表紀錄工作表
      const lastRow = sheets.logSheet.getLastRow();
      if (lastRow > 1) {
        sheets.logSheet.deleteRows(2, lastRow - 1);
      }
      const modeMap = { tier1: '條件一', tier2: '條件二', combo: '過15關雙抽' };
      const reversed = state.logs.slice().reverse();
      if (reversed.length > 0) {
        const rows = reversed.map(function(l) {
          return [
            l.seq,
            l.time,
            l.device || '匯入資料',
            modeMap[l.mode] || l.mode,
            l.tier1 ? l.tier1.name : '',
            l.tier2 ? l.tier2.name : ''
          ];
        });
        sheets.logSheet.getRange(2, 1, rows.length, 6).setValues(rows);
      }

      return jsonResponse({ ok: true, state: state });
    }

    return jsonResponse({ ok: false, error: '未知的操作：' + action });
  } finally {
    lock.releaseLock();
  }
}
