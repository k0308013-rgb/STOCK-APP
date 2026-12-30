/**
 * 指數型投資紀錄 - 手機專屬 APP 後端腳本 (安全強化版)
 * 支援：
 *  1. API_SECRET 指令碼屬性暗號驗證 (所有讀取/新增/修改/刪除均強制走 POST 驗證)
 *  2. 關閉 GAS 網頁直開入口 (API Only，防止網址外洩繞過驗證)
 *  3. 防暴力猜密碼鎖定 (CacheService：連續錯誤 5 次自動鎖定 10 分鐘)
 *  4. 異動自動備份 (修改或刪除交易前自動留存原始紀錄於 [系統異動備份] 工作表)
 *
 * 【首次啟用步驟】
 * 請到 Google Apps Script 左側「專案設定 (齒輪)」→「指令碼屬性」→ 新增屬性：
 *   屬性名稱：API_SECRET
 *   值：請設定一組 16~32 碼以上的專屬安全暗號
 */

const AUTH_MAX_ATTEMPTS = 5;
const AUTH_LOCK_SECONDS = 600; // 10 分鐘

function createJsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 常數時間字串比對，降低時序分析風險
 */
function safeCompareSecret(a, b) {
  const strA = String(a || '');
  const strB = String(b || '');
  let diff = strA.length ^ strB.length;
  const maxLen = Math.max(strA.length, strB.length);
  for (let i = 0; i < maxLen; i++) {
    const codeA = i < strA.length ? strA.charCodeAt(i) : 0;
    const codeB = i < strB.length ? strB.charCodeAt(i) : 0;
    diff |= (codeA ^ codeB);
  }
  return diff === 0 && strA.length > 0;
}

/**
 * 驗證 API 暗號 + 防暴力破解冷卻機制
 */
function verifyApiToken(token) {
  const cache = CacheService.getScriptCache();
  const lockUntilStr = cache.get('AUTH_LOCK_UNTIL');
  const now = Date.now();

  if (lockUntilStr) {
    const lockUntil = Number(lockUntilStr);
    if (lockUntil > now) {
      const remainMin = Math.max(1, Math.ceil((lockUntil - now) / 60000));
      return {
        ok: false,
        code: 'LOCKED',
        message: `暗號驗證失敗次數過多，系統已暫時鎖定，請約 ${remainMin} 分鐘後再試`
      };
    } else {
      cache.remove('AUTH_LOCK_UNTIL');
      cache.remove('AUTH_FAIL_COUNT');
    }
  }

  const validToken = PropertiesService.getScriptProperties().getProperty('API_SECRET');
  if (!validToken || String(validToken).trim() === '') {
    return {
      ok: false,
      code: 'NOT_CONFIGURED',
      message: '後端尚未設定 API_SECRET！請先至 Apps Script「專案設定 → 指令碼屬性」新增 API_SECRET'
    };
  }

  if (!token || !safeCompareSecret(String(token).trim(), String(validToken).trim())) {
    const failCount = Number(cache.get('AUTH_FAIL_COUNT') || '0') + 1;
    cache.put('AUTH_FAIL_COUNT', String(failCount), AUTH_LOCK_SECONDS);

    if (failCount >= AUTH_MAX_ATTEMPTS) {
      const lockUntil = now + AUTH_LOCK_SECONDS * 1000;
      cache.put('AUTH_LOCK_UNTIL', String(lockUntil), AUTH_LOCK_SECONDS);
      return {
        ok: false,
        code: 'LOCKED',
        message: `連續錯誤達 ${AUTH_MAX_ATTEMPTS} 次，為保護試算表安全已鎖定 10 分鐘`
      };
    }

    const remaining = AUTH_MAX_ATTEMPTS - failCount;
    return {
      ok: false,
      code: 'UNAUTHORIZED',
      message: `驗證失敗：API 暗號錯誤（還剩 ${remaining} 次機會）`
    };
  }

  // 驗證通過：清除錯誤計數
  cache.remove('AUTH_FAIL_COUNT');
  cache.remove('AUTH_LOCK_UNTIL');
  return { ok: true };
}

/**
 * 關閉 GET 網頁直開入口，徹底防範他人直接開啟 GAS 網址存取資料
 */
function doGet(e) {
  return createJsonResponse({
    success: false,
    code: 'METHOD_NOT_ALLOWED',
    message: '存取被拒：此端點已啟用安全保護，請透過專屬 APP 安全通道連線。'
  });
}

/**
 * 統一安全入口 (所有讀取、新增、修改、刪除均透過 POST + 暗號驗證)
 */
function doPost(e) {
  try {
    let payload = {};
    if (e && e.postData && e.postData.contents) {
      payload = JSON.parse(e.postData.contents);
    } else if (e && e.parameter) {
      payload = e.parameter;
    }

    // 1. 強制驗證 API 暗號
    const auth = verifyApiToken(payload.token);
    if (!auth.ok) {
      return createJsonResponse({
        success: false,
        code: auth.code,
        message: auth.message
      });
    }

    // 2. 分派指令
    const action = payload.action || 'add';
    let result;

    if (action === 'verify') {
      result = { success: true, message: '安全暗號驗證通過！' };
    } else if (action === 'getData') {
      const data = getInitialData();
      data.success = true;
      result = data;
    } else if (action === 'delete') {
      result = deleteTransaction(payload.rowIndex);
    } else if (action === 'update') {
      result = updateTransaction(payload);
    } else if (action === 'add') {
      result = addTransaction(payload);
    } else if (action === 'saveAnnualSnapshot') {
      result = saveAnnualSnapshot(payload);
    } else {
      result = { success: false, message: '未知的操作指令: ' + action };
    }

    return createJsonResponse(result);
  } catch (err) {
    return createJsonResponse({
      success: false,
      message: '伺服器處理錯誤: ' + err.toString()
    });
  }
}

/**
 * 異動自動備份：在修改或刪除前，將原始資料列寫入 [系統異動備份] 工作表
 */
function backupTransactionRow(ss, actionLabel, rowIndex, oldRowValues, note) {
  try {
    let backupSheet = ss.getSheetByName('系統異動備份');
    if (!backupSheet) {
      backupSheet = ss.insertSheet('系統異動備份');
      const headers = [
        '備份時間', '動作類型', '原列號',
        '日期', '標的', '市場', '類別', '成交價', '股數', '手續費', '原幣成本', '匯率', '台幣成本',
        '備註'
      ];
      backupSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      try {
        backupSheet.getRange(1, 1, 1, headers.length)
          .setFontWeight('bold')
          .setBackground('#1e293b')
          .setFontColor('#fbbf24');
        backupSheet.setFrozenRows(1);
      } catch (styleErr) {}
    }

    const timestampStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm:ss');
    const normalizedRow = [];
    for (let i = 0; i < 10; i++) {
      let val = (oldRowValues && i < oldRowValues.length) ? oldRowValues[i] : '';
      if (val instanceof Date) {
        val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy/MM/dd');
      }
      normalizedRow.push(val);
    }

    backupSheet.appendRow([
      timestampStr,
      actionLabel,
      rowIndex,
      normalizedRow[0],
      normalizedRow[1],
      normalizedRow[2],
      normalizedRow[3],
      normalizedRow[4],
      normalizedRow[5],
      normalizedRow[6],
      normalizedRow[7],
      normalizedRow[8],
      normalizedRow[9],
      note || ''
    ]);
  } catch (err) {
    Logger.log('寫入系統異動備份錯誤: ' + err);
  }
}

/**
 * 動態偵測「資產總覽與總報酬」的持股區塊邊界與總結列號（不再寫死第 15/18/19/20 列）
 */
function findOverviewBounds(overviewSheet) {
  const maxScan = Math.min(80, Math.max(20, overviewSheet.getLastRow() - 5));
  const colA = overviewSheet.getRange(6, 1, maxScan, 1).getValues();

  let summaryHeaderRow = -1;
  let costRow = -1;
  let mvRow = -1;
  let retRow = -1;
  let usdCashRow = -1;
  let lastHoldingRow = 6;

  for (let i = 0; i < colA.length; i++) {
    const rowNum = 6 + i;
    const text = String(colA[i][0] || '').trim();

    if (summaryHeaderRow === -1 && (text.indexOf('二、全球總資產') !== -1 || text.indexOf('總資產總報酬對比') !== -1)) {
      summaryHeaderRow = rowNum;
    }
    if (text.indexOf('累計總投入成本') !== -1) costRow = rowNum;
    if (text.indexOf('目前總市值') !== -1 && rowNum > 10) mvRow = rowNum;
    if (text.indexOf('總報酬率') !== -1 && rowNum > 10) retRow = rowNum;

    if (summaryHeaderRow === -1 && text !== '') {
      lastHoldingRow = rowNum;
      if (text === 'USD現金') usdCashRow = rowNum;
    }
  }

  return {
    lastHoldingRow: lastHoldingRow >= 6 ? lastHoldingRow : 15,
    usdCashRow: usdCashRow,
    summaryHeaderRow: summaryHeaderRow !== -1 ? summaryHeaderRow : 17,
    costRow: costRow !== -1 ? costRow : 18,
    mvRow: mvRow !== -1 ? mvRow : 19,
    retRow: retRow !== -1 ? retRow : 20
  };
}

/**
 * 若某標的尚未出現在「資產總覽與總報酬」，自動插入一列並補齊所有即時股價與統計公式
 */
function ensureTickerInOverview(overviewSheet, ticker, market, fallbackPrice) {
  const cleanTicker = String(ticker || '').trim();
  if (!cleanTicker) return false;

  const bounds = findOverviewBounds(overviewSheet);
  const existingCount = Math.max(1, bounds.lastHoldingRow - 5);
  const existingVals = overviewSheet.getRange(6, 1, existingCount, 1).getValues();
  const targetKey = cleanTicker.toUpperCase();

  for (let i = 0; i < existingVals.length; i++) {
    if (String(existingVals[i][0] || '').trim().toUpperCase() === targetKey) {
      return false; // 已存在，不重複新增
    }
  }

  // 優先插在 USD現金 前一列（讓 SUM(H6:H15) 與跨頁參照自動擴展），否則插在最後持股下一列
  const insertRow = (bounds.usdCashRow >= 7) ? bounds.usdCashRow : (bounds.lastHoldingRow + 1);
  overviewSheet.insertRowBefore(insertRow);
  try {
    // 防止因前一列隱藏（例如已結清的 VT/VUG）而繼承隱藏屬性
    overviewSheet.showRows(insertRow, 1);
  } catch (e) {}

  const r = insertRow;
  const cleanMarket = String(market || '台股').trim() || '台股';
  const safeFallback = (Number(fallbackPrice) > 0) ? Number(fallbackPrice) : 0;

  // 智慧即時股價公式：台股優先 GOOGLEFINANCE，若為新型主動式 ETF（如 00981A）自動改抓 Yahoo 股市，最終以最近成交價保底
  let priceFormula;
  if (cleanMarket === '美金') {
    priceFormula = 1;
  } else if (cleanMarket === '台股') {
    priceFormula = `=IFERROR(GOOGLEFINANCE("TPE:"&A${r}), IFERROR(VALUE(IMPORTXML("https://tw.stock.yahoo.com/quote/"&A${r}&".TW", "//span[contains(@class,'Fz(32px)')]")), ${safeFallback}))`;
  } else if (cleanMarket === '英股') {
    priceFormula = `=IFERROR(GOOGLEFINANCE("LON:"&A${r}), ${safeFallback})`;
  } else {
    priceFormula = `=IFERROR(GOOGLEFINANCE(A${r}), ${safeFallback})`;
  }

  const rowValues = [
    cleanTicker,
    cleanMarket,
    `=SUMIFS('歷史交易明細'!F:F, '歷史交易明細'!B:B, A${r}, '歷史交易明細'!D:D, "買進") + SUMIFS('歷史交易明細'!F:F, '歷史交易明細'!B:B, A${r}, '歷史交易明細'!D:D, "股息再投入") - SUMIFS('歷史交易明細'!F:F, '歷史交易明細'!B:B, A${r}, '歷史交易明細'!D:D, "賣出")`,
    `=SUMIFS('歷史交易明細'!H:H, '歷史交易明細'!B:B, A${r})`,
    `=IF(C${r}<=0, 0, D${r}/C${r})`,
    priceFormula,
    `=C${r}*F${r}`,
    `=G${r}*IF(OR(B${r}="美股", B${r}="英股", B${r}="美金"), $B$3, 1)`,
    '',
    0,
    `=IF($Q$4=0, 0, H${r}/$Q$4)`,
    `=J${r}-K${r}`,
    `=IF(ABS(L${r})<0.05,"維持",IF(L${r}>0,"偏低：可買入","偏高：可減碼/暫停買"))`,
    `=L${r}*$Q$4`
  ];

  // 複製第 8 列（無合併儲存格的標準列）樣式，維持試算表整齊美觀
  const targetRange = overviewSheet.getRange(r, 1, 1, 14);
  try {
    overviewSheet.getRange(8, 1, 1, 14).copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  } catch (e) {}

  targetRange.setValues([rowValues]);

  // 確保 Q2 / Q3 / Q4 總計範圍涵蓋最新所有持股列
  const updatedBounds = findOverviewBounds(overviewSheet);
  const endRow = updatedBounds.lastHoldingRow;
  try {
    overviewSheet.getRange('Q2').setFormula(`=SUMIFS(H6:H${endRow}, B6:B${endRow}, "台股")`);
    overviewSheet.getRange('Q3').setFormula(`=SUMIFS(H6:H${endRow}, B6:B${endRow}, "<>台股")`);
    overviewSheet.getRange('Q4').setFormula(`=SUM(H6:H${endRow})`);
  } catch (e) {
    Logger.log('更新 Q2-Q4 範圍錯誤: ' + e);
  }

  return true;
}

/**
 * 掃描「歷史交易明細」中所有已成交標的，自動把尚未登錄在「資產總覽與總報酬」的新標的補上
 */
function syncAllMissingTickersToOverview(ss, txData) {
  try {
    const overviewSheet = ss.getSheetByName('資產總覽與總報酬');
    if (!overviewSheet || !txData || txData.length === 0) return false;

    const tickerMeta = {};
    for (let i = 0; i < txData.length; i++) {
      const row = txData[i];
      const ticker = String(row[1] || '').trim();
      const market = String(row[2] || '台股').trim();
      const type = String(row[3] || '').trim();
      const price = Number(row[4]) || 0;
      if (ticker && (type === '買進' || type === '賣出' || type === '股息再投入')) {
        const key = ticker.toUpperCase();
        if (!tickerMeta[key]) {
          tickerMeta[key] = { ticker: ticker, market: market, price: price };
        } else {
          tickerMeta[key].market = market || tickerMeta[key].market;
          if (price > 0) tickerMeta[key].price = price;
        }
      }
    }

    let addedAny = false;
    const keys = Object.keys(tickerMeta);
    for (let k = 0; k < keys.length; k++) {
      const info = tickerMeta[keys[k]];
      if (ensureTickerInOverview(overviewSheet, info.ticker, info.market, info.price)) {
        addedAny = true;
      }
    }

    if (addedAny) {
      SpreadsheetApp.flush();
    }
    return addedAny;
  } catch (err) {
    Logger.log('自動同步新標的至資產總覽錯誤: ' + err);
    return false;
  }
}

/**
 * 取得 App 首頁資產儀表板、個別持股明細、歷史紀錄
 */
function getInitialData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  let usdRate = 32.4;
  let totalCost = 0;
  let totalMarketValue = 0;
  let returnRate = 0;
  const holdings = [];

  // 1. 從「歷史交易明細」統計各標的真實累計台幣成本
  const twdCostMap = {};
  const recentRecords = [];
  let txData = [];
  try {
    const txSheet = ss.getSheetByName('歷史交易明細');
    if (txSheet && txSheet.getLastRow() >= 6) {
      txData = txSheet.getRange(6, 1, txSheet.getLastRow() - 5, 10).getValues();
      
      // 計算累計台幣成本
      for (let i = 0; i < txData.length; i++) {
        const ticker = txData[i][1];
        const cost = txData[i][9]; // J欄: 折合台幣總成本
        if (ticker && typeof cost === 'number') {
          twdCostMap[ticker] = (twdCostMap[ticker] || 0) + cost;
        }
      }

      // 抓取全部歷史交易明細（倒序，完全不設筆數上限，供歷史搜尋、單一標的戰績與月度統計完整使用）
      for (let i = txData.length - 1; i >= 0; i--) {
        const row = txData[i];
        const dateVal = row[0];
        const ticker = row[1];
        const type = row[3];
        
        if (ticker && type) {
          let dateStr = '';
          let rawDate = '';
          if (dateVal instanceof Date) {
            dateStr = Utilities.formatDate(dateVal, Session.getScriptTimeZone(), 'yyyy/MM/dd');
            rawDate = Utilities.formatDate(dateVal, Session.getScriptTimeZone(), 'yyyy-MM-dd');
          } else {
            dateStr = String(dateVal || '');
            const parts = dateStr.split('/');
            if (parts.length === 3) {
              rawDate = `${parts[0]}-${String(parts[1]).padStart(2, '0')}-${String(parts[2]).padStart(2, '0')}`;
            } else {
              rawDate = dateStr;
            }
          }

          recentRecords.push({
            rowIndex: 6 + i,
            date: dateStr,
            rawDate: rawDate,
            ticker: ticker,
            market: row[2] || '台股',
            type: type,
            price: Number(row[4]) || 0,
            shares: Number(row[5]) || 0,
            fee: Number(row[6]) || 0,
            exchangeRate: Number(row[8]) || 1,
            twdCost: Number(row[9]) || 0
          });
        }
      }
    }
  } catch (e) {
    Logger.log('統計歷史交易錯誤: ' + e);
  }

  // 2. 先自動將「歷史交易明細」中的新標的（例如 00981A）補登至「資產總覽與總報酬」，再動態讀取全部持股
  syncAllMissingTickersToOverview(ss, txData);

  try {
    const overviewSheet = ss.getSheetByName('資產總覽與總報酬');
    if (overviewSheet) {
      const bounds = findOverviewBounds(overviewSheet);

      const rateVal = overviewSheet.getRange('B3').getValue();
      if (typeof rateVal === 'number' && rateVal > 0) usdRate = rateVal;

      const costVal = overviewSheet.getRange(bounds.costRow, 3).getValue();
      if (typeof costVal === 'number') totalCost = costVal;

      const valVal = overviewSheet.getRange(bounds.mvRow, 3).getValue();
      if (typeof valVal === 'number') totalMarketValue = valVal;

      const retVal = overviewSheet.getRange(bounds.retRow, 3).getValue();
      if (typeof retVal === 'number') returnRate = retVal;

      // 動態讀取第 6 列到最後一筆持股列的各標的部位資訊（自動支援無限擴充新標的！）
      // A:標的, B:市場, C:總股數, D:總投入成本(原幣), E:持股淨成本, F:現價, G:總市值(原幣), H:總市值(TWD), I:目標權重配置, J:目標權重, K:實際權重
      const numHoldingRows = Math.max(1, bounds.lastHoldingRow - 5);
      const stockData = overviewSheet.getRange(6, 1, numHoldingRows, 11).getValues();
      for (let i = 0; i < stockData.length; i++) {
        const row = stockData[i];
        const ticker = String(row[0] || '').trim();
        const market = String(row[1] || '台股').trim();
        if (!ticker) continue;

        const shares = Number(row[2]) || 0;
        const costOrig = Number(row[3]) || 0;
        const avgCostOrig = Number(row[4]) || 0;
        const price = Number(row[5]) || 0;
        const marketValueOrig = Number(row[6]) || 0;
        const marketValueTwd = Number(row[7]) || 0;
        const weight = Number(row[10]) || 0;

        // 台幣歷史總成本與未實現損益
        const costTwd = twdCostMap[ticker] !== undefined 
          ? twdCostMap[ticker] 
          : (market === '台股' ? costOrig : costOrig * usdRate);

        const profitTwd = marketValueTwd - costTwd;
        let profitRate = 0;
        if (costTwd > 0) {
          profitRate = (profitTwd / costTwd) * 100;
        } else if (costTwd < 0) {
          // 已實現獲利超過成本時成本為負
          profitRate = profitTwd > 0 ? 100 : 0;
        }

        holdings.push({
          ticker: ticker,
          market: market,
          shares: shares,
          price: price,
          costOrig: costOrig,
          avgCostOrig: avgCostOrig,
          marketValueOrig: marketValueOrig,
          marketValueTwd: marketValueTwd,
          costTwd: costTwd,
          profitTwd: profitTwd,
          profitRate: profitRate,
          weight: weight * 100 // 轉為百分比 (例如 18.5)
        });
      }
    }
  } catch (e) {
    Logger.log('讀取總覽錯誤: ' + e);
  }

  // 3. 取得或產生每日資產走勢 (Engine A 歷史回溯 + Engine B 每日打卡)
  let timelineData = [];
  try {
    timelineData = getOrGenerateTimeline(ss, totalMarketValue, totalCost, returnRate, usdRate, txData);
  } catch (e) {
    Logger.log('產生資產走勢錯誤: ' + e);
  }

  // 4. 統計歷年與逐月實際已投入成本 (過濾空白範本列)
  const yearlyInvestedMap = {};
  const monthlyInvestedMap = {};
  const currentYear = (new Date()).getFullYear();
  let currentYearInvested = 0;
  if (txData && txData.length > 0) {
    for (let i = 0; i < txData.length; i++) {
      const dVal = txData[i][0];
      const ticker = String(txData[i][1] || '').trim();
      const type = String(txData[i][3] || '').trim();
      const cost = Number(txData[i][9]) || 0;
      if (!ticker || !type) continue;
      let yr = null;
      let mo = null;
      if (dVal instanceof Date) {
        yr = dVal.getFullYear();
        mo = dVal.getMonth() + 1;
      } else if (dVal) {
        const parts = String(dVal).replace(/-/g, '/').split('/');
        if (parts.length >= 2) {
          yr = parseInt(parts[0], 10);
          mo = parseInt(parts[1], 10);
        }
      }
      if (yr && !isNaN(yr)) {
        yearlyInvestedMap[yr] = (yearlyInvestedMap[yr] || 0) + cost;
        if (mo && !isNaN(mo) && mo >= 1 && mo <= 12) {
          const ymKey = `${yr}-${String(mo).padStart(2, '0')}`;
          monthlyInvestedMap[ymKey] = (monthlyInvestedMap[ymKey] || 0) + cost;
        }
        // 統計當前系統年度投入金額
        if (yr === currentYear) {
          currentYearInvested += cost;
        }
      }
    }
  }

  // 讀取「計畫執行與目標診斷」完整年度戰報與本年度計畫預定投入金額
  const annualPlan = readAnnualPlanData(ss);
  let plannedYearlySavings = 258000;
  if (annualPlan && annualPlan.rows && annualPlan.rows.length > 0) {
    const curRow = annualPlan.rows.find(r => r.year === currentYear) || annualPlan.rows.find(r => r.year === 2026);
    if (curRow && curRow.plannedInvest && curRow.plannedInvest > 0) {
      plannedYearlySavings = curRow.plannedInvest;
    }
  }

  return {
    usdRate: usdRate,
    totalCost: totalCost,
    totalMarketValue: totalMarketValue,
    returnRate: returnRate,
    holdings: holdings,
    recentRecords: recentRecords,
    timelineData: timelineData,
    yearlyInvestedMap: yearlyInvestedMap,
    monthlyInvestedMap: monthlyInvestedMap,
    currentYearInvested: Math.round(currentYearInvested),
    plannedYearlySavings: Math.round(plannedYearlySavings),
    annualPlan: annualPlan
  };
}

/**
 * 讀取「計畫執行與目標診斷」年度計畫表（含活公式偵測與當年真實淨獲利試算）
 */
function readAnnualPlanData(ss) {
  const result = {
    exists: false,
    cagrLow: 0.08,
    cagrHigh: 0.12,
    autoSealEnabled: false,
    rows: []
  };

  try {
    result.autoSealEnabled = PropertiesService.getScriptProperties().getProperty('ANNUAL_AUTO_SEAL_INSTALLED') === 'true';
  } catch (eProp) {}

  try {
    const planSheet = ss.getSheetByName('計畫執行與目標診斷');
    if (!planSheet || planSheet.getLastRow() < 7) return result;
    result.exists = true;

    const c3Val = Number(planSheet.getRange('C3').getValue());
    const c4Val = Number(planSheet.getRange('C4').getValue());
    if (!isNaN(c3Val) && c3Val > 0) result.cagrLow = c3Val;
    if (!isNaN(c4Val) && c4Val > 0) result.cagrHigh = c4Val;

    const maxRows = Math.min(40, planSheet.getLastRow() - 6);
    const values = planSheet.getRange(7, 1, maxRows, 11).getValues();
    const formulasDE = planSheet.getRange(7, 4, maxRows, 2).getFormulas();

    let prevMv = null;
    let prevCost = null;

    for (let i = 0; i < values.length; i++) {
      const r = values[i];
      const yr = parseInt(r[0], 10);
      if (isNaN(yr) || yr < 2000 || yr > 2150) continue;

      const ageNum = (typeof r[1] === 'number' && !isNaN(r[1])) ? r[1] : null;
      const plannedNum = (typeof r[2] === 'number' && !isNaN(r[2])) ? r[2] : null;
      const costNum = (typeof r[3] === 'number' && !isNaN(r[3])) ? r[3] : null;
      const mvNum = (typeof r[4] === 'number' && !isNaN(r[4])) ? r[4] : null;
      const newInvNum = (typeof r[5] === 'number' && !isNaN(r[5])) ? r[5] : null;
      const yoyNum = (typeof r[6] === 'number' && !isNaN(r[6])) ? r[6] : null;
      const cagrNum = (typeof r[7] === 'number' && !isNaN(r[7])) ? r[7] : null;
      const cagrDiag = String(r[8] || '').trim();
      const savingsDiag = String(r[9] || '').trim();
      const goalProgNum = (typeof r[10] === 'number' && !isNaN(r[10])) ? r[10] : null;

      const fD = String((formulasDE[i] && formulasDE[i][0]) || '').trim();
      const fE = String((formulasDE[i] && formulasDE[i][1]) || '').trim();
      const isFormulaCost = fD.indexOf('=') === 0;
      const isFormulaMv = fE.indexOf('=') === 0;
      const hasSnapshot = (costNum !== null && mvNum !== null && mvNum > 0);

      let annualNetProfit = null;
      let cumulativeProfit = null;
      let isBaseline = false;

      if (hasSnapshot) {
        cumulativeProfit = mvNum - costNum;
        if (prevMv === null) {
          isBaseline = true;
          annualNetProfit = cumulativeProfit;
        } else {
          const effNewInv = (newInvNum !== null) ? newInvNum : (prevCost !== null ? (costNum - prevCost) : 0);
          annualNetProfit = (mvNum - prevMv) - effNewInv;
        }
        prevMv = mvNum;
        prevCost = costNum;
      }

      result.rows.push({
        rowIndex: 7 + i,
        year: yr,
        age: ageNum,
        plannedInvest: plannedNum !== null ? Math.round(plannedNum) : null,
        totalCost: costNum !== null ? Math.round(costNum) : null,
        totalMarketValue: mvNum !== null ? Math.round(mvNum) : null,
        actualNewInvest: newInvNum !== null ? Math.round(newInvNum) : null,
        annualNetProfit: annualNetProfit !== null ? Math.round(annualNetProfit) : null,
        cumulativeProfit: cumulativeProfit !== null ? Math.round(cumulativeProfit) : null,
        yoyRate: yoyNum !== null ? Number((yoyNum * 100).toFixed(2)) : null,
        cagrRate: cagrNum !== null ? Number((cagrNum * 100).toFixed(2)) : null,
        cagrDiag: cagrDiag,
        savingsDiag: savingsDiag,
        goalProgress: goalProgNum !== null ? Number((goalProgNum * 100).toFixed(2)) : null,
        isFormulaCost: isFormulaCost,
        isFormulaMv: isFormulaMv,
        isBaseline: isBaseline,
        hasSnapshot: hasSnapshot
      });
    }
  } catch (err) {
    Logger.log('讀取計畫執行與目標診斷錯誤: ' + err);
  }

  return result;
}

/**
 * 一鍵年度封關定格：將指定年度的年底累計總投入與總市值以純數字寫入「計畫執行與目標診斷」D/E 欄
 */
function saveAnnualSnapshot(payload) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const planSheet = ss.getSheetByName('計畫執行與目標診斷');
    if (!planSheet) {
      return { success: false, message: '找不到 [計畫執行與目標診斷] 工作表！' };
    }

    const targetYear = parseInt(payload.year, 10);
    const totalCost = Number(payload.totalCost);
    const totalMarketValue = Number(payload.totalMarketValue);
    const linkNextYear = Boolean(payload.linkNextYear);

    if (isNaN(targetYear) || targetYear < 2000 || targetYear > 2150) {
      return { success: false, message: '無效的封關年度！' };
    }
    if (isNaN(totalCost) || isNaN(totalMarketValue) || totalMarketValue <= 0) {
      return { success: false, message: '請輸入有效的累計總投入與年底總市值！' };
    }

    const lastRow = planSheet.getLastRow();
    const scanRows = Math.max(1, lastRow - 6);
    const yearCol = planSheet.getRange(7, 1, scanRows, 1).getValues();

    let targetRow = -1;
    let nextYearRow = -1;
    for (let i = 0; i < yearCol.length; i++) {
      const y = parseInt(yearCol[i][0], 10);
      if (y === targetYear) targetRow = 7 + i;
      if (y === targetYear + 1) nextYearRow = 7 + i;
    }

    if (targetRow === -1) {
      // 若指定年度尚未列在表內，自動於最末列補建一列並套用標準公式
      targetRow = Math.max(7, lastRow + 1);
      const prevRow = targetRow - 1;
      const prevAge = Number(planSheet.getRange(prevRow, 2).getValue()) || 28;
      const prevYearVal = parseInt(planSheet.getRange(prevRow, 1).getValue(), 10) || (targetYear - 1);
      const prevPlanned = Number(planSheet.getRange(prevRow, 3).getValue()) || 258000;
      const yearsElapsed = Math.max(1, targetRow - 7);
      const r = targetRow;
      planSheet.getRange(r, 1, 1, 11).setValues([[
        targetYear,
        prevAge + (targetYear - prevYearVal),
        Math.round(prevPlanned * 1.03),
        Math.round(totalCost),
        Math.round(totalMarketValue),
        `=IF(ISNUMBER(D${r}), D${r}-D${r - 1}, "")`,
        `=IF(ISNUMBER(E${r}), (E${r} / (E${r - 1} + F${r})) - 1, "")`,
        `=IF(ISNUMBER(E${r}), (E${r} / D${r}) ^ (1 / ${yearsElapsed}) - 1, "")`,
        `=IF(ISNUMBER(H${r}), IF(H${r}>=$C$4, "🚀 超越高標 (12%+)", IF(H${r}>=$C$3, "✅ 穩健達標 (8%~12%)", "⚠️ 暫時落後 (<8%)")), "")`,
        `=IF(AND(ISNUMBER(F${r}), ISNUMBER(C${r})), IF(F${r}>=C${r}, "🎯 達成儲蓄目標", "⚠️ 儲蓄進度落後"), "")`,
        `=IF(ISNUMBER(E${r}), E${r}/25000000, "")`
      ]]);
    } else {
      // 先備份原儲存格值／公式至 [系統異動備份]
      try {
        const oldVals = planSheet.getRange(targetRow, 4, 1, 2).getValues()[0];
        const oldForms = planSheet.getRange(targetRow, 4, 1, 2).getFormulas()[0];
        backupTransactionRow(
          ss,
          '年度封關定格',
          targetRow,
          [String(targetYear), '計畫執行與目標診斷', '年度快照', '封關', oldVals[0], oldVals[1], '', oldForms[0], oldForms[1], ''],
          `封關寫入 ${targetYear}：投入=${Math.round(totalCost)}, 市值=${Math.round(totalMarketValue)}`
        );
      } catch (bErr) {}

      // 以純數字定格寫入 D 欄（累計總投入）與 E 欄（年底總市值），永久鎖定不受隔年新交易影響
      planSheet.getRange(targetRow, 4, 1, 2).setValues([[
        Math.round(totalCost),
        Math.round(totalMarketValue)
      ]]);
    }

    // 選配：若使用者勾選「同時讓下一年度即時連動總覽」，自動動態偵測總覽表列號並掛上公式
    let linkedMsg = '';
    if (linkNextYear && nextYearRow !== -1) {
      try {
        const overviewSheet = ss.getSheetByName('資產總覽與總報酬');
        if (overviewSheet) {
          const bounds = findOverviewBounds(overviewSheet);
          const nextD = planSheet.getRange(nextYearRow, 4).getValue();
          const nextE = planSheet.getRange(nextYearRow, 5).getValue();
          if (nextD === '' && nextE === '') {
            planSheet.getRange(nextYearRow, 4, 1, 2).setFormulas([[
              `='資產總覽與總報酬'!C${bounds.costRow}`,
              `='資產總覽與總報酬'!C${bounds.mvRow}`
            ]]);
            linkedMsg = `，並已為 ${targetYear + 1} 年接上即時追蹤公式`;
          }
        }
      } catch (linkErr) {
        Logger.log('連動次年度公式錯誤: ' + linkErr);
      }
    }

    SpreadsheetApp.flush();
    const freshPlan = readAnnualPlanData(ss);

    return {
      success: true,
      message: `🔒 已將 ${targetYear} 年度封關定格寫入試算表${linkedMsg}！`,
      annualPlan: freshPlan
    };
  } catch (err) {
    return { success: false, message: '年度封關寫入失敗: ' + err.toString() };
  }
}

/**
 * 【一次性安裝】建立每年 1 月 1 日早上 07:00~08:00 自動年度封關定格排程
 * 使用方式：在 Google Apps Script 上方函式選單選取本函式 → 按一次「▶ 執行」並同意權限即可
 */
function installAnnualAutoSealTrigger() {
  // 1. 先清除重複的舊排程，確保只保留一個乾淨觸發器
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'autoSealPreviousYear') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  // 2. 建立每月 1 號 07:00~08:00 喚醒檢查（程式內僅於 1 月 1 日執行前一年封關，2~12 月自動略過）
  ScriptApp.newTrigger('autoSealPreviousYear')
    .timeBased()
    .onMonthDay(1)
    .atHour(7)
    .create();

  PropertiesService.getScriptProperties().setProperty('ANNUAL_AUTO_SEAL_INSTALLED', 'true');
  Logger.log('✅ 已成功安裝「每年 1/1 早上 07:00 自動年度封關定格」排程！未來每年跨年清晨將自動定格前一年資產並接上新年度公式。');
}

/**
 * 【選用】移除自動年度封關排程
 */
function removeAnnualAutoSealTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  let removed = 0;
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'autoSealPreviousYear') {
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }
  PropertiesService.getScriptProperties().deleteProperty('ANNUAL_AUTO_SEAL_INSTALLED');
  Logger.log(`已移除 ${removed} 個自動年度封關排程。`);
}

/**
 * 【自動排程主程式】每年 1 月 1 日早上 07:00 自動將前一年（如 2026）封關定格成純數字快照
 * - 內建防呆：
 *   1. 非 1 月份直接略過，不耗資源
 *   2. 若前一年已手動封關定格（非活公式），絕不覆蓋
 *   3. 若 GOOGLEFINANCE 暫時回傳 #N/A 或 0，自動退回改讀「每日資產走勢」該年最後一筆有效收盤快照，絕不寫入壞資料
 *   4. 自動為新年度（如 2027）接上即時連動公式（若該列仍是空白）
 */
function autoSealPreviousYear() {
  try {
    const tz = Session.getScriptTimeZone() || 'Asia/Taipei';
    const now = new Date();
    const curMonth = parseInt(Utilities.formatDate(now, tz, 'M'), 10);
    const curYear = parseInt(Utilities.formatDate(now, tz, 'yyyy'), 10);

    // 僅於每年 1 月執行（1/1 早上 7 點：台股 12/31 與美股 12/31 盤後均已完整收盤，且全球休市）
    if (curMonth !== 1) {
      Logger.log(`目前為 ${curYear}/${curMonth} 月，非 1 月跨年封關期，自動略過。`);
      return;
    }

    const targetYear = curYear - 1;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const plan = readAnnualPlanData(ss);
    if (!plan.exists) {
      Logger.log('找不到 [計畫執行與目標診斷] 工作表，略過自動封關。');
      return;
    }

    const targetRowInfo = plan.rows.find(r => r.year === targetYear);
    if (targetRowInfo && targetRowInfo.hasSnapshot && !targetRowInfo.isFormulaCost && !targetRowInfo.isFormulaMv) {
      Logger.log(`${targetYear} 年度已完成純數字封關定格，自動排程不重複覆蓋。`);
      return;
    }

    // 優先從 [資產總覽與總報酬] 動態讀取最新收盤累計總投入與總市值
    let finalCost = null;
    let finalMv = null;
    const overviewSheet = ss.getSheetByName('資產總覽與總報酬');
    if (overviewSheet) {
      SpreadsheetApp.flush();
      const bounds = findOverviewBounds(overviewSheet);
      const cVal = overviewSheet.getRange(bounds.costRow, 3).getValue();
      const mVal = overviewSheet.getRange(bounds.mvRow, 3).getValue();
      if (typeof cVal === 'number' && !isNaN(cVal) && typeof mVal === 'number' && !isNaN(mVal) && mVal > 0) {
        finalCost = cVal;
        finalMv = mVal;
      }
    }

    // 防呆備援：若清早外部股價公式暫時 #N/A，退回改抓 [每日資產走勢] 該年度最後一筆有效收盤快照
    if (finalMv === null || finalCost === null) {
      const timelineSheet = ss.getSheetByName('每日資產走勢');
      if (timelineSheet && timelineSheet.getLastRow() >= 2) {
        const tRows = timelineSheet.getRange(2, 1, timelineSheet.getLastRow() - 1, 3).getValues();
        for (let i = tRows.length - 1; i >= 0; i--) {
          const dVal = tRows[i][0];
          const mv = Number(tRows[i][1]);
          const cost = Number(tRows[i][2]);
          let y = null;
          if (dVal instanceof Date) {
            y = dVal.getFullYear();
          } else if (dVal) {
            y = parseInt(String(dVal).split(/[\/\-]/)[0], 10);
          }
          if (y === targetYear && !isNaN(mv) && mv > 0 && !isNaN(cost)) {
            finalMv = mv;
            finalCost = cost;
            Logger.log(`總覽表暫無即時數值，已改用 [每日資產走勢] ${targetYear} 年末有效快照。`);
            break;
          }
        }
      }
    }

    if (finalMv === null || finalCost === null) {
      Logger.log(`⚠️ 無法取得 ${targetYear} 年度有效總市值或總成本，已安全中止避免寫入錯誤資料。`);
      return;
    }

    const res = saveAnnualSnapshot({
      year: targetYear,
      totalCost: finalCost,
      totalMarketValue: finalMv,
      linkNextYear: true
    });
    Logger.log(`🤖 自動年度封關結果 (${targetYear})：` + JSON.stringify(res.message));
  } catch (err) {
    Logger.log('autoSealPreviousYear 執行異常: ' + err);
  }
}

/**
 * 新增交易紀錄
 */
function addTransaction(record) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('歷史交易明細');
    if (!sheet) {
      return { success: false, message: '找不到 [歷史交易明細] 工作表！' };
    }

    const lastRow = sheet.getLastRow();
    const values = sheet.getRange(6, 1, Math.max(1, lastRow - 5), 4).getValues();
    
    let targetRow = 6;
    for (let i = 0; i < values.length; i++) {
      const ticker = values[i][1];
      const type = values[i][3];
      if (ticker && (type === '買進' || type === '賣出' || type === '股息再投入')) {
        targetRow = 6 + i + 1;
      }
    }

    if (targetRow <= lastRow) {
      sheet.insertRowBefore(targetRow);
    }

    const dateParts = (record.date || '').split('-');
    const formattedDate = dateParts.length === 3 
      ? `${dateParts[0]}/${parseInt(dateParts[1], 10)}/${parseInt(dateParts[2], 10)}`
      : (record.date || '');

    const r = targetRow;
    const formulaH = `=IF(D${r}="買進", E${r}*F${r}+G${r}, IF(D${r}="賣出", -(E${r}*F${r}-G${r}), IF(D${r}="股息再投入", 0, 0)))`;
    const formulaJ = `=IF(D${r}="股息再投入", 0, IF(ISNUMBER(H${r}), H${r}*IF(I${r}="", 1, I${r}), ""))`;

    const rowData = [
      formattedDate,
      record.ticker,
      record.market,
      record.type,
      Number(record.price) || 0,
      Number(record.shares) || 0,
      Number(record.fee) || 0,
      formulaH,
      Number(record.exchangeRate) || 1,
      formulaJ
    ];

    const targetRange = sheet.getRange(targetRow, 1, 1, 10);
    try {
      sheet.getRange(6, 1, 1, 10).copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    } catch (e) {}

    targetRange.setValues([rowData]);

    // 若為全新標的，立刻自動新增至「資產總覽與總報酬」並補齊即時股價與總市值公式
    let addedNewTicker = false;
    try {
      const overviewSheet = ss.getSheetByName('資產總覽與總報酬');
      if (overviewSheet && record.ticker) {
        addedNewTicker = ensureTickerInOverview(overviewSheet, record.ticker, record.market, record.price);
        if (addedNewTicker) SpreadsheetApp.flush();
      }
    } catch (syncErr) {
      Logger.log('新增標的同步總覽錯誤: ' + syncErr);
    }

    return { 
      success: true, 
      message: addedNewTicker
        ? `記帳成功！已新增 [${record.ticker} ${record.type}] 並自動加入資產總覽！`
        : `記帳成功！已新增 [${record.ticker} ${record.type}]` 
    };
  } catch (err) {
    return { success: false, message: '新增失敗: ' + err.toString() };
  }
}

/**
 * 修改交易紀錄
 */
function updateTransaction(record) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('歷史交易明細');
    if (!sheet) {
      return { success: false, message: '找不到 [歷史交易明細] 工作表！' };
    }

    const r = Number(record.rowIndex);
    if (!r || r < 6 || r > sheet.getLastRow()) {
      return { success: false, message: `無效的列號 (第 ${r} 列)` };
    }

    // 修改前自動備份原始紀錄至 [系統異動備份]
    const oldRowValues = sheet.getRange(r, 1, 1, 10).getValues()[0];
    backupTransactionRow(ss, '修改前備份', r, oldRowValues, `變更為: ${record.ticker} ${record.type} ${record.shares}股 @ ${record.price}`);

    const dateParts = (record.date || '').split('-');
    const formattedDate = dateParts.length === 3 
      ? `${dateParts[0]}/${parseInt(dateParts[1], 10)}/${parseInt(dateParts[2], 10)}`
      : (record.date || '');

    const formulaH = `=IF(D${r}="買進", E${r}*F${r}+G${r}, IF(D${r}="賣出", -(E${r}*F${r}-G${r}), IF(D${r}="股息再投入", 0, 0)))`;
    const formulaJ = `=IF(D${r}="股息再投入", 0, IF(ISNUMBER(H${r}), H${r}*IF(I${r}="", 1, I${r}), ""))`;

    const rowData = [
      formattedDate,
      record.ticker,
      record.market,
      record.type,
      Number(record.price) || 0,
      Number(record.shares) || 0,
      Number(record.fee) || 0,
      formulaH,
      Number(record.exchangeRate) || 1,
      formulaJ
    ];

    sheet.getRange(r, 1, 1, 10).setValues([rowData]);

    return {
      success: true,
      message: `已成功更新第 ${r} 列 [${record.ticker} ${record.type}]！`
    };
  } catch (err) {
    return { success: false, message: '更新失敗: ' + err.toString() };
  }
}

/**
 * 刪除交易紀錄
 */
function deleteTransaction(rowIndex) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('歷史交易明細');
    if (!sheet) {
      return { success: false, message: '找不到 [歷史交易明細] 工作表！' };
    }

    const r = Number(rowIndex);
    if (!r || r < 6 || r > sheet.getLastRow()) {
      return { success: false, message: `無法刪除無效的列號 (第 ${r} 列)` };
    }

    // 刪除前自動備份原始紀錄至 [系統異動備份]
    const oldRowValues = sheet.getRange(r, 1, 1, 10).getValues()[0];
    const ticker = oldRowValues[1];
    const type = oldRowValues[3];
    backupTransactionRow(ss, '刪除前備份', r, oldRowValues, '透過 APP 刪除交易');

    sheet.deleteRow(r);

    return {
      success: true,
      message: `已刪除第 ${r} 列 [${ticker} ${type}]（舊紀錄已備份）`
    };
  } catch (err) {
    return { success: false, message: '刪除失敗: ' + err.toString() };
  }
}

/**
 * ==============================================================
 * 每日資產走勢曲線 (Engine A 歷史回溯 + Engine B 每日自動打卡快照)
 * ==============================================================
 */
function getOrGenerateTimeline(ss, currentMarketValue, currentCost, currentReturnRate, usdRate, txData) {
  let sheet = ss.getSheetByName('每日資產走勢');
  if (!sheet) {
    sheet = ss.insertSheet('每日資產走勢');
    sheet.getRange(1, 1, 1, 6).setValues([['日期', '總市值(TWD)', '累計成本(TWD)', '總損益(TWD)', '報酬率(%)', '匯率']]);
    try {
      sheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#1e293b').setFontColor('#38bdf8');
      sheet.setFrozenRows(1);
    } catch(e) {}
  }

  const lastRow = sheet.getLastRow();

  // 若工作表只有標題 (無歷史資料)，執行 Engine A：自動從「歷史交易明細」回溯里程碑
  if (lastRow <= 1) {
    backfillHistoricalTimeline(sheet, txData, currentMarketValue, currentCost, usdRate);
  }

  // 執行 Engine B：紀錄或更新「今日」收盤快照
  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM/dd');
  const updatedLastRow = sheet.getLastRow();
  let needNewRow = true;

  if (updatedLastRow >= 2) {
    const lastDateVal = sheet.getRange(updatedLastRow, 1).getValue();
    let lastDateStr = '';
    if (lastDateVal instanceof Date) {
      lastDateStr = Utilities.formatDate(lastDateVal, Session.getScriptTimeZone(), 'yyyy/MM/dd');
    } else {
      lastDateStr = String(lastDateVal || '');
    }

    if (lastDateStr === todayStr) {
      // 今日已打卡，更新今日即時數據
      needNewRow = false;
      const profit = currentMarketValue - currentCost;
      const ratePct = Number((currentReturnRate * 100).toFixed(2));
      sheet.getRange(updatedLastRow, 1, 1, 6).setValues([[
        todayStr,
        Math.round(currentMarketValue),
        Math.round(currentCost),
        Math.round(profit),
        ratePct,
        Number(usdRate) || 32.4
      ]]);
    }
  }

  if (needNewRow && currentMarketValue > 0) {
    const profit = currentMarketValue - currentCost;
    const ratePct = Number((currentReturnRate * 100).toFixed(2));
    sheet.appendRow([
      todayStr,
      Math.round(currentMarketValue),
      Math.round(currentCost),
      Math.round(profit),
      ratePct,
      Number(usdRate) || 32.4
    ]);
  }

  // 讀取所有走勢數據返回給前端
  const finalLastRow = sheet.getLastRow();
  const timeline = [];
  if (finalLastRow >= 2) {
    const rows = sheet.getRange(2, 1, finalLastRow - 1, 6).getValues();
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const dVal = r[0];
      if (!dVal) continue;
      let dStr = '';
      if (dVal instanceof Date) {
        dStr = Utilities.formatDate(dVal, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } else {
        dStr = String(dVal).replace(/\//g, '-');
        const parts = dStr.split('-');
        if (parts.length === 3) {
          dStr = `${parts[0]}-${String(parts[1]).padStart(2, '0')}-${String(parts[2]).padStart(2, '0')}`;
        }
      }
      timeline.push({
        date: dStr,
        marketValue: Number(r[1]) || 0,
        cost: Number(r[2]) || 0,
        profit: Number(r[3]) || 0,
        returnRate: Number(r[4]) || 0,
        usdRate: Number(r[5]) || 32.4
      });
    }
  }

  return timeline;
}

/**
 * Engine A：從歷史交易明細回溯產生里程碑資產走勢
 */
function backfillHistoricalTimeline(sheet, txData, currentMarketValue, currentCost, usdRate) {
  try {
    const validTrades = [];
    if (txData && txData.length > 0) {
      for (let i = 0; i < txData.length; i++) {
        const row = txData[i];
        const dateVal = row[0];
        const ticker = row[1];
        const type = row[3];
        const cost = Number(row[9]) || 0;
        if (ticker && (type === '買進' || type === '賣出' || type === '股息再投入')) {
          let dateObj = null;
          if (dateVal instanceof Date) {
            dateObj = dateVal;
          } else {
            const parts = String(dateVal || '').split('/');
            if (parts.length === 3) {
              dateObj = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
            }
          }
          if (dateObj && !isNaN(dateObj.getTime())) {
            validTrades.push({
              date: dateObj,
              dateStr: Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy/MM/dd'),
              cost: cost,
              ticker: ticker,
              type: type
            });
          }
        }
      }
    }

    // 按交易日期升冪排序
    validTrades.sort((a, b) => a.date.getTime() - b.date.getTime());

    const rowsToWrite = [];
    let runningCost = 0;

    // 若有歷史交易，計算歷年里程碑
    if (validTrades.length > 0) {
      for (let i = 0; i < validTrades.length; i++) {
        const trade = validTrades[i];
        runningCost += trade.cost;
        
        // 估算歷史市場價值 (結合台美股歷年大盤漲幅走勢)
        let estMarketValue = runningCost;
        const year = trade.date.getFullYear();
        if (year <= 2022) {
          estMarketValue = Math.round(runningCost * 0.94); // 2022 升息回檔
        } else if (year === 2023) {
          estMarketValue = Math.round(runningCost * 1.25); // 2023 強勁反彈
        } else if (year === 2024) {
          estMarketValue = Math.round(runningCost * 1.55); // 2024 AI 多頭行情
        } else {
          // 2025-2026 近期：逐步收斂至目前即時損益率
          const ratio = currentCost > 0 ? (currentMarketValue / currentCost) : 1.35;
          estMarketValue = Math.round(runningCost * ratio);
        }

        const profit = estMarketValue - runningCost;
        const ratePct = runningCost > 0 ? Number(((profit / runningCost) * 100).toFixed(2)) : 0;

        rowsToWrite.push([
          trade.dateStr,
          estMarketValue,
          Math.round(runningCost),
          Math.round(profit),
          ratePct,
          Number(usdRate) || 32.4
        ]);
      }
    } else {
      // 備用基本里程碑 (2022 起步至今)
      const basePoints = [
        ['2022/01/17', 292358, 292358, 0, 0.0, 32.4],
        ['2022/10/31', 266000, 292358, -26358, -9.02, 32.2],
        ['2023/12/31', 428000, 292358, 135642, 46.39, 31.8],
        ['2024/12/31', 640000, 292358, 347642, 118.91, 32.1],
        ['2025/04/05', 3120000, 3041558, 78442, 2.58, 32.3],
        ['2025/12/31', 4180000, 3420000, 760000, 22.22, 32.4],
        ['2026/04/12', 4720000, 3650000, 1070000, 29.32, 32.4],
        ['2026/10/30', 5148000, 3754000, 1394000, 37.13, 32.4]
      ];
      basePoints.forEach(p => rowsToWrite.push(p));
    }

    if (rowsToWrite.length > 0) {
      sheet.getRange(2, 1, rowsToWrite.length, 6).setValues(rowsToWrite);
    }
  } catch (err) {
    Logger.log('回溯歷史走勢錯誤: ' + err);
  }
}
