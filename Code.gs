const CONFIG = {
  GRAPHQL_URL: "https://msgoods.hangpopok.com/graphql",
  SHEET_NAME: "Stock_Logs",
  CATALOG_SHEET_NAME: "Product_Catalog",
  PAGE_SIZE: 300,
  /* HangPopok enforces a max pageSize of 350 */ MAX_OFFSET: 25000,
  CACHE_SECONDS: 180,
  CACHE_CHUNK_SIZE: 25000,
  /* Safer for UTF-8 / Khmer text under Apps Script's ~100KB limit */ CACHE_PREFIX:
    "stock_v4_outlet_",
  PRODUCT_KBNS: ["CARGO", "COMPOSITE", "SERVICE"],
  MINI_APP_URL: "https://t.me/stockms456000checkbot/scanner",
  /* Change "scanner" if you used a different /newapp short name */ SEND_IMMEDIATE_VARIANCE_ALERT: false,
  /* Set true to also send per-item alerts before End Session */ SHOW_ADJUSTMENT_LIST_TO_STAFF: true,
  /* Set false if only managers in Telegram should see POS expected qty */ SEND_STOCKTAKE_XLSX: false,
  /* Set true later to also attach importStocktake_*.xlsx in Telegram */ SEND_STOCKTAKE_XLSX: false,
  /* Set false to send stock alerts only to MANAGER_CHAT_ID */ ALSO_ALERT_STAFF_GROUPS: true,
};

// =====================================================
// Web App Endpoints (Mini App + Telegram /scan Webhook)
// =====================================================
function doGet() {
  return jsonResponse({
    ok: true,
    message: "HangPopok Stock Check Backend is running!",
  });
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, error: "Missing request body" });
    }

    const data = JSON.parse(e.postData.contents);

    // Telegram Bot webhook updates (replies to /scan in groups or DMs)
    if (data.update_id !== undefined) {
      const msg = data.message;
      if (msg && typeof msg.text === "string") {
        const text = msg.text.trim();
        if (/^\/scan(@[A-Za-z0-9_]+)?(\s|$)/i.test(text)) {
          sendScanButton(msg.chat.id);
        }
      }
      return ContentService.createTextOutput("OK");
    }

    // Mini App API requests
    if (data.action === "lookup") return jsonResponse(handleLookup(data));
    if (data.action === "submit") return jsonResponse(handleSubmit(data));
    if (data.action === "end_session")
      return jsonResponse(handleEndSession(data));
    return jsonResponse({ ok: false, error: "Unknown action" });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function parseOutletId(val) {
  return val === null || val === undefined || val === "" ? null : Number(val);
}

function getBotToken_() {
  const token = (
    PropertiesService.getScriptProperties().getProperty("TELEGRAM_BOT_TOKEN") ||
    ""
  ).trim();
  if (!token)
    throw new Error("Missing TELEGRAM_BOT_TOKEN in Script Properties.");
  return token;
}

function handleLookup(data) {
  const scanned = String(data.barcode || "").trim();
  const lookupKey = scanned.toUpperCase();
  const outletId = parseOutletId(data.outletId);
  if (!scanned) return { ok: false, error: "Empty barcode" };
  const stockMap = getBranchStockMap(outletId);
  const item = stockMap[lookupKey];
  if (!item) {
    const totalCodes = Object.keys(stockMap).length;
    return {
      ok: false,
      error: `Barcode/code "${scanned}" not found in HangPopok (loaded ${totalCodes} codes).`,
    };
  }
  return { ok: true, barcode: scanned, productName: item.name };
}
function handleSubmit(data) {
  const scanned = String(data.barcode || "").trim();
  const lookupKey = scanned.toUpperCase();
  const outletId = parseOutletId(data.outletId);
  const branchName = String(data.branchName || "").trim();
  const employeeName = String(data.employeeName || "").trim();
  const telegramUserId = String(data.telegramUserId || "GroupUser").trim();
  const countedQty = Number(data.countedQty);
  const attemptNumber = Number(data.attemptNumber || 1);
  const forceConfirm = Boolean(data.forceConfirm);
  const stockMap = getBranchStockMap(outletId);
  const item = stockMap[lookupKey];
  if (!item)
    return { ok: false, error: "Product not found during verification." };
  const expectedQty = Number(item.qty);
  const variance = Math.round((countedQty - expectedQty) * 10000) / 10000;
  const now = new Date();
  if (variance === 0) {
    logToSheet([
      now,
      branchName,
      employeeName,
      telegramUserId,
      scanned,
      item.name,
      expectedQty,
      countedQty,
      0,
      attemptNumber,
      "Matched",
      "No (Matched)",
    ]);
    return {
      ok: true,
      status: "matched",
      serverTimeMs: now.getTime(),
      barcode: scanned,
      productName: item.name,
    };
  }
  if (!forceConfirm) {
    logToSheet([
      now,
      branchName,
      employeeName,
      telegramUserId,
      scanned,
      item.name,
      expectedQty,
      countedQty,
      variance,
      attemptNumber,
      "Recount Prompted",
      "No",
    ]);
    return { ok: true, status: "mismatch", serverTimeMs: now.getTime() };
  }
  logToSheet([
    now,
    branchName,
    employeeName,
    telegramUserId,
    scanned,
    item.name,
    expectedQty,
    countedQty,
    variance,
    attemptNumber,
    "Confirmed Variance",
    "Pending Manager",
  ]);
  if (CONFIG.SEND_IMMEDIATE_VARIANCE_ALERT) {
    sendManagerAlert({
      branchName,
      employeeName,
      barcode: scanned,
      productName: item.name,
      expectedQty,
      countedQty,
      variance,
    });
  }
  return {
    ok: true,
    status: "confirmed_variance",
    serverTimeMs: now.getTime(),
    barcode: scanned,
    productName: item.name,
  };
}
function handleEndSession(data) {
  const branchName = String(data.branchName || "").trim();
  const employeeName = String(data.employeeName || "").trim();
  const telegramUserId = String(data.telegramUserId || "GroupUser").trim();
  const startMs = Number(data.sessionStartMs || 0);
  if (!startMs) {
    return { ok: false, error: "No active session found to summarize." };
  }
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(
    CONFIG.SHEET_NAME,
  );
  if (!sheet)
    return { ok: false, error: `Sheet tab "${CONFIG.SHEET_NAME}" not found.` };
  const rows = sheet.getDataRange().getValues();
  const latestByCode = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const rowTime =
      r[0] instanceof Date ? r[0].getTime() : new Date(r[0]).getTime();
    if (isNaN(rowTime) || rowTime < startMs - 5000) continue;
    if (String(r[1] || "").trim() !== branchName) continue;
    if (
      String(r[2] || "")
        .trim()
        .toUpperCase() !== employeeName.toUpperCase()
    )
      continue;
    if (String(r[3] || "").trim() !== telegramUserId) continue;
    const status = String(r[10] || "").trim();
    if (status !== "Matched" && status !== "Confirmed Variance") continue;
    const code = String(r[4] || "").trim();
    const key = code.toUpperCase();
    if (!key) continue;
    latestByCode[key] = {
      barcode: code,
      productName: String(r[5] || code),
      expectedQty: Number(r[6] || 0),
      countedQty: Number(r[7] || 0),
      variance: Math.round(Number(r[8] || 0) * 10000) / 10000,
      status: status,
      updatedStatus: String(r[11] || "").trim(),
    };
  }
  const allItems = Object.keys(latestByCode).map((k) => latestByCode[k]);
  const totalChecked = allItems.length;
  const matchedCount = allItems.filter((it) => it.status === "Matched").length;
  const adjustments = allItems.filter(
    (it) =>
      it.status === "Confirmed Variance" &&
      it.updatedStatus.toLowerCase() !== "done",
  );
  const managerNotified = sendSessionSummaryAlert({
    branchName,
    employeeName,
    totalChecked,
    matchedCount,
    adjustments,
  });
  return {
    ok: true,
    branchName,
    employeeName,
    totalChecked,
    matchedCount,
    adjustmentCount: adjustments.length,
    adjustments: CONFIG.SHOW_ADJUSTMENT_LIST_TO_STAFF ? adjustments : [],
    showListToStaff: CONFIG.SHOW_ADJUSTMENT_LIST_TO_STAFF,
    managerNotified,
  };
}

function callHangPopok(query, variables) {
  const token = (
    PropertiesService.getScriptProperties().getProperty("HANGPOPOK_TOKEN") || ""
  ).trim();
  if (!token) throw new Error("Missing HANGPOPOK_TOKEN in Script Properties.");
  const res = UrlFetchApp.fetch(CONFIG.GRAPHQL_URL, {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: token },
    /* Raw token — no "Bearer " prefix */ payload: JSON.stringify({
      query: query,
      variables: variables,
    }),
    muteHttpExceptions: true,
  });
  const status = res.getResponseCode();
  const text = res.getContentText();
  let json;
  try {
    json = JSON.parse(text);
  } catch (e) {
    throw new Error(`HangPopok HTTP ${status}: ${text.slice(0, 200)}`);
  }
  if (status < 200 || status >= 300 || (json.code && json.code >= 400)) {
    throw new Error(
      `HangPopok HTTP ${status}: ${json.message || text.slice(0, 200)}`,
    );
  }
  if (json.errors && json.errors.length) {
    throw new Error(json.errors[0].message);
  }
  return json.data;
}
function loadProductCatalog_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.CATALOG_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return null;
  const rows = sheet.getDataRange().getValues();
  const productById = {};
  for (let i = 1; i < rows.length; i++) {
    const id = String(rows[i][0] || "").trim();
    if (!id) continue;
    productById[id] = {
      code: String(rows[i][1] || "").trim(),
      barcode: String(rows[i][2] || "").trim(),
      name: String(rows[i][3] || rows[i][1] || "Unnamed Product").trim(),
      qty: 0,
    };
  }
  return Object.keys(productById).length > 0 ? productById : null;
}
function syncProductCatalog() {
  /* 1. Load existing catalog so every run merges cumulatively and never loses items */ const catalogById =
    loadProductCatalog_() || {};
  const beforeCount = Object.keys(catalogById).length;
  /* Coprime page sizes (<= 350) shift HangPopok's page boundaries to recover skipped items */ const passSizes =
    [340, 293, 241, 197];
  const prodQuery = `     query($kbn: ProductKbnEnum!, $pageSize: Int!, $offset: Int!) {       products(kbn: $kbn, pageSize: $pageSize, offset: $offset) {         id         code         barcode         name       }     }   `;
  CONFIG.PRODUCT_KBNS.forEach((kbn) => {
    let expectedTotal = 0;
    for (let pIdx = 0; pIdx < passSizes.length; pIdx++) {
      const pageSize = passSizes[pIdx];
      let offset = 0;
      let rawCount = 0;
      let newThisPass = 0;
      const seenThisPass = {};
      while (offset < CONFIG.MAX_OFFSET) {
        const data = callHangPopok(prodQuery, {
          kbn: kbn,
          pageSize: pageSize,
          offset: offset,
        });
        const products = (data && data.products) || [];
        if (products.length === 0) break;
        rawCount += products.length;
        let addedInPage = 0;
        products.forEach((p) => {
          const idKey = String(p.id);
          if (!seenThisPass[idKey]) {
            seenThisPass[idKey] = true;
            addedInPage++;
          }
          if (!catalogById[idKey]) newThisPass++;
          catalogById[idKey] = {
            code: String(p.code || "").trim(),
            barcode: String(p.barcode || "").trim(),
            name: String(p.name || p.code || "Unnamed Product").trim(),
            qty: 0,
          };
        });
        if (addedInPage === 0) break;
        offset += pageSize;
      }
      if (rawCount > expectedTotal) expectedTotal = rawCount;
      Logger.log(
        "sync kbn=" +
          kbn +
          " | pass " +
          (pIdx + 1) +
          " (pageSize=" +
          pageSize +
          ")" +
          " | raw=" +
          rawCount +
          " | new=" +
          newThisPass +
          " | totalUnique=" +
          Object.keys(catalogById).length,
      );
      if (rawCount === 0) break;
      if (pIdx > 0 && newThisPass === 0) break;
      if (expectedTotal > 0 && Object.keys(catalogById).length >= expectedTotal)
        break;
    }
  });
  /* 1b. Lightweight 7-day catch-up sweep on stockchecks and recent vouchers */ try {
    const nowMs = Date.now();
    const startMs = nowMs - 7 * 86400000;
    let sweepNew = 0;
    const mergeSweepInfo = function (info) {
      if (!info || info.id === undefined || info.id === null) return;
      const idKey = String(info.id);
      const code = String(info.code || "").trim();
      const barcode = String(info.barcode || "").trim();
      const name = String(info.name || code || "Unnamed Product").trim();
      if (!code && !barcode) return;
      if (!catalogById[idKey]) sweepNew++;
      catalogById[idKey] = { code: code, barcode: barcode, name: name, qty: 0 };
    };
    const scSweepQuery = `       query($s: Float!, $e: Float!) {         stockchecks(start: $s, end: $e) {           details {             productInfo {               id               code               barcode               name             }           }         }       }     `;
    try {
      const scRes = callHangPopok(scSweepQuery, { s: startMs, e: nowMs });
      ((scRes && scRes.stockchecks) || []).forEach((sc) => {
        (sc.details || []).forEach((det) =>
          mergeSweepInfo(det && det.productInfo),
        );
      });
    } catch (scErr) {
      Logger.log("7-day stockchecks sweep skipped: " + scErr.message);
    }
    const vSweepQuery = `       query($kbn: VoucherKbnEnum!, $s: Float!, $e: Float!) {         vouchers(kbn: $kbn, start: $s, end: $e) {           details {             productInfo {               id               code               barcode               name             }           }         }       }     `;
    ["STOCK_ORDER", "INVOICE", "STOCK_SHIFT_IN"].forEach((kbn) => {
      try {
        const vRes = callHangPopok(vSweepQuery, {
          kbn: kbn,
          s: startMs,
          e: nowMs,
        });
        ((vRes && vRes.vouchers) || []).forEach((v) => {
          (v.details || []).forEach((det) =>
            mergeSweepInfo(det && det.productInfo),
          );
        });
      } catch (vErr) {
        Logger.log("7-day vouchers " + kbn + " sweep skipped: " + vErr.message);
      }
    });
    Logger.log("7-day catch-up sweep complete. New IDs merged: " + sweepNew);
  } catch (sweepErr) {
    Logger.log("7-day catch-up sweep error (ignored): " + sweepErr.message);
  }
  /* 2. Write merged catalog back to Product_Catalog (format ID/CODE/BARCODE as plain text) */ const sortedIds =
    Object.keys(catalogById).sort((a, b) => Number(a) - Number(b));
  const outRows = [["id", "code", "barcode", "name"]];
  sortedIds.forEach((id) => {
    const p = catalogById[id];
    outRows.push([id, p.code, p.barcode, p.name]);
  });
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(CONFIG.CATALOG_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(CONFIG.CATALOG_SHEET_NAME);
    }
    sheet.clearContents();
    if (outRows.length > 1) {
      sheet.getRange(2, 1, outRows.length - 1, 3).setNumberFormat("@");
    }
    sheet.getRange(1, 1, outRows.length, 4).setValues(outRows);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  /* Clear default stock cache so next lookup uses the refreshed catalog */ try {
    CacheService.getScriptCache().remove(CONFIG.CACHE_PREFIX + "default_count");
  } catch (e) {}
  Logger.log(
    "Product_Catalog saved: " +
      sortedIds.length +
      " unique products (was " +
      beforeCount +
      ").",
  );
  /* Quick check of the 6 reported fan codes */ const byCode = {};
  sortedIds.forEach((id) => {
    const p = catalogById[id];
    if (p.code) byCode[p.code.toUpperCase()] = p.name + " (id=" + id + ")";
    if (p.barcode)
      byCode[p.barcode.toUpperCase()] = p.name + " (id=" + id + ")";
  });
  [
    "P0000081",
    "P0000082",
    "P0000083",
    "P0000084",
    "P0003700",
    "P0000060",
  ].forEach((c) => {
    Logger.log("Check " + c + " => " + (byCode[c] || "NOT FOUND"));
  });
  return catalogById;
}
/* Deletes existing syncProductCatalog triggers before creating a new one - verify you do not need any other schedule for it. */ function setupDailySyncTrigger() {
  const handler = "syncProductCatalog";
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach((t) => {
    if (
      t.getHandlerFunction() === handler &&
      t.getEventType() === ScriptApp.EventType.CLOCK
    ) {
      ScriptApp.deleteTrigger(t);
      removed++;
    }
  });
  ScriptApp.newTrigger(handler).timeBased().atHour(2).everyDays(1).create();
  Logger.log(
    "Daily trigger created for " +
      handler +
      " (runs between 2:00 AM and 3:00 AM). Removed old triggers: " +
      removed,
  );
}
function getBranchStockMap(outletId) {
  const cacheKey =
    CONFIG.CACHE_PREFIX + (outletId === null ? "default" : outletId);
  const cached = getChunkedCache(cacheKey);
  if (cached) return cached;
  /* Read stable product catalog from Product_Catalog tab (auto-sync once if empty) */ let productById =
    loadProductCatalog_();
  if (!productById) {
    productById = syncProductCatalog();
  }
  /* Fetch LIVE stock quantities for this outlet from HangPopok */ let stockOffset = 0;
  const seenStockIds = {};
  while (stockOffset < CONFIG.MAX_OFFSET) {
    const stockQuery = `       query($outlet: Int, $pageSize: Int!, $offset: Int!) {         product_stock(outlet: $outlet, pageSize: $pageSize, offset: $offset) {           product           stock_qty         }       }     `;
    const data = callHangPopok(stockQuery, {
      outlet: outletId,
      pageSize: CONFIG.PAGE_SIZE,
      offset: stockOffset,
    });
    const stockRows = (data && data.product_stock) || [];
    if (stockRows.length === 0) break;
    let added = 0;
    stockRows.forEach((r) => {
      const idKey = String(r.product);
      if (!seenStockIds[idKey]) {
        seenStockIds[idKey] = true;
        added++;
      }
      if (productById[idKey]) {
        productById[idKey].qty = Number(r.stock_qty || 0);
      }
    });
    if (added === 0) break;
    stockOffset += stockRows.length;
  }
  const map = {};
  Object.keys(productById).forEach((id) => {
    const p = productById[id];
    const entry = { name: p.name, qty: p.qty };
    const bKey = p.barcode.toUpperCase();
    const cKey = p.code.toUpperCase();
    if (bKey) map[bKey] = entry;
    if (cKey && !map[cKey]) map[cKey] = entry;
  });
  if (Object.keys(map).length > 0) {
    putChunkedCache(cacheKey, map, CONFIG.CACHE_SECONDS);
  }
  return map;
}
function putChunkedCache(baseKey, obj, seconds) {
  try {
    const cache = CacheService.getScriptCache();
    const str = JSON.stringify(obj);
    const chunks = {};
    let count = 0;
    for (let i = 0; i < str.length; i += CONFIG.CACHE_CHUNK_SIZE) {
      chunks[baseKey + "_" + count] = str.substring(
        i,
        i + CONFIG.CACHE_CHUNK_SIZE,
      );
      count++;
    }
    chunks[baseKey + "_count"] = String(count);
    cache.putAll(chunks, seconds);
  } catch (e) {
    Logger.log("Cache write skipped: " + e.message);
  }
}
function getChunkedCache(baseKey) {
  const cache = CacheService.getScriptCache();
  const countStr = cache.get(baseKey + "_count");
  if (!countStr) return null;
  const count = Number(countStr);
  const keys = [];
  for (let i = 0; i < count; i++) keys.push(baseKey + "_" + i);
  const values = cache.getAll(keys);
  let fullStr = "";
  for (let i = 0; i < count; i++) {
    if (!values[baseKey + "_" + i]) return null;
    fullStr += values[baseKey + "_" + i];
  }
  return JSON.parse(fullStr);
}

function logToSheet(rowValues) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(
      CONFIG.SHEET_NAME,
    );
    sheet.appendRow(rowValues);
  } finally {
    lock.releaseLock();
  }
}

function escapeHtml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}
function getAlertChatIds_() {
  const props = PropertiesService.getScriptProperties();
  const seen = {};
  const chatIds = [];
  const addIds = function (raw) {
    String(raw || "")
      .split(",")
      .map((id) => id.trim())
      .filter(Boolean)
      .forEach((id) => {
        if (!seen[id]) {
          seen[id] = true;
          chatIds.push(id);
        }
      });
  };
  addIds(props.getProperty("MANAGER_CHAT_ID"));
  if (CONFIG.ALSO_ALERT_STAFF_GROUPS) {
    addIds(props.getProperty("STAFF_GROUP_CHAT_IDS"));
  }
  return chatIds;
}
function logTelegramSendResult_(label, chatId, res, propName) {
  const status = res.getResponseCode();
  const body = res.getContentText();
  Logger.log(
    label + " | chat_id: " + chatId + " | HTTP " + status + " | " + body,
  );
  let json = null;
  try {
    json = JSON.parse(body);
  } catch (e) {}
  const errCode = (json && json.error_code) || status;
  const errDesc = json && json.description ? String(json.description) : "";
  if (errCode === 403 || /kicked|forbidden/i.test(errDesc)) {
    Logger.log(
      "HINT: Bot is not in group " +
        chatId +
        " (re-add @stockms456000checkbot or update " +
        propName +
        " in Script Properties).",
    );
  }
  if (json && json.parameters && json.parameters.migrate_to_chat_id) {
    Logger.log(
      "HINT: Group " +
        chatId +
        " upgraded to supergroup. Update " +
        propName +
        " in Script Properties to new chat_id: " +
        json.parameters.migrate_to_chat_id,
    );
  }
  return status >= 200 && status < 300 && (!json || json.ok !== false);
}
function sendTelegramHtmlChunks(botToken, chatId, lines, propName) {
  const cleanToken = String(botToken || "").trim();
  const cleanChatId = String(chatId || "").trim();
  const targetProp = propName || "MANAGER_CHAT_ID";
  const MAX_LEN = 3800;
  const chunks = [];
  let current = "";
  lines.forEach((line) => {
    const piece = current ? "\n" + line : line;
    if ((current + piece).length > MAX_LEN && current) {
      chunks.push(current);
      current = line;
    } else {
      current += piece;
    }
  });
  if (current) chunks.push(current);
  let allOk = true;
  const url = "https://api.telegram.org/bot" + cleanToken + "/sendMessage";
  chunks.forEach((chunk, idx) => {
    const header =
      chunks.length > 1
        ? "<i>(Part " + (idx + 1) + "/" + chunks.length + ")</i>\n"
        : "";
    const res = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify({
        chat_id: cleanChatId,
        text: header + chunk,
        parse_mode: "HTML",
      }),
      muteHttpExceptions: true,
    });
    const ok = logTelegramSendResult_(
      "sendMessage (" + (idx + 1) + "/" + chunks.length + ")",
      cleanChatId,
      res,
      targetProp,
    );
    if (!ok) allOk = false;
  });
  return allOk;
}
function sendManagerAlert(info) {
  const chatIds = getAlertChatIds_();
  let botToken;
  try {
    botToken = getBotToken_();
  } catch (e) {
    return false;
  }
  if (chatIds.length === 0) return false;
  const sign = info.variance > 0 ? "+" : "";
  const lines = [
    `<b>⚠️ Stock Variance Confirmed</b>`,
    `• <b>Branch:</b> ${escapeHtml(info.branchName)}`,
    `• <b>Staff:</b> ${escapeHtml(info.employeeName)}`,
    `• <b>Item:</b> ${escapeHtml(info.productName)} (<code>${escapeHtml(info.barcode)}</code>)`,
    `• <b>POS Expected:</b> ${info.expectedQty}`,
    `• <b>Staff Counted:</b> ${info.countedQty} (${sign}${info.variance})`,
    `<i>Please review and update in HangPopok POS.</i>`,
  ];
  const propLabel = CONFIG.ALSO_ALERT_STAFF_GROUPS
    ? "MANAGER_CHAT_ID / STAFF_GROUP_CHAT_IDS"
    : "MANAGER_CHAT_ID";
  let anyOk = false;
  chatIds.forEach((chatId) => {
    if (sendTelegramHtmlChunks(botToken, chatId, lines, propLabel)) {
      anyOk = true;
    }
  });
  return anyOk;
}
function sendSessionSummaryAlert(summary) {
  const chatIds = getAlertChatIds_();
  let botToken;
  try {
    botToken = getBotToken_();
  } catch (e) {
    return false;
  }
  if (chatIds.length === 0) return false;
  const lines = [
    `<b>📋 Stock-Check Session Complete</b>`,
    `• <b>Branch:</b> ${escapeHtml(summary.branchName)}`,
    `• <b>Staff:</b> ${escapeHtml(summary.employeeName)}`,
    `• <b>Total Checked:</b> ${summary.totalChecked} item(s)`,
    `• <b>Exact Matches:</b> ${summary.matchedCount}`,
    `• <b>Need Readjustment:</b> ${summary.adjustments.length}`,
    ``,
  ];
  if (summary.adjustments.length === 0) {
    lines.push(
      `✅ All counted items matched HangPopok POS. No adjustments needed.`,
    );
  } else {
    lines.push(`<b>Items to Readjust in HangPopok:</b>`);
    summary.adjustments.forEach((item, idx) => {
      const sign = item.variance > 0 ? "+" : "";
      lines.push(
        `${idx + 1}. <b>${escapeHtml(item.productName)}</b> (<code>${escapeHtml(item.barcode)}</code>)\n` +
          `   POS: ${item.expectedQty} → Counted: <b>${item.countedQty}</b> (${sign}${item.variance})`,
      );
    });
    const pasteRows = summary.adjustments.map(
      (item) =>
        `${escapeHtml(String(item.barcode || "").replace(/[\t\r\n]+/g, " "))}\t` +
        `${escapeHtml(String(item.productName || item.barcode || "").replace(/[\t\r\n]+/g, " "))}\t` +
        `${item.countedQty}`,
    );
    const headerLine =
      "<b>Copy for Stocktake (paste at A2 of importStocktake.xlsx):</b>";
    const maxPreBody = 3400;
    let preBuf = "";
    let addedHeader = false;
    pasteRows.forEach((row) => {
      const next = preBuf ? preBuf + "\n" + row : row;
      if (next.length > maxPreBody && preBuf) {
        lines.push(
          (addedHeader ? "" : headerLine + "\n") + `<pre>${preBuf}</pre>`,
        );
        addedHeader = true;
        preBuf = row;
      } else {
        preBuf = next;
      }
    });
    if (preBuf) {
      lines.push(
        (addedHeader ? "" : headerLine + "\n") + `<pre>${preBuf}</pre>`,
      );
    }
  }
  let xlsxBlob = null;
  let xlsxCaption = "";
  if (CONFIG.SEND_STOCKTAKE_XLSX && summary.adjustments.length > 0) {
    try {
      xlsxBlob = buildStocktakeXlsxBlob_(
        summary.branchName,
        summary.adjustments,
      );
      xlsxCaption = `Stocktake import for ${summary.branchName} (${summary.adjustments.length} item(s)) — by ${summary.employeeName}`;
    } catch (e) {
      Logger.log("Stocktake XLSX build failed: " + e.message);
    }
  }
  const propLabel = CONFIG.ALSO_ALERT_STAFF_GROUPS
    ? "MANAGER_CHAT_ID / STAFF_GROUP_CHAT_IDS"
    : "MANAGER_CHAT_ID";
  let anyOk = false;
  chatIds.forEach((chatId) => {
    const sent = sendTelegramHtmlChunks(botToken, chatId, lines, propLabel);
    if (sent) anyOk = true;
    if (xlsxBlob) {
      try {
        sendTelegramDocument_(
          botToken,
          chatId,
          xlsxBlob,
          xlsxCaption,
          propLabel,
        );
      } catch (e) {
        Logger.log(
          "Stocktake XLSX send failed for chat_id " + chatId + ": " + e.message,
        );
      }
    }
  });
  return anyOk;
}
function testSendGroupAlert() {
  const botToken = getBotToken_();
  const chatIds = getAlertChatIds_();
  if (chatIds.length === 0) {
    Logger.log(
      "No alert chat IDs found in MANAGER_CHAT_ID or STAFF_GROUP_CHAT_IDS.",
    );
    return;
  }
  const propLabel = CONFIG.ALSO_ALERT_STAFF_GROUPS
    ? "MANAGER_CHAT_ID / STAFF_GROUP_CHAT_IDS"
    : "MANAGER_CHAT_ID";
  chatIds.forEach((chatId) => {
    const ok = sendTelegramHtmlChunks(
      botToken,
      chatId,
      ["✅ Stock Bot group alert test OK"],
      propLabel,
    );
    Logger.log("testSendGroupAlert | chat_id: " + chatId + " | success: " + ok);
  });
}
function buildStocktakeXlsxBlob_(branchName, adjustments) {
  const safeBranch = String(branchName || "store").replace(
    /[^a-zA-Z0-9_-]+/g,
    "_",
  );
  const stamp = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    "yyyy-MM-dd_HHmm",
  );
  const fileName = `importStocktake_${safeBranch}_${stamp}.xlsx`;
  const tempSs = SpreadsheetApp.create(`tmp_${fileName}`);
  const tempId = tempSs.getId();
  try {
    const sheet = tempSs.getSheets()[0];
    sheet.setName("import-stocktake");
    const rows = [["CODE", "NAME", "ACTUAL_QTY"]];
    adjustments.forEach((item) => {
      const code = String(item.barcode || "").trim();
      const name = String(item.productName || code).trim();
      const qty = Number(item.countedQty);
      rows.push([code, name, isFinite(qty) ? qty : 0]);
    });
    if (adjustments.length > 0) {
      sheet.getRange(2, 1, adjustments.length, 1).setNumberFormat("@");
    }
    sheet.getRange(1, 1, rows.length, 3).setValues(rows);
    SpreadsheetApp.flush();
    const exportUrl = `https://docs.google.com/spreadsheets/d/${tempId}/export?format=xlsx`;
    const resp = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true,
    });
    if (resp.getResponseCode() !== 200) {
      throw new Error(`XLSX export failed (HTTP ${resp.getResponseCode()})`);
    }
    return resp.getBlob().setName(fileName);
  } finally {
    DriveApp.getFileById(tempId).setTrashed(true);
  }
}
function sendTelegramDocument_(botToken, chatId, blob, caption, propName) {
  const cleanToken = String(botToken || "").trim();
  const cleanChatId = String(chatId || "").trim();
  const targetProp = propName || "MANAGER_CHAT_ID";
  const url = "https://api.telegram.org/bot" + cleanToken + "/sendDocument";
  const res = UrlFetchApp.fetch(url, {
    method: "post",
    payload: { chat_id: cleanChatId, document: blob, caption: caption },
    muteHttpExceptions: true,
  });
  return logTelegramSendResult_("sendDocument", cleanChatId, res, targetProp);
}

function sendScanButton(chatId) {
  const botToken = getBotToken_();
  const cleanChatId = String(chatId || "").trim();
  if (!cleanChatId || cleanChatId === "PASTE_GROUP_CHAT_ID_HERE") {
    throw new Error(
      "Missing valid group chat ID (check STAFF_GROUP_CHAT_IDS in Script Properties).",
    );
  }
  const url = "https://api.telegram.org/bot" + botToken + "/sendMessage";
  const res = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({
      chat_id: cleanChatId,
      text: "<b>Stock Check Scanner</b>\nTap the button below to launch the barcode scanner Mini App.",
      parse_mode: "HTML",
      reply_markup: {
        inline_keyboard: [
          [{ text: "📷 Open Stock Scanner", url: CONFIG.MINI_APP_URL }],
        ],
      },
    }),
    muteHttpExceptions: true,
  });
  return logTelegramSendResult_(
    "sendScanButton",
    cleanChatId,
    res,
    "STAFF_GROUP_CHAT_IDS",
  );
}
function sendScanButtonToGroup() {
  const raw = (
    PropertiesService.getScriptProperties().getProperty(
      "STAFF_GROUP_CHAT_IDS",
    ) || ""
  ).trim();
  if (!raw) {
    throw new Error("Missing STAFF_GROUP_CHAT_IDS in Script Properties.");
  }
  const chatIds = raw
    .split(",")
    .map((id) => id.trim())
    .filter(Boolean);
  chatIds.forEach((chatId) => sendScanButton(chatId));
}
function listGroupChatIds() {
  const botToken = getBotToken_();
  const res = UrlFetchApp.fetch(
    "https://api.telegram.org/bot" + botToken + "/getUpdates",
    { muteHttpExceptions: true },
  );
  const json = JSON.parse(res.getContentText());
  if (!json.ok) {
    Logger.log("getUpdates error: " + JSON.stringify(json));
    return;
  }
  const seen = {};
  (json.result || []).forEach((u) => {
    const msg = u.message || u.my_chat_member;
    if (
      msg &&
      msg.chat &&
      (msg.chat.type === "group" || msg.chat.type === "supergroup")
    ) {
      seen[msg.chat.id] = msg.chat.title;
    }
  });
  Logger.log("Groups found: " + JSON.stringify(seen, null, 2));
}
function setTelegramWebhook() {
  const botToken = getBotToken_();
  const execUrl = "PASTE_YOUR_APPS_SCRIPT_EXEC_URL_HERE";
  if (!execUrl.startsWith("https://script.google.com/")) {
    throw new Error(
      "Paste your real Apps Script /exec URL into execUrl first.",
    );
  }
  const res = UrlFetchApp.fetch(
    "https://api.telegram.org/bot" +
      botToken +
      "/setWebhook?url=" +
      encodeURIComponent(execUrl),
    { muteHttpExceptions: true },
  );
  Logger.log(res.getContentText());
}
function deleteTelegramWebhook() {
  const botToken = getBotToken_();
  const res = UrlFetchApp.fetch(
    "https://api.telegram.org/bot" + botToken + "/deleteWebhook",
    { muteHttpExceptions: true },
  );
  Logger.log(res.getContentText());
}

function checkBotGroups() {
  const props = PropertiesService.getScriptProperties();
  const botToken = (props.getProperty("TELEGRAM_BOT_TOKEN") || "").trim();
  if (!botToken) {
    Logger.log("ERROR: Missing TELEGRAM_BOT_TOKEN in Script Properties.");
    return;
  }
  const meRes = UrlFetchApp.fetch(
    "https://api.telegram.org/bot" + botToken + "/getMe",
    { muteHttpExceptions: true },
  );
  let meJson;
  try {
    meJson = JSON.parse(meRes.getContentText());
  } catch (e) {
    Logger.log(
      "getMe failed (HTTP " +
        meRes.getResponseCode() +
        "): " +
        meRes.getContentText(),
    );
    return;
  }
  if (!meJson.ok || !meJson.result) {
    Logger.log(
      "getMe error: " + meJson.error_code + " - " + meJson.description,
    );
    return;
  }
  const botId = meJson.result.id;
  const botUsername = meJson.result.username;
  Logger.log("Bot: @" + botUsername + " (id: " + botId + ")");
  const targets = [];
  const staffRaw = (props.getProperty("STAFF_GROUP_CHAT_IDS") || "").trim();
  if (staffRaw) {
    staffRaw
      .split(",")
      .map((s) => s.trim())
      .filter(Boolean)
      .forEach((id) => {
        targets.push({ source: "STAFF_GROUP_CHAT_IDS", chatId: id });
      });
  } else {
    Logger.log("STAFF_GROUP_CHAT_IDS is not set.");
  }
  const managerRaw = (props.getProperty("MANAGER_CHAT_ID") || "").trim();
  if (managerRaw) {
    managerRaw
      .split(",")
      .map((s) => s.trim())
      .filter(Boolean)
      .forEach((id) => {
        targets.push({ source: "MANAGER_CHAT_ID", chatId: id });
      });
  } else {
    Logger.log("MANAGER_CHAT_ID is not set.");
  }
  if (targets.length === 0) {
    Logger.log("No group chat IDs found to check.");
    return;
  }
  targets.forEach((entry) => {
    const encodedChat = encodeURIComponent(entry.chatId);
    const chatRes = UrlFetchApp.fetch(
      "https://api.telegram.org/bot" +
        botToken +
        "/getChat?chat_id=" +
        encodedChat,
      { muteHttpExceptions: true },
    );
    let chatJson = null;
    try {
      chatJson = JSON.parse(chatRes.getContentText());
    } catch (e) {}
    const memberRes = UrlFetchApp.fetch(
      "https://api.telegram.org/bot" +
        botToken +
        "/getChatMember?chat_id=" +
        encodedChat +
        "&user_id=" +
        encodeURIComponent(String(botId)),
      { muteHttpExceptions: true },
    );
    let memberJson = null;
    try {
      memberJson = JSON.parse(memberRes.getContentText());
    } catch (e) {}
    const parts = ["[" + entry.source + "] chat_id: " + entry.chatId];
    if (chatJson && chatJson.ok && chatJson.result) {
      const c = chatJson.result;
      const title = c.title || c.username || c.first_name || "(no title)";
      parts.push('title: "' + title + '"');
      parts.push("type: " + (c.type || "unknown"));
    } else {
      const desc =
        chatJson && chatJson.description
          ? chatJson.description
          : chatRes.getContentText();
      parts.push(
        "getChat ERROR (HTTP " + chatRes.getResponseCode() + "): " + desc,
      );
      if (
        chatJson &&
        chatJson.parameters &&
        chatJson.parameters.migrate_to_chat_id
      ) {
        parts.push(
          "NEW supergroup chat_id: " + chatJson.parameters.migrate_to_chat_id,
        );
      }
    }
    if (memberJson && memberJson.ok && memberJson.result) {
      const m = memberJson.result;
      parts.push("status: " + (m.status || "unknown"));
      if (typeof m.can_send_messages === "boolean") {
        parts.push("can_send_messages: " + m.can_send_messages);
      }
    } else {
      const desc =
        memberJson && memberJson.description
          ? memberJson.description
          : memberRes.getContentText();
      parts.push(
        "getChatMember ERROR (HTTP " +
          memberRes.getResponseCode() +
          "): " +
          desc,
      );
    }
    Logger.log(parts.join(" | "));
  });
}
function debugTelegramToken() {
  const raw =
    PropertiesService.getScriptProperties().getProperty("TELEGRAM_BOT_TOKEN");
  if (!raw) {
    Logger.log("TELEGRAM_BOT_TOKEN is MISSING");
    return;
  }
  const trimmed = raw.trim();
  Logger.log(
    "Length: " +
      raw.length +
      " | Outer space/newline: " +
      (raw !== trimmed) +
      " | Inner space/newline: " +
      /\s/.test(trimmed) +
      " | Quotes: " +
      /^["']|["']$/.test(trimmed) +
      ' | Starts with "bot": ' +
      /^bot/i.test(trimmed) +
      " | Valid format: " +
      /^\d+:[A-Za-z0-9_-]{20,}$/.test(trimmed),
  );
  const res = UrlFetchApp.fetch(
    "https://api.telegram.org/bot" + trimmed + "/getMe",
    { muteHttpExceptions: true },
  );
  Logger.log(
    "getMe -> HTTP " + res.getResponseCode() + " | " + res.getContentText(),
  );
}
function testFindCode() {
  const testCodes = [
    "P0000081",
    "P0000082",
    "P0000083",
    "P0000084",
    "P0003700",
    "P0000060",
  ];
  const map = getBranchStockMap(null);
  Logger.log("Total indexed codes: " + Object.keys(map).length);
  testCodes.forEach((c) => {
    Logger.log(c + " => " + JSON.stringify(map[c.toUpperCase()] || null));
  });
}
function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  );
}
function checkOrphanFanIds() {
  const catalog = loadProductCatalog_() || {};
  let offset = 0;
  const nearFans = [];
  while (offset < CONFIG.MAX_OFFSET) {
    const d = callHangPopok(
      `query($ps:Int!,$off:Int!){ product_stock(outlet:null,pageSize:$ps,offset:$off){ product stock_qty } }`,
      { ps: CONFIG.PAGE_SIZE, off: offset },
    );
    const rows = (d && d.product_stock) || [];
    if (rows.length === 0) break;
    rows.forEach((r) => {
      if (r.product >= 8918240 && r.product <= 8918285) {
        const cat = catalog[String(r.product)];
        nearFans.push({
          id: r.product,
          stock_qty: r.stock_qty,
          inCatalog: cat
            ? cat.code + " - " + cat.name
            : "MISSING FROM products()",
        });
      }
    });
    offset += rows.length;
  }
  nearFans.sort((a, b) => a.id - b.id);
  Logger.log(
    "Stock IDs near P0000082..P0000085:\n" + JSON.stringify(nearFans, null, 2),
  );
}
function debugHangPopokGaps() {
  /* 1. Check whether `products` has extra arguments and what Stockcheck/Voucher expose */ const schema =
    callHangPopok(
      `     query {       queryType: __type(name: "Query") {         fields {           name           args { name type { name kind ofType { name } } }         }       }       stockcheckType: __type(name: "Stockcheck") {         fields { name }       }       voucherType: __type(name: "Voucher") {         fields { name }       }     }   `,
    );
  const prodField = (schema.queryType.fields || []).filter(
    (f) => f.name === "products",
  )[0];
  Logger.log(
    "products args: " + JSON.stringify(prodField ? prodField.args : null),
  );
  Logger.log(
    "Stockcheck fields: " +
      JSON.stringify(
        ((schema.stockcheckType && schema.stockcheckType.fields) || []).map(
          (f) => f.name,
        ),
      ),
  );
  Logger.log(
    "Voucher fields: " +
      JSON.stringify(
        ((schema.voucherType && schema.voucherType.fields) || []).map(
          (f) => f.name,
        ),
      ),
  );
  /* 2. Inspect page 1 & page 2 for IN-PAGE duplicates and allow_sale / base_product values */ const sample =
    callHangPopok(
      `     query {       p1: products(kbn: CARGO, pageSize: 300, offset: 0) { id code allow_sale base_product }       p2: products(kbn: CARGO, pageSize: 300, offset: 300) { id code allow_sale base_product }     }   `,
    );
  const p1 = sample.p1 || [];
  const p2 = sample.p2 || [];
  const set1 = {};
  let inPage1Dupes = 0;
  let allowFalse = 0;
  let hasBase = 0;
  p1.forEach((x) => {
    if (set1[x.id]) inPage1Dupes++;
    set1[x.id] = true;
    if (x.allow_sale === false) allowFalse++;
    if (x.base_product) hasBase++;
  });
  const crossDupes = p2.filter((x) => set1[x.id]).length;
  Logger.log(
    "Page 1 (300): in-page dupes=" +
      inPage1Dupes +
      " | allow_sale=false: " +
      allowFalse +
      " | has base_product: " +
      hasBase +
      " | overlap with Page 2: " +
      crossDupes,
  );
  /* 3. Check exact count of stocked IDs still missing from Product_Catalog */ const catalog =
    loadProductCatalog_() || {};
  let offset = 0;
  const stockIds = {};
  while (offset < CONFIG.MAX_OFFSET) {
    const d = callHangPopok(
      `query($ps:Int!,$off:Int!){ product_stock(outlet:null,pageSize:$ps,offset:$off){ product stock_qty } }`,
      { ps: CONFIG.PAGE_SIZE, off: offset },
    );
    const rows = (d && d.product_stock) || [];
    if (rows.length === 0) break;
    let added = 0;
    rows.forEach((r) => {
      if (!stockIds[r.product]) {
        stockIds[r.product] = r.stock_qty;
        added++;
      }
    });
    if (added === 0) break;
    offset += rows.length;
  }
  const missingStockIds = Object.keys(stockIds).filter((id) => !catalog[id]);
  const missingNonZero = missingStockIds.filter(
    (id) => Number(stockIds[id]) !== 0,
  );
  Logger.log(
    "Total unique product_stock IDs: " +
      Object.keys(stockIds).length +
      " | Missing from Product_Catalog: " +
      missingStockIds.length +
      " (with non-zero stock: " +
      missingNonZero.length +
      ")",
  );
}
function checkDetailFields() {
  const d = callHangPopok(
    `     query {       sc: __type(name: "Stockcheck") {         fields { name type { name kind ofType { name ofType { name } } } }       }       v: __type(name: "Voucher") {         fields { name type { name kind ofType { name ofType { name } } } }       }     }   `,
  );
  const scDet = (d.sc.fields || []).filter((f) => f.name === "details")[0];
  const vDet = (d.v.fields || []).filter((f) => f.name === "details")[0];
  Logger.log("Stockcheck.details type: " + JSON.stringify(scDet));
  Logger.log("Voucher.details type: " + JSON.stringify(vDet));
  const scTypeName =
    scDet &&
    scDet.type &&
    (scDet.type.name ||
      (scDet.type.ofType &&
        (scDet.type.ofType.name ||
          (scDet.type.ofType.ofType && scDet.type.ofType.ofType.name))));
  const vTypeName =
    vDet &&
    vDet.type &&
    (vDet.type.name ||
      (vDet.type.ofType &&
        (vDet.type.ofType.name ||
          (vDet.type.ofType.ofType && vDet.type.ofType.ofType.name))));
  if (scTypeName) {
    const t1 = callHangPopok(
      `query { __type(name: "${scTypeName}") { fields { name } } }`,
    );
    Logger.log(
      scTypeName +
        " fields: " +
        JSON.stringify(
          ((t1.__type && t1.__type.fields) || []).map((f) => f.name),
        ),
    );
  }
  if (vTypeName) {
    const t2 = callHangPopok(
      `query { __type(name: "${vTypeName}") { fields { name } } }`,
    );
    Logger.log(
      vTypeName +
        " fields: " +
        JSON.stringify(
          ((t2.__type && t2.__type.fields) || []).map((f) => f.name),
        ),
    );
  }
}
function unwrapGraphQLTypeName_(typeObj) {
  let t = typeObj;
  while (t && !t.name && t.ofType) t = t.ofType;
  return t ? t.name : null;
}
function backfillMissingProducts() {
  const runStart = Date.now();
  const MAX_RUNTIME_MS = 210000;
  /* Stop safely around 3.5 min (under Apps Script's 6 min cap) */ const CHUNK_DAYS = 28;
  /* Strictly under HangPopok's 30-day query limit */ const SC_MAX_DAYS = 730;
  const V_MAX_DAYS = 1095;
  const VOUCHER_KBNS = [
    "STOCK_ORDER",
    "INVOICE",
    "STOCK_SHIFT_IN",
    "STOCK_SHIFT_OUT",
    "STOCK_RETURN",
    "ORDER",
  ];
  const props = PropertiesService.getScriptProperties();
  let scDay = Number(props.getProperty("BACKFILL_SC_DAY") || 0);
  let scDone = props.getProperty("BACKFILL_SC_DONE") === "true";
  const rawVDay = props.getProperty("BACKFILL_V_DAY");
  let vDay = rawVDay !== null && rawVDay !== "" ? Number(rawVDay) : 180;
  Logger.log(
    "Starting backfillMissingProducts | SC_DAY=" +
      scDay +
      " | SC_DONE=" +
      scDone +
      " | V_DAY=" +
      vDay,
  );
  /* 1. Load current Product_Catalog and find which product_stock IDs are still missing */ const catalogById =
    loadProductCatalog_() || {};
  const beforeCount = Object.keys(catalogById).length;
  const missingStockIds = {};
  const seenStockIds = {};
  let stockOffset = 0;
  while (stockOffset < CONFIG.MAX_OFFSET) {
    const d = callHangPopok(
      `query($ps:Int!,$off:Int!){ product_stock(outlet:null,pageSize:$ps,offset:$off){ product stock_qty } }`,
      { ps: CONFIG.PAGE_SIZE, off: stockOffset },
    );
    const rows = (d && d.product_stock) || [];
    if (rows.length === 0) break;
    let added = 0;
    rows.forEach((r) => {
      const idKey = String(r.product);
      if (!seenStockIds[idKey]) {
        seenStockIds[idKey] = true;
        added++;
      }
      if (!catalogById[idKey]) {
        missingStockIds[idKey] = Number(r.stock_qty || 0);
      }
    });
    if (added === 0 || rows.length < CONFIG.PAGE_SIZE) break;
    stockOffset += rows.length;
  }
  Logger.log(
    "Missing stocked IDs before backfill: " +
      Object.keys(missingStockIds).length,
  );
  let recoveredTotal = 0;
  let recoveredFromMissingStock = 0;
  let paused = false;
  function recordProductInfo(info) {
    if (!info || info.id === undefined || info.id === null) return;
    const idKey = String(info.id);
    const code = String(info.code || "").trim();
    const barcode = String(info.barcode || "").trim();
    const name = String(info.name || code || "Unnamed Product").trim();
    if (!code && !barcode) return;
    if (!catalogById[idKey]) {
      catalogById[idKey] = { code: code, barcode: barcode, name: name, qty: 0 };
      recoveredTotal++;
      if (Object.prototype.hasOwnProperty.call(missingStockIds, idKey)) {
        delete missingStockIds[idKey];
        recoveredFromMissingStock++;
      }
    }
  }
  const nowMs = Date.now();
  const dayMs = 86400000;
  /* 2. Scan stockchecks in 28-day chunks up to 730 days back */ if (!scDone) {
    const scQuery = `       query($s: Float!, $e: Float!) {         stockchecks(start: $s, end: $e) {           details {             productInfo {               id               code               barcode               name             }           }         }       }     `;
    let scDocs = 0;
    while (scDay < SC_MAX_DAYS) {
      if (Date.now() - runStart > MAX_RUNTIME_MS) {
        paused = true;
        break;
      }
      if (Object.keys(missingStockIds).length === 0) break;
      const endMs = nowMs - scDay * dayMs;
      const startMs = nowMs - Math.min(scDay + CHUNK_DAYS, SC_MAX_DAYS) * dayMs;
      try {
        const res = callHangPopok(scQuery, { s: startMs, e: endMs });
        const list = (res && res.stockchecks) || [];
        scDocs += list.length;
        list.forEach((sc) => {
          (sc.details || []).forEach((det) =>
            recordProductInfo(det && det.productInfo),
          );
        });
      } catch (e) {
        Logger.log("stockchecks chunk (" + scDay + "d) skipped: " + e.message);
      }
      scDay += CHUNK_DAYS;
      props.setProperty("BACKFILL_SC_DAY", String(scDay));
    }
    if (!paused && scDay >= SC_MAX_DAYS) {
      scDone = true;
      props.setProperty("BACKFILL_SC_DONE", "true");
    }
    Logger.log(
      "Scanned " +
        scDocs +
        " stockchecks (SC_DAY=" +
        scDay +
        ", SC_DONE=" +
        scDone +
        ")" +
        " | recovered so far: " +
        recoveredTotal,
    );
  }
  /* 3. Scan vouchers in 28-day chunks from BACKFILL_V_DAY up to 1095 days back */ if (
    !paused &&
    vDay < V_MAX_DAYS &&
    Object.keys(missingStockIds).length > 0
  ) {
    const vQuery = `       query($kbn: VoucherKbnEnum!, $s: Float!, $e: Float!) {         vouchers(kbn: $kbn, start: $s, end: $e) {           details {             productInfo {               id               code               barcode               name             }           }         }       }     `;
    while (vDay < V_MAX_DAYS) {
      if (Date.now() - runStart > MAX_RUNTIME_MS) {
        paused = true;
        break;
      }
      if (Object.keys(missingStockIds).length === 0) break;
      const endMs = nowMs - vDay * dayMs;
      const startMs = nowMs - Math.min(vDay + CHUNK_DAYS, V_MAX_DAYS) * dayMs;
      for (let k = 0; k < VOUCHER_KBNS.length; k++) {
        if (Date.now() - runStart > MAX_RUNTIME_MS) {
          paused = true;
          break;
        }
        try {
          const res = callHangPopok(vQuery, {
            kbn: VOUCHER_KBNS[k],
            s: startMs,
            e: endMs,
          });
          const list = (res && res.vouchers) || [];
          list.forEach((v) => {
            (v.details || []).forEach((det) =>
              recordProductInfo(det && det.productInfo),
            );
          });
        } catch (e) {
          Logger.log(
            "vouchers " +
              VOUCHER_KBNS[k] +
              " (" +
              vDay +
              "d) skipped: " +
              e.message,
          );
        }
      }
      if (paused) break;
      vDay += CHUNK_DAYS;
      props.setProperty("BACKFILL_V_DAY", String(vDay));
    }
    Logger.log(
      "After vouchers (V_DAY=" +
        vDay +
        ") | total recovered: " +
        recoveredTotal,
    );
  }
  /* 4. Merge discovered products cumulatively by id into Product_Catalog and clear cache */ if (
    recoveredTotal > 0
  ) {
    const sortedIds = Object.keys(catalogById).sort(
      (a, b) => Number(a) - Number(b),
    );
    const outRows = [["id", "code", "barcode", "name"]];
    sortedIds.forEach((id) => {
      const p = catalogById[id];
      outRows.push([id, p.code, p.barcode, p.name]);
    });
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      let sheet = ss.getSheetByName(CONFIG.CATALOG_SHEET_NAME);
      if (!sheet) sheet = ss.insertSheet(CONFIG.CATALOG_SHEET_NAME);
      sheet.clearContents();
      if (outRows.length > 1) {
        sheet.getRange(2, 1, outRows.length - 1, 3).setNumberFormat("@");
      }
      sheet.getRange(1, 1, outRows.length, 4).setValues(outRows);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    try {
      CacheService.getScriptCache().remove(
        CONFIG.CACHE_PREFIX + "default_count",
      );
    } catch (e) {}
    Logger.log(
      "Product_Catalog updated: " +
        sortedIds.length +
        " unique products (was " +
        beforeCount +
        ", recovered " +
        recoveredFromMissingStock +
        " missing stocked items).",
    );
  } else {
    Logger.log("No new products recovered in this run.");
  }
  /* 5. Log remaining missing stocked items (total and non-zero stock) and resume status */ const remainingIds =
    Object.keys(missingStockIds);
  const remainingNonZero = remainingIds.filter(
    (id) => Number(missingStockIds[id]) !== 0,
  );
  Logger.log(
    "Remaining missing stocked items: " +
      remainingIds.length +
      " total (with non-zero stock: " +
      remainingNonZero.length +
      ").",
  );
  if (paused) {
    Logger.log(
      "Paused near 3.5 min limit. Run backfillMissingProducts() again to resume automatically " +
        "(SC_DAY=" +
        scDay +
        ", SC_DONE=" +
        scDone +
        ", V_DAY=" +
        vDay +
        ").",
    );
  } else if (scDone && vDay >= V_MAX_DAYS) {
    Logger.log(
      "Full backfill scan complete (stockchecks 730d + vouchers 1095d).",
    );
  }
}
