// --- SHEET HELPERS ---
function getOrCreateSheet(name, headers) {
  let sheet = SS.getSheetByName(name);
  if (!sheet) {
    sheet = SS.insertSheet(name);
    if (headers && headers.length > 0) {
      sheet.appendRow(headers);
      sheet.setFrozenRows(1);
      sheet.getRange("1:1").setFontWeight("bold").setBackground("#f2f2f2");
    }
  }
  return sheet;
}

// --- READ OPERATIONS ---
function getShopsAndPasswords() {
  const sheet = SS.getSheetByName("Shops");
  if (!sheet || sheet.getLastRow() < 2) return {};
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
  const map = {};
  data.forEach(([name, pass, role]) => {
    if (!name) return;
    map[name] = {
      password: (pass || "").toString().trim(),
      role: (role || "shop").toString().trim().toLowerCase()
    };
  });
  return map;
}

function getCatalog() {
  const sheet = SS.getSheetByName("Bag Catalog");
  if (!sheet || sheet.getLastRow() < 2) return {};
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
  const catalog = {};
  data.forEach(([category, bagType, color, sku]) => {
    if (!category || !sku) return;
    if (!catalog[category]) catalog[category] = {};
    if (!catalog[category][bagType]) catalog[category][bagType] = [];
    catalog[category][bagType].push({ color, sku });
  });
  return catalog;
}

function getProgress(shop) {
  function sumQty(sheet) {
    if (!sheet) return 0;
    const last = sheet.getLastRow();
    if (last < 2) return 0;
    const data = sheet.getRange(2, 1, last - 1, 7).getValues();
    let total = 0;
    data.forEach(row => { total += (parseInt(row[5], 10) || 0); });
    return total;
  }
  const orders = SS.getSheetByName(`${shop}_Orders`);
  const receipts = SS.getSheetByName(`${shop}_Receipts`);
  return { ordered: sumQty(orders), received: sumQty(receipts) };
}

function getPendingOrders(shop) {
  try {
    const pendingMap = {};
    const orders = SS.getSheetByName(`${shop}_Orders`);
    const receipts = SS.getSheetByName(`${shop}_Receipts`);
    
    // --- DATE FILTER CONFIGURATION ---
    // This sets the cutoff to December 1st, 2025 at midnight.
    // Any data before this date will be IGNORED in the calculation.
    const CUTOFF_DATE = new Date('2025-12-01T00:00:00'); 
    // ---------------------------------

    const oData = (orders && orders.getLastRow() > 1) ? orders.getRange(2, 1, orders.getLastRow() - 1, 7).getValues() : [];
    const rData = (receipts && receipts.getLastRow() > 1) ? receipts.getRange(2, 1, receipts.getLastRow() - 1, 7).getValues() : [];

    // Process Orders
    oData.forEach(([ts, s, cat, bag, col, qty, sku]) => {
      // IF timestamp is older than Dec 1st, SKIP IT
      if (ts && new Date(ts) < CUTOFF_DATE) return; 

      const key = `${cat}||${bag}||${col}`;
      pendingMap[key] = (pendingMap[key] || 0) + Number(qty || 0);
    });

    // Process Receipts
    rData.forEach(([ts, s, cat, bag, col, qty, sku]) => {
      // IF timestamp is older than Dec 1st, SKIP IT
      if (ts && new Date(ts) < CUTOFF_DATE) return;

      const key = `${cat}||${bag}||${col}`;
      if (pendingMap[key]) pendingMap[key] -= Number(qty || 0);
    });

    const out = [];
    Object.keys(pendingMap).forEach(key => {
      // Only push if there is actually a positive pending amount
      if (pendingMap[key] > 0) {
        const [cat, bag, col] = key.split("||");
        out.push({ category: cat, bagType: bag, color: col, quantity: pendingMap[key] });
      }
    });
    return out;
  } catch (err) {
    logSystemActivity(shop, "getPendingOrders", err.message, "Error");
    return [];
  }
}
// --- WRITE OPERATIONS ---
function logSystemActivity(user, action, details, status) {
  const logSheet = getOrCreateSheet("System_Log", ["Timestamp", "User", "Action", "Details", "Status"]);
  logSheet.appendRow([new Date(), user, action, details, status]);
}

function rebuildGlobalPending() {
  const allSheet = getOrCreateSheet("All_Shop_Orders", ["Timestamp","Shop","Category","BagType","Color","Quantity","SKU","Status"]);
  const pendingSheet = getOrCreateSheet("Global_Pending", ["Shop","Category","BagType","Color","SKU","PendingQty"]);
  
  pendingSheet.clearContents();
  pendingSheet.appendRow(["Shop","Category","BagType","Color","SKU","PendingQty"]);

  const last = allSheet.getLastRow();
  if (last < 2) return;

  const data = allSheet.getRange(2, 1, last - 1, 8).getValues();
  const map = {};

  data.forEach(([ts, shop, cat, bag, col, qty, sku, status]) => {
    const q = Number(qty) || 0;
    const key = `${shop}||${cat}||${bag}||${col}||${sku}`;
    if (!map[key]) map[key] = 0;
    const st = String(status || "").trim().toLowerCase();
    if (st === "ordered") map[key] += q;
    if (st === "received") map[key] -= q;
  });

  const rows = [];
  Object.keys(map).forEach(key => {
    if (map[key] > 0) rows.push([...key.split("||"), map[key]]);
  });

  if (rows.length) pendingSheet.getRange(2, 1, rows.length, 6).setValues(rows);
}

// --- DASHBOARD DATA FETCHER (Safe Mode) ---
function getGlobalDashboardData() {
  try {
    // 1. History
    const allSheet = getOrCreateSheet("All_Shop_Orders", ["Timestamp","Shop","Category","BagType","Color","Quantity","SKU","Status"]);
    const last = allSheet.getLastRow();
    let globalHistory = [];
    let totalOrdered = 0, totalReceived = 0;

    if (last > 1) {
      const data = allSheet.getRange(2, 1, last - 1, 8).getValues();
      globalHistory = data.map(row => {
        const q = Number(row[5]) || 0;
        const st = String(row[7] || "").trim().toLowerCase();
        
        if (st === "ordered") totalOrdered += q;
        if (st === "received") totalReceived += q;

        let dateStr = "";
        try { dateStr = row[0] ? new Date(row[0]).toISOString() : new Date().toISOString(); } 
        catch(e) { dateStr = new Date().toISOString(); }

        return { 
          date: dateStr, 
          shop: String(row[1]||""), 
          category: String(row[2]||""), 
          bagType: String(row[3]||""), 
          color: String(row[4]||""), 
          quantity: q, 
          sku: String(row[6]||""), 
          status: String(row[7]||"") 
        };
      });
    }

    // 2. Pending
    const pendingSheet = getOrCreateSheet("Global_Pending", ["Shop","Category","BagType","Color","SKU","PendingQty"]);
    const pLast = pendingSheet.getLastRow();
    let globalPending = [];
    let totalPending = 0;

    if (pLast > 1) {
      const pdata = pendingSheet.getRange(2, 1, pLast - 1, 6).getValues();
      globalPending = pdata.map(row => {
        const q = Number(row[5]) || 0;
        totalPending += q;
        return { 
          shop: String(row[0]||""), 
          category: String(row[1]||""), 
          bagType: String(row[2]||""), 
          color: String(row[3]||""), 
          sku: String(row[4]||""), 
          pendingQty: q 
        };
      });
    }

    return {
      totals: { totalOrdered, totalReceived, totalPending },
      globalPending,
      globalHistory
    };

  } catch (e) {
    console.error("Dashboard Error: " + e.message);
    logSystemActivity("SYSTEM", "DashboardError", e.message, "Error");
    return null;
  }
}
