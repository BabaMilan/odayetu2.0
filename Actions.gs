function sendNotification(subject, htmlBody) {
  if (!ADMIN_EMAILS || ADMIN_EMAILS.length === 0) return;
  const recipients = ADMIN_EMAILS.join(',');
  try {
    MailApp.sendEmail({ to: recipients, subject: "OdaYetu: " + subject, htmlBody: htmlBody, name: "OdaYetu System" });
  } catch (e) { console.log("Email error: " + e.message); }
}

function authenticateUser(name, password) {
  const users = getShopsAndPasswords();
  if (!users[name]) return { success: false, message: 'User not found.' };
  if (users[name].password !== password) return { success: false, message: 'Wrong password.' };
  const role = (users[name].role || 'shop').toLowerCase();
  logSystemActivity(name, 'Login', `Successful login (${role})`, 'Success');
  return { success: true, role: role };
}

// --- ADMIN GOD MODE ACTION ---
function addCatalogItem(item) {
  try {
    if (!item.category || !item.bagType || !item.color || !item.sku) {
      return { success: false, message: "Missing fields." };
    }
    const sheet = getOrCreateSheet("Bag Catalog", ["Category", "BagType", "Color", "SKU"]);
    // Check duplicate SKU
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][3]) === String(item.sku)) {
        return { success: false, message: "SKU already exists!" };
      }
    }
    sheet.appendRow([item.category, item.bagType, item.color, item.sku]);
    logSystemActivity("ADMIN", "AddCatalogItem", `${item.bagType} (${item.sku})`, "Success");
    return { success: true, message: "Item added to catalog!" };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

// --- ORDER / RECEIPT LOGIC ---
function isDuplicate(signature) {
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_WAIT);
  try {
    const logSheet = getOrCreateSheet('Submission_Log', ['Timestamp', 'Signature']);
    const last = logSheet.getLastRow();
    if (last < 2) return false;
    const data = logSheet.getRange(2, 1, last - 1, 2).getValues();
    const threshold = new Date(new Date().getTime() - 5 * 60 * 1000);
    for (let i = data.length - 1; i >= 0; i--) {
      const [ts, sig] = data[i];
      if (!ts) continue;
      if (new Date(ts) < threshold) break;
      if (sig === signature) return true;
    }
    return false;
  } finally { lock.releaseLock(); }
}

function buildPendingEmailTable(shopName) {
  const pending = getPendingOrders(shopName);
  if (!pending || pending.length === 0) return '<p><em>No other pending items.</em></p>';
  let html = `<h4 style="margin-bottom:4px; margin-top:16px; color:#555; font-family:sans-serif;">Current Pending Status</h4>
  <table border="1" cellpadding="4" style="border-collapse:collapse; width:100%; font-size:12px; color:#444; font-family:sans-serif;">
  <tr style="background:#eee;"><th>Bag</th><th>Color</th><th>Pending Qty</th></tr>`;
  pending.forEach(p => { html += `<tr><td>${p.bagType}</td><td>${p.color}</td><td>${p.quantity}</td></tr>`; });
  html += `</table>`;
  return html;
}

function submitOrder(data) {
  if (!data || !data.shop || !Array.isArray(data.items)) return { success: false, message: 'Invalid data.' };
  const signature = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify(data)).map(b => (b + 256).toString(16).slice(-2)).join('');
  if (isDuplicate(signature)) return { success: false, message: 'Duplicate submission blocked.' };
  getOrCreateSheet('Submission_Log', ['Timestamp', 'Signature']).appendRow([new Date(), signature]);

  try {
    const ts = new Date();
    const central = getOrCreateSheet('All_Shop_Orders', ['Timestamp','Shop','Category','BagType','Color','Quantity','SKU','Status']);
    const shopSheet = getOrCreateSheet(`${data.shop}_Orders`, ['Timestamp','Shop','Category','BagType','Color','Quantity','SKU']);
    const centralRows = [], shopRows = [];
    let emailHtml = `<h3 style="font-family:sans-serif;">New Order: ${data.shop}</h3>
    <table border="1" cellpadding="5" style="border-collapse:collapse;width:100%;font-family:sans-serif;">
      <tr style="background:#f2f2f2;"><th>Bag</th><th>Color</th><th>Qty</th></tr>`;

    data.items.forEach(i => {
      const qty = parseInt(i.quantity, 10) || 0;
      centralRows.push([ts, data.shop, i.category, i.bagType, i.color, qty, i.sku, 'Ordered']);
      shopRows.push([ts, data.shop, i.category, i.bagType, i.color, qty, i.sku]);
      emailHtml += `<tr><td>${i.bagType}</td><td>${i.color}</td><td>${qty}</td></tr>`;
    });
    emailHtml += `</table>`;

    if (centralRows.length) central.getRange(central.getLastRow() + 1, 1, centralRows.length, centralRows[0].length).setValues(centralRows);
    if (shopRows.length) shopSheet.getRange(shopSheet.getLastRow() + 1, 1, shopRows.length, shopRows[0].length).setValues(shopRows);
    rebuildGlobalPending();
    sendNotification(`Order Placed - ${data.shop}`, emailHtml + buildPendingEmailTable(data.shop));
    logSystemActivity(data.shop, 'submitOrder', `Items: ${data.items.length}`, 'Success');
    return { success: true, message: '✅ Order submitted successfully.' };
  } catch (err) { return { success: false, message: `Error: ${err.message}` }; }
}

function submitReceipt(data) {
  if (!data || !data.shop || !Array.isArray(data.items)) return { success: false, message: 'Invalid data.' };
  const ts = new Date();
  try {
    const central = getOrCreateSheet('All_Shop_Orders', ['Timestamp','Shop','Category','BagType','Color','Quantity','SKU','Status']);
    const receiptSheet = getOrCreateSheet(`${data.shop}_Receipts`, ['Timestamp','Shop','Category','BagType','Color','Quantity','SKU']);
    const centralRows = [], receiptRows = [];
    let emailHtml = `<h3 style="font-family:sans-serif;">Stock Received: ${data.shop}</h3>
    <table border="1" cellpadding="5" style="border-collapse:collapse;width:100%;font-family:sans-serif;">
      <tr style="background:#f2f2f2;"><th>Bag</th><th>Color</th><th>Qty</th></tr>`;

    data.items.forEach(i => {
      const qty = parseInt(i.quantity, 10) || 0;
      centralRows.push([ts, data.shop, i.category, i.bagType, i.color, qty, i.sku, 'Received']);
      receiptRows.push([ts, data.shop, i.category, i.bagType, i.color, qty, i.sku]);
      emailHtml += `<tr><td>${i.bagType}</td><td>${i.color}</td><td>${qty}</td></tr>`;
    });
    emailHtml += `</table>`;

    if (centralRows.length) central.getRange(central.getLastRow() + 1, 1, centralRows.length, centralRows[0].length).setValues(centralRows);
    if (receiptRows.length) receiptSheet.getRange(receiptSheet.getLastRow() + 1, 1, receiptRows.length, receiptRows[0].length).setValues(receiptRows);
    rebuildGlobalPending();
    sendNotification(`Stock Received - ${data.shop}`, emailHtml + buildPendingEmailTable(data.shop));
    logSystemActivity(data.shop, 'submitReceipt', `Items: ${data.items.length}`, 'Success');
    return { success: true, message: '✅ Receipt submitted successfully.' };
  } catch (err) { return { success: false, message: `Error: ${err.message}` }; }
}
