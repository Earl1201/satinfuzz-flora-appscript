// ============================================================
// SATINFUZZ FLORA - Enhanced Order Web App
// Version 2.0 — All fixes & improvements applied
// ============================================================

var FACEBOOK_URL = "https://www.facebook.com/profile.php?id=61583040819959";
var GALLERY_URL  = "https://drive.google.com/drive/folders/1KBNWIKcsHDR6FGiANssrY1NlL8aPO6Ig?usp=sharing";

var ORDER_STATUSES = [
  "New","Confirmed","Pending Down Payment",
  "In Progress","Ready","Pending Full Payment","Paid - In Progress","Paid - Ready",
  "Delivered","Cancelled"
];

// ============================================================
// HELPER: Get sheet safely — improved exact matching
// Prioritizes exact name match (ignoring emoji), then startsWith, then contains
// ============================================================
function getSheetSafe(keyword) {
  var sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  var keyClean = keyword.toLowerCase().replace(/[^\w\s]/g, '').trim();

  // Pass 1: Exact match (stripping emoji/special chars)
  for (var i = 0; i < sheets.length; i++) {
    var nameClean = sheets[i].getName().toLowerCase().replace(/[^\w\s]/g, '').trim();
    if (nameClean === keyClean) return sheets[i];
  }
  // Pass 2: One starts with the other
  for (var i = 0; i < sheets.length; i++) {
    var nameClean = sheets[i].getName().toLowerCase().replace(/[^\w\s]/g, '').trim();
    if (nameClean.indexOf(keyClean) === 0 || keyClean.indexOf(nameClean) === 0) return sheets[i];
  }
  // Pass 3: Contains (original fallback)
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().toLowerCase().indexOf(keyword.toLowerCase()) !== -1) return sheets[i];
  }
  return null;
}

// ============================================================
// HELPER: Get notification email addresses from Settings sheet
// Falls back to hardcoded owner email if not configured
// ============================================================
function getNotificationEmails() {
  var sheet = getSheetSafe("Settings");
  var defaultEmail = "earlbrianbaclohan1201@gmail.com";
  if (!sheet) return defaultEmail;
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === "Notification Emails") {
      var emails = String(data[i][1]).trim();
      return emails || defaultEmail;
    }
  }
  return defaultEmail;
}

// ============================================================
// HELPER: Get feedback upload folder ID from Settings sheet
// Falls back to hardcoded ID if not configured
// ============================================================
function getFeedbackFolderId() {
  var sheet = getSheetSafe("Settings");
  var defaultId = "150ixcupdlM61NHGS9ZjGgAAMjJOkVuSp";
  if (!sheet) return defaultId;
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === "Feedback Image Folder ID") {
      var folderId = String(data[i][1]).trim();
      return folderId || defaultId;
    }
  }
  return defaultId;
}

// ============================================================
// PAGE ROUTING
// ============================================================
function doGet(e) {
  try {
    var page = (e && e.parameter && e.parameter.page) ? e.parameter.page : "order";
    if (page === "admin") {
      return HtmlService.createTemplateFromFile('Admin').evaluate()
        .setTitle("SatinFuzz Flora — Admin Dashboard")
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    if (page === "feedback") {
      return HtmlService.createHtmlOutputFromFile('Feedback')
        .setTitle("SatinFuzz Flora — Feedback")
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle("SatinFuzz Flora — Order Form")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    return HtmlService.createHtmlOutput("Error: " + err.message);
  }
}

// ============================================================
// INVENTORY MANAGEMENT
// ============================================================
function updateInventoryLevel(itemName, field, newValue) {
  var sheet = getSheetSafe("Materials");
  if (!sheet) return "Sheet not found";
  var data = sheet.getDataRange().getValues();
  var colIndex = (field === "stock") ? 6 : 7;
  for (var i = 4; i < data.length; i++) {
    if (data[i][0] === itemName) {
      sheet.getRange(i + 1, colIndex).setValue(newValue);
      checkLowStockAlert(itemName, Number(newValue), Number(data[i][6] || 0));
      return "Success";
    }
  }
  return "Item not found";
}

// ============================================================
// AUTO STOCK DEDUCTION — deducts materials when order is placed
// Uses the "Product Materials Mapping" sheet if it exists
// Mapping columns: Product Name | Material Name | Qty Per Unit
// ============================================================
function deductInventoryForOrder(orderItems) {
  var mappingSheet = getSheetSafe("Product Materials Mapping");
  if (!mappingSheet) return; // No mapping configured — skip silently

  var matSheet = getSheetSafe("Materials");
  if (!matSheet) return;

  var mappingData = mappingSheet.getDataRange().getValues();
  var matData = matSheet.getDataRange().getValues();

  // Build mapping: { productName: [{materialName, qtyPerUnit}] }
  var mapping = {};
  for (var m = 1; m < mappingData.length; m++) {
    var prodName = String(mappingData[m][0]).trim().toLowerCase();
    var matName  = String(mappingData[m][1]).trim();
    var qtyPer   = Number(mappingData[m][2]) || 1;
    if (!prodName || !matName) continue;
    if (!mapping[prodName]) mapping[prodName] = [];
    mapping[prodName].push({ materialName: matName, qtyPerUnit: qtyPer });
  }

  var lowStockItems = [];

  // For each ordered item, find mappings and deduct
  orderItems.forEach(function(item) {
    var itemNameLow = String(item.name).trim().toLowerCase();
    var orderedQty = Number(item.qty) || 1;
    var mappedMats = mapping[itemNameLow];
    if (!mappedMats) return;

    mappedMats.forEach(function(mm) {
      // Find the material row in Materials sheet
      for (var r = 4; r < matData.length; r++) {
        if (String(matData[r][0]).trim() === mm.materialName) {
          var currentStock = Number(matData[r][5]) || 0;
          var newStock = Math.max(0, currentStock - (orderedQty * mm.qtyPerUnit));
          var lowLimit = Number(matData[r][6]) || 0;
          matSheet.getRange(r + 1, 6).setValue(newStock);
          matData[r][5] = newStock; // Update local cache
          if (newStock <= lowLimit) {
            lowStockItems.push({ name: mm.materialName, stock: newStock, limit: lowLimit });
          }
          break;
        }
      }
    });
  });

  // Send low stock alert if any items are low
  if (lowStockItems.length > 0) {
    sendLowStockAlert(lowStockItems);
  }
}

// ============================================================
// LOW STOCK EMAIL ALERT
// ============================================================
function sendLowStockAlert(lowItems) {
  var emails = getNotificationEmails();
  var subject = "⚠️ SatinFuzz Flora — Low Stock Alert!";
  var body = "<h2 style='color:#e74c3c;'>⚠️ Low Stock Warning</h2>" +
    "<p>The following materials are at or below their low stock limit:</p><ul>";
  lowItems.forEach(function(item) {
    body += "<li><b>" + item.name + "</b> — Current: " + item.stock + " / Limit: " + item.limit + "</li>";
  });
  body += "</ul><p>Please restock soon to avoid delays!</p>" +
    "<p style='color:#f0a3b6;'>— SatinFuzz Flora System 🌸</p>";
  try {
    MailApp.sendEmail({ to: emails, subject: subject, htmlBody: body });
  } catch(e) {
    Logger.log("Low stock email failed: " + e.message);
  }
}

// ============================================================
// Check low stock for a single item (called on manual update)
// ============================================================
function checkLowStockAlert(itemName, currentStock, lowLimit) {
  if (currentStock <= lowLimit) {
    sendLowStockAlert([{ name: itemName, stock: currentStock, limit: lowLimit }]);
  }
}

// ============================================================
// SECURITY
// ============================================================
function verifyAdminPassword(password) {
  var sheet = getSheetSafe("Settings");
  if (!sheet) return password === "earialyn123";
  var data = sheet.getDataRange().getValues();
  var storedPass = "earialyn123";
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === "Admin Password") { storedPass = data[i][1]; break; }
  }
  return password === storedPass;
}

function updateAdminPassword(newPassword) {
  var sheet = getSheetSafe("Settings");
  var data = sheet.getDataRange().getValues();
  var found = false;
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === "Admin Password") { sheet.getRange(i + 1, 2).setValue(newPassword); found = true; break; }
  }
  if (!found) sheet.appendRow(["Admin Password", newPassword]);
  return "Password successfully updated!";
}

// ============================================================
// DASHBOARD DATA — fixed duplicate pending receivables logic
// ============================================================
function getDashboardData() {
  var orderSheet = getSheetSafe("Customer Orders");
  var orders = [];
  var stats = { activeOrders: 0, totalRevenue: 0, pendingReceivables: 0 };

  if (orderSheet) {
    var orderData = orderSheet.getDataRange().getValues();
    for (var i = 1; i < orderData.length; i++) {
      var row = orderData[i];
      if (!row[0] || row[0] === "ORDER #") continue;
      var totalPrice  = parseFloat(row[7]) || 0;
      var downPayment = parseFloat(row[8]) || 0;
      var status      = String(row[10]);

      if (status !== "Cancelled" && status !== "Delivered") stats.activeOrders++;
      if (status === "Delivered") stats.totalRevenue += totalPrice;

      // FIXED: removed duplicate "Paid - Ready" / "Paid - In Progress" conditions
      if (status === "Pending Full Payment" || status === "In Progress" ||
          status === "Ready" || status === "Paid - In Progress" || status === "Paid - Ready") {
        stats.pendingReceivables += (totalPrice - downPayment);
      }
      if (status === "Pending Down Payment" || status === "New" || status === "Confirmed") {
        stats.pendingReceivables += totalPrice;
      }

      var formattedDate = "";
      if (row[5]) {
        var d = new Date(row[5]);
        if (!isNaN(d.getTime())) {
          formattedDate = d.getFullYear() + "-" +
            ("0" + (d.getMonth() + 1)).slice(-2) + "-" +
            ("0" + d.getDate()).slice(-2);
        }
      }

      orders.push({
        id:                 String(row[0]),
        timestamp:          String(row[1] || ""),  // NEW: include timestamp
        customerName:       String(row[2]),
        contact:            String(row[3]),
        address:            String(row[4]),
        date:               formattedDate,
        items:              String(row[6]),
        totalPrice:         totalPrice,
        downPayment:        downPayment,
        status:             status,
        notes:              String(row[11] || ""),
        smsMessage:         String(row[12] || ""),
        addOns:             String(row[14] || ""),
        personalizedLetter: String(row[15] || "")
      });
    }
  }

  var matSheet = getSheetSafe("Materials");
  var materials = [];
  if (matSheet) {
    var matData = matSheet.getDataRange().getValues();
    for (var m = 4; m < matData.length; m++) {
      if (!matData[m][0] || matData[m][0] === "⏱ WAGE SETTINGS") break;
      materials.push({
        name:          String(matData[m][0]),
        unitCost:      matData[m][3],
        currentStock:  matData[m][5] || "0",
        lowStockLimit: matData[m][6] || "0"
      });
    }
  }
  return { orders: orders, stats: stats, materials: materials };
}

// ============================================================
// ORDER STATUS UPDATE + EMAIL NOTIFICATION ON CHANGE
// ============================================================
function updateCalendarOrderStatus(orderId, newStatus) {
  var sheet = getSheetSafe("Customer Orders");
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === orderId) {
      var oldStatus = String(data[i][10]);
      sheet.getRange(i + 1, 11).setValue(newStatus);

      // Send email notification on status change
      if (oldStatus !== newStatus) {
        sendStatusChangeEmail(orderId, String(data[i][2]), String(data[i][3]), oldStatus, newStatus);
      }
      return "Status saved successfully!";
    }
  }
  throw new Error("Order not found.");
}

// ============================================================
// EMAIL ON ORDER STATUS CHANGE
// ============================================================
function sendStatusChangeEmail(orderId, customerName, contact, oldStatus, newStatus) {
  var emails = getNotificationEmails();
  var subject = "🔄 Order Status Updated: " + orderId + " → " + newStatus;
  var body = "<h2 style='color:#689c76;'>🔄 Order Status Changed</h2>" +
    "<p><b>Order:</b> " + orderId + "</p>" +
    "<p><b>Customer:</b> " + customerName + " (" + contact + ")</p>" +
    "<p><b>Old Status:</b> " + oldStatus + "</p>" +
    "<p><b>New Status:</b> <span style='color:#689c76;font-weight:bold;'>" + newStatus + "</span></p>" +
    "<p style='color:#f0a3b6;'>— SatinFuzz Flora System 🌸</p>";
  try {
    MailApp.sendEmail({ to: emails, subject: subject, htmlBody: body });
  } catch(e) {
    Logger.log("Status change email failed: " + e.message);
  }
}

// ============================================================
// DAILY EMAIL REMINDERS
// ============================================================
function activateDailyEmail() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'sendDailyOrderReminders') ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('sendDailyOrderReminders').timeBased().atHour(8).everyDays(1).create();
  return "Daily 8:00 AM email reminder successfully activated!";
}

function sendDailyOrderReminders() {
  var sheet = getSheetSafe("Customer Orders");
  if (!sheet) return;
  var data = sheet.getDataRange().getValues();
  var todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  var dueOrders = [];
  for (var i = 1; i < data.length; i++) {
    var status = data[i][10];
    if (status === "Delivered" || status === "Cancelled") continue;
    if (data[i][5]) {
      var orderDateStr = Utilities.formatDate(new Date(data[i][5]), Session.getScriptTimeZone(), "yyyy-MM-dd");
      if (orderDateStr === todayStr) {
        dueOrders.push({ orderNum: data[i][0], name: data[i][2], contact: data[i][3], items: data[i][6] });
      }
    }
  }
  if (dueOrders.length > 0) {
    var emails = getNotificationEmails();
    var subject = "🌸 SatinFuzz Flora - Orders Due Today!";
    var body = "<h2 style='color:#689c76;'>🌸 Good Morning!</h2><p>Orders due today (" + todayStr + "):</p><ul>";
    dueOrders.forEach(function(o) {
      body += "<li><b>" + o.orderNum + "</b> - " + o.name + " (" + o.contact + ")<br><i>" + o.items + "</i></li>";
    });
    body += "</ul><p style='color:#f0a3b6;font-weight:bold;'>Happy crafting! ✨<br>— SatinFuzz Flora System</p>";
    MailApp.sendEmail({ to: emails, subject: subject, htmlBody: body });
  }
}

// ============================================================
// ORDER TRACKING
// ============================================================
function getOrderStatus(num) {
  var ws = getSheetSafe("Customer Orders");
  if (!ws) return null;
  var data = ws.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).toUpperCase().trim() === String(num).toUpperCase().trim()) return data[i][10];
  }
  return null;
}

// ============================================================
// FEEDBACK HEARTS
// ============================================================
function addHeart(fbId) {
  var ws = getSheetSafe("Feedback");
  if (!ws) return { success: false };
  var data = ws.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(fbId)) {
      var currentHearts = Number(data[i][10]) || 0;
      ws.getRange(i + 1, 11).setValue(currentHearts + 1);
      return { success: true, newHearts: currentHearts + 1 };
    }
  }
  return { success: false };
}

// ============================================================
// PRODUCTS
// ============================================================
function getProducts() {
  var ws = getSheetSafe("Products & Prices");
  if (!ws) return [];
  var data = ws.getDataRange().getValues();
  var out = [];
  var emojiMap = {
    "bouquet": "💐", "individual flower": "🌸", "individual": "🌸",
    "garlands": "🌿", "garland": "🌿", "wreath": "🍃", "wreaths": "🍃",
    "custom": "✨", "special": "⭐", "stems": "🌷", "stem": "🌷",
    "fuzzy wire": "➰", "ribbon": "🎀"
  };
  for (var i = 1; i < data.length; i++) {
    var name       = String(data[i][1] || "").trim();
    var cat        = String(data[i][2] || "Other").trim();
    var desc       = String(data[i][3] || "").trim();
    var priceVal   = data[i][4];
    var price      = (typeof priceVal === 'number') ? priceVal : Number(String(priceVal).replace(/[^\d.-]/g, '')) || 0;
    var avail      = String(data[i][5] || "").toUpperCase().trim();
    var img1       = String(data[i][6] || "").trim();
    var costVal    = data[i][7];
    var cost       = (typeof costVal === 'number') ? costVal : Number(String(costVal).replace(/[^\d.-]/g, '')) || 0;
    var bestseller = String(data[i][8] || "").toUpperCase().trim() === "YES";
    var img2       = String(data[i][9]  || "").trim();
    var img3       = String(data[i][10] || "").trim();
    var img4       = String(data[i][11] || "").trim();
    var img5       = String(data[i][12] || "").trim();
    var img6       = String(data[i][13] || "").trim();
    var images = [];
    if (img1) images.push(img1);
    if (img2) images.push(img2);
    if (img3) images.push(img3);
    if (img4) images.push(img4);
    if (img5) images.push(img5);
    if (img6) images.push(img6);
    if (!name || price <= 0 || avail !== "YES") continue;
    var catLow = cat.toLowerCase();
    if (catLow === "add-on" || catLow === "addon" || catLow === "add-ons") continue;
    var emoji = "🌸";
    for (var key in emojiMap) {
      if (catLow.indexOf(key) >= 0) { emoji = emojiMap[key]; break; }
    }
    out.push({
      name: name, category: cat, desc: desc, price: price,
      imageUrl: img1, images: images, emoji: emoji, cost: cost, bestseller: bestseller
    });
  }
  return out;
}

// ============================================================
// ADD-ONS
// ============================================================
function getAddOns() {
  var sheet = getSheetSafe("Add-On");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < data.length; i++) {
    var name  = String(data[i][0] || "").trim();
    var price = Number(data[i][1]) || 0;
    var avail = String(data[i][2] || "").toUpperCase().trim();
    if (!name) continue;
    if (avail !== "YES") continue;
    out.push({ name: name, price: price });
  }
  return out;
}

function setupAddOnSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var existing = getSheetSafe("Add-On");
  if (existing) {
    try { SpreadsheetApp.getUi().alert("✅ Add-On sheet already exists! Edit it directly in Google Sheets."); } catch(e) {}
    return;
  }
  var sheet = ss.insertSheet("🎁 Add-On");
  sheet.getRange(1, 1, 1, 3).setValues([["ADD-ON ITEM", "PRICE (₱)", "AVAILABLE? (YES/NO)"]])
    .setBackground("#2D6A4F").setFontColor("#FFFFFF").setFontWeight("bold")
    .setHorizontalAlignment("center");
  var sampleData = [
    ["Ribbon Wrap",         30, "YES"],
    ["Gift Box",            50, "YES"],
    ["Personalized Card",   25, "YES"],
    ["Extra Greenery",      20, "YES"],
    ["Floral Foam Base",    40, "NO"]
  ];
  sheet.getRange(2, 1, sampleData.length, 3).setValues(sampleData);
  sheet.getRange(2, 2, sampleData.length, 1).setNumberFormat("₱#,##0.00");
  sheet.getRange(2, 3, 200, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(["YES","NO"], true).build()
  );
  [200, 130, 180].forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
  sheet.setFrozenRows(1);
  try { SpreadsheetApp.getUi().alert("✅ Add-On sheet created! You can now add/edit add-on items."); } catch(e) {}
}

// ============================================================
// APPROVED FEEDBACKS (for display on website)
// ============================================================
function getApprovedFeedbacks() {
  var ws = getSheetSafe("Feedback");
  if (!ws) return [];
  var data = ws.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    if (String(data[i][7] || "").trim().toLowerCase() !== "approved") continue;
    var anon   = String(data[i][8] || "").toLowerCase() === "yes";
    var rawUrl = String(data[i][9] || "").trim();
    var fastUrl = rawUrl;
    var match = rawUrl.match(/id=([a-zA-Z0-9_-]+)/);
    if (match && match[1]) fastUrl = "https://lh3.googleusercontent.com/d/" + match[1];
    out.push({
      id:        String(data[i][0]),
      timestamp: String(data[i][1]),
      name:      anon ? "Anonymous" : String(data[i][2] || "Anonymous"),
      orderNum:  String(data[i][3] || ""),
      stars:     Number(data[i][4]) || 5,
      title:     String(data[i][5] || ""),
      review:    String(data[i][6] || ""),
      imageUrl:  fastUrl,
      hearts:    Number(data[i][10] || 0)
    });
  }
  return out;
}

// ============================================================
// SUBMIT ORDER — FIXED: add-on cost logic + auto stock deduction
// ============================================================
function submitOrder(d) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var os = ss.getSheetByName("Customer Orders");
    if (!os) os = getSheetSafe("Customer Orders");
    if (!os) throw new Error("Could not find the Customer Orders sheet.");

    var tz = Session.getScriptTimeZone();
    var ts = Utilities.formatDate(new Date(), tz, "MMMM dd, yyyy - hh:mm a");
    var dt = d.date ? Utilities.formatDate(new Date(d.date), tz, "MMMM dd, yyyy") : "";
    var num = "ORD-" + String(os.getLastRow()).padStart(4, "0");

    var items = d.items.map(function(i) {
      return "• " + i.qty + "x " + i.name + " (₱" + (Number(i.price) * Number(i.qty)).toFixed(2) + ")";
    }).join("\n");

    var cats = [], hasCustom = false;
    d.items.forEach(function(i) {
      if (cats.indexOf(i.category) < 0) cats.push(i.category);
      if (i.category === "Custom") hasCustom = true;
    });

    // Calculate product totals
    var total     = d.items.reduce(function(s, i) { return s + Number(i.price) * Number(i.qty); }, 0);
    var totalCost = d.items.reduce(function(s, i) { return s + Number(i.cost || 0) * Number(i.qty); }, 0);

    // FIX: Add-ons are REVENUE only — not counted as cost (profit margin on add-ons)
    var addOnSummary = "";
    if (d.addOns && d.addOns.length > 0) {
      addOnSummary = d.addOns.map(function(a) {
        return "• " + a.name + " (₱" + Number(a.price).toFixed(2) + ")";
      }).join("\n");

      d.addOns.forEach(function(a) {
        total += Number(a.price) || 0;  // Revenue
        // NOT added to totalCost — add-ons are pure profit
      });
    }

    var downPayment = total * 0.5;

    var smsTotal = hasCustom ? "To Be Discussed via Facebook" : "₱" + total.toFixed(2);
    var smsDp    = hasCustom ? "To Be Discussed via Facebook" : "₱" + downPayment.toFixed(2);

    var addOnLine = "";
    if (d.addOns && d.addOns.length > 0) {
      addOnLine = "\n🎁 Add-Ons:\n" + d.addOns.map(function(a) {
        return "• " + a.name + " (+₱" + Number(a.price).toFixed(2) + ")";
      }).join("\n") + "\n";
    }

    var smsMsg =
      "🌸 SatinFuzz Flora 🌸\nGood day, " + d.name + "! ✨\n\n" +
      "Salamat sa imong order! We are happy to let you know that we have received it successfully. 🎉\n\n" +
      "🛒 Here are your order details:\n" + items + addOnLine + "\n" +
      "💰 Total Amount: " + smsTotal + "\n" +
      "💳 Minimum Down Payment (50%): " + smsDp + "\n\n" +
      "To confirm your order, please send your down payment first.\n\n" +
      "⚠ Important Reminder:\nIf we do not hear from you within 3 days, your order will be automatically cancelled.\n\n" +
      "🎓 For Students:\nIf you are a student and cannot pay the down payment within 3 days, please reach out to us on Facebook so we can discuss a payment schedule.\n\n" +
      "📸 Order Confirmation Screenshot:\nIf you have a screenshot, please send it via Facebook Messenger. Kung wala, okay ra!\n\n" +
      "🛑 No need to reply to this text! Just click the link below:\n" +
      "👉 " + FACEBOOK_URL + "\n\n" +
      "Thank you and we look forward to serving you! 💕\n— SatinFuzz Flora Team";

    os.appendRow([
      num, ts, d.name, d.contact, d.address, dt, items,
      total, downPayment, cats.join(", "), "New", d.notes || "",
      smsMsg, "⏳ Not Sent",
      addOnSummary,
      d.personalizedLetter || ""
    ]);
    var r = os.getLastRow();
    if (r > 1) {
      os.getRange(r, 1, 1, 16).setBackground("#D8F3DC");
      os.getRange(r, 7).setWrap(true);
      os.getRange(r, 13).setWrap(true);
      if (addOnSummary) os.getRange(r, 15).setWrap(true);
      if (d.personalizedLetter) os.getRange(r, 16).setWrap(true);
    }

    // Financial Tracker — FIXED: add-on revenue counted as profit, not cost
    var addOnRevenue = 0;
    if (d.addOns && d.addOns.length > 0) {
      d.addOns.forEach(function(a) { addOnRevenue += Number(a.price) || 0; });
    }
    var finRev  = hasCustom ? "" : total;
    var finCost = hasCustom ? "" : totalCost;
    var finProf = hasCustom ? "" : (total - totalCost); // Includes add-on profit automatically
    var fsSheet = getSheetSafe("Financial Tracker");
    if (fsSheet) fsSheet.appendRow([num, ts, d.name, hasCustom ? "Custom" : "Standard", finRev, finCost, finProf]);

    // AUTO STOCK DEDUCTION
    try {
      deductInventoryForOrder(d.items);
    } catch(stockErr) {
      Logger.log("Stock deduction warning: " + stockErr.message);
    }

    // Email notification to owner
    var emails = getNotificationEmails();
    MailApp.sendEmail(emails,
      "🌸 New Order: " + num + " — " + d.name,
      "ORDER #: " + num + "\nCUSTOMER: " + d.name + "\nCONTACT: " + d.contact +
      "\nTOTAL: ₱" + total.toFixed(2) + "\n\nView: " + ss.getUrl()
    );
    return { success: true, orderNum: num };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

// ============================================================
// SUBMIT FEEDBACK — with server-side validation & duplicate prevention
// ============================================================
function submitFeedback(d) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var ws = ss.getSheetByName("💬 Feedback");
    if (!ws) ws = getSheetSafe("Feedback");
    if (!ws) {
      ws = ss.insertSheet("💬 Feedback");
      ws.appendRow(["FEEDBACK ID","TIMESTAMP","CUSTOMER NAME","ORDER #","STARS","TITLE","REVIEW","STATUS","ANONYMOUS?","IMAGE URL","HEARTS"]);
      ws.getRange(1,1,1,11).setBackground("#2D6A4F").setFontColor("#FFFFFF").setFontWeight("bold");
      ws.setFrozenRows(1);
    }

    // SERVER-SIDE: Duplicate submission prevention (same name + order# in last 24h)
    var existingData = ws.getDataRange().getValues();
    var now = new Date();
    for (var chk = 1; chk < existingData.length; chk++) {
      var existName = String(existingData[chk][2] || "").trim().toLowerCase();
      var existOrder = String(existingData[chk][3] || "").trim().toLowerCase();
      var existTimestamp = existingData[chk][1];
      if (existName === String(d.name).trim().toLowerCase() &&
          existOrder === String(d.orderNum || "").trim().toLowerCase() &&
          existOrder !== "") {
        // Check if within 24 hours
        try {
          var existDate = new Date(existTimestamp);
          var hoursDiff = (now.getTime() - existDate.getTime()) / (1000 * 60 * 60);
          if (hoursDiff < 24) {
            return { success: false, error: "You already submitted feedback for this order recently. Please wait 24 hours before submitting again." };
          }
        } catch(dateErr) { /* ignore date parse errors */ }
      }
    }

    // SERVER-SIDE: File size validation (3MB limit)
    var uploadedImageUrl = "";
    if (d.imgData && d.imgName && d.imgMimeType) {
      var decodedBytes = Utilities.base64Decode(d.imgData);
      var fileSizeBytes = decodedBytes.length;
      if (fileSizeBytes > 3 * 1024 * 1024) {
        return { success: false, error: "Image file is too large (max 3MB). Please choose a smaller image." };
      }

      // Use configurable folder ID from Settings
      var folderId = getFeedbackFolderId();
      var folder = DriveApp.getFolderById(folderId);
      var blob = Utilities.newBlob(decodedBytes, d.imgMimeType, d.imgName);
      var file = folder.createFile(blob);
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}
      uploadedImageUrl = "https://lh3.googleusercontent.com/d/" + file.getId();
    }

    var ts  = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMMM dd, yyyy - hh:mm a");
    var lr  = ws.getLastRow();
    var id  = "FB-" + String(lr > 0 ? lr : 1).padStart(4, "0");
    ws.appendRow([id, ts, d.name, d.orderNum || "", Number(d.stars), d.title || "", d.review || "", "Pending", d.anonymous ? "Yes" : "No", uploadedImageUrl, 0]);
    var finalRow = ws.getLastRow();
    if (finalRow > 1) ws.getRange(finalRow, 1, 1, 11).setBackground("#FFF9C4");

    var emails = getNotificationEmails();
    MailApp.sendEmail(emails, "💬 New Feedback: " + id + " — " + "★".repeat(Number(d.stars)) + " (" + d.name + ")", "New feedback!\nFrom: " + d.name + "\nReview: " + d.review + "\n\nGo to Feedback sheet to APPROVE/REJECT.");
    return { success: true, fbId: id };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// ============================================================
// FINANCIAL SUMMARY — monthly/weekly aggregates
// ============================================================
function getFinancialSummary() {
  var fsSheet = getSheetSafe("Financial Tracker");
  if (!fsSheet) return { monthly: [], weekly: { revenue: 0, cost: 0, profit: 0, orders: 0 } };

  var data = fsSheet.getDataRange().getValues();
  var now = new Date();
  var weekAgo = new Date(now.getTime() - 7 * 24 * 60 * 60 * 1000);

  var monthlyMap = {};
  var weeklyStats = { revenue: 0, cost: 0, profit: 0, orders: 0 };

  for (var i = 1; i < data.length; i++) {
    var rev  = Number(data[i][4]) || 0;
    var cost = Number(data[i][5]) || 0;
    var prof = Number(data[i][6]) || 0;
    var tsStr = String(data[i][1] || "");

    // Parse timestamp for monthly grouping
    var rowDate;
    try { rowDate = new Date(tsStr); } catch(e) { continue; }
    if (isNaN(rowDate.getTime())) continue;

    // Monthly
    var monthKey = rowDate.getFullYear() + "-" + ("0" + (rowDate.getMonth() + 1)).slice(-2);
    if (!monthlyMap[monthKey]) monthlyMap[monthKey] = { month: monthKey, revenue: 0, cost: 0, profit: 0, orders: 0 };
    monthlyMap[monthKey].revenue += rev;
    monthlyMap[monthKey].cost += cost;
    monthlyMap[monthKey].profit += prof;
    monthlyMap[monthKey].orders++;

    // Weekly (last 7 days)
    if (rowDate >= weekAgo) {
      weeklyStats.revenue += rev;
      weeklyStats.cost += cost;
      weeklyStats.profit += prof;
      weeklyStats.orders++;
    }
  }

  // Convert monthly map to sorted array
  var monthlyArr = Object.keys(monthlyMap).sort().reverse().map(function(k) { return monthlyMap[k]; });

  return { monthly: monthlyArr, weekly: weeklyStats };
}

// ============================================================
// SETUP — enhanced with new sheets and settings
// ============================================================
function setupWebApp() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var os = ss.getSheetByName("📋 Customer Orders");
  if (!os) os = getSheetSafe("Customer Orders");
  if (!os) os = ss.insertSheet("📋 Customer Orders");

  os.getRange(1,1,1,16).setValues([[
    "ORDER #","TIMESTAMP","CUSTOMER NAME","CONTACT NUMBER","DELIVERY ADDRESS",
    "PREFERRED DATE","ITEMS ORDERED","TOTAL PRICE (₱)","DOWN PAYMENT (50%)",
    "CATEGORIES","ORDER STATUS","NOTES","SMS MESSAGE","SMS STATUS", "ADD-ONS", "PERSONALIZED LETTER"
  ]]).setBackground("#2D6A4F").setFontColor("#FFFFFF").setFontWeight("bold")
    .setFontSize(11).setHorizontalAlignment("center");
  os.setFrozenRows(1);
  os.getRange(2,10,500,1).clearDataValidations();
  os.getRange(2,11,500,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ORDER_STATUSES,true).build());
  os.getRange(2,14,500,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["⏳ Not Sent","✅ Sent"],true).build());
  os.getRange(2,8,500,1).setNumberFormat("₱#,##0.00");
  os.getRange(2,9,500,1).setNumberFormat("₱#,##0.00");
  os.getRange(2,7,500,1).setWrap(true);
  os.getRange(2,13,500,1).setWrap(true);
  [90,185,160,140,220,160,300,140,140,160,160,200,350,120,200,250].forEach(function(w,i){ os.setColumnWidth(i+1,w); });

  var fWs = getSheetSafe("Financial Tracker");
  if (!fWs) {
    fWs = ss.insertSheet("📈 Financial Tracker");
    fWs.getRange(1,1,1,7).setValues([["ORDER #","TIMESTAMP","CUSTOMER NAME","ORDER TYPE","TOTAL REVENUE (₱)","TOTAL COST (₱)","NET PROFIT (₱)"]])
      .setBackground("#2D6A4F").setFontColor("#FFFFFF").setFontWeight("bold").setHorizontalAlignment("center");
    fWs.setFrozenRows(1);
    fWs.getRange(2,5,500,3).setNumberFormat("₱#,##0.00");
    [100,185,180,120,160,160,160].forEach(function(w,i){ fWs.setColumnWidth(i+1,w); });
  }

  var pWs = getSheetSafe("Products & Prices");
  if (pWs) {
    if (pWs.getRange(1,8).getValue() === "") pWs.getRange(1,8).setValue("COST TO MAKE (₱)").setBackground("#2D6A4F").setFontColor("#FFFFFF").setFontWeight("bold");
    if (pWs.getRange(1,9).getValue() === "") pWs.getRange(1,9).setValue("BESTSELLER? (YES/NO)").setBackground("#2D6A4F").setFontColor("#FFFFFF").setFontWeight("bold");
    pWs.getRange(2,8,500,1).setNumberFormat("₱#,##0.00");
    pWs.getRange(2,9,500,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["YES","NO"],true).build());
  }

  var fbWs = getSheetSafe("Feedback");
  if (fbWs && fbWs.getRange(1,11).getValue() === "") {
    fbWs.getRange(1,11).setValue("HEARTS").setBackground("#2D6A4F").setFontColor("#FFFFFF").setFontWeight("bold");
  }

  // Ensure Settings sheet has notification config rows
  var settingsSheet = getSheetSafe("Settings");
  if (settingsSheet) {
    var settingsData = settingsSheet.getDataRange().getValues();
    var hasEmails = false, hasFolderId = false;
    for (var s = 0; s < settingsData.length; s++) {
      if (String(settingsData[s][0]).trim() === "Notification Emails") hasEmails = true;
      if (String(settingsData[s][0]).trim() === "Feedback Image Folder ID") hasFolderId = true;
    }
    if (!hasEmails) settingsSheet.appendRow(["Notification Emails", "earlbrianbaclohan1201@gmail.com, nielynmartinez@gmail.com"]);
    if (!hasFolderId) settingsSheet.appendRow(["Feedback Image Folder ID", "150ixcupdlM61NHGS9ZjGgAAMjJOkVuSp"]);
  }

  // Create Product Materials Mapping sheet if not exists
  setupProductMaterialMapping();

  syncProductsFromSummary_();

  try {
    SpreadsheetApp.getUi().createMenu("🌸 Flower System")
      .addItem("🔄 Sync Products from Summary", "syncProductsFromSummary_")
      .addItem("🎁 Create Add-On Sheet", "setupAddOnSheet")
      .addItem("🗺 Create Product-Material Mapping", "setupProductMaterialMapping")
      .addItem("🚀 Upgrade System", "upgradeSystem")
      .addSeparator()
      .addItem("⚙ Run Full Setup Again", "setupWebApp")
      .addToUi();
  } catch(e) {}
}

// ============================================================
// PRODUCT-MATERIAL MAPPING SHEET (for auto stock deduction)
// ============================================================
function setupProductMaterialMapping() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var existing = getSheetSafe("Product Materials Mapping");
  if (existing) return; // Already exists

  var sheet = ss.insertSheet("🗺 Product Materials Mapping");
  sheet.getRange(1, 1, 1, 3).setValues([["PRODUCT NAME (exact)", "MATERIAL NAME (exact)", "QTY PER UNIT"]])
    .setBackground("#2D6A4F").setFontColor("#FFFFFF").setFontWeight("bold")
    .setHorizontalAlignment("center");
  // Sample row to show format
  sheet.getRange(2, 1, 1, 3).setValues([["(example) Rose Bouquet", "(example) Satin Ribbon", "3"]]);
  sheet.getRange(2, 1, 1, 3).setFontColor("#999999").setFontStyle("italic");
  [250, 250, 120].forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
  sheet.setFrozenRows(1);

  try {
    SpreadsheetApp.getUi().alert(
      "✅ Product Materials Mapping sheet created!\n\n" +
      "How to use:\n" +
      "• Column A: Enter the exact product name (as shown in your Products sheet)\n" +
      "• Column B: Enter the exact material name (as shown in your Materials sheet)\n" +
      "• Column C: Quantity of that material used per unit of the product\n\n" +
      "When a customer places an order, stock will auto-deduct based on this mapping."
    );
  } catch(e) {}
}

function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu("🌸 Flower System")
      .addItem("🔄 Sync Products from Summary", "syncProductsFromSummary_")
      .addItem("🎁 Create Add-On Sheet", "setupAddOnSheet")
      .addItem("🗺 Create Product-Material Mapping", "setupProductMaterialMapping")
      .addItem("🚀 Upgrade System", "upgradeSystem")
      .addSeparator()
      .addItem("⚙ Run Full Setup Again", "setupWebApp")
      .addToUi();
  } catch(e) {}
}

function syncProductsFromSummary_() {
  var sumWs = getSheetSafe("Summary");
  var proWs = getSheetSafe("Products & Prices");
  if (!sumWs || !proWs) return;
  var sData = sumWs.getRange(5,2,100,6).getValues();
  var pData = proWs.getDataRange().getValues();
  var exist = {};
  for (var i = 1; i < pData.length; i++) {
    var nm = String(pData[i][1]).trim();
    if (nm) exist[nm] = {
      avail: String(pData[i][5]).trim(), img: String(pData[i][6]||"").trim(),
      cost: Number(pData[i][7]||0), bestseller: String(pData[i][8]||"").trim(),
      img2: String(pData[i][9]||"").trim(),  img3: String(pData[i][10]||"").trim(),
      img4: String(pData[i][11]||"").trim(), img5: String(pData[i][12]||"").trim(),
      img6: String(pData[i][13]||"").trim()
    };
  }
  var last = proWs.getLastRow();
  if (last > 1) proWs.getRange(2,1,last-1,14).clearContent();
  var row = 2;
  for (var j = 0; j < sData.length; j++) {
    var name  = String(sData[j][0]).trim();
    var price = sData[j][4];
    var cat   = String(sData[j][5]).trim();
    if (!name || !price || isNaN(Number(price)) || Number(price) <= 0) continue;
    var prev  = exist[name] || {};
    var avail = (prev.avail === "YES" || prev.avail === "NO") ? prev.avail : "YES";
    proWs.getRange(row,1,1,14).setValues([[
      "F"+String(row-1).padStart(3,"0"), name, cat, "", Number(price), avail,
      prev.img||"", prev.cost||0, prev.bestseller||"",
      prev.img2||"", prev.img3||"", prev.img4||"", prev.img5||"", prev.img6||""
    ]]);
    row++;
  }
  if (row > 2) {
    proWs.getRange(2,5,row-2,1).setNumberFormat("₱#,##0.00");
    proWs.getRange(2,6,row-2,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["YES","NO"],true).build());
    proWs.getRange(2,8,row-2,1).setNumberFormat("₱#,##0.00");
    proWs.getRange(2,9,row-2,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["YES","NO"],true).build());
  }
}

function upgradeSystem() { setupWebApp(); }

// ============================================================
// SHEET VIEWER DATA (for Admin dashboard)
// ============================================================
function getAllSheetsData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var result = {};
  var sheetNames = [
    "Customer Orders", "💬 Feedback", "Materials", "Flower Pricing",
    "🌸 Products & Prices", "🎁 Add-On", "Summary", "📈 Financial Tracker", "⚙ Settings"
  ];
  sheetNames.forEach(function(name) {
    var sheet = getSheetSafe(name);
    if (!sheet) return;
    var data = sheet.getDataRange().getValues();
    if (!data || data.length === 0) { result[name] = { headers: [], rows: [] }; return; }
    var headers = data[0].map(function(h) { return h !== null && h !== undefined ? String(h) : ""; });
    var rows = [];
    for (var i = 1; i < data.length; i++) {
      rows.push(data[i].map(function(cell) {
        if (cell === null || cell === undefined) return "";
        if (cell instanceof Date) {
          try { return Utilities.formatDate(cell, Session.getScriptTimeZone(), "yyyy-MM-dd"); } catch(e) { return String(cell); }
        }
        return String(cell);
      }));
    }
    result[name] = { headers: headers, rows: rows };
  });
  return result;
}

function saveSheetData(sheetName, newRows) {
  var sheet = getSheetSafe(sheetName);
  if (!sheet) throw new Error("Sheet not found: " + sheetName);
  var allData = sheet.getDataRange().getValues();
  var numCols = allData[0] ? allData[0].length : (newRows[0] ? newRows[0].length : 1);
  var lastRow = sheet.getLastRow();
  if (!newRows || newRows.length === 0) throw new Error("No data to save — operation cancelled to protect your data.");
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, numCols).clearContent();
  for (var i = 0; i < newRows.length; i++) {
    var row = newRows[i];
    if (!row || row.length === 0) continue;
    while (row.length < numCols) row.push("");
    row = row.slice(0, numCols);
    sheet.getRange(i + 2, 1, 1, numCols).setValues([row]);
  }
  return "Saved successfully!";
}

// ============================================================
// COLORS
// ============================================================
function getColors() {
  var sheet = getSheetSafe("Colors");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < data.length; i++) {
    var name  = String(data[i][0] || "").trim();
    var hex   = String(data[i][1] || "#cccccc").trim();
    var avail = String(data[i][2] || "").toUpperCase().trim();
    if (!name) continue;
    if (avail !== "YES") continue;
    out.push({ name: name, hex: hex, available: true });
  }
  return out;
}

function setupColorsSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var existing = getSheetSafe("Colors");
  if (existing) {
    try { SpreadsheetApp.getUi().alert("Colors sheet already exists!"); } catch(e) {}
    return;
  }
  var sheet = ss.insertSheet("🎨 Colors");
  sheet.getRange(1,1,1,3).setValues([["COLOR NAME","HEX CODE","AVAILABLE? (YES/NO)"]])
    .setBackground("#f0a3b6").setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
  var colors = [
    ["Pink","#f4a7b9","YES"],["Red","#e74c3c","YES"],["White","#ffffff","YES"],
    ["Purple","#9b59b6","YES"],["Blue","#3498db","YES"],["Yellow","#f1c40f","YES"],
    ["Orange","#e67e22","YES"],["Green","#2ecc71","YES"],["Peach","#ffcba4","YES"],
    ["Lavender","#e6d5f7","YES"],["Maroon","#800000","YES"],["Sky Blue","#87ceeb","YES"]
  ];
  sheet.getRange(2,1,colors.length,3).setValues(colors);
  sheet.getRange(2,3,colors.length,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["YES","NO"],true).build());
  [140,120,180].forEach(function(w,i){ sheet.setColumnWidth(i+1,w); });
  sheet.setFrozenRows(1);
  try { SpreadsheetApp.getUi().alert("✅ Colors sheet created!"); } catch(e) {}
}

// ============================================================
// NEW FUNCTIONS — Add to END of existing Code.gs
// DO NOT replace existing code — just append these
// ============================================================


// ============================================================
// FEATURE 2: ORDER TRACKING DETAIL — returns full order info
// ============================================================
function getOrderDetails(num) {
  var ws = getSheetSafe("Customer Orders");
  if (!ws) return null;
  var data = ws.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).toUpperCase().trim() === String(num).toUpperCase().trim()) {
      var formattedDate = "";
      if (data[i][5]) {
        var d = new Date(data[i][5]);
        if (!isNaN(d.getTime())) {
          formattedDate = Utilities.formatDate(d, Session.getScriptTimeZone(), "MMMM dd, yyyy");
        }
      }
      return {
        id: String(data[i][0]),
        timestamp: String(data[i][1] || ""),
        customerName: String(data[i][2]),
        contact: String(data[i][3]),
        date: formattedDate,
        items: String(data[i][6]),
        totalPrice: parseFloat(data[i][7]) || 0,
        downPayment: parseFloat(data[i][8]) || 0,
        status: String(data[i][10]),
        addOns: String(data[i][14] || ""),
        notes: String(data[i][11] || "")
      };
    }
  }
  return null;
}


// ============================================================
// FEATURE 4: STOCK AVAILABILITY — adds stock info to products
// Call this instead of getProducts() from the frontend
// ============================================================
function getProductsWithStock() {
  var products = getProducts(); // existing function
  
  // Get material mapping
  var mappingSheet = getSheetSafe("Product Materials Mapping");
  var matSheet = getSheetSafe("Materials");
  if (!mappingSheet || !matSheet) return products.map(function(p) { p.stockStatus = "available"; return p; });
  
  var mappingData = mappingSheet.getDataRange().getValues();
  var matData = matSheet.getDataRange().getValues();
  
  // Build material stock lookup
  var matStock = {};
  for (var m = 4; m < matData.length; m++) {
    var matName = String(matData[m][0]).trim();
    if (!matName || matName === "⏱ WAGE SETTINGS") break;
    matStock[matName] = {
      current: Number(matData[m][5]) || 0,
      limit: Number(matData[m][6]) || 0
    };
  }
  
  // Build product-to-materials mapping
  var prodMats = {};
  for (var p = 1; p < mappingData.length; p++) {
    var prodName = String(mappingData[p][0]).trim().toLowerCase();
    var matName2 = String(mappingData[p][1]).trim();
    var qtyPer = Number(mappingData[p][2]) || 1;
    if (!prodName || !matName2 || prodName.indexOf("(example)") >= 0) continue;
    if (!prodMats[prodName]) prodMats[prodName] = [];
    prodMats[prodName].push({ name: matName2, qtyPer: qtyPer });
  }
  
  // Check each product's stock status
  products.forEach(function(prod) {
    var pNameLow = prod.name.toLowerCase();
    var mats = prodMats[pNameLow];
    if (!mats || !mats.length) {
      prod.stockStatus = "available";
      return;
    }
    var canMake = Infinity;
    mats.forEach(function(mat) {
      var stock = matStock[mat.name];
      if (stock) {
        var possible = Math.floor(stock.current / mat.qtyPer);
        canMake = Math.min(canMake, possible);
      }
    });
    if (canMake <= 0) prod.stockStatus = "out_of_stock";
    else if (canMake <= 3) prod.stockStatus = "low_stock";
    else prod.stockStatus = "available";
  });
  
  return products;
}


// ============================================================
// FEATURE 5: POPULAR PRODUCTS — order frequency from orders
// ============================================================
function getPopularProducts() {
  var ws = getSheetSafe("Customer Orders");
  if (!ws) return [];
  var data = ws.getDataRange().getValues();
  var counts = {};
  
  for (var i = 1; i < data.length; i++) {
    var items = String(data[i][6] || "");
    var status = String(data[i][10] || "");
    if (status === "Cancelled") continue;
    
    var lines = items.split("\n");
    lines.forEach(function(line) {
      var match = line.match(/•\s*(\d+)x\s+(.+?)\s+\(₱/);
      if (match) {
        var qty = parseInt(match[1]) || 1;
        var name = match[2].trim();
        counts[name] = (counts[name] || 0) + qty;
      }
    });
  }
  
  // Sort by count, return top 6
  var sorted = Object.keys(counts).sort(function(a, b) { return counts[b] - counts[a]; });
  return sorted.slice(0, 6).map(function(name) {
    return { name: name, orderCount: counts[name] };
  });
}


// ============================================================
// FEATURE 6: DATE AVAILABILITY — order counts per date
// ============================================================
function getDateAvailability() {
  var ws = getSheetSafe("Customer Orders");
  if (!ws) return {};
  var data = ws.getDataRange().getValues();
  var dateCounts = {};
  
  for (var i = 1; i < data.length; i++) {
    var status = String(data[i][10] || "");
    if (status === "Cancelled" || status === "Delivered") continue;
    
    if (data[i][5]) {
      var d = new Date(data[i][5]);
      if (!isNaN(d.getTime())) {
        var key = d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2) + "-" + ("0" + d.getDate()).slice(-2);
        dateCounts[key] = (dateCounts[key] || 0) + 1;
      }
    }
  }
  
  return dateCounts;
}


// ============================================================
// FEATURE 10: BULK STATUS UPDATE
// ============================================================
function bulkUpdateStatus(orderIds, newStatus) {
  var sheet = getSheetSafe("Customer Orders");
  if (!sheet) throw new Error("Customer Orders sheet not found");
  var data = sheet.getDataRange().getValues();
  var updated = 0;
  
  for (var i = 1; i < data.length; i++) {
    var orderId = String(data[i][0]);
    if (orderIds.indexOf(orderId) >= 0) {
      var oldStatus = String(data[i][10]);
      if (oldStatus !== newStatus) {
        sheet.getRange(i + 1, 11).setValue(newStatus);
        // Send email notification for each
        try {
          sendStatusChangeEmail(orderId, String(data[i][2]), String(data[i][3]), oldStatus, newStatus);
        } catch(e) { /* continue on email error */ }
        updated++;
      }
    }
  }
  
  return "Successfully updated " + updated + " order(s) to '" + newStatus + "'";
}