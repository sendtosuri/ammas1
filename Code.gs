// ============================================================
// Amma's Kitchen - Google Apps Script Backend
// Deploy as: Web App > Execute as: Me > Who has access: Anyone
// ============================================================

var SHEET_ID = "1zO1w2AB6tUuzmSBpzVZJtB-nfqufrhB_R_plNVf60DI"; // Replace after creating your Google Sheet
var NOTIFY_EMAIL = "sendtohemasuri@gmail.com";
var ORDERS_SHEET = "Orders";
var LINE_ITEMS_SHEET = "Order Line Items";
var MENU_SHEET = "Menu";
var SECTIONS_SHEET = "Sections";

// ---- Response helper ----
// Note: Apps Script handles CORS automatically when deployed as "Anyone".
// setHeader() is NOT supported on TextOutput — this is the correct pattern.
function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doOptions(e) {
  return jsonResponse({});
}

function doGet(e) {
  var action = e.parameter.action;
  if (action === "getMenu")     return jsonResponse(getMenu());
  if (action === "getOrders")   return jsonResponse(getOrders());
  if (action === "getSections") return jsonResponse(getSections());
  return jsonResponse({ error: "Unknown action" });
}

function doPost(e) {
  // Customer page sends data as a URL-encoded form field called "data" (no-cors mode).
  // Admin page sends JSON via postData. Support both.
  var data;
  try {
    if (e.parameter && e.parameter.data) {
      data = JSON.parse(e.parameter.data);
    } else {
      data = JSON.parse(e.postData.contents);
    }
  } catch(err) {
    return jsonResponse({ error: "Could not parse request: " + err.message });
  }

  var action = data.action;
  if (action === "placeOrder")    return jsonResponse(placeOrder(data));
  if (action === "updateOrder")   return jsonResponse(updateOrder(data));
  if (action === "saveMenu")      return jsonResponse(saveMenu(data));
  if (action === "saveSections")  return jsonResponse(saveSections(data));
  return jsonResponse({ error: "Unknown action" });
}

// ---- Menu ----
function getMenu() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(MENU_SHEET);
  if (!sheet) return { items: [] };
  var data = sheet.getDataRange().getValues();
  var items = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][0]) {
      items.push({
        id: data[i][0],
        section: data[i][1],
        name: data[i][2],
        price: data[i][3],
        available: data[i][4],
        imageUrl: data[i][5] || ""
      });
    }
  }
  return { items: items };
}

function saveMenu(data) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(MENU_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(MENU_SHEET);
    sheet.appendRow(["ID", "Section", "Name", "Price", "Available", "ImageURL"]);
  }
  sheet.clearContents();
  sheet.appendRow(["ID", "Section", "Name", "Price", "Available", "ImageURL"]);
  var items = data.items;
  for (var i = 0; i < items.length; i++) {
    var it = items[i];
    sheet.appendRow([it.id, it.section, it.name, it.price, it.available, it.imageUrl || ""]);
  }
  return { success: true };
}

// ---- Sections ----
function getSections() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(SECTIONS_SHEET);
  if (!sheet) return { sections: ["Evening Snacks","Biryani","Entrée","Curry Point","Dessert","Dosa Batter"] };
  var data = sheet.getDataRange().getValues();
  var sections = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][0]) sections.push(data[i][0]);
  }
  return { sections: sections.length ? sections : ["Evening Snacks","Biryani","Entrée","Curry Point","Dessert","Dosa Batter"] };
}

function saveSections(data) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(SECTIONS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(SECTIONS_SHEET);
  }
  sheet.clearContents();
  sheet.appendRow(["Section Name"]);
  sheet.getRange(1,1,1,1).setFontWeight("bold").setBackground("#8B0000").setFontColor("white");
  for (var i = 0; i < data.sections.length; i++) {
    sheet.appendRow([data.sections[i]]);
  }
  return { success: true };
}

// ---- Orders ----
function placeOrder(data) {
  var ss = SpreadsheetApp.openById(SHEET_ID);

  // --- Orders summary sheet ---
  var sheet = ss.getSheetByName(ORDERS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(ORDERS_SHEET);
    sheet.appendRow([
      "OrderID","OrderDate","CustomerName","Phone","PickupDate","PickupTime",
      "Items","TotalAmount","Delivered","Paid","PaidTo","PaidDate","PaymentForm","FulfilledBy","Notes"
    ]);
    sheet.getRange(1,1,1,15).setFontWeight("bold").setBackground("#8B0000").setFontColor("white");
  }
  var orderId = "ORD-" + new Date().getTime();
  var orderDate = new Date().toLocaleString("en-US", {timeZone: "America/Chicago"});
  var itemsStr = data.items.map(function(i){ return i.name + " x" + i.qty + " ($" + (i.price * i.qty).toFixed(2) + ")"; }).join("; ");
  sheet.appendRow([
    orderId, orderDate, data.customerName, data.phone,
    data.pickupDate, data.pickupTime, itemsStr,
    data.totalAmount, "No", "No", "", "", "", "", data.notes || ""
  ]);

  // --- Order Line Items sheet (one row per item) ---
  var liSheet = ss.getSheetByName(LINE_ITEMS_SHEET);
  if (!liSheet) {
    liSheet = ss.insertSheet(LINE_ITEMS_SHEET);
    liSheet.appendRow(["OrderID","OrderDate","CustomerName","Phone","PickupDate","Item","Quantity","UnitPrice","LineTotal","OrderTotal"]);
    liSheet.getRange(1,1,1,10).setFontWeight("bold").setBackground("#8B0000").setFontColor("white");
  }
  for (var i = 0; i < data.items.length; i++) {
    var it = data.items[i];
    var lineTotal = (it.price * it.qty).toFixed(2);
    liSheet.appendRow([
      orderId, orderDate, data.customerName, data.phone, data.pickupDate,
      it.name, it.qty, it.price, lineTotal,
      i === 0 ? data.totalAmount : ""   // show order total only on first line
    ]);
  }

  sendOrderEmail(orderId, data, orderDate);
  return { success: true, orderId: orderId };
}

function updateOrder(data) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(ORDERS_SHEET);
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (values[i][0] === data.orderId) {
      sheet.getRange(i+1, 9).setValue(data.delivered || values[i][8]);
      sheet.getRange(i+1, 10).setValue(data.paid || values[i][9]);
      sheet.getRange(i+1, 11).setValue(data.paidTo || values[i][10]);
      sheet.getRange(i+1, 12).setValue(data.paidDate || values[i][11]);
      sheet.getRange(i+1, 13).setValue(data.paymentForm || values[i][12]);
      sheet.getRange(i+1, 14).setValue(data.fulfilledBy || values[i][13]);
      return { success: true };
    }
  }
  return { error: "Order not found" };
}

function getOrders() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(ORDERS_SHEET);
  if (!sheet) return { orders: [] };
  var data = sheet.getDataRange().getValues();
  var orders = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][0]) {
      orders.push({
        orderId: data[i][0], orderDate: data[i][1],
        customerName: data[i][2], phone: data[i][3],
        pickupDate: data[i][4], pickupTime: data[i][5],
        items: data[i][6], totalAmount: data[i][7],
        delivered: data[i][8], paid: data[i][9],
        paidTo: data[i][10], paidDate: data[i][11],
        paymentForm: data[i][12], fulfilledBy: data[i][13],
        notes: data[i][14]
      });
    }
  }
  return { orders: orders };
}

// ---- Email ----
function sendOrderEmail(orderId, data, orderDate) {
  var itemsList = data.items.map(function(i){
    return "• " + i.name + " x" + i.qty + " = $" + (i.price * i.qty).toFixed(2);
  }).join("\n");
  var body = "🎉 New Order Received!\n\n"
    + "Order ID: " + orderId + "\n"
    + "Date: " + orderDate + "\n\n"
    + "Customer: " + data.customerName + "\n"
    + "Phone: " + data.phone + "\n"
    + "Pickup Date: " + data.pickupDate + "\n"
    + "Pickup Time: " + data.pickupTime + "\n\n"
    + "Items Ordered:\n" + itemsList + "\n\n"
    + "TOTAL: $" + data.totalAmount + "\n\n"
    + (data.notes ? "Notes: " + data.notes + "\n\n" : "")
    + "Login to the Admin page to manage this order.";
  var htmlBody = "<h2 style='color:#8B0000'>🎉 New Order – Amma's Kitchen</h2>"
    + "<table style='font-family:Arial;font-size:14px'>"
    + "<tr><td><b>Order ID</b></td><td>" + orderId + "</td></tr>"
    + "<tr><td><b>Date</b></td><td>" + orderDate + "</td></tr>"
    + "<tr><td><b>Customer</b></td><td>" + data.customerName + "</td></tr>"
    + "<tr><td><b>Phone</b></td><td>" + data.phone + "</td></tr>"
    + "<tr><td><b>Pickup Date</b></td><td>" + data.pickupDate + "</td></tr>"
    + "<tr><td><b>Pickup Time</b></td><td>" + data.pickupTime + "</td></tr>"
    + "</table>"
    + "<h3 style='color:#8B0000'>Items</h3><ul>"
    + data.items.map(function(i){ return "<li>" + i.name + " x" + i.qty + " = <b>$" + (i.price * i.qty).toFixed(2) + "</b></li>"; }).join("")
    + "</ul><h3>Total: $" + data.totalAmount + "</h3>"
    + (data.notes ? "<p><b>Notes:</b> " + data.notes + "</p>" : "");
  GmailApp.sendEmail(NOTIFY_EMAIL, "New Order: " + orderId + " – " + data.customerName, body, { htmlBody: htmlBody });
}

// ---- Setup helper: run once to create sheets ----
function setupSheets() {
  var ss = SpreadsheetApp.openById(SHEET_ID);

  // Menu sheet
  var menuSheet = ss.getSheetByName(MENU_SHEET);
  if (!menuSheet) {
    menuSheet = ss.insertSheet(MENU_SHEET);
    menuSheet.appendRow(["ID","Section","Name","Price","Available","ImageURL"]);
    menuSheet.getRange(1,1,1,6).setFontWeight("bold").setBackground("#8B0000").setFontColor("white");
    var sampleMenu = [
      [1,"Evening Snacks","Veg / Egg Puff (2pc)",4.99,"Yes",""],
      [2,"Evening Snacks","Medhu Vada",4.99,"Yes",""],
      [3,"Evening Snacks","Chicken 65",11.99,"Yes",""],
      [4,"Evening Snacks","Punugulu",4.99,"Yes",""],
      [5,"Biryani","Chicken Biryani",11.99,"Yes",""],
      [6,"Biryani","Mutton Biryani",14.99,"Yes",""],
      [7,"Biryani","Paneer / Veg Biryani",9.99,"Yes",""],
      [8,"Biryani","Sweet Paan",1.49,"Yes",""],
      [9,"Entrée","Paneer Frankie",5.99,"Yes",""],
      [10,"Entrée","Pepper Chicken",11.49,"Yes",""],
      [11,"Entrée","Fried Rice",9.99,"Yes",""],
      [12,"Curry Point","Vada Curry",7.99,"Yes",""],
      [13,"Curry Point","Malai Kofta",11.99,"Yes",""],
      [14,"Curry Point","Vatha Kuzhambu",5.49,"Yes",""],
      [15,"Curry Point","Sambar",5.49,"Yes",""],
      [16,"Curry Point","Veg Kurma",6.49,"Yes",""],
      [17,"Curry Point","Paneer Butter Masala",8.49,"Yes",""],
      [18,"Curry Point","Channa Masala",7.49,"Yes",""],
      [19,"Curry Point","Chicken Gravy",10.99,"Yes",""],
      [20,"Curry Point","Mutton Gravy",13.99,"Yes",""],
      [21,"Curry Point","Shrimp Thokku",15.99,"Yes",""],
      [22,"Dessert","Gajar (Carrot) Halwa",9.99,"Yes",""],
      [23,"Dessert","Bread Halwa",6.99,"Yes",""],
      [24,"Dosa Batter","Idli / Dosa Batter (32 oz)",5.00,"Yes",""]
    ];
    menuSheet.getRange(2,1,sampleMenu.length,6).setValues(sampleMenu);
  }

  // Orders summary sheet
  var ordersSheet = ss.getSheetByName(ORDERS_SHEET);
  if (!ordersSheet) {
    ordersSheet = ss.insertSheet(ORDERS_SHEET);
    ordersSheet.appendRow(["OrderID","OrderDate","CustomerName","Phone","PickupDate","PickupTime","Items","TotalAmount","Delivered","Paid","PaidTo","PaidDate","PaymentForm","FulfilledBy","Notes"]);
    ordersSheet.getRange(1,1,1,15).setFontWeight("bold").setBackground("#8B0000").setFontColor("white");
  }

  // Order Line Items sheet
  var liSheet = ss.getSheetByName(LINE_ITEMS_SHEET);
  if (!liSheet) {
    liSheet = ss.insertSheet(LINE_ITEMS_SHEET);
    liSheet.appendRow(["OrderID","OrderDate","CustomerName","Phone","PickupDate","Item","Quantity","UnitPrice","LineTotal","OrderTotal"]);
    liSheet.getRange(1,1,1,10).setFontWeight("bold").setBackground("#8B0000").setFontColor("white");
  }

  // Sections sheet
  var secSheet = ss.getSheetByName(SECTIONS_SHEET);
  if (!secSheet) {
    secSheet = ss.insertSheet(SECTIONS_SHEET);
    secSheet.appendRow(["Section Name"]);
    secSheet.getRange(1,1,1,1).setFontWeight("bold").setBackground("#8B0000").setFontColor("white");
    var defaultSections = [["Evening Snacks"],["Biryani"],["Entrée"],["Curry Point"],["Dessert"],["Dosa Batter"]];
    secSheet.getRange(2,1,defaultSections.length,1).setValues(defaultSections);
  }

  Logger.log("Setup complete! Sheet ID: " + SHEET_ID);
}
