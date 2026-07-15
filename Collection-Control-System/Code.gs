// ================================================================
// NATHJI AGENCIES — OPTIMIZED VERSION
// ================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📱 WhatsApp Tool')
    .addItem('Open Generator', 'showSidebar')
    .addSeparator()
    .addItem('Sync Dealers from Tally', 'setupDealerMaster')
    .addItem('🔄 Sync Ageing Data', 'updateAndProtectAgeing')
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('WhatsApp Generator')
    .setWidth(450);
  SpreadsheetApp.getUi().showSidebar(html);
}

function sortMonthHeaders(headers) {
  const monthMap = { Jan:0,Feb:1,Mar:2,Apr:3,May:4,Jun:5,Jul:6,Aug:7,Sep:8,Oct:9,Nov:10,Dec:11 };
  return headers.sort((a, b) => {
    const [am, ay] = a.toString().trim().split(' ');
    const [bm, by] = b.toString().trim().split(' ');
    return new Date(Number("20"+ay), monthMap[am], 1) - new Date(Number("20"+by), monthMap[bm], 1);
  });
}

function setupDealerMaster() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tally = ss.getSheetByName('Tally_Import');
  const master = ss.getSheetByName('DEALER_MASTER');
  if (!tally || !master) return;

  const data = tally.getRange(2, 1, tally.getLastRow() - 1, 8).getValues();
  let tallyMap = {};
  data.forEach(r => {
    if (!r[2]) return;
    let key = r[2].toString().toLowerCase().trim();
    tallyMap[key] = { name: r[2], executive: r[7] };
  });

  const masterData = master.getRange(2, 1, master.getLastRow() - 1, 1).getValues();
  let masterMap = {};
  masterData.forEach((r, i) => {
    if (r[0]) masterMap[r[0].toString().toLowerCase().trim()] = i + 2;
  });

  let newRows = [];
  Object.keys(tallyMap).forEach(key => {
    const dealer = tallyMap[key];
    if (masterMap[key]) {
      if (dealer.executive) master.getRange(masterMap[key], 4).setValue(dealer.executive);
    } else {
      newRows.push([dealer.name, "", "", dealer.executive || "", "", "", "", ""]);
    }
  });

  if (newRows.length) {
    master.getRange(master.getLastRow() + 1, 1, newRows.length, 8).setValues(newRows);
  }
}

function updateAndProtectAgeing() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tally = ss.getSheetByName("Tally_Import2");
  const ageing = ss.getSheetByName("AGEING_ANALYSIS");
  const dealerMaster = ss.getSheetByName("DEALER_MASTER");

  if (!tally || !ageing || !dealerMaster) {
    SpreadsheetApp.getUi().alert("Required sheets missing!");
    return;
  }

  const tallyData = tally.getDataRange().getValues();
  if (tallyData.length < 2) return;

  const headers = tallyData[1];
  let rawMonths = headers.slice(2).filter(h => h && h.toString().includes(" ") && h !== "Grand Total");
  rawMonths = sortMonthHeaders(rawMonths);

  // ✅ FIX: Build index map ONCE using original header positions
  let monthIndexMap = {};
  headers.forEach((h, i) => { monthIndexMap[h] = i; });

  const masterData = dealerMaster.getDataRange().getValues();
  let dealerMap = {};
  for (let i = 1; i < masterData.length; i++) {
    let row = masterData[i];
    if (!row[0]) continue;
    let cleanKey = row[0].toString().toLowerCase().replace(/[^a-z0-9]/g, '').trim();
    dealerMap[cleanKey] = {
      executive: row[3] || "",
      phone: row[6] ? row[6].toString().replace(/\D/g, '') : "",
      city: row[2] || ""
    };
  }

  ageing.clearContents();

  const finalHeader = ["Dealer Name", "Executive", "Phone", "City", "Last Update", ...rawMonths, "Status"];
  ageing.getRange(1, 1, 1, finalHeader.length).setValues([finalHeader]);

  let finalData = [];
  const today = new Date();

  for (let i = 2; i < tallyData.length; i++) {
    const row = tallyData[i];
    const dealerName = row[0];
    if (!dealerName) continue;

    const key = dealerName.toString().toLowerCase().replace(/[^a-z0-9]/g, '').trim();
    const master = dealerMap[key] || {};
    let newRow = [dealerName, master.executive || "", master.phone || "", master.city || "", today];

    rawMonths.forEach(month => {
      newRow.push(row[monthIndexMap[month]] || 0);
    });

    newRow.push("");
    finalData.push(newRow);
  }

  if (finalData.length) {
    ageing.getRange(2, 1, finalData.length, finalData[0].length).setValues(finalData);
  }

  ageing.autoResizeColumns(1, finalHeader.length);
  SpreadsheetApp.getUi().alert("✅ AGEING_ANALYSIS Updated Successfully");
}

// ================= GET DATA — OPTIMIZED =================
function getData() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AGEING_ANALYSIS");
  if (!sheet) return { dealers: [], executives: [], dynamicMonths: [] };

  const data = sheet.getDataRange().getValues(); // ✅ Single batch read
  if (data.length < 2) return { dealers: [], executives: [], dynamicMonths: [] };

  const headers = data[0];

  // ✅ FIX: Detect month start dynamically instead of hardcoding index 5
  const fixedCols = ["Dealer Name", "Executive", "Phone", "City", "Last Update"];
  const monthStartIndex = fixedCols.length; // = 5, but now safely anchored

  // ✅ FIX: Build a position map for month columns BEFORE sorting
  // so row[colIndex] lookups use actual column positions, not assumed order
  let monthColMap = {}; // month label → actual column index in sheet
  for (let c = monthStartIndex; c < headers.length; c++) {
    const h = headers[c];
    if (h && h !== "Status") monthColMap[h] = c;
  }

  // Sort month labels chronologically
  let monthHeaders = sortMonthHeaders(Object.keys(monthColMap));

  let dealers = [];
  let execSet = new Set();

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;

    const exec = row[1] || "";
    if (exec) execSet.add(exec);

    let months = {};
    monthHeaders.forEach(m => {
      // ✅ FIX: Use actual column index, not assumed sorted position
      months[m] = row[monthColMap[m]] || 0;
    });

    dealers.push({
      name: row[0],
      executive: exec,
      // ✅ FIX: Clean phone once here, not in sidebar
      phone: row[2] ? row[2].toString().replace(/\D/g, '') : "",
      months: months
    });
  }

  return {
    dealers: dealers,
    executives: [...execSet].sort(),
    dynamicMonths: monthHeaders
  };
}

// ================= SEND WHATSAPP — OPTIMIZED =================
function sendWhatsAppFromSidebar(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("AGEING_ANALYSIS");

  const dealer = data.dealer;
  const executiveName = data.executive;

  const executivePhones = {
    "ABHISHEK":          "919648896777",
    "AJAY":              "918601696777",
    "AMIT":              "919648896777",
    "UMAKANT":           "919871550046",   // ✅ added country code
    "SHEERY":            "919837789007",   // ✅ added country code
    "MAHIPAL SHIKHAWAT": "919887513856"    // ✅ added country code
  };

  const execPhone = executivePhones[(executiveName || "").toUpperCase().trim()] || "";
  const time = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "hh:mm a");

  if (execPhone) {
    const notifyMsg = `CRM contacted your dealer ${dealer} at ${time}`;
    const notifyLink = `https://wa.me/${execPhone}?text=` + encodeURIComponent(notifyMsg);
    const html = HtmlService.createHtmlOutput(
      `<script>window.open("${notifyLink}", "_blank");</script>`
    );
    SpreadsheetApp.getUi().showModelessDialog(html, "...");
  } else {
    // ✅ Warn if executive not mapped — helps catch missing numbers
    SpreadsheetApp.getUi().alert(`⚠️ No phone mapped for executive: "${executiveName}"`);
  }

  // ✅ Find dealer row
  const finder = sheet.createTextFinder(dealer).matchEntireCell(true);
  const found = finder.findNext();

  if (found) {
    // ✅ Dynamically find the "Status" column from headers — no hardcoding
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const statusColIndex = headers.indexOf("Status") + 1; // +1 = 1-based

    if (statusColIndex > 0) {
      sheet.getRange(found.getRow(), statusColIndex).setValue(`Sent by CRM at ${time}`);
    } else {
      Logger.log("⚠️ 'Status' column not found in headers.");
    }
  } else {
    Logger.log(`⚠️ Dealer not found in sheet: ${dealer}`);
  }
}
