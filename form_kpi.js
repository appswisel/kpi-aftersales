// Render tampilan utama (Index.html)
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Portal KPI Aftersales')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Helper untuk memanggil file HTML modular (dashboard, kpi_part, kpi_service)
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// Endpoint JSON API untuk frontend eksternal (Vercel / Cloudflare Pages)
function doPost(e) {
  try {
    var payload = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    var action = String(payload.action || '').trim();
    var args = Array.isArray(payload.args) ? payload.args : [];

    var handlers = {
      authenticateUser: authenticateUser,
      getKpiPartData: getKpiPartData,
      getExistingPartData: getExistingPartData,
      savePartData: savePartData,
      getTargetPartData: getTargetPartData,
      getTargetServiceData: getTargetServiceData,
      getQuotationData: getQuotationData,
      saveQuotationData: saveQuotationData,
      deleteQuotationData: deleteQuotationData,
      getServiceData: getServiceData,
      getExistingServiceData: getExistingServiceData,
      saveServiceData: saveServiceData,
      getSppdData: getSppdData,
      saveSppdBatch: saveSppdBatch,
      updateSppdNomor: updateSppdNomor,
      getWarrantyData: getWarrantyData,
      saveWarrantyCustomer: saveWarrantyCustomer,
      deleteWarrantyCustomer: deleteWarrantyCustomer,
      saveWarrantyUnit: saveWarrantyUnit,
      deleteWarrantyUnit: deleteWarrantyUnit,
      saveWarrantyPm: saveWarrantyPm,
      deleteWarrantyPm: deleteWarrantyPm,
      getTechDocIndex: getTechDocIndex
    };

    if (!handlers[action]) {
      return ContentService.createTextOutput(JSON.stringify({
        ok: false,
        error: 'Action tidak dikenal: ' + action
      })).setMimeType(ContentService.MimeType.JSON);
    }

    var result = handlers[action].apply(null, args);
    return ContentService.createTextOutput(JSON.stringify({
      ok: true,
      result: result
    })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      ok: false,
      error: err && err.message ? err.message : String(err)
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// 1. Ambil daftar cabang dinamis dari tab 'cabang'
function getCabangList() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('cabang');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  return data.map(function(r) { return String(r[0]).trim(); }).filter(String);
}

// Helper normalisasi format tanggal ke YYYY-MM
function normalizePeriode(val) {
  if (!val) return '';
  if (val instanceof Date) {
    var y = val.getFullYear();
    var m = String(val.getMonth() + 1).padStart(2, '0');
    return y + '-' + m;
  }
  return String(val).trim();
}

// 2. Ambil seluruh data KPI Part (Kolom A s/d S)
function getKpiPartData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('part');
  var allCabang = getCabangList();
  if (!sheet) return { records: [], allCabang: allCabang };
  
  var data = sheet.getDataRange().getValues();
  var records = [];
  
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[0] && !row[1]) continue;
    records.push({
      cabang: String(row[0]).trim(),
      periode: normalizePeriode(row[1]),
      actualCustomerCall: Number(row[2]) || 0,
      actualCustomerVisit: Number(row[3]) || 0,
      amountQuotation: Number(row[4]) || 0,
      amountPo: Number(row[5]) || 0,
      totalAmountArYtd: Number(row[6]) || 0,
      totalAmountAr90: Number(row[7]) || 0,
      totalAmountOutstandingSo: Number(row[8]) || 0,
      totalItemEmergencyOrder: Number(row[9]) || 0,
      totalItemStockOrder: Number(row[10]) || 0,
      totalAmountLubricantSales: Number(row[11]) || 0,
      hyGardDrum: Number(row[12]) || 0,
      hyGardPail: Number(row[13]) || 0,
      plus50iiDrum: Number(row[14]) || 0,
      plus50iiPail: Number(row[15]) || 0,
      keepCleanBotol: Number(row[16]) || 0,
      coolantPail: Number(row[17]) || 0,
      totalQtyLubricantSales: Number(row[18]) || 0,
      revenuePtsPds: Number(row[21]) || 0
    });
  }
  return { records: records, allCabang: allCabang };
}

// 2b. Helper bersama membaca sheet target (Kolom A s/d H)
function getTargetSheetData_(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { records: [] };

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { records: [] };

  var data = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  var records = [];

  function parseNum(val) {
    if (typeof val === 'number') return isNaN(val) ? 0 : val;
    if (!val) return 0;
    var cleaned = String(val).replace(/[^0-9.-]/g, '');
    var n = Number(cleaned);
    return isNaN(n) ? 0 : n;
  }

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var cabang = String(row[0] || '').trim();
    if (!cabang || cabang.toLowerCase() === 'cabang') continue;

    var targetAnnual = parseNum(row[1]);
    var actualAnnual = parseNum(row[2]);
    var remaining = row[3] !== '' && row[3] !== null ? parseNum(row[3]) : Math.max(0, targetAnnual - actualAnnual);
    var pctActual = targetAnnual > 0 ? (actualAnnual / targetAnnual) * 100 : 0;

    var targetMtd = parseNum(row[5]);
    var actualMtd = parseNum(row[6]);
    var pctMtd = targetMtd > 0 ? (actualMtd / targetMtd) * 100 : 0;

    records.push({
      cabang: cabang,
      targetAnnual: targetAnnual,
      actualAnnual: actualAnnual,
      remaining: remaining,
      pctActual: pctActual,
      targetMtd: targetMtd,
      actualMtd: actualMtd,
      pctMtd: pctMtd
    });
  }

  return { records: records };
}

function getTargetPartData() {
  return getTargetSheetData_('target_part');
}

function getTargetServiceData() {
  return getTargetSheetData_('target_service');
}

// 3. Ambil data eksisting per cabang & periode untuk mode edit / auto-fetch form
function getExistingPartData(cabang, periode) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('part');
  if (!sheet) return { found: false };
  var data = sheet.getDataRange().getValues();
  
  for (var i = 1; i < data.length; i++) {
    var rowPeriode = normalizePeriode(data[i][1]);
    if (String(data[i][0]).trim() === String(cabang).trim() && rowPeriode === String(periode).trim()) {
      return {
        found: true,
        actualCustomerCall: data[i][2],
        actualCustomerVisit: data[i][3],
        amountQuotation: data[i][4],
        amountPo: data[i][5],
        totalAmountArYtd: data[i][6],
        totalAmountAr90: data[i][7],
        totalAmountOutstandingSo: data[i][8],
        totalItemEmergencyOrder: data[i][9],
        totalItemStockOrder: data[i][10],
        totalAmountLubricantSales: data[i][11],
        hyGardDrum: data[i][12],
        hyGardPail: data[i][13],
        plus50iiDrum: data[i][14],
        plus50iiPail: data[i][15],
        keepCleanBotol: data[i][16],
        coolantPail: data[i][17],
        totalQtyLubricantSales: data[i][18],
        revenuePtsPds: data[i][21]
      };
    }
  }
  return { found: false };
}

// 4. Simpan atau perbarui data ke tab 'part' (Kolom A s/d S)
// Helper format tanggal dan waktu audit (WIB: YYYY-MM-DD HH:mm:ss)
function getAuditTimestamp() {
  return Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
}

// Simpan Data KPI Part (Kolom A s/d V)
function savePartData(form) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('part');
  
  if (!sheet) {
    sheet = ss.insertSheet('part');
    sheet.appendRow([
      'Cabang', 'Periode', 'Actual Customer Call', 'Actual Customer Visit (SPPD)',
      'Amount Quotation', 'Amount PO', 'Total Amount AR YTD', 'Total Amount AR > 90',
      'Total Amount Oustanding SO', 'Total Item Emergency Order', 'Total Item Stock Order',
      'Total Amount Lubricant Sales', 'Hy-Gard (1 drum/month)', 'Hy-Gard (10 pail/month)',
      'Plus 50II (1 drum/month)', 'Plus 50II (10 pail/month)', 'Keep Clean (10 botol/month)',
      'Coolant (10 pail/month)', 'Total Qty Lubricant Sales', 'Inputted By', 'Last Update',
      'Revenue PTS PDS'
    ]);
  }
  
  // Autosum Kolom M sampai R untuk Kolom S
  var qtyM = Number(form.hyGardDrum) || 0;
  var qtyN = Number(form.hyGardPail) || 0;
  var qtyO = Number(form.plus50iiDrum) || 0;
  var qtyP = Number(form.plus50iiPail) || 0;
  var qtyQ = Number(form.keepCleanBotol) || 0;
  var qtyR = Number(form.coolantPail) || 0;
  var totalQtyS = qtyM + qtyN + qtyO + qtyP + qtyQ + qtyR;

  var inputtedBy = form.inputtedBy || 'system';
  var lastUpdate = getAuditTimestamp();

  var data = sheet.getDataRange().getValues();
  var targetRow = -1;
  
  for (var i = 1; i < data.length; i++) {
    var rowPeriode = normalizePeriode(data[i][1]);
    if (String(data[i][0]).trim() === String(form.cabang).trim() && rowPeriode === String(form.periode).trim()) {
      targetRow = i + 1;
      break;
    }
  }
  
  var rowData = [
    form.cabang,
    form.periode,
    Number(form.actualCustomerCall) || 0,
    Number(form.actualCustomerVisit) || 0,
    Number(form.amountQuotation) || 0,
    Number(form.amountPo) || 0,
    Number(form.totalAmountArYtd) || 0,
    Number(form.totalAmountAr90) || 0,
    Number(form.totalAmountOutstandingSo) || 0,
    Number(form.totalItemEmergencyOrder) || 0,
    Number(form.totalItemStockOrder) || 0,
    Number(form.totalAmountLubricantSales) || 0,
    qtyM,
    qtyN,
    qtyO,
    qtyP,
    qtyQ,
    qtyR,
    totalQtyS,
    inputtedBy,
    lastUpdate,
    Number(form.revenuePtsPds) || 0
  ];
  
  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
    return "Data Part " + form.cabang + " (" + form.periode + ") berhasil DIPERBARUI!";
  } else {
    sheet.appendRow(rowData);
    return "Data Part " + form.cabang + " (" + form.periode + ") berhasil DITAMBAHKAN!";
  }
}






// ================= MODULE: QUOTATION PART (KOLOM A s/d S) =================

// Ambil seluruh data Quotation dari tab 'quotation'
function getQuotationData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('quotation');
  var allCabang = getCabangList();
  if (!sheet) return { records: [], allCabang: allCabang };

  var data = sheet.getDataRange().getValues();
  var records = [];

  function formatDateIso(val) {
    if (!val) return '';
    if (val instanceof Date) {
      var y = val.getFullYear();
      var m = String(val.getMonth() + 1).padStart(2, '0');
      var d = String(val.getDate()).padStart(2, '0');
      return y + '-' + m + '-' + d;
    }
    return String(val).trim();
  }

  function formatDateTimeWib(val) {
    if (!val) return '';
    if (val instanceof Date) {
      return Utilities.formatDate(val, "Asia/Jakarta", "yyyy-MM-dd HH:mm");
    }
    return String(val).trim().substring(0, 16);
  }

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[0] && !row[1] && !row[2]) continue;
    records.push({
      rowIndex: i + 1,
      cabang: String(row[0] || '').trim(),
      customer: String(row[1] || '').trim(),
      quotationNumber: String(row[2] || '').trim(),
      quotationSubmit: formatDateIso(row[3]),
      quotationExpiration: formatDateIso(row[4]),
      poDate: formatDateIso(row[5]),
      poNumber: String(row[6] || '').trim(),
      status: String(row[7] || 'On progress').trim(),
      reasonLost: String(row[8] || '').trim(),
      quotationPart: Number(row[9]) || 0,
      quotationLabor: Number(row[10]) || 0,
      actualPart: Number(row[11]) || 0,
      actualLabor: Number(row[12]) || 0,
      remarks: String(row[13] || '').trim(),
      invoiceDate: formatDateIso(row[16]),
      activity: String(row[17] || '').trim(),
      createdAt: formatDateTimeWib(row[18])
    });
  }
  return { records: records, allCabang: allCabang };
}

// Simpan Data Quotation (Kolom A s/d S)
function saveQuotationData(form) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('quotation');

  if (!sheet) {
    sheet = ss.insertSheet('quotation');
    sheet.appendRow([
      'Cabang', 'Customer', 'Quotation Number', 'Quotation Submit',
      'Quotation Expiration', 'PO Date', 'PO Number', 'Quotation Status',
      'Reason Lost Deal', 'Quotation Part', 'Quotation Labor',
      'Actual Part', 'Actual Labor', 'Remarks', 'Inputted By', 'Last Update',
      'Invoice Date', 'Activity', 'Created At'
    ]);
  }

  // Hitung otomatis Expiration = Submit (Kolom D) + 30 Hari
  var submitDate = form.quotationSubmit ? new Date(form.quotationSubmit) : new Date();
  var expDate = new Date(submitDate);
  expDate.setDate(expDate.getDate() + 30);

  function formatDateOnly(d) {
    var y = d.getFullYear();
    var m = String(d.getMonth() + 1).padStart(2, '0');
    var dt = String(d.getDate()).padStart(2, '0');
    return y + '-' + m + '-' + dt;
  }

  var inputtedBy = form.inputtedBy || 'system';
  var lastUpdate = getAuditTimestamp();

  var data = sheet.getDataRange().getValues();
  var targetRow = -1;

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][2]).trim().toLowerCase() === String(form.quotationNumber).trim().toLowerCase()) {
      targetRow = i + 1;
      break;
    }
  }

  var existingCreatedAt = (targetRow > 0 && data[targetRow - 1][18]) ? data[targetRow - 1][18] : lastUpdate;

  var rowData = [
    form.cabang,
    form.customer,
    form.quotationNumber,
    form.quotationSubmit || '',
    formatDateOnly(expDate),
    form.poDate || '',
    form.poNumber || '',
    form.status || 'On progress',
    form.status === 'Lost' ? (form.reasonLost || '') : '',
    Number(form.quotationPart) || 0,
    Number(form.quotationLabor) || 0,
    Number(form.actualPart) || 0,
    Number(form.actualLabor) || 0,
    form.remarks || '',
    inputtedBy,
    lastUpdate,
    form.invoiceDate || '',
    form.activity || '',
    existingCreatedAt
  ];

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
    return "Quotation No. " + form.quotationNumber + " (" + form.cabang + ") berhasil DIPERBARUI!";
  } else {
    sheet.appendRow(rowData);
    return "Quotation No. " + form.quotationNumber + " (" + form.cabang + ") berhasil DISIMPAN!";
  }
}

// Hapus Data Quotation berdasarkan Quotation Number
function deleteQuotationData(quotationNumber) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('quotation');
  if (!sheet) {
    return { success: false, message: "Tab sheet 'quotation' tidak ditemukan!" };
  }

  var targetQNum = String(quotationNumber || '').trim().toLowerCase();
  if (!targetQNum) {
    return { success: false, message: "Nomor quotation tidak valid." };
  }

  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][2] || '').trim().toLowerCase() === targetQNum) {
      sheet.deleteRow(i + 1);
      return { success: true, message: "Aktivitas quotation " + quotationNumber + " berhasil DIHAPUS!" };
    }
  }

  return { success: false, message: "Data quotation " + quotationNumber + " tidak ditemukan." };
}





// =========================================================================
// MODUL KPI SERVICE (TAB: service | KOLOM A - Y)
// =========================================================================

function getServiceData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetService = ss.getSheetByName('service');
  var sheetCabang = ss.getSheetByName('cabang');

  var allCabang = [];
  if (sheetCabang && sheetCabang.getLastRow() > 1) {
    var cabData = sheetCabang.getRange(2, 1, sheetCabang.getLastRow() - 1, 1).getValues();
    allCabang = cabData.map(function(r) { return String(r[0]).trim(); }).filter(Boolean);
  }

  var records = [];
  if (sheetService && sheetService.getLastRow() > 1) {
    var lastRow = sheetService.getLastRow();
    var data = sheetService.getRange(2, 1, lastRow - 1, 25).getValues();
    var displayData = sheetService.getRange(2, 1, lastRow - 1, 2).getDisplayValues();

    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      if (!row[0] && !row[1]) continue;

      // Normalisasi format periode menjadi YYYY-MM
      var rawPeriode = row[1];
      var periodeStr = '';
      if (rawPeriode instanceof Date) {
        periodeStr = Utilities.formatDate(rawPeriode, Session.getScriptTimeZone(), 'yyyy-MM');
      } else {
        periodeStr = String(displayData[i][1] || rawPeriode).trim().substring(0, 7);
      }

      records.push({
        cabang: String(row[0]).trim(),
        periode: periodeStr,
        unitActive: Number(row[2]) || 0,
        unitFreePmAvailable: Number(row[3]) || 0,
        unitFreePmExecution: Number(row[4]) || 0,
        unitFreePmExecutionRate: Number(row[5]) || 0,
        ppmQuotation: Number(row[6]) || 0,
        ppmPo: Number(row[7]) || 0,
        ppmInvoiced: Number(row[8]) || 0,
        woOutstanding: Number(row[9]) || 0,
        woClosedInvoiced: Number(row[10]) || 0,
        totalOfMechanics: Number(row[11]) || 0,
        averageMechanicAvailability: Number(row[12]) || 0,
        labourRevenue: Number(row[13]) || 0,
        averageHourlyLabourRevenue: Number(row[14]) || 0,
        totalMechanicAvailability: Number(row[15]) || 0,
        totalClosedInvoiced: Number(row[16]) || 0,
        totalWip: Number(row[17]) || 0,
        totalJtcClosedInvoiced: Number(row[18]) || 0,
        totalServicePotential: Number(row[19]) || 0,
        totalRework: Number(row[20]) || 0,
        reworkRevenue: Number(row[21]) || 0,
        inputtedBy: String(row[22] || '').trim(),
        lastUpdate: row[23] ? String(row[23]) : '',
        revenueWarranty: Number(row[24]) || 0
      });
    }
  }

  return {
    records: records,
    allCabang: allCabang
  };
}

function getExistingServiceData(cabang, periode) {
  var allData = getServiceData();
  var targetCab = String(cabang || '').trim().toLowerCase();
  var targetPer = String(periode || '').trim();

  var foundItem = allData.records.find(function(r) {
    return r.cabang.toLowerCase() === targetCab && r.periode === targetPer;
  });

  if (foundItem) {
    foundItem.found = true;
    return foundItem;
  }
  return { found: false };
}

function saveServiceData(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('service');
  if (!sheet) throw new Error("Tab sheet 'service' tidak ditemukan!");

  const cabang = String(payload.cabang).trim();
  const periode = String(payload.periode).trim();

  // Parse input integer & price
  const unitActive = parseInt(payload.unitActive, 10) || 0;
  const unitFreePmAvailable = parseInt(payload.unitFreePmAvailable, 10) || 0;
  const unitFreePmExecution = parseInt(payload.unitFreePmExecution, 10) || 0;
  const ppmQuotation = Number(payload.ppmQuotation) || 0;
  const ppmPo = Number(payload.ppmPo) || 0;
  const ppmInvoiced = parseInt(payload.ppmInvoiced, 10) || 0;
  const woOutstanding = parseInt(payload.woOutstanding, 10) || 0;
  const woClosedInvoiced = parseInt(payload.woClosedInvoiced, 10) || 0;
  const totalOfMechanics = parseInt(payload.totalOfMechanics, 10) || 0;
  const labourRevenue = Number(payload.labourRevenue) || 0;
  const totalClosedInvoiced = parseInt(payload.totalClosedInvoiced, 10) || 0;
  const totalWip = parseInt(payload.totalWip, 10) || 0;
  const totalJtcClosedInvoiced = parseInt(payload.totalJtcClosedInvoiced, 10) || 0;
  const totalRework = parseInt(payload.totalRework, 10) || 0;
  const reworkRevenue = Number(payload.reworkRevenue) || 0;
  const revenueWarranty = Number(payload.revenueWarranty) || 0;

  // Perhitungan Otomatis Kolom F, M, O, P, dan T
  // F: Unit Free PM Execution Rate
  const unitFreePmExecutionRate = unitFreePmAvailable > 0 
    ? (unitFreePmExecution / unitFreePmAvailable) 
    : 0;

  // P: Total Mechanic Availability = Total of Mechanics * 173
  const totalMechanicAvailability = totalOfMechanics * 173;

  // M: Average Mechanic Availability = Total Mechanic Availability / Total of Mechanics
  const averageMechanicAvailability = totalOfMechanics > 0 
    ? Math.round(totalMechanicAvailability / totalOfMechanics) 
    : 0;

  // O: Average Hourly Labour Revenue = Labour Revenue / Total Closed / Invoiced
  const averageHourlyLabourRevenue = totalClosedInvoiced > 0 
    ? Math.round(labourRevenue / totalClosedInvoiced) 
    : 0;

  // T: Total Service Potential = Unit Active * 4
  const totalServicePotential = unitActive * 4;

  const inputtedBy = String(payload.inputtedBy || 'guest').trim();
  const now = new Date();

  // Urutan Kolom A - Y (25 Kolom)
  const rowValues = [
    cabang,                       // A: Cabang (text)
    "'" + periode,                // B: Periode (month YYYY-MM)
    unitActive,                   // C: Unit Active (integer)
    unitFreePmAvailable,          // D: Unit Free PM Available (integer)
    unitFreePmExecution,          // E: Unit Free PM Execution (integer)
    unitFreePmExecutionRate,      // F: Unit Free PM Execution Rate (percentage)
    ppmQuotation,                 // G: PPM Quotation (price Rp)
    ppmPo,                        // H: PPM PO (price Rp)
    ppmInvoiced,                  // I: PPM Invoiced (integer)
    woOutstanding,                // J: WO Outstanding (integer)
    woClosedInvoiced,             // K: WO Closed / Invoiced (integer)
    totalOfMechanics,             // L: Total of Mechanics (integer)
    averageMechanicAvailability,  // M: Average Mechanic Availability (integer)
    labourRevenue,                // N: Labour Revenue (price Rp)
    averageHourlyLabourRevenue,   // O: Average Hourly Labour Revenue (price Rp)
    totalMechanicAvailability,    // P: Total Mechanic Availability (integer)
    totalClosedInvoiced,          // Q: Total Closed / Invoiced (integer)
    totalWip,                     // R: Total WIP (integer)
    totalJtcClosedInvoiced,       // S: Total JTC Closed / Invoiced (integer)
    totalServicePotential,        // T: Total Service Potential (integer = Unit Active * 4)
    totalRework,                  // U: Total Rework (integer)
    reworkRevenue,                // V: Rework Revenue (price Rp)
    inputtedBy,                   // W: Inputted By (text)
    now,                          // X: Last Update (datetime)
    revenueWarranty               // Y: Revenue Warranty (price Rp)
  ];

  // Cek apakah data Cabang + Periode sudah ada (Upsert)
  const lastRow = sheet.getLastRow();
  let targetRow = -1;

  if (lastRow > 1) {
    const existingData = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (let i = 0; i < existingData.length; i++) {
      const rowCab = String(existingData[i][0]).trim().toLowerCase();
      let rowPer = existingData[i][1] instanceof Date 
        ? Utilities.formatDate(existingData[i][1], Session.getScriptTimeZone(), 'yyyy-MM')
        : String(existingData[i][1]).trim().substring(0, 7);

      if (rowCab === cabang.toLowerCase() && rowPer === periode) {
        targetRow = i + 2;
        break;
      }
    }
  }

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, 25).setValues([rowValues]);
    return "Data Service cabang " + cabang + " (" + periode + ") berhasil diperbarui!";
  } else {
    sheet.appendRow(rowValues);
    return "Data Service cabang " + cabang + " (" + periode + ") berhasil disimpan!";
  }
}





// ================= MODULE: AUTENTIKASI USERS =================

// 1. Verifikasi kredensial Login dari tab 'users'
function authenticateUser(username, pin) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('users');
  if (!sheet) {
    return { success: false, message: "Tab sheet 'users' belum dibuat di spreadsheet!" };
  }

  var data = sheet.getDataRange().getValues();
  var cleanUser = String(username).trim().toLowerCase();
  var cleanPin = String(pin).trim();

  for (var i = 1; i < data.length; i++) {
    var dbUser = String(data[i][0] || '').trim().toLowerCase();
    var dbPin = String(data[i][1] || '').trim();
    var role = String(data[i][2] || 'user').trim().toLowerCase();
    var cabang = String(data[i][3] || '').trim();
    var nama = String(data[i][4] || dbUser).trim();

    if (dbUser === cleanUser && dbPin === cleanPin) {
      return {
        success: true,
        user: {
          username: dbUser,
          role: role,
          cabang: cabang,
          nama: nama
        }
      };
    }
  }

  return { success: false, message: "Username atau PIN salah! Silakan periksa kembali." };
}

// 2. Middleware Server Proteksi Input KPI Part
// Tambahkan validasi ini di dalam savePartData(form):
function validateUserBranchAccess(userRole, userCabang, targetCabang) {
  if (userRole === 'admin') return true;
  return String(userCabang).trim().toLowerCase() === String(targetCabang).trim().toLowerCase();
}


// =========================================================================
// MODUL LAPORAN PERJALANAN SPPD (TAB: sppd | KOLOM A - J)
// =========================================================================

function getSppdData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('sppd');
  var allCabang = getCabangList();
  if (!sheet) return { records: [], allCabang: allCabang };

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { records: [], allCabang: allCabang };

  var data = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  var records = [];

  function formatDateTimeStr(val) {
    if (!val) return '';
    if (val instanceof Date) {
      return Utilities.formatDate(val, "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
    }
    return String(val).trim();
  }

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var sppdId = String(row[0] || '').trim();
    if (!sppdId || sppdId.toLowerCase() === 'sppd id') continue;

    records.push({
      rowIndex: i + 2,
      sppdId: sppdId,
      nomorSppd: String(row[1] || '').trim(),
      cabang: String(row[2] || '').trim(),
      namaPic: String(row[3] || '').trim(),
      checkpoint: String(row[4] || '').trim(),
      customer: String(row[5] || '').trim(),
      waktu: formatDateTimeStr(row[6]),
      latLong: String(row[7] || '').trim(),
      catatan: String(row[8] || '').trim(),
      createdAt: formatDateTimeStr(row[9])
    });
  }

  return { records: records, allCabang: allCabang };
}

function saveSppdBatch(items) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('sppd');

  if (!sheet) {
    sheet = ss.insertSheet('sppd');
    sheet.appendRow([
      'SPPD ID', 'Nomor SPPD', 'Cabang', 'Nama PIC', 'Checkpoint',
      'Customer', 'Waktu', 'Lat Long', 'Catatan', 'Created At'
    ]);
  }

  var list = Array.isArray(items) ? items : [items];
  if (list.length === 0) return { success: true, savedCount: 0 };

  var existingKeys = {};
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var existing = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
    for (var i = 0; i < existing.length; i++) {
      var wStr = existing[i][6] instanceof Date
        ? Utilities.formatDate(existing[i][6], "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss")
        : String(existing[i][6] || '').trim();
      var key = String(existing[i][0] || '').trim() + '|' + String(existing[i][4] || '').trim() + '|' + wStr;
      existingKeys[key] = true;
    }
  }

  var createdAt = getAuditTimestamp();
  var rowsToInsert = [];

  for (var j = 0; j < list.length; j++) {
    var item = list[j];
    if (!item || !item.sppdId) continue;

    var keyNew = String(item.sppdId).trim() + '|' + String(item.checkpoint || '').trim() + '|' + String(item.waktu || '').trim();
    if (existingKeys[keyNew]) continue;
    existingKeys[keyNew] = true;

    rowsToInsert.push([
      String(item.sppdId).trim(),
      String(item.nomorSppd || '').trim(),
      String(item.cabang || '').trim(),
      String(item.namaPic || '').trim(),
      String(item.checkpoint || '').trim(),
      String(item.customer || '').trim(),
      String(item.waktu || '').trim(),
      String(item.latLong || '').trim(),
      String(item.catatan || '').trim(),
      createdAt
    ]);
  }

  if (rowsToInsert.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rowsToInsert.length, 10).setValues(rowsToInsert);
  }

  return { success: true, savedCount: rowsToInsert.length };
}

function updateSppdNomor(sppdId, newNomorSppd) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('sppd');
  if (!sheet) {
    return { success: false, message: "Tab sheet 'sppd' tidak ditemukan!" };
  }

  var targetId = String(sppdId || '').trim();
  var newNomor = String(newNomorSppd || '').trim();
  if (!targetId || !newNomor) {
    return { success: false, message: "SPPD ID dan Nomor SPPD tidak boleh kosong." };
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { success: false, message: "Belum ada data di sheet sppd." };
  }

  var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var updatedCount = 0;

  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === targetId) {
      sheet.getRange(i + 2, 2).setValue(newNomor);
      updatedCount++;
    }
  }

  return {
    success: true,
    updatedCount: updatedCount,
    message: "Nomor SPPD berhasil diperbarui menjadi " + newNomor + "."
  };
}


// =========================================================================
// MODUL WARRANTY & FREE PM (SPREADSHEET TERPISAH)
// =========================================================================

var WARRANTY_SPREADSHEET_ID = '1sLJt9Ci_WNmjXmZPSPDkl3sRTTUvcz-BkD_L61ERG_U';

function getWarrantySpreadsheet_() {
  return SpreadsheetApp.openById(WARRANTY_SPREADSHEET_ID);
}

function cleanWarrantyCell_(val) {
  if (val === undefined || val === null) return '';
  return String(val).replace(/[\u202a\u202c\ufeff]/g, '').trim();
}

function normalizeWarrantyDate_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return '';
    var yr = val.getFullYear();
    if (yr < 1900) return '';
    return Utilities.formatDate(val, "Asia/Jakarta", "yyyy-MM-dd");
  }
  var s = cleanWarrantyCell_(val);
  if (!s || s === '0000-00-00' || s.indexOf('0000-00-00') === 0) return '';
  return s.substring(0, 10);
}

function getNextWarrantyId_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 1;
  var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var maxId = 0;
  for (var i = 0; i < ids.length; i++) {
    var num = parseInt(cleanWarrantyCell_(ids[i][0]), 10);
    if (!isNaN(num) && num > maxId) maxId = num;
  }
  return maxId + 1;
}

function getWarrantyData() {
  var ss = getWarrantySpreadsheet_();
  var allCabang = getCabangList();

  // 1. Customer (A-G: cust_id, cust_name, cust_branch, cust_address, cust_email, cust_pic, cust_group)
  var customers = [];
  var shCust = ss.getSheetByName('customer');
  if (shCust && shCust.getLastRow() >= 2) {
    var cData = shCust.getRange(2, 1, shCust.getLastRow() - 1, 7).getValues();
    for (var i = 0; i < cData.length; i++) {
      var cid = cleanWarrantyCell_(cData[i][0]);
      var cname = cleanWarrantyCell_(cData[i][1]);
      if (!cid && !cname) continue;
      if (cid.toLowerCase() === 'cust_id') continue;
      customers.push({
        custId: cid,
        custName: cname,
        custBranch: cleanWarrantyCell_(cData[i][2]),
        custAddress: cleanWarrantyCell_(cData[i][3]),
        custEmail: cleanWarrantyCell_(cData[i][4]),
        custPic: cleanWarrantyCell_(cData[i][5]),
        custGroup: cleanWarrantyCell_(cData[i][6])
      });
    }
  }

  // 2. Unit (A-I: unit_id, cust_id, unit_type, unit_sn, unit_en, unit_deliv, unit_pm1, unit_pm2, unit_pm3)
  var units = [];
  var shUnit = ss.getSheetByName('unit');
  if (shUnit && shUnit.getLastRow() >= 2) {
    var uData = shUnit.getRange(2, 1, shUnit.getLastRow() - 1, 9).getValues();
    for (var j = 0; j < uData.length; j++) {
      var uid = cleanWarrantyCell_(uData[j][0]);
      var usn = cleanWarrantyCell_(uData[j][3]);
      if (!uid && !usn) continue;
      if (uid.toLowerCase() === 'unit_id') continue;
      units.push({
        unitId: uid,
        custId: cleanWarrantyCell_(uData[j][1]),
        unitType: cleanWarrantyCell_(uData[j][2]),
        unitSn: usn,
        unitEn: cleanWarrantyCell_(uData[j][4]),
        unitDeliv: normalizeWarrantyDate_(uData[j][5]),
        unitPm1: normalizeWarrantyDate_(uData[j][6]),
        unitPm2: normalizeWarrantyDate_(uData[j][7]),
        unitPm3: normalizeWarrantyDate_(uData[j][8])
      });
    }
  }

  // 3. PM (A-P: pm_id, cust_id, unit_sn, user_branch, pm_plan1..3, pm_actual1..3, pm_hm1..3, pm_wo1..3)
  var pms = [];
  var shPm = ss.getSheetByName('pm');
  if (shPm && shPm.getLastRow() >= 2) {
    var pData = shPm.getRange(2, 1, shPm.getLastRow() - 1, 16).getValues();
    for (var k = 0; k < pData.length; k++) {
      var pid = cleanWarrantyCell_(pData[k][0]);
      var psn = cleanWarrantyCell_(pData[k][2]);
      if (!pid && !psn) continue;
      if (pid.toLowerCase() === 'pm_id') continue;
      pms.push({
        pmId: pid,
        custId: cleanWarrantyCell_(pData[k][1]),
        unitSn: psn,
        userBranch: cleanWarrantyCell_(pData[k][3]),
        pmPlan1: normalizeWarrantyDate_(pData[k][4]),
        pmActual1: normalizeWarrantyDate_(pData[k][5]),
        pmHm1: cleanWarrantyCell_(pData[k][6]),
        pmWo1: cleanWarrantyCell_(pData[k][7]),
        pmPlan2: normalizeWarrantyDate_(pData[k][8]),
        pmActual2: normalizeWarrantyDate_(pData[k][9]),
        pmHm2: cleanWarrantyCell_(pData[k][10]),
        pmWo2: cleanWarrantyCell_(pData[k][11]),
        pmPlan3: normalizeWarrantyDate_(pData[k][12]),
        pmActual3: normalizeWarrantyDate_(pData[k][13]),
        pmHm3: cleanWarrantyCell_(pData[k][14]),
        pmWo3: cleanWarrantyCell_(pData[k][15])
      });
    }
  }

  return {
    customers: customers,
    units: units,
    pms: pms,
    allCabang: allCabang
  };
}

function saveWarrantyCustomer(payload) {
  var ss = getWarrantySpreadsheet_();
  var sheet = ss.getSheetByName('customer');
  if (!sheet) throw new Error("Tab 'customer' tidak ditemukan di spreadsheet Warranty.");

  var custId = cleanWarrantyCell_(payload.custId);
  var rowValues = [
    custId,
    cleanWarrantyCell_(payload.custName),
    cleanWarrantyCell_(payload.custBranch),
    cleanWarrantyCell_(payload.custAddress),
    cleanWarrantyCell_(payload.custEmail),
    cleanWarrantyCell_(payload.custPic),
    cleanWarrantyCell_(payload.custGroup)
  ];

  var targetRow = -1;
  if (custId !== '') {
    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (cleanWarrantyCell_(ids[i][0]) === custId) {
          targetRow = i + 2;
          break;
        }
      }
    }
  }

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, 7).setValues([rowValues]);
    return { success: true, custId: custId, message: "Data customer berhasil diperbarui!" };
  } else {
    var newId = custId !== '' ? custId : String(getNextWarrantyId_(sheet));
    rowValues[0] = newId;
    sheet.appendRow(rowValues);
    return { success: true, custId: newId, message: "Customer baru berhasil ditambahkan!" };
  }
}

function deleteWarrantyCustomer(custId) {
  var ss = getWarrantySpreadsheet_();
  var sheet = ss.getSheetByName('customer');
  if (!sheet) return { success: false, message: "Tab 'customer' tidak ditemukan." };

  var targetId = cleanWarrantyCell_(custId);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false, message: "Data customer kosong." };

  var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (cleanWarrantyCell_(ids[i][0]) === targetId) {
      sheet.deleteRow(i + 2);
      return { success: true, message: "Data customer berhasil dihapus." };
    }
  }
  return { success: false, message: "Customer ID tidak ditemukan." };
}

function saveWarrantyUnit(payload) {
  var ss = getWarrantySpreadsheet_();
  var sheet = ss.getSheetByName('unit');
  if (!sheet) throw new Error("Tab 'unit' tidak ditemukan di spreadsheet Warranty.");

  var unitId = cleanWarrantyCell_(payload.unitId);
  var rowValues = [
    unitId,
    cleanWarrantyCell_(payload.custId),
    cleanWarrantyCell_(payload.unitType),
    cleanWarrantyCell_(payload.unitSn),
    cleanWarrantyCell_(payload.unitEn),
    cleanWarrantyCell_(payload.unitDeliv),
    cleanWarrantyCell_(payload.unitPm1),
    cleanWarrantyCell_(payload.unitPm2),
    cleanWarrantyCell_(payload.unitPm3)
  ];

  var targetRow = -1;
  if (unitId !== '') {
    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (cleanWarrantyCell_(ids[i][0]) === unitId) {
          targetRow = i + 2;
          break;
        }
      }
    }
  }

  if (targetRow > 0) {
    var oldSnUnit = cleanWarrantyCell_(payload.oldUnitSn || sheet.getRange(targetRow, 4).getValue()).toUpperCase();
    var newSnUnit = cleanWarrantyCell_(payload.unitSn).toUpperCase();
    sheet.getRange(targetRow, 1, 1, 9).setValues([rowValues]);

    // Sinkronkan perubahan cust_id, unit_sn, dan jadwal PM1-PM3 ke tab 'pm'
    var shPmSync = ss.getSheetByName('pm');
    if (shPmSync && shPmSync.getLastRow() >= 2 && (oldSnUnit || newSnUnit)) {
      var pmLast = shPmSync.getLastRow();
      var pmRows = shPmSync.getRange(2, 1, pmLast - 1, 16).getValues();
      for (var pIdx = 0; pIdx < pmRows.length; pIdx++) {
        var rowSn = cleanWarrantyCell_(pmRows[pIdx][2]).toUpperCase();
        if (rowSn && (rowSn === oldSnUnit || rowSn === newSnUnit)) {
          var targetPmRow = pIdx + 2;
          shPmSync.getRange(targetPmRow, 2).setValue(cleanWarrantyCell_(payload.custId));
          shPmSync.getRange(targetPmRow, 3).setValue(cleanWarrantyCell_(payload.unitSn));
          shPmSync.getRange(targetPmRow, 5).setValue(cleanWarrantyCell_(payload.unitPm1));
          shPmSync.getRange(targetPmRow, 9).setValue(cleanWarrantyCell_(payload.unitPm2));
          shPmSync.getRange(targetPmRow, 13).setValue(cleanWarrantyCell_(payload.unitPm3));
        }
      }
    }
    return { success: true, unitId: unitId, message: "Data unit berhasil diperbarui & disinkronkan ke PM!" };
  } else {
    var newId = unitId !== '' ? unitId : String(getNextWarrantyId_(sheet));
    rowValues[0] = newId;
    sheet.appendRow(rowValues);

    if (payload.autoCreatePm) {
      var shPm = ss.getSheetByName('pm');
      if (shPm) {
        var newPmId = String(getNextWarrantyId_(shPm));
        shPm.appendRow([
          newPmId,
          cleanWarrantyCell_(payload.custId),
          cleanWarrantyCell_(payload.unitSn),
          cleanWarrantyCell_(payload.userBranch),
          cleanWarrantyCell_(payload.unitPm1), '', '', '',
          cleanWarrantyCell_(payload.unitPm2), '', '', '',
          cleanWarrantyCell_(payload.unitPm3), '', '', ''
        ]);
      }
    }
    return { success: true, unitId: newId, message: "Unit baru berhasil ditambahkan!" };
  }
}

function deleteWarrantyUnit(unitId) {
  var ss = getWarrantySpreadsheet_();
  var sheet = ss.getSheetByName('unit');
  if (!sheet) return { success: false, message: "Tab 'unit' tidak ditemukan." };

  var targetId = cleanWarrantyCell_(unitId);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false, message: "Data unit kosong." };

  var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (cleanWarrantyCell_(ids[i][0]) === targetId) {
      sheet.deleteRow(i + 2);
      return { success: true, message: "Data unit berhasil dihapus." };
    }
  }
  return { success: false, message: "Unit ID tidak ditemukan." };
}

function saveWarrantyPm(payload) {
  var ss = getWarrantySpreadsheet_();
  var sheet = ss.getSheetByName('pm');
  if (!sheet) throw new Error("Tab 'pm' tidak ditemukan di spreadsheet Warranty.");

  var pmId = cleanWarrantyCell_(payload.pmId);
  var rowValues = [
    pmId,
    cleanWarrantyCell_(payload.custId),
    cleanWarrantyCell_(payload.unitSn),
    cleanWarrantyCell_(payload.userBranch),
    cleanWarrantyCell_(payload.pmPlan1),
    cleanWarrantyCell_(payload.pmActual1),
    cleanWarrantyCell_(payload.pmHm1),
    cleanWarrantyCell_(payload.pmWo1),
    cleanWarrantyCell_(payload.pmPlan2),
    cleanWarrantyCell_(payload.pmActual2),
    cleanWarrantyCell_(payload.pmHm2),
    cleanWarrantyCell_(payload.pmWo2),
    cleanWarrantyCell_(payload.pmPlan3),
    cleanWarrantyCell_(payload.pmActual3),
    cleanWarrantyCell_(payload.pmHm3),
    cleanWarrantyCell_(payload.pmWo3)
  ];

  var targetRow = -1;
  if (pmId !== '') {
    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (cleanWarrantyCell_(ids[i][0]) === pmId) {
          targetRow = i + 2;
          break;
        }
      }
    }
  }

  if (targetRow > 0) {
    var oldSnPm = cleanWarrantyCell_(payload.oldUnitSn || sheet.getRange(targetRow, 3).getValue()).toUpperCase();
    var newSnPm = cleanWarrantyCell_(payload.unitSn).toUpperCase();
    sheet.getRange(targetRow, 1, 1, 16).setValues([rowValues]);

    // Sinkronkan perubahan cust_id, unit_sn, dan plan PM1-PM3 ke tab 'unit'
    var shUnitSync = ss.getSheetByName('unit');
    if (shUnitSync && shUnitSync.getLastRow() >= 2 && (oldSnPm || newSnPm)) {
      var uLast = shUnitSync.getLastRow();
      var uRows = shUnitSync.getRange(2, 1, uLast - 1, 9).getValues();
      for (var uIdx = 0; uIdx < uRows.length; uIdx++) {
        var uRowSn = cleanWarrantyCell_(uRows[uIdx][3]).toUpperCase();
        if (uRowSn && (uRowSn === oldSnPm || uRowSn === newSnPm)) {
          var targetUnitRow = uIdx + 2;
          shUnitSync.getRange(targetUnitRow, 2).setValue(cleanWarrantyCell_(payload.custId));
          shUnitSync.getRange(targetUnitRow, 4).setValue(cleanWarrantyCell_(payload.unitSn));
          shUnitSync.getRange(targetUnitRow, 7).setValue(cleanWarrantyCell_(payload.pmPlan1));
          shUnitSync.getRange(targetUnitRow, 8).setValue(cleanWarrantyCell_(payload.pmPlan2));
          shUnitSync.getRange(targetUnitRow, 9).setValue(cleanWarrantyCell_(payload.pmPlan3));
        }
      }
    }
    return { success: true, pmId: pmId, message: "Data Warranty / Free PM berhasil diperbarui & disinkronkan ke Unit!" };
  } else {
    var newId = pmId !== '' ? pmId : String(getNextWarrantyId_(sheet));
    rowValues[0] = newId;
    sheet.appendRow(rowValues);
    return { success: true, pmId: newId, message: "Data Warranty / Free PM baru berhasil ditambahkan!" };
  }
}

function deleteWarrantyPm(pmId) {
  var ss = getWarrantySpreadsheet_();
  var sheet = ss.getSheetByName('pm');
  if (!sheet) return { success: false, message: "Tab 'pm' tidak ditemukan." };

  var targetId = cleanWarrantyCell_(pmId);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false, message: "Data PM kosong." };

  var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (cleanWarrantyCell_(ids[i][0]) === targetId) {
      sheet.deleteRow(i + 2);
      return { success: true, message: "Data Warranty / Free PM berhasil dihapus." };
    }
  }
  return { success: false, message: "PM ID tidak ditemukan." };
}


// =========================================================================
// MODUL TECHNICAL DOCUMENT (GOOGLE DRIVE FOLDER EXPLORER)
// =========================================================================

var TECH_DOC_ROOT_FOLDER_ID = '1NQMKXOGpnFJIzv3p6l0_isVEy6v-EYGM';

function detectTechDocType_(name, mimeType) {
  var lower = String(name || '').toLowerCase();
  var mime = String(mimeType || '').toLowerCase();
  if (mime.indexOf('pdf') !== -1 || lower.endsWith('.pdf')) return 'pdf';
  if (mime.indexOf('spreadsheet') !== -1 || mime.indexOf('excel') !== -1 || lower.endsWith('.xlsx') || lower.endsWith('.xls') || lower.endsWith('.csv')) return 'excel';
  if (mime.indexOf('document') !== -1 || mime.indexOf('word') !== -1 || lower.endsWith('.docx') || lower.endsWith('.doc')) return 'word';
  if (mime.indexOf('image/') !== -1 || lower.endsWith('.png') || lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image';
  return 'other';
}

function collectTechDocFiles_(folder, brand, series, category, outFiles) {
  var files = folder.getFiles();
  while (files.hasNext()) {
    var f = files.next();
    var fname = f.getName();
    var mime = f.getMimeType();
    outFiles.push({
      id: f.getId(),
      name: fname,
      type: detectTechDocType_(fname, mime),
      size: f.getSize(),
      updated: Utilities.formatDate(f.getLastUpdated(), "Asia/Jakarta", "yyyy-MM-dd"),
      brand: brand,
      series: series,
      category: category
    });
  }
  var subs = folder.getFolders();
  while (subs.hasNext()) {
    collectTechDocFiles_(subs.next(), brand, series, category, outFiles);
  }
}

function getTechDocIndex(forceRefresh) {
  var cache = CacheService.getScriptCache();
  var cacheKey = 'tech_doc_index_v1';
  if (!forceRefresh) {
    var cached = cache.get(cacheKey);
    if (cached) {
      try {
        return JSON.parse(cached);
      } catch (e) {}
    }
  }

  var root = DriveApp.getFolderById(TECH_DOC_ROOT_FOLDER_ID);
  var files = [];
  var brands = [];

  var brandFolders = root.getFolders();
  while (brandFolders.hasNext()) {
    var bf = brandFolders.next();
    var brandName = bf.getName();
    var seriesSet = {};

    // File langsung di folder Brand
    var bDirect = bf.getFiles();
    while (bDirect.hasNext()) {
      var f1 = bDirect.next();
      seriesSet['Umum'] = true;
      files.push({
        id: f1.getId(),
        name: f1.getName(),
        type: detectTechDocType_(f1.getName(), f1.getMimeType()),
        size: f1.getSize(),
        updated: Utilities.formatDate(f1.getLastUpdated(), "Asia/Jakarta", "yyyy-MM-dd"),
        brand: brandName,
        series: 'Umum',
        category: 'Lainnya'
      });
    }

    var seriesFolders = bf.getFolders();
    while (seriesFolders.hasNext()) {
      var sf = seriesFolders.next();
      var seriesName = sf.getName();
      seriesSet[seriesName] = true;

      // File langsung di folder Series
      var sDirect = sf.getFiles();
      while (sDirect.hasNext()) {
        var f2 = sDirect.next();
        files.push({
          id: f2.getId(),
          name: f2.getName(),
          type: detectTechDocType_(f2.getName(), f2.getMimeType()),
          size: f2.getSize(),
          updated: Utilities.formatDate(f2.getLastUpdated(), "Asia/Jakarta", "yyyy-MM-dd"),
          brand: brandName,
          series: seriesName,
          category: 'Lainnya'
        });
      }

      // Subfolder Kategori (Catalog, Form, Manual, dll)
      var catFolders = sf.getFolders();
      while (catFolders.hasNext()) {
        var cf = catFolders.next();
        collectTechDocFiles_(cf, brandName, seriesName, cf.getName(), files);
      }
    }

    brands.push({
      name: brandName,
      series: Object.keys(seriesSet).sort()
    });
  }

  brands.sort(function (a, b) { return a.name.localeCompare(b.name); });
  files.sort(function (a, b) { return a.name.localeCompare(b.name); });

  var result = {
    brands: brands,
    files: files,
    syncedAt: Utilities.formatDate(new Date(), "Asia/Jakarta", "dd-MM-yyyy HH:mm")
  };

  try {
    var serialized = JSON.stringify(result);
    if (serialized.length < 95000) {
      cache.put(cacheKey, serialized, 1800);
    }
  } catch (e) {}

  return result;
}