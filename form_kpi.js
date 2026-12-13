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
      updateSppdNomor: updateSppdNomor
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