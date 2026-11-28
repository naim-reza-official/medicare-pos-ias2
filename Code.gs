const SHEET_NAMES = {
  CATALOG: "Catalog",
  BATCHES: "Batches",
  SALES: "Sales",
  LEDGER: "Ledger",
  CUSTOMERS: "Customers",
  SETTINGS: "Settings"
};

function doGet(e) {
  ensureSheetsInitialized();
  ensureDailyExpiryTrigger();
  return HtmlService.createHtmlOutputFromFile("index")
    .setTitle("MediCare POS & Ledger")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getHostedOwnerEmail() {
  try {
    const ssOwner = SpreadsheetApp.getActiveSpreadsheet().getOwner();
    if (ssOwner && ssOwner.getEmail()) {
      return ssOwner.getEmail().trim();
    }
  } catch (e) {}

  try {
    const ownerEmail = Session.getEffectiveUser().getEmail();
    if (ownerEmail && ownerEmail.indexOf("@") !== -1) {
      return ownerEmail.trim();
    }
  } catch (e) {}

  try {
    const activeEmail = Session.getActiveUser().getEmail();
    if (activeEmail && activeEmail.indexOf("@") !== -1) {
      return activeEmail.trim();
    }
  } catch (e) {}

  return "";
}

function ensureDailyExpiryTrigger() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    const exists = triggers.some(function(t) {
      return t.getHandlerFunction() === "checkDailyExpiryAlerts";
    });
    if (!exists) {
      ScriptApp.newTrigger("checkDailyExpiryAlerts")
        .timeBased()
        .everyDays(1)
        .atHour(10)
        .create();
    }
  } catch (e) {}
}

function getCacheVersion() {
  const props = PropertiesService.getScriptProperties();
  let ver = props.getProperty("CACHE_VERSION");
  if (!ver) {
    ver = String(Date.now());
    props.setProperty("CACHE_VERSION", ver);
  }
  return ver;
}

function bumpCacheVersion() {
  const ver = String(Date.now());
  PropertiesService.getScriptProperties().setProperty("CACHE_VERSION", ver);
  return ver;
}

function getTodayStr() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
}

function getNowTimeStr() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "hh:mm a");
}

function formatDateCell(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(val).trim();
}

function normalizePhone(val) {
  let p = String(val || "").trim().replace(/^'+/, "");
  if (!p) return "";
  if (/^1[3-9]\d{8}$/.test(p)) {
    p = "0" + p;
  }
  return p;
}

function getFieldCI(obj, candidates, fallback) {
  if (!obj) return fallback;
  const keys = Object.keys(obj);
  for (let i = 0; i < candidates.length; i++) {
    const target = candidates[i].toLowerCase();
    for (let j = 0; j < keys.length; j++) {
      if (String(keys[j]).trim().toLowerCase() === target) {
        const val = obj[keys[j]];
        if (val !== "" && val !== undefined && val !== null) {
          return val;
        }
      }
    }
  }
  return fallback;
}

function setFieldCI(obj, candidates, value) {
  const keys = Object.keys(obj);
  for (let i = 0; i < candidates.length; i++) {
    const target = candidates[i].toLowerCase();
    for (let j = 0; j < keys.length; j++) {
      if (String(keys[j]).trim().toLowerCase() === target) {
        obj[keys[j]] = value;
        return;
      }
    }
  }
  obj[candidates[0]] = value;
}

function ensureSheetsInitialized() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const schemas = [
    {
      name: SHEET_NAMES.CATALOG,
      headers: ["ID", "Company", "Name", "Generic", "PcsPerStrip", "StripsPerBox", "SellPrice", "MinStock", "Image", "LowAlertSent"]
    },
    {
      name: SHEET_NAMES.BATCHES,
      headers: ["BatchNo", "Date", "Company", "MedId", "MedName", "Generic", "InitialQty", "RemainingQty", "GrossUnitCost", "CommRate", "NetUnitCost", "Expiry", "AlertDays", "PurchaseUnitLabel", "ExpiryAlertSent"]
    },
    {
      name: SHEET_NAMES.SALES,
      headers: ["InvoiceNo", "Date", "Time", "CustomerPhone", "CustomerName", "Subtotal", "Discount", "GrandTotal", "CashReceived", "ChangeAmount", "RetailMarkup", "RealizedComm", "GrossProfit", "Status", "ItemsJSON"]
    },
    {
      name: SHEET_NAMES.LEDGER,
      headers: ["Date", "Type", "Reference", "Party", "Details", "Debit", "Credit", "ProfitImpact"]
    },
    {
      name: SHEET_NAMES.CUSTOMERS,
      headers: ["Phone", "Name", "LastVisit"]
    },
    {
      name: SHEET_NAMES.SETTINGS,
      headers: ["Key", "Value"]
    }
  ];

  schemas.forEach(function(sc) {
    let sh = ss.getSheetByName(sc.name);
    if (!sh) {
      sh = ss.insertSheet(sc.name);
      sh.appendRow(sc.headers);
      sh.setFrozenRows(1);
    } else {
      const lastCol = Math.max(1, sh.getLastColumn());
      const existingHeaders = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) {
        return String(h).trim();
      });
      sc.headers.forEach(function(h) {
        const exists = existingHeaders.some(function(eh) {
          return eh.toLowerCase() === h.toLowerCase();
        });
        if (!exists) {
          sh.getRange(1, sh.getLastColumn() + 1).setValue(h);
        }
      });
    }
  });

  const setSh = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (setSh.getLastRow() <= 1) {
    setSh.appendRow(["shopName", "MediCare Model Pharmacy"]);
    setSh.appendRow(["shopPhone", "+880 1711-000000"]);
    setSh.appendRow(["shopAddress", "Dhaka, Bangladesh"]);
    setSh.appendRow(["shopFooter", "Thank you for your visit."]);
  }
}

function readSheetObjects(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0].map(function(h) { return String(h).trim(); });
  const rows = [];
  for (let i = 1; i < data.length; i++) {
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      if (headers[j]) {
        obj[headers[j]] = data[i][j];
      }
    }
    rows.push(obj);
  }
  return rows;
}

function writeSheetPreservingHeaders(sheet, defaultHeaders, objects) {
  const lastCol = sheet.getLastColumn();
  let headers = defaultHeaders;
  if (lastCol > 0) {
    const existing = sheet.getRange(1, 1, 1, lastCol).getValues()[0]
      .map(function(h) { return String(h).trim(); })
      .filter(Boolean);
    if (existing.length > 0) {
      headers = existing;
    }
  }

  sheet.clearContents();
  const matrix = [headers];
  objects.forEach(function(obj) {
    matrix.push(headers.map(function(h) {
      const val = getFieldCI(obj, [h], "");
      return val !== undefined && val !== null ? val : "";
    }));
  });

  sheet.getRange(1, 1, matrix.length, headers.length).setValues(matrix);
  sheet.setFrozenRows(1);

  if (matrix.length > 1) {
    headers.forEach(function(h, idx) {
      if (h.toLowerCase() === "phone" || h.toLowerCase() === "customerphone") {
        sheet.getRange(2, idx + 1, matrix.length - 1, 1).setNumberFormat("@");
      }
    });
  }
}

function getAllAppData() {
  ensureSheetsInitialized();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const catalogRows = readSheetObjects(ss.getSheetByName(SHEET_NAMES.CATALOG));
  const catalog = catalogRows.map(function(r) {
    const minVal = getFieldCI(r, ["MinStock"], 20);
    return {
      id: Number(getFieldCI(r, ["ID", "MedId", "MedID"], 0)),
      company: String(getFieldCI(r, ["Company"], "")),
      name: String(getFieldCI(r, ["Name", "MedName"], "")),
      generic: String(getFieldCI(r, ["Generic"], "")),
      pcsPerStrip: Math.max(1, Number(getFieldCI(r, ["PcsPerStrip"], 1)) || 1),
      stripsPerBox: Math.max(1, Number(getFieldCI(r, ["StripsPerBox"], 1)) || 1),
      sellPrice: Number(getFieldCI(r, ["SellPrice"], 0)) || 0,
      minStock: minVal !== "" ? Number(minVal) : 20,
      img: String(getFieldCI(r, ["Image", "Img"], "")),
      lowAlertSent: String(getFieldCI(r, ["LowAlertSent"], "")) === "YES"
    };
  }).filter(function(c) { return c.id > 0; });

  const batchRows = readSheetObjects(ss.getSheetByName(SHEET_NAMES.BATCHES));
  const batches = batchRows.map(function(r) {
    return {
      batchNo: String(getFieldCI(r, ["BatchNo"], "")),
      date: formatDateCell(getFieldCI(r, ["Date"], "")),
      company: String(getFieldCI(r, ["Company"], "")),
      medId: Number(getFieldCI(r, ["MedId", "MedID", "ID"], 0)),
      medName: String(getFieldCI(r, ["MedName", "Name"], "")),
      generic: String(getFieldCI(r, ["Generic"], "")),
      initialQty: Number(getFieldCI(r, ["InitialQty"], 0)) || 0,
      remainingQty: Number(getFieldCI(r, ["RemainingQty"], 0)) || 0,
      grossUnitCost: Number(getFieldCI(r, ["GrossUnitCost"], 0)) || 0,
      commRate: Number(getFieldCI(r, ["CommRate"], 0)) || 0,
      netUnitCost: Number(getFieldCI(r, ["NetUnitCost"], 0)) || 0,
      expiry: formatDateCell(getFieldCI(r, ["Expiry"], "")),
      alertDays: Number(getFieldCI(r, ["AlertDays"], 15)) || 15,
      purchaseUnitLabel: String(getFieldCI(r, ["PurchaseUnitLabel"], "")),
      expiryAlertSent: String(getFieldCI(r, ["ExpiryAlertSent"], "")) === "YES"
    };
  });

  const salesRows = readSheetObjects(ss.getSheetByName(SHEET_NAMES.SALES));
  const sales = salesRows.map(function(r) {
    let items = [];
    try { items = JSON.parse(getFieldCI(r, ["ItemsJSON"], "[]")); } catch (e) {}
    const gTotal = Number(getFieldCI(r, ["GrandTotal"], 0)) || 0;
    const rawCash = getFieldCI(r, ["CashReceived"], "");
    const cRec = rawCash !== "" ? Number(rawCash) : gTotal;
    const rawChg = getFieldCI(r, ["ChangeAmount"], "");
    const chgAmt = rawChg !== "" ? Number(rawChg) : Math.max(0, cRec - gTotal);

    return {
      invoiceNo: String(getFieldCI(r, ["InvoiceNo"], "")),
      date: formatDateCell(getFieldCI(r, ["Date"], "")),
      time: String(getFieldCI(r, ["Time"], "")),
      customerPhone: normalizePhone(getFieldCI(r, ["CustomerPhone"], "")),
      customerName: String(getFieldCI(r, ["CustomerName"], "")),
      subtotal: Number(getFieldCI(r, ["Subtotal"], 0)) || 0,
      discount: Number(getFieldCI(r, ["Discount"], 0)) || 0,
      grandTotal: gTotal,
      cashReceived: cRec,
      changeAmount: chgAmt,
      retailMarkup: Number(getFieldCI(r, ["RetailMarkup"], 0)) || 0,
      realizedComm: Number(getFieldCI(r, ["RealizedComm"], 0)) || 0,
      grossProfit: Number(getFieldCI(r, ["GrossProfit"], 0)) || 0,
      status: String(getFieldCI(r, ["Status"], "Completed")),
      items: items
    };
  }).reverse();

  const ledgerRows = readSheetObjects(ss.getSheetByName(SHEET_NAMES.LEDGER));
  const ledger = ledgerRows.map(function(r) {
    return {
      date: formatDateCell(getFieldCI(r, ["Date"], "")),
      type: String(getFieldCI(r, ["Type"], "")),
      ref: String(getFieldCI(r, ["Reference", "Ref"], "")),
      party: String(getFieldCI(r, ["Party"], "")),
      details: String(getFieldCI(r, ["Details"], "")),
      debit: Number(getFieldCI(r, ["Debit"], 0)) || 0,
      credit: Number(getFieldCI(r, ["Credit"], 0)) || 0,
      profitImpact: Number(getFieldCI(r, ["ProfitImpact"], 0)) || 0
    };
  }).reverse();

  const custRows = readSheetObjects(ss.getSheetByName(SHEET_NAMES.CUSTOMERS));
  const customers = custRows.map(function(r) {
    return {
      phone: normalizePhone(getFieldCI(r, ["Phone"], "")),
      name: String(getFieldCI(r, ["Name"], "")),
      lastVisit: formatDateCell(getFieldCI(r, ["LastVisit"], ""))
    };
  }).filter(function(c) { return c.phone !== ""; });

  const setRows = readSheetObjects(ss.getSheetByName(SHEET_NAMES.SETTINGS));
  const settings = {
    shopName: "MediCare Model Pharmacy",
    shopPhone: "+880 1711-000000",
    shopAddress: "Dhaka, Bangladesh",
    shopFooter: "Thank you for your visit."
  };
  setRows.forEach(function(r) {
    const k = String(getFieldCI(r, ["Key"], ""));
    const v = String(getFieldCI(r, ["Value"], ""));
    if (k) settings[k] = v;
  });

  return {
    cacheVersion: getCacheVersion(),
    catalog: catalog,
    batches: batches,
    sales: sales,
    ledger: ledger,
    customers: customers,
    settings: settings
  };
}

function saveCatalogMedicine(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsInitialized();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAMES.CATALOG);
    const defaultHeaders = ["ID", "Company", "Name", "Generic", "PcsPerStrip", "StripsPerBox", "SellPrice", "MinStock", "Image", "LowAlertSent"];
    const rows = readSheetObjects(sh);

    const pps = Math.max(1, Number(payload.pcsPerStrip) || 1);
    const spb = Math.max(1, Number(payload.stripsPerBox) || 1);
    const minStk = payload.minStock !== "" && payload.minStock !== undefined ? Number(payload.minStock) : 20;

    let targetMedId = null;

    if (payload.id) {
      targetMedId = Number(payload.id);
      const idx = rows.findIndex(function(r) { return Number(getFieldCI(r, ["ID"], 0)) === targetMedId; });
      if (idx !== -1) {
        setFieldCI(rows[idx], ["Company"], payload.company);
        setFieldCI(rows[idx], ["Name"], payload.name);
        setFieldCI(rows[idx], ["Generic"], payload.generic);
        setFieldCI(rows[idx], ["PcsPerStrip"], pps);
        setFieldCI(rows[idx], ["StripsPerBox"], spb);
        setFieldCI(rows[idx], ["SellPrice"], Number(payload.sellPrice));
        setFieldCI(rows[idx], ["MinStock"], minStk);
        setFieldCI(rows[idx], ["LowAlertSent"], "");
        if (payload.img !== undefined) setFieldCI(rows[idx], ["Image"], payload.img);
      }
    } else {
      const maxId = rows.reduce(function(m, r) { return Math.max(m, Number(getFieldCI(r, ["ID"], 0)) || 0); }, 0);
      targetMedId = maxId + 1;
      rows.push({
        ID: targetMedId,
        Company: payload.company,
        Name: payload.name,
        Generic: payload.generic,
        PcsPerStrip: pps,
        StripsPerBox: spb,
        SellPrice: Number(payload.sellPrice),
        MinStock: minStk,
        Image: payload.img || "",
        LowAlertSent: ""
      });
    }

    writeSheetPreservingHeaders(sh, defaultHeaders, rows);
    if (targetMedId) {
      checkAndSendLowStockAlerts([targetMedId]);
    }
    bumpCacheVersion();
    return getAllAppData();
  } finally {
    lock.releaseLock();
  }
}

function updateSellingPrice(medId, newPrice) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsInitialized();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAMES.CATALOG);
    const defaultHeaders = ["ID", "Company", "Name", "Generic", "PcsPerStrip", "StripsPerBox", "SellPrice", "MinStock", "Image", "LowAlertSent"];
    const rows = readSheetObjects(sh);

    const idx = rows.findIndex(function(r) { return Number(getFieldCI(r, ["ID"], 0)) === Number(medId); });
    if (idx === -1) throw new Error("Medicine not found.");
    setFieldCI(rows[idx], ["SellPrice"], Number(newPrice));

    writeSheetPreservingHeaders(sh, defaultHeaders, rows);
    bumpCacheVersion();
    return getAllAppData();
  } finally {
    lock.releaseLock();
  }
}

function savePurchaseBatch(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsInitialized();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const batchSh = ss.getSheetByName(SHEET_NAMES.BATCHES);
    const ledgerSh = ss.getSheetByName(SHEET_NAMES.LEDGER);

    const bHeaders = ["BatchNo", "Date", "Company", "MedId", "MedName", "Generic", "InitialQty", "RemainingQty", "GrossUnitCost", "CommRate", "NetUnitCost", "Expiry", "AlertDays", "PurchaseUnitLabel", "ExpiryAlertSent"];
    const lHeaders = ["Date", "Type", "Reference", "Party", "Details", "Debit", "Credit", "ProfitImpact"];

    const batches = readSheetObjects(batchSh);
    const ledger = readSheetObjects(ledgerSh);

    const baseQty = Number(payload.baseQty || payload.qty);
    const gross = Number(payload.grossUnitCost);
    const rate = Number(payload.commRate) || 0;
    const netUnit = gross * (1 - rate / 100);
    const netTotal = baseQty * netUnit;
    const today = getTodayStr();
    const unitNote = payload.purchaseUnitLabel ? " [" + payload.purchaseUnitLabel + "]" : "";

    if (payload.isEdit) {
      const idx = batches.findIndex(function(b) { return String(getFieldCI(b, ["BatchNo"], "")) === String(payload.batchNo); });
      if (idx === -1) throw new Error("Batch not found.");
      const initQ = Number(getFieldCI(batches[idx], ["InitialQty"], 0));
      const remQ = Number(getFieldCI(batches[idx], ["RemainingQty"], 0));
      const soldSoFar = initQ - remQ;
      if (baseQty < soldSoFar) throw new Error("Cannot reduce batch below already sold base pcs (" + soldSoFar + ").");

      setFieldCI(batches[idx], ["Company"], payload.company);
      setFieldCI(batches[idx], ["MedId", "MedID"], Number(payload.medId));
      setFieldCI(batches[idx], ["MedName"], payload.medName);
      setFieldCI(batches[idx], ["Generic"], payload.generic);
      setFieldCI(batches[idx], ["InitialQty"], baseQty);
      setFieldCI(batches[idx], ["RemainingQty"], baseQty - soldSoFar);
      setFieldCI(batches[idx], ["GrossUnitCost"], gross);
      setFieldCI(batches[idx], ["CommRate"], rate);
      setFieldCI(batches[idx], ["NetUnitCost"], netUnit);
      setFieldCI(batches[idx], ["Expiry"], payload.expiry);
      setFieldCI(batches[idx], ["AlertDays"], Number(payload.alertDays) || 15);
      setFieldCI(batches[idx], ["ExpiryAlertSent"], "");

      const lIdx = ledger.findIndex(function(l) {
        return getFieldCI(l, ["Type"], "") === "Wholesale Purchase" && String(getFieldCI(l, ["Reference"], "")) === String(payload.batchNo);
      });
      if (lIdx !== -1) {
        setFieldCI(ledger[lIdx], ["Party"], payload.company);
        setFieldCI(ledger[lIdx], ["Details"], payload.medName + " (" + baseQty + " pcs @ " + netUnit.toFixed(2) + " TK net, Comm " + rate + "%)");
        setFieldCI(ledger[lIdx], ["Credit"], Number(netTotal.toFixed(2)));
      }
    } else {
      batches.push({
        BatchNo: payload.batchNo,
        Date: today,
        Company: payload.company,
        MedId: Number(payload.medId),
        MedName: payload.medName,
        Generic: payload.generic,
        InitialQty: baseQty,
        RemainingQty: baseQty,
        GrossUnitCost: gross,
        CommRate: rate,
        NetUnitCost: netUnit,
        Expiry: payload.expiry,
        AlertDays: Number(payload.alertDays) || 15,
        PurchaseUnitLabel: payload.purchaseUnitLabel || (baseQty + " Pcs"),
        ExpiryAlertSent: ""
      });

      ledger.push({
        Date: today,
        Type: "Wholesale Purchase",
        Reference: payload.batchNo,
        Party: payload.company,
        Details: payload.medName + unitNote + " (" + baseQty + " pcs @ " + netUnit.toFixed(2) + " TK net, Comm " + rate + "%)",
        Debit: 0,
        Credit: Number(netTotal.toFixed(2)),
        ProfitImpact: 0
      });
    }

    writeSheetPreservingHeaders(batchSh, bHeaders, batches);
    writeSheetPreservingHeaders(ledgerSh, lHeaders, ledger);
    checkAndSendLowStockAlerts([Number(payload.medId)]);
    bumpCacheVersion();
    return getAllAppData();
  } finally {
    lock.releaseLock();
  }
}

function deletePurchaseBatch(batchNo) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsInitialized();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const batchSh = ss.getSheetByName(SHEET_NAMES.BATCHES);
    const ledgerSh = ss.getSheetByName(SHEET_NAMES.LEDGER);

    const bHeaders = ["BatchNo", "Date", "Company", "MedId", "MedName", "Generic", "InitialQty", "RemainingQty", "GrossUnitCost", "CommRate", "NetUnitCost", "Expiry", "AlertDays", "PurchaseUnitLabel", "ExpiryAlertSent"];
    const lHeaders = ["Date", "Type", "Reference", "Party", "Details", "Debit", "Credit", "ProfitImpact"];

    let batches = readSheetObjects(batchSh);
    const target = batches.find(function(b) { return String(getFieldCI(b, ["BatchNo"], "")) === String(batchNo); });
    if (!target) throw new Error("Batch not found.");
    if (Number(getFieldCI(target, ["RemainingQty"], 0)) < Number(getFieldCI(target, ["InitialQty"], 0))) {
      throw new Error("Cannot delete a batch that already has retail sales.");
    }

    const affectedMedId = Number(getFieldCI(target, ["MedId", "MedID"], 0));
    batches = batches.filter(function(b) { return String(getFieldCI(b, ["BatchNo"], "")) !== String(batchNo); });
    const ledger = readSheetObjects(ledgerSh).filter(function(l) {
      return !(getFieldCI(l, ["Type"], "") === "Wholesale Purchase" && String(getFieldCI(l, ["Reference"], "")) === String(batchNo));
    });

    writeSheetPreservingHeaders(batchSh, bHeaders, batches);
    writeSheetPreservingHeaders(ledgerSh, lHeaders, ledger);
    if (affectedMedId) {
      checkAndSendLowStockAlerts([affectedMedId]);
    }
    bumpCacheVersion();
    return getAllAppData();
  } finally {
    lock.releaseLock();
  }
}

function processBatchDisposition(batchNo, actionType) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const batches = readSheetObjects(ss.getSheetByName(SHEET_NAMES.BATCHES));
  const b = batches.find(function(x) { return String(getFieldCI(x, ["BatchNo"], "")) === String(batchNo); });
  const rem = b ? Number(getFieldCI(b, ["RemainingQty"], 0)) : 0;
  return processBatchDispositionQty(batchNo, actionType, rem);
}

function processBatchDispositionQty(batchNo, actionType, qtyToProcess) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsInitialized();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const batchSh = ss.getSheetByName(SHEET_NAMES.BATCHES);
    const ledgerSh = ss.getSheetByName(SHEET_NAMES.LEDGER);

    const bHeaders = ["BatchNo", "Date", "Company", "MedId", "MedName", "Generic", "InitialQty", "RemainingQty", "GrossUnitCost", "CommRate", "NetUnitCost", "Expiry", "AlertDays", "PurchaseUnitLabel", "ExpiryAlertSent"];
    const lHeaders = ["Date", "Type", "Reference", "Party", "Details", "Debit", "Credit", "ProfitImpact"];

    const batches = readSheetObjects(batchSh);
    const ledger = readSheetObjects(ledgerSh);

    const idx = batches.findIndex(function(b) { return String(getFieldCI(b, ["BatchNo"], "")) === String(batchNo); });
    if (idx === -1) throw new Error("Batch not found.");

    const rem = Number(getFieldCI(batches[idx], ["RemainingQty"], 0)) || 0;
    const targetQty = Math.min(rem, Math.max(0, Number(qtyToProcess) || 0));
    if (targetQty <= 0) throw new Error("Invalid quantity specified.");

    const netUnit = Number(getFieldCI(batches[idx], ["NetUnitCost"], 0));
    const carryingVal = targetQty * netUnit;
    const today = getTodayStr();
    const affectedMedId = Number(getFieldCI(batches[idx], ["MedId", "MedID"], 0));
    const medName = String(getFieldCI(batches[idx], ["MedName"], ""));
    const company = String(getFieldCI(batches[idx], ["Company"], ""));

    setFieldCI(batches[idx], ["RemainingQty"], rem - targetQty);

    if (actionType === "return") {
      ledger.push({
        Date: today,
        Type: "Supplier Return",
        Reference: batchNo,
        Party: company,
        Details: "Returned " + targetQty + " pcs of " + medName + " (0.00 TK Loss)",
        Debit: Number(carryingVal.toFixed(2)),
        Credit: 0,
        ProfitImpact: 0
      });
    } else {
      ledger.push({
        Date: today,
        Type: "Stock Destroyed",
        Reference: batchNo,
        Party: "Inventory Write-off",
        Details: "Destroyed " + targetQty + " pcs of " + medName + " (IAS 2 Net Cost Loss)",
        Debit: 0,
        Credit: 0,
        ProfitImpact: Number((-carryingVal).toFixed(2))
      });
    }

    writeSheetPreservingHeaders(batchSh, bHeaders, batches);
    writeSheetPreservingHeaders(ledgerSh, lHeaders, ledger);
    if (affectedMedId) {
      checkAndSendLowStockAlerts([affectedMedId]);
    }
    bumpCacheVersion();
    return getAllAppData();
  } finally {
    lock.releaseLock();
  }
}

function completeOrUpdateSale(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsInitialized();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const batchSh = ss.getSheetByName(SHEET_NAMES.BATCHES);
    const salesSh = ss.getSheetByName(SHEET_NAMES.SALES);
    const ledgerSh = ss.getSheetByName(SHEET_NAMES.LEDGER);
    const custSh = ss.getSheetByName(SHEET_NAMES.CUSTOMERS);

    const bHeaders = ["BatchNo", "Date", "Company", "MedId", "MedName", "Generic", "InitialQty", "RemainingQty", "GrossUnitCost", "CommRate", "NetUnitCost", "Expiry", "AlertDays", "PurchaseUnitLabel", "ExpiryAlertSent"];
    const sHeaders = ["InvoiceNo", "Date", "Time", "CustomerPhone", "CustomerName", "Subtotal", "Discount", "GrandTotal", "CashReceived", "ChangeAmount", "RetailMarkup", "RealizedComm", "GrossProfit", "Status", "ItemsJSON"];
    const lHeaders = ["Date", "Type", "Reference", "Party", "Details", "Debit", "Credit", "ProfitImpact"];
    const cHeaders = ["Phone", "Name", "LastVisit"];

    const batches = readSheetObjects(batchSh);
    const sales = readSheetObjects(salesSh);
    let ledger = readSheetObjects(ledgerSh);
    const customers = readSheetObjects(custSh);

    const today = getTodayStr();
    const nowTime = getNowTimeStr();
    let invoiceNo = payload.editInvoiceNo;
    let saleDate = today;
    let saleTime = nowTime;

    if (invoiceNo) {
      const oldIdx = sales.findIndex(function(s) { return String(getFieldCI(s, ["InvoiceNo"], "")) === String(invoiceNo); });
      if (oldIdx === -1) throw new Error("Original invoice not found.");
      saleDate = formatDateCell(getFieldCI(sales[oldIdx], ["Date"], today));
      saleTime = String(getFieldCI(sales[oldIdx], ["Time"], nowTime));
      const oldItems = JSON.parse(getFieldCI(sales[oldIdx], ["ItemsJSON"], "[]"));
      restoreBatchesFromSaleItems(batches, oldItems);
      ledger = ledger.filter(function(l) {
        return !(getFieldCI(l, ["Type"], "") === "Retail Sale" && String(getFieldCI(l, ["Reference"], "")) === String(invoiceNo));
      });
      sales.splice(oldIdx, 1);
    } else {
      const yr = new Date().getFullYear();
      invoiceNo = "INV-" + yr + "-" + String(sales.length + 1).padStart(4, "0");
    }

    let subtotal = 0;
    let totalGrossCOGS = 0;
    let totalNetCOGS = 0;
    const processedItems = [];
    const affectedMedIds = [];

    payload.items.forEach(function(item) {
      const medId = Number(item.medId);
      if (affectedMedIds.indexOf(medId) === -1) affectedMedIds.push(medId);

      const mult = Math.max(1, Number(item.multiplier) || 1);
      const displayQty = Number(item.displayQty || item.qty);
      const baseQtyNeeded = Number(item.baseQty || (displayQty * mult));
      const unitSellPrice = Number(item.unitSellPrice || item.sellPrice);
      const lineTotal = unitSellPrice * displayQty;
      subtotal += lineTotal;

      const medBatches = batches
        .filter(function(b) { return Number(getFieldCI(b, ["MedId", "MedID"], 0)) === medId && Number(getFieldCI(b, ["RemainingQty"], 0)) > 0; })
        .sort(function(a, b) {
          const dA = formatDateCell(getFieldCI(a, ["Date"], ""));
          const dB = formatDateCell(getFieldCI(b, ["Date"], ""));
          const bA = String(getFieldCI(a, ["BatchNo"], ""));
          const bB = String(getFieldCI(b, ["BatchNo"], ""));
          return dA.localeCompare(dB) || bA.localeCompare(bB);
        });

      let remToDeduct = baseQtyNeeded;
      let itemGrossCost = 0;
      let itemNetCost = 0;
      const allocations = [];

      for (let i = 0; i < medBatches.length; i++) {
        if (remToDeduct <= 0) break;
        const b = medBatches[i];
        const avail = Number(getFieldCI(b, ["RemainingQty"], 0));
        const take = Math.min(avail, remToDeduct);
        const gUnit = Number(getFieldCI(b, ["GrossUnitCost"], 0));
        const nUnit = Number(getFieldCI(b, ["NetUnitCost"], 0));
        const bNo = String(getFieldCI(b, ["BatchNo"], ""));

        setFieldCI(b, ["RemainingQty"], avail - take);
        itemGrossCost += take * gUnit;
        itemNetCost += take * nUnit;
        allocations.push({
          batchNo: bNo,
          qty: take,
          grossUnitCost: gUnit,
          netUnitCost: nUnit
        });
        remToDeduct -= take;
      }

      if (remToDeduct > 0) {
        throw new Error("Insufficient stock for " + item.name);
      }

      totalGrossCOGS += itemGrossCost;
      totalNetCOGS += itemNetCost;

      processedItems.push({
        medId: medId,
        name: item.name,
        generic: item.generic,
        unitType: item.unitType || "pcs",
        unitLabel: item.unitLabel || "Pcs",
        multiplier: mult,
        displayQty: displayQty,
        baseQty: baseQtyNeeded,
        qty: baseQtyNeeded,
        unitSellPrice: unitSellPrice,
        sellPrice: unitSellPrice,
        lineTotal: lineTotal,
        allocations: allocations
      });
    });

    const discount = Math.max(0, Number(payload.discount) || 0);
    const grandTotal = Number(Math.max(0, subtotal - discount).toFixed(2));
    const cashReceived = payload.cashReceived !== undefined && payload.cashReceived !== "" ? Number(payload.cashReceived) : grandTotal;
    const changeAmount = Number(Math.max(0, cashReceived - grandTotal).toFixed(2));
    const retailMarkup = grandTotal - totalGrossCOGS;
    const realizedComm = totalGrossCOGS - totalNetCOGS;
    const grossProfit = grandTotal - totalNetCOGS;

    const cleanPhone = normalizePhone(payload.customerPhone);
    const cleanName = String(payload.customerName || "").trim();

    if (cleanPhone) {
      const cIdx = customers.findIndex(function(c) { return normalizePhone(getFieldCI(c, ["Phone"], "")) === cleanPhone; });
      if (cIdx !== -1) {
        setFieldCI(customers[cIdx], ["Phone"], cleanPhone);
        if (cleanName) setFieldCI(customers[cIdx], ["Name"], cleanName);
        setFieldCI(customers[cIdx], ["LastVisit"], today);
      } else {
        customers.push({ Phone: cleanPhone, Name: cleanName, LastVisit: today });
      }
    }

    const invoiceRecord = {
      InvoiceNo: invoiceNo,
      Date: saleDate,
      Time: saleTime,
      CustomerPhone: cleanPhone,
      CustomerName: cleanName,
      Subtotal: Number(subtotal.toFixed(2)),
      Discount: Number(discount.toFixed(2)),
      GrandTotal: grandTotal,
      CashReceived: Number(cashReceived.toFixed(2)),
      ChangeAmount: changeAmount,
      RetailMarkup: Number(retailMarkup.toFixed(2)),
      RealizedComm: Number(realizedComm.toFixed(2)),
      GrossProfit: Number(grossProfit.toFixed(2)),
      Status: "Completed",
      ItemsJSON: JSON.stringify(processedItems)
    };

    sales.push(invoiceRecord);

    const itemSummary = processedItems.map(function(i) {
      return i.name + " x" + i.displayQty + " " + i.unitLabel;
    }).join(", ");
    const partyLabel = [cleanName, cleanPhone].filter(Boolean).join(" - ") || "Walk-in Customer";

    ledger.push({
      Date: saleDate,
      Type: "Retail Sale",
      Reference: invoiceNo,
      Party: partyLabel,
      Details: itemSummary,
      Debit: grandTotal,
      Credit: 0,
      ProfitImpact: Number(grossProfit.toFixed(2))
    });

    writeSheetPreservingHeaders(batchSh, bHeaders, batches);
    writeSheetPreservingHeaders(salesSh, sHeaders, sales);
    writeSheetPreservingHeaders(ledgerSh, lHeaders, ledger);
    writeSheetPreservingHeaders(custSh, cHeaders, customers);

    checkAndSendLowStockAlerts(affectedMedIds);

    bumpCacheVersion();
    return {
      appData: getAllAppData(),
      invoice: {
        invoiceNo: invoiceNo,
        date: saleDate,
        time: saleTime,
        customerPhone: cleanPhone,
        customerName: cleanName,
        subtotal: invoiceRecord.Subtotal,
        discount: invoiceRecord.Discount,
        grandTotal: invoiceRecord.GrandTotal,
        cashReceived: invoiceRecord.CashReceived,
        changeAmount: invoiceRecord.ChangeAmount,
        items: processedItems
      }
    };
  } finally {
    lock.releaseLock();
  }
}

function checkAndSendLowStockAlerts(medIds) {
  try {
    if (!medIds || medIds.length === 0) return;
    const ownerEmail = getHostedOwnerEmail();
    if (!ownerEmail) return;

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const setRows = readSheetObjects(ss.getSheetByName(SHEET_NAMES.SETTINGS));
    const settings = {};
    setRows.forEach(function(r) {
      const k = String(getFieldCI(r, ["Key"], ""));
      const v = String(getFieldCI(r, ["Value"], ""));
      if (k) settings[k] = v;
    });

    const catSh = ss.getSheetByName(SHEET_NAMES.CATALOG);
    const catHeaders = ["ID", "Company", "Name", "Generic", "PcsPerStrip", "StripsPerBox", "SellPrice", "MinStock", "Image", "LowAlertSent"];
    const catalog = readSheetObjects(catSh);
    const batches = readSheetObjects(ss.getSheetByName(SHEET_NAMES.BATCHES));

    const lowItems = [];
    let catalogModified = false;

    medIds.forEach(function(mId) {
      const catItem = catalog.find(function(c) { return Number(getFieldCI(c, ["ID"], 0)) === Number(mId); });
      if (!catItem) return;

      const rawMin = getFieldCI(catItem, ["MinStock"], 20);
      const minStock = rawMin !== "" ? Number(rawMin) : 20;
      if (minStock <= 0) return;

      const currentStock = batches
        .filter(function(b) { return Number(getFieldCI(b, ["MedId", "MedID"], 0)) === Number(mId) && Number(getFieldCI(b, ["RemainingQty"], 0)) > 0; })
        .reduce(function(sum, b) { return sum + Number(getFieldCI(b, ["RemainingQty"], 0)); }, 0);

      const alreadySent = String(getFieldCI(catItem, ["LowAlertSent"], "")) === "YES";

      if (currentStock <= minStock) {
        if (!alreadySent) {
          const pps = Math.max(1, Number(getFieldCI(catItem, ["PcsPerStrip"], 1)) || 1);
          const spb = Math.max(1, Number(getFieldCI(catItem, ["StripsPerBox"], 1)) || 1);
          const boxPcs = pps * spb;

          let minFormatted = minStock + " pcs";
          if (boxPcs > 1 && minStock % boxPcs === 0) {
            minFormatted = (minStock / boxPcs) + " box (" + minStock + " pcs)";
          } else if (pps > 1 && minStock % pps === 0) {
            minFormatted = (minStock / pps) + " strip (" + minStock + " pcs)";
          }

          lowItems.push({
            name: String(getFieldCI(catItem, ["Name"], "")),
            generic: String(getFieldCI(catItem, ["Generic"], "")),
            company: String(getFieldCI(catItem, ["Company"], "")),
            currentStock: currentStock,
            minFormatted: minFormatted
          });

          setFieldCI(catItem, ["LowAlertSent"], "YES");
          catalogModified = true;
        }
      } else {
        if (alreadySent) {
          setFieldCI(catItem, ["LowAlertSent"], "");
          catalogModified = true;
        }
      }
    });

    if (catalogModified) {
      writeSheetPreservingHeaders(catSh, catHeaders, catalog);
    }

    if (lowItems.length === 0) return;

    const shopName = settings.shopName || "MediCare Model Pharmacy";
    const subject = "[" + shopName + "] Low Stock Alert (" + lowItems.length + " Medicine" + (lowItems.length > 1 ? "s" : "") + ")";

    let html = "<div style='font-family:Arial,sans-serif; max-width:600px; border:1px solid #E2E8F0; border-radius:8px; overflow:hidden;'>";
    html += "<div style='background:#1B2B45; color:#FFFFFF; padding:16px 20px;'>";
    html += "<h2 style='margin:0; font-size:18px;'>Low Inventory Alert</h2>";
    html += "<p style='margin:4px 0 0; font-size:12px; color:#CBD5E1;'>" + shopName + " - Automated Reorder Notification</p>";
    html += "</div><div style='padding:18px 20px;'>";
    html += "<p style='font-size:13.5px; color:#334155;'>The following medicine(s) have reached or dropped below their configured minimum stock level:</p>";
    html += "<table style='width:100%; border-collapse:collapse; font-size:13px; margin-top:10px;'>";
    html += "<thead><tr style='background:#F8FAFC; text-align:left; border-bottom:2px solid #E2E8F0;'>";
    html += "<th style='padding:8px;'>Medicine</th><th style='padding:8px;'>Company</th><th style='padding:8px;'>Current Stock</th><th style='padding:8px;'>Min Threshold</th></tr></thead><tbody>";

    lowItems.forEach(function(item) {
      html += "<tr style='border-bottom:1px solid #E2E8F0;'>";
      html += "<td style='padding:8px;'><strong>" + item.name + "</strong><br><span style='font-size:11px; color:#64748B;'>" + item.generic + "</span></td>";
      html += "<td style='padding:8px;'>" + item.company + "</td>";
      html += "<td style='padding:8px; color:#DC2626; font-weight:700;'>" + item.currentStock + " pcs</td>";
      html += "<td style='padding:8px;'>" + item.minFormatted + "</td></tr>";
    });

    html += "</tbody></table>";
    html += "<p style='font-size:12px; color:#64748B; margin-top:16px;'>Please arrange wholesale restocking at your earliest convenience. You will not receive duplicate emails for these items until stock is replenished above the minimum threshold.</p>";
    html += "</div></div>";

    MailApp.sendEmail({
      to: ownerEmail,
      subject: subject,
      htmlBody: html
    });
  } catch (e) {
    Logger.log("Low stock email alert error: " + e.message);
  }
}

function checkDailyExpiryAlerts() {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsInitialized();
    const ownerEmail = getHostedOwnerEmail();
    if (!ownerEmail) return;

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const setRows = readSheetObjects(ss.getSheetByName(SHEET_NAMES.SETTINGS));
    const settings = {};
    setRows.forEach(function(r) {
      const k = String(getFieldCI(r, ["Key"], ""));
      const v = String(getFieldCI(r, ["Value"], ""));
      if (k) settings[k] = v;
    });

    const batchSh = ss.getSheetByName(SHEET_NAMES.BATCHES);
    const bHeaders = ["BatchNo", "Date", "Company", "MedId", "MedName", "Generic", "InitialQty", "RemainingQty", "GrossUnitCost", "CommRate", "NetUnitCost", "Expiry", "AlertDays", "PurchaseUnitLabel", "ExpiryAlertSent"];
    const batches = readSheetObjects(batchSh);

    const todayStr = getTodayStr();
    const todayDate = new Date(todayStr + "T00:00:00");
    const expiringBatches = [];
    let modified = false;

    batches.forEach(function(b) {
      const rem = Number(getFieldCI(b, ["RemainingQty"], 0)) || 0;
      if (rem <= 0) return;

      const expStr = formatDateCell(getFieldCI(b, ["Expiry"], ""));
      if (!expStr) return;

      const expDate = new Date(expStr + "T00:00:00");
      const diffDays = Math.round((expDate - todayDate) / (1000 * 60 * 60 * 24));
      const alertDays = Number(getFieldCI(b, ["AlertDays"], 15)) || 15;
      const alreadySent = String(getFieldCI(b, ["ExpiryAlertSent"], "")) === "YES";

      if (diffDays <= alertDays) {
        if (!alreadySent) {
          expiringBatches.push({
            batchNo: String(getFieldCI(b, ["BatchNo"], "")),
            medName: String(getFieldCI(b, ["MedName"], "")),
            generic: String(getFieldCI(b, ["Generic"], "")),
            company: String(getFieldCI(b, ["Company"], "")),
            expiry: expStr,
            remainingQty: rem,
            daysLeft: diffDays
          });
          setFieldCI(b, ["ExpiryAlertSent"], "YES");
          modified = true;
        }
      }
    });

    if (modified) {
      writeSheetPreservingHeaders(batchSh, bHeaders, batches);
    }

    if (expiringBatches.length === 0) return;

    const shopName = settings.shopName || "MediCare Model Pharmacy";
    const subject = "[" + shopName + "] Expiry Alert (" + expiringBatches.length + " Batch" + (expiringBatches.length > 1 ? "es" : "") + ")";

    let html = "<div style='font-family:Arial,sans-serif; max-width:620px; border:1px solid #E2E8F0; border-radius:8px; overflow:hidden;'>";
    html += "<div style='background:#1B2B45; color:#FFFFFF; padding:16px 20px;'>";
    html += "<h2 style='margin:0; font-size:18px;'>Medicine Expiry Notification</h2>";
    html += "<p style='margin:4px 0 0; font-size:12px; color:#CBD5E1;'>" + shopName + " - Daily 10:00 AM Batch Check</p>";
    html += "</div><div style='padding:18px 20px;'>";
    html += "<p style='font-size:13.5px; color:#334155;'>The following stock batch(es) have reached their expiry alert window or have already expired:</p>";
    html += "<table style='width:100%; border-collapse:collapse; font-size:13px; margin-top:10px;'>";
    html += "<thead><tr style='background:#F8FAFC; text-align:left; border-bottom:2px solid #E2E8F0;'>";
    html += "<th style='padding:8px;'>Batch No</th><th style='padding:8px;'>Medicine</th><th style='padding:8px;'>Company</th><th style='padding:8px;'>Expiry Date</th><th style='padding:8px;'>Remaining</th><th style='padding:8px;'>Status</th></tr></thead><tbody>";

    expiringBatches.forEach(function(item) {
      const statusText = item.daysLeft < 0
        ? "<span style='color:#DC2626; font-weight:700;'>Expired (" + Math.abs(item.daysLeft) + "d ago)</span>"
        : "<span style='color:#D97706; font-weight:700;'>Expiring in " + item.daysLeft + "d</span>";

      html += "<tr style='border-bottom:1px solid #E2E8F0;'>";
      html += "<td style='padding:8px;'><strong>" + item.batchNo + "</strong></td>";
      html += "<td style='padding:8px;'><strong>" + item.medName + "</strong><br><span style='font-size:11px; color:#64748B;'>" + item.generic + "</span></td>";
      html += "<td style='padding:8px;'>" + item.company + "</td>";
      html += "<td style='padding:8px;'>" + item.expiry + "</td>";
      html += "<td style='padding:8px;'>" + item.remainingQty + " pcs</td>";
      html += "<td style='padding:8px;'>" + statusText + "</td></tr>";
    });

    html += "</tbody></table>";
    html += "<p style='font-size:12px; color:#64748B; margin-top:16px;'>Please review these batches in the Expiry & Batch Tracker to return them to the supplier or write them off.</p>";
    html += "</div></div>";

    MailApp.sendEmail({
      to: ownerEmail,
      subject: subject,
      htmlBody: html
    });
  } catch (e) {
    Logger.log("Daily expiry alert error: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

function processFullSaleReturn(invoiceNo) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsInitialized();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const batchSh = ss.getSheetByName(SHEET_NAMES.BATCHES);
    const salesSh = ss.getSheetByName(SHEET_NAMES.SALES);
    const ledgerSh = ss.getSheetByName(SHEET_NAMES.LEDGER);

    const bHeaders = ["BatchNo", "Date", "Company", "MedId", "MedName", "Generic", "InitialQty", "RemainingQty", "GrossUnitCost", "CommRate", "NetUnitCost", "Expiry", "AlertDays", "PurchaseUnitLabel", "ExpiryAlertSent"];
    const sHeaders = ["InvoiceNo", "Date", "Time", "CustomerPhone", "CustomerName", "Subtotal", "Discount", "GrandTotal", "CashReceived", "ChangeAmount", "RetailMarkup", "RealizedComm", "GrossProfit", "Status", "ItemsJSON"];
    const lHeaders = ["Date", "Type", "Reference", "Party", "Details", "Debit", "Credit", "ProfitImpact"];

    const batches = readSheetObjects(batchSh);
    const sales = readSheetObjects(salesSh);
    const ledger = readSheetObjects(ledgerSh);

    const idx = sales.findIndex(function(s) { return String(getFieldCI(s, ["InvoiceNo"], "")) === String(invoiceNo); });
    if (idx === -1) throw new Error("Invoice not found.");
    if (String(getFieldCI(sales[idx], ["Status"], "")) === "Returned") throw new Error("Invoice already returned.");

    const items = JSON.parse(getFieldCI(sales[idx], ["ItemsJSON"], "[]"));
    restoreBatchesFromSaleItems(batches, items);

    setFieldCI(sales[idx], ["Status"], "Returned");
    const refundAmt = Number(getFieldCI(sales[idx], ["GrandTotal"], 0)) || 0;
    const reversedProfit = Number(getFieldCI(sales[idx], ["GrossProfit"], 0)) || 0;
    const partyLabel = [getFieldCI(sales[idx], ["CustomerName"], ""), normalizePhone(getFieldCI(sales[idx], ["CustomerPhone"], ""))].filter(Boolean).join(" - ") || "Walk-in Customer";

    ledger.push({
      Date: getTodayStr(),
      Type: "Sale Return",
      Reference: invoiceNo,
      Party: partyLabel,
      Details: "Full customer return & FIFO stock restoration",
      Debit: 0,
      Credit: refundAmt,
      ProfitImpact: Number((-reversedProfit).toFixed(2))
    });

    writeSheetPreservingHeaders(batchSh, bHeaders, batches);
    writeSheetPreservingHeaders(salesSh, sHeaders, sales);
    writeSheetPreservingHeaders(ledgerSh, lHeaders, ledger);
    bumpCacheVersion();
    return getAllAppData();
  } finally {
    lock.releaseLock();
  }
}

function restoreBatchesFromSaleItems(batches, items) {
  items.forEach(function(item) {
    (item.allocations || []).forEach(function(al) {
      const b = batches.find(function(x) { return String(getFieldCI(x, ["BatchNo"], "")) === String(al.batchNo); });
      if (b) {
        const curRem = Number(getFieldCI(b, ["RemainingQty"], 0)) || 0;
        setFieldCI(b, ["RemainingQty"], curRem + Number(al.qty));
      }
    });
  });
}

function saveShopSettings(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureSheetsInitialized();
    ensureDailyExpiryTrigger();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAMES.SETTINGS);
    const headers = ["Key", "Value"];
    const rows = [
      { Key: "shopName", Value: payload.shopName || "" },
      { Key: "shopPhone", Value: payload.shopPhone || "" },
      { Key: "shopAddress", Value: payload.shopAddress || "" },
      { Key: "shopFooter", Value: payload.shopFooter || "" }
    ];
    writeSheetPreservingHeaders(sh, headers, rows);
    bumpCacheVersion();
    return getAllAppData();
  } finally {
    lock.releaseLock();
  }
}

function authorizeAlertsAndSendTestMail() {
  ensureSheetsInitialized();
  ensureDailyExpiryTrigger();
  const email = getHostedOwnerEmail();
  if (!email) {
    throw new Error("Owner email not found.");
  }
  MailApp.sendEmail({
    to: email,
    subject: "MediCare POS - Email & Trigger Permission Active",
    htmlBody: "<p>Your Low Stock Alert and Daily 10:00 AM Expiry Alert permissions are now active for <strong>" + email + "</strong>.</p>"
  });
  Logger.log("Success! Permission granted and test mail sent to: " + email);
}
