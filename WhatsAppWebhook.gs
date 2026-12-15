// ══════════════════════════════════════════════════════════════════
// WhatsAppWebhook.gs  — E-Mazao Full Backend
// Handles: Expense PWA + Field PWA + Duka PWA
// ══════════════════════════════════════════════════════════════════

const MIS_SHEET_ID = '1LVa7YapGvcTJqr0uCapS_WqjYd_YJeIoKDHF5whYBs8';

function doPost(e) {
  try {
    const raw  = e.postData ? e.postData.contents : '{}';
    const data = JSON.parse(raw);
    const type = (data.type || '').toLowerCase();

    // ── EXPENSE PWA (existing) ──────────────────────────────────
    if      (type === 'ops')          return recordOps(data);
    else if (type === 'care')         return recordCare(data);
    else if (type === 'payment')      return recordCarePayment(data);
    else if (type === 'voucher')      return recordVoucher(data);
    else if (type === 'distributor')  return recordDistributor(data);
    else if (type === 'visit')        return recordShopVisit(data);
    else if (type === 'meeting')      return recordFarmerMeeting(data);
    else if (type === 'sms')          return recordSMSCampaign(data);
    else if (type === 'fieldvoucher') return recordFieldVoucher(data);

    // ── FIELD PWA (new) ─────────────────────────────────────────
    else if (type === 'field_distributor')       return handleFieldDistributor(data);
    else if (type === 'field_shopvisit')         return handleFieldShopVisit(data);
    else if (type === 'field_farmer_meeting')    return handleFieldFarmerMeeting(data);
    else if (type === 'field_sms_campaign')      return handleFieldSMS(data);
    else if (type === 'field_delivery_initiate') return handleDeliveryInitiate(data);
    else if (type === 'field_site_assessment')   return handleSiteAssessment(data);
    else if (type === 'field_voucher')           return handleFieldVoucherNew(data);
    else if (type === 'field_weekly_report')     return handleWeeklyReport(data);

    // ── DUKA PWA (new) ──────────────────────────────────────────
    else if (type === 'duka_delivery_confirm')   return handleDeliveryConfirm(data);
    else if (type === 'duka_stock_request')      return handleStockRequest(data);
    else if (type === 'duka_issue_report')       return handleIssueReport(data);
    else if (type === 'duka_pos_sale')           return handlePosSale(data);

    // ── STOCK PURCHASE (Stella) ──────────────────────────────────
    else if (type === 'stock_purchase')          return handleStockPurchase(data);

    else return jsonResp({ status: 'error', message: 'Unknown type: ' + type });
  } catch (err) {
    return jsonResp({ status: 'error', message: err.message });
  }
}

// ════════════════════════════════════════════════════════════════
// EXISTING EXPENSE PWA HANDLERS (unchanged)
// ════════════════════════════════════════════════════════════════

// ── OPS ──────────────────────────────────────────────────────────
function recordOps(data) {
  const ss    = SpreadsheetApp.openById(MIS_SHEET_ID);
  writeToAuditLog(ss, 'Ops Expense', data);

  const sheet   = ss.getSheetByName('Expenses') || ss.getSheets()[0];
  const nextRow = sheet.getLastRow() + 1;

  sheet.getRange(nextRow, 1, 1, 10).setValues([[
    data.date          || '',
    data.description   || '',
    data.category      || '',
    data.level         || '',
    data.shop          || '',
    parseFloat(data.amount) || 0,
    data.paymentMethod || '',
    data.account       || '',   // col H: Account (NEW)
    data.paidBy        || '',   // col I: Approved By
    '',                         // col J: Receipt # (entered manually)
  ]]);

  return jsonResp({ status: 'success', row: nextRow });
}

// ── CARE ─────────────────────────────────────────────────────────
function recordCare(data) {
  const ss = SpreadsheetApp.openById(MIS_SHEET_ID);
  writeToAuditLog(ss, 'CARE Expense', data);

  const sheet = ss.getSheetByName('CARE Pilot Finance');
  if (!sheet) return jsonResp({ status: 'error', message: 'CARE Pilot Finance sheet not found' });

  const DATA_START = 21;

  const totalRows = sheet.getLastRow();
  const allColA   = sheet.getRange(DATA_START, 1, totalRows - DATA_START + 1, 1).getValues();
  let sectionThreeRow = totalRows + 1;
  for (let i = 0; i < allColA.length; i++) {
    if (String(allColA[i][0]).indexOf('SECTION 3') !== -1) {
      sectionThreeRow = DATA_START + i;
      break;
    }
  }
  const DATA_END_MARKER = sectionThreeRow - 1;

  const scanRows = DATA_END_MARKER - DATA_START + 1;
  let lastOccupied = DATA_START - 1;

  const colA = sheet.getRange(DATA_START, 1, scanRows, 1).getValues();
  for (let i = 0; i < colA.length; i++) {
    if (colA[i][0] !== '' && colA[i][0] !== null && colA[i][0] !== undefined) {
      lastOccupied = DATA_START + i;
    }
  }
  const colB = sheet.getRange(DATA_START, 2, scanRows, 1).getValues();
  for (let i = 0; i < colB.length; i++) {
    const r = DATA_START + i;
    if (colB[i][0] !== '' && colB[i][0] !== null && colB[i][0] !== undefined) {
      if (r > lastOccupied) lastOccupied = r;
    }
  }

  if (lastOccupied >= DATA_END_MARKER) {
    sheet.insertRowBefore(sectionThreeRow);
  }

  const nextRow = lastOccupied + 1;
  const rowNum  = nextRow - DATA_START + 1;

  sheet.getRange(nextRow, 1, 1, 9).setValues([[
    rowNum,
    data.date        || '',
    data.category    || '',
    data.description || '',
    data.vendor      || '',
    data.deliverable || '',
    data.paidBy      || '',
    parseFloat(data.amount) || 0,
    data.receiptRef  || '',
  ]]);

  reapplySection3Formatting(sheet);
  return jsonResp({ status: 'success', row: nextRow });
}

// ── SECTION 3 FORMATTING (self-healing) ──────────────────────────
function reapplySection3Formatting(sheet) {
  try {
    const DARK_BLUE  = { red: 0.1764706, green: 0.3764706, blue: 0.64705884 };
    const LIGHT_BLUE = { red: 0.81960785, green: 0.8784314, blue: 0.9490196 };
    const COLS       = 10;

    const DATA_START = 21;
    const totalRows  = sheet.getLastRow();
    const allColA    = sheet.getRange(DATA_START, 1, totalRows - DATA_START + 1, 1).getValues();

    let sectionThreeRow = -1;
    for (let i = 0; i < allColA.length; i++) {
      if (String(allColA[i][0]).indexOf('SECTION 3') !== -1) {
        sectionThreeRow = DATA_START + i;
        break;
      }
    }

    if (sectionThreeRow === -1) return;

    const clearStart = Math.max(DATA_START, sectionThreeRow - 15);
    const clearCount = sectionThreeRow - clearStart;
    if (clearCount > 0) {
      const clearRange = sheet.getRange(clearStart, 1, clearCount, COLS);
      clearRange.setBackground(null);
      clearRange.setFontColor('#000000');
      clearRange.setFontWeight('normal');
    }

    const headerRange    = sheet.getRange(sectionThreeRow, 1, 1, COLS);
    const subHeaderRange = sheet.getRange(sectionThreeRow + 1, 1, 1, COLS);

    headerRange.setBackground(
      'rgb(' + Math.round(DARK_BLUE.red * 255) + ',' +
      Math.round(DARK_BLUE.green * 255) + ',' +
      Math.round(DARK_BLUE.blue * 255) + ')'
    );
    subHeaderRange.setBackground(
      'rgb(' + Math.round(LIGHT_BLUE.red * 255) + ',' +
      Math.round(LIGHT_BLUE.green * 255) + ',' +
      Math.round(LIGHT_BLUE.blue * 255) + ')'
    );
  } catch(e) {
    Logger.log('reapplySection3Formatting failed: ' + e.message);
  }
}

// ── CARE PAYMENT ─────────────────────────────────────────────────
// ── CARE PAYMENT ─────────────────────────────────────────────────
function recordCarePayment(data) {
  const ss = SpreadsheetApp.openById(MIS_SHEET_ID);
  writeToAuditLog(ss, 'CARE Payment', data);

  const sheet = ss.getSheetByName('CARE Pilot Finance');
  if (!sheet) return jsonResp({ status: 'error', message: 'CARE Pilot Finance sheet not found' });

  const delivCode = (data.deliverable || '').replace(/\s.*/, '').toUpperCase().trim();
  if (!delivCode) return jsonResp({ status: 'error', message: 'Payment missing deliverable field' });

  // Find TOTAL row by scanning col B
  const lastRow = sheet.getLastRow();
  let totalRow = -1;
  for (let r = 7; r <= lastRow; r++) {
    if (String(sheet.getRange(r, 2).getValue()).toUpperCase().includes('TOTAL RECEIVED FROM CARE')) {
      totalRow = r; break;
    }
  }
  if (totalRow === -1) return jsonResp({ status: 'error', message: 'TOTAL RECEIVED FROM CARE row not found' });

  // Scan col C for matching deliverable rows
  const matchingRows = [];
  for (let r = 7; r < totalRow; r++) {
    const cell = String(sheet.getRange(r, 3).getValue()).toUpperCase().trim();
    if (cell === delivCode || cell.startsWith(delivCode + ' ') ||
        cell.startsWith(delivCode + '\u2013') || cell.startsWith(delivCode + '-')) {
      matchingRows.push(r);
    }
  }
  if (matchingRows.length === 0) return jsonResp({ status: 'error', message: 'Deliverable ' + delivCode + ' not found in Section 1' });

  const firstMatch = matchingRows[0];
  const existing   = Number(sheet.getRange(firstMatch, 6).getValue()) || 0;
  let writeRow, actualTotalRow = totalRow;

  if (existing === 0) {
    writeRow = firstMatch;
  } else {
    const lastMatch  = matchingRows[matchingRows.length - 1];
    sheet.insertRowAfter(lastMatch);
    writeRow       = lastMatch + 1;
    actualTotalRow = totalRow + 1;
    const prevLabel  = String(sheet.getRange(lastMatch, 1).getValue());
    const baseNum    = prevLabel.replace(/[a-z]+$/, '');
    const prevSuffix = prevLabel.match(/[a-z]+$/);
    const nextSuffix = prevSuffix ? String.fromCharCode(prevSuffix[0].charCodeAt(0) + 1) : 'b';
    const delivLabel = sheet.getRange(firstMatch, 3).getValue();
    sheet.getRange(writeRow, 1, 1, 9).setValues([[baseNum + nextSuffix, '', delivLabel, '', '', 0, 0, 'Pending', '']]);
  }

  sheet.getRange(writeRow, 2).setValue(data.date || '');
  sheet.getRange(writeRow, 5).setValue(data.invoiceRef || '');
  sheet.getRange(writeRow, 6).setValue(Number(data.amountTzs) || 0);
  sheet.getRange(writeRow, 7).setValue(Number(data.amountUsd) || 0);
  sheet.getRange(writeRow, 8).setValue(data.status || 'Received');
  sheet.getRange(writeRow, 9).setValue('Recorded by ' + (data.recordedBy || 'PWA'));

  // Recalc totals
  let tzs = 0, usd = 0;
  for (let r = 7; r < actualTotalRow; r++) {
    tzs += Number(sheet.getRange(r, 6).getValue()) || 0;
    usd += Number(sheet.getRange(r, 7).getValue()) || 0;
  }
  sheet.getRange(actualTotalRow, 6).setValue(tzs);
  sheet.getRange(actualTotalRow, 7).setValue(usd);
  SpreadsheetApp.flush();

  return jsonResp({ status: 'success', row: writeRow, deliverable: delivCode });
}

// ── VOUCHER ──────────────────────────────────────────────────────
function recordVoucher(data) {
  const ss    = SpreadsheetApp.openById(MIS_SHEET_ID);
  writeToAuditLog(ss, 'Voucher', data);

  const sheet   = ss.getSheetByName('Expenses') || ss.getSheets()[0];
  const nextRow = sheet.getLastRow() + 1;

  const desc = '[VOUCHER] Paid to: ' + (data.payee || '') +
               (data.idNumber ? ' (' + data.idNumber + ')' : '') +
               ' — ' + (data.purpose || '') +
               (data.project ? ' [' + data.project + ']' : '');

  sheet.getRange(nextRow, 1, 1, 10).setValues([[
    data.date     || '',
    desc,
    data.category || '',
    'Field',
    data.project  || '',
    parseFloat(data.amount) || 0,
    'Cash',
    data.account  || '',   // col H: Account (NEW)
    data.paidBy   || '',   // col I: Approved By
    '',                    // col J: Receipt #
  ]]);

  if (data.signature) {
    sheet.getRange(nextRow, 11).setValue('[Signature captured — see PWA record]');
    sheet.getRange(nextRow, 11).setNote('Signature captured at submission by ' + (data.paidBy || 'unknown'));
  }

  return jsonResp({ status: 'success', row: nextRow });
}

// ── FIELD ACTIVITY LOG HELPER (existing) ─────────────────────────
function getOrCreateFieldLog(ss) {
  let sheet = ss.getSheetByName('Field Activity Log');
  if (!sheet) {
    sheet = ss.insertSheet('Field Activity Log');
    sheet.getRange(1, 1, 1, 7).setValues([[
      'Timestamp', 'Officer', 'Type', 'Date',
      'Location / Subject', 'Notes', 'Details (JSON)'
    ]]);
    sheet.getRange(1, 1, 1, 7).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// ── DISTRIBUTOR CHECK (existing) ─────────────────────────────────
function recordDistributor(data) {
  const ss      = SpreadsheetApp.openById(MIS_SHEET_ID);
  writeToAuditLog(ss, 'Distributor Check', data);
  const sheet   = getOrCreateFieldLog(ss);
  const nextRow = sheet.getLastRow() + 1;
  const details = {
    inStock:     data.inStock      || '',
    priceChange: data.priceChange  || 'No',
    priceNotes:  data.priceNotes   || '',
    ussdUpdated: data.ussdUpdated  || '',
  };
  sheet.getRange(nextRow, 1, 1, 7).setValues([[
    new Date(), data.officer || '', 'Distributor Check', data.date || '',
    data.distributor || '', data.notes || '', JSON.stringify(details),
  ]]);
  return jsonResp({ status: 'success', row: nextRow });
}

// ── SHOP VISIT (existing) ─────────────────────────────────────────
function recordShopVisit(data) {
  const ss      = SpreadsheetApp.openById(MIS_SHEET_ID);
  writeToAuditLog(ss, 'Shop Visit', data);
  const sheet   = getOrCreateFieldLog(ss);
  const nextRow = sheet.getLastRow() + 1;
  const details = {
    stockCondition: data.stockCondition || '',
    display:        data.display        || '',
    keeperPresent:  data.keeperPresent  || '',
    ordersTaken:    data.ordersTaken    || '',
  };
  sheet.getRange(nextRow, 1, 1, 7).setValues([[
    new Date(), data.officer || '', 'Shop Visit', data.date || '',
    data.shop || '', data.notes || '', JSON.stringify(details),
  ]]);
  return jsonResp({ status: 'success', row: nextRow });
}

// ── FARMER MEETING (existing) ─────────────────────────────────────
function recordFarmerMeeting(data) {
  const ss      = SpreadsheetApp.openById(MIS_SHEET_ID);
  writeToAuditLog(ss, 'Farmer Meeting', data);
  const sheet   = getOrCreateFieldLog(ss);
  const nextRow = sheet.getLastRow() + 1;
  const details = {
    group:       data.group                || '',
    attendance:  parseInt(data.attendance) || 0,
    topics:      data.topics               || '',
    ordersTaken: data.ordersTaken          || '',
  };
  sheet.getRange(nextRow, 1, 1, 7).setValues([[
    new Date(), data.officer || '', 'Farmer Meeting', data.date || '',
    data.village || '', data.notes || '', JSON.stringify(details),
  ]]);
  return jsonResp({ status: 'success', row: nextRow });
}

// ── SMS CAMPAIGN (existing) ───────────────────────────────────────
function recordSMSCampaign(data) {
  const ss      = SpreadsheetApp.openById(MIS_SHEET_ID);
  writeToAuditLog(ss, 'SMS Campaign', data);
  const sheet   = getOrCreateFieldLog(ss);
  const nextRow = sheet.getLastRow() + 1;
  const details = {
    offer:          data.offer                    || '',
    smsSent:        parseInt(data.smsSent)        || 0,
    ordersReceived: parseInt(data.ordersReceived) || 0,
  };
  sheet.getRange(nextRow, 1, 1, 7).setValues([[
    new Date(), data.officer || '', 'SMS Campaign', data.date || '',
    data.village || '', data.notes || '', JSON.stringify(details),
  ]]);
  return jsonResp({ status: 'success', row: nextRow });
}

// ── FIELD VOUCHER (existing) ──────────────────────────────────────
function recordFieldVoucher(data) {
  const ss    = SpreadsheetApp.openById(MIS_SHEET_ID);
  writeToAuditLog(ss, 'Field Voucher', data);

  const sheet   = ss.getSheetByName('Expenses') || ss.getSheets()[0];
  const nextRow = sheet.getLastRow() + 1;

  const desc = '[FIELD VOUCHER] Paid to: ' + (data.payee || '') +
               (data.idNumber ? ' (' + data.idNumber + ')' : '') +
               ' — ' + (data.purpose || '') +
               (data.project ? ' [' + data.project + ']' : '');

  sheet.getRange(nextRow, 1, 1, 10).setValues([[
    data.date     || '',
    desc,
    data.category || '',
    'Field',
    data.project  || '',
    parseFloat(data.amount) || 0,
    'Cash',
    data.account  || '',   // col H: Account (NEW)
    data.paidBy   || '',   // col I: Approved By
    '',                    // col J: Receipt #
  ]]);

  if (data.signature) {
    sheet.getRange(nextRow, 11).setValue('[Signature captured]');
    sheet.getRange(nextRow, 11).setNote('Field voucher signature captured by ' + (data.paidBy || 'unknown') + ' on ' + data.date);
  }

  return jsonResp({ status: 'success', row: nextRow });
}

// ════════════════════════════════════════════════════════════════
// NEW FIELD PWA HANDLERS
// ════════════════════════════════════════════════════════════════

// ── SHEET HELPER ─────────────────────────────────────────────────
function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.openById(MIS_SHEET_ID);
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#1e5c3a')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function appendRow(sheetName, headers, rowValues) {
  const sheet = getOrCreateSheet(sheetName, headers);
  sheet.appendRow(rowValues);
  return jsonResp({ status: 'success', sheet: sheetName, rows: sheet.getLastRow() - 1 });
}

function nowTZ() {
  return new Date().toLocaleString('en-TZ', { timeZone: 'Africa/Dar_es_Salaam' });
}

// ── FIELD DISTRIBUTOR VISIT ───────────────────────────────────────
function handleFieldDistributor(data) {
  writeToAuditLog(SpreadsheetApp.openById(MIS_SHEET_ID), 'Field Distributor', data);
  const headers = [
    'Timestamp','Officer','Date','Distributor Name','Location','Contact Person',
    'Phone','Products Discussed','Stock Level','Order Placed','Order Value (TZS)',
    'Next Visit Date','Issues','Notes'
  ];
  return appendRow('Distributor Visits', headers, [
    nowTZ(), data.officer||'', data.date||'', data.distributorName||'', data.location||'',
    data.contactPerson||'', data.phone||'',
    JSON.stringify(data.products||[]), data.stockLevel||'', data.orderPlaced||'',
    data.orderValue||0, data.nextVisitDate||'', data.issues||'', data.notes||''
  ]);
}

// ── FIELD SHOP VISIT ──────────────────────────────────────────────
function handleFieldShopVisit(data) {
  writeToAuditLog(SpreadsheetApp.openById(MIS_SHEET_ID), 'Field Shop Visit', data);
  const headers = [
    'Timestamp','Officer','Date','Shop Name','Owner Name','Location','Phone',
    'Products in Stock','Stock Levels','Sales This Month (TZS)','Challenges',
    'Support Needed','USSD Price Updated','Competitor Products','Rating','Notes'
  ];
  return appendRow('Shop Visits', headers, [
    nowTZ(), data.officer||'', data.date||'', data.shopName||'', data.ownerName||'',
    data.location||'', data.phone||'',
    JSON.stringify(data.productsInStock||[]), data.stockLevels||'',
    data.salesThisMonth||0, data.challenges||'', data.supportNeeded||'',
    data.ussdPriceUpdated||'No', data.competitorProducts||'', data.rating||'',
    data.notes||''
  ]);
}

// ── FIELD FARMER MEETING ──────────────────────────────────────────
function handleFieldFarmerMeeting(data) {
  writeToAuditLog(SpreadsheetApp.openById(MIS_SHEET_ID), 'Field Farmer Meeting', data);
  const headers = [
    'Timestamp','Officer','Date','Village / Location','Meeting Type',
    'Farmers Attended','Male','Female','Topics Covered','Key Challenges',
    'Products Interested In','Follow-up Actions','GPS Lat','GPS Long','Notes'
  ];
  return appendRow('Farmer Meetings', headers, [
    nowTZ(), data.officer||'', data.date||'', data.location||'', data.meetingType||'',
    data.farmersAttended||0, data.male||0, data.female||0,
    JSON.stringify(data.topics||[]), data.keyChallenges||'',
    JSON.stringify(data.productsInterested||[]), data.followUp||'',
    data.gpsLat||'', data.gpsLong||'', data.notes||''
  ]);
}

// ── FIELD SMS CAMPAIGN ────────────────────────────────────────────
function handleFieldSMS(data) {
  writeToAuditLog(SpreadsheetApp.openById(MIS_SHEET_ID), 'Field SMS Campaign', data);
  const headers = [
    'Timestamp','Officer','Date','Campaign Name','Target Group',
    'Message','Recipients Count','Language','Status','Notes'
  ];
  return appendRow('SMS Campaigns', headers, [
    nowTZ(), data.officer||'', data.date||'', data.campaignName||'', data.targetGroup||'',
    data.message||'', data.recipientsCount||0, data.language||'Swahili',
    data.status||'Sent', data.notes||''
  ]);
}

// ── DELIVERY — FIELD INITIATES ────────────────────────────────────
function handleDeliveryInitiate(data) {
  writeToAuditLog(SpreadsheetApp.openById(MIS_SHEET_ID), 'Delivery Initiated', data);

  const headers = [
    'Delivery Ref','Timestamp Initiated','Initiated By','Date','Shop Name',
    'Owner Name','Location','Phone','Products','Quantities','Total Value (TZS)',
    'Transport Mode','Driver Name','Driver Phone','ETA','Notes',
    'Status','Timestamp Confirmed','Confirmed By','Package Condition',
    'Items Received','Confirm Notes','Signature'
  ];

  const ss    = SpreadsheetApp.openById(MIS_SHEET_ID);
  let   sheet = ss.getSheetByName('Deliveries');
  if (!sheet) {
    sheet = ss.insertSheet('Deliveries');
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#1e5c3a').setFontColor('#ffffff').setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  const ref = data.deliveryRef || ('DEL-' + Date.now());

  // Support both field naming conventions:
  // field.html sends: officer → 'from', shopName → 'to', date → 'dispatchDate'
  const officer   = data.officer   || data.from        || data.initiatedBy || '';
  const shopName  = data.shopName  || data.to          || '';
  const date      = data.date      || data.dispatchDate || '';
  const ownerName = data.ownerName || data.shopkeeper  || '';

  const productsStr = Array.isArray(data.items)
    ? data.items.map(i => i.product + ' x' + i.qty).join(', ')
    : (data.products || '');
  const qtyStr = Array.isArray(data.items)
    ? data.items.map(i => i.qty).join(', ') : '';

  sheet.appendRow([
    ref, nowTZ(), officer, date, shopName,
    ownerName, data.location||'', data.phone||'',
    productsStr, qtyStr, data.totalValue||0,
    data.transportMode || data.transportType || '',
    data.driverName || data.transporter || '',
    data.driverPhone||'', data.eta || data.expectedArrival || '',
    [data.notes||'', data.source ? '[source:' + data.source + ']' : ''].filter(Boolean).join(' '),
    'Initiated', '', '', '', '', '', ''
  ]);

  // If this is a warehouse dispatch from André & Ross, reduce warehouse stock immediately
  const _srcD = (data.source || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
  const isWarehouseDispatch = _srcD.includes('andre') || _srcD.includes('warehouse');
  let stockMovement = null;
  if (isWarehouseDispatch && Array.isArray(data.items) && data.items.length > 0) {
    stockMovement = moveWarehouseStock(data.items, shopName, 'dispatch');
    writeToAuditLog(ss, 'Warehouse Stock Dispatched', { ref: ref, shopName: shopName, movement: stockMovement });
  }

  return jsonResp({ status: 'success', deliveryRef: ref, stockMovement: stockMovement });
}

// ── INVENTORY MOVEMENT — André & Ross ↔ Shop ─────────────────────
// direction: 'dispatch' → reduce col 9 (André&Ross), 'receive' → increase shop col
// items: [{product, qty}], shopName: lowercase shop key
// Returns array of {product, moved, error} for audit log
function moveWarehouseStock(items, shopName, direction) {
  const INVENTORY_ID = '1y3ZAm1JuKLxrs8Ck_ueB-hbmMQ17wcGgSdZUxEafvZs';
  const ANDRE_COL = 9; // col I = André & Ross (1-indexed)
  const SHOP_COL_MAP = {
    'endasaki shop':      10,
    'ikulimambo shop':    11,
    'isagwa shop':        12,
    'kibebe shop':        13,
    'luganga shop':       14,
    "ng'enza shop":       15,
    'ilala simba shop':   16,
    'mibikimitali shop':  17,
    "kinywang'anga shop": 18,
    'holo shop':          19,
  };

  const shopKey = (shopName || '').toLowerCase().trim();
  const shopCol = SHOP_COL_MAP[shopKey];
  if (!shopCol) return [{ error: 'Unknown shop: ' + shopName }];

  try {
    const ss    = SpreadsheetApp.openById(INVENTORY_ID);
    const sheet = ss.getSheetByName('Stock by Shop');
    if (!sheet) return [{ error: 'Stock by Shop sheet not found' }];

    const lastRow = sheet.getLastRow();
    if (lastRow < 5) return [{ error: 'No data rows in inventory sheet' }];

    // Read product names (col B) and both relevant quantity columns
    const data = sheet.getRange(5, 2, lastRow - 4, Math.max(ANDRE_COL, shopCol) - 1).getValues();
    // data[i][0] = product name (col B), data[i][ANDRE_COL-2] = André&Ross qty, data[i][shopCol-2] = shop qty

    const results = [];

    items.forEach(function(item) {
      const productName = String(item.product || '').trim().toUpperCase();
      const qty = parseInt(item.qty) || 0;
      if (!productName || qty <= 0) return;

      // Find matching row (case-insensitive)
      let matchRow = -1;
      for (let i = 0; i < data.length; i++) {
        const rowName = String(data[i][0] || '').trim().toUpperCase();
        if (rowName === productName) { matchRow = i + 5; break; } // +5 because data starts at row 5
      }

      if (matchRow === -1) {
        results.push({ product: item.product, qty: qty, error: 'Product not found in inventory' });
        return;
      }

      if (direction === 'dispatch') {
        // Reduce André & Ross stock
        const andreCell = sheet.getRange(matchRow, ANDRE_COL);
        const currentAndre = parseInt(andreCell.getValue()) || 0;
        const newAndre = Math.max(0, currentAndre - qty);
        andreCell.setValue(newAndre);
        results.push({ product: item.product, qty: qty, andreFrom: currentAndre, andreTo: newAndre });
        // Log to Manual Change Log
        logManualChange(INVENTORY_ID, {
          tab:          'Stock by Shop',
          cellRange:    'Row ' + matchRow + ' Col I (André & Ross)',
          productField: item.product + ' — André & Ross qty',
          before:       currentAndre,
          after:        newAndre,
          reason:       'Delivery dispatch (GAS auto): qty ' + qty + ' dispatched to ' + shopName,
          changedBy:    'GAS (auto)',
        });

      } else if (direction === 'receive') {
        // Increase shop stock
        const shopCell = sheet.getRange(matchRow, shopCol);
        const currentShop = parseInt(shopCell.getValue()) || 0;
        const newShop = currentShop + qty;
        shopCell.setValue(newShop);
        results.push({ product: item.product, qty: qty, shopFrom: currentShop, shopTo: newShop });
        // Log to Manual Change Log
        logManualChange(INVENTORY_ID, {
          tab:          'Stock by Shop',
          cellRange:    'Row ' + matchRow + ' Col ' + shopCol,
          productField: item.product + ' — ' + shopName + ' qty',
          before:       currentShop,
          after:        newShop,
          reason:       'Delivery receive (GAS auto): qty ' + qty + ' received at ' + shopName,
          changedBy:    'GAS (auto)',
        });
      }
    });

    return results;
  } catch (err) {
    return [{ error: 'Inventory update failed: ' + err.message }];
  }
}

// ── SIGNATURE → DRIVE FILE ───────────────────────────────────────
const DELIVERY_RECORDS_FOLDER_ID = '1wgm_yjBjwFqAk2gbwSVHaYu-Fw-dVV-e';

function saveSignatureToDrive(ref, shopName, base64DataUrl) {
  try {
    // base64DataUrl is "data:image/png;base64,<data>"
    const matches = base64DataUrl.match(/^data:image\/(png|jpeg|jpg);base64,(.+)$/);
    if (!matches) return '[signature: invalid format]';

    const mimeType = matches[1] === 'jpg' ? 'image/jpeg' : 'image/' + matches[1];
    const decoded  = Utilities.base64Decode(matches[2]);
    const blob     = Utilities.newBlob(decoded, mimeType, ref + '-signature.png');

    const folder = DriveApp.getFolderById(DELIVERY_RECORDS_FOLDER_ID);
    const file   = folder.createFile(blob);
    file.setName(ref + ' — ' + shopName + ' — Signature.png');

    return file.getUrl();
  } catch (err) {
    Logger.log('saveSignatureToDrive failed: ' + err.message);
    return '[signature: save failed — ' + err.message + ']';
  }
}

// ── DELIVERY — DUKA CONFIRMS ──────────────────────────────────────
function handleDeliveryConfirm(data) {
  writeToAuditLog(SpreadsheetApp.openById(MIS_SHEET_ID), 'Delivery Confirmed', data);

  const ss    = SpreadsheetApp.openById(MIS_SHEET_ID);
  const sheet = ss.getSheetByName('Deliveries');

  if (!sheet) {
    return jsonResp({ status: 'error', message: 'Deliveries sheet not found — no delivery initiated yet' });
  }

  const ref      = (data.deliveryRef || '').trim().toUpperCase();
  const shopName = data.shopName || '';

  // Save signature image to Drive and get the file URL
  const sigUrl = data.signature
    ? saveSignatureToDrive(ref, shopName, data.signature)
    : '';

  const rows = sheet.getDataRange().getValues();

  // Check if this delivery originated from André & Ross warehouse
  // by reading the initiating row's transport/source field or delivery ref prefix
  const _srcC = (data.source || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
  let isWarehouseDelivery = _srcC.includes('andre') || _srcC.includes('warehouse');

  let stockMovement = null;

  for (let i = 1; i < rows.length; i++) {
    if ((rows[i][0] || '').toString().trim().toUpperCase() === ref) {
      const r = i + 1;

      // If not flagged explicitly, check the Notes column of the original row for warehouse marker
      if (!isWarehouseDelivery) {
        const origNotes = String(rows[i][15] || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
        if (origNotes.includes('andre') || origNotes.includes('warehouse') || origNotes.includes('[source:')) {
          isWarehouseDelivery = true;
        }
      }

      sheet.getRange(r, 17).setValue('Confirmed');
      sheet.getRange(r, 18).setValue(nowTZ());
      sheet.getRange(r, 19).setValue(data.shopkeeperName || data.confirmedBy || '');
      sheet.getRange(r, 20).setValue(data.packageCondition || '');
      sheet.getRange(r, 21).setValue(data.itemsReceived || '');
      sheet.getRange(r, 22).setValue(data.notes || '');
      sheet.getRange(r, 23).setValue(sigUrl);
      sheet.getRange(r, 17).setBackground('#e6f4ea').setFontColor('#137333');

      // Move stock into shop column now that shopkeeper has confirmed receipt
      if (isWarehouseDelivery && Array.isArray(data.items) && data.items.length > 0) {
        stockMovement = moveWarehouseStock(data.items, shopName, 'receive');
        writeToAuditLog(ss, 'Warehouse Stock Received', { ref: ref, shopName: shopName, movement: stockMovement });
      }

      return jsonResp({ status: 'success', deliveryRef: ref, updatedRow: r, signatureUrl: sigUrl, stockMovement: stockMovement });
    }
  }

  // Ref not found — append as standalone confirmation
  if (isWarehouseDelivery && Array.isArray(data.items) && data.items.length > 0) {
    stockMovement = moveWarehouseStock(data.items, shopName, 'receive');
    writeToAuditLog(ss, 'Warehouse Stock Received (unmatched ref)', { ref: ref, shopName: shopName, movement: stockMovement });
  }

  sheet.appendRow([
    ref, '', '', '', shopName, data.shopkeeperName||'', '', '', '', '', 0,
    '', '', '', '', '',
    'Confirmed', nowTZ(), data.shopkeeperName||'', data.packageCondition||'',
    data.itemsReceived||'', data.notes||'', sigUrl
  ]);
  return jsonResp({ status: 'success', deliveryRef: ref, note: 'Ref not found — appended as new confirmation', signatureUrl: sigUrl, stockMovement: stockMovement });
}

// ── SITE ASSESSMENT ───────────────────────────────────────────────
function handleSiteAssessment(data) {
  writeToAuditLog(SpreadsheetApp.openById(MIS_SHEET_ID), 'Site Assessment', data);
  const headers = [
    'Timestamp','Officer','Date','Site Name','Region','District','Village',
    'GPS Lat','GPS Long','Land Size (acres)','Soil Type','Water Source',
    'Current Crops','Recommended Products','Farmer Name','Farmer Phone',
    'Assessment Score','Viability','Follow-up Date','Photo Count','Notes'
  ];
  return appendRow('Site Assessments', headers, [
    nowTZ(), data.officer||'', data.date||'', data.siteName||'', data.region||'',
    data.district||'', data.village||'', data.gpsLat||'', data.gpsLong||'',
    data.landSize||'', data.soilType||'', data.waterSource||'',
    JSON.stringify(data.currentCrops||[]), JSON.stringify(data.recommendedProducts||[]),
    data.farmerName||'', data.farmerPhone||'', data.assessmentScore||'',
    data.viability||'', data.followUpDate||'', data.photoCount||0, data.notes||''
  ]);
}

// ── FIELD VOUCHER (new Field PWA type) ───────────────────────────
function handleFieldVoucherNew(data) {
  // Field vouchers from the PWA are payment vouchers (cash payments to payees),
  // NOT farmer input vouchers. Write them to Expenses, same as recordFieldVoucher.
  const ss = SpreadsheetApp.openById(MIS_SHEET_ID);
  writeToAuditLog(ss, 'Field Voucher (New)', data);

  const sheet   = ss.getSheetByName('Expenses') || ss.getSheets()[0];
  const nextRow = sheet.getLastRow() + 1;

  const desc = '[FIELD VOUCHER] Paid to: ' + (data.payee || '') +
               (data.idNumber ? ' (' + data.idNumber + ')' : '') +
               ' — ' + (data.purpose || '') +
               (data.project ? ' [' + data.project + ']' : '');

  sheet.getRange(nextRow, 1, 1, 10).setValues([[
    data.date     || '',
    desc,
    data.category || '',
    'Field',
    data.project  || '',
    parseFloat(data.amount) || 0,
    'Cash',
    data.account  || '',   // col H: Account
    data.paidBy   || '',   // col I: Approved By
    '',                    // col J: Receipt #
  ]]);

  if (data.signature) {
    sheet.getRange(nextRow, 11).setValue('[Signature captured]');
    sheet.getRange(nextRow, 11).setNote('Field voucher signature captured by ' + (data.paidBy || 'unknown') + ' on ' + data.date);
  }

  return jsonResp({ status: 'success', row: nextRow });
}

// ── WEEKLY REPORT ─────────────────────────────────────────────────
function handleWeeklyReport(data) {
  writeToAuditLog(SpreadsheetApp.openById(MIS_SHEET_ID), 'Weekly Report', data);
  const headers = [
    'Timestamp','Officer','Week Starting','Week Ending',
    'Distributor Visits','Shop Visits','Farmer Meetings','Farmers Reached',
    'Deliveries Made','Vouchers Issued','New Sites Assessed',
    'SMS Campaigns','Revenue Collected (TZS)',
    'Key Achievements','Challenges','Next Week Plan','Notes'
  ];
  return appendRow('Weekly Reports', headers, [
    nowTZ(), data.officer||'', data.weekStart||'', data.weekEnd||'',
    data.distributorVisits||0, data.shopVisits||0, data.farmerMeetings||0,
    data.farmersReached||0, data.deliveriesMade||0, data.vouchersIssued||0,
    data.newSitesAssessed||0, data.smsCampaigns||0, data.revenueCollected||0,
    data.keyAchievements||'', data.challenges||'', data.nextWeekPlan||'', data.notes||''
  ]);
}

// ════════════════════════════════════════════════════════════════
// NEW DUKA PWA HANDLERS
// ════════════════════════════════════════════════════════════════

// ── STOCK REQUEST ─────────────────────────────────────────────────
function handleStockRequest(data) {
  writeToAuditLog(SpreadsheetApp.openById(MIS_SHEET_ID), 'Duka Stock Request', data);
  const headers = [
    'Timestamp','Date','Shop Name','Owner Name','Items Requested',
    'Urgency','Notes','Submitted By','Status'
  ];
  const itemsStr = Array.isArray(data.items)
    ? data.items.map(i => i.product + ' (x' + i.qty + ')').join('; ')
    : '';
  return appendRow('Stock Requests', headers, [
    nowTZ(), data.date||'', data.shopName||'', data.ownerName||'',
    itemsStr, data.urgency||'', data.notes||'', data.submittedBy||'', 'Pending'
  ]);
}

// ── ISSUE REPORT ──────────────────────────────────────────────────
function handleIssueReport(data) {
  writeToAuditLog(SpreadsheetApp.openById(MIS_SHEET_ID), 'Duka Issue Report', data);
  const headers = [
    'Timestamp','Date','Shop Name','Shopkeeper','Issue Type',
    'Description','Urgency','Contact Phone','Reported At','Status'
  ];
  return appendRow('Issue Reports', headers, [
    nowTZ(), data.date||'', data.shopName||'', data.shopkeeperName||'',
    data.issueType||'', data.description||'', data.urgency||'',
    data.contactPhone||'', data.reportedAt||nowTZ(), 'Open'
  ]);
}

// ── POS SALE ──────────────────────────────────────────────────────
// ════════════════════════════════════════════════════════════════
// STOCK PURCHASE — Stella records supplier purchases
// ════════════════════════════════════════════════════════════════
function handleStockPurchase(data) {
  const ss = SpreadsheetApp.openById(MIS_SHEET_ID);
  writeToAuditLog(ss, 'Stock Purchase', data);

  // Get or create "Stock Purchases" tab
  let sheet = ss.getSheetByName('Stock Purchases');
  if (!sheet) {
    sheet = ss.insertSheet('Stock Purchases');
    // Header row
    sheet.getRange(1, 1, 1, 11).setValues([[
      'Purchase ID', 'Date', 'Supplier', 'Payment Method', 'Account',
      'Receipt Ref', 'Product', 'Quantity', 'Unit Cost (TZS)', 'Line Total (TZS)', 'Recorded By'
    ]]);
    sheet.getRange(1, 1, 1, 11).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  const purchaseId  = data.purchaseId || ('PUR-' + Date.now());
  const date        = data.date        || '';
  const supplier    = data.supplier    || '';
  const payment     = data.payment     || '';
  const receipt     = data.receipt     || '';
  const recordedBy  = data.recordedBy  || '';
  const items       = Array.isArray(data.items) ? data.items : [];

  // ── Guard: items must be present and non-empty ────────────────────
  if (items.length === 0) {
    writeToAuditLog(ss, 'Stock Purchase ERROR', {
      purchaseId: purchaseId,
      supplier:   supplier,
      error:      'items array missing or empty — sheet write skipped',
      rawData:    JSON.stringify(data)
    });
    return jsonResp({
      status:     'error',
      purchaseId: purchaseId,
      error:      'No line items received. Sheet was NOT updated. Check audit log and re-submit.'
    });
  }

  // One row per line item
  const rows = items.map(function(item) {
    return [
      purchaseId,            // A: Purchase ID
      date,                  // B: Date
      supplier,              // C: Supplier
      payment,               // D: Payment Method
      data.account || '',    // E: Account
      receipt,               // F: Receipt Ref
      item.product || '',    // G: Product
      Number(item.qty)       || 0,    // H: Quantity
      Number(item.unitCost)  || 0,    // I: Unit Cost
      Number(item.lineTotal) || 0,    // J: Line Total
      recordedBy             // K: Recorded By
    ];
  });

  try {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 11).setValues(rows);
  } catch (sheetErr) {
    writeToAuditLog(ss, 'Stock Purchase SHEET WRITE ERROR', {
      purchaseId: purchaseId,
      supplier:   supplier,
      error:      sheetErr.message,
      rows:       rows
    });
    return jsonResp({
      status:     'error',
      purchaseId: purchaseId,
      error:      'Sheet write failed: ' + sheetErr.message + '. Items were logged in audit — contact admin.'
    });
  }

  // ── Update André & Ross stock in Inventory sheet ──────────────────
  const stockMovement = addToWarehouseStock(items);
  writeToAuditLog(ss, 'Warehouse Stock Received (Purchase)', {
    purchaseId: purchaseId, supplier: supplier, movement: stockMovement
  });

  return jsonResp({ status: 'ok', purchaseId: purchaseId, rowsAdded: rows.length, stockMovement: stockMovement });
}

// ── Add purchased stock to André & Ross (col I) in Inventory sheet ──
function addToWarehouseStock(items) {
  const INVENTORY_ID = '1y3ZAm1JuKLxrs8Ck_ueB-hbmMQ17wcGgSdZUxEafvZs';
  const ANDRE_COL    = 9; // col I = André & Ross (1-indexed)

  try {
    const ss    = SpreadsheetApp.openById(INVENTORY_ID);
    const sheet = ss.getSheetByName('Stock by Shop');
    if (!sheet) return [{ error: 'Stock by Shop sheet not found' }];

    const lastRow = sheet.getLastRow();
    if (lastRow < 5) return [{ error: 'No data rows in inventory sheet' }];

    // Read product names (col B) from row 5 onward
    const productNames = sheet.getRange(5, 2, lastRow - 4, 1).getValues();

    const results = [];

    // Normalise a product name for fuzzy comparison:
    // uppercase, collapse all whitespace to single space, strip non-alphanumeric except space
    function normName(s) {
      return String(s || '').toUpperCase().replace(/\s+/g, ' ').replace(/[^A-Z0-9 ]/g, '').trim();
    }

    items.forEach(function(item) {
      const productName     = String(item.product || '').trim().toUpperCase();
      const productNameNorm = normName(item.product);
      const qty = parseInt(item.qty) || 0;
      if (!productName || qty <= 0) return;

      // Find matching row — exact match first, then normalised match, then partial
      let matchRow = -1;
      for (let i = 0; i < productNames.length; i++) {
        const rowName = String(productNames[i][0] || '').trim().toUpperCase();
        if (rowName === productName) { matchRow = i + 5; break; }
      }
      // Normalised match — strips spaces/punctuation so "Can Plus (5kgs)" == "CAN PLUS (5 KGS)"
      if (matchRow === -1) {
        for (let i = 0; i < productNames.length; i++) {
          const rowNorm = normName(productNames[i][0]);
          if (rowNorm === productNameNorm) { matchRow = i + 5; break; }
        }
      }
      // Partial match fallback (e.g. "TEMBO 719" matches "TEMBO 719 - ENDASAKI")
      if (matchRow === -1) {
        for (let i = 0; i < productNames.length; i++) {
          const rowName = String(productNames[i][0] || '').trim().toUpperCase();
          if (rowName.startsWith(productName) || productName.startsWith(rowName)) {
            matchRow = i + 5; break;
          }
        }
      }
      // Normalised partial match fallback
      if (matchRow === -1) {
        for (let i = 0; i < productNames.length; i++) {
          const rowNorm = normName(productNames[i][0]);
          if (rowNorm.startsWith(productNameNorm) || productNameNorm.startsWith(rowNorm)) {
            matchRow = i + 5; break;
          }
        }
      }

      if (matchRow === -1) {
        // If this is a new product submitted from the PWA, create a new row
        if (item.isNew) {
          const nextRow     = sheet.getLastRow() + 1;
          const rowNum      = nextRow - 4; // sequential # (row 5 = #1)
          const buyPrice    = Number(item.unitCost)   || 0;
          const sellPrice   = Number(item.sellPrice)  || 0;
          const reorderLvl  = Number(item.reorderLevel) || 0;
          const maxLevel    = reorderLvl * 3 || 0;

          // Col A=#, B=Product, C=Category, D=Buy, E=Sell, F=Margin%, G=Reorder, H=Max
          // Col I (9) = André & Ross, J–S = 10 shops (all 0), T=TOTAL formula, U=Stock Value formula, V=STATUS formula
          const marginFormula   = sellPrice > 0
            ? '=IFERROR(ROUND((E' + nextRow + '-D' + nextRow + ')/E' + nextRow + '*100,1)&"%","")' : '"N/A"';
          const totalFormula    = '=SUM(I' + nextRow + ':S' + nextRow + ')';
          const valueFormula    = '=T' + nextRow + '*D' + nextRow;
          const statusFormula   = '=IF(T' + nextRow + '=0,"OUT OF STOCK",IF(T' + nextRow + '<=G' + nextRow + ',"REORDER","OK"))';

          // Write the static columns first (A–I and J–S as 0)
          const newRow = [
            rowNum,
            productName,
            item.category || '',
            buyPrice,
            sellPrice,
            '',           // Margin% — formula written separately
            reorderLvl,
            maxLevel,
            qty,          // André & Ross = purchased qty
            0, 0, 0, 0, 0, 0, 0, 0, 0, 0,  // 10 shops = 0
            '',           // TOTAL — formula
            '',           // Stock Value — formula
            ''            // STATUS — formula
          ];
          sheet.getRange(nextRow, 1, 1, newRow.length).setValues([newRow]);

          // Write formulas into F, T, U, V
          sheet.getRange(nextRow, 6).setFormula(
            '=IFERROR(ROUND((E' + nextRow + '-D' + nextRow + ')/E' + nextRow + '*100,1)&"%","")');
          sheet.getRange(nextRow, 20).setFormula('=SUM(I' + nextRow + ':S' + nextRow + ')');
          sheet.getRange(nextRow, 21).setFormula('=T' + nextRow + '*D' + nextRow);
          sheet.getRange(nextRow, 22).setFormula(
            '=IF(T' + nextRow + '=0,"OUT OF STOCK",IF(T' + nextRow + '<=G' + nextRow + ',"REORDER","OK"))');

          // Log the new product creation
          logManualChange('1y3ZAm1JuKLxrs8Ck_ueB-hbmMQ17wcGgSdZUxEafvZs', {
            tab: 'Stock by Shop',
            cellRange: 'Row ' + nextRow,
            productField: productName,
            before: '(did not exist)',
            after: 'Created — Qty ' + qty + ', Buy ' + buyPrice + ', Sell ' + sellPrice,
            reason: 'New product added via Expense PWA purchase',
            changedBy: 'Expense PWA'
          });

          results.push({
            product: item.product, qty: qty, action: 'NEW PRODUCT CREATED',
            row: nextRow, category: item.category, buyPrice: buyPrice, sellPrice: sellPrice
          });
          // Update productNames array so a second item with same name in same batch finds it
          productNames.push([productName]);
          return;
        }

        // Product not found and not flagged as new — log it but don't fail
        results.push({ product: item.product, qty: qty, error: 'Product not found in inventory — added to Stock Purchases only' });
        return;
      }

      // Increase André & Ross quantity
      const cell    = sheet.getRange(matchRow, ANDRE_COL);
      const current = parseInt(cell.getValue()) || 0;
      const newQty  = current + qty;
      cell.setValue(newQty);
      results.push({ product: item.product, qty: qty, andreFrom: current, andreTo: newQty });
    });

    return results;
  } catch (err) {
    return [{ error: 'Inventory update failed: ' + err.message }];
  }
}

function handlePosSale(data) {
  const ss = SpreadsheetApp.openById(MIS_SHEET_ID);
  writeToAuditLog(ss, 'Duka POS Sale', data);

  const sheet = ss.getSheetByName('Sales & Revenue');
  if (!sheet) return jsonResp({ status: 'error', message: 'Sales & Revenue sheet not found' });

  // Summarise items: "DAP x2 @ 55,000 | CAN x1 @ 32,000"
  const itemsSummary = (data.items || []).map(function(item) {
    return item.product + ' x' + item.qty + ' @ ' + Number(item.unitPrice).toLocaleString();
  }).join(' | ');

  // Payment method — Swahili labels matching the PWA
  const paymentLabels = {
    'cash':   'Pesa Taslimu',
    'mpesa':  'M-Pesa / Simu',
    'credit': 'Mkopo / Deni',
    'other':  'Nyingine'
  };
  const paymentLabel = paymentLabels[data.paymentMethod] || data.paymentMethod || '';

  // Sale ID: shopKey-YYYYMMDD-HHMM
  const saleId = (data.shopKey || 'unknown') + '-' +
                 (data.saleDate || '').replace(/-/g, '') + '-' +
                 (data.saleTime || '').replace(':', '');

  // Month and Week labels (matching existing Loyverse rows)
  const saleDate  = new Date(data.saleDate);
  const monthLabel = Utilities.formatDate(saleDate, 'Africa/Dar_es_Salaam', 'MMMM yyyy');
  const startOfYear = new Date(saleDate.getFullYear(), 0, 1);
  const weekNum = Math.ceil(((saleDate - startOfYear) / 86400000 + startOfYear.getDay() + 1) / 7);
  const weekLabel = 'Week ' + weekNum;

  // Columns A–L match existing rows; M–R are POS-only extras added Dec 2026
  sheet.appendRow([
    data.saleDate        || '',   // A: Date
    data.shopName        || '',   // B: Shop
    'POS Sale',                   // C: Category
    Number(data.totalAmount) || 0,// D: Revenue (TZS)
    1,                            // E: Transactions (1 per sale)
    Number(data.totalAmount) || 0,// F: Avg Transaction Value
    '',                           // G: Target (TZS) — blank; Loyverse rows carry this
    '',                           // H: vs Target
    '',                           // I: vs Target %
    monthLabel,                   // J: Month
    weekLabel,                    // K: Week
    data.notes           || '',   // L: Notes
    data.saleTime        || '',   // M: Time
    paymentLabel,                 // N: Payment Method
    itemsSummary,                 // O: Items Summary
    data.buyerName       || '',   // P: Buyer Name
    saleId,                       // Q: Sale ID
    'Duka PWA'                    // R: Source
  ]);

  // Write one row per item to Sale Line Items tab
  try {
    const liSheet = ss.getSheetByName('Sale Line Items');
    if (liSheet) {
      (data.items || []).forEach(function(item) {
        const unitPrice = Number(item.unitPrice) || 0;
        const qty       = Number(item.qty)       || 0;
        liSheet.appendRow([
          saleId,                          // A: Sale ID
          data.saleDate      || '',        // B: Date
          data.shopName      || '',        // C: Shop
          item.product       || '',        // D: Product
          item.category      || '',        // E: Category
          qty,                             // F: Quantity
          unitPrice,                       // G: Unit Price (TZS)
          unitPrice * qty,                 // H: Line Total (TZS)
          paymentLabel,                    // I: Payment Method
          'Duka PWA'                       // J: Source
        ]);
      });
    }
  } catch(e) { Logger.log('Sale Line Items write error: ' + e.message); }

  // Deduct sold quantities from Stock by Shop
  try { deductStockForSale(data.shopKey, data.items || []); } catch(e) { Logger.log('Stock deduction error: ' + e.message); }

  return jsonResp({ status: 'success', saleId: saleId, totalAmount: data.totalAmount });
}

function deductStockForSale(shopKey, items) {
  if (!shopKey || !items.length) return;

  const SHOP_COL = {
    'endasaki-shop':      10,
    'ikulimambo-shop':    11,
    'isagwa-shop':        12,
    'kibebe-shop':        13,
    'luganga-shop':       14,
    'ngenza-shop':        15,
    'ilala-simba-shop':   16,
    'mibikimitali-shop':  17,
    'kinywanganga-shop':  18,
    'holo-shop':          19,
  };

  const shopCol = SHOP_COL[shopKey];
  if (!shopCol) return; // no column mapped for this shop

  const invSS = SpreadsheetApp.openById('1y3ZAm1JuKLxrs8Ck_ueB-hbmMQ17wcGgSdZUxEafvZs');
  const sheet = invSS.getSheetByName('Stock by Shop');
  if (!sheet) return;

  // Headers on row 3, data from row 5. Read col B (product names) and the shop col.
  const lastRow = sheet.getLastRow();
  if (lastRow < 5) return;

  const nameCol = 2; // col B = product names
  const numRows = lastRow - 4; // data starts row 5

  const names = sheet.getRange(5, nameCol, numRows, 1).getValues(); // [[name], ...]
  const stocks = sheet.getRange(5, shopCol, numRows, 1).getValues(); // [[qty], ...]

  // Build a lookup: UPPERCASE product name → row index (0-based)
  const nameIndex = {};
  names.forEach(function(r, i) {
    if (r[0]) nameIndex[String(r[0]).toUpperCase().trim()] = i;
  });

  // Deduct each sold item
  items.forEach(function(item) {
    const key = String(item.product || '').toUpperCase().trim();
    if (key === '' || !(key in nameIndex)) return;
    const i = nameIndex[key];
    const current = parseInt(stocks[i][0]) || 0;
    const sold = parseInt(item.qty) || 0;
    const newQty = Math.max(0, current - sold);
    const rowNum = 5 + i;
    sheet.getRange(rowNum, shopCol).setValue(newQty);
    // Log to Manual Change Log
    logManualChange('1y3ZAm1JuKLxrs8Ck_ueB-hbmMQ17wcGgSdZUxEafvZs', {
      tab:          'Stock by Shop',
      cellRange:    'Row ' + rowNum + ' Col ' + shopCol,
      productField: item.product + ' — ' + shopKey + ' qty',
      before:       current,
      after:        newQty,
      reason:       'POS sale (GAS auto): ' + sold + ' units sold at ' + shopKey,
      changedBy:    'GAS (auto)',
    });
  });
}

// ════════════════════════════════════════════════════════════════
// SHARED HELPERS
// ════════════════════════════════════════════════════════════════

// ── MANUAL CHANGE LOG ────────────────────────────────────────────
// Appends a row to the "Manual Change Log" tab on a given spreadsheet.
// spreadsheetId: ID of the target sheet (Inventory or MIS)
// entry: { tab, cellRange, productField, before, after, reason, changedBy }
function logManualChange(spreadsheetId, entry) {
  try {
    const ss    = SpreadsheetApp.openById(spreadsheetId);
    const log   = ss.getSheetByName('Manual Change Log');
    if (!log) return; // tab doesn't exist yet — skip silently

    const now        = new Date();
    const dateStr    = Utilities.formatDate(now, 'Africa/Dar_es_Salaam', 'yyyy-MM-dd');
    const timeStr    = Utilities.formatDate(now, 'Africa/Dar_es_Salaam', 'HH:mm');
    const sheetLabel = spreadsheetId === '1y3ZAm1JuKLxrs8Ck_ueB-hbmMQ17wcGgSdZUxEafvZs'
                       ? 'Inventory' : 'MIS';

    const nextRow = log.getLastRow() + 1;
    log.getRange(nextRow, 1, 1, 10).setValues([[
      dateStr,
      timeStr,
      sheetLabel,
      entry.tab          || '',
      entry.cellRange    || '',
      entry.productField || '',
      entry.before       !== undefined ? String(entry.before) : '',
      entry.after        !== undefined ? String(entry.after)  : '',
      entry.reason       || '',
      entry.changedBy    || 'GAS (auto)',
    ]]);
  } catch(e) {
    Logger.log('Change log write failed: ' + e.message);
  }
}

function writeToAuditLog(ss, type, data) {
  try {
    let log = ss.getSheetByName('PWA Audit Log');
    if (!log) {
      log = ss.insertSheet('PWA Audit Log');
      log.getRange(1, 1, 1, 5).setValues([[
        'Timestamp', 'Submitted By', 'Entry Type', 'Entry Date', 'Full Data (JSON)'
      ]]);
      log.getRange(1, 1, 1, 5).setFontWeight('bold');
      log.setFrozenRows(1);
      log.getRange(1, 1, 1, 5).protect().setDescription('Audit log header — do not edit');
    }
    const nextRow = log.getLastRow() + 1;
    log.getRange(nextRow, 1, 1, 5).setValues([[
      new Date(),
      data.paidBy || data.recordedBy || data.officer || data.submittedBy || data.shopkeeperName || 'Unknown',
      type,
      data.date || '',
      JSON.stringify(data),
    ]]);
  } catch(e) {
    Logger.log('Audit log write failed: ' + e.message);
  }
}

function jsonResp(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const params = e ? e.parameter : {};
  const action  = params.action || '';

  // ── PENDING DELIVERIES for Duka PWA ────────────────────────────
  if (action === 'pending_deliveries') {
    const shopName = (params.shop || '').trim();
    if (!shopName) {
      return jsonResp({ status: 'error', message: 'Missing shop parameter' });
    }

    try {
      const ss    = SpreadsheetApp.openById(MIS_SHEET_ID);
      const sheet = ss.getSheetByName('Deliveries');
      if (!sheet) return jsonResp([]);

      const lastRow = sheet.getLastRow();
      if (lastRow < 2) return jsonResp([]);

      // Actual sheet columns (0-indexed):
      // A[0]=Delivery Ref, B[1]=Timestamp Initiated, C[2]=Initiated By,
      // D[3]=Date, E[4]=Shop Name, F[5]=Owner Name, G[6]=Location,
      // H[7]=Phone, I[8]=Products, J[9]=Quantities, K[10]=Total Value,
      // L[11]=Transport Mode, M[12]=Driver Name, N[13]=Driver Phone,
      // O[14]=ETA, P[15]=Notes, Q[16]=Status
      const data = sheet.getRange(2, 1, lastRow - 1, 17).getValues();

      const pending = [];
      data.forEach(row => {
        const ref          = String(row[0]  || '').trim();  // A: Delivery Ref
        const dispatchDate = String(row[3]  || '').trim();  // D: Date
        const toShop       = String(row[4]  || '').trim();  // E: Shop Name
        const fromOfficer  = String(row[2]  || '').trim();  // C: Initiated By
        const productsRaw  = String(row[8]  || '').trim();  // I: Products (e.g. "DAP x5, CAN x2")
        const qtyRaw       = String(row[9]  || '').trim();  // J: Quantities
        const status       = String(row[16] || '').trim().toLowerCase(); // Q: Status

        if (toShop.toLowerCase() === shopName.toLowerCase() && status === 'initiated') {
          // Products are stored as "DAP x5, CAN x2" — parse into items array
          let items = [];
          if (productsRaw) {
            productsRaw.split(',').forEach(part => {
              const m = part.trim().match(/^(.+?)\s+x\s*(.+)$/i);
              if (m) {
                items.push({ product: m[1].trim(), qty: m[2].trim() });
              } else if (part.trim()) {
                items.push({ product: part.trim(), qty: '?' });
              }
            });
          }
          // Detect warehouse source from Notes column (col P, index 15)
          const notes = String(row[15] || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
          const isWarehouse = notes.includes('andre') || notes.includes('warehouse');
          pending.push({
            deliveryRef:  ref,
            dispatchDate: dispatchDate,
            from:         fromOfficer,
            items:        items,
            initiatedBy:  fromOfficer,
            source:       isWarehouse ? 'Andre & Ross Warehouse' : 'Supplier',
          });
        }
      });

      return jsonResp(pending);
    } catch (err) {
      return jsonResp({ status: 'error', message: err.message });
    }
  }

  // ── PRODUCT CATALOGUE from Inventory Management System ────────────
  // ?action=products&shop=kibebe-shop
  // Returns only products where that shop's Stock by Shop column > 0, with qty.
  // Each product: { name, price, category, stock }
  if (action === 'products') {
    try {
      // ── 1. Resolve shop column in Stock by Shop ───────────────────────
      // A=#, B=Product, C=Category, D=Buy, E=Sell, F=Margin, G=Reorder, H=Max,
      // I=ANDRE&ROSS(9), J=ENDASAKI(10), K=IKULIMAMBO(11), L=ISAGWA(12),
      // M=KIBEBE(13), N=LUGANGA(14), O=NG'ENZA(15), P=ILALA SIMBA(16),
      // Q=MIBIKIMITALI(17), R=KINYWANG'ANGA(18), S=HOLO(19)
      const SHOP_COL = {
        'endasaki-shop':      10,
        'ikulimambo-shop':    11,
        'isagwa-shop':        12,
        'kibebe-shop':        13,
        'luganga-shop':       14,
        'ngenza-shop':        15,
        'ilala-simba-shop':   16,
        'mibikimitali-shop':  17,
        'kinywanganga-shop':  18,
        'holo-shop':          19,
        // mikongwi-shop has no column yet — falls back to André & Ross
      };

      const shopParam = (params.shop || '').toLowerCase().trim()
                          .replace(/\s+/g, '-')
                          .replace(/[^a-z0-9-]/g, '');
      const shopCol = SHOP_COL[shopParam]; // 1-indexed col number, or undefined
      // André & Ross col I = 9; offset within read range (starting col B=2): col - 2
      const ANDRE_COL = 9;

      // ── 2. Read Stock by Shop ─────────────────────────────────────────
      const INVENTORY_ID = '1y3ZAm1JuKLxrs8Ck_ueB-hbmMQ17wcGgSdZUxEafvZs';
      const invSS = SpreadsheetApp.openById(INVENTORY_ID);
      const sheet = invSS.getSheetByName('Stock by Shop');
      if (!sheet) return jsonResp({ status: 'error', message: 'Stock by Shop sheet not found' });

      const lastRow = sheet.getLastRow();
      if (lastRow < 5) return jsonResp([]);

      // Read cols B–S (cols 2–19 = 18 cols) from data rows (row 5 onwards)
      // row[0]=Product(B), row[1]=Category(C), row[2]=Buy(D), row[3]=Sell(E),
      // row[4]=Margin, row[5]=Reorder, row[6]=Max,
      // row[7]=ANDRE(I), row[8]=ENDASAKI(J) … row[17]=HOLO(S)
      const rows = sheet.getRange(5, 2, lastRow - 4, 18).getValues();

      const categories = {};

      rows.forEach(function(row) {
        let name  = String(row[0] || '').trim();
        const cat = String(row[1] || '').trim();
        const sell = parseFloat(String(row[3] || '0').replace(/,/g, '')) || 0;
        if (!name || !cat) return;

        // Determine stock qty for this shop
        let qty = 0;
        if (shopCol) {
          // Use shop-specific column
          qty = parseFloat(String(row[shopCol - 2] || '0').replace(/,/g, '')) || 0;
        } else {
          // No shop column mapped — fall back to André & Ross warehouse stock
          qty = parseFloat(String(row[ANDRE_COL - 2] || '0').replace(/,/g, '')) || 0;
        }

        // Only show products with stock > 0 (unless all=1 param set, e.g. for Ombi dropdown)
        const showAll = (params.all === '1');
        if (!showAll && qty <= 0) return;

        // Strip legacy shop-suffixed names
        name = name.replace(/-\s*(ENDASAKI|KIBEBE|ISAGWA|LUGANGA|IDODI|MBUYUNI|IKULIMAMBO)\s*$/i, '').trim();

        // Deduplicate within category
        const nameUpper = name.toUpperCase();
        if (!categories[cat]) categories[cat] = {};
        if (categories[cat][nameUpper]) return;
        categories[cat][nameUpper] = { name: name, price: sell, category: cat, stock: qty };
      });

      // ── 3. Build sorted result ─────────────────────────────────────────
      const result = Object.keys(categories).sort().map(function(cat) {
        const products = Object.values(categories[cat])
                               .sort(function(a, b) { return a.name.localeCompare(b.name); });
        return { category: cat, products: products };
      });

      return jsonResp(result);
    } catch (err) {
      return jsonResp({ status: 'error', message: err.message });
    }
  }

  // ── STOCK REQUESTS for Field PWA (pending ombi from officer's shops) ─
  if (action === 'stock_requests') {
    const officer = (params.officer || '').trim().toLowerCase();
    if (!officer) return jsonResp({ status: 'error', message: 'Missing officer parameter' });

    // Map officer → their shops
    const OFFICER_SHOPS = {
      'zuwena': ['kibebe shop','luganga shop','isagwa shop',"ng'enza shop",'ilala simba shop'],
      'prosper': ['ikulimambo shop','mibikimitali shop',"kinywang'anga shop","mikong'wi shop",'holo shop']
    };
    const myShops = OFFICER_SHOPS[officer] || [];

    try {
      const ss    = SpreadsheetApp.openById(MIS_SHEET_ID);
      const sheet = ss.getSheetByName('Stock Requests');
      if (!sheet) return jsonResp([]);

      const lastRow = sheet.getLastRow();
      if (lastRow < 2) return jsonResp([]);

      // Columns: A=Timestamp, B=Date, C=Shop Name, D=Owner Name, E=Items Requested,
      //          F=Urgency, G=Notes, H=Submitted By, I=Status
      const data = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
      const requests = [];

      data.forEach((row, idx) => {
        const shopName    = String(row[2] || '').trim();
        const status      = String(row[8] || '').trim().toLowerCase();
        if (!shopName) return;
        if (status === 'fulfilled' || status === 'cancelled') return;
        if (!myShops.includes(shopName.toLowerCase())) return;

        requests.push({
          rowIndex:    idx + 2,  // 1-indexed sheet row
          timestamp:   String(row[0] || ''),
          date:        String(row[1] || ''),
          shopName:    shopName,
          ownerName:   String(row[3] || ''),
          items:       String(row[4] || ''),
          urgency:     String(row[5] || ''),
          notes:       String(row[6] || ''),
          submittedBy: String(row[7] || ''),
          status:      String(row[8] || '') || 'Pending',
        });
      });

      // Sort by urgency: Haraka first
      requests.sort((a, b) => {
        const urgOrder = { 'haraka (leo)': 0, 'wiki hii': 1, 'mwezi huu': 2 };
        return (urgOrder[a.urgency.toLowerCase()] ?? 9) - (urgOrder[b.urgency.toLowerCase()] ?? 9);
      });

      return jsonResp(requests);
    } catch (err) {
      return jsonResp({ status: 'error', message: err.message });
    }
  }

  // ── SALES SUMMARY from MIS (Sales & Revenue sheet) ───────────────
  if (action === 'sales_summary') {
    const officer = (params.officer || '').trim().toLowerCase();
    if (!officer) return jsonResp({ status: 'error', message: 'Missing officer parameter' });

    const OFFICER_SHOPS = {
      'zuwena': ['kibebe shop', 'luganga shop', 'isagwa shop', "ng'enza shop", 'ilala simba shop'],
      'prosper': ['ikulimambo shop', 'mibikimitali shop', "kinywang'anga shop", "mikong'wi shop", 'holo shop']
    };
    const myShops = OFFICER_SHOPS[officer] || [];

    try {
      const ss    = SpreadsheetApp.openById(MIS_SHEET_ID);
      const sheet = ss.getSheetByName('Sales & Revenue');
      if (!sheet) return jsonResp({ status: 'error', message: 'Sales & Revenue sheet not found' });

      const lastRow = sheet.getLastRow();
      if (lastRow < 5) return jsonResp({ shops: [], total: 0 });

      // Header is row 4; data starts row 5
      // Cols: A=Date, B=Shop, C=Category, D=Revenue, E=Transactions, F=AvgTxn, G=Target, H=vsTarget, I=vsTarget%, J=Month, K=Week
      const data = sheet.getRange(5, 1, lastRow - 4, 11).getValues();

      // Get current month label (e.g. "November 2026")
      const now = new Date();
      const curYear  = now.getFullYear();
      const curMonth = now.getMonth(); // 0-based
      const monthLabel = now.toLocaleString('en-US', { month: 'long', timeZone: 'Africa/Dar_es_Salaam' }) +
                         ' ' + curYear;

      // Helper: does a row belong to the current month?
      // Tries col J first, then falls back to parsing col A (Date)
      function isThisMonth(row) {
        const colJ = String(row[9] || '').trim();
        // Try exact match first
        if (colJ === monthLabel) return true;
        // Try parsing various formats: "Dec-26", "Dec 2026", "12/2026", "2026-12", etc.
        if (colJ) {
          const d = new Date(colJ);
          if (!isNaN(d) && d.getFullYear() === curYear && d.getMonth() === curMonth) return true;
          // "Dec-26" style
          const m = colJ.match(/^([A-Za-z]+)[- \/](\d{2,4})$/);
          if (m) {
            const yr = m[2].length === 2 ? 2000 + parseInt(m[2]) : parseInt(m[2]);
            const mo = new Date(m[1] + ' 1 2000').getMonth();
            if (yr === curYear && mo === curMonth) return true;
          }
        }
        // Fall back to col A date
        const colA = row[0];
        if (colA) {
          const d = colA instanceof Date ? colA : new Date(String(colA));
          if (!isNaN(d) && d.getFullYear() === curYear && d.getMonth() === curMonth) return true;
        }
        return false;
      }

      const shopMap = {}; // shopName → { revenue, transactions, target, entries[] }

      data.forEach(row => {
        const rawShop    = String(row[1] || '').trim();
        const category   = String(row[2] || '').trim();
        if (!rawShop || category !== 'All Categories') return;

        // Normalise shop name for matching (lowercase, ensure "shop" suffix)
        const shopNorm = rawShop.toLowerCase().replace(/\s+/g, ' ').trim();
        const shopKey  = shopNorm.endsWith('shop') ? shopNorm : shopNorm + ' shop';

        if (!myShops.includes(shopKey)) return;

        const revenue = parseFloat(String(row[3]).replace(/,/g, '')) || 0;
        const txns    = parseFloat(String(row[4]).replace(/,/g, '')) || 0;
        const target  = parseFloat(String(row[6]).replace(/,/g, '')) || 0;
        const date    = String(row[0] || '').trim();

        if (!shopMap[rawShop]) {
          shopMap[rawShop] = { shopName: rawShop, monthlyRevenue: 0, monthlyTransactions: 0, monthlyTarget: 0, allEntries: [], thisMonthEntries: [] };
        }
        shopMap[rawShop].allEntries.push({ date, revenue, transactions: txns, month: String(row[9] || '') });

        if (isThisMonth(row)) {
          shopMap[rawShop].monthlyRevenue       += revenue;
          shopMap[rawShop].monthlyTransactions  += txns;
          shopMap[rawShop].monthlyTarget         = target * (new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate()); // approx monthly target
          shopMap[rawShop].thisMonthEntries.push({ date, revenue, transactions: txns });
        }
      });

      const shops = Object.values(shopMap).map(s => ({
        shopName:             s.shopName,
        monthlyRevenue:       s.monthlyRevenue,
        monthlyTransactions:  s.monthlyTransactions,
        monthlyTarget:        s.monthlyTarget,
        vsTarget:             s.monthlyRevenue - s.monthlyTarget,
        vsTargetPct:          s.monthlyTarget > 0 ? Math.round((s.monthlyRevenue / s.monthlyTarget) * 100) : 0,
        recentEntries:        s.allEntries.slice(-10).reverse(), // last 10 entries, newest first
      }));

      const totalRevenue = shops.reduce((sum, s) => sum + s.monthlyRevenue, 0);
      const totalTarget  = shops.reduce((sum, s) => sum + s.monthlyTarget, 0);

      return jsonResp({
        month:   monthLabel,
        total:   totalRevenue,
        target:  totalTarget,
        shops:   shops,
      });
    } catch (err) {
      return jsonResp({ status: 'error', message: err.message });
    }
  }

  // ── STOCK HIGHLIGHTS from IMS (Stock by Shop) ─────────────────────
  if (action === 'stock_highlights') {
    const officer = (params.officer || '').trim().toLowerCase();
    if (!officer) return jsonResp({ status: 'error', message: 'Missing officer parameter' });

    // Map officer → their shop column indices in the IMS (0-indexed from col A)
    // IMS columns: A=#, B=Product, C=Category, D=BuyPrice, E=SellPrice, F=Margin, G=ReorderLevel, H=MaxLevel
    // then: col8=ANDRE&ROSS, col9=ENDASAKI, col10=IKULIMAMBO, col11=ISAGWA, col12=KIBEBE, col13=LUGANGA
    const SHOP_COLS = {
      'endasaki shop':     { col: 9,  label: 'ENDASAKI' },
      'ikulimambo shop':   { col: 10, label: 'IKULIMAMBO' },
      'isagwa shop':       { col: 11, label: 'ISAGWA' },
      'kibebe shop':       { col: 12, label: 'KIBEBE' },
      'luganga shop':      { col: 13, label: 'LUGANGA' },
      "ng'enza shop":      { col: 14, label: "NG'ENZA" },
      'ilala simba shop':  { col: 15, label: 'ILALA SIMBA' },
      'mibikimitali shop': { col: 16, label: 'MIBIKIMITALI' },
      "kinywang'anga shop":{ col: 17, label: "KINYWANG'ANGA" },
      'holo shop':         { col: 18, label: 'HOLO' },
    };

    const OFFICER_SHOPS = {
      'zuwena': ['kibebe shop', 'luganga shop', 'isagwa shop', "ng'enza shop", 'ilala simba shop'],
      'prosper': ['ikulimambo shop', "kinywang'anga shop", 'holo shop', "mikong'wi shop", 'mibikimitali shop']
    };
    const myShops = OFFICER_SHOPS[officer] || [];

    // Which IMS columns correspond to this officer's shops
    const relevantCols = myShops
      .filter(s => SHOP_COLS[s])
      .map(s => ({ shopName: s, ...SHOP_COLS[s] }));

    try {
      const INVENTORY_ID = '1y3ZAm1JuKLxrs8Ck_ueB-hbmMQ17wcGgSdZUxEafvZs';
      const ss    = SpreadsheetApp.openById(INVENTORY_ID);
      const sheet = ss.getSheetByName('Stock by Shop');
      if (!sheet) return jsonResp({ status: 'error', message: 'Stock by Shop sheet not found' });

      const lastRow = sheet.getLastRow();
      if (lastRow < 5) return jsonResp({ highlights: [], all: [] });

      // Read all 19 columns from row 5 onward (A–S: #, Product, Cat, Buy, Sell, Margin, Reorder, Max, 11 shop cols)
      const data = sheet.getRange(5, 1, lastRow - 4, 19).getValues();

      const syncCell = sheet.getRange(2, 2).getValue(); // "Last synced: ..."
      const lastSync = String(syncCell || '').replace('Last synced: ', '').trim();

      const highlights = []; // OUT OF STOCK or REORDER NOW items for this officer's shops
      const allItems   = []; // Full inventory for officer's shops

      data.forEach(row => {
        const product  = String(row[1] || '').trim();
        const category = String(row[2] || '').trim();
        const status   = String(row[16] || '').trim();
        if (!product || !category) return;

        // Clean product name (strip shop suffixes)
        const cleanName = product.replace(/-\s*(ENDASAKI|KIBEBE|ISAGWA|LUGANGA|IKULIMAMBO|MBUYUNI|IDODI)\s*$/i, '').trim();

        // For each of this officer's shops that exists in IMS
        relevantCols.forEach(({ shopName, col, label }) => {
          const qty = parseFloat(String(row[col] || '0').replace(/,/g, '')) || 0;
          if (qty === 0 && status !== 'OUT OF STOCK') return; // skip 0-qty non-OOS for all-items

          const item = {
            product:    cleanName,
            category:   category,
            shop:       label,
            qty:        qty,
            status:     status,
            reorder:    parseFloat(String(row[6] || '5').replace(/,/g, '')) || 5,
            sellPrice:  parseFloat(String(row[4] || '0').replace(/,/g, '')) || 0,
          };

          allItems.push(item);

          if (status === 'OUT OF STOCK' || status === 'REORDER NOW' || status === 'RUNNING LOW') {
            highlights.push(item);
          }
        });
      });

      // Sort highlights: OUT OF STOCK first, then REORDER NOW, then RUNNING LOW
      const statusOrder = { 'OUT OF STOCK': 0, 'REORDER NOW': 1, 'RUNNING LOW': 2 };
      highlights.sort((a, b) => (statusOrder[a.status] ?? 9) - (statusOrder[b.status] ?? 9));

      return jsonResp({
        lastSync:   lastSync,
        highlights: highlights,
        all:        allItems,
      });
    } catch (err) {
      return jsonResp({ status: 'error', message: err.message });
    }
  }

  // ── Default ──────────────────────────────────────────────────────
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', message: 'E-Mazao API running' }))
    .setMimeType(ContentService.MimeType.JSON);
}