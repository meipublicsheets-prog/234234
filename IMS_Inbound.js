// ============================================================================
// IMS_INBOUND.JS
// FULL VERSION - Reconciled for Row 3 Data Start
// Features:
// 1. Headers (Row 1), Spacer (Row 2), Data (Row 3+)
// 2. Label UI: Top-right = SKU (barcode + text), Bottom = Skid_ID (barcode + text)
// 3. Drive Folder Link: RAW URL in "Inbound_Files"
// 4. Robust Barcode Generation & Folder Fallback
// 5. Returns PDF Preview URL for opening/printing in new tab
//
// FIX (THIS UPDATE):
// - Reliable PDF creation & saving for labels:
//   Primary attempt: htmlBlob.getAs(PDF)
//   Fallback: Convert HTML -> Google Doc (Drive API convert), then export PDF (Drive v3 export)
//   Requires Advanced Drive Service enabled: Services -> Drive API -> ON
// ============================================================================

// ============================================================================
// HELPERS & LOOKUPS
// ============================================================================

function lookupProjectFromPO(customerPO) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetName = (typeof TABS !== 'undefined' && TABS.PO_MASTER) ? TABS.PO_MASTER : 'PO_Master';
    const poMasterSheet = ss.getSheetByName(sheetName);
    if (!poMasterSheet) return '';

    const data = poMasterSheet.getDataRange().getValues();
    for (let i = 2; i < data.length; i++) { // Row 3+
      if (data[i][0] && data[i][0].toString().trim() === String(customerPO || '').trim()) {
        return data[i][1] ? data[i][1].toString() : '';
      }
    }
    return '';
  } catch (error) {
    Logger.log('Error in lookupProjectFromPO: ' + error.toString());
    return '';
  }
}

function upsertCustomerPO(customerPO, project) {
  const po = (customerPO || '').toString().trim();
  const proj = (project || '').toString().trim();
  if (!po) throw new Error('Customer PO is required.');
  if (!proj) throw new Error('Project is required.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = (typeof TABS !== 'undefined' && TABS.PO_MASTER) ? TABS.PO_MASTER : 'PO_Master';
  let sh = ss.getSheetByName(sheetName);
  if (!sh) sh = ss.insertSheet(sheetName);

  const lastRow = sh.getLastRow();
  if (lastRow < 2) {
    sh.getRange(1, 1, 1, 2).setValues([['Customer_PO', 'Project']]);
    if (lastRow === 1) sh.insertRowAfter(1);
    else if (lastRow === 0) sh.insertRowsAfter(1, 1);
  }

  const data = sh.getDataRange().getValues();
  for (let i = 2; i < data.length; i++) { // Row 3+
    if (data[i][0] && data[i][0].toString().trim() === po) {
      sh.getRange(i + 1, 2).setValue(proj);
      return { ok: true, action: 'updated', row: i + 1 };
    }
  }

  sh.insertRowsAfter(2, 1);
  sh.getRange(3, 1, 1, 2).setValues([[po, proj]]);
  return { ok: true, action: 'inserted', row: 3 };
}

function generateRandomId(prefix, length) {
  const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789';
  let result = '';
  for (let i = 0; i < length; i++) result += chars.charAt(Math.floor(Math.random() * chars.length));
  return prefix + result;
}

function getManufacturers() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const out = new Set();

  function addFromSheet_(sheetName) {
    const sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 3) return;

    const data = sh.getDataRange().getValues();
    const headers = data[0].map(h => (h || '').toString().trim());
    const mCol = headers.indexOf('Manufacturer');
    if (mCol === -1) return;

    for (let i = 2; i < data.length; i++) {
      const v = (data[i][mCol] || '').toString().trim();
      if (v) out.add(v);
    }
  }

  addFromSheet_((typeof TABS !== 'undefined' && TABS.ITEM_MASTER) ? TABS.ITEM_MASTER : 'Item_Master');
  if (out.size === 0) addFromSheet_((typeof TABS !== 'undefined' && TABS.PROJECT_MASTER) ? TABS.PROJECT_MASTER : 'Project_Master');

  return Array.from(out).sort((a, b) => a.localeCompare(b));
}

function getFBPNList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const itemMasterSheet = ss.getSheetByName((typeof TABS !== 'undefined' && TABS.ITEM_MASTER) ? TABS.ITEM_MASTER : 'Item_Master');
  if (!itemMasterSheet) return [];
  const data = itemMasterSheet.getDataRange().getValues();
  const headers = data[0];
  const fbpnIdx = headers.indexOf('FBPN');
  if (fbpnIdx === -1) return [];
  const set = new Set();
  for (let i = 2; i < data.length; i++) {
    const v = data[i][fbpnIdx];
    if (v) set.add(v);
  }
  return Array.from(set).sort();
}

function getProjectMasterMap() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName((typeof TABS !== 'undefined' && TABS.PROJECT_MASTER) ? TABS.PROJECT_MASTER : 'Project_Master');
  const map = {};
  if (!sheet) return map;

  const data = sheet.getDataRange().getValues();
  if (data.length < 3) return map;

  const headers = data[0].map(h => String(h).trim());
  const fbpnIdx = headers.indexOf('FBPN');
  const mfpnIdx = headers.indexOf('MFPN');
  const descIdx = headers.indexOf('Description');
  if (fbpnIdx === -1) return map;

  for (let i = 2; i < data.length; i++) {
    const fbpn = String(data[i][fbpnIdx] || '').toUpperCase().trim();
    if (!fbpn) continue;
    map[fbpn] = {
      mfpn: mfpnIdx > -1 ? String(data[i][mfpnIdx] || '') : '',
      description: descIdx > -1 ? String(data[i][descIdx] || '') : ''
    };
  }
  return map;
}

function generateSKU(fbpn, manufacturer) {
  if (!fbpn || !manufacturer) return '';
  const cleanFBPN = String(fbpn).trim();
  const cleanMan = String(manufacturer).trim();
  if (!cleanFBPN || !cleanMan) return '';
  const manPrefix = cleanMan.substring(0, 3).toUpperCase();
  return `${cleanFBPN}-${manPrefix}`;
}

function buildStockSkuFromFBPNAndManufacturer(fbpn, manufacturer) {
  return generateSKU(fbpn, manufacturer);
}

function getItemMasterDetails(sku, fbpn) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName((typeof TABS !== 'undefined' && TABS.ITEM_MASTER) ? TABS.ITEM_MASTER : 'Item_Master');
    if (!sheet) return { uom: 'EA', assetType: '' };

    const data = sheet.getDataRange().getValues();
    if (data.length < 3) return { uom: 'EA', assetType: '' };

    const headers = data[0].map(h => String(h).trim());
    const skuIdx = headers.indexOf('SKU');
    const fbpnIdx = headers.indexOf('FBPN');
    const uomIdx = headers.indexOf('UOM');
    const assetTypeIdx = headers.indexOf('Asset_Type');

    const skuKey = sku ? String(sku).toUpperCase().trim() : '';
    const fbpnKey = fbpn ? String(fbpn).toUpperCase().trim() : '';

    for (let i = 2; i < data.length; i++) {
      const rowSku = skuIdx > -1 ? String(data[i][skuIdx] || '').toUpperCase().trim() : '';
      const rowFbpn = fbpnIdx > -1 ? String(data[i][fbpnIdx] || '').toUpperCase().trim() : '';

      if (skuKey && rowSku === skuKey) {
        return {
          uom: uomIdx > -1 ? String(data[i][uomIdx] || 'EA') : 'EA',
          assetType: assetTypeIdx > -1 ? String(data[i][assetTypeIdx] || '') : ''
        };
      }
      if (!skuKey && fbpnKey && rowFbpn === fbpnKey) {
        return {
          uom: uomIdx > -1 ? String(data[i][uomIdx] || 'EA') : 'EA',
          assetType: assetTypeIdx > -1 ? String(data[i][assetTypeIdx] || '') : ''
        };
      }
    }

    return { uom: 'EA', assetType: '' };
  } catch (error) {
    Logger.log('Error in getItemMasterDetails: ' + error.toString());
    return { uom: 'EA', assetType: '' };
  }
}

function getNextInboundBinIndex() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName((typeof TABS !== 'undefined' && TABS.INBOUND_STAGING) ? TABS.INBOUND_STAGING : 'Inbound_Staging');
  if (!sheet || sheet.getLastRow() <= 2) return 1;

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const binCol = headers.indexOf('Bin_Code');
  if (binCol === -1) return 1;

  let maxIndex = 0;
  for (let i = 2; i < data.length; i++) {
    const bin = String(data[i][binCol] || '');
    const match = bin.match(/^IS\.(\d+)$/i);
    if (match) {
      const num = parseInt(match[1], 10);
      if (!isNaN(num) && num > maxIndex) maxIndex = num;
    }
  }
  return maxIndex + 1;
}

function createInboundFolder_(dateObj, bolNumber) {
  const rootId = (typeof FOLDERS !== 'undefined' && FOLDERS.INBOUND_UPLOADS)
    ? FOLDERS.INBOUND_UPLOADS
    : ((typeof FOLDERS !== 'undefined' && FOLDERS.IMS_ROOT) ? FOLDERS.IMS_ROOT : '');

  if (!rootId) throw new Error('Inbound Uploads Folder ID not configured.');

  const rootFolder = DriveApp.getFolderById(rootId);
  const safeBol = String(bolNumber || 'NO_BOL').trim().replace(/[\/\\?%*:|"<>\.]/g, '_');

  try {
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const monthName = `${months[dateObj.getMonth()]} ${dateObj.getFullYear()}`;
    const monthFolder = getOrCreateSubfolder_(rootFolder, monthName);

    const dayName = String(dateObj.getDate()).padStart(2, '0');
    const dayFolder = getOrCreateSubfolder_(monthFolder, dayName);

    return getOrCreateSubfolder_(dayFolder, safeBol);
  } catch (e) {
    Logger.log('Deep folder creation failed, using root fallback: ' + e.toString());
    return getOrCreateSubfolder_(rootFolder, `${safeBol}_${new Date().getTime()}`);
  }
}

function parseInboundDate_(v, fallbackDate) {
  const fb = fallbackDate || new Date();
  if (!v) return fb;

  if (Object.prototype.toString.call(v) === '[object Date]') {
    const d = v;
    return isNaN(d.getTime()) ? fb : d;
  }

  const s = String(v).trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) {
    const y = parseInt(m[1], 10);
    const mo = parseInt(m[2], 10) - 1;
    const da = parseInt(m[3], 10);
    const d = new Date(y, mo, da);
    return isNaN(d.getTime()) ? fb : d;
  }

  const d2 = new Date(s);
  return isNaN(d2.getTime()) ? fb : d2;
}

// ============================================================================
// MAIN PROCESSING
// ============================================================================

function processInboundSubmission(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inboundSkidsSheet = ss.getSheetByName(TABS.INBOUND_SKIDS);
  const masterLogSheet = ss.getSheetByName(TABS.MASTER_LOG);
  const inboundStagingSheet = ss.getSheetByName(TABS.INBOUND_STAGING);

  if (!inboundSkidsSheet || !masterLogSheet || !inboundStagingSheet) {
    throw new Error('Required sheets (Inbound_Skids, Master_Log, or Inbound_Staging) not found.');
  }

  const userEmail = Session.getActiveUser().getEmail();
  const now = new Date();

  const basic = payload.tab1 || {};
  const skidsData = payload.skids || [];
  const options = payload.options || {};
  options.generateLabels = (options.generateLabels === false) ? false : true;

  if (!skidsData.length) throw new Error('No skids provided in inbound submission.');

  const timestamp = new Date();
  const dateReceivedRaw = basic.deliveryDate || basic.dateReceived || timestamp;
  const dateReceived = parseInboundDate_(dateReceivedRaw, timestamp);
  const txnId = generateRandomId('INB-', 8);

  // --- Folder & Files ---
  let orderFolder = null;
  try {
    orderFolder = createInboundFolder_(dateReceived, basic.bolNumber);
  } catch (e) {
    Logger.log('Could not create inbound folder: ' + e.toString());
  }

  if (orderFolder && payload.files) {
    try {
      if (payload.files.bol) {
        const f = payload.files.bol;
        const blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.mimeType, f.name);
        orderFolder.createFile(blob);
      }
      if (payload.files.packingList) {
        const f = payload.files.packingList;
        const blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.mimeType, f.name);
        orderFolder.createFile(blob);
      }
    } catch (e) {
      Logger.log('Error saving uploaded files: ' + e.toString());
    }
  }

  const masterHeaders = HEADERS.Master_Log || masterLogSheet.getDataRange().getValues()[0];
  const skidHeaders = HEADERS.Inbound_Skids || inboundSkidsSheet.getDataRange().getValues()[0];
  const stagingHeaders = HEADERS.Inbound_Staging || inboundStagingSheet.getDataRange().getValues()[0];

  const mIdx = (h) => masterHeaders.indexOf(h);
  const sIdx = (h) => skidHeaders.indexOf(h);
  const stIdx = (h) => stagingHeaders.indexOf(h);

  const projectMasterMap = getProjectMasterMap();

  let projectFromPO = '';
  if (basic.customerPO) projectFromPO = lookupProjectFromPO(basic.customerPO);
  const resolvedProject = projectFromPO || basic.project || '';

  const validProjects = getValidProjects_(inboundSkidsSheet, sIdx('Project') + 1);
  let binNumericBase = getNextInboundBinIndex();

  const masterLogRows = [];
  const inboundStagingRows = [];
  const inboundSkidsRows = [];
  const labelData = [];

  const totalSkidCount = skidsData.length;
  const masterAggregation = {};

  skidsData.forEach((skidEntry, index) => {
    const skidId = generateRandomId('SKD-', 8);
    const skidItems = skidEntry.items || [{ fbpn: skidEntry.fbpn, qty: skidEntry.qty }];

    const currentBinIndex = binNumericBase + index;
    const binCode = `IS.${currentBinIndex}`;
    const binName = `Inbound Staging - Skid ${currentBinIndex}`;
    const skidSequenceNum = index + 1;

    skidItems.forEach(item => {
      const fbpn = String(item.fbpn || '').toUpperCase().trim();
      const qty = parseFloat(item.qty) || 0;
      const manufacturer = basic.manufacturer || '';
      const sku = generateSKU(fbpn, manufacturer);

      const meta = projectMasterMap[fbpn] || { mfpn: '', description: '' };
      const mfpn = meta.mfpn;
      const description = meta.description;

      const itemDetails = getItemMasterDetails(sku, fbpn);
      const uom = itemDetails.uom || 'EA';
      const assetType = itemDetails.assetType || '';

      let project = resolvedProject;
      if (validProjects.length > 0 && !validProjects.includes(project)) {
        const match = validProjects.find(p => p.toUpperCase() === String(project).toUpperCase());
        if (match) project = match;
      }

      if (!masterAggregation[fbpn]) {
        masterAggregation[fbpn] = {
          fbpn, qty: 0, manufacturer, sku, mfpn, description, project, uom, assetType
        };
      }
      masterAggregation[fbpn].qty += qty;

      // Inbound_Skids row
      const sRow = new Array(skidHeaders.length).fill('');
      if (sIdx('Skid_ID') > -1) sRow[sIdx('Skid_ID')] = skidId;
      if (sIdx('TXN_ID') > -1) sRow[sIdx('TXN_ID')] = txnId;
      if (sIdx('Date') > -1) sRow[sIdx('Date')] = dateReceived;
      if (sIdx('Asset_Type') > -1) sRow[sIdx('Asset_Type')] = assetType;
      if (sIdx('FBPN') > -1) sRow[sIdx('FBPN')] = fbpn;
      if (sIdx('MFPN') > -1) sRow[sIdx('MFPN')] = mfpn;
      if (sIdx('Project') > -1) sRow[sIdx('Project')] = project;
      if (sIdx('Qty_on_Skid') > -1) sRow[sIdx('Qty_on_Skid')] = qty;
      if (sIdx('UOM') > -1) sRow[sIdx('UOM')] = uom;
      if (sIdx('Skid_Sequence') > -1) sRow[sIdx('Skid_Sequence')] = skidSequenceNum;
      if (sIdx('Is_Mixed') > -1) sRow[sIdx('Is_Mixed')] = skidItems.length > 1 ? 'TRUE' : 'FALSE';
      if (sIdx('Timestamp') > -1) sRow[sIdx('Timestamp')] = now;
      if (sIdx('SKU') > -1) sRow[sIdx('SKU')] = sku;
      inboundSkidsRows.push(sRow);

      // Inbound_Staging row
      const stRow = new Array(stagingHeaders.length).fill('');
      if (stIdx('Bin_Code') > -1) stRow[stIdx('Bin_Code')] = binCode;
      if (stIdx('Bin_Name') > -1) stRow[stIdx('Bin_Name')] = binName;
      if (stIdx('Push_Number') > -1) stRow[stIdx('Push_Number')] = basic.pushNumber;
      if (stIdx('Project') > -1) stRow[stIdx('Project')] = project;
      if (stIdx('Manufacturer') > -1) stRow[stIdx('Manufacturer')] = manufacturer;
      if (stIdx('FBPN') > -1) stRow[stIdx('FBPN')] = fbpn;
      if (stIdx('UOM') > -1) stRow[stIdx('UOM')] = uom;
      if (stIdx('Initial_Quantity') > -1) stRow[stIdx('Initial_Quantity')] = qty;
      if (stIdx('Current_Quantity') > -1) stRow[stIdx('Current_Quantity')] = qty;
      if (stIdx('Stock_Percentage') > -1) stRow[stIdx('Stock_Percentage')] = 1;
      if (stIdx('AUDIT NEEDED') > -1) stRow[stIdx('AUDIT NEEDED')] = 'FALSE';
      if (stIdx('Skid_ID') > -1) stRow[stIdx('Skid_ID')] = skidId;
      if (stIdx('SKU') > -1) stRow[stIdx('SKU')] = sku;
      if (stIdx('Last_Updated') > -1) stRow[stIdx('Last_Updated')] = now;
      inboundStagingRows.push(stRow);

      // Label payload (per skid)
      labelData.push({
        skidId,
        fbpn,
        quantity: skidItems.reduce((acc, i) => acc + (parseFloat(i.qty) || 0), 0),
        sku,
        manufacturer,
        project,
        pushNumber: basic.pushNumber,
        dateReceived: formatDate(dateReceived),
        skidNumber: skidSequenceNum,
        totalSkids: totalSkidCount
      });
    });
  });

  // Master_Log aggregated rows
  for (const fbpn in masterAggregation) {
    const item = masterAggregation[fbpn];
    const mRow = new Array(masterHeaders.length).fill('');
    if (mIdx('Txn_ID') > -1) mRow[mIdx('Txn_ID')] = txnId;
    if (mIdx('Date_Received') > -1) mRow[mIdx('Date_Received')] = dateReceived;
    if (mIdx('Inbound_Files') > -1) mRow[mIdx('Inbound_Files')] = ''; // set after insert
    if (mIdx('Transaction_Type') > -1) mRow[mIdx('Transaction_Type')] = 'Inbound';
    if (mIdx('Warehouse') > -1) mRow[mIdx('Warehouse')] = basic.warehouse;
    if (mIdx('Project') > -1) mRow[mIdx('Project')] = item.project;
    if (mIdx('Push #') > -1) mRow[mIdx('Push #')] = basic.pushNumber;
    if (mIdx('FBPN') > -1) mRow[mIdx('FBPN')] = item.fbpn;
    if (mIdx('Qty_Received') > -1) mRow[mIdx('Qty_Received')] = item.qty;
    if (mIdx('UOM') > -1) mRow[mIdx('UOM')] = item.uom || 'EA';
    if (mIdx('Total_Skid_Count') > -1) mRow[mIdx('Total_Skid_Count')] = totalSkidCount;
    if (mIdx('Carrier') > -1) mRow[mIdx('Carrier')] = basic.carrier;
    if (mIdx('BOL_Number') > -1) mRow[mIdx('BOL_Number')] = basic.bolNumber;
    if (mIdx('Customer_PO_Number') > -1) mRow[mIdx('Customer_PO_Number')] = basic.customerPO;
    if (mIdx('Manufacturer') > -1) mRow[mIdx('Manufacturer')] = item.manufacturer;
    if (mIdx('MFPN') > -1) mRow[mIdx('MFPN')] = item.mfpn;
    if (mIdx('Description') > -1) mRow[mIdx('Description')] = item.description;
    if (mIdx('Received_By') > -1) mRow[mIdx('Received_By')] = userEmail;
    if (mIdx('SKU') > -1) mRow[mIdx('SKU')] = item.sku;
    masterLogRows.push(mRow);
  }

  appendRowsSafe_(masterLogSheet, masterLogRows);
  appendRowsSafe_(inboundSkidsSheet, inboundSkidsRows);
  appendRowsSafe_(inboundStagingSheet, inboundStagingRows);

  // Link Folder: RAW URL -> Inbound_Files for the inserted master rows
  if (orderFolder && masterLogRows.length) {
    try {
      const fileColIdx = mIdx('Inbound_Files') + 1; // 1-based
      if (fileColIdx > 0) {
        const startRow = 3;
        const folderUrl = orderFolder.getUrl();
        const fileRange = masterLogSheet.getRange(startRow, fileColIdx, masterLogRows.length, 1);
        fileRange.setValues(masterLogRows.map(() => [folderUrl]));
      }
    } catch (e) {
      Logger.log('Error setting Inbound_Files URL: ' + e);
    }
  }

  // Backorder fulfillment pass (per skid row)
  inboundSkidsRows.forEach(row => {
    const fbpn = row[sIdx('FBPN')];
    const qty = row[sIdx('Qty_on_Skid')];
    if (fbpn && qty) fulfillBackorders(ss, fbpn, qty, txnId);
  });

  // Labels
  let labelResult = { labelsGenerated: false, labelFileUrl: '', labelHtmlUrl: '', labelPdfPreviewUrl: '' };
  if (options.generateLabels) {
    try {
      let targetFolder = orderFolder;

      if (!targetFolder) {
        try {
          const rootId = (typeof FOLDERS !== 'undefined' && FOLDERS.INBOUND_UPLOADS)
            ? FOLDERS.INBOUND_UPLOADS
            : ((typeof FOLDERS !== 'undefined' && FOLDERS.IMS_ROOT) ? FOLDERS.IMS_ROOT : '');
          if (rootId) targetFolder = DriveApp.getFolderById(rootId);
        } catch (e) {
          Logger.log('Fatal: Cannot access any folder for labels: ' + e);
        }
      }

      if (targetFolder) {
        const res = generateSkidLabels(labelData, { bolNumber: basic.bolNumber, targetFolder: targetFolder });
        if (res && res.success) {
          labelResult.labelsGenerated = true;
          labelResult.labelFileUrl = res.pdfUrl;
          labelResult.labelHtmlUrl = res.htmlUrl;
          labelResult.labelPdfPreviewUrl = res.pdfPreviewUrl || toDrivePreviewUrl_(res.pdfUrl);
        }
      }
    } catch (e) {
      Logger.log('Error generating labels: ' + e.toString());
    }
  }

  return {
    success: true,
    txnId: txnId,
    totalSkids: skidsData.length,
    labelResult: labelResult,
    labelPdfUrl: labelResult.labelFileUrl,
    labelPdfPreviewUrl: labelResult.labelPdfPreviewUrl,
    labelHtmlUrl: labelResult.labelHtmlUrl
  };
}

function appendRowsSafe_(sheet, rows) {
  if (!rows || rows.length === 0) return;
  if (sheet.getMaxRows() < 2) sheet.insertRowsAfter(sheet.getMaxRows(), 2 - sheet.getMaxRows());
  sheet.insertRowsAfter(2, rows.length);
  sheet.getRange(3, 1, rows.length, rows[0].length).setValues(rows);
}

function getValidProjects_(sheet, colIndex) {
  try {
    const range = sheet.getRange(2, colIndex);
    const rule = range.getDataValidation();
    if (rule && rule.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
      return rule.getCriteriaValues()[0];
    }
    return [];
  } catch (e) {
    return [];
  }
}

// ============================================================================
// BACKORDER LOGIC (Row 3 Data Start)
// ============================================================================

function fulfillBackorders(ss, fbpn, qtyReceived, txnId) {
  const backordersSheet = ss.getSheetByName(TABS.BACKORDERS);
  const fulfillmentLogSheet = ss.getSheetByName(TABS.BACKORDERFULFILLMENT_LOG);
  if (!backordersSheet || !fulfillmentLogSheet) return;

  let remainingQty = parseFloat(qtyReceived) || 0;
  if (remainingQty <= 0) return;

  const backData = backordersSheet.getDataRange().getValues();
  const headers = backData[0];
  const hIdx = (name) => headers.indexOf(name);

  const updatedBackorders = [];
  const logRows = [];
  const userEmail = Session.getActiveUser().getEmail();

  for (let i = 2; i < backData.length && remainingQty > 0; i++) {
    const row = backData[i];
    const boStatus = String(row[hIdx('Status')] || '').toUpperCase().trim();
    const boFBPN = String(row[hIdx('FBPN')] || '').toUpperCase().trim();
    if (boStatus === 'CLOSED' || boFBPN !== String(fbpn || '').toUpperCase().trim()) continue;

    const qtyNeeded = parseFloat(row[hIdx('Qty_Requested')]) || 0;
    const qtyFulfilledSoFar = parseFloat(row[hIdx('Qty_Fulfilled')]) || 0;
    const remainingNeed = qtyNeeded - qtyFulfilledSoFar;
    if (remainingNeed <= 0) continue;

    const fulfillQty = Math.min(remainingNeed, remainingQty);
    remainingQty -= fulfillQty;

    const newFulfilled = qtyFulfilledSoFar + fulfillQty;
    row[hIdx('Qty_Fulfilled')] = newFulfilled;
    row[hIdx('Status')] = newFulfilled >= qtyNeeded ? 'Closed' : 'Partial';

    updatedBackorders.push({ rowIndex: i + 1, rowValues: row });

    const logH = HEADERS.BackorderFulfillment_Log || fulfillmentLogSheet.getDataRange().getValues()[0];
    const logRow = new Array(logH.length).fill('');
    const lIdx = (n) => logH.indexOf(n);

    if (lIdx('Order_ID') > -1) logRow[lIdx('Order_ID')] = row[hIdx('Order_ID')];
    if (lIdx('Task_Number') > -1) logRow[lIdx('Task_Number')] = row[hIdx('Task_Number')];
    if (lIdx('FBPN') > -1) logRow[lIdx('FBPN')] = fbpn;
    if (lIdx('Qty_Fulfilled') > -1) logRow[lIdx('Qty_Fulfilled')] = fulfillQty;
    if (lIdx('Fulfillment_Date') > -1) logRow[lIdx('Fulfillment_Date')] = new Date();
    if (lIdx('Status_After') > -1) logRow[lIdx('Status_After')] = row[hIdx('Status')];
    if (lIdx('Fulfilled_By') > -1) logRow[lIdx('Fulfilled_By')] = userEmail;
    if (lIdx('Backorder_ID') > -1) logRow[lIdx('Backorder_ID')] = row[hIdx('Backorder_ID')];
    if (lIdx('Txn_ID') > -1) logRow[lIdx('Txn_ID')] = txnId;
    logRows.push(logRow);
  }

  updatedBackorders.forEach(u => {
    backordersSheet.getRange(u.rowIndex, 1, 1, headers.length).setValues([u.rowValues]);
  });
  appendRowsSafe_(fulfillmentLogSheet, logRows);
}

// ============================================================================
// LABELS (Top-right SKU, Bottom Skid_ID) + PDF Preview URL
// ============================================================================

function generateSkidLabels(labelData, meta) {
  try {
    const html = generateSkidLabelsHtml_(labelData || []);
    let folder = meta && meta.targetFolder;

    if (!folder) {
      const parentId = (typeof FOLDERS !== 'undefined' && FOLDERS.INBOUND_UPLOADS) ? FOLDERS.INBOUND_UPLOADS : FOLDERS.IMS_ROOT;
      let rootFolder;
      try {
        rootFolder = DriveApp.getFolderById(parentId);
      } catch (e) {
        throw new Error('Cannot access root folder: ' + parentId);
      }
      folder = getOrCreateSubfolder_(rootFolder, 'Labels');
    }

    const bol = (meta && meta.bolNumber) ? meta.bolNumber : 'NO_BOL';
    const res = saveLabelsToDrive(html, folder, bol);

    const pdfUrl = res.pdfFile.getUrl();
    return {
      success: true,
      htmlUrl: res.htmlFile.getUrl(),
      pdfUrl: pdfUrl,
      pdfPreviewUrl: toDrivePreviewUrl_(pdfUrl)
    };
  } catch (err) {
    return { success: false, message: String(err) };
  }
}

function generateSkidLabelsHtml_(labelData) {
  const base = getSkidLookupBaseUrl_();
  let html = `<!DOCTYPE html><html><head><meta charset="utf-8"><style>
    @page { size: 6in 4in; margin: 0; }
    * { box-sizing: border-box; }
    body { margin: 0; padding: 0; font-family: Arial, sans-serif; font-weight: bold; }
    .label { width: 6in; height: 4in; padding: 0.18in 0.25in 0.12in 0.25in; page-break-after: always; border: 2px solid #000; display: flex; flex-direction: column; }
    .label:last-child { page-break-after: auto; }
    .top-row { display: flex; justify-content: space-between; align-items: flex-start; }
    .top-left { flex: 1.4; }
    .manufacturer { font-size: 26pt; line-height: 1.05; text-transform: uppercase; }
    .push-line { margin-top: 0.03in; font-size: 20pt; }
    .totalSkids-line { margin-top: 0.03in; font-size: 16pt; }
    .top-right { flex: 1; text-align: center; }
    .top-barcode { width: 100%; height: 0.8in; margin-bottom: 0.02in; }
    .top-right-text { font-size: 16pt; text-align: center; margin-top: 0.02in; }
    .top-barcode-img { width: 100%; height: 100%; object-fit: contain; display: block; }
    .bottom-barcode-img { width: 100%; height: 100%; object-fit: cover; display: block; }
    .middle-block { margin-top: 0.06in; }
    .line-fbpn { font-size: 40pt; line-height: 1.0; }
    .line-qty { font-size: 34pt; line-height: 1.0; margin-top: 0.03in; }
    .line-project { font-size: 24pt; line-height: 1.0; margin-top: 0.03in; }
    .bottom-block { margin-top: auto; text-align: center; padding-top: 0.02in; width: 100%; }
    .scan-to-pick-text { font-size: 12pt; margin-bottom: 0.05in; }
    .bottom-barcode { width: 100%; height: 0.7in; padding: 2px 25px; box-sizing: border-box; overflow: hidden; display: flex; justify-content: center; }
  </style></head><body>`;

  labelData.forEach(d => {
    // REQUIRED:
    // - Top-right barcode/text = SKU
    // - Bottom barcode/text = Skid_ID (QR deep link if base set, else Code128 skid id)
    const skuBarcodeUri = bwipPngDataUri_('code128', d.sku, { scale: 4, height: 14 });

    const deepLink = base ? `${base}?skid=${encodeURIComponent(d.skidId)}` : String(d.skidId || '');
    const skidCodeType = base ? 'qrcode' : 'code128';
    const skidBarcodeUri = bwipPngDataUri_(skidCodeType, deepLink, { scale: 3, height: 15 });

    html += `
    <div class="label">
      <div class="top-row">
        <div class="top-left">
          <div class="manufacturer">${escapeHtml_(d.manufacturer)}</div>
          <div class="push-line">PUSH #: ${escapeHtml_(d.pushNumber)}</div>
          <div class="totalSkids-line">TOTAL SKIDS: ${escapeHtml_(d.totalSkids)}</div>
        </div>
        <div class="top-right">
          <div class="top-barcode"><img src="${skuBarcodeUri}" class="top-barcode-img"></div>
          <div class="top-right-text">${escapeHtml_(d.sku)}</div>
        </div>
      </div>
      <div class="middle-block">
        <div class="line-fbpn">FBPN: ${escapeHtml_(d.fbpn)}</div>
        <div class="line-qty">Quantity: ${escapeHtml_(String(d.quantity))}</div>
        <div class="line-project">PROJECT: ${escapeHtml_(d.project)}</div>
      </div>
      <div class="bottom-block">
        <div class="scan-to-pick-text">Scan Skid ID</div>
        <div class="bottom-barcode"><img src="${skidBarcodeUri}" class="bottom-barcode-img" style="width:100%; height:100%;"></div>
        <div style="font-size: 10pt; margin-top: 2px;">${escapeHtml_(d.skidId)}</div>
      </div>
    </div>`;
  });

  return html + `</body></html>`;
}

// ============================================================================
// PDF SAVE (RELIABLE) - UPDATED
// NOTE: Requires Advanced Drive Service enabled (Drive API)
// ============================================================================

function saveLabelsToDrive(htmlContent, folder, bolNumber) {
  const safeBol = String(bolNumber || 'NO_BOL').trim().replace(/[\/\\?%*:|"<>\.]/g, '_');

  const iter = folder.getFilesByName(`Labels_${safeBol}.html`);
  let baseName = `Labels_${safeBol}`;
  if (iter.hasNext()) {
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
    baseName = `Labels_${safeBol}_${timestamp}`;
  }

  // 1) Always save HTML
  const htmlBlob = Utilities.newBlob(htmlContent, MimeType.HTML, `${baseName}.html`);
  const htmlFile = folder.createFile(htmlBlob);

  // 2) Fast path: try direct HTML->PDF (sometimes fails; validate size)
  let pdfFile = null;
  try {
    const pdfBlob = htmlBlob.getAs(MimeType.PDF).setName(`${baseName}.pdf`);
    if (pdfBlob && pdfBlob.getBytes && pdfBlob.getBytes().length > 2000) {
      pdfFile = folder.createFile(pdfBlob);
    }
  } catch (e) {
    Logger.log('Direct HTML->PDF failed: ' + e);
  }

  // 3) Fallback: Convert HTML to Google Doc (Drive API convert), then export PDF (Drive v3 export)
  if (!pdfFile) {
    if (typeof Drive === 'undefined' || !Drive.Files) {
      throw new Error('PDF fallback requires Advanced Drive Service enabled: Services -> Drive API -> ON');
    }

    // Convert the HTML file into a Google Doc
    let converted = null;
    try {
      converted = Drive.Files.copy(
        { title: `${baseName}_TMP`, mimeType: MimeType.GOOGLE_DOCS },
        htmlFile.getId(),
        { convert: true }
      );
    } catch (e) {
      throw new Error('Drive convert (HTML->Doc) failed. Enable Drive API service. Details: ' + e);
    }

    // Export the Google Doc as PDF via Drive v3 export endpoint
    const token = ScriptApp.getOAuthToken();
    const exportUrl = `https://www.googleapis.com/drive/v3/files/${converted.id}/export?mimeType=application/pdf`;
    const resp = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: `Bearer ${token}` },
      muteHttpExceptions: true
    });

    if (resp.getResponseCode() !== 200) {
      const body = resp.getContentText();
      try { Drive.Files.remove(converted.id); } catch (e) {}
      throw new Error(`Drive export (Doc->PDF) failed (${resp.getResponseCode()}): ${body}`);
    }

    const pdfBlob2 = resp.getBlob().setName(`${baseName}.pdf`);
    pdfFile = folder.createFile(pdfBlob2);

    // Cleanup temp doc
    try { Drive.Files.remove(converted.id); } catch (e) {}
  }

  return { htmlFile, pdfFile };
}

function saveLabelsToDrive_(html, folder, bolNumber) {
  return saveLabelsToDrive(html, folder, bolNumber);
}

// Robust Barcode: prevents blank tabs / broken image if bwipjs fails
function bwipPngDataUri_(bcid, text, opts) {
  try {
    const o = opts || {};
    const params = [
      `bcid=${encodeURIComponent(bcid)}`,
      `text=${encodeURIComponent(String(text || ''))}`,
      `scale=${o.scale || 3}`
    ];
    if (o.height) params.push(`height=${o.height}`);
    const url = 'https://bwipjs-api.metafloor.com/?' + params.join('&');

    const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) throw new Error('bwipjs HTTP ' + resp.getResponseCode());

    return 'data:image/png;base64,' + Utilities.base64Encode(resp.getContent());
  } catch (e) {
    Logger.log('Barcode fail: ' + e);
    // 1x1 transparent png
    return 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';
  }
}

function escapeHtml_(s) {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getSkidLookupBaseUrl_() {
  return PropertiesService.getScriptProperties().getProperty('SKID_LOOKUP_BASE_URL') || '';
}

function toDrivePreviewUrl_(fileUrl) {
  const m = String(fileUrl || '').match(/[-\w]{25,}/);
  if (!m) return fileUrl;
  return `https://drive.google.com/file/d/${m[0]}/preview`;
}

function formatDate(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'MM/dd/yyyy');
}

function getOrCreateSubfolder_(parentFolder, name) {
  const it = parentFolder.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parentFolder.createFolder(name);
}

// ============================================================================
// ONE-TIME FUNCTION: Generate labels for ALL past inbounds (Row 3 data start)
// ============================================================================

function generateLabelsForAllPastInbounds(startDate, endDate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = ss.getSheetByName(TABS.MASTER_LOG);
  const skidsSheet = ss.getSheetByName(TABS.INBOUND_SKIDS);

  if (!masterSheet || !skidsSheet) throw new Error('Missing sheets.');

  const mData = masterSheet.getDataRange().getValues();
  const sData = skidsSheet.getDataRange().getValues();

  const mHead = mData[0];
  const sHead = sData[0];
  const mCol = (n) => mHead.indexOf(n);
  const sCol = (n) => sHead.indexOf(n);

  const mTxn = mCol('Txn_ID');
  const mDate = mCol('Date_Received');
  const mBol = mCol('BOL_Number');
  const mPush = mCol('Push #');
  const mMan = mCol('Manufacturer');

  const sTxn = sCol('TXN_ID');
  const sSkid = sCol('Skid_ID');
  const sFbpn = sCol('FBPN');
  const sQty = sCol('Qty_on_Skid');
  const sSku = sCol('SKU');
  const sProj = sCol('Project');
  const sSeq = sCol('Skid_Sequence');

  if (mTxn < 0 || mDate < 0) throw new Error('Master_Log missing Txn_ID or Date_Received');
  if (sTxn < 0) throw new Error('Inbound_Skids missing TXN_ID');

  let start = null, end = null;
  if (startDate) start = normalizeDateOnly_(startDate);
  if (endDate) end = normalizeDateOnly_(endDate);

  const txns = {};
  for (let i = 2; i < mData.length; i++) { // Row 3+
    const txnId = (mData[i][mTxn] || '').toString().trim();
    if (!txnId) continue;

    if (start || end) {
      const d = normalizeDateOnly_(mData[i][mDate]);
      if (!d) continue;
      if (start && d < start) continue;
      if (end && d > end) continue;
    }

    if (!txns[txnId]) {
      txns[txnId] = {
        txnId,
        date: mData[i][mDate],
        bol: mBol >= 0 ? mData[i][mBol] : '',
        push: mPush >= 0 ? mData[i][mPush] : '',
        manufacturer: mMan >= 0 ? mData[i][mMan] : '',
        items: []
      };
    }
  }

  const txnIdsSet = Object.keys(txns);
  if (txnIdsSet.length === 0) return 'No transactions found to generate.';

  for (let i = 2; i < sData.length; i++) { // Row 3+
    const txnId = (sData[i][sTxn] || '').toString().trim();
    if (!txnId || !txns[txnId]) continue;

    txns[txnId].items.push({
      skidId: sSkid >= 0 ? sData[i][sSkid] : '',
      fbpn: sFbpn >= 0 ? sData[i][sFbpn] : '',
      qty: sQty >= 0 ? sData[i][sQty] : '',
      sku: sSku >= 0 ? sData[i][sSku] : '',
      project: sProj >= 0 ? sData[i][sProj] : '',
      skidSeq: sSeq >= 0 ? (sData[i][sSeq] || 1) : 1
    });
  }

  let count = 0;
  for (const txnId in txns) {
    const txn = txns[txnId];
    if (!txn.items.length) continue;

    const totalSkids = txn.items.length;
    const labelData = txn.items.map(item => ({
      skidId: item.skidId,
      fbpn: item.fbpn,
      quantity: item.qty,
      sku: item.sku,
      manufacturer: txn.manufacturer,
      project: item.project,
      pushNumber: txn.push,
      dateReceived: formatDate(parseInboundDate_(txn.date, new Date(txn.date))),
      skidNumber: item.skidSeq,
      totalSkids: totalSkids
    }));

    let targetFolder = null;
    try {
      const d = parseInboundDate_(txn.date, new Date());
      if (!isNaN(d.getTime())) targetFolder = createInboundFolder_(d, txn.bol);
    } catch (e) {
      Logger.log('Folder creation failed for ' + txnId + ': ' + e);
    }

    try {
      generateSkidLabels(labelData, { bolNumber: txn.bol, targetFolder: targetFolder });
      count++;
    } catch (e) {
      Logger.log('Failed to generate labels for ' + txnId + ': ' + e);
    }
  }

  return `Generated labels for ${count} transactions.`;
}

function normalizeDateOnly_(v) {
  if (!v) return null;
  const d = (Object.prototype.toString.call(v) === '[object Date]') ? v : new Date(v);
  if (isNaN(d.getTime())) return null;
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}
