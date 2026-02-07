/**
 * Enterprise Sheet Formatter - Premium Edition
 * Modern, sleek formatting with advanced conditional formatting
 * Headers: Row 1, Data: Row 3+
 */

// ============================================
// CONFIGURATION
// ============================================
const CONFIG = {
  HEADER_ROW: 1,
  DATA_START_ROW: 3,
  
  // Modern Enterprise Color Palette (Dark Mode Inspired)
  COLORS: {
    // Header gradient effect
    HEADER_BG: '#0f172a',           // Slate 900 - Deep dark
    HEADER_TEXT: '#f8fafc',          // Slate 50 - Crisp white
    HEADER_ACCENT: '#6366f1',        // Indigo 500
    
    // Subheader
    SUBHEADER_BG: '#1e293b',         // Slate 800
    SUBHEADER_TEXT: '#94a3b8',       // Slate 400
    
    // Row colors - subtle alternating
    ROW_EVEN: '#f8fafc',             // Slate 50
    ROW_ODD: '#ffffff',              // White
    ROW_HOVER: '#e0f2fe',            // Sky 100
    
    // Borders
    BORDER: '#e2e8f0',               // Slate 200
    BORDER_DARK: '#cbd5e1',          // Slate 300
    
    // Status Colors - Vibrant & Modern
    SUCCESS: '#10b981',              // Emerald 500
    SUCCESS_BG: '#d1fae5',           // Emerald 100
    SUCCESS_DARK: '#065f46',         // Emerald 800
    
    WARNING: '#f59e0b',              // Amber 500
    WARNING_BG: '#fef3c7',           // Amber 100
    WARNING_DARK: '#92400e',         // Amber 800
    
    DANGER: '#ef4444',               // Red 500
    DANGER_BG: '#fee2e2',            // Red 100
    DANGER_DARK: '#991b1b',          // Red 800
    
    INFO: '#3b82f6',                 // Blue 500
    INFO_BG: '#dbeafe',              // Blue 100
    INFO_DARK: '#1e40af',            // Blue 800
    
    PURPLE: '#8b5cf6',               // Violet 500
    PURPLE_BG: '#ede9fe',            // Violet 100
    PURPLE_DARK: '#5b21b6',          // Violet 800
    
    NEUTRAL: '#64748b',              // Slate 500
    NEUTRAL_BG: '#f1f5f9',           // Slate 100
    
    // Accent colors for dashboard
    ACCENT_1: '#6366f1',             // Indigo
    ACCENT_2: '#8b5cf6',             // Violet
    ACCENT_3: '#ec4899',             // Pink
    ACCENT_4: '#14b8a6',             // Teal
  },
  
  // Expected Headers from CSV
  CUSTOMER_ORDER_HEADERS: [
    'Order_ID', 'Task_Number', 'Project', 'NBD', 'Request_Status', 
    'Stock_Status', 'Company', 'Order_Title', 'Deliver_To', 'Name', 
    'Phone_Number', 'Original_Order', 'Order_Folder', 'Pick_Ticket_PDF', 
    'TOC_PDF', 'Packing_Lists', 'Created_TS', 'Created_By'
  ],
  
  // Column widths for Customer Orders
  COLUMN_WIDTHS: {
    'Order_ID': 100,
    'Task_Number': 140,
    'Project': 110,
    'NBD': 110,
    'Request_Status': 130,
    'Stock_Status': 160,
    'Company': 130,
    'Order_Title': 300,
    'Deliver_To': 130,
    'Name': 160,
    'Phone_Number': 140,
    'Original_Order': 120,
    'Order_Folder': 110,
    'Pick_Ticket_PDF': 120,
    'TOC_PDF': 90,
    'Packing_Lists': 110,
    'Created_TS': 160,
    'Created_By': 220
  }
};

// ============================================
// MAIN ENTRY POINTS
// ============================================

/**
 * Main function to format all sheets in the spreadsheet
 */
function formatAllSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  
  // Format each existing sheet
  sheets.forEach(sheet => {
    const sheetName = sheet.getName();
    if (sheetName !== 'Stock_Totals') {
      formatSheet(sheet);
    }
  });
  
  // Create or update Stock Totals sheet
  createStockTotalsSheet(ss);
  
  SpreadsheetApp.getUi().alert('✅ All sheets formatted successfully!');
}

/**
 * Format only the active sheet
 */
function formatActiveSheet() {
  const sheet = SpreadsheetApp.getActiveSheet();
  formatSheet(sheet);
  SpreadsheetApp.getUi().alert('✅ Active sheet formatted successfully!');
}

/**
 * Create custom menu on spreadsheet open
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('📊 Enterprise Formatter')
    .addItem('🎨 Format All Sheets', 'formatAllSheets')
    .addItem('🎨 Format Active Sheet', 'formatActiveSheet')
    .addSeparator()
    .addItem('📈 Create/Update Dashboard', 'createStockTotalsFromMenu')
    .addItem('📦 Create/Update Inventory Totals', 'createInventoryTotalsFromMenu')
    .addItem('🎯 Apply Conditional Formatting', 'applyConditionalFormattingToActive')
    .addItem('📋 Add Status Dropdowns', 'applyStatusValidationToActive')
    .addSeparator()
    .addItem('🔄 Reset Sheet Formatting', 'resetActiveSheetFormatting')
    .addToUi();
}

// ============================================
// CORE FORMATTING FUNCTIONS
// ============================================

/**
 * Format a single sheet with enterprise styling
 * @param {Sheet} sheet - The sheet to format
 */
function formatSheet(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  
  if (lastRow < 1 || lastCol < 1) return;
  
  // Clear existing formatting but preserve data
  clearFormattingOnly(sheet);
  
  // Format header row (Row 1)
  formatHeaderRow(sheet, lastCol);
  
  // Format Row 2 as spacer/subheader
  formatSpacerRow(sheet, lastCol);
  
  // Format data rows (Row 3+)
  if (lastRow >= CONFIG.DATA_START_ROW) {
    formatDataRows(sheet, lastCol, lastRow);
  }
  
  // Apply column widths
  applyColumnWidths(sheet);
  
  // Apply conditional formatting
  applyConditionalFormatting(sheet, lastCol, lastRow);
  
  // Apply borders
  applyBorders(sheet, lastCol, lastRow);
  
  // Freeze header row
  sheet.setFrozenRows(1);
}

/**
 * Clear formatting without touching data
 * @param {Sheet} sheet
 */
function clearFormattingOnly(sheet) {
  const lastRow = Math.max(sheet.getLastRow(), 1);
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  
  if (lastRow > 0 && lastCol > 0) {
    const range = sheet.getRange(1, 1, lastRow, lastCol);
    range.clearFormat();
    
    // Clear existing conditional formatting rules
    sheet.clearConditionalFormatRules();
  }
}

/**
 * Format the header row with modern enterprise styling
 * @param {Sheet} sheet
 * @param {number} lastCol
 */
function formatHeaderRow(sheet, lastCol) {
  const headerRange = sheet.getRange(CONFIG.HEADER_ROW, 1, 1, lastCol);
  
  headerRange
    .setBackground(CONFIG.COLORS.HEADER_BG)
    .setFontColor(CONFIG.COLORS.HEADER_TEXT)
    .setFontWeight('bold')
    .setFontSize(11)
    .setFontFamily('Google Sans, Roboto, Arial')
    .setVerticalAlignment('middle')
    .setHorizontalAlignment('center')
    .setWrap(true);
  
  // Set header row height for better presence
  sheet.setRowHeight(CONFIG.HEADER_ROW, 48);
  
  // Add bottom accent border
  headerRange.setBorder(
    null, null, true, null, null, null,
    CONFIG.COLORS.HEADER_ACCENT,
    SpreadsheetApp.BorderStyle.SOLID_THICK
  );
}

/**
 * Format Row 2 as a sleek spacer/accent row
 * @param {Sheet} sheet
 * @param {number} lastCol
 */
function formatSpacerRow(sheet, lastCol) {
  const spacerRange = sheet.getRange(2, 1, 1, lastCol);
  
  // Gradient-like accent bar
  spacerRange
    .setBackground(CONFIG.COLORS.HEADER_ACCENT)
    .setFontSize(1);
  
  sheet.setRowHeight(2, 4);
}

/**
 * Format data rows with modern alternating colors and styling
 * @param {Sheet} sheet
 * @param {number} lastCol
 * @param {number} lastRow
 */
function formatDataRows(sheet, lastCol, lastRow) {
  if (lastRow < CONFIG.DATA_START_ROW) return;
  
  const dataRange = sheet.getRange(CONFIG.DATA_START_ROW, 1, lastRow - CONFIG.DATA_START_ROW + 1, lastCol);
  
  // Base formatting for all data - modern font stack
  dataRange
    .setFontSize(10)
    .setFontFamily('Google Sans, Roboto, Arial')
    .setVerticalAlignment('middle')
    .setWrap(false)
    .setFontColor('#334155'); // Slate 700 - better readability
  
  // Apply alternating row colors with subtle distinction
  for (let row = CONFIG.DATA_START_ROW; row <= lastRow; row++) {
    const rowRange = sheet.getRange(row, 1, 1, lastCol);
    const isEven = (row - CONFIG.DATA_START_ROW) % 2 === 0;
    rowRange.setBackground(isEven ? CONFIG.COLORS.ROW_EVEN : CONFIG.COLORS.ROW_ODD);
    sheet.setRowHeight(row, 32);
  }
  
  // Format specific columns
  formatSpecificColumns(sheet, lastCol, lastRow);
}

/**
 * Apply special formatting to specific column types
 * @param {Sheet} sheet
 * @param {number} lastCol
 * @param {number} lastRow
 */
function formatSpecificColumns(sheet, lastCol, lastRow) {
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  
  // Order ID column - make it stand out
  const orderIdCol = headers.indexOf('Order_ID') + 1;
  if (orderIdCol > 0) {
    const orderRange = sheet.getRange(CONFIG.DATA_START_ROW, orderIdCol, lastRow - CONFIG.DATA_START_ROW + 1, 1);
    orderRange
      .setFontWeight('bold')
      .setFontColor(CONFIG.COLORS.ACCENT_1);
  }
  
  // Phone number formatting
  const phoneCol = headers.indexOf('Phone_Number') + 1;
  if (phoneCol > 0) {
    const phoneRange = sheet.getRange(CONFIG.DATA_START_ROW, phoneCol, lastRow - CONFIG.DATA_START_ROW + 1, 1);
    phoneRange.setFontFamily('Roboto Mono, monospace');
  }
  
  // Created timestamp formatting
  const createdCol = headers.indexOf('Created_TS') + 1;
  if (createdCol > 0) {
    const createdRange = sheet.getRange(CONFIG.DATA_START_ROW, createdCol, lastRow - CONFIG.DATA_START_ROW + 1, 1);
    createdRange
      .setFontColor(CONFIG.COLORS.NEUTRAL)
      .setFontSize(9);
  }
  
  // Order Title - slightly larger, truncate with ellipsis handled by column width
  const titleCol = headers.indexOf('Order_Title') + 1;
  if (titleCol > 0) {
    const titleRange = sheet.getRange(CONFIG.DATA_START_ROW, titleCol, lastRow - CONFIG.DATA_START_ROW + 1, 1);
    titleRange.setHorizontalAlignment('left');
  }
}

/**
 * Apply column widths based on header names
 * @param {Sheet} sheet
 */
function applyColumnWidths(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  headers.forEach((header, index) => {
    const width = CONFIG.COLUMN_WIDTHS[header] || 120;
    sheet.setColumnWidth(index + 1, width);
  });
}

/**
 * Apply modern borders with subtle styling
 * @param {Sheet} sheet
 * @param {number} lastCol
 * @param {number} lastRow
 */
function applyBorders(sheet, lastCol, lastRow) {
  if (lastRow < 1 || lastCol < 1) return;
  
  // Subtle internal borders for data area
  if (lastRow >= CONFIG.DATA_START_ROW) {
    const dataRange = sheet.getRange(CONFIG.DATA_START_ROW, 1, lastRow - CONFIG.DATA_START_ROW + 1, lastCol);
    dataRange.setBorder(
      true, true, true, true, true, true,
      CONFIG.COLORS.BORDER,
      SpreadsheetApp.BorderStyle.SOLID
    );
  }
  
  // Bold outer border for entire table
  const fullRange = sheet.getRange(1, 1, lastRow, lastCol);
  fullRange.setBorder(
    true, true, true, true, null, null,
    CONFIG.COLORS.BORDER_DARK,
    SpreadsheetApp.BorderStyle.SOLID_MEDIUM
  );
}

// ============================================
// ADVANCED CONDITIONAL FORMATTING
// ============================================

/**
 * Apply modern conditional formatting with pill-style status badges
 * @param {Sheet} sheet
 * @param {number} lastCol
 * @param {number} lastRow
 */
function applyConditionalFormatting(sheet, lastCol, lastRow) {
  if (lastRow < CONFIG.DATA_START_ROW) return;
  
  const rules = [];
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  
  // Find column indices
  const requestStatusCol = headers.indexOf('Request_Status') + 1;
  const stockStatusCol = headers.indexOf('Stock_Status') + 1;
  const nbdCol = headers.indexOf('NBD') + 1;
  const projectCol = headers.indexOf('Project') + 1;
  
  // ========== REQUEST STATUS - Modern Badge Style ==========
  if (requestStatusCol > 0) {
    const statusRange = sheet.getRange(CONFIG.DATA_START_ROW, requestStatusCol, lastRow - CONFIG.DATA_START_ROW + 1, 1);
    
    // Delivered - Emerald success
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Delivered')
      .setBackground(CONFIG.COLORS.SUCCESS_BG)
      .setFontColor(CONFIG.COLORS.SUCCESS_DARK)
      .setBold(true)
      .setRanges([statusRange])
      .build());
    
    // Accepted - Blue info
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Accepted')
      .setBackground(CONFIG.COLORS.INFO_BG)
      .setFontColor(CONFIG.COLORS.INFO_DARK)
      .setBold(true)
      .setRanges([statusRange])
      .build());
    
    // Cancelled - Red danger with strikethrough effect via color
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Cancelled')
      .setBackground(CONFIG.COLORS.DANGER_BG)
      .setFontColor(CONFIG.COLORS.DANGER_DARK)
      .setBold(true)
      .setItalic(true)
      .setRanges([statusRange])
      .build());
    
    // Pending - Amber warning
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('Pending')
      .setBackground(CONFIG.COLORS.WARNING_BG)
      .setFontColor(CONFIG.COLORS.WARNING_DARK)
      .setBold(true)
      .setRanges([statusRange])
      .build());
    
    // On Hold - Purple
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('Hold')
      .setBackground(CONFIG.COLORS.PURPLE_BG)
      .setFontColor(CONFIG.COLORS.PURPLE_DARK)
      .setBold(true)
      .setRanges([statusRange])
      .build());
  }
  
  // ========== STOCK STATUS - Gradient-style indicators ==========
  if (stockStatusCol > 0) {
    const stockRange = sheet.getRange(CONFIG.DATA_START_ROW, stockStatusCol, lastRow - CONFIG.DATA_START_ROW + 1, 1);
    
    // In Stock - Full green (100% available)
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('In Stock')
      .setBackground('#059669')  // Emerald 600
      .setFontColor('#ffffff')
      .setBold(true)
      .setRanges([stockRange])
      .build());
    
    // Allocated - Teal (committed)
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('Allocated')
      .setBackground('#0d9488')  // Teal 600
      .setFontColor('#ffffff')
      .setBold(true)
      .setRanges([stockRange])
      .build());
    
    // Contains Partials - Orange gradient feel
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('Partial')
      .setBackground('#f97316')  // Orange 500
      .setFontColor('#ffffff')
      .setBold(true)
      .setRanges([stockRange])
      .build());
    
    // Contains Backorders - Red-orange warning
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('Backorders')
      .setBackground('#ea580c')  // Orange 600
      .setFontColor('#ffffff')
      .setBold(true)
      .setRanges([stockRange])
      .build());
    
    // Awaiting Stock - Red (critical)
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('Awaiting')
      .setBackground('#dc2626')  // Red 600
      .setFontColor('#ffffff')
      .setBold(true)
      .setRanges([stockRange])
      .build());
  }
  
  // ========== NBD (Need By Date) - Date-based urgency ==========
  if (nbdCol > 0) {
    const nbdRange = sheet.getRange(CONFIG.DATA_START_ROW, nbdCol, lastRow - CONFIG.DATA_START_ROW + 1, 1);
    const today = new Date();
    const threeDaysFromNow = new Date(today.getTime() + (3 * 24 * 60 * 60 * 1000));
    const oneWeekFromNow = new Date(today.getTime() + (7 * 24 * 60 * 60 * 1000));
    
    // Overdue - Red background
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenDateBefore(today)
      .setBackground(CONFIG.COLORS.DANGER_BG)
      .setFontColor(CONFIG.COLORS.DANGER)
      .setBold(true)
      .setRanges([nbdRange])
      .build());
    
    // Due within 3 days - Orange warning
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenDateBefore(threeDaysFromNow)
      .setBackground(CONFIG.COLORS.WARNING_BG)
      .setFontColor(CONFIG.COLORS.WARNING_DARK)
      .setBold(true)
      .setRanges([nbdRange])
      .build());
    
    // Due within a week - Light blue
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenDateBefore(oneWeekFromNow)
      .setBackground('#e0f2fe')  // Sky 100
      .setFontColor('#0369a1')   // Sky 700
      .setRanges([nbdRange])
      .build());
  }
  
  // ========== PROJECT COLUMN - Color coding by project ==========
  if (projectCol > 0) {
    const projectRange = sheet.getRange(CONFIG.DATA_START_ROW, projectCol, lastRow - CONFIG.DATA_START_ROW + 1, 1);
    
    // NLH projects - Indigo theme
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('NLH')
      .setBackground('#e0e7ff')  // Indigo 100
      .setFontColor('#3730a3')   // Indigo 800
      .setBold(true)
      .setRanges([projectRange])
      .build());
    
    // LCO projects - Emerald theme
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('LCO')
      .setBackground('#d1fae5')  // Emerald 100
      .setFontColor('#065f46')   // Emerald 800
      .setBold(true)
      .setRanges([projectRange])
      .build());
    
    // NAO projects - Amber theme
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('NAO')
      .setBackground('#fef3c7')  // Amber 100
      .setFontColor('#92400e')   // Amber 800
      .setBold(true)
      .setRanges([projectRange])
      .build());
    
    // NAB projects - Rose theme
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('NAB')
      .setBackground('#ffe4e6')  // Rose 100
      .setFontColor('#9f1239')   // Rose 800
      .setBold(true)
      .setRanges([projectRange])
      .build());
  }
  
  // Apply all rules
  if (rules.length > 0) {
    sheet.setConditionalFormatRules(rules);
  }
}

/**
 * Apply conditional formatting to active sheet (menu function)
 */
function applyConditionalFormattingToActive() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  
  sheet.clearConditionalFormatRules();
  applyConditionalFormatting(sheet, lastCol, lastRow);
  
  SpreadsheetApp.getUi().alert('✅ Conditional formatting applied!');
}

// ============================================
// STOCK TOTALS SHEET
// ============================================

/**
 * Create or update the Stock Totals summary sheet
 * @param {Spreadsheet} ss
 */
function createStockTotalsSheet(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  
  // Find or create Stock_Totals sheet
  let stockSheet = ss.getSheetByName('Stock_Totals');
  if (stockSheet) {
    stockSheet.clear();
  } else {
    stockSheet = ss.insertSheet('Stock_Totals');
  }
  
  // Gather data from all other sheets
  const stockData = aggregateStockData(ss);
  
  // Build and format the Stock Totals sheet
  buildStockTotalsSheet(stockSheet, stockData);
  
  // Move to first position
  ss.setActiveSheet(stockSheet);
  ss.moveActiveSheet(1);
}

/**
 * Menu function to create stock totals
 */
function createStockTotalsFromMenu() {
  createStockTotalsSheet();
  SpreadsheetApp.getUi().alert('✅ Stock Totals sheet created/updated!');
}

/**
 * Menu function to create inventory totals by SKU
 */
function createInventoryTotalsFromMenu() {
  createInventoryTotalsSheet();
  SpreadsheetApp.getUi().alert('✅ Inventory Totals sheet created/updated!');
}

/**
 * Create or update the Inventory Totals sheet - Row-based SKU inventory
 * @param {Spreadsheet} ss
 */
function createInventoryTotalsSheet(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  
  // Find or create Inventory_Totals sheet
  let invSheet = ss.getSheetByName('Inventory_Totals');
  if (invSheet) {
    invSheet.clear();
  } else {
    invSheet = ss.insertSheet('Inventory_Totals');
  }
  
  // Aggregate inventory data by SKU/FBPN
  const inventoryData = aggregateInventoryBySku(ss);
  
  // Build the inventory sheet
  buildInventoryTotalsSheet(invSheet, inventoryData);
  
  // Move to second position (after dashboard if exists)
  ss.setActiveSheet(invSheet);
  ss.moveActiveSheet(2);
}

/**
 * Aggregate inventory quantities by SKU/FBPN from stock sheets
 * @param {Spreadsheet} ss
 * @returns {Array} Array of inventory objects sorted by FBPN
 */
function aggregateInventoryBySku(ss) {
  const inventory = {}; // Keyed by SKU or FBPN
  
  // Sheets to pull inventory from
  const stockSheets = ['Bin_Stock', 'Inbound_Staging', 'Floor_Stock_Levels'];
  
  // Column indices (0-based) matching STOCK_COLS
  const COL = {
    BIN_CODE: 0,
    BIN_NAME: 1,
    PUSH_NUMBER: 2,
    PROJECT: 3,
    MANUFACTURER: 4,
    FBPN: 5,
    UOM: 6,
    INITIAL_QTY: 7,
    CURRENT_QTY: 8,
    STOCK_PCT: 9,
    AUDIT: 10,
    SKID_ID: 11,
    SKU: 12
  };
  
  stockSheets.forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;
    
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    
    const lastCol = Math.min(sheet.getLastColumn(), 13);
    const data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    
    data.forEach(row => {
      const fbpn = String(row[COL.FBPN] || '').trim();
      const sku = String(row[COL.SKU] || '').trim();
      const qty = parseInt(row[COL.CURRENT_QTY], 10) || 0;
      
      // Skip rows without FBPN
      if (!fbpn) return;
      
      // Use SKU as key if available, otherwise FBPN
      const key = sku || fbpn;
      
      if (!inventory[key]) {
        inventory[key] = {
          sku: sku,
          fbpn: fbpn,
          manufacturer: String(row[COL.MANUFACTURER] || '').trim(),
          project: String(row[COL.PROJECT] || '').trim(),
          uom: String(row[COL.UOM] || 'EA').trim(),
          totalQty: 0,
          binStockQty: 0,
          stagingQty: 0,
          floorQty: 0,
          skidCount: 0,
          locations: new Set()
        };
      }
      
      // Add quantity to appropriate bucket
      inventory[key].totalQty += qty;
      inventory[key].skidCount++;
      
      const binCode = String(row[COL.BIN_CODE] || '').trim();
      if (binCode) {
        inventory[key].locations.add(binCode);
      }
      
      // Track by source sheet
      if (sheetName === 'Bin_Stock') {
        inventory[key].binStockQty += qty;
      } else if (sheetName === 'Inbound_Staging') {
        inventory[key].stagingQty += qty;
      } else if (sheetName === 'Floor_Stock_Levels') {
        inventory[key].floorQty += qty;
      }
    });
  });
  
  // Convert to array and sort by FBPN
  const result = Object.values(inventory).map(item => ({
    ...item,
    locationCount: item.locations.size,
    locations: Array.from(item.locations).slice(0, 5).join(', ') + (item.locations.size > 5 ? '...' : '')
  }));
  
  result.sort((a, b) => a.fbpn.localeCompare(b.fbpn));
  
  return result;
}

/**
 * Build the Inventory Totals sheet with row-based data
 * @param {Sheet} sheet
 * @param {Array} data - Array of inventory objects
 */
function buildInventoryTotalsSheet(sheet, data) {
  let currentRow = 1;
  
  // ============ HEADER SECTION ============
  sheet.getRange(currentRow, 1, 1, 11).merge()
    .setValue('📦 INVENTORY STOCK TOTALS BY SKU')
    .setBackground(CONFIG.COLORS.HEADER_BG)
    .setFontColor(CONFIG.COLORS.HEADER_TEXT)
    .setFontWeight('bold')
    .setFontSize(18)
    .setFontFamily('Google Sans, Roboto, Arial')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(currentRow, 50);
  currentRow++;
  
  // Accent bar
  sheet.getRange(currentRow, 1, 1, 11).merge()
    .setBackground(CONFIG.COLORS.HEADER_ACCENT);
  sheet.setRowHeight(currentRow, 4);
  currentRow++;
  
  // Summary stats bar
  const totalSkus = data.length;
  const totalQty = data.reduce((sum, item) => sum + item.totalQty, 0);
  const totalSkids = data.reduce((sum, item) => sum + item.skidCount, 0);
  const lowStockCount = data.filter(item => item.totalQty > 0 && item.totalQty < 10).length;
  const outOfStockCount = data.filter(item => item.totalQty === 0).length;
  
  sheet.getRange(currentRow, 1, 1, 11).merge()
    .setValue(`📊 ${totalSkus} SKUs  |  📦 ${totalQty.toLocaleString()} Total Units  |  🏷️ ${totalSkids} Skids  |  ⚠️ ${lowStockCount} Low Stock  |  ❌ ${outOfStockCount} Out of Stock  |  Updated: ${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MM/dd/yyyy h:mm a')}`)
    .setBackground('#f1f5f9')
    .setFontColor('#475569')
    .setFontSize(10)
    .setFontFamily('Google Sans, Roboto, Arial')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 28);
  currentRow++;
  
  // Spacer row
  sheet.setRowHeight(currentRow, 8);
  currentRow++;
  
  // ============ TABLE HEADERS ============
  const headers = [
    'SKU', 'FBPN', 'Manufacturer', 'Project', 'UOM',
    'Total Qty', 'Bin Stock', 'Staging', 'Floor', 'Skids', 'Stock Level'
  ];
  
  headers.forEach((header, i) => {
    sheet.getRange(currentRow, i + 1)
      .setValue(header)
      .setBackground(CONFIG.COLORS.HEADER_BG)
      .setFontColor(CONFIG.COLORS.HEADER_TEXT)
      .setFontWeight('bold')
      .setFontSize(10)
      .setFontFamily('Google Sans, Roboto, Arial')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
  });
  sheet.setRowHeight(currentRow, 36);
  
  // Header bottom border accent
  sheet.getRange(currentRow, 1, 1, 11).setBorder(
    null, null, true, null, null, null,
    CONFIG.COLORS.HEADER_ACCENT,
    SpreadsheetApp.BorderStyle.SOLID_THICK
  );
  currentRow++;
  
  const dataStartRow = currentRow;
  
  // ============ DATA ROWS ============
  if (data.length === 0) {
    sheet.getRange(currentRow, 1, 1, 11).merge()
      .setValue('No inventory data found. Check Bin_Stock, Inbound_Staging, and Floor_Stock_Levels sheets.')
      .setFontColor('#94a3b8')
      .setFontStyle('italic')
      .setHorizontalAlignment('center');
    currentRow++;
  } else {
    // Find max qty for sparkline scaling
    const maxQty = Math.max(...data.map(d => d.totalQty), 1);
    
    data.forEach((item, idx) => {
      const isEven = idx % 2 === 0;
      const bgColor = isEven ? CONFIG.COLORS.ROW_EVEN : CONFIG.COLORS.ROW_ODD;
      
      // Determine stock level status
      let stockLevel = 'In Stock';
      let stockColor = CONFIG.COLORS.SUCCESS;
      if (item.totalQty === 0) {
        stockLevel = 'Out of Stock';
        stockColor = CONFIG.COLORS.DANGER;
      } else if (item.totalQty < 10) {
        stockLevel = 'Low Stock';
        stockColor = CONFIG.COLORS.WARNING;
      } else if (item.totalQty < 50) {
        stockLevel = 'Medium';
        stockColor = CONFIG.COLORS.INFO;
      }
      
      // SKU
      sheet.getRange(currentRow, 1)
        .setValue(item.sku || '-')
        .setBackground(bgColor)
        .setFontColor('#334155')
        .setFontSize(10)
        .setFontFamily('Roboto Mono, monospace');
      
      // FBPN
      sheet.getRange(currentRow, 2)
        .setValue(item.fbpn)
        .setBackground(bgColor)
        .setFontColor(CONFIG.COLORS.ACCENT_1)
        .setFontWeight('bold')
        .setFontSize(10);
      
      // Manufacturer
      sheet.getRange(currentRow, 3)
        .setValue(item.manufacturer)
        .setBackground(bgColor)
        .setFontColor('#334155')
        .setFontSize(10);
      
      // Project
      sheet.getRange(currentRow, 4)
        .setValue(item.project)
        .setBackground(bgColor)
        .setFontColor('#64748b')
        .setFontSize(10);
      
      // UOM
      sheet.getRange(currentRow, 5)
        .setValue(item.uom)
        .setBackground(bgColor)
        .setFontColor('#64748b')
        .setFontSize(9)
        .setHorizontalAlignment('center');
      
      // Total Qty - bold and prominent
      sheet.getRange(currentRow, 6)
        .setValue(item.totalQty)
        .setBackground(bgColor)
        .setFontColor('#0f172a')
        .setFontWeight('bold')
        .setFontSize(12)
        .setHorizontalAlignment('right')
        .setNumberFormat('#,##0');
      
      // Bin Stock Qty
      sheet.getRange(currentRow, 7)
        .setValue(item.binStockQty)
        .setBackground(bgColor)
        .setFontColor(item.binStockQty > 0 ? '#059669' : '#94a3b8')
        .setFontSize(10)
        .setHorizontalAlignment('right')
        .setNumberFormat('#,##0');
      
      // Staging Qty
      sheet.getRange(currentRow, 8)
        .setValue(item.stagingQty)
        .setBackground(bgColor)
        .setFontColor(item.stagingQty > 0 ? '#0284c7' : '#94a3b8')
        .setFontSize(10)
        .setHorizontalAlignment('right')
        .setNumberFormat('#,##0');
      
      // Floor Qty
      sheet.getRange(currentRow, 9)
        .setValue(item.floorQty)
        .setBackground(bgColor)
        .setFontColor(item.floorQty > 0 ? '#7c3aed' : '#94a3b8')
        .setFontSize(10)
        .setHorizontalAlignment('right')
        .setNumberFormat('#,##0');
      
      // Skid Count
      sheet.getRange(currentRow, 10)
        .setValue(item.skidCount)
        .setBackground(bgColor)
        .setFontColor('#64748b')
        .setFontSize(10)
        .setHorizontalAlignment('center');
      
      // Stock Level - Sparkline bar representing quantity
      const pct = Math.round((item.totalQty / maxQty) * 100);
      sheet.getRange(currentRow, 11)
        .setFormula('=SPARKLINE(' + pct + ',{"charttype","bar";"max",100;"color1","' + stockColor + '";"color2","#e2e8f0"})')
        .setBackground(bgColor);
      
      sheet.setRowHeight(currentRow, 28);
      currentRow++;
    });
  }
  
  const dataEndRow = currentRow - 1;
  
  // ============ TOTALS ROW ============
  sheet.getRange(currentRow, 1, 1, 5).merge()
    .setValue('GRAND TOTAL')
    .setBackground(CONFIG.COLORS.HEADER_BG)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('right');
  
  sheet.getRange(currentRow, 6)
    .setValue(totalQty)
    .setBackground(CONFIG.COLORS.HEADER_BG)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(12)
    .setHorizontalAlignment('right')
    .setNumberFormat('#,##0');
  
  const binTotal = data.reduce((sum, item) => sum + item.binStockQty, 0);
  const stagingTotal = data.reduce((sum, item) => sum + item.stagingQty, 0);
  const floorTotal = data.reduce((sum, item) => sum + item.floorQty, 0);
  
  sheet.getRange(currentRow, 7)
    .setValue(binTotal)
    .setBackground(CONFIG.COLORS.HEADER_BG)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('right')
    .setNumberFormat('#,##0');
  
  sheet.getRange(currentRow, 8)
    .setValue(stagingTotal)
    .setBackground(CONFIG.COLORS.HEADER_BG)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('right')
    .setNumberFormat('#,##0');
  
  sheet.getRange(currentRow, 9)
    .setValue(floorTotal)
    .setBackground(CONFIG.COLORS.HEADER_BG)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('right')
    .setNumberFormat('#,##0');
  
  sheet.getRange(currentRow, 10)
    .setValue(totalSkids)
    .setBackground(CONFIG.COLORS.HEADER_BG)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center');
  
  sheet.getRange(currentRow, 11)
    .setValue('')
    .setBackground(CONFIG.COLORS.HEADER_BG);
  
  sheet.setRowHeight(currentRow, 36);
  
  // ============ APPLY CONDITIONAL FORMATTING ============
  if (data.length > 0) {
    const rules = [];
    const qtyRange = sheet.getRange(dataStartRow, 6, data.length, 1);
    
    // Out of stock - red
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenNumberEqualTo(0)
      .setBackground(CONFIG.COLORS.DANGER_BG)
      .setFontColor(CONFIG.COLORS.DANGER)
      .setBold(true)
      .setRanges([qtyRange])
      .build());
    
    // Low stock (1-9) - amber
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(1, 9)
      .setBackground(CONFIG.COLORS.WARNING_BG)
      .setFontColor(CONFIG.COLORS.WARNING_DARK)
      .setBold(true)
      .setRanges([qtyRange])
      .build());
    
    // Medium stock (10-49) - blue
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(10, 49)
      .setBackground(CONFIG.COLORS.INFO_BG)
      .setFontColor(CONFIG.COLORS.INFO_DARK)
      .setRanges([qtyRange])
      .build());
    
    // Good stock (50+) - green
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(50)
      .setBackground(CONFIG.COLORS.SUCCESS_BG)
      .setFontColor(CONFIG.COLORS.SUCCESS_DARK)
      .setRanges([qtyRange])
      .build());
    
    sheet.setConditionalFormatRules(rules);
  }
  
  // ============ COLUMN WIDTHS ============
  sheet.setColumnWidth(1, 130);  // SKU
  sheet.setColumnWidth(2, 150);  // FBPN
  sheet.setColumnWidth(3, 150);  // Manufacturer
  sheet.setColumnWidth(4, 100);  // Project
  sheet.setColumnWidth(5, 60);   // UOM
  sheet.setColumnWidth(6, 90);   // Total Qty
  sheet.setColumnWidth(7, 85);   // Bin Stock
  sheet.setColumnWidth(8, 75);   // Staging
  sheet.setColumnWidth(9, 70);   // Floor
  sheet.setColumnWidth(10, 60);  // Skids
  sheet.setColumnWidth(11, 120); // Stock Level
  
  // ============ BORDERS ============
  if (data.length > 0) {
    const tableRange = sheet.getRange(dataStartRow - 1, 1, data.length + 2, 11);
    tableRange.setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  }
  
  // Freeze header rows
  sheet.setFrozenRows(5);
  
  // Add filter
  if (data.length > 0) {
    const filterRange = sheet.getRange(dataStartRow - 1, 1, data.length + 1, 11);
    filterRange.createFilter();
  }
}

/**
 * Aggregate stock data from all sheets
 * @param {Spreadsheet} ss
 * @returns {Object} Aggregated data
 */
function aggregateStockData(ss) {
  const sheets = ss.getSheets();
  const data = {
    byProject: {},
    byCompany: {},
    byStatus: {},
    byStockStatus: {},
    totalOrders: 0,
    deliveredOrders: 0,
    pendingOrders: 0,
    cancelledOrders: 0
  };
  
  sheets.forEach(sheet => {
    const sheetName = sheet.getName();
    if (sheetName === 'Stock_Totals') return;
    
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    
    if (lastRow < CONFIG.DATA_START_ROW || lastCol < 1) return;
    
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const dataRange = sheet.getRange(CONFIG.DATA_START_ROW, 1, lastRow - CONFIG.DATA_START_ROW + 1, lastCol).getValues();
    
    // Find column indices
    const projectIdx = headers.indexOf('Project');
    const companyIdx = headers.indexOf('Company');
    const requestStatusIdx = headers.indexOf('Request_Status');
    const stockStatusIdx = headers.indexOf('Stock_Status');
    const orderIdIdx = headers.indexOf('Order_ID');
    
    dataRange.forEach(row => {
      // Skip empty rows
      if (orderIdIdx >= 0 && !row[orderIdIdx]) return;
      
      data.totalOrders++;
      
      // By Project
      if (projectIdx >= 0 && row[projectIdx]) {
        const project = String(row[projectIdx]).trim();
        data.byProject[project] = (data.byProject[project] || 0) + 1;
      }
      
      // By Company
      if (companyIdx >= 0 && row[companyIdx]) {
        const company = String(row[companyIdx]).trim();
        data.byCompany[company] = (data.byCompany[company] || 0) + 1;
      }
      
      // By Request Status
      if (requestStatusIdx >= 0 && row[requestStatusIdx]) {
        const status = String(row[requestStatusIdx]).trim();
        data.byStatus[status] = (data.byStatus[status] || 0) + 1;
        
        if (status === 'Delivered') data.deliveredOrders++;
        else if (status === 'Cancelled') data.cancelledOrders++;
        else data.pendingOrders++;
      }
      
      // By Stock Status
      if (stockStatusIdx >= 0 && row[stockStatusIdx]) {
        const stockStatus = String(row[stockStatusIdx]).trim();
        data.byStockStatus[stockStatus] = (data.byStockStatus[stockStatus] || 0) + 1;
      }
    });
  });
  
  return data;
}

/**
 * Build the Stock Totals sheet with modern dashboard styling
 * @param {Sheet} sheet
 * @param {Object} data
 */
function buildStockTotalsSheet(sheet, data) {
  let currentRow = 1;
  
  // ============ MODERN HEADER SECTION ============
  // Main title with gradient-style background
  sheet.getRange(currentRow, 1, 1, 10).merge()
    .setValue('📊 INVENTORY & ORDER ANALYTICS DASHBOARD')
    .setBackground(CONFIG.COLORS.HEADER_BG)
    .setFontColor(CONFIG.COLORS.HEADER_TEXT)
    .setFontWeight('bold')
    .setFontSize(20)
    .setFontFamily('Google Sans, Roboto, Arial')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(currentRow, 60);
  currentRow++;
  
  // Accent bar
  sheet.getRange(currentRow, 1, 1, 10).merge()
    .setBackground(CONFIG.COLORS.HEADER_ACCENT);
  sheet.setRowHeight(currentRow, 4);
  currentRow++;
  
  // Subtitle with timestamp
  sheet.getRange(currentRow, 1, 1, 10).merge()
    .setValue('Last Updated: ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'EEEE, MMMM dd, yyyy \'at\' h:mm a'))
    .setBackground('#f1f5f9')
    .setFontColor('#64748b')
    .setFontSize(10)
    .setFontFamily('Google Sans, Roboto, Arial')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 28);
  currentRow += 2;
  
  // ============ KPI SUMMARY CARDS ============
  const kpiRow = currentRow;
  
  // Calculate percentages
  const deliveryRate = data.totalOrders > 0 ? Math.round((data.deliveredOrders / data.totalOrders) * 100) : 0;
  const pendingRate = data.totalOrders > 0 ? Math.round((data.pendingOrders / data.totalOrders) * 100) : 0;
  const cancelRate = data.totalOrders > 0 ? Math.round((data.cancelledOrders / data.totalOrders) * 100) : 0;
  
  // Card configurations
  const cards = [
    { title: 'TOTAL ORDERS', value: data.totalOrders, subtitle: 'All Time', color: CONFIG.COLORS.ACCENT_1, icon: '📦' },
    { title: 'DELIVERED', value: data.deliveredOrders, subtitle: deliveryRate + '% Complete', color: CONFIG.COLORS.SUCCESS, icon: '✅' },
    { title: 'IN PROGRESS', value: data.pendingOrders, subtitle: pendingRate + '% Active', color: CONFIG.COLORS.WARNING, icon: '🔄' },
    { title: 'CANCELLED', value: data.cancelledOrders, subtitle: cancelRate + '% Rate', color: CONFIG.COLORS.DANGER, icon: '❌' },
  ];
  
  cards.forEach((card, i) => {
    const col = (i * 2) + 1 + Math.floor(i / 2); // Add spacing between cards
    
    // Card container with shadow effect (using border)
    const cardRange = sheet.getRange(currentRow, col, 3, 2);
    cardRange.merge()
      .setBackground('#ffffff')
      .setBorder(true, true, true, true, false, false, '#e2e8f0', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    
    // Top accent bar
    sheet.getRange(currentRow, col, 1, 2).merge()
      .setBackground(card.color);
    sheet.setRowHeight(currentRow, 6);
    
    // Icon + Title
    sheet.getRange(currentRow + 1, col, 1, 2).merge()
      .setValue(card.icon + ' ' + card.title)
      .setBackground('#ffffff')
      .setFontColor('#64748b')
      .setFontWeight('bold')
      .setFontSize(9)
      .setFontFamily('Google Sans, Roboto, Arial')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('bottom');
    sheet.setRowHeight(currentRow + 1, 28);
    
    // Main value
    sheet.getRange(currentRow + 2, col, 1, 2).merge()
      .setValue(card.value)
      .setBackground('#ffffff')
      .setFontColor(card.color)
      .setFontWeight('bold')
      .setFontSize(32)
      .setFontFamily('Google Sans, Roboto, Arial')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    sheet.setRowHeight(currentRow + 2, 50);
    
    // Subtitle/percentage
    sheet.getRange(currentRow + 3, col, 1, 2).merge()
      .setValue(card.subtitle)
      .setBackground('#f8fafc')
      .setFontColor('#94a3b8')
      .setFontSize(9)
      .setFontFamily('Google Sans, Roboto, Arial')
      .setHorizontalAlignment('center')
      .setBorder(null, true, true, true, false, false, '#e2e8f0', SpreadsheetApp.BorderStyle.SOLID);
    sheet.setRowHeight(currentRow + 3, 24);
  });
  
  currentRow += 6;
  
  // ============ DELIVERY PROGRESS BAR ============
  sheet.getRange(currentRow, 1, 1, 10).merge()
    .setValue('DELIVERY PROGRESS')
    .setBackground(CONFIG.COLORS.HEADER_BG)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // Progress bar background
  sheet.getRange(currentRow, 1, 1, 10).merge()
    .setBackground('#e2e8f0');
  
  // Calculate filled portion (delivery rate)
  const filledCols = Math.max(1, Math.round((deliveryRate / 100) * 10));
  if (filledCols > 0) {
    sheet.getRange(currentRow, 1, 1, filledCols).merge()
      .setValue(deliveryRate + '% Delivered')
      .setBackground(CONFIG.COLORS.SUCCESS)
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setFontSize(10)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
  }
  sheet.setRowHeight(currentRow, 28);
  currentRow += 2;
  
  // ============ DATA TABLES SECTION ============
  // Project & Company tables side by side
  const tableStartRow = currentRow;
  
  // BY PROJECT TABLE (Left side)
  currentRow = addModernSummaryTable(sheet, currentRow, '🏗️ ORDERS BY PROJECT', data.byProject, 1, CONFIG.COLORS.ACCENT_1, data.totalOrders);
  
  // BY COMPANY TABLE (Right side, same starting row)
  addModernSummaryTable(sheet, tableStartRow, '🏢 ORDERS BY COMPANY', data.byCompany, 5, CONFIG.COLORS.ACCENT_2, data.totalOrders);
  
  currentRow += 2;
  
  // STATUS TABLES (side by side)
  const statusTableRow = currentRow;
  
  // BY REQUEST STATUS
  currentRow = addModernSummaryTable(sheet, currentRow, '📋 REQUEST STATUS', data.byStatus, 1, CONFIG.COLORS.SUCCESS, data.totalOrders);
  
  // BY STOCK STATUS
  addModernSummaryTable(sheet, statusTableRow, '📦 STOCK STATUS', data.byStockStatus, 5, CONFIG.COLORS.WARNING, data.totalOrders);
  
  // ============ COLUMN WIDTHS ============
  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2, 70);
  sheet.setColumnWidth(3, 100);
  sheet.setColumnWidth(4, 20);
  sheet.setColumnWidth(5, 180);
  sheet.setColumnWidth(6, 70);
  sheet.setColumnWidth(7, 100);
  sheet.setColumnWidth(8, 20);
  sheet.setColumnWidth(9, 100);
  sheet.setColumnWidth(10, 100);
  
  // Freeze header
  sheet.setFrozenRows(3);
}

/**
 * Add a modern summary table with progress bars
 * @param {Sheet} sheet
 * @param {number} startRow
 * @param {string} title
 * @param {Object} data
 * @param {number} startCol
 * @param {string} accentColor
 * @param {number} total
 * @returns {number} Next available row
 */
function addModernSummaryTable(sheet, startRow, title, data, startCol, accentColor, total) {
  let currentRow = startRow;
  
  // Table title with icon
  sheet.getRange(currentRow, startCol, 1, 3).merge()
    .setValue(title)
    .setBackground(accentColor)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setFontFamily('Google Sans, Roboto, Arial')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(currentRow, 35);
  currentRow++;
  
  // Column headers
  sheet.getRange(currentRow, startCol).setValue('Category')
    .setBackground('#1e293b')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(9)
    .setHorizontalAlignment('left');
  sheet.getRange(currentRow, startCol + 1).setValue('Count')
    .setBackground('#1e293b')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(9)
    .setHorizontalAlignment('center');
  sheet.getRange(currentRow, startCol + 2).setValue('% Share')
    .setBackground('#1e293b')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(9)
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 26);
  currentRow++;
  
  // Sort data by count descending
  const sortedEntries = Object.entries(data).sort((a, b) => b[1] - a[1]);
  const maxValue = sortedEntries.length > 0 ? sortedEntries[0][1] : 1;
  
  // Data rows with inline progress indicators
  let rowIndex = 0;
  sortedEntries.forEach(([key, value]) => {
    const isEven = rowIndex % 2 === 0;
    const bgColor = isEven ? '#f8fafc' : '#ffffff';
    const percentage = total > 0 ? Math.round((value / total) * 100) : 0;
    const barWidth = Math.round((value / maxValue) * 100);
    
    // Category name
    sheet.getRange(currentRow, startCol)
      .setValue(key)
      .setBackground(bgColor)
      .setFontColor('#334155')
      .setFontSize(10)
      .setFontFamily('Google Sans, Roboto, Arial')
      .setHorizontalAlignment('left');
    
    // Count with mini bar visualization using SPARKLINE
    const countCell = sheet.getRange(currentRow, startCol + 1);
    countCell
      .setValue(value)
      .setBackground(bgColor)
      .setFontColor('#0f172a')
      .setFontSize(11)
      .setFontWeight('bold')
      .setFontFamily('Google Sans, Roboto, Arial')
      .setHorizontalAlignment('center');
    
    // Percentage with visual bar
    const pctCell = sheet.getRange(currentRow, startCol + 2);
    pctCell
      .setFormula('=SPARKLINE(' + percentage + ',{"charttype","bar";"max",100;"color1","' + accentColor + '";"color2","#e2e8f0"})')
      .setBackground(bgColor);
    
    sheet.setRowHeight(currentRow, 28);
    currentRow++;
    rowIndex++;
  });
  
  // Total row
  const tableTotal = Object.values(data).reduce((sum, val) => sum + val, 0);
  sheet.getRange(currentRow, startCol)
    .setValue('TOTAL')
    .setBackground(accentColor)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(10);
  sheet.getRange(currentRow, startCol + 1)
    .setValue(tableTotal)
    .setBackground(accentColor)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center');
  sheet.getRange(currentRow, startCol + 2)
    .setValue('100%')
    .setBackground(accentColor)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(10)
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 32);
  
  // Add rounded border effect to table
  const tableRange = sheet.getRange(startRow, startCol, currentRow - startRow + 1, 3);
  tableRange.setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  
  return currentRow + 2;
}

// ============================================
// UTILITY FUNCTIONS
// ============================================

/**
 * Legacy wrapper for addSummaryTable
 */
function addSummaryTable(sheet, startRow, title, data, startCol, accentColor) {
  return addModernSummaryTable(sheet, startRow, title, data, startCol, accentColor, 
    Object.values(data).reduce((sum, val) => sum + val, 0));
}

/**
 * Reset formatting on active sheet
 */
function resetActiveSheetFormatting() {
  const sheet = SpreadsheetApp.getActiveSheet();
  clearFormattingOnly(sheet);
  SpreadsheetApp.getUi().alert('✅ Formatting reset! Run Format All Sheets to reapply.');
}

/**
 * Apply native row banding for performance on large sheets
 * @param {Sheet} sheet
 * @param {number} startRow
 * @param {number} endRow
 * @param {number} startCol
 * @param {number} endCol
 */
function applyBanding(sheet, startRow, endRow, startCol, endCol) {
  const range = sheet.getRange(startRow, startCol, endRow - startRow + 1, endCol - startCol + 1);
  
  // Remove existing banding if any
  const bandings = range.getBandings();
  bandings.forEach(banding => banding.remove());
  
  // Apply custom banding with our color scheme
  range.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false)
    .setHeaderRowColor(null)
    .setFirstRowColor(CONFIG.COLORS.ROW_EVEN)
    .setSecondRowColor(CONFIG.COLORS.ROW_ODD);
}

/**
 * Auto-resize columns intelligently
 * @param {Sheet} sheet
 */
function autoResizeColumns(sheet) {
  const lastCol = sheet.getLastColumn();
  for (let i = 1; i <= lastCol; i++) {
    sheet.autoResizeColumn(i);
    // Add padding
    const currentWidth = sheet.getColumnWidth(i);
    sheet.setColumnWidth(i, Math.min(currentWidth + 20, 400));
  }
}

/**
 * Add data validation dropdowns with modern styling
 * @param {Sheet} sheet
 */
function addStatusValidation(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  
  // Request Status validation
  const requestStatusCol = headers.indexOf('Request_Status') + 1;
  if (requestStatusCol > 0 && lastRow >= CONFIG.DATA_START_ROW) {
    const statusRange = sheet.getRange(CONFIG.DATA_START_ROW, requestStatusCol, lastRow - CONFIG.DATA_START_ROW + 1, 1);
    const statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['Accepted', 'Delivered', 'Cancelled', 'Pending', 'On Hold'], true)
      .setAllowInvalid(false)
      .build();
    statusRange.setDataValidation(statusRule);
  }
  
  // Stock Status validation
  const stockStatusCol = headers.indexOf('Stock_Status') + 1;
  if (stockStatusCol > 0 && lastRow >= CONFIG.DATA_START_ROW) {
    const stockRange = sheet.getRange(CONFIG.DATA_START_ROW, stockStatusCol, lastRow - CONFIG.DATA_START_ROW + 1, 1);
    const stockRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['In Stock', 'Contains Backorders', 'Contains Partials', 'Awaiting Stock', 'Partial Allocation', 'Allocated'], true)
      .setAllowInvalid(false)
      .build();
    stockRange.setDataValidation(stockRule);
  }
}

/**
 * Apply status validation to active sheet (menu function)
 */
function applyStatusValidationToActive() {
  const sheet = SpreadsheetApp.getActiveSheet();
  addStatusValidation(sheet);
  SpreadsheetApp.getUi().alert('✅ Dropdown validation applied to status columns!');
}

/**
 * Format links in the sheet to be clickable and styled
 * @param {Sheet} sheet
 */
function formatLinks(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  
  const linkColumns = ['Original_Order', 'Order_Folder', 'Pick_Ticket_PDF', 'TOC_PDF', 'Packing_Lists'];
  
  linkColumns.forEach(colName => {
    const colIdx = headers.indexOf(colName) + 1;
    if (colIdx > 0 && lastRow >= CONFIG.DATA_START_ROW) {
      const colRange = sheet.getRange(CONFIG.DATA_START_ROW, colIdx, lastRow - CONFIG.DATA_START_ROW + 1, 1);
      colRange
        .setFontColor(CONFIG.COLORS.INFO)
        .setFontLine('underline');
    }
  });
}
