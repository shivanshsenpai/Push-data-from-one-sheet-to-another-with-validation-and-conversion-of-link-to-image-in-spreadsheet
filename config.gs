// ==============================
// ⚙️ GLOBAL CONFIGURATION
// ==============================
const CONFIG = {
  // 📄 Sheet Names
  SHEETS: {
    NEW_ORDERS: "New_Orders",
    ALL_ORDERS: "All Orders",
    PRODUCT_COST: "ProductCost",
    SHIPPING: "Shipping_Charges",
  },

  // 🔗 External APIs
  API: {
    EXCHANGE_RATE_URL: "https://open.er-api.com/v6/latest/INR",
  },

  // 🔢 Row Configurations
  ROWS: {
    HEADER: 2,
    START: 3,
  },

  // 🎨 UI Colors
  COLORS: {
    ERROR_RED: "#ff0000",
    VALID_WHITE: "#ffffff",
  },

  // 💰 Financial Settings
  FINANCE: {
    MAX_PROFIT_MARGIN: 0.2, // 20%
  },

  // 📋 Column Headers (Must match exactly what is in row 2)
  HEADERS: {
    PORTAL_ID: "PortalOrderID",
    SKU: "SKU",
    PRODUCT_COST: "Product Cost",
    COUNTRY: "Country",
    IMAGE_URL: "Image url",
    IMAGE: "Image",
    SHIPPING_PROD: "Shipping Charge Product",
    SHIPPING_ALT: "Shipping Charge",
    CURRENCY: "Currency",
    CURRENCY_PRICE: "Currency Price",
    PRICE_ALT: "Price",
    CONVERSION_RATE: "Conversion Rate",
    PRICE_INR: "Price in INR",
    MAX_EXPENSE: "Maximum Expense",
    ACT_EXPENSE: "Actual Expense",
    MAX_PROFIT: "Maximum Profit",
    ACT_PROFIT: "Actual Profit",
  },

  // 🟢 Optional Fields (Validation ignores these)
  OPTIONAL_FIELDS: [
    "Delivery Status",
    "Payment Status",
    "Staff Notes",
    "Phone",
    "Image",
    "Courier Name",
    "Tracking Code",
    "Status",
    "Shipping Charge",
    "Listing Url",
    "New Tracking",
    "Conversion Rate",
    "Price in INR",
    "Shipping Charge Product",
    "Product Cost",
    "Maximum Expense",
    "Actual Expense",
    "Maximum Profit",
    "Actual Profit",
    "Ecommerce Expense+Taxes",
    "Return Request Date",
    "Return Courier Name",
    "Return Tracking Code",
    "RTO Recieved Date",
    "Wrong Return Claims",
  ]
};

// ==============================
// 🚀 FULL SYNC: Rates + Product Cost
// ==============================
function runIncompleteSync() {
  updateRatesAndINR();
  updateProductCostFromSheet();
  SpreadsheetApp.getUi().alert("✅ Full sync complete!\n\n• Exchange rates updated\n• Product costs updated");
}

function updateRatesAndINR() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEETS.NEW_ORDERS);
  if (!sheet) return;

  const startRow = CONFIG.ROWS.START;
  const lastRow = sheet.getLastRow();
  if (lastRow < startRow) return;

  // Dynamically find columns to avoid hardcoded ranges breaking
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(CONFIG.ROWS.HEADER, 1, 1, lastCol).getValues()[0];
  
  const currencyColIdx = headers.indexOf(CONFIG.HEADERS.CURRENCY) + 1;
  let priceColIdx = headers.indexOf(CONFIG.HEADERS.CURRENCY_PRICE) + 1;
  if (priceColIdx === 0) priceColIdx = headers.indexOf(CONFIG.HEADERS.PRICE_ALT) + 1;
  const conversionColIdx = headers.indexOf(CONFIG.HEADERS.CONVERSION_RATE) + 1;
  const priceInrColIdx = headers.indexOf(CONFIG.HEADERS.PRICE_INR) + 1;

  if (currencyColIdx === 0 || priceColIdx === 0 || conversionColIdx === 0 || priceInrColIdx === 0) {
      console.log("❌ Missing required columns for Rate Sync");
      return;
  }

  const currencyValues = sheet.getRange(startRow, currencyColIdx, lastRow - 2, 1).getValues();
  const priceValues = sheet.getRange(startRow, priceColIdx, lastRow - 2, 1).getValues();

  let rates = {};

  // 🔥 Get exchange rates safely
  try {
    const response = UrlFetchApp.fetch(CONFIG.API.EXCHANGE_RATE_URL, { muteHttpExceptions: true });
    const data = JSON.parse(response.getContentText());

    if (data && data.rates) {
      rates = data.rates;
    } else {
      throw new Error("Invalid API response");
    }
  } catch (e) {
    console.log("Failed to fetch exchange rates: " + e);
    return;
  }

  const conversionRates = [];
  const priceINR = [];

  for (let i = 0; i < currencyValues.length; i++) {
    const currency = (currencyValues[i][0] || "").toString().trim().toUpperCase();
    const price = parseFloat(priceValues[i][0]);

    let rate = "";

    if (!currency) {
      conversionRates.push([""]);
      priceINR.push([""]);
      continue;
    }

    if (currency === "INR") {
      rate = 1;
    } else if (rates[currency]) {
      rate = 1 / rates[currency];
    } else {
      rate = "";
    }

    conversionRates.push([rate]);

    if (!isNaN(price) && rate !== "") {
      priceINR.push([price * rate]);
    } else {
      priceINR.push([""]);
    }
  }

  // ✅ Write once
  sheet.getRange(startRow, conversionColIdx, conversionRates.length, 1).setValues(conversionRates);
  sheet.getRange(startRow, priceInrColIdx, priceINR.length, 1).setValues(priceINR);

  console.log("✅ Rates & INR updated successfully");
}

function applyImageFormulasToAllOrders(startRow, numRows) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEETS.ALL_ORDERS);
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(CONFIG.ROWS.HEADER, 1, 1, lastCol).getValues()[0];

  const imageUrlCol = headers.indexOf(CONFIG.HEADERS.IMAGE_URL) + 1;
  const imageCol = headers.indexOf(CONFIG.HEADERS.IMAGE) + 1;

  if (imageUrlCol === 0 || imageCol === 0) return;

  const imageUrls = sheet.getRange(startRow, imageUrlCol, numRows, 1).getValues();

  const formulas = imageUrls.map((row, i) => {
    const url = (row[0] || "").toString().trim();
    if (!url) return [""];
    const cellRef = sheet.getRange(startRow + i, imageUrlCol).getA1Notation();
    return [`=IMAGE(${cellRef})`];
  });

  sheet.getRange(startRow, imageCol, numRows, 1).setFormulas(formulas);
}

function updateProductCostFromSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const orderSheet = ss.getSheetByName(CONFIG.SHEETS.ALL_ORDERS);
  const costSheet = ss.getSheetByName(CONFIG.SHEETS.PRODUCT_COST);

  const startRow = CONFIG.ROWS.START;
  const orderLastRow = orderSheet.getLastRow();
  const orderLastCol = orderSheet.getLastColumn();

  if (orderLastRow < startRow) return;

  const headers = orderSheet.getRange(CONFIG.ROWS.HEADER, 1, 1, orderLastCol).getValues()[0];
  const skuIndex = headers.indexOf(CONFIG.HEADERS.SKU);
  const productCostIndex = headers.indexOf(CONFIG.HEADERS.PRODUCT_COST);

  if (skuIndex === -1 || productCostIndex === -1) {
    console.log("❌ SKU or Product Cost column not found!");
    return;
  }

  const skuData = orderSheet.getRange(startRow, skuIndex + 1, orderLastRow - 2, 1).getValues();
  const costLastRow = costSheet.getLastRow();
  if (costLastRow < 2) return;

  const costData = costSheet.getRange(2, 1, costLastRow - 1, 2).getValues();
  const costMap = {};
  
  costData.forEach((row) => {
    const sku = (row[0] || "").toString().trim();
    if (sku) costMap[sku] = row[1];
  });

  const output = [];
  let updatedCount = 0;

  for (let i = 0; i < skuData.length; i++) {
    const sku = (skuData[i][0] || "").toString().trim();
    if (sku && costMap.hasOwnProperty(sku)) {
      output.push([costMap[sku]]);
      updatedCount++;
    } else {
      output.push([""]);
    }
  }

  orderSheet.getRange(startRow, productCostIndex + 1, output.length, 1).setValues(output);
  console.log("✅ Product cost updated. Rows processed: " + updatedCount);
}

// ==============================
// 🔄 UNIFIED onEdit (BOTH SHEETS)
// ==============================
function onEdit(e) {
  if (!e) return;

  const sheet = e.source.getActiveSheet();
  const sheetName = sheet.getName();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  const validSheets = [CONFIG.SHEETS.ALL_ORDERS, CONFIG.SHEETS.NEW_ORDERS];
  if (!validSheets.includes(sheetName)) return;
  if (row <= CONFIG.ROWS.HEADER) return;

  const ss = e.source;
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(CONFIG.ROWS.HEADER, 1, 1, lastCol).getValues()[0];

  // ==============================
  // ✅ COLOR-BASED VALIDATION (New_Orders ONLY)
  // ==============================
  if (sheetName === CONFIG.SHEETS.NEW_ORDERS) {
    const portalOrderIdCol = headers.indexOf(CONFIG.HEADERS.PORTAL_ID) + 1;
    const redColor = CONFIG.COLORS.ERROR_RED;
    const whiteColor = CONFIG.COLORS.VALID_WHITE;

    if (col === portalOrderIdCol) {
      const numEditedRows = e.range.getNumRows();
      const startR = row;
      const range = sheet.getRange(startR, 1, numEditedRows, headers.length);
      const values = range.getValues();
      const backgrounds = range.getBackgrounds();

      for (let r = 0; r < numEditedRows; r++) {
        const pid = (values[r][portalOrderIdCol - 1] || "").toString().trim();
        for (let c = 0; c < headers.length; c++) {
          if (pid) {
            if (!CONFIG.OPTIONAL_FIELDS.includes(headers[c])) {
              const val = (values[r][c] || "").toString().trim();
              backgrounds[r][c] = val === "" ? redColor : whiteColor;
            } else {
              backgrounds[r][c] = whiteColor;
            }
          } else {
            backgrounds[r][c] = whiteColor;
          }
        }
      }
      range.setBackgrounds(backgrounds);

    } else {
      const rowPortalId = (sheet.getRange(row, portalOrderIdCol).getValue() || "").toString().trim();
      if (rowPortalId) {
        updateCellColor(sheet, row, col, headers, CONFIG.OPTIONAL_FIELDS);
      }
    }
  }

  // ==============================
  // 📍 COLUMN INDEXES
  // ==============================
  const skuCol = headers.indexOf(CONFIG.HEADERS.SKU) + 1;
  const productCostCol = headers.indexOf(CONFIG.HEADERS.PRODUCT_COST) + 1;
  const countryCol = headers.indexOf(CONFIG.HEADERS.COUNTRY) + 1;
  const imageUrlCol = headers.indexOf(CONFIG.HEADERS.IMAGE_URL) + 1;
  const imageCol = headers.indexOf(CONFIG.HEADERS.IMAGE) + 1;

  let shippingCol = headers.indexOf(CONFIG.HEADERS.SHIPPING_PROD) + 1;
  if (shippingCol === 0) shippingCol = headers.indexOf(CONFIG.HEADERS.SHIPPING_ALT) + 1;

  const currencyCol = headers.indexOf(CONFIG.HEADERS.CURRENCY) + 1;

  let currencyPriceCol = headers.indexOf(CONFIG.HEADERS.CURRENCY_PRICE) + 1;
  if (currencyPriceCol === 0) currencyPriceCol = headers.indexOf(CONFIG.HEADERS.PRICE_ALT) + 1;

  const conversionCol = headers.indexOf(CONFIG.HEADERS.CONVERSION_RATE) + 1;

  let priceCol = headers.indexOf(CONFIG.HEADERS.PRICE_INR) + 1;

  const maxExpenseCol = headers.indexOf(CONFIG.HEADERS.MAX_EXPENSE) + 1;
  const actualExpenseCol = headers.indexOf(CONFIG.HEADERS.ACT_EXPENSE) + 1;
  const maxProfitCol = headers.indexOf(CONFIG.HEADERS.MAX_PROFIT) + 1;
  const actualProfitCol = headers.indexOf(CONFIG.HEADERS.ACT_PROFIT) + 1;

  // 🔹 SKU → PRODUCT COST AUTO-FILL
  if (col === skuCol && skuCol > 0) {
    const costSheet = ss.getSheetByName(CONFIG.SHEETS.PRODUCT_COST);
    if (costSheet && productCostCol > 0) {
      const sku = (e.range.getValue() || "").toString().trim();

      if (!sku) {
        sheet.getRange(row, productCostCol).setValue("");
      } else {
        const costData = costSheet.getRange(2, 1, costSheet.getLastRow() - 1, 2).getValues();
        const costMap = {};
        costData.forEach((r) => {
          const key = (r[0] || "").toString().trim();
          if (key) costMap[key] = r[1];
        });
        sheet.getRange(row, productCostCol).setValue(costMap[sku] || "");
      }
    }
  }

  // 🖼️ IMAGE URL → IMAGE FORMULA
  if (col === imageUrlCol && imageUrlCol > 0 && imageCol > 0) {
    const imageUrl = (e.range.getValue() || "").toString().trim();
    if (!imageUrl) {
      sheet.getRange(row, imageCol).setValue("");
    } else {
      const formula = `=IMAGE(${sheet.getRange(row, imageUrlCol).getA1Notation()})`;
      sheet.getRange(row, imageCol).setFormula(formula);
    }
  }

  // 🔹 COUNTRY → SHIPPING
  if (col === countryCol && countryCol > 0) {
    const shippingSheet = ss.getSheetByName(CONFIG.SHEETS.SHIPPING);
    if (shippingSheet && shippingCol > 0) {
      let country = (e.range.getValue() || "").toString().trim().toLowerCase();

      if (!country || country === "") {
        sheet.getRange(row, shippingCol).setValue("");
      } else {
        const data = shippingSheet.getRange(2, 1, shippingSheet.getLastRow() - 1, 2).getValues();
        const chargeMap = {};
        data.forEach((r) => {
          const c = (r[0] || "").toString().trim().toLowerCase();
          if (c) chargeMap[c] = r[1];
        });
        sheet.getRange(row, shippingCol).setValue(chargeMap[country] || "");
      }
    }
  }

  // 🔹 CURRENCY → CONVERSION + INR
  if ((col === currencyCol || col === currencyPriceCol) && currencyCol > 0) {
    const currency = (sheet.getRange(row, currencyCol).getValue() || "").toString().trim().toUpperCase();
    const price = parseFloat(sheet.getRange(row, currencyPriceCol).getValue());
    let rate = "";

    if (currency) {
      if (currency === "INR") {
        rate = 1;
      } else {
        try {
          const response = UrlFetchApp.fetch(CONFIG.API.EXCHANGE_RATE_URL, { muteHttpExceptions: true });
          const data = JSON.parse(response.getContentText());
          if (data?.rates?.[currency]) {
            rate = 1 / data.rates[currency];
          }
        } catch (err) {
          rate = "";
        }
      }
    }

    if (conversionCol > 0) sheet.getRange(row, conversionCol).setValue(rate);
    if (priceCol > 0) {
      if (!isNaN(price) && rate !== "") {
        sheet.getRange(row, priceCol).setValue(price * rate);
      } else {
        sheet.getRange(row, priceCol).setValue("");
      }
    }
  }

  // 💰 AUTO-CALCULATE FINANCIALS
  if (
    [priceCol, productCostCol, shippingCol, countryCol, currencyCol, currencyPriceCol, conversionCol].includes(col) &&
    maxExpenseCol > 0
  ) {
    calculateFinancials(sheet, row, ss, headers);
  }
}

// ==============================
// 💰 HELPER: Calculate Financials
// ==============================
function calculateFinancials(sheet, row, ss, headers) {
  const shippingSheet = ss.getSheetByName(CONFIG.SHEETS.SHIPPING);
  if (!shippingSheet) return;

  const priceCol = headers.indexOf(CONFIG.HEADERS.PRICE_INR) + 1;
  const productCostCol = headers.indexOf(CONFIG.HEADERS.PRODUCT_COST) + 1;
  
  let shippingCol = headers.indexOf(CONFIG.HEADERS.SHIPPING_PROD) + 1;
  if (shippingCol === 0) shippingCol = headers.indexOf(CONFIG.HEADERS.SHIPPING_ALT) + 1;

  const countryCol = headers.indexOf(CONFIG.HEADERS.COUNTRY) + 1;
  const maxExpenseCol = headers.indexOf(CONFIG.HEADERS.MAX_EXPENSE) + 1;
  const actualExpenseCol = headers.indexOf(CONFIG.HEADERS.ACT_EXPENSE) + 1;
  const maxProfitCol = headers.indexOf(CONFIG.HEADERS.MAX_PROFIT) + 1;
  const actualProfitCol = headers.indexOf(CONFIG.HEADERS.ACT_PROFIT) + 1;

  if (priceCol === 0 || productCostCol === 0 || shippingCol === 0 || countryCol === 0 || maxExpenseCol === 0) return;

  const price = parseFloat(sheet.getRange(row, priceCol).getValue()) || 0;
  const productCost = parseFloat(sheet.getRange(row, productCostCol).getValue()) || 0;
  const shipping = parseFloat(sheet.getRange(row, shippingCol).getValue()) || 0;
  let country = (sheet.getRange(row, countryCol).getValue() || "").toString().trim().toLowerCase();

  if (!price || !productCost || !shipping || !country) return;

  const shipData = shippingSheet.getRange(2, 1, shippingSheet.getLastRow() - 1, 3).getValues();

  let magic = 0;
  for (let i = 0; i < shipData.length; i++) {
    const c = (shipData[i][0] || "").toString().trim().toLowerCase();
    if (c === country) {
      magic = parseFloat(shipData[i][2]) || 0;
      break;
    }
  }

  const maxExpense = price * magic;
  const actualExpense = productCost + shipping;
  const maxProfit = price * CONFIG.FINANCE.MAX_PROFIT_MARGIN;
  const actualProfit = maxExpense - actualExpense + maxProfit;

  if (maxExpenseCol > 0) sheet.getRange(row, maxExpenseCol).setValue(maxExpense);
  if (actualExpenseCol > 0) sheet.getRange(row, actualExpenseCol).setValue(actualExpense);
  if (maxProfitCol > 0) sheet.getRange(row, maxProfitCol).setValue(maxProfit);
  if (actualProfitCol > 0) sheet.getRange(row, actualProfitCol).setValue(actualProfit);
}

// ==============================
// 🎨 HELPERS: Color Validation
// ==============================
function markMandatoryFields(sheet, row, headers, optionalFields) {
  headers.forEach((header, index) => {
    const cellRange = sheet.getRange(row, index + 1);
    const cellValue = (cellRange.getValue() || "").toString().trim();
    if (!optionalFields.includes(header)) {
      cellRange.setBackground(cellValue === "" ? CONFIG.COLORS.ERROR_RED : CONFIG.COLORS.VALID_WHITE);
    } else {
      cellRange.setBackground(CONFIG.COLORS.VALID_WHITE);
    }
  });
}

function resetRowColors(sheet, row, headers) {
  headers.forEach((header, index) => {
    sheet.getRange(row, index + 1).setBackground(CONFIG.COLORS.VALID_WHITE);
  });
}

function updateCellColor(sheet, row, col, headers, optionalFields) {
  const header = headers[col - 1];
  if (!header) return; 

  const cellRange = sheet.getRange(row, col);
  const cellValue = (cellRange.getValue() || "").toString().trim();

  if (!optionalFields.includes(header)) {
    cellRange.setBackground(cellValue === "" ? CONFIG.COLORS.ERROR_RED : CONFIG.COLORS.VALID_WHITE);
  } else {
    cellRange.setBackground(CONFIG.COLORS.VALID_WHITE);
  }
}

function checkIfAllMandatoryFilled(sheet, row, headers, optionalFields) {
  for (let i = 0; i < headers.length; i++) {
    const header = headers[i];
    if (!optionalFields.includes(header)) {
      const cellValue = (sheet.getRange(row, i + 1).getValue() || "").toString().trim();
      if (cellValue === "") return false; 
    }
  }
  return true; 
}

// ==============================
// 📤 MANUAL: Push All New Orders
// ==============================
function pushAllNewOrders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const newOrdersSheet = ss.getSheetByName(CONFIG.SHEETS.NEW_ORDERS);
  
  if (!newOrdersSheet) {
    SpreadsheetApp.getUi().alert(`❌ ${CONFIG.SHEETS.NEW_ORDERS} sheet not found!`);
    return;
  }

  const startRow = CONFIG.ROWS.START;
  const lastRow = newOrdersSheet.getLastRow();
  const lastCol = newOrdersSheet.getLastColumn();

  if (lastRow < startRow) {
    SpreadsheetApp.getUi().alert(`ℹ️ No data rows in ${CONFIG.SHEETS.NEW_ORDERS}.`);
    return;
  }

  const headers = newOrdersSheet.getRange(CONFIG.ROWS.HEADER, 1, 1, lastCol).getValues()[0];

  // ─── Step 1: Fetch fresh exchange rates ───
  let rates = {};
  try {
    const response = UrlFetchApp.fetch(CONFIG.API.EXCHANGE_RATE_URL, { muteHttpExceptions: true });
    const data = JSON.parse(response.getContentText());
    if (data && data.rates) {
      rates = data.rates;
    } else {
      throw new Error("Invalid API response");
    }
  } catch (e) {
    SpreadsheetApp.getUi().alert("❌ Failed to fetch exchange rates:\n" + e);
    return;
  }

  const currencyColIdx = headers.indexOf(CONFIG.HEADERS.CURRENCY);
  let priceColIdx = headers.indexOf(CONFIG.HEADERS.CURRENCY_PRICE);
  if (priceColIdx === -1) priceColIdx = headers.indexOf(CONFIG.HEADERS.PRICE_ALT);
  const conversionColIdx = headers.indexOf(CONFIG.HEADERS.CONVERSION_RATE);
  let inrPriceColIdx = headers.indexOf(CONFIG.HEADERS.PRICE_INR);

  if (currencyColIdx !== -1 && conversionColIdx !== -1) {
    const numRows = lastRow - startRow + 1;
    const allData = newOrdersSheet.getRange(startRow, 1, numRows, lastCol).getValues();
    const convOut = [];
    const inrOut = [];

    for (let i = 0; i < numRows; i++) {
      const currency = (allData[i][currencyColIdx] || "").toString().trim().toUpperCase();
      const price = priceColIdx !== -1 ? parseFloat(allData[i][priceColIdx]) : NaN;
      let rate = "";

      if (currency === "INR") {
        rate = 1;
      } else if (currency && rates[currency]) {
        rate = 1 / rates[currency];
      }

      convOut.push([rate]);
      if (!isNaN(price) && rate !== "") {
        inrOut.push([price * rate]);
      } else {
        inrOut.push([""]);
      }
    }

    newOrdersSheet.getRange(startRow, conversionColIdx + 1, numRows, 1).setValues(convOut);
    if (inrPriceColIdx !== -1) {
      newOrdersSheet.getRange(startRow, inrPriceColIdx + 1, numRows, 1).setValues(inrOut);
    }
    SpreadsheetApp.flush(); 
  }

  // ─── Step 1b: Recalculate financials ───
  for (let row = startRow; row <= lastRow; row++) {
    calculateFinancials(newOrdersSheet, row, ss, headers);
  }
  SpreadsheetApp.flush();

  // ─── Step 2: Validate all rows ───
  const portalIdColIdx = headers.indexOf(CONFIG.HEADERS.PORTAL_ID);
  const incompleteIds = [];
  const numDataRows = lastRow - startRow + 1;
  const sheetData = newOrdersSheet.getRange(startRow, 1, numDataRows, lastCol).getValues();

  for (let r = 0; r < numDataRows; r++) {
    const rowValues = sheetData[r];
    const portalId = portalIdColIdx !== -1 ? (rowValues[portalIdColIdx] || "").toString().trim() : "";
    if (!portalId) continue;

    let rowComplete = true;
    for (let c = 0; c < headers.length; c++) {
      if (CONFIG.OPTIONAL_FIELDS.includes(headers[c])) continue; 
      const val = (rowValues[c] || "").toString().trim();
      if (val === "") {
        rowComplete = false;
        break;
      }
    }

    if (!rowComplete) {
      incompleteIds.push(portalId);
    }
  }

  // ─── Step 3: Check Incomplete ───
  if (incompleteIds.length > 0) {
    const msg = "⚠️ The following PortalOrderIDs still have empty mandatory fields:\n\n" +
      incompleteIds.join("\n") +
      "\n\nPlease fill all mandatory fields before pushing.";
    SpreadsheetApp.getUi().alert(msg);
    return;
  }

  // ─── Step 4: Copy to All Orders ───
  const allOrdersSheet = ss.getSheetByName(CONFIG.SHEETS.ALL_ORDERS);
  if (!allOrdersSheet) {
    SpreadsheetApp.getUi().alert(`❌ ${CONFIG.SHEETS.ALL_ORDERS} sheet not found!`);
    return;
  }

  const existingIds = new Set();
  const aoLastRow = allOrdersSheet.getLastRow();
  
  if (aoLastRow >= 3 && portalIdColIdx !== -1) {
    const aoHeaders = allOrdersSheet.getRange(CONFIG.ROWS.HEADER, 1, 1, allOrdersSheet.getLastColumn()).getValues()[0];
    const aoPortalCol = aoHeaders.indexOf(CONFIG.HEADERS.PORTAL_ID);
    if (aoPortalCol !== -1) {
      const aoIds = allOrdersSheet.getRange(3, aoPortalCol + 1, aoLastRow - 2, 1).getValues();
      aoIds.forEach((r) => {
        const id = (r[0] || "").toString().trim();
        if (id) existingIds.add(id);
      });
    }
  }

  const freshData = newOrdersSheet.getRange(startRow, 1, numDataRows, lastCol).getValues();
  const imageColIdx = headers.indexOf(CONFIG.HEADERS.IMAGE);

  const rowsToPush = freshData
    .filter((row) => {
      const pid = portalIdColIdx !== -1 ? (row[portalIdColIdx] || "").toString().trim() : "";
      return pid !== "" && !existingIds.has(pid);
    })
    .map(row => {
      if (imageColIdx === -1) return row; 
      const newRow = [...row];
      newRow[imageColIdx] = "";
      return newRow;
    });

  if (rowsToPush.length === 0) {
    SpreadsheetApp.getUi().alert(`ℹ️ No new orders to copy.\n\nAll orders in ${CONFIG.SHEETS.NEW_ORDERS} already exist in ${CONFIG.SHEETS.ALL_ORDERS}.`);
    return;
  }

  const insertAt = aoLastRow + 1;
  const newColCount = headers.length;

  allOrdersSheet.getRange(insertAt, 1, rowsToPush.length, newColCount).setValues(rowsToPush);
  applyImageFormulasToAllOrders(insertAt, rowsToPush.length);

  SpreadsheetApp.getUi().alert(`✅ ${rowsToPush.length} new order(s) copied to ${CONFIG.SHEETS.ALL_ORDERS}!\n\nOriginals kept in ${CONFIG.SHEETS.NEW_ORDERS}.`);
  console.log(`✅ ${rowsToPush.length} new rows copied to ${CONFIG.SHEETS.ALL_ORDERS} (FIFO).`);
}
