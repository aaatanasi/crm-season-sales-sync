function syncCloseSeasonSales() {
  // ===== CONFIG =====
  const API_KEY = PropertiesService.getScriptProperties().getProperty('CLOSE_API_KEY');
  if (!API_KEY) {
    throw new Error('Missing CLOSE_API_KEY in Script Properties.');
  }

  const MATRIX_SHEET_NAME = 'FW26';
  const SUMMARY_SHEET_NAME = 'FW26 Summary';
  const TARGET_SEASON = 'FW26';

  const BRAND_FIELD = 'custom.cf_AfBZ9Y5wjPHvjLvx7ikci20vrEYruLSg1jfw5FnW2UN';
  const SEASON_FIELD = 'custom.cf_OUJ89BsjQsA08W1mzdjkiuuTGnYnEXj5pVHjAXGE8lp';

  const PAGE_SIZE = 200;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const matrixSheet = getOrCreateSheet_(ss, MATRIX_SHEET_NAME);
  const summarySheet = getOrCreateSheet_(ss, SUMMARY_SHEET_NAME);

  // ===== FETCH ALL OPPORTUNITIES =====
  let allOpps = [];
  let skip = 0;

  while (true) {
    const url =
      'https://api.close.com/api/v1/opportunity/' +
      '?_limit=' + PAGE_SIZE +
      '&_skip=' + skip;

    const response = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: {
        Authorization: 'Basic ' + Utilities.base64Encode(API_KEY + ':')
      },
      muteHttpExceptions: true
    });

    const code = response.getResponseCode();
    const text = response.getContentText();

    if (code < 200 || code >= 300) {
      throw new Error('Close API error (' + code + '): ' + text);
    }

    const json = JSON.parse(text);
    const data = json.data || [];
    allOpps = allOpps.concat(data);

    if (data.length < PAGE_SIZE) {
      break;
    }

    skip += PAGE_SIZE;
  }

  // ===== FILTER TO TARGET SEASON =====
  const seasonOpps = allOpps.filter(opp => {
    const seasons = opp[SEASON_FIELD];
    return Array.isArray(seasons) && seasons.includes(TARGET_SEASON);
  });

  const wonOpps = seasonOpps.filter(opp => opp.status_type === 'won');
  const activeOpps = seasonOpps.filter(opp => opp.status_type === 'active');

  const wonOppCount = wonOpps.length;
  const activeOppCount = activeOpps.length;

  // ===== AGGREGATE WON OPPS FOR MATRIX + SUMMARY =====
  const clientMap = {};
  const brandTotals = {};
  const clientTotals = {};
  const activeBrandsSet = new Set();

  wonOpps.forEach(opp => {
    const leadId = opp.lead_id;
    const clientName = opp.lead_name || 'Unknown Client';
    const brand = opp[BRAND_FIELD];
    const rawValue = Number(opp.value || 0);
    const value = rawValue / 100; // Close stores cents

    if (!leadId || !brand || value <= 0) return;

    activeBrandsSet.add(brand);

    if (!clientMap[leadId]) {
      clientMap[leadId] = {
        clientName: clientName,
        brands: {}
      };
    }

    if (!clientMap[leadId].brands[brand]) {
      clientMap[leadId].brands[brand] = 0;
    }

    clientMap[leadId].brands[brand] += value;
    brandTotals[brand] = (brandTotals[brand] || 0) + value;
    clientTotals[clientName] = (clientTotals[clientName] || 0) + value;
  });

  // ===== SORT ACTIVE BRANDS BY TOTAL SALES DESC =====
  const activeBrands = Array.from(activeBrandsSet).sort((a, b) => {
    return (brandTotals[b] || 0) - (brandTotals[a] || 0);
  });

  // ===== BUILD MATRIX DATA =====
  const matrixHeader = ['Client / Store'].concat(activeBrands, ['Total']);

  const matrixRows = Object.values(clientMap)
    .map(client => {
      const row = [client.clientName];
      let rowTotal = 0;

      activeBrands.forEach(brand => {
        const amount = client.brands[brand] || 0;
        row.push(amount);
        rowTotal += amount;
      });

      row.push(rowTotal);
      return row;
    })
    .sort((a, b) => b[b.length - 1] - a[a.length - 1]);

  // ===== WRITE MATRIX SHEET =====
  matrixSheet.clearContents();
  matrixSheet.clearFormats();

  if (matrixRows.length === 0) {
    matrixSheet.getRange(1, 1).setValue('No won opportunities found for ' + TARGET_SEASON);
  } else {
    const matrixData = [matrixHeader].concat(matrixRows);
    matrixSheet.getRange(1, 1, matrixData.length, matrixData[0].length).setValues(matrixData);
    formatMatrixSheet_(matrixSheet, matrixData.length, matrixData[0].length);
  }

  // ===== BUILD SUMMARY DATA =====
  const brandSummaryRows = Object.keys(brandTotals)
    .map(brand => [brand, brandTotals[brand]])
    .sort((a, b) => b[1] - a[1]);

  const clientSummaryRows = Object.keys(clientTotals)
    .map(client => [client, clientTotals[client]])
    .sort((a, b) => b[1] - a[1]);

  const grandTotal = wonOpps.reduce((sum, opp) => {
    return sum + (Number(opp.value || 0) / 100);
  }, 0);

  // ===== WRITE SUMMARY SHEET =====
  summarySheet.clearContents();
  summarySheet.clearFormats();

  let currentRow = 1;

  summarySheet.getRange(currentRow, 1).setValue(TARGET_SEASON + ' Sales Summary');
  summarySheet.getRange(currentRow, 1).setFontWeight('bold').setFontSize(14);
  currentRow += 2;

  summarySheet.getRange(currentRow, 1, 3, 2).setValues([
    ['Grand Total', grandTotal],
    ['Won Opportunities Count', wonOppCount],
    ['Open / Active Opportunities', activeOppCount]
  ]);

  summarySheet.getRange(currentRow, 1, 3, 1).setFontWeight('bold');
  summarySheet.getRange(currentRow, 2).setNumberFormat('$#,##0.00');
  summarySheet.getRange(currentRow + 1, 2).setNumberFormat('0');
  summarySheet.getRange(currentRow + 2, 2).setNumberFormat('0');
  currentRow += 5;

  // ===== BRAND TOTALS SECTION =====
  summarySheet.getRange(currentRow, 1, 1, 2).setValues([['Brand', 'Total Sales']]);
  summarySheet.getRange(currentRow, 1, 1, 2).setFontWeight('bold');
  currentRow += 1;

  if (brandSummaryRows.length > 0) {
    summarySheet.getRange(currentRow, 1, brandSummaryRows.length, 2).setValues(brandSummaryRows);
    summarySheet.getRange(currentRow, 2, brandSummaryRows.length, 1).setNumberFormat('$#,##0.00');
    highlightTop5_(summarySheet, currentRow, 1, 2, brandSummaryRows.length);
    currentRow += brandSummaryRows.length + 2;
  } else {
    summarySheet.getRange(currentRow, 1).setValue('No brand sales yet.');
    currentRow += 3;
  }

  // ===== CLIENT TOTALS SECTION =====
  summarySheet.getRange(currentRow, 1, 1, 2).setValues([['Client / Store', 'Total Sales']]);
  summarySheet.getRange(currentRow, 1, 1, 2).setFontWeight('bold');
  currentRow += 1;

  if (clientSummaryRows.length > 0) {
    summarySheet.getRange(currentRow, 1, clientSummaryRows.length, 2).setValues(clientSummaryRows);
    summarySheet.getRange(currentRow, 2, clientSummaryRows.length, 1).setNumberFormat('$#,##0.00');
    highlightTop5_(summarySheet, currentRow, 1, 2, clientSummaryRows.length);
  } else {
    summarySheet.getRange(currentRow, 1).setValue('No client sales yet.');
  }

  formatSummarySheet_(summarySheet);
  SpreadsheetApp.flush();
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function formatMatrixSheet_(sheet, numRows, numCols) {
  if (numRows < 1 || numCols < 1) return;

  const headerRange = sheet.getRange(1, 1, 1, numCols);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#d9ead3');

  if (numRows > 1 && numCols > 1) {
    sheet.getRange(2, 2, numRows - 1, numCols - 1).setNumberFormat('$#,##0.00');
  }

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);
  sheet.autoResizeColumns(1, numCols);
}

function formatSummarySheet_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  if (lastRow > 0 && lastCol > 0) {
    sheet.autoResizeColumns(1, lastCol);
  }
}

function highlightTop5_(sheet, startRow, startCol, valueCol, totalRows) {
  if (totalRows <= 0) return;

  const count = Math.min(5, totalRows);
  sheet.getRange(startRow, startCol, count, 2)
    .setBackground('#b6d7a8')
    .setFontWeight('bold');
}

function create15MinuteTrigger() {
  const functionName = 'syncCloseSeasonSales';
  const existing = ScriptApp.getProjectTriggers();

  const alreadyExists = existing.some(trigger => trigger.getHandlerFunction() === functionName);
  if (alreadyExists) return;

  ScriptApp.newTrigger(functionName)
    .timeBased()
    .everyMinutes(15)
    .create();
}

function deleteSyncTriggers() {
  const functionName = 'syncCloseSeasonSales';

  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === functionName) {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}
