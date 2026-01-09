/**
 * SMART BUILD COMPANY - MANAGEMENT SUITE PRO
 * Final Version: Fixed Invoice Mapping + Restored Expense Exports
 */
const SS = SpreadsheetApp.getActiveSpreadsheet();
const ADMIN_PIN = "1234"; 

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Smart Build Management')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function verifyAccess(pin) {
  return { success: (pin === ADMIN_PIN) };
}

/** EXPENSE LOGIC **/
function getExpenseData() {
  const sheet = SS.getSheetByName("Expenses") || SS.insertSheet("Expenses");
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  values.shift(); 
  return values.map(row => row.map(cell => 
    (cell instanceof Date) ? Utilities.formatDate(cell, Session.getScriptTimeZone(), "yyyy-MM-dd") : cell
  ));
}

function saveExpense(data) {
  const sheet = SS.getSheetByName("Expenses") || SS.insertSheet("Expenses");
  const id = "EXP-" + (1000 + sheet.getLastRow());
  sheet.appendRow([id, data.name, Number(data.amount), data.phone, data.date, data.mode]);
  return "Success: " + id + " saved.";
}

function updateExpense(id, d) {
  const sheet = SS.getSheetByName("Expenses");
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      sheet.getRange(i + 1, 2, 1, 5).setValues([[d.name, Number(d.amount), d.phone, d.date, d.mode]]);
      return "Record Updated";
    }
  }
}

function deleteExpense(id) {
  const sheet = SS.getSheetByName("Expenses");
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) { sheet.deleteRow(i + 1); return "Deleted"; }
  }
}

/** INVOICE LOGIC **/
function saveProforma(data) {
  const sheet = SS.getSheetByName("Invoices") || SS.insertSheet("Invoices");
  const lastRow = sheet.getLastRow();
  let newId = "INV-2026-001";
  if (lastRow > 0) {
    const lastVal = sheet.getRange(lastRow, 1).getValue();
    if (lastVal.toString().includes("INV-2026-")) {
       const lastNum = parseInt(lastVal.split('-')[2]);
       newId = "INV-2026-" + (lastNum + 1).toString().padStart(3, '0');
    }
  }
  sheet.appendRow([newId, data.clientName, data.siteName, JSON.stringify(data.items), data.subtotal, data.vat, data.total, new Date()]);
  return { success: true, id: newId };
}

function updateInvoice(id, data) {
  const sheet = SS.getSheetByName("Invoices");
  const values = sheet.getDataRange().getValues();
  for (let i = 0; i < values.length; i++) {
    if (values[i][0] === id) {
      sheet.getRange(i + 1, 2, 1, 6).setValues([[data.clientName, data.siteName, JSON.stringify(data.items), data.subtotal, data.vat, data.total]]);
      return { success: true };
    }
  }
  return { success: false };
}

function getInvoiceData() {
  const sheet = SS.getSheetByName("Invoices") || SS.insertSheet("Invoices");
  const values = sheet.getDataRange().getValues();
  if (values.length < 1) return [];
  return values.map(row => {
    row[7] = (row[7] instanceof Date) ? Utilities.formatDate(row[7], Session.getScriptTimeZone(), "yyyy-MM-dd") : row[7];
    return row;
  });
}

function getMonthlySummaryData() {
  const expenses = getExpenseData();
  const invoices = getInvoiceData();
  const summary = {};
  expenses.forEach(r => {
    const month = r[4].substring(0, 7); 
    if (!summary[month]) summary[month] = { expense: 0, invoice: 0 };
    summary[month].expense += Number(r[2]);
  });
  invoices.forEach(r => {
    const dateStr = r[7] ? r[7].toString() : "";
    const month = dateStr.substring(0, 7);
    if (month) {
      if (!summary[month]) summary[month] = { expense: 0, invoice: 0 };
      const total = Number(String(r[6]).replace(/,/g, ''));
      summary[month].invoice += total;
    }
  });
  return summary;
}
