// ============================================================
// UpRace Budget Tracker — Google Apps Script Backend
// Deploy as Web App: Execute as "Me", Access "Anyone"
// ============================================================

const SHEET_NAME_EXPENSES = "Expenses";
const SHEET_NAME_BUDGET = "BudgetPlan";
const SHEET_NAME_VENDORS = "Vendors";
const SHEET_NAME_SPRINT = "SprintBudget";

function doGet(e) {
  const action = e.parameter.action;
  const sheet = getOrCreateSheets();
  
  let result;
  if (action === "getAll") {
    result = {
      expenses: getSheetData(sheet.expenses),
      budget: getSheetData(sheet.budget),
      vendors: getSheetData(sheet.vendors),
      sprint: getSheetData(sheet.sprint),
    };
  } else if (action === "getExpenses") {
    result = getSheetData(sheet.expenses);
  } else if (action === "getBudget") {
    result = getSheetData(sheet.budget);
  } else {
    result = { error: "Unknown action" };
  }
  
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const action = data.action;
  const sheet = getOrCreateSheets();
  
  let result;
  if (action === "addExpense") {
    result = appendRow(sheet.expenses, data.row);
  } else if (action === "updateExpense") {
    result = updateRow(sheet.expenses, data.id, data.row);
  } else if (action === "deleteExpense") {
    result = deleteRow(sheet.expenses, data.id);
  } else if (action === "saveBudget") {
    result = saveAllRows(sheet.budget, data.rows);
  } else if (action === "saveVendor") {
    result = appendRow(sheet.vendors, data.row);
  } else if (action === "saveSprintNote") {
    result = updateRow(sheet.sprint, data.id, data.row);
  } else {
    result = { error: "Unknown action" };
  }
  
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  function getOrCreate(name, headers) {
    let s = ss.getSheetByName(name);
    if (!s) {
      s = ss.insertSheet(name);
      s.appendRow(headers);
      s.getRange(1, 1, 1, headers.length).setFontWeight("bold")
        .setBackground("#1E3A5F").setFontColor("#FFFFFF");
    }
    return s;
  }
  
  return {
    expenses: getOrCreate(SHEET_NAME_EXPENSES, [
      "ID","Sprint","Category","Date","Description","Vendor","Type","Qty","UnitPrice","Total","Owner","Status","Notes"
    ]),
    budget: getOrCreate(SHEET_NAME_BUDGET, [
      "Category","Total","Q1","Q2","Q3","Notes"
    ]),
    vendors: getOrCreate(SHEET_NAME_VENDORS, [
      "ID","Vendor","ServiceType","ContractFrom","ContractTo","Value","Payment","Frequency","Owner","Status","Notes"
    ]),
    sprint: getOrCreate(SHEET_NAME_SPRINT, [
      "Sprint","Period","PlannedBudget","SprintGoal","Notes"
    ]),
  };
}

function getSheetData(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1).map((row, i) => {
    const obj = { _rowIndex: i + 2 };
    headers.forEach((h, j) => { obj[h] = row[j]; });
    return obj;
  });
}

function appendRow(sheet, row) {
  const id = Utilities.getUuid();
  const rowData = [id, ...Object.values(row)];
  sheet.appendRow(rowData);
  return { success: true, id };
}

function updateRow(sheet, id, newData) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      const row = sheet.getRange(i + 1, 1, 1, sheet.getLastColumn());
      const values = row.getValues()[0];
      Object.entries(newData).forEach(([key, val]) => {
        const colIdx = data[0].indexOf(key);
        if (colIdx >= 0) values[colIdx] = val;
      });
      row.setValues([values]);
      return { success: true };
    }
  }
  return { error: "Row not found" };
}

function deleteRow(sheet, id) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { error: "Row not found" };
}

function saveAllRows(sheet, rows) {
  sheet.clearContents();
  const headers = ["Category","Total","Q1","Q2","Q3","Notes"];
  sheet.appendRow(headers);
  rows.forEach(r => sheet.appendRow([r.category, r.total, r.q1, r.q2, r.q3, r.notes]));
  return { success: true };
}
