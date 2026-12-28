/**
 * Monthly Sales Dashboard - Google Apps Script
 * Sample project - fictional data
 *
 * Menu "Report":
 *   Refresh             fills missing formulas for new orders and jumps to the latest month
 *   Email PDF           sends the Dashboard sheet as a PDF
 *   Send every month    creates a trigger for the 1st of each month, 08:00
 *   Stop monthly email  removes that trigger
 */
const SETTINGS = {
  recipient: '',            // report address, for example the owner. Empty = your own address
  firstRow: 5,              // first data row on the Data sheet
  subject: 'Monthly sales report'
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Report')
    .addItem('Refresh', 'refreshReport')
    .addItem('Email PDF', 'emailReport')
    .addSeparator()
    .addItem('Send every month', 'createMonthlyTrigger')
    .addItem('Stop monthly email', 'removeMonthlyTrigger')
    .addToUi();
}

/** Completes the calculated columns and selects the newest month that has orders. */
function refreshReport() {
  const ss = SpreadsheetApp.getActive();
  const data = ss.getSheetByName('Data');
  const last = lastOrderRow_(data);
  if (last < SETTINGS.firstRow) throw new Error('The Data sheet has no orders.');
  const count = last - SETTINGS.firstRow + 1;

  // J = revenue, L = cost, M = profit. Only empty cells are filled.
  fillFormula_(data, 10, count, r => `=ROUND(G${r}*H${r}*(1-I${r}),2)`);
  fillFormula_(data, 12, count, r => `=ROUND(G${r}*K${r},2)`);
  fillFormula_(data, 13, count, r => `=J${r}-L${r}`);

  const dates = data.getRange(SETTINGS.firstRow, 2, count, 1).getValues()
    .map(v => v[0]).filter(d => d instanceof Date);
  const newest = new Date(Math.max(...dates.map(d => d.getTime())));
  const months = ss.getSheetByName('Monthly').getRange('A5:A16').getValues().map(v => v[0]);
  const month = months.find(m => m instanceof Date &&
    m.getFullYear() === newest.getFullYear() && m.getMonth() === newest.getMonth());
  if (!month) throw new Error('The newest order is outside the months listed on the Monthly sheet.');
  ss.getSheetByName('Dashboard').getRange('L4').setValue(month);
  SpreadsheetApp.flush();
  ss.toast(count + ' orders, newest month selected.', 'Report refreshed');
}

/** Emails the Dashboard sheet as a one page PDF. */
function emailReport() {
  refreshReport();
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName('Dashboard');
  const month = Utilities.formatDate(sheet.getRange('L4').getValue(), ss.getSpreadsheetTimeZone(), 'MMMM yyyy');
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=pdf&gid=' + sheet.getSheetId() +
    '&size=A4&portrait=true&fitw=true&gridlines=false&sheetnames=false&printtitle=false';
  const pdf = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
    .getBlob().setName('Sales report ' + month + '.pdf');
  const summary = sheet.getRange('B10').getDisplayValue();
  const to = SETTINGS.recipient || Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({ to: to, subject: SETTINGS.subject + ': ' + month,
    body: summary + '\n\nThe full report is attached as a PDF.', attachments: [pdf] });
}

function createMonthlyTrigger() {
  removeMonthlyTrigger();
  ScriptApp.newTrigger('emailReport').timeBased().onMonthDay(1).atHour(8).create();
}

function removeMonthlyTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'emailReport')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function lastOrderRow_(sheet) {
  const ids = sheet.getRange('A1:A' + sheet.getLastRow()).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] !== '') return i + 1;
  return 0;
}

function fillFormula_(sheet, column, count, build) {
  const range = sheet.getRange(SETTINGS.firstRow, column, count, 1);
  const current = range.getFormulas();
  range.getValues().forEach((v, i) => {
    if (current[i][0] === '' && v[0] === '') {
      sheet.getRange(SETTINGS.firstRow + i, column).setFormula(build(SETTINGS.firstRow + i));
    }
  });
}
