// Paste into a new project at script.google.com, then run setup() once
function setup() {
  const form = FormApp.create('Leave Request');
  form.addTextItem().setTitle('Name').setRequired(true);
  form.addTextItem().setTitle('Email').setRequired(true)
      .setValidation(FormApp.createTextValidation().requireTextIsEmail().build());
  form.addListItem().setTitle('Department').setChoiceValues(['IT', 'HR', 'Sales']).setRequired(true);
  form.addListItem().setTitle('Leave type').setChoiceValues(['Vacation', 'Sick', 'Other']).setRequired(true);
  form.addDateItem().setTitle('Start date').setRequired(true);
  form.addDateItem().setTitle('End date').setRequired(true);
  form.addParagraphTextItem().setTitle('Reason');

  const ss = SpreadsheetApp.create('Leave Requests');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();
  const sheet = SpreadsheetApp.openById(ss.getId()).getSheets()
      .filter(s => s.getFormUrl())[0];
  const col = sheet.getLastColumn() + 1;
  sheet.getRange(1, col).setValue('Status');
  sheet.getRange(2, col, 200).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['Pending', 'Approved', 'Rejected']).build());

  ScriptApp.newTrigger('notify').forSpreadsheet(ss).onEdit().create();
  Logger.log('Form: ' + form.getPublishedUrl());
  Logger.log('Sheet: ' + ss.getUrl());
}

// Emails the employee when the status is set to Approved or Rejected
function notify(e) {
  const sheet = e.range.getSheet();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const status = e.value;
  if (e.range.getRow() < 2 || headers[e.range.getColumn() - 1] !== 'Status') return;
  if (status !== 'Approved' && status !== 'Rejected') return;
  const email = sheet.getRange(e.range.getRow(), headers.indexOf('Email') + 1).getValue();
  MailApp.sendEmail(email, 'Your leave request', 'Your request was ' + status.toLowerCase() + '.');
}
