const SHEET_NAME = 'Log';

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['Tarikh Rekod','Masa Rekod','Aktiviti','Tarikh Aktiviti','Masa Aktiviti','Penerangan','Catatan']);
  }
  return sh;
}

function doGet(e) {
  const p = (e && e.parameter) ? e.parameter : {};
  const action = p.action || 'list';
  let result;

  try {
    const sh = getSheet_();
    if (action === 'save') {
      if (!p.activity || !p.date || !p.time || !p.description) {
        throw new Error('Sila lengkapkan maklumat wajib.');
      }
      const now = new Date();
      sh.appendRow([now, now, p.activity, p.date, p.time, p.description, p.remark || '']);
      result = {success:true};
    } else if (action === 'delete') {
      const row = Number(p.row);
      if (!Number.isInteger(row) || row < 2 || row > sh.getLastRow()) {
        throw new Error('Nombor rekod tidak sah.');
      }
      sh.deleteRow(row);
      result = {success:true};
    } else {
      const values = sh.getDataRange().getValues();
      result = values.length <= 1 ? [] : values.slice(1).map((r, i) => ({
        row: i + 2,
        recordedAt: format_(r[0]),
        recordedTime: format_(r[1]),
        activity: r[2],
        date: r[3],
        time: r[4],
        description: r[5],
        remark: r[6]
      }));
    }
  } catch (err) {
    result = {success:false, error:String(err)};
  }

  const callback = p.callback;
  const output = callback
    ? callback + '(' + JSON.stringify(result).replace(/</g, '\\u003c') + ');'
    : JSON.stringify(result);
  return ContentService.createTextOutput(output)
    .setMimeType(callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}

function format_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  }
  return v;
}
