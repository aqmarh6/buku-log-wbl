const SHEET_NAME = 'Log';
function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) sh.appendRow(['Tarikh Rekod','Masa Rekod','Aktiviti','Tarikh Aktiviti','Masa Aktiviti','Penerangan','Catatan']);
  return sh;
}
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = getSheet_();
    sh.appendRow([new Date(), new Date(), d.activity || '', d.date || '', d.time || '', d.description || '', d.remark || '']);
    return json_({success:true});
  } catch (err) {
    return json_({success:false,error:String(err)});
  }
}
function doGet(e) {
  const sh = getSheet_();
  const values = sh.getDataRange().getValues();
  if (values.length <= 1) return json_([]);
  const rows = values.slice(1).map(r => ({
    recordedAt: format_(r[0]), recordedTime: format_(r[1]),
    activity: r[2], date: r[3], time: r[4], description: r[5], remark: r[6]
  }));
  return json_(rows);
}
function format_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  return v;
}
function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}