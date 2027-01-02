const SHEET_NAME = '投稿テンプレート';
const HEADERS = ['id','menu','title','body','link','linkPlace','sns','tool','state','media','pitch','voiceStyle','updatedAt','instruction'];

function doPost(e) {
  const data = JSON.parse(e.postData.contents || '{}');
  const sheet = getSheet_();
  if (data.action === 'save' || data.action === 'hand') {
    upsert_(sheet, data.draft || {}, data.instruction || '');
  }
  if (data.action === 'delete') {
    deleteIds_(sheet, data.ids || []);
  }
  return ContentService.createTextOutput(JSON.stringify({ok:true}))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
  return sheet;
}

function row_(d, instruction) {
  return [d.id||'',d.menu||'',d.title||'',d.body||'',d.link||'',d.linkPlace||'',
    (d.sns||[]).join(','),d.tool||'',d.state||'',d.media||'',d.pitch||'',
    d.voiceStyle||'',d.updatedAt||new Date().toISOString(),instruction||''];
}

function upsert_(sheet, d, instruction) {
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === d.id) {
      sheet.getRange(i + 1, 1, 1, HEADERS.length).setValues([row_(d, instruction)]);
      return;
    }
  }
  sheet.appendRow(row_(d, instruction));
}

function deleteIds_(sheet, ids) {
  const values = sheet.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (ids.includes(values[i][0])) sheet.deleteRow(i + 1);
  }
}
