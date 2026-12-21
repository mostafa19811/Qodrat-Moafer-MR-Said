// يُلصق في نفس Google Sheet الخاص بموهبة (Extensions > Apps Script) ثم Deploy > New version
// بيانات القدرات تصل في ورقتين مستقلتين: qodrat-register و qodrat-results
const H = {
  'register': ['name','phone','grade','gradeLabel'],
  'results':  ['name','phone','grade','gradeLabel','examId','title','branch','skill','score','total','secs','minutes'],
  'qodrat-register': ['name','phone','grade','gradeLabel'],
  'qodrat-results':  ['name','phone','grade','gradeLabel','examId','title','branch','skill','score','total','secs','minutes']
};
function doPost(e) {
  const p = e.parameter;
  const name = H[p['form-name']] ? p['form-name'] : 'register';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(['time'].concat(H[name])); }
  const row = [Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyy-MM-dd HH:mm:ss')].concat(H[name].map(k => p[k] || ''));
  sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  return ContentService.createTextOutput('ok');
}
