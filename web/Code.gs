const TAB = '모바일 업무일지';
const HEADERS = ['요청 ID','업무일자','상신 제목','본문 날짜','보수내용','업무내용 및 슈퍼비젼','기록 시각(KST)','잡스타 상태','잡스타 문서번호'];
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('시설안전점검 및 업무일지')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}
function setup() {
  return locked_(function () { return sheet_().getName(); });
}
function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('JOBSTAR_SPREADSHEET_ID');
  if (!id) throw new Error('JOBSTAR_SPREADSHEET_ID 스크립트 속성을 설정하세요.');
  const book = SpreadsheetApp.openById(id);
  const tab = book.getSheetByName(TAB) || book.insertSheet(TAB);
  if (!tab.getLastRow()) {
    tab.getRange(1,1,1,HEADERS.length).setValues([HEADERS]).setFontWeight('bold')
      .setBackground('#164e49').setFontColor('#ffffff');
    tab.setFrozenRows(1);
    tab.setColumnWidth(3,330);
    tab.setColumnWidths(5,2,250);
  }
  if (JSON.stringify(tab.getRange(1,1,1,HEADERS.length).getValues()[0]) !== JSON.stringify(HEADERS)) {
    throw new Error('모바일 업무일지 탭의 헤더를 확인해 주세요.');
  }
  return tab;
}
function locked_(work) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { const result = work(); SpreadsheetApp.flush(); return result; }
  finally { lock.releaseLock(); }
}
function format_(iso, prefix) {
  const parts = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
  if (!parts || +parts[1] < 1900) throw new Error('업무일자를 확인해 주세요.');
  const [, year, month, day] = parts;
  const date = new Date(Date.UTC(+year,+month-1,+day));
  if (date.toISOString().slice(0,10) !== iso) throw new Error('업무일자를 확인해 주세요.');
  const weekday = '일월화수목금토'[date.getUTCDay()];
  return {title: prefix+'('+year+'.'+month+'.'+day+'('+weekday+')', dateLabel: year+'년'+month+'월'+day+'일'};
}
function saveLog(data) {
  const {id, date, prefix, repair, work} = data;
  if (typeof id !== 'string' || !/^[a-f0-9-]{36}$/i.test(id)) throw new Error('요청 ID가 올바르지 않습니다.');
  if (typeof prefix !== 'string' || !prefix.trim() || prefix.length > 100 ||
      [repair,work].some(value => typeof value !== 'string' || value.length > 10000) ||
      ![repair,work].some(value => value.trim())) throw new Error('제목과 업무 내용을 확인해 주세요.');
  const labels = format_(date, prefix.trim());
  const values = [id,date,labels.title,labels.dateLabel,repair,work];
  return locked_(function () {
    const tab = sheet_();
    const last = tab.getLastRow();
    const match = last > 1 && tab.getRange(2,1,last-1,1).createTextFinder(id).matchEntireCell(true).findNext();
    if (match) {
      if (JSON.stringify(tab.getRange(match.getRow(),1,1,6).getDisplayValues()[0]) !== JSON.stringify(values))
        throw new Error('이 저장 요청은 이미 다른 내용으로 처리되었습니다.');
      return {title: labels.title};
    }
    const row = [...values,Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd HH:mm:ss'),'대기',''];
    if (last === tab.getMaxRows()) tab.insertRowsAfter(last, 100);
    // Store user-entered text literally, including strings beginning with "=".
    const rich = row.map(value => SpreadsheetApp.newRichTextValue().setText(value).build());
    tab.getRange(last+1,1,1,row.length).setNumberFormat('@').setWrap(true).setRichTextValues([rich]);
    return {title: labels.title};
  });
}
