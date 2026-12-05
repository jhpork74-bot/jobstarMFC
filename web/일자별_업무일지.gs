const DAILY_TAB = '일자별 업무일지';
const DAILY_COLUMNS = ['업무일자','상신 제목','본문 날짜','보수내용','업무내용 및 슈퍼비젼','버전','잡스타 문서번호','입력한 버전','새 기안 연결 대기','저장 처리 ID','잡스타 처리 상태','처리 키'];

function dailyTable_() {
  const source = sheet_();
  const book = source.getParent();
  const tab = book.getSheetByName(DAILY_TAB) || book.insertSheet(DAILY_TAB);
  if (!tab.getLastRow()) {
    tab.getRange(1,1,1,DAILY_COLUMNS.length).setValues([DAILY_COLUMNS]);
    tab.setFrozenRows(1);
  }
  if (tab.getRange(1,11).getDisplayValue()==='')
    tab.getRange(1,11,1,2).setValues([DAILY_COLUMNS.slice(10)]);
  return {tab,source};
}
function dailyReadRows_(tab, width) {
  const count = tab.getLastRow()-1;
  return count > 0 ? tab.getRange(2,1,count,width).getDisplayValues() : [];
}
function dailyWrite_(tab, index, row) {
  if (index > tab.getMaxRows()) tab.insertRowsAfter(tab.getMaxRows(), 100);
  const rich = row.map(value => SpreadsheetApp.newRichTextValue().setText(String(value)).build());
  tab.getRange(index,1,1,row.length).setNumberFormat('@').setRichTextValues([rich]);
}
function dailyJoin_(previous, added) {
  const text = added.trim();
  return text ? [previous,text].filter(Boolean).join('\n\n') : previous;
}
function dailyImport_({tab,source}) {
  const known = new Set(dailyReadRows_(tab,12).map(row=>row[0]));
  const missing = new Map();
  for (const row of dailyReadRows_(source,9)) {
    const [,date,title,label,repair,work,,state,doc] = row;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || known.has(date)) continue;
    if (!missing.has(date)) missing.set(date,{values:[date,title,label,'','','1','','','','[]'],docs:new Set(),states:new Set()});
    const entry = missing.get(date);
    entry.values[3] = dailyJoin_(entry.values[3],repair);
    entry.values[4] = dailyJoin_(entry.values[4],work);
    if (doc) entry.docs.add(doc);
    if (state) entry.states.add(state);
  }
  for (const {values,docs,states} of missing.values()) {
    if (docs.size === 1) values[6] = [...docs][0];
    if (docs.size > 1) values[8] = 'legacy-conflict';
    values[10] = states.has('상신 완료') ? '상신 완료' :
      [...states].some(state=>state.includes('진행 중') || state==='결과 확인 필요') ? '결과 확인 필요' : '';
    values[11] = '';
    dailyWrite_(tab,tab.getLastRow()+1,values);
  }
}
function dailyFind_(tab,date) {
  const rows = dailyReadRows_(tab,12);
  const index = rows.findIndex(row=>row[0]===date);
  return {index:index<0?tab.getLastRow()+1:index+2,row:index<0?null:rows[index]};
}
function dailyPublic_(row) {
  return row ? {title:row[1],repair:row[3],work:row[4],revision:Number(row[5])} : null;
}
function getDailyLog(date) {
  format_(date,'업무일지');
  return locked_(function () {
    const tables=dailyTable_();
    dailyImport_(tables);
    return dailyPublic_(dailyFind_(tables.tab,date).row);
  });
}
function saveDailyLog(data) {
  if (!data || !/^[a-f0-9-]{36}$/i.test(data.id) ||
      !['append','replace'].includes(data.mode) ||
      [data.prefix,data.repair,data.work].some(value=>typeof value!=='string') ||
      !data.prefix.trim() || data.prefix.length>100 ||
      [data.repair,data.work].some(value=>value.length>45000))
    throw new Error('업무일지 입력값을 확인해 주세요.');
  if (data.mode==='append' && !data.repair.trim() && !data.work.trim())
    throw new Error('추가할 내용을 입력해 주세요.');
  const labels = format_(data.date,data.prefix.trim());
  if (labels.title.length>100) throw new Error('제목이 100자를 넘습니다. 제목 앞부분을 줄여 주세요.');
  return locked_(function () {
    const tables=dailyTable_();
    dailyImport_(tables);
    const {index,row}=dailyFind_(tables.tab,data.date);
    const next=row || [data.date,labels.title,labels.dateLabel,'','','0','','','','[]','',''];
    const ids=JSON.parse(next[9] || '[]');
    if (ids.includes(data.id)) return dailyPublic_(next);
    if (data.mode==='replace' && Number(next[5])!==data.expected)
      throw new Error('다른 곳에서 먼저 수정했습니다. 기존 내용을 다시 불러온 뒤 수정해 주세요.');
    const title=data.mode==='append' && row ? row[1] : labels.title;
    const repair=data.mode==='append' ? dailyJoin_(next[3],data.repair) : data.repair.trim();
    const work=data.mode==='append' ? dailyJoin_(next[4],data.work) : data.work.trim();
    if ([repair,work].some(value=>value.length>45000))
      throw new Error('이 날짜의 본문이 너무 깁니다. 기존 내용을 불러와 정리해 주세요.');
    if (!repair && !work) throw new Error('보수내용이나 업무내용을 하나 이상 입력해 주세요.');
    if (title!==next[1] || repair!==next[3] || work!==next[4]) next[5]=String(Number(next[5])+1);
    next[1]=title; next[3]=repair; next[4]=work;
    if (ids.length>=1200) throw new Error('이 날짜의 저장 기록 한도에 도달했습니다.');
    ids.push(data.id); next[9]=JSON.stringify(ids);
    dailyWrite_(tables.tab,index,next);
    return dailyPublic_(next);
  });
}
function dailyPc_(request) {
  const tables=dailyTable_();
  dailyImport_(tables);
  const tab=tables.tab;
  if (request.action==='dailyNext') {
    const skipped=Array.isArray(request.skip) ? request.skip.slice(0,500) : [];
    const rows=dailyReadRows_(tab,12).filter(row=>row[5]!==row[7] && !skipped.includes(row[0]) &&
      !['상신 완료','결과 확인 필요','저장 진행 중','상신 진행 중'].includes(row[10]));
    const row=rows.find(row=>!row[8] || row[6]) || rows[0];
    return {ok:true,daily:row?row.slice(0,9):null};
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(request.date) ||
      !/^[a-f0-9-]{36}$/i.test(request.token)) return {ok:false,code:'BAD_STATUS'};
  const {index,row}=dailyFind_(tab,request.date);
  if (request.action==='dailyGet') return {ok:true,daily:row?row.slice(0,11):null};
  if (!row) return {ok:false,code:'ROW_CHANGED'};
  if (request.action==='dailyBegin') {
    if (!row[6] || row[6]!==request.docNo || row[5]!==request.revision || row[7]!==request.revision ||
        !['','저장 완료'].includes(row[10]) || !['save','submit'].includes(request.operation))
      return {ok:false,code:'ROW_CHANGED'};
    if (request.operation==='submit' && row[10]!=='저장 완료')
      return {ok:false,code:'SAVE_FIRST'};
    row[10]=request.operation==='save'?'저장 진행 중':'상신 진행 중';
    row[11]=request.token;
  } else if (request.action==='dailyEnd') {
    if (row[11]!==request.token || row[6]!==request.docNo || !['저장 진행 중','상신 진행 중'].includes(row[10]))
      return {ok:false,code:'ROW_CHANGED'};
    row[10]=request.success===true ? (row[10]==='저장 진행 중'?'저장 완료':'상신 완료') : '결과 확인 필요';
    row[11]='';
  } else if (request.action==='dailyClaim') {
    if (row[6] || row[8] || row[5]!==request.revision) return {ok:false,code:'ROW_CHANGED'};
    row[8]=request.token;
  } else if (request.action==='dailyBind') {
    if (row[6] || row[8]!==request.token || !/^\d{1,30}$/.test(request.docNo))
      return {ok:false,code:'ROW_CHANGED'};
    const existing=dailyReadRows_(tab,12).some(other=>other[0]!==row[0] && other[6]===request.docNo);
    if (existing) return {ok:false,code:'ROW_CHANGED'};
    row[6]=request.docNo; row[8]='';
  } else {
    if (!row[6] || row[6]!==request.docNo || row[5]!==request.revision ||
        !['','저장 완료'].includes(row[10]))
      return {ok:false,code:'ROW_CHANGED'};
    if (row[7]!==request.revision && row[10]==='저장 완료') row[10]='';
    row[7]=request.revision;
  }
  dailyWrite_(tab,index,row);
  return {ok:true};
}
