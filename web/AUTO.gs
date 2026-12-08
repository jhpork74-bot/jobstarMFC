// 이전 일지(업무일지 ID가 빈 행)를 넘겨받을 웹앱 로그인 ID를 입력하세요.
const WORKLOG_LEGACY_OWNER = '';

function legacyWorklogOwner_() {
  const configured=WORKLOG_LEGACY_OWNER.trim();
  const stored=PropertiesService.getScriptProperties().getProperty('WORKLOG_LEGACY_OWNER');
  const id=worklogId_(stored===null?configured:stored);
  return id ? worklogAccount_(id)?.owner || id : '';
}
function editorWorklogEmail_() { return Session.getActiveUser().getEmail(); }
function requireWorklogSetupEditor_() {
  const editor=editorWorklogEmail_();
  if (!editor || editor!==Session.getEffectiveUser().getEmail())
    throw new Error('Apps Script 편집기에서 관리자 계정으로 AUTO를 실행하세요.');
}
function registerWorklogAccounts() {
  requireWorklogSetupEditor_();
  const result=locked_(provisionWorklogAccounts_);
  console.log(result);
  return result;
}
function AUTO() {
  requireWorklogSetupEditor_();
  const report=locked_(function () {
    const book=worklogBook_();
    const tab=setupWorklogDailySheet_(book);
    setupWorklogTitleSheet_(book);
    const accounts=provisionWorklogAccounts_();
    const owner=legacyWorklogOwner_();
    const mobile=book.getSheetByName(LEGACY_MOBILE_TAB);
    const input=book.getSheetByName('입력데이터');
    const duplicateResult=updateWorklogDuplicates_(tab,owner);
    const pending=[];
    const imported=mergeMobileWorklog_(tab,mobile,owner,pending);
    SpreadsheetApp.flush();
    if (mobile && !pending.length) book.deleteSheet(mobile);
    if (input) book.deleteSheet(input);
    const transfers=processWorklogTransfers_(tab,worklogAccounts_(),owner,editorWorklogEmail_());
    sortWorklogDailySheet_(tab);
    const message=accounts+' · 중복 통합 '+duplicateResult.merged+'건'+
      (duplicateResult.skipped.length?' · 중복 확인 필요: '+duplicateResult.skipped.join(', '):'')+' · 자료 이관 '+transfers+'건 · 통합 반영 '+imported+'건 · '+(input?'입력데이터 삭제':'입력데이터 없음')+
      (pending.length?' · 모바일 업무일지 보관 사유: '+pending.join(', '):'');
    console.log(message);
    return message;
  });
  console.log('시트 정리 완료 · 웹앱 배포는 배포 관리에서 직접 진행하세요.');
  return report;
}

function setupWorklogDailySheet_(book) {
  const tab=book.getSheetByName(DAILY_TAB) || book.insertSheet(DAILY_TAB);
  const oldFields=[...DAILY_COLUMNS,'기본 제목','제목 날짜','업무일지 ID','이전 잡스타 문서번호'];
  const fields=[...oldFields.slice(0,10),...oldFields.slice(11)];
  if (tab.getMaxColumns()>=16 && tab.getRange(1,11).getDisplayValue()===oldFields[10]) {
    const current=tab.getRange(1,1,1,16).getDisplayValues()[0];
    if (current.some((value,index)=>value && value!==oldFields[index]))
      throw new Error('기존 K열을 삭제하기 전에 일자별 업무일지 열 제목을 확인하세요.');
    const count=tab.getLastRow()-1;
    if (count>0) {
      const rows=tab.getRange(2,1,count,16).getDisplayValues();
      const props=PropertiesService.getScriptProperties(), staged={};
      rows.forEach((row,index)=>{
        const status=row[10].trim();
        if (status.replace(/\s/g,'')==='상신완료') {
          if (row[6]) tab.getRange(index+2,16).setNumberFormat('@').setValue(row[6]);
          tab.getRange(index+2,7,1,2).clearContent();
          tab.getRange(index+2,12).clearContent();
        } else if (status) {
          staged[worklogStateKey_(row)]=status;
        }
      });
      if (Object.keys(staged).length) props.setProperties(staged);
    }
    SpreadsheetApp.flush();
    tab.deleteColumn(11);
  }
  if (tab.getMaxColumns()<fields.length)
    tab.insertColumnsAfter(tab.getMaxColumns(),fields.length-tab.getMaxColumns());
  const header=tab.getRange(1,1,1,fields.length);
  const existing=header.getDisplayValues()[0];
  const conflict=existing.findIndex((value,index)=>value && value!==fields[index]);
  if (conflict>=0) throw new Error('일자별 업무일지 '+String.fromCharCode(65+conflict)+'열의 기존 제목을 확인해 주세요.');
  if (existing.some((value,index)=>value!==fields[index])) header.setValues([fields]);
  tab.setFrozenRows(1);
  return tab;
}
function setupWorklogTitleSheet_(book) {
  const tab=book.getSheetByName(DAILY_TITLE_TAB) || book.insertSheet(DAILY_TITLE_TAB);
  if (!tab.getLastRow()) tab.getRange('A1:B1').setValues([['ID 또는 항목','기본 제목']]);
}
function setupWorklogAccountSheet_() {
  const book=worklogBook_();
  let tab=book.getSheetByName(WORKLOG_ACCOUNTS_TAB);
  {
    const old=book.getSheetByName('웹앱 계정');
    if (tab && old) throw new Error('부하직원과 웹앱 계정 탭이 모두 있습니다. 계정 정보를 확인해 주세요.');
    if (!tab && old) tab=old.setName(WORKLOG_ACCOUNTS_TAB);
  }
  if (!tab) tab=book.insertSheet(WORKLOG_ACCOUNTS_TAB);
  if (!tab.getLastRow()) {
    tab.getRange(1,1,1,8).setValues([WORKLOG_ACCOUNT_HEADERS]);
    tab.getRange('A:H').setNumberFormat('@');
    tab.setFrozenRows(1);
  }
  const actual=tab.getRange(1,1,1,8).getDisplayValues()[0];
  if ([4,6].some(width=>actual.slice(0,width).every((value,i)=>value===WORKLOG_ACCOUNT_HEADERS[i]) &&
                                  !actual.slice(width).some(Boolean))) {
    tab.getRange(1,1,1,8).setValues([WORKLOG_ACCOUNT_HEADERS]);
  } else if (JSON.stringify(actual)!==JSON.stringify(WORKLOG_ACCOUNT_HEADERS)) {
    throw new Error('부하직원 탭의 1행 제목을 확인해 주세요.');
  }
  const transferHeaders=['받는 직원 ID','이관 시작일','이관 종료일','이관 작업','이관 결과','이관 확인값','전임자 퇴사일','후임자 연결일'];
  const width=8+transferHeaders.length;
  if (tab.getMaxColumns()<width) tab.insertColumnsAfter(tab.getMaxColumns(),width-tab.getMaxColumns());
  const range=tab.getRange(1,9,1,transferHeaders.length);
  const existing=range.getDisplayValues()[0];
  if (existing.some((value,index)=>value && value!==transferHeaders[index]))
    throw new Error('부하직원 I~P열의 기존 제목을 확인해 주세요.');
  if (existing.some((value,index)=>value!==transferHeaders[index])) {
    range.setValues([transferHeaders]);
    tab.getRange('I:L').setNumberFormat('@');
    tab.getRange('O:P').setNumberFormat('@');
  }
  return tab;
}


function planWorklogTransfer_(rows,from,to,start,end,legacy) {
  const owner=row=>worklogId_(row[14]) || (!row[14].trim()?legacy:'');
  const recipientDates=new Set(rows.filter(row=>owner(row)===to).map(row=>row[0]));
  const dateCounts=new Map();
  const candidates=[];
  for (const [i,row] of rows.entries()) {
    const date=row[0];
    if (owner(row)!==from || !dailyDateKey_(date) || (start && date<start) || (end && date>end)) continue;
    dateCounts.set(date,(dateCounts.get(date)||0)+1);
    candidates.push({index:i+2,row});
  }
  const moves=[], conflicts=new Set();
  for (const item of candidates) {
    const row=item.row, date=row[0];
    if (recipientDates.has(date) || dateCounts.get(date)>1 || row[8] || row[11] ||
        row[10].includes('진행 중') || row[10]==='결과 확인 필요') conflicts.add(date);
    else moves.push(item);
  }
  return {moves,conflicts:[...conflicts].sort()};
}

function transferDateKey_(display,raw) {
  return raw instanceof Date ? Utilities.formatDate(raw,'Asia/Seoul','yyyy-MM-dd') : dailyDateKey_(display);
}
function dayBeforeWorklog_(date) {
  const previous=new Date(date+'T00:00:00Z');
  previous.setUTCDate(previous.getUTCDate()-1);
  return previous.toISOString().slice(0,10);
}

function processWorklogTransfers_(daily,staff,legacy,editor) {
  if (staff.getLastRow()<2) return 0;
  const range=staff.getRange(2,1,staff.getLastRow()-1,16);
  const rows=range.getDisplayValues();
  const raw=range.getValues();
  let moved=0;
  for (const [i,staffRow] of rows.entries()) {
    const [rawId,,,,role,storageId,,,targetId,,,action,,expected,departureText,linkedText]=staffRow;
    if (action!=='미리보기' && action!=='이관') continue;
    const rowNumber=i+2;
    const report=(text,fingerprint='')=>staff.getRange(rowNumber,13,1,2).setValues([[text,fingerprint]]);
    const id=worklogId_(rawId), target=worklogId_(targetId);
    const from=worklogId_(storageId)||id;
    const to=target && worklogAccount_(target)?.owner;
    const departure=transferDateKey_(departureText,raw[i][14]);
    const linked=transferDateKey_(linkedText,raw[i][15]);
    if (!id || role==='ID 변경' || !to || from===to || !departure ||
        (!linked && (linkedText || action==='이관'))) {
      report('전임자·후임자 ID와 O열 전임자 퇴사일, P열 후임자 연결일을 확인하세요.');
      continue;
    }
    const linkedDate=linked || Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd');
    if (!linked) staff.getRange(rowNumber,16).setNumberFormat('@').setValue(linkedDate);
    const previousDay=dayBeforeWorklog_(linkedDate);
    const end=departure<previousDay ? departure : previousDay;
    staff.getRange(rowNumber,10,1,2).setNumberFormat('@').setValues([['',end]]);
    const plan=planWorklogTransfer_(dailyReadRows_(daily,16),from,to,'',end,legacy);
    const signature=Utilities.base64EncodeWebSafe(Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      JSON.stringify([from,to,departure,linkedDate,end,plan.moves.map(x=>[x.row[0],x.row[5],x.row[6]]),plan.conflicts]),
      Utilities.Charset.UTF_8));
    const conflicts=plan.conflicts.length ? ' · 보류 '+plan.conflicts.length+'일: '+plan.conflicts.slice(0,20).join(', ') : '';
    if (action==='미리보기') {
      report('이관 가능 '+plan.moves.length+'건'+conflicts,signature);
      continue;
    }
    if (!expected || signature!==expected) {
      report('대상이 바뀌었거나 확인값이 없습니다. 이관 작업을 미리보기로 바꿔 다시 실행하세요.');
      continue;
    }
    for (const item of plan.moves) daily.getRange(item.index,14).setNumberFormat('@').setValue(to);
    SpreadsheetApp.flush();
    moved+=plan.moves.length;
    report('이관 완료 '+plan.moves.length+'건'+conflicts);
    staff.getRange(rowNumber,12).clearContent();
    const resultCell=staff.getRange(rowNumber,13);
    const entry=worklogAccountTime_()+' · '+editor+' · '+id+' → '+target+' · '+plan.moves.length+'건';
    resultCell.setNote([resultCell.getNote(),entry].filter(Boolean).join('\n').slice(-45000));
  }
  return moved;
}

function worklogTransferGrid_(staff) {
  const count=staff.getLastRow()-1;
  if (count<1) return [];
  return staff.getRange(2,1,count,16).getDisplayValues().filter(row=>row[8] && worklogId_(row[0])).map(row=>({
    from:worklogId_(row[0]),to:row[8],end:row[10],action:row[11],result:row[12],ready:Boolean(row[13]),departure:row[14],linked:row[15]
  }));
}

function worklogTransferGrid(token) {
  requireWorklogAdmin_(token);
  return worklogTransferGrid_(worklogAccounts_());
}

function worklogChangeTransfer(token,action,data) {
  return locked_(function () {
    requireWorklogAdmin_(token);
    if (!data || !['create','update','delete'].includes(action)) throw new Error('이관 작업을 확인해 주세요.');
    const staff=worklogAccounts_();
    const count=staff.getLastRow()-1;
    if (count<1) throw new Error('직원 계정을 먼저 등록해 주세요.');
    const rows=staff.getRange(2,1,count,16).getDisplayValues();
    const find=id=>id ? rows.findIndex(row=>worklogId_(row[0])===id) : -1;
    const oldIndex=action==='create'?-1:find(worklogId_(data.previous));
    if (action!=='create' && (oldIndex<0 || !rows[oldIndex][8]))
      throw new Error('선택한 이관 요청을 다시 확인해 주세요.');
    if (action==='delete') {
      staff.getRange(oldIndex+2,9,1,6).clearContent();
      staff.getRange(oldIndex+2,16).clearContent();
      return worklogTransferGrid_(staff);
    }

    const from=worklogId_(data.from), to=worklogId_(data.to);
    const index=find(from), recipient=to && worklogAccount_(to);
    const source=index>=0 ? worklogId_(rows[index][5]) || from : '';
    if (!source || rows[index][4]==='ID 변경' || !recipient || source===recipient.owner)
      throw new Error('전임자 ID와 로그인 가능한 후임자 ID를 확인해 주세요.');
    if (index!==oldIndex && rows[index][8])
      throw new Error('이 전임자에게 이미 이관 요청이 있습니다. 그 요청을 수정해 주세요.');
    const old=rows[index];
    const unchanged=index===oldIndex && old[8]===to;
    const execute=data.stage==='이관';
    if (execute && (!unchanged || !old[13]))
      throw new Error('먼저 미리보기 요청을 등록한 뒤 AUTO를 실행하고 결과를 확인해 주세요.');
    const values=[to,'',execute?old[10]:'',execute?'이관':'미리보기',
      execute?'이관 실행 대기 · '+old[12]:'미리보기 대기',''];
    if (execute) values[5]=old[13];
    staff.getRange(index+2,9,1,6).setNumberFormat('@').setValues([values]);
    if (!unchanged) staff.getRange(index+2,16).setNumberFormat('@').setValue(
      Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd'));
    if (oldIndex>=0 && oldIndex!==index) {
      staff.getRange(oldIndex+2,9,1,6).clearContent();
      staff.getRange(oldIndex+2,16).clearContent();
    }
    return worklogTransferGrid_(staff);
  });
}

// An explicitly configured legacy owner is the only match for blank IDs.
function updateWorklogDuplicates_(tab,legacy) {
  const groups=new Map();
  for (const [index,row] of dailyReadRows_(tab,16).entries()) {
    const owner=worklogId_(row[14]) || (!row[14].trim()?legacy:'');
    if (!owner || !dailyDateKey_(row[0])) continue;
    const key=owner+'|'+row[0];
    const group=groups.get(key)||[];
    group.push({index:index+2,row,owner});
    groups.set(key,group);
  }
  const removals=[], skipped=[];
  let merged=0;
  for (const group of groups.values()) {
    if (group.length<2) continue;
    const rows=group.map(item=>item.row);
    const docs=[...new Set(rows.map(row=>row[6]).filter(Boolean))];
    const former=[...new Set(rows.map(row=>row[15]).filter(Boolean))];
    const blocked=rows.some(row=>row[8] || row[11] || row[10].includes('진행 중') ||
      row[10]==='결과 확인 필요');
    const keep=[...group].sort((a,b)=>Number(Boolean(b.row[14].trim()))-Number(Boolean(a.row[14].trim())) ||
      (Number(b.row[5])||1)-(Number(a.row[5])||1) || b.index-a.index)[0];
    const output=[...keep.row];
    if (blocked || docs.length>1 || former.length>1) { skipped.push(output[0]); continue; }
    const joined=column=>rows.reduce((text,row)=>
      mobileMergeText_(text,row[column]) ?? dailyJoin_(text,row[column]),'');
    const repair=joined(3), work=joined(4);
    if (repair.length>45000 || work.length>45000) { skipped.push(output[0]); continue; }
    let requestIds;
    try {
      const lists=rows.map(row=>JSON.parse(row[9]||'[]'));
      if (lists.some(list=>!Array.isArray(list) || list.some(id=>typeof id!=='string'))) throw new Error();
      requestIds=[...new Set(lists.flat())];
      if (requestIds.length>1200) throw new Error();
    } catch (_) { skipped.push(output[0]); continue; }

    const states=rows.map(row=>row[10]);
    const revision=Math.max(...rows.map(row=>Number(row[5])||1))+1;
    output[3]=repair;
    output[4]=work;
    output[5]=String(revision);
    output[6]=docs[0]||'';
    output[7]='';
    output[9]=JSON.stringify(requestIds);
    output[10]=states.includes('상신 완료')?'상신 완료':states.includes('저장 완료')?'저장 완료':'';
    output[14]=keep.owner;
    output[15]=former[0]||'';
    dailyWrite_(tab,keep.index,output);
    dailyTitleColumns_(tab,keep.index,output);
    SpreadsheetApp.flush();
    for (const item of group) if (item!==keep) removals.push(item.index);
    merged++;
  }
  for (const index of removals.sort((a,b)=>b-a)) tab.deleteRow(index);
  return {merged,skipped:[...new Set(skipped)]};
}

// 웹앱 시작 및 스프레드시트 연결
const LEGACY_MOBILE_TAB = '모바일 업무일지';
const HEADERS = ['요청 ID','업무일자','상신 제목','본문 날짜','보수내용','업무내용 및 슈퍼비젼','기록 시각(KST)','잡스타 상태','잡스타 문서번호'];
function doGet() {
  return HtmlService.createHtmlOutput(WORKLOG_WEB_HTML).setTitle('시설안전점검 및 업무일지 '+WORKLOG_BUILD_ID)
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}
function doPost(event) {
  let reply={ok:false,code:'BAD_ACTION'};
  const body=event?.postData?.contents;
  if (typeof body==='string' && body.length<=4096) {
    try { reply=jobstarPcRequest_(JSON.parse(body)); }
    catch (_) {}
  }
  return ContentService.createTextOutput(JSON.stringify(reply)).setMimeType(ContentService.MimeType.JSON);
}
function worklogBook_() {
  const id=PropertiesService.getScriptProperties().getProperty('JOBSTAR_SPREADSHEET_ID');
  if (!id) throw new Error('JOBSTAR_SPREADSHEET_ID 스크립트 속성을 설정하세요.');
  return SpreadsheetApp.openById(id);
}
function locked_(work) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000))
    throw Object.assign(new Error('다른 작업이 진행 중입니다. 잠시 뒤 다시 시도해 주세요.'),{code:'DAILY_BUSY'});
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

// PC에서 ID·날짜로 조회
const WORKLOG_APP_VERSION='1.0.1';
const WORKLOG_BUILD_ID='1.0.1-r16-4F8AC1';
const WORKLOG_PC_PROTOCOL='jobstar-session-date-v2';
const WORKLOG_PC_ACTIONS=['dailyCheck','dailyResetDraft','dailyNext','dailyGet','dailyClaim','dailyBind','dailyAck','dailyBegin','dailyEnd'];

function jobstarPcRequest_(request) {
  if (request?.action==='buildInfo') return {ok:true,buildId:WORKLOG_BUILD_ID};
  let stage='ACCOUNT';
  try {
    if (!request || !WORKLOG_PC_ACTIONS.includes(request.action)) return {ok:false,code:'BAD_ACTION'};
    if (request.protocol!==undefined && request.protocol!==WORKLOG_PC_PROTOCOL)
      return {ok:false,code:'PC_PROTOCOL_MISMATCH'};
    const props=PropertiesService.getScriptProperties();
    const account=worklogSession_(request.session);
    const pairing=request.action==='dailyCheck' && request.pairing===true;
    if (!account || account.passwordChange || (pairing ? !account.admin : !worklogPcMaster_(account.id)))
      return {ok:false,code:'ACCOUNT_MISMATCH'};
    const owner=account.id;
    const key=worklogConnectionKey_(props);
    if ((pairing || request.connectionKey!==undefined) &&
        (!key || !worklogEqual_(key,request.connectionKey)))
      return {ok:false,code:'CONNECTION_KEY_MISMATCH'};
    if (request.appVersion!==undefined && request.appVersion!==WORKLOG_APP_VERSION)
      return {ok:false,code:'APP_VERSION_MISMATCH',appVersion:WORKLOG_APP_VERSION,buildId:WORKLOG_BUILD_ID};
    if (request.buildId!==undefined && request.buildId!==WORKLOG_BUILD_ID)
      return {ok:false,code:'APP_BUILD_MISMATCH',appVersion:WORKLOG_APP_VERSION,buildId:WORKLOG_BUILD_ID};
    stage='SPREADSHEET';
    const id=props.getProperty('JOBSTAR_SPREADSHEET_ID');
    if (!id || (request.spreadsheetId!==undefined && request.spreadsheetId!==id))
      return {ok:false,code:'SPREADSHEET_MISMATCH'};
    stage='DAILY';
    let result;
    if (request.action==='dailyCheck') {
      dailyTable_();
      result={ok:true};
    } else {
      result=locked_(()=>{
        const current=worklogSession_(request.session);
        return current && !current.passwordChange && worklogPcMaster_(current.id)
          ? dailyPc_(request,current.owner) : {ok:false,code:'ACCOUNT_MISMATCH'};
      });
    }
    return {...result,protocol:WORKLOG_PC_PROTOCOL,appVersion:WORKLOG_APP_VERSION,buildId:WORKLOG_BUILD_ID,accountId:owner,spreadsheetVerified:true};
  } catch (error) {
    const action=stage==='DAILY' ? request.action : '';
    console.error('PC 업무일지 오류 ['+stage+(action?' / '+action:'')+']',error?.stack || '알 수 없는 예외');
    const known=['DAILY_TAB_MISSING','DAILY_SCHEMA_MISMATCH','DAILY_BUSY'];
    const code=stage==='DAILY' && known.includes(error?.code)
      ? error.code : 'SCRIPT_ERROR_'+stage+(action?'_'+action:'');
    return {ok:false,code};
  }
}

// 로그인 및 직원 계정 관리
function worklogId_(value) {
  return typeof value==='string' && /^[a-z0-9_.-]{3,40}$/.test(value.trim().toLowerCase())
    ? value.trim().toLowerCase() : '';
}
function validWorklogLoginPassword_(password) {
  return typeof password==='string' && password.length>=2 && password.length<=64;
}
function validWorklogPassword_(password) {
  return validWorklogLoginPassword_(password) && password.length>=10 && !/^\p{Decimal_Number}+$/u.test(password.trim()) && /\S/u.test(password);
}
function worklogPcMaster_(id) {
  const setting=PropertiesService.getScriptProperties().getProperty('WORKLOG_PC_MASTER_ID');
  return id===(setting===null?'master':worklogId_(setting));
}
function worklogHash_(text, secret) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text,secret));
}
function worklogEqual_(a,b) {
  if (typeof a!=='string' || typeof b!=='string' || a.length!==b.length) return false;
  let difference=0;
  for (let i=0;i<a.length;i++) difference|=a.charCodeAt(i)^b.charCodeAt(i);
  return difference===0;
}
function worklogRandom_() {
  return Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');
}
const WORKLOG_ACCOUNTS_TAB='부하직원';
const WORKLOG_RETIRED_ROLES=['삭제됨','퇴사','ID 변경'];
const WORKLOG_ACCOUNT_HEADERS=['ID','비밀번호 입력','솔트','비밀번호 검증값','권한','업무일지 연결 ID','계정 등록일시','계정 종료일시'];

function worklogAccounts_() {
  return worklogBook_().getSheetByName(WORKLOG_ACCOUNTS_TAB);
}
function worklogAccountRows_(tab) {
  const last=tab ? tab.getLastRow() : 0;
  return last>1 ? tab.getRange(2,1,last-1,8).getDisplayValues() : [];
}
function worklogAccount_(id) {
  const matches=worklogAccountRows_(worklogAccounts_()).filter(row=>worklogId_(row[0])===id);
  if (matches.length!==1) return null;
  const [,,salt,hash,role,owner]=matches[0];
  return salt && hash && !WORKLOG_RETIRED_ROLES.includes(role) ? {salt,hash,admin:role==='관리자',owner:worklogId_(owner)||id} : null;
}
function provisionWorklogAccounts_() {
  const tab=setupWorklogAccountSheet_();
  const props=PropertiesService.getScriptProperties();
  const config=props.getProperties();
  const rows=worklogAccountRows_(tab);
  const formulas=rows.length ? tab.getRange(2,1,rows.length,2).getFormulas() : [];
  const accounts=new Map();
  rows.forEach(([rawId,password],index)=>{
    if (!rawId && !password && !rows[index][2] && !rows[index][3]) return;
    const id=worklogId_(rawId);
    if (WORKLOG_RETIRED_ROLES.includes(rows[index][4]) && password) throw new Error('삭제한 계정의 ID는 다시 사용할 수 없습니다.');
    if (formulas[index].some(Boolean) || !id || accounts.has(id) ||
        (password && !validWorklogPassword_(password)))
      throw new Error('웹앱 계정 '+(index+2)+'행의 ID 중복, 수식 또는 비밀번호 정책(10~64자, 숫자만 불가)를 확인하세요.');
    accounts.set(id,index);
  });
  const legacy=Object.entries(config).filter(([key])=>key.startsWith('WORKLOG_USER_'));
  if (legacy.length && !config.WORKLOG_SECRET)
    throw new Error('기존 로그인 검증에 필요한 WORKLOG_SECRET을 확인하세요.');
  const secret=config.WORKLOG_SECRET || worklogRandom_();
  const migrated=[];
  for (const [key,raw] of legacy) {
    const id=worklogId_(key.slice('WORKLOG_USER_'.length));
    const {salt,hash}=JSON.parse(raw);
    if (!id || !salt || !hash) throw new Error('이전 계정 설정에 잘못된 항목이 있습니다.');
    let index=accounts.get(id);
    if (index===undefined) {
      index=rows.length;
      accounts.set(id,index);
      rows.push([id,'','','','','','','']);
    }
    if (!WORKLOG_RETIRED_ROLES.includes(rows[index][4]) && !rows[index][2] && !rows[index][3]) {
      rows[index][2]=salt;
      rows[index][3]=hash;
    }
    migrated.push(key);
  }
  const changed=[];
  for (const [id,index] of accounts) {
    const password=rows[index][1];
    if (!password) continue;
    const salt=worklogRandom_();
    rows[index]=[id,'',salt,worklogHash_(salt+password,secret),rows[index][4],rows[index][5],rows[index][6] || worklogAccountTime_(),rows[index][7]];
    changed.push(id);
  }
  if (!config.WORKLOG_SECRET) props.setProperty('WORKLOG_SECRET',secret);
  if (changed.length || migrated.length) {
    const needed=rows.length+1-tab.getMaxRows();
    if (needed>0) tab.insertRowsAfter(tab.getMaxRows(),needed);
    tab.getRange(2,1,rows.length,8).setNumberFormat('@').setValues(rows);
    SpreadsheetApp.flush();
    for (const id of changed) revokeStaffLogin_(props,id);
    for (const key of migrated) props.deleteProperty(key);
  }
  for (const key of ['WORKLOG_NEW_ID','WORKLOG_NEW_PASSWORD']) props.deleteProperty(key);
  return '웹앱 계정 등록 '+changed.length+'건, 기존 계정 이전 '+migrated.length+'건';
}
function worklogLogin(id,password,remember) {
  id=worklogId_(id);
  if (!id || !validWorklogLoginPassword_(password)) return null;
  return locked_(function () {
    const props=PropertiesService.getScriptProperties();
    const user=worklogAccount_(id);
    const secret=props.getProperty('WORKLOG_SECRET');
    if (!user || !secret) return null;
    const now=Date.now(), key='WORKLOG_FAIL_'+id;
    let limit=JSON.parse(props.getProperty(key) || '{"count":0,"until":0}');
    if (limit.until<=now) limit={count:0,until:now+15*60*1000};
    if (limit.count>=5) return null;
    if (!worklogEqual_(user.hash,worklogHash_(user.salt+password,secret))) {
      limit.count++;
      props.setProperty(key,JSON.stringify(limit));
      return null;
    }
    props.deleteProperty(key);
    return issueWorklogSession_(props,id,user,secret,remember===true,!validWorklogPassword_(password));
  });
}
const WORKLOG_BROWSER_SESSION='WORKLOG_BROWSER_SESSION_';
function browserSessionPrefix_(id) { return WORKLOG_BROWSER_SESSION+id+':'; }
function issueWorklogSession_(props,id,user,secret,remember,passwordChange) {
  const now=Date.now();
  const retained=[];
  for (const [key,raw] of Object.entries(props.getProperties())) {
    if (!key.startsWith(WORKLOG_BROWSER_SESSION)) continue;
    const state=JSON.parse(raw);
    if (state.expires<=now) props.deleteProperty(key);
    else if (key.startsWith(browserSessionPrefix_(id))) retained.push([key,state.created]);
  }
  retained.sort((a,b)=>a[1]-b[1]);
  for (const [key] of retained.slice(0,Math.max(0,retained.length-4))) props.deleteProperty(key);
  const slot=remember?'R':'T', nonce=worklogRandom_();
  const token=id+':'+slot+':'+nonce;
  props.setProperty(browserSessionPrefix_(id)+nonce,JSON.stringify({
    hash:worklogHash_(token,secret),expires:now+(remember?30*24:12)*60*60*1000,
    created:now,passwordChange,credential:user.hash
  }));
  return {token,...worklogSessionView_({id,...user,passwordChange})};
}
function worklogSession_(token) {
  const parts=typeof token==='string' && /^([a-z0-9_.-]{3,40}):([RT]):([a-f0-9]{64})$/.exec(token);
  if (!parts) return null;
  const [,id,slot,nonce]=parts;
  const key=browserSessionPrefix_(id)+nonce;
  const props=PropertiesService.getScriptProperties();
  const raw=props.getProperty(key), secret=props.getProperty('WORKLOG_SECRET');
  if (!raw || !secret) return null;
  const user=worklogAccount_(id);
  if (!user) return null;
  const state=JSON.parse(raw);
  return state.expires>Date.now() && state.credential===user.hash &&
    worklogEqual_(state.hash,worklogHash_(token,secret)) ? {id,key,slot,...user,passwordChange:state.passwordChange} : null;
}
function worklogSessionView_(session) {
  return {id:session.id,admin:session.admin,passwordChange:session.passwordChange,
    pcMaster:worklogPcMaster_(session.id),
    title:session.passwordChange?'':readWorklogTitle_(session.owner),
    profile:session.passwordChange?null:worklogProfile_(session.id)};
}
function worklogChangeOwnPassword(token,password) {
  if (!validWorklogPassword_(password)) throw new Error('비밀번호는 10~64자이며 숫자만 사용할 수 없습니다.');
  return locked_(()=>{
    const session=worklogSession_(token);
    if (!session?.passwordChange) throw new Error('로그인이 만료되었습니다. 다시 로그인해 주세요.');
    const tab=worklogAccounts_();
    const index=worklogAccountRows_(tab).findIndex(row=>worklogId_(row[0])===session.id);
    if (index<0) throw new Error('계정을 확인해 주세요.');
    const props=PropertiesService.getScriptProperties();
    const secret=props.getProperty('WORKLOG_SECRET'), salt=worklogRandom_();
    const hash=worklogHash_(salt+password,secret);
    tab.getRange(index+2,3,1,2).setNumberFormat('@').setValues([[salt,hash]]);
    SpreadsheetApp.flush();
    revokeStaffLogin_(props,session.id);
    return issueWorklogSession_(props,session.id,{...session,hash},secret,session.slot==='R',false);
  });
}
function requireWorklogUser_(token) {
  const session=worklogSession_(token);
  if (!session || session.passwordChange) throw new Error('로그인이 만료되었습니다. 다시 로그인해 주세요.');
  return session.owner;
}
function worklogResume(token) {
  const session=worklogSession_(token);
  return session ? worklogSessionView_(session) : null;
}
function worklogLogout(token) {
  return locked_(function () {
    const session=worklogSession_(token);
    if (session) PropertiesService.getScriptProperties().deleteProperty(session.key);
  });
}


function requireWorklogAdmin_(token) {
  const session=worklogSession_(token);
  if (!session?.admin || session.passwordChange) throw new Error('관리자 권한과 비밀번호 변경 상태를 확인해 주세요.');
  return session;
}
function saveWorklogPcMaster(token,requestedId,expectedSpreadsheetId) {
  return locked_(()=>{
    const admin=requireWorklogAdmin_(token);
    const id=worklogId_(requestedId);
    if (!id || id!==admin.id)
      throw new Error('지정할 ID의 관리자 계정으로 3번 창에 로그인하세요.');
    const props=PropertiesService.getScriptProperties();
    const sheet=dailyTable_().tab.getParent().getId();
    if (expectedSpreadsheetId && expectedSpreadsheetId!==sheet)
      throw new Error('PC 설정과 웹앱의 스프레드시트 ID가 다릅니다.');
    props.setProperties({WORKLOG_LEGACY_OWNER:id,WORKLOG_PC_MASTER_ID:id});
    return {id};
  });
}
const WORKLOG_PROFILE_HEADERS=['입력 위치 횟수','입력 레이블','업무일지 파일 ID','업무일지 파일 위치','기안 입력 위치'];
const WORKLOG_MAX_POSITIONS=30;
const WORKLOG_MAX_EXTRA=WORKLOG_MAX_POSITIONS-3;
const WORKLOG_DEFAULT_LABELS=['보수내용','업무내용 및 슈퍼비전'];
function worklogProfileRow_(id,create=false) {
  const tab=worklogAccounts_();
  const matches=worklogAccountRows_(tab).map((row,i)=>worklogId_(row[0])===id?i+2:0).filter(Boolean);
  const index=matches[0];
  if (matches.length!==1) throw new Error('등록된 직원 ID를 찾지 못했습니다.');
  if (tab.getMaxColumns()<21 && create) tab.insertColumnsAfter(tab.getMaxColumns(),21-tab.getMaxColumns());
  if (tab.getMaxColumns()<21) return {tab,index,values:[]};
  const header=tab.getRange(1,17,1,5);
  const current=header.getDisplayValues()[0];
  if (current.some((item,i)=>item && item!==WORKLOG_PROFILE_HEADERS[i]))
    throw new Error('부하직원 Q~U열의 기존 제목을 확인해 주세요.');
  if (create && current.some((value,i)=>value!==WORKLOG_PROFILE_HEADERS[i])) header.setValues([WORKLOG_PROFILE_HEADERS]);
  return {tab,index,values:tab.getRange(index,17,1,5).getDisplayValues()[0]};
}
function worklogProfile_(id) {
  const {values}=worklogProfileRow_(id);
  const storedCount=Number(values[0]);
  const count=Number.isInteger(storedCount)&&storedCount>=2&&storedCount<=WORKLOG_MAX_POSITIONS?storedCount:3;
  const raw=values[1]?JSON.parse(values[1]):WORKLOG_DEFAULT_LABELS;
  const labels=Array.from({length:count-1},(_,i)=>raw[i]||WORKLOG_DEFAULT_LABELS[i]||'입력 항목 '+(i+1));
  return {count,labels,mapping:values[4]?JSON.parse(values[4]):null};
}
function saveDesktopProfile(token,count,mapping) {
  return locked_(()=>{
    const session=worklogSession_(token);
    if (!session || session.passwordChange)
      throw new Error('업무일지 계정으로 로그인하세요.');
    if (!Number.isInteger(count) || count<2 || count>WORKLOG_MAX_POSITIONS)
      throw new Error('입력 위치 횟수는 날짜 포함 2~30곳입니다.');
    const {tab,index,values}=worklogProfileRow_(session.id,true);
    if (mapping!==null) {
      if (!mapping || typeof mapping.key!=='string' || !Array.isArray(mapping.positions) ||
          mapping.positions.length!==count || !Array.isArray(mapping.labels) || mapping.labels.length!==count-1 ||
          mapping.labels.some(x=>typeof x!=='string' || x.length>80) || JSON.stringify(mapping).length>15000)
        throw new Error('입력 위치와 레이블을 다시 확인해 주세요.');
      values[1]=JSON.stringify(mapping.labels);
      values[4]=JSON.stringify(mapping);
    }
    values[0]=String(count);
    tab.getRange(index,17,1,5).setNumberFormat('@').setValues([values]);
    return worklogProfile_(session.id);
  });
}
function employeeFileRecord_(row) {
  const values=dailyExtra_(row);
  const extra=Array.from({length:WORKLOG_MAX_EXTRA},(_,i)=>values[i]||'');
  return [row[0],row[1],row[2],row[3],row[4],...extra.slice(0,5),row[6],row[15],...extra.slice(5)];
}
function employeeTab_(file) { return file.getSheetByName(DAILY_TAB); }
function ensureEmployeeFileHeaders_(tab) {
  const headings=['업무일자','상신 제목','본문 날짜','기본 내용 1','기본 내용 2',
    '추가 1','추가 2','추가 3','추가 4','추가 5','잡스타 문서번호','이전 문서번호',
    ...Array.from({length:WORKLOG_MAX_EXTRA-5},(_,i)=>'추가 '+(i+6))];
  if (tab.getMaxColumns()<headings.length)
    tab.insertColumnsAfter(tab.getMaxColumns(),headings.length-tab.getMaxColumns());
  if (tab.getRange(1,headings.length).getDisplayValue()!==headings[headings.length-1])
    tab.getRange(1,1,1,headings.length).setValues([headings]);
  return headings;
}
function buildEmployeeArchive_(tab,owner,fileTab) {
  const rows=dailyReadRows_(tab,17).filter(row=>(worklogId_(row[14])||legacyWorklogOwner_())===owner);
  const headings=ensureEmployeeFileHeaders_(fileTab);
  const records=[headings,...rows.map(employeeFileRecord_)];
  if (fileTab.getMaxRows()<records.length) fileTab.insertRowsAfter(fileTab.getMaxRows(),records.length-fileTab.getMaxRows());
  fileTab.getRange(1,1,records.length,headings.length).setNumberFormat('@').setRichTextValues(records.map(
    row=>row.map(value=>SpreadsheetApp.newRichTextValue().setText(String(value??'')).build())));
  if (fileTab.getLastRow()>records.length)
    fileTab.getRange(records.length+1,1,fileTab.getLastRow()-records.length,headings.length).clearContent();
  fileTab.setFrozenRows(1);
}
function ensureEmployeeFile(token) {
  return locked_(()=>{
    const session=worklogSession_(token);
    if (!session || session.passwordChange) throw new Error('로그인이 만료되었습니다. 다시 로그인해 주세요.');
    const {tab,index,values}=worklogProfileRow_(session.id,true);
    const file=values[2]?SpreadsheetApp.openById(values[2]):SpreadsheetApp.create('일자별 업무일지 · '+session.id);
    if (values[2] && employeeTab_(file)?.getLastRow()>0) { ensureEmployeeFileHeaders_(employeeTab_(file)); return true; }
    if (!employeeTab_(file)) file.getSheets()[0].setName(DAILY_TAB);
    if (!values[2]) tab.getRange(index,19,1,2).setNumberFormat('@').setValues([[file.getId(),file.getUrl()]]);
    try { buildEmployeeArchive_(dailyTable_().tab,session.owner,employeeTab_(file)); }
    catch (error) {
      // Preserve the file link so the administrator can find the partially prepared file.
      throw new Error('직원 업무일지 파일을 만들었지만 기존 기록 복사를 확인하지 못했습니다.');
    }
    return true;
  });
}
function updateEmployeeArchiveRow_(row) {
  const owner=worklogId_(row[14]);
  if (!owner) return;
  try {
    const staffTab=worklogAccounts_();
    if (!staffTab || staffTab.getMaxColumns()<19 || staffTab.getLastRow()<2) return;
    const links=staffTab.getRange(2,19,staffTab.getLastRow()-1,1).getDisplayValues();
    const staff=worklogAccountRows_(staffTab);
    for (const [staffIndex,info] of staff.entries()) {
      const id=worklogId_(info[0]);
      if (!id || !info[2] || !info[3] || WORKLOG_RETIRED_ROLES.includes(info[4]) ||
          (worklogId_(info[5])||id)!==owner) continue;
      const fileId=links[staffIndex][0];
      if (!fileId) continue;
      const tab=employeeTab_(SpreadsheetApp.openById(fileId));
      ensureEmployeeFileHeaders_(tab);
      const count=tab.getLastRow()-1;
      const match=count>0?tab.getRange(2,1,count,1).createTextFinder(row[0]).matchEntireCell(true).findNext():null;
      const index=match?match.getRow():Math.max(2,tab.getLastRow()+1);
      if (index>tab.getMaxRows()) tab.insertRowsAfter(tab.getMaxRows(),100);
      const rich=employeeFileRecord_(row).map(value=>SpreadsheetApp.newRichTextValue().setText(String(value??'')).build());
      tab.getRange(index,1,1,rich.length).setNumberFormat('@').setRichTextValues([rich]);
    }
  } catch (error) { console.warn('직원 업무일지 파일 갱신 실패: '+error.message); }
}
function dailyExtra_(row) {
  return row?.[16] ? JSON.parse(row[16]) : [];
}
function worklogConnectionKey_(props) {
  const configured=props.getProperty('WORKLOG_PC_MASTER_ID');
  const master=configured===null?'master':worklogId_(configured);
  return props.getProperty('JOBSTAR_PC_KEY_'+master);
}
function worklogExportPcConnection(token) {
  return locked_(()=>{
    const session=requireWorklogAdmin_(token);
    const {tab}=dailyTable_();
    const props=PropertiesService.getScriptProperties();
    const configured=props.getProperty('WORKLOG_PC_MASTER_ID');
    const master=configured===null?'master':worklogId_(configured);
    if (!master || !worklogAccount_(master)) throw new Error('지정된 PC 실행 계정을 먼저 등록하세요.');
    const name='JOBSTAR_PC_KEY_'+master;
    let connectionKey=worklogConnectionKey_(props);
    if (!connectionKey) {
      connectionKey=worklogRandom_();
      props.setProperty(name,connectionKey);
    }
    if (!/^[a-f0-9]{64}$/.test(connectionKey)) throw new Error('Apps Script의 PC 연결 키 형식을 확인하세요.');
    return {accountId:session.id,spreadsheetId:tab.getParent().getId(),buildId:WORKLOG_BUILD_ID,
      connectionKey,pcMaster:worklogPcMaster_(session.id)};
  });
}
const WORKLOG_RECOVERY_STATES=['결과 확인 필요','저장 진행 중','상신 진행 중'];
function draftRecoveryFingerprint_(row) {
  const secret=PropertiesService.getScriptProperties().getProperty('WORKLOG_SECRET');
  return worklogHash_(JSON.stringify([row[0],row[5],row[6],row[10],row[11],row[14]]),secret);
}
function worklogDraftRecoveryList(token) {
  return locked_(()=>{
    requireWorklogAdmin_(token);
    const legacy=legacyWorklogOwner_();
    return dailyReadRows_(dailyTable_().tab,16).filter(row=>WORKLOG_RECOVERY_STATES.includes(row[10]))
      .map(row=>({owner:worklogId_(row[14])||legacy,date:row[0],document:row[6],
        state:row[10],version:draftRecoveryFingerprint_(row)})).filter(item=>item.owner);
  });
}
function worklogClearDraftState(token,owner,date,resolution,version) {
  if (!['저장됨','상신됨','미반영'].includes(resolution) || !worklogId_(owner) || dailyDateKey_(date)!==date)
    throw new Error('업무일지 ID, 날짜 및 처리 결과를 확인하세요.');
  return locked_(()=>{
    const admin=requireWorklogAdmin_(token);
    const {tab}=dailyTable_();
    const legacy=legacyWorklogOwner_();
    const matches=dailyReadRows_(tab,16).map((row,i)=>({row,i})).filter(({row})=>
      row[0]===date && (worklogId_(row[14])||legacy)===owner);
    if (matches.length!==1) throw new Error('같은 날짜의 업무일지를 한 건으로 확인할 수 없습니다.');
    const {row,i}=matches[0];
    if (!WORKLOG_RECOVERY_STATES.includes(row[10]) || !worklogEqual_(draftRecoveryFingerprint_(row),version))
      throw new Error('처리 상태가 변경되었습니다. 목록을 다시 불러와 주세요.');
    if (resolution!=='미반영' && !row[6]) throw new Error('잡스타 문서번호가 없어 확인 결과를 적용할 수 없습니다.');
    const number=row[6], previous=row[10];
    if (resolution==='상신됨') releaseSubmittedDraft_(row);
    else {
      row[10]=resolution==='저장됨'?'저장 완료':'';
      row[11]='';
    }
    dailyWrite_(tab,i+2,row);
    const cell=tab.getRange(i+2,11);
    const entry=[worklogAccountTime_(),admin.id,date,number,previous,resolution].join(' · ');
    cell.setNote([cell.getNote(),entry].filter(Boolean).join('\n').slice(-40000));
    return true;
  });
}
function staffAccounts_(tab) {
  return worklogAccountRows_(tab).map(row=>({id:worklogId_(row[0]),role:row[4],registered:Boolean(row[2]&&row[3])}));
}
function worklogStaff(token) {
  requireWorklogAdmin_(token);
  return staffAccounts_(worklogAccounts_()).filter(user=>user.id && user.registered && user.role!=='관리자' && !WORKLOG_RETIRED_ROLES.includes(user.role))
    .map(user=>user.id);
}
function revokeStaffLogin_(props,id) {
  for (const prefix of ['WORKLOG_FAIL_','WORKLOG_SESSION_R_','WORKLOG_SESSION_T_'])
    props.deleteProperty(prefix+id);
  for (const key of props.getKeys())
    if (key.startsWith(browserSessionPrefix_(id))) props.deleteProperty(key);
}
function worklogAccountTime_() {
  return Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd HH:mm:ss');
}
function worklogChangeStaff(token,action,oldId,id,password) {
  return locked_(function () {
    requireWorklogAdmin_(token);
    oldId=worklogId_(oldId);
    id=worklogId_(id);
    const tab=worklogAccounts_();
    const rows=worklogAccountRows_(tab);
    const match=key=>rows.findIndex(row=>worklogId_(row[0])===key);
    const oldIndex=oldId ? match(oldId) : -1;
    const old=rows[oldIndex];
    const props=PropertiesService.getScriptProperties();
    if (action!=='create' && (!old || (old[4]==='관리자' || WORKLOG_RETIRED_ROLES.includes(old[4])) || !old[2] || !old[3]))
      throw new Error('수정하거나 삭제할 직원 계정을 확인해 주세요.');
    if (!['create','update','delete'].includes(action)) throw new Error('작업을 확인해 주세요.');
    const now=worklogAccountTime_();
    const retiring=action==='delete' || (action==='update' && id!==oldId);
    if (action!=='delete') {
      if (!id || ((action==='create' || id!==oldId) && match(id)>=0))
        throw new Error('ID 형식을 확인해 주세요. 사용 중이거나 삭제한 ID는 등록할 수 없습니다.');
      if ((action==='create' || password!=='') && !validWorklogPassword_(password))
        throw new Error('비밀번호는 10~64자로 입력하고 숫자만 사용하지 마세요.');
      const salt=password ? worklogRandom_() : old[2];
      const hash=password ? worklogHash_(salt+password,props.getProperty('WORKLOG_SECRET')) : old[3];
      const index=action==='update' && id===oldId ? oldIndex+2 : tab.getLastRow()+1;
      if (index>tab.getMaxRows()) tab.insertRowsAfter(tab.getMaxRows(),1);
      tab.getRange(index,1,1,8).setNumberFormat('@').setValues([[
        id,'',salt,hash,'직원',old ? worklogId_(old[5]) || oldId : id,old?.[6] || now,''
      ]]);
    }
    if (retiring)
      tab.getRange(oldIndex+2,1,1,8).setValues([[oldId,'','','',action==='delete'?'퇴사':'ID 변경',old[5],old[6],now]]);
    SpreadsheetApp.flush();
    if (oldId) revokeStaffLogin_(props,oldId);
    if (id && id!==oldId) revokeStaffLogin_(props,id);
    return staffAccounts_(tab).filter(user=>user.id && user.registered && user.role!=='관리자' && !WORKLOG_RETIRED_ROLES.includes(user.role))
      .map(user=>user.id);
  });
}

// 업무일지 조회·저장 및 기존 기록 통합
const DAILY_TAB = '일자별 업무일지';
const DAILY_COLUMNS = ['업무일자','상신 제목','본문 날짜','보수내용','업무내용 및 슈퍼비젼','버전','잡스타 문서번호','입력한 버전','새 기안 연결 대기','저장 처리 ID','잡스타 처리 상태','처리 키'];

const DAILY_TITLE_TAB = '업무일지 설정';
const DAILY_DEFAULT_TITLE = '시설관리업무일지';

function worklogTitleRow_(tab,id) {
  const last=tab.getLastRow();
  if (last<3) return 0;
  const index=tab.getRange(3,1,last-2,1).getDisplayValues().findIndex(row=>row[0]===id);
  return index<0 ? 0 : index+3;
}
function readWorklogTitle_(id) {
  const tab=worklogBook_().getSheetByName(DAILY_TITLE_TAB);
  if (!tab) return DAILY_DEFAULT_TITLE;
  const row=worklogTitleRow_(tab,id);
  const title=row ? tab.getRange(row,2).getDisplayValue() : '';
  return title.trim() || tab.getRange('B2').getDisplayValue().trim() || DAILY_DEFAULT_TITLE;
}
function saveDailyTitle(token,title) {
  if (typeof title !== 'string' || !title.trim() || title.trim().length > 85 || /[\r\n]/.test(title))
    throw new Error('기본 제목을 한 줄, 85자 이내로 입력해 주세요.');
  title=title.trim();
  return locked_(function () {
    const id=requireWorklogUser_(token);
    const book=worklogBook_();
    const tab=book.getSheetByName(DAILY_TITLE_TAB);
    if (!tab) throw new Error('시트 구성이 맞지 않습니다. Apps Script 편집기에서 AUTO를 실행한 뒤 기존 웹앱 배포를 새 버전으로 갱신해 주세요.');
    dailyWrite_(tab,worklogTitleRow_(tab,id) || Math.max(3,tab.getLastRow()+1),[id,title]);
    return title;
  });
}
function dailyTitleColumns_(tab,index,row) {
  if (!row) return;
  const suffix = format_(row[0],'').title;
  const match = /\(\d{4}\.\d{2}\.\d{2}\([일월화수목금토]\)\)?$/.exec(row[1]);
  const values = [match ? row[1].slice(0,match.index).trimEnd() : row[1], suffix];
  const range = tab.getRange(index,12,1,2);
  const current = range.getDisplayValues()[0];
  if (current[0]===values[0] && current[1]===values[1]) return;
  range.setNumberFormat('@').setRichTextValues([values.map(value =>
    SpreadsheetApp.newRichTextValue().setText(value).build())]);
}

function dailyTable_() {
  const tab=worklogBook_().getSheetByName(DAILY_TAB);
  if (!tab)
    throw Object.assign(new Error('일자별 업무일지 시트가 없습니다. AUTO를 실행해 주세요.'),{code:'DAILY_TAB_MISSING'});
  if (tab.getMaxColumns()<15 || tab.getRange(1,11).getDisplayValue()!=='처리 키' || tab.getRange(1,14).getDisplayValue()!=='업무일지 ID')
    throw Object.assign(new Error('일자별 업무일지의 열 구성이 맞지 않습니다. AUTO를 실행해 주세요.'),{code:'DAILY_SCHEMA_MISMATCH'});
  return {tab};
}
function dailyDateKey_(text) {
  const parts = /^\s*(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*[.일]?\s*$/.exec(text);
  if (!parts || +parts[1]<1900) return '';
  const [,year,month,day] = parts;
  const iso = [year,month.padStart(2,'0'),day.padStart(2,'0')].join('-');
  return new Date(Date.UTC(+year,+month-1,+day)).toISOString().slice(0,10)===iso ? iso : '';
}
function sortWorklogDailySheet_(tab) {
  SpreadsheetApp.flush();
  const count=tab.getLastRow()-1;
  if (count<2) return;
  const dates=tab.getRange(2,1,count,1).getValues();
  const zone=tab.getParent().getSpreadsheetTimeZone();
  dates.forEach(([value],index)=>{
    const key=value instanceof Date ? Utilities.formatDate(value,zone,'yyyy-MM-dd') : dailyDateKey_(String(value));
    if (key && key!==value) tab.getRange(index+2,1).setNumberFormat('@').setValue(key);
  });
  SpreadsheetApp.flush();
  tab.getRange(2,1,count,tab.getLastColumn()).sort([
    {column:14,ascending:true},
    {column:1,ascending:false},
  ]);
}
function dailyReadRows_(tab,width,start=2,count=tab.getLastRow()-start+1) {
  if (count<=0) return [];
  if (tab.getName()!==DAILY_TAB) return tab.getRange(start,1,count,width).getDisplayValues();
  // Keep the original wire order so the PC can read the same response fields.
  const states=PropertiesService.getScriptProperties().getProperties();
  const rows=tab.getRange(start,1,count,tab.getMaxColumns()>=16?16:15).getDisplayValues().map(row=>
    [...row.slice(0,10),'',...row.slice(10,15),row[15]||'']);
  const dates = tab.getRange(start,1,count,1).getValues();
  const zone = tab.getParent().getSpreadsheetTimeZone();
  rows.forEach((row,index) => {
    const value = dates[index][0];
    const date = value instanceof Date ? Utilities.formatDate(value,zone,'yyyy-MM-dd') : dailyDateKey_(row[0]);
    if (date) row[0] = date;
    row[10]=states[worklogStateKey_(row)] || '';
  });
  return rows.map(row=>row.slice(0,width));
}
function worklogStateKey_(row) {
  return 'WORKLOG_DRAFT_STATE_'+(row[6] || (row[14]||legacyWorklogOwner_())+'_'+row[0]);
}
function dailyWrite_(tab,index,row) {
  if (index>tab.getMaxRows()) tab.insertRowsAfter(tab.getMaxRows(),100);
  let stateKey='', state='';
  if (tab.getName()===DAILY_TAB) {
    const padded=Array.from({length:16},(_,i)=>row[i] ?? '');
    const extra=row[16];
    stateKey=worklogStateKey_(padded);
    state=padded[10];
    row=[...padded.slice(0,10),...padded.slice(11)];
    if (extra!==undefined) {
      if (tab.getMaxColumns()<16) tab.insertColumnsAfter(tab.getMaxColumns(),16-tab.getMaxColumns());
      const header=tab.getRange(1,16);
      if (!header.getDisplayValue()) header.setValue('추가 입력 내용');
      if (header.getDisplayValue()!=='추가 입력 내용') throw new Error('일자별 업무일지 P열의 기존 제목을 확인하세요.');
      row.push(extra);
    }
  }
  const rich=row.map(value=>SpreadsheetApp.newRichTextValue().setText(String(value)).build());
  tab.getRange(index,1,1,row.length).setNumberFormat('@').setRichTextValues([rich]);
  if (stateKey) {
    const props=PropertiesService.getScriptProperties();
    if (state) props.setProperty(stateKey,state);
    else props.deleteProperty(stateKey);
  }
}
function dailyText_(text) {
  return text.replace(/\r\n?/g,'\n').trim();
}
function dailyJoin_(previous,added) {
  return [dailyText_(previous),dailyText_(added)].filter(Boolean).join('\n');
}
function dailyFind_(tab,date,owner) {
  const legacy=legacyWorklogOwner_();
  const count=tab.getLastRow()-1;
  const zone=tab.getParent().getSpreadsheetTimeZone();
  const dates=count>0?tab.getRange(2,1,count,1).getValues():[];
  const matches=[];
  dates.forEach(([value],offset)=>{
    const match=value instanceof Date?Utilities.formatDate(value,zone,'yyyy-MM-dd'):dailyDateKey_(String(value));
    if (match!==date) return;
    const index=offset+2, [row]=dailyReadRows_(tab,17,index,1);
    if (worklogId_(row[14])===owner || (!row[14].trim() && owner===legacy)) matches.push({row,index});
  });
  if (matches.length>1) throw new Error('같은 ID와 날짜에 업무일지가 두 줄 이상 있습니다.');
  if (!matches.length) return {index:tab.getLastRow()+1,row:null};
  const {index,row}=matches[0];
  if (row[10].replace(/\s/g,'')==='상신완료') {
    releaseSubmittedDraft_(row);
    dailyWrite_(tab,index,row);
  }
  if (!row[2].trim()) row[2]=format_(date,'').dateLabel;
  if (!row[5]) row[5]='1';
  if (row[14]!==owner) tab.getRange(index,14).setNumberFormat('@').setValue(owner);
  row[14]=owner;
  dailyTitleColumns_(tab,index,row);
  return {index,row};
}
function dailyPublic_(row) {
  return row ? {title:row[1],repair:row[3],work:row[4],revision:Number(row[5]),extra:dailyExtra_(row)} : null;
}
function getDailyLog(date,token) {
  const owner=requireWorklogUser_(token);
  format_(date,'업무일지');
  return locked_(function () {
    const tables=dailyTable_();
    return dailyPublic_(dailyFind_(tables.tab,date,owner).row);
  });
}
function saveDailyLog(data,token) {
  const owner=requireWorklogUser_(token);
  if (!data || !/^[a-f0-9-]{36}$/i.test(data.id) ||
      !['append','replace'].includes(data.mode) ||
      [data.prefix,data.repair,data.work].some(value=>typeof value!=='string') ||
      !data.prefix.trim() || data.prefix.length>100 ||
      [data.repair,data.work].some(value=>value.length>45000))
    throw new Error('업무일지 입력값을 확인해 주세요.');
  const extra=data.extra??[];
  if (!Array.isArray(extra) || extra.length>WORKLOG_MAX_EXTRA || extra.some(x=>typeof x!=='string'||x.length>6000))
    throw new Error('추가 입력칸의 글자 수를 확인해 주세요.');
  if (data.mode==='append' && ![data.repair,data.work,...extra].some(value=>value.trim()))
    throw new Error('추가할 내용을 입력해 주세요.');
  const labels = format_(data.date,data.prefix.trim());
  if (labels.title.length>100) throw new Error('제목이 100자를 넘습니다. 제목 앞부분을 줄여 주세요.');
  return locked_(function () {
    const tables=dailyTable_();
    const {index,row}=dailyFind_(tables.tab,data.date,owner);
    const next=row || [data.date,labels.title,labels.dateLabel,'','','0','','','','[]','','','','',owner];
    const ids=JSON.parse(next[9] || '[]');
    if (ids.includes(data.id)) return dailyPublic_(next);
    if (data.mode==='replace' && Number(next[5])!==data.expected)
      throw new Error('다른 곳에서 먼저 수정했습니다. 기존 내용을 다시 불러온 뒤 수정해 주세요.');
    const title=data.mode==='append' && row ? row[1] : labels.title;
    const repair=data.mode==='append' ? dailyJoin_(next[3],data.repair) : dailyText_(data.repair);
    const work=data.mode==='append' ? dailyJoin_(next[4],data.work) : dailyText_(data.work);
    if ([repair,work].some(value=>value.length>45000))
      throw new Error('이 날짜의 본문이 너무 깁니다. 기존 내용을 불러와 정리해 주세요.');
    if (!repair && !work && !extra.some(value=>value.trim())) throw new Error('업무 내용을 하나 이상 입력해 주세요.');
    const existingExtra=dailyExtra_(next);
    const mergedExtra=Array.from({length:Math.max(extra.length,existingExtra.length)},(_,i)=>
      i>=extra.length?existingExtra[i]:data.mode==='append'?dailyJoin_(existingExtra[i]||'',extra[i]):dailyText_(extra[i]));
    const encodedExtra=JSON.stringify(mergedExtra);
    if (encodedExtra.length>45000 || mergedExtra.some(x=>x.length>6000)) throw new Error('추가 입력 내용이 너무 깁니다.');
    if (title!==next[1] || repair!==next[3] || work!==next[4] || encodedExtra!==JSON.stringify(existingExtra))
      next[5]=String(Number(next[5])+1);
    next[16]=encodedExtra;
    next[1]=title; next[3]=repair; next[4]=work;
    if (ids.length>=1200) throw new Error('이 날짜의 저장 기록 한도에 도달했습니다.');
    ids.push(data.id); next[9]=JSON.stringify(ids);
    dailyWrite_(tables.tab,index,next);
    dailyTitleColumns_(tables.tab,index,next);
    if (!row) sortWorklogDailySheet_(tables.tab);
    updateEmployeeArchiveRow_(next);
    return dailyPublic_(next);
  });
}
function dailyPc_(request,owner) {
  const tables=dailyTable_();
  const tab=tables.tab;
  if (request.action==='dailyNext') {
    const skipped=Array.isArray(request.skip) ? request.skip.slice(0,500) : [];
    const legacy=legacyWorklogOwner_();
    const rows=dailyReadRows_(tab,15).filter(row=>(worklogId_(row[14])===owner || (!row[14].trim() && owner===legacy)) && row[5]!==row[7] && !skipped.includes(row[0]) &&
      !['상신 완료','결과 확인 필요','저장 진행 중','상신 진행 중'].includes(row[10]));
    const row=rows.find(row=>!row[8] || row[6]) || rows[0];
    return {ok:true,daily:row?row.slice(0,9):null};
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(request.date) ||
      !/^[a-f0-9-]{36}$/i.test(request.token)) return {ok:false,code:'BAD_STATUS'};
  const {index,row}=dailyFind_(tab,request.date,owner);
  if (request.action==='dailyGet') return {ok:true,daily:row};
  if (!row) return {ok:false,code:'ROW_CHANGED'};
  if (request.action==='dailyResetDraft') {
    if (!row[6] || row[6]!==request.docNo || row[5]!==request.revision || row[8] || row[11] ||
        !['','저장 완료'].includes(row[10]))
      return {ok:false,code:'ROW_CHANGED'};
    releaseSubmittedDraft_(row);
    dailyWrite_(tab,index,row);
    return {ok:true,daily:row};
  }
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
    if (request.success===true && row[10]==='상신 진행 중') releaseSubmittedDraft_(row);
    else row[10]=request.success===true?'저장 완료':'결과 확인 필요';
    row[11]='';
  } else if (request.action==='dailyClaim') {
    if (row[6] || row[8] || row[5]!==request.revision) return {ok:false,code:'ROW_CHANGED'};
    row[8]=request.token;
  } else if (request.action==='dailyBind') {
    if (row[6] || row[8]!==request.token || row[15]===request.docNo || !/^\d{1,30}$/.test(request.docNo))
      return {ok:false,code:'ROW_CHANGED'};
    const existing=dailyReadRows_(tab,15).some(other=>other[6]===request.docNo);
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
  if (request.action==='dailyBind' || request.action==='dailyEnd') updateEmployeeArchiveRow_(row);
  return {ok:true};
}

function releaseSubmittedDraft_(row) {
  if (row[6]) {
    PropertiesService.getScriptProperties().deleteProperty(worklogStateKey_(row));
    row[15]=row[6];
  }
  for (const column of [6,7,10,11]) row[column]='';
}
function mobileMergeText_(current,incoming) {
  const old=dailyText_(current), added=dailyText_(incoming);
  if (!old || old===added) return added;
  if (!added || ('\n'+old+'\n').includes('\n'+added+'\n')) return old;
  if (('\n'+added+'\n').includes('\n'+old+'\n')) return added;
  return null;
}

function mergeMobileWorklog_(tab,mobile,owner,pending) {
  if (!mobile || !mobile.getLastRow()) return 0;
  if (JSON.stringify(mobile.getRange(1,1,1,HEADERS.length).getDisplayValues()[0])!==JSON.stringify(HEADERS)) {
    pending.push('기존 모바일 시트 형식 확인');
    return 0;
  }
  const sourceRows=dailyReadRows_(mobile,HEADERS.length);
  if (!sourceRows.length) return 0;
  if (!owner) {
    pending.push('이전 일지 담당자 WORKLOG_LEGACY_OWNER 설정 필요');
    return 0;
  }

  const groups=new Map();
  const timezone=mobile.getParent().getSpreadsheetTimeZone();
  const dates=mobile.getRange(2,2,sourceRows.length,1).getValues();
  for (const [index,row] of sourceRows.entries()) {
    if (!row.some(Boolean)) continue;
    const date=dates[index][0] instanceof Date
      ? Utilities.formatDate(dates[index][0],timezone,'yyyy-MM-dd') : dailyDateKey_(row[1]);
    if (!date) { pending.push('모바일 시트 '+(index+2)+'행의 날짜 확인'); continue; }
    const group=groups.get(date)||[];
    group.push(row);
    groups.set(date,group);
  }

  const ownedRows=new Map();
  for (const [index,row] of dailyReadRows_(tab,16).entries()) {
    if (worklogId_(row[14])!==owner && row[14].trim()) continue;
    const matches=ownedRows.get(row[0])||[];
    matches.push({index:index+2,row});
    ownedRows.set(row[0],matches);
  }

  let count=0;
  for (const [date,logs] of groups) {
    const matches=ownedRows.get(date)||[];
    if (matches.length>1) { pending.push(date+' 같은 ID의 날짜 중복'); continue; }
    const existing=matches[0];
    const current=existing?.row;
    const row=current ? [...current] : [date,logs[0][2],logs[0][3]||format_(date,'').dateLabel,'','','1','','','','[]','','','','',owner,''];
    const docs=[...new Set([row[6],...logs.map(log=>log[8])].filter(Boolean))];
    const merge=(at,source)=>mobileMergeText_(row[at],logs.map(log=>dailyText_(log[source])).filter(Boolean).join('\n'));
    const repair=merge(3,4), work=merge(4,5);
    if (docs.length>1 || repair===null || work===null || repair.length>45000 || work.length>45000) {
      pending.push(date+' 본문 또는 문서번호 비교 필요');
      continue;
    }
    const changed=repair!==row[3] || work!==row[4];
    if (current && changed && (row[11] || row[10]==='상신 완료' || row[10]==='결과 확인 필요')) {
      pending.push(date+' 잡스타 처리 상태 확인');
      continue;
    }
    row[3]=repair;
    row[4]=work;
    row[6]=docs[0]||'';
    row[14]=owner;
    if (current && changed) row[5]=String((Number(row[5])||1)+1);
    const mobileStates=logs.map(log=>log[7]);
    if (mobileStates.includes('상신 완료')) releaseSubmittedDraft_(row);
    else if (mobileStates.some(state=>state==='결과 확인 필요' || state.includes('진행 중'))) row[10]='결과 확인 필요';
    else if (!row[10] && row[6] && mobileStates.includes('저장 완료')) row[10]='저장 완료';
    const index=existing?.index || tab.getLastRow()+1;
    dailyWrite_(tab,index,row);
    dailyTitleColumns_(tab,index,row);
    count++;
  }
  return count;
}

// 내장 웹 화면. 이 파일 하나로 서버와 화면을 배포합니다.
const WORKLOG_WEB_HTML = [
  "<!doctype html>\n",
  "<html lang=\"ko\">\n",
  "<head><base target=\"_top\"><meta charset=\"utf-8\">\n",
  "<style>\n",
  "*{box-sizing:border-box}body{margin:0;background:#f1f6f5;color:#18312f;font:16px system-ui,sans-serif}\n",
  "main{max-width:570px;margin:auto;padding:24px 16px}h1{font-size:25px;margin:0 0 18px}\n",
  "form{background:white;padding:18px;border:1px solid #cbdcd8;border-radius:16px}\n",
  "label,summary{display:block;font-weight:650;margin:16px 0 7px}input,textarea,button{font:inherit}\n",
  "input,textarea{width:100%;padding:10px;border:1px solid #829a97;border-radius:8px;color:inherit;background:#fff}\n",
  "textarea{min-height:94px;resize:vertical}.calendar{display:grid;grid-template-columns:repeat(7,1fr);gap:4px;text-align:center}\n",
  ".calendar span{font-size:13px;padding:6px 0}.calendar button,.month button{border:0;border-radius:7px;background:#edf4f3;color:#18312f;min-height:40px;cursor:pointer}\n",
  ".calendar button[aria-pressed=true],#save{background:#155e55;color:white}.month{display:flex;align-items:center;justify-content:space-between;margin:4px 0 8px}\n",
  ".month button{min-width:44px}output{display:block;padding:11px;background:#edf4f3;border-radius:8px;overflow-wrap:anywhere}\n",
  "#save{border:0;border-radius:8px;padding:12px;width:100%;margin-top:14px;font-weight:bold}button:disabled{opacity:.55}fieldset{border:0;margin:0;padding:0;min-width:0}#status{margin:12px 0 0;white-space:pre-wrap}\n",
  ".title-settings{margin:0 0 14px}.title-settings label{margin-top:0}#preview{margin-bottom:12px}\n",
  ".title-controls{display:flex;gap:8px;align-items:center}.title-controls input{flex:1;min-width:0}\n",
  ".title-controls button{white-space:nowrap;padding:10px;border:1px solid #829a97;border-radius:8px;background:white;color:inherit}\n",
  "#title-status{min-height:1em;margin:6px 0 0;font-size:13px}\n",
  "#staff-grid,#transfer-grid{width:100%;border-collapse:collapse;background:white}\n",
  "#staff-grid th,#transfer-grid th,#staff-grid td,#transfer-grid td{border:1px solid #cbdcd8;padding:8px;text-align:left}\n",
  "#staff-grid td:has(button),#transfer-grid td:has(button){padding:0}\n",
  "#staff-grid td button,#transfer-grid td button{display:block;width:100%;padding:8px;border:0;background:transparent;text-align:left;color:inherit}\n",
  "#staff-grid td button[aria-pressed=true],#transfer-grid td button[aria-pressed=true]{background:#155e55;color:white}\n",
  ".staff-actions{display:flex;gap:8px;margin-top:12px}\n",
  "#login-button{background:#155e55;color:white;border:0;border-radius:8px;padding:10px 18px;min-width:105px;font-weight:650}\n",
  "#login-button:disabled{opacity:.8}\n",
  "#login-status{min-height:1.3em;margin:10px 0 0;color:#274842}\n",
  "#login-progress-wrap:not([hidden]){display:flex;align-items:center;gap:10px;margin-top:12px}\n",
  "#login-progress{flex:1;width:100%;height:12px;accent-color:#155e55}\n",
  "#login-percent{display:inline;padding:0;background:none;min-width:4ch;text-align:right;font-variant-numeric:tabular-nums}\n",
  ".app-version{margin-left:8px;color:#536b67;font-size:13px}\n",
  "</style></head>\n",
  "<body>\n",
  "<main id=\"login\">\n",
  "<form id=\"login-form\">\n",
  "<span class=\"app-version\">웹앱 1.0.1-r16-4F8AC1</span>\n",
  "<label for=\"login-id\">아이디</label>\n",
  "<input id=\"login-id\" name=\"username\" autocomplete=\"username\" maxlength=\"40\" required>\n",
  "<label for=\"login-password\">비밀번호</label>\n",
  "<input id=\"login-password\" name=\"password\" type=\"password\" autocomplete=\"current-password\" minlength=\"2\" maxlength=\"64\" required>\n",
  "<label><input id=\"remember\" type=\"checkbox\" style=\"width:auto\"> 로그인 정보 기억</label>\n",
  "<button id=\"login-button\" type=\"submit\">로그인</button>\n",
  "<div id=\"login-progress-wrap\" hidden>\n",
  "<progress id=\"login-progress\" value=\"0\" max=\"100\" aria-label=\"로그인 응답 대기 경과율\"></progress>\n",
  "<output id=\"login-percent\" aria-hidden=\"true\">0%</output>\n",
  "</div>\n",
  "<p id=\"login-status\" role=\"status\"></p>\n",
  "</form></main>\n",
  "<form id=\"password-change\" hidden><label for=\"changed-password\">새 비밀번호 (10~64자, 숫자만 불가)</label>\n",
  "<input id=\"changed-password\" type=\"password\" autocomplete=\"new-password\" minlength=\"10\" maxlength=\"64\" required>\n",
  "<button type=\"submit\">비밀번호 변경</button> <button type=\"button\" id=\"cancel-password-change\">로그인으로 돌아가기</button><p id=\"password-status\" role=\"status\"></p></form>\n",
  "<main id=\"workspace\" hidden>\n",
  "<div id=\"desktop-draft-actions\" hidden>\n",
  "<button id=\"desktop-draft-save\" type=\"button\">저장</button>\n",
  "<button id=\"desktop-draft-submit\" type=\"button\">상신</button>\n",
  "</div>\n",
  "<button type=\"button\" id=\"logout\">로그아웃</button><span class=\"app-version\">웹앱 1.0.1-r16-4F8AC1</span>\n",
  "<section class=\"title-settings\" aria-label=\"업무일지 제목 설정\">\n",
  "<label for=\"preview\">상신 제목</label><output id=\"preview\"></output>\n",
  "<label for=\"prefix\">제목</label>\n",
  "<div class=\"title-controls\"><input id=\"prefix\" maxlength=\"85\" value=\"시설관리업무일지\">\n",
  "<button type=\"button\" id=\"save-title\">제목저장</button></div>\n",
  "<p id=\"title-status\" role=\"status\"></p>\n",
  "</section>\n",
  "<form id=\"form\"><fieldset id=\"fields\">\n",
  "<div class=\"month\"><button type=\"button\" id=\"prev\" aria-label=\"이전 달\">‹</button><strong id=\"month\" aria-live=\"polite\"></strong><button type=\"button\" id=\"next\" aria-label=\"다음 달\">›</button></div>\n",
  "<div class=\"calendar\" id=\"calendar\" aria-label=\"업무일자 선택\"></div>\n",
  "<label for=\"repair\">보수내용</label><textarea id=\"repair\" maxlength=\"45000\"></textarea>\n",
  "<label for=\"work\">업무내용 및 슈퍼비젼</label><textarea id=\"work\" maxlength=\"45000\"></textarea><div id=\"extra-fields\"></div>\n",
  "<button type=\"button\" id=\"load\">기존 내용 다시 불러오기</button>\n",
  "<button type=\"button\" id=\"append\" hidden>이 날짜에 새 내용 추가</button>\n",
  "<button id=\"save\">이 날짜에 내용 추가</button>\n",
  "</fieldset><p id=\"status\" role=\"status\"></p></form>\n",
  "<p>빌드 "+WORKLOG_BUILD_ID+"</p>\n",
  "<section id=\"staff-admin\" hidden>\n",
  "<button type=\"button\" id=\"pc-export\" hidden>내보내기</button><p id=\"pc-export-status\" role=\"status\"></p>\n",
  "<h2>잡스타 처리 상태 확인</h2><button type=\"button\" id=\"recovery-load\">목록 새로고침</button>\n",
  "<select id=\"recovery-item\" aria-label=\"확인할 업무일지\"></select>\n",
  "<select id=\"recovery-result\" aria-label=\"잡스타에서 확인한 결과\"><option>저장됨</option><option>상신됨</option><option>미반영</option></select>\n",
  "<button type=\"button\" id=\"recovery-apply\">확인 결과 적용</button><p id=\"recovery-status\" role=\"status\"></p>\n",
  "<h2>직원 계정 관리</h2>\n",
  "<form id=\"staff-form\">\n",
  "<table id=\"staff-grid\" aria-label=\"직원 계정 목록\">\n",
  "<thead><tr><th scope=\"col\">ID</th><th scope=\"col\">비밀번호</th></tr></thead>\n",
  "<tbody id=\"staff-rows\"></tbody>\n",
  "</table>\n",
  "<div id=\"staff-editor\" hidden>\n",
  "<label for=\"staff-id\">ID</label>\n",
  "<input id=\"staff-id\" maxlength=\"40\" autocomplete=\"off\">\n",
  "<label for=\"staff-password\">새 비밀번호</label>\n",
  "<input id=\"staff-password\" type=\"password\" minlength=\"10\" maxlength=\"64\" autocomplete=\"new-password\">\n",
  "<button type=\"submit\" id=\"staff-save\">저장</button>\n",
  "<button type=\"button\" id=\"staff-cancel\">취소</button>\n",
  "</div>\n",
  "<div class=\"staff-actions\">\n",
  "<button type=\"button\" id=\"staff-add\">추가</button>\n",
  "<button type=\"button\" id=\"staff-edit\" disabled>수정</button>\n",
  "<button type=\"button\" id=\"staff-delete\" disabled>삭제</button>\n",
  "</div>\n",
  "<p id=\"staff-status\" role=\"status\"></p>\n",
  "</form>\n",
  "<h2>자료 이관</h2>\n",
  "<form id=\"transfer-form\">\n",
  "<div style=\"overflow-x:auto\">\n",
  "<table id=\"transfer-grid\" aria-label=\"자료 이관 요청\">\n",
  "<thead><tr><th scope=\"col\">전임자 ID</th><th scope=\"col\">후임자 ID</th><th scope=\"col\">퇴사일</th><th scope=\"col\">연결일</th><th scope=\"col\">이관 종료일</th><th scope=\"col\">결과</th></tr></thead>\n",
  "<tbody id=\"transfer-rows\"></tbody>\n",
  "</table></div>\n",
  "<div id=\"transfer-editor\" hidden>\n",
  "<label for=\"transfer-from\">전임자 ID</label><input id=\"transfer-from\" maxlength=\"40\" required>\n",
  "<label for=\"transfer-to\">후임자 ID</label><input id=\"transfer-to\" maxlength=\"40\" required>\n",
  "<label for=\"transfer-stage\">요청 단계</label>\n",
  "<select id=\"transfer-stage\"><option>미리보기</option><option>이관</option></select>\n",
  "<button type=\"submit\" id=\"transfer-save\">요청 저장</button>\n",
  "<button type=\"button\" id=\"transfer-cancel\">취소</button>\n",
  "</div>\n",
  "<div class=\"staff-actions\">\n",
  "<button type=\"button\" id=\"transfer-add\">추가</button>\n",
  "<button type=\"button\" id=\"transfer-edit\" disabled>수정</button>\n",
  "<button type=\"button\" id=\"transfer-delete\" disabled>삭제</button>\n",
  "</div>\n",
  "<p>부하직원 시트 O열에 전임자 퇴사일을 입력한 뒤 AUTO를 실행하세요.</p>\n",
  "<p id=\"transfer-status\" role=\"status\"></p>\n",
  "</form></section></main>\n",
  "<script>\n",
  "const get = id => document.getElementById(id);\n",
  "let sessionToken = \"\";\n",
  "const weekdays = '일월화수목금토';\n",
  "const pad = value => String(value).padStart(2,'0');\n",
  "const iso = (year,month,day) => year+'-'+pad(month+1)+'-'+pad(day);\n",
  "let selected = new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Seoul',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());\n",
  "const start = selected.split('-').map(Number);\n",
  "let month = new Date(Date.UTC(start[0],start[1]-1,1));\n",
  "let pending = null;\n",
  "let editing = null;\n",
  "let dirty = false;\n",
  "function showWorklogProfile(profile) {\n",
  "  if (!profile) return;\n",
  "  const workLabel=document.querySelector('label[for=work]');\n",
  "  document.querySelector('label[for=repair]').textContent=profile.labels[0] || '내용';\n",
  "  workLabel.textContent=profile.labels[1] || '업무내용 및 슈퍼비전';\n",
  "  workLabel.hidden=get('work').hidden=profile.count<3;\n",
  "  get('extra-fields').replaceChildren(...profile.labels.slice(2).map((title,index)=>{\n",
  "    const label=document.createElement('label'), box=document.createElement('textarea');\n",
  "    label.textContent=title; box.maxLength=6000; box.ariaLabel=title; box.oninput=()=>{dirty=true;};\n",
  "    const pair=document.createElement('div'); pair.append(label,box); return pair;\n",
  "  }));\n",
  "}\n",
  "const extraBoxes=()=>[...get('extra-fields').querySelectorAll('textarea')];\n",
  "function resetEditor() {\n",
  "  editing = null;\n",
  "  pending = null;\n",
  "  dirty = false;\n",
  "  get('repair').value = '';\n",
  "  get('work').value = '';\n",
  "  extraBoxes().forEach(box=>{box.value='';});\n",
  "  get('append').hidden = true;\n",
  "  get('save').textContent = '이 날짜에 내용 추가';\n",
  "}\n",
  "function fillEditor(result) {\n",
  "  resetEditor();\n",
  "  if (result) {\n",
  "    editing = result.revision;\n",
  "    get('repair').value = result.repair;\n",
  "    get('work').value = result.work;\n",
  "    extraBoxes().forEach((box,i)=>{box.value=result.extra?.[i]||'';});\n",
  "    get('append').hidden = false;\n",
  "    get('save').textContent = '기존 내용 수정 저장';\n",
  "  }\n",
  "  preview();\n",
  "}\n",
  "window.jobstarShowWorkday = (date, result) => {\n",
  "  if (!sessionToken || dirty || get('fields').disabled || !/^\\d{4}-\\d{2}-\\d{2}$/.test(date)) return;\n",
  "  const [year,monthIndex] = date.split('-').map(Number);\n",
  "  selected = date;\n",
  "  month = new Date(Date.UTC(year,monthIndex-1,1));\n",
  "  fillEditor(result);\n",
  "  render();\n",
  "  get('status').textContent = date+(result ? ' · 저장된 내용을 불러왔습니다.' : ' · 저장된 내용이 없습니다.');\n",
  "};\n",
  "function loadDay() {\n",
  "  get('fields').disabled = true;\n",
  "  get('status').textContent = selected+' · 불러오는 중…';\n",
  "  google.script.run.withSuccessHandler(result => {\n",
  "    fillEditor(result);\n",
  "    get('status').textContent = selected+(result ? ' · 저장된 내용을 불러왔습니다.' : ' · 저장된 내용이 없습니다.');\n",
  "    get('fields').disabled = false;\n",
  "  }).withFailureHandler(error => {\n",
  "    if (endExpiredSession(error)) return;\n",
  "    get('status').textContent = selected+' · 조회 실패: '+error.message;\n",
  "    get('fields').disabled = false;\n",
  "  }).getDailyLog(selected,sessionToken);\n",
  "}\n",
  "function discardEdits() {\n",
  "  return !dirty || confirm('저장하지 않은 입력을 지우고 계속할까요?');\n",
  "}\n",
  "get('load').onclick = () => { if (discardEdits()) loadDay(); };\n",
  "get('append').onclick = () => {\n",
  "  if (!discardEdits()) return;\n",
  "  resetEditor();\n",
  "  get('status').textContent = selected+' · 이 날짜에 추가할 내용을 입력하세요.';\n",
  "};\n",
  "for (const id of ['repair','work']) get(id).oninput = () => { dirty = true; };\n",
  "function preview() {\n",
  "  const [y,m,d] = selected.split('-');\n",
  "  const weekday = weekdays[new Date(Date.UTC(+y,+m-1,+d)).getUTCDay()];\n",
  "  get('preview').textContent = get('prefix').value.trim()+'('+y+'.'+m+'.'+d+'('+weekday+')';\n",
  "}\n",
  "function render() {\n",
  "  const year = month.getUTCFullYear(), index = month.getUTCMonth(), calendar = get('calendar');\n",
  "  get('month').textContent = year+'년 '+(index+1)+'월';\n",
  "  calendar.replaceChildren();\n",
  "  for (const name of weekdays) calendar.append(Object.assign(document.createElement('span'),{textContent:name}));\n",
  "  for (let i=0;i<month.getUTCDay();i++) calendar.append(document.createElement('span'));\n",
  "  const days = new Date(Date.UTC(year,index+1,0)).getUTCDate();\n",
  "  for (let day=1;day<=days;day++) {\n",
  "    const date = iso(year,index,day), button = document.createElement('button');\n",
  "    button.type = 'button';\n",
  "    button.textContent = day;\n",
  "    button.setAttribute('aria-label',date);\n",
  "    button.setAttribute('aria-pressed',String(date===selected));\n",
  "    button.onclick = () => {\n",
  "      if (!discardEdits()) return;\n",
  "      if (date!==selected) resetEditor();\n",
  "      selected = date;\n",
  "      render();\n",
  "      const accountId=get('workspace').dataset.accountId;\n",
  "      if (sessionToken && accountId && window.top!==window) {\n",
  "        window.top.postMessage({event:'jobstar-date-committed',date,accountId},'https://script.google.com');\n",
  "      }\n",
  "      loadDay();\n",
  "    };\n",
  "    calendar.append(button);\n",
  "  }\n",
  "  preview();\n",
  "}\n",
  "get('prev').onclick = () => { month.setUTCMonth(month.getUTCMonth()-1); render(); };\n",
  "get('next').onclick = () => { month.setUTCMonth(month.getUTCMonth()+1); render(); };\n",
  "get('prefix').oninput = preview;\n",
  "function setTitleBusy(busy) {\n",
  "  get('prefix').disabled = busy;\n",
  "  get('save-title').disabled = busy;\n",
  "}\n",
  "function showSavedTitle(title) {\n",
  "  get('prefix').value = title;\n",
  "  preview();\n",
  "  setTitleBusy(false);\n",
  "}\n",
  "function titleFailure(error) {\n",
  "  if (endExpiredSession(error)) return;\n",
  "  get('title-status').textContent = error.message;\n",
  "  setTitleBusy(false);\n",
  "}\n",
  "get('save-title').onclick = () => {\n",
  "  const title = get('prefix').value.trim();\n",
  "  if (!title) {\n",
  "    get('title-status').textContent = '기본 제목을 입력해 주세요.';\n",
  "    return;\n",
  "  }\n",
  "  setTitleBusy(true);\n",
  "  get('title-status').textContent = '스프레드시트에 제목 저장 중…';\n",
  "  google.script.run.withSuccessHandler(saved => {\n",
  "    showSavedTitle(saved);\n",
  "    get('title-status').textContent = '스프레드시트에 제목을 저장했습니다.';\n",
  "  }).withFailureHandler(titleFailure).saveDailyTitle(sessionToken,title);\n",
  "};\n",
  "const rememberedKey = 'jobstar-worklog-login-v1';\n",
  "const deniedMessage = '권한이 없습니다. 관리자에게 문의하세요';\n",
  "function rememberedToken(value) {\n",
  "  try {\n",
  "    if (value===undefined) return localStorage.getItem(rememberedKey);\n",
  "    if (value && !desktopAttached) localStorage.setItem(rememberedKey,value);\n",
  "    else localStorage.removeItem(rememberedKey);\n",
  "  } catch (_) {}\n",
  "  return null;\n",
  "}\n",
  "function endExpiredSession(error) {\n",
  "  if (!error.message.includes('로그인이 만료되었습니다.')) return false;\n",
  "  rememberedToken('');\n",
  "  showLogin('로그인이 만료되었습니다. 다시 로그인해 주세요.');\n",
  "  return true;\n",
  "}\n",
  "function showLogin(message='') {\n",
  "  postDesktopSession('');\n",
  "  get('password-change').hidden=true;\n",
  "  get('changed-password').value='';\n",
  "  sessionToken='';\n",
  "  resetEditor();\n",
  "  get('fields').disabled=false;\n",
  "  get('staff-admin').hidden=true;\n",
  "  get('staff-password').value='';\n",
  "  get('workspace').hidden=true;\n",
  "  delete get('workspace').dataset.accountId;\n",
  "  get('login').hidden=false;\n",
  "  loginState(message);\n",
  "}\n",
  "function enterWorkspace(result,token) {\n",
  "  sessionToken=token;\n",
  "  activePcProfile=result.passwordChange?null:result.profile;\n",
  "  pcSessionAllowed=!!result.pcMaster && !result.passwordChange;\n",
  "  pcExportAllowed=!!result.admin && !result.passwordChange;\n",
  "  postDesktopSession(result.passwordChange?'':token);\n",
  "  get('pc-export').hidden=!desktopAttached || !pcExportAllowed;\n",
  "  get('login-password').value='';\n",
  "  get('login').hidden=true;\n",
  "  get('password-change').hidden=!result.passwordChange;\n",
  "  if (result.passwordChange) return;\n",
  "  get('workspace').dataset.accountId=result.id;\n",
  "  get('workspace').hidden=false;\n",
  "  showSavedTitle(result.title);\n",
  "  showWorklogProfile(result.profile);\n",
  "  google.script.run.withFailureHandler(error=>{get('title-status').textContent=error.message;}).ensureEmployeeFile(token);\n",
  "  get('staff-admin').hidden=!result.admin;\n",
  "  if (result.admin) {\n",
  "    google.script.run.withSuccessHandler(renderStaff).withFailureHandler(staffError).worklogStaff(token);\n",
  "    loadTransfers();\n",
  "    loadRecovery();\n",
  "  }\n",
  "  render();\n",
  "  loadDay();\n",
  "}\n",
  "let desktopAttached=false, pcSessionAllowed=false, pcExportAllowed=false, activePcProfile=null;\n",
  "function postDesktopSession(token) {\n",
  "  if (desktopAttached) window.top.postMessage({event:'jobstar-pc-session',session:token,canPair:pcExportAllowed,canOperate:pcSessionAllowed,profile:activePcProfile},'https://script.google.com');\n",
  "}\n",
  "get('cancel-password-change').onclick=()=>{rememberedToken(''); showLogin();};\n",
  "get('password-change').onsubmit=event=>{\n",
  "  event.preventDefault();\n",
  "  const form=event.currentTarget, button=form.querySelector('[type=submit]'), token=sessionToken;\n",
  "  if (button.disabled) return;\n",
  "  button.disabled=true;\n",
  "  const remembered=!!rememberedToken();\n",
  "  google.script.run.withSuccessHandler(result=>{\n",
  "    button.disabled=false; if (sessionToken!==token) return;\n",
  "    get('changed-password').value=''; rememberedToken(remembered?result.token:''); enterWorkspace(result,result.token);\n",
  "  }).withFailureHandler(error=>{button.disabled=false; get('password-status').textContent=error.message;})\n",
  "    .worklogChangeOwnPassword(token,get('changed-password').value);\n",
  "};\n",
  "let recoveryItems=[];\n",
  "function loadRecovery() {\n",
  "  const token=sessionToken, status=get('recovery-status');\n",
  "  get('recovery-apply').disabled=true; status.textContent='목록을 확인하는 중입니다.';\n",
  "  google.script.run.withSuccessHandler(items=>{\n",
  "    if (sessionToken!==token) return; recoveryItems=items;\n",
  "    get('recovery-item').replaceChildren(...items.map((item,index)=>new Option([item.date,item.owner,item.document,item.state].join(' · '),index)));\n",
  "    get('recovery-apply').disabled=!items.length; status.textContent=items.length?items.length+'건':'확인이 필요한 업무일지가 없습니다.';\n",
  "  }).withFailureHandler(error=>{if (sessionToken===token) status.textContent=error.message;}).worklogDraftRecoveryList(token);\n",
  "}\n",
  "get('recovery-load').onclick=loadRecovery;\n",
  "get('recovery-apply').onclick=()=>{\n",
  "  const item=recoveryItems[get('recovery-item').selectedIndex], token=sessionToken, button=get('recovery-apply');\n",
  "  const result=get('recovery-result').value;\n",
  "  if (!item || button.disabled || !confirm('PC 작업을 멈추고 잡스타에서 확인한 결과가 '+result+' 맞습니까?')) return;\n",
  "  button.disabled=true;\n",
  "  google.script.run.withSuccessHandler(()=>{if (sessionToken===token) loadRecovery();})\n",
  "    .withFailureHandler(error=>{if (sessionToken===token) {button.disabled=false; get('recovery-status').textContent=error.message;}})\n",
  "    .worklogClearDraftState(token,item.owner,item.date,result,item.version);\n",
  "};\n",
  "let staffSelection=null;\n",
  "let staffAction='';\n",
  "let staffBusy=false;\n",
  "function updateStaffActions() {\n",
  "  get('staff-add').disabled=staffBusy;\n",
  "  get('staff-edit').disabled=staffBusy || !staffSelection;\n",
  "  get('staff-delete').disabled=staffBusy || !staffSelection;\n",
  "  get('staff-save').disabled=staffBusy;\n",
  "}\n",
  "function renderStaff(ids) {\n",
  "  staffSelection=null;\n",
  "  closeStaffEditor();\n",
  "  const rows=ids.map(id=>{\n",
  "    const row=document.createElement('tr');\n",
  "    for (const label of [id,'••••']) {\n",
  "      const cell=row.insertCell();\n",
  "      const button=document.createElement('button');\n",
  "      button.type='button';\n",
  "      button.textContent=label;\n",
  "      button.setAttribute('aria-label',label===id?id:id+' 비밀번호');\n",
  "      button.setAttribute('aria-pressed','false');\n",
  "      button.onclick=()=>{\n",
  "        if (staffBusy) return;\n",
  "        staffSelection?.button.setAttribute('aria-pressed','false');\n",
  "        staffSelection={id,button};\n",
  "        button.setAttribute('aria-pressed','true');\n",
  "        closeStaffEditor();\n",
  "      };\n",
  "      cell.append(button);\n",
  "    }\n",
  "    return row;\n",
  "  });\n",
  "  if (!rows.length) {\n",
  "    const row=document.createElement('tr');\n",
  "    const cell=row.insertCell();\n",
  "    cell.colSpan=2;\n",
  "    cell.textContent='등록된 직원 계정이 없습니다.';\n",
  "    rows.push(row);\n",
  "  }\n",
  "  get('staff-rows').replaceChildren(...rows);\n",
  "}\n",
  "function closeStaffEditor() {\n",
  "  staffAction='';\n",
  "  get('staff-editor').hidden=true;\n",
  "  get('staff-password').value='';\n",
  "  updateStaffActions();\n",
  "}\n",
  "function openStaffEditor(action) {\n",
  "  staffAction=action;\n",
  "  get('staff-editor').hidden=false;\n",
  "  get('staff-id').value=action==='update'?staffSelection.id:'';\n",
  "  get('staff-id').required=true;\n",
  "  get('staff-password').value='';\n",
  "  get('staff-password').required=action==='create';\n",
  "  get('staff-password').placeholder=action==='update'?'변경할 때만 입력':'';\n",
  "  get('staff-id').focus();\n",
  "}\n",
  "function staffError(error) {\n",
  "  staffBusy=false;\n",
  "  updateStaffActions();\n",
  "  if (endExpiredSession(error)) return;\n",
  "  get('staff-status').textContent=error.message;\n",
  "}\n",
  "function changeStaff(action) {\n",
  "  staffBusy=true;\n",
  "  updateStaffActions();\n",
  "  const old=action==='create'?'':staffSelection.id;\n",
  "  google.script.run.withSuccessHandler(ids=>{\n",
  "    staffBusy=false;\n",
  "    renderStaff(ids);\n",
  "    get('staff-status').textContent=action==='delete'?'계정을 삭제했습니다.':'계정을 저장했습니다.';\n",
  "  }).withFailureHandler(staffError).worklogChangeStaff(\n",
  "    sessionToken,action,old,get('staff-id').value,get('staff-password').value);\n",
  "}\n",
  "get('staff-add').onclick=()=>openStaffEditor('create');\n",
  "get('staff-edit').onclick=()=>openStaffEditor('update');\n",
  "get('staff-cancel').onclick=closeStaffEditor;\n",
  "get('staff-form').onsubmit=event=>{\n",
  "  event.preventDefault();\n",
  "  if (staffAction && !staffBusy) changeStaff(staffAction);\n",
  "};\n",
  "get('staff-delete').onclick=()=>{\n",
  "  if (staffSelection && confirm(staffSelection.id+' 계정을 삭제할까요?')) changeStaff('delete');\n",
  "};\n",
  "let transferSelected=null;\n",
  "let transferMode='';\n",
  "let transferBusy=false;\n",
  "function updateTransferActions() {\n",
  "  get('transfer-add').disabled=transferBusy;\n",
  "  get('transfer-edit').disabled=transferBusy || !transferSelected;\n",
  "  get('transfer-delete').disabled=transferBusy || !transferSelected;\n",
  "  get('transfer-save').disabled=transferBusy;\n",
  "}\n",
  "function closeTransferEditor() {\n",
  "  transferMode='';\n",
  "  get('transfer-editor').hidden=true;\n",
  "  updateTransferActions();\n",
  "}\n",
  "function renderTransfers(records) {\n",
  "  transferSelected=null;\n",
  "  transferBusy=false;\n",
  "  closeTransferEditor();\n",
  "  const rows=records.map(record=>{\n",
  "    const row=document.createElement('tr');\n",
  "    for (const value of [record.from,record.to,\n",
  "      record.departure||'—',record.linked||'—',record.end||'—',\n",
  "      record.result || record.action || '대기']) {\n",
  "      const button=document.createElement('button');\n",
  "      button.type='button';\n",
  "      button.textContent=value;\n",
  "      button.setAttribute('aria-pressed','false');\n",
  "      button.onclick=()=>{\n",
  "        if (transferBusy) return;\n",
  "        transferSelected?.button.setAttribute('aria-pressed','false');\n",
  "        transferSelected={record,button};\n",
  "        button.setAttribute('aria-pressed','true');\n",
  "        closeTransferEditor();\n",
  "      };\n",
  "      row.insertCell().append(button);\n",
  "    }\n",
  "    return row;\n",
  "  });\n",
  "  if (!rows.length) {\n",
  "    const row=document.createElement('tr'), cell=row.insertCell();\n",
  "    cell.colSpan=6;\n",
  "    cell.textContent='등록된 이관 요청이 없습니다.';\n",
  "    rows.push(row);\n",
  "  }\n",
  "  get('transfer-rows').replaceChildren(...rows);\n",
  "}\n",
  "function transferFailure(error) {\n",
  "  transferBusy=false;\n",
  "  updateTransferActions();\n",
  "  if (!endExpiredSession(error)) get('transfer-status').textContent=error.message;\n",
  "}\n",
  "function loadTransfers() {\n",
  "  transferBusy=true;\n",
  "  updateTransferActions();\n",
  "  google.script.run.withSuccessHandler(renderTransfers).withFailureHandler(transferFailure)\n",
  "    .worklogTransferGrid(sessionToken);\n",
  "}\n",
  "function openTransferEditor(mode) {\n",
  "  const record=mode==='update'?transferSelected.record:{};\n",
  "  transferMode=mode;\n",
  "  for (const field of ['from','to']) get('transfer-'+field).value=record[field]||'';\n",
  "  get('transfer-stage').value='미리보기';\n",
  "  get('transfer-stage').options[1].disabled=!record.ready;\n",
  "  get('transfer-editor').hidden=false;\n",
  "  get('transfer-from').focus();\n",
  "}\n",
  "function changeTransfer(mode) {\n",
  "  transferBusy=true;\n",
  "  updateTransferActions();\n",
  "  const request={previous:mode==='create'?'':transferSelected.record.from,stage:get('transfer-stage').value};\n",
  "  for (const field of ['from','to']) request[field]=get('transfer-'+field).value;\n",
  "  google.script.run.withSuccessHandler(records=>{\n",
  "    renderTransfers(records);\n",
  "    get('transfer-status').textContent=mode==='delete'?'요청을 삭제했습니다.':'요청을 저장했습니다. AUTO를 실행하세요.';\n",
  "  }).withFailureHandler(transferFailure).worklogChangeTransfer(sessionToken,mode,request);\n",
  "}\n",
  "get('transfer-add').onclick=()=>openTransferEditor('create');\n",
  "get('transfer-edit').onclick=()=>openTransferEditor('update');\n",
  "get('transfer-cancel').onclick=closeTransferEditor;\n",
  "get('transfer-delete').onclick=()=>{\n",
  "  if (transferSelected && confirm('이관 요청을 삭제할까요?')) changeTransfer('delete');\n",
  "};\n",
  "get('transfer-form').onsubmit=event=>{\n",
  "  event.preventDefault();\n",
  "  if (transferMode && !transferBusy) changeTransfer(transferMode);\n",
  "};\n",
  "let loginAttempt=0;\n",
  "let loginTimer;\n",
  "let loginProgressTimer;\n",
  "function displayLoginProgress(percent) {\n",
  "  get('login-progress').value=percent;\n",
  "  get('login-percent').textContent=percent+'%';\n",
  "}\n",
  "function loginState(message='',busy=false) {\n",
  "  const button=get('login-button');\n",
  "  button.disabled=busy;\n",
  "  button.textContent=busy?'로그인 중…':'로그인';\n",
  "  get('login-status').textContent=message;\n",
  "}\n",
  "function requestLogin(action,args,onResult) {\n",
  "  const manual=action==='worklogLogin';\n",
  "  const attempt=++loginAttempt;\n",
  "  clearTimeout(loginTimer);\n",
  "  clearInterval(loginProgressTimer);\n",
  "  const waitMs=manual?20000:8000;\n",
  "  const startedAt=Date.now();\n",
  "  get('login-progress-wrap').hidden=false;\n",
  "  displayLoginProgress(0);\n",
  "  loginProgressTimer=setInterval(()=>{\n",
  "    displayLoginProgress(Math.min(95,Math.floor((Date.now()-startedAt)*100/waitMs)));\n",
  "  },200);\n",
  "  loginState(manual?'아이디와 비밀번호를 확인하는 중입니다.':'저장된 로그인 정보를 확인하는 중입니다. 직접 로그인할 수도 있습니다.',manual);\n",
  "  const finish=(result,error)=>{\n",
  "    if (attempt!==loginAttempt) return;\n",
  "    ++loginAttempt;\n",
  "    clearTimeout(loginTimer);\n",
  "    clearInterval(loginProgressTimer);\n",
  "    get('login-progress-wrap').hidden=true;\n",
  "    loginState();\n",
  "    if (error) { showLogin(error); return; }\n",
  "    try { onResult(result); }\n",
  "    catch (_) { showLogin('로그인 화면을 열지 못했습니다. 다시 시도해 주세요.'); }\n",
  "  };\n",
  "  loginTimer=setTimeout(()=>finish(null,'로그인 응답이 늦습니다. 다시 로그인해 주세요.'),waitMs);\n",
  "  try {\n",
  "    const runner=google.script.run.withSuccessHandler(result=>finish(result))\n",
  "      .withFailureHandler(error=>finish(null,'로그인 연결 오류 · '+(error?.message||'다시 시도해 주세요.')));\n",
  "    runner[action](...args);\n",
  "  } catch (_) {\n",
  "    finish(null,'웹앱 연결을 시작하지 못했습니다. 페이지를 새로고침한 뒤 다시 시도해 주세요.');\n",
  "  }\n",
  "}\n",
  "get('login-form').onsubmit=event=>{\n",
  "  event.preventDefault();\n",
  "  if (get('login-button').disabled) return;\n",
  "  const remember=!desktopAttached && get('remember').checked;\n",
  "  requestLogin('worklogLogin',[get('login-id').value,get('login-password').value,remember],result=>{\n",
  "    if (!result) { showLogin(deniedMessage); return; }\n",
  "    rememberedToken(remember?result.token:'');\n",
  "    enterWorkspace(result,result.token);\n",
  "  });\n",
  "};\n",
  "window.addEventListener('message',event=>{\n",
  "  if (event.source!==window.top || event.origin!=='https://script.google.com' ||\n",
  "      !event.data) return;\n",
  "  if (event.data.event==='jobstar-save-pc-profile' && desktopAttached) { savePcProfile(event.data); return; }\n",
  "  if (event.data.event==='jobstar-auto-pair') { exportPcConnection(true); return; }\n",
  "  if (event.data.event==='jobstar-save-pc-master' && desktopAttached) { savePcMaster(event.data); return; }\n",
  "  if (event.data.event!=='jobstar-desktop-attached') return;\n",
  "  get('desktop-draft-actions').hidden=false;\n",
  "  desktopAttached=true;\n",
  "  rememberedToken('');\n",
  "  get('remember').checked=false; get('remember').disabled=true;\n",
  "  get('pc-export').hidden=!pcExportAllowed;\n",
  "  if (sessionToken && !get('workspace').hidden) postDesktopSession(sessionToken);\n",
  "});\n",
  "function savePcProfile(data) {\n",
  "  const token=sessionToken; if (!token || get('workspace').hidden) return;\n",
  "  google.script.run.withSuccessHandler(profile=>{\n",
  "    if (sessionToken!==token) return; activePcProfile=profile;\n",
  "    if (!dirty) {showWorklogProfile(profile); loadDay();}\n",
  "    postDesktopSession(token);\n",
  "    window.top.postMessage({event:'jobstar-pc-profile-result',message:'직원별 입력 위치 설정을 저장했습니다.'},'https://script.google.com');\n",
  "  }).withFailureHandler(error=>{get('title-status').textContent=error.message; window.top.postMessage({event:'jobstar-pc-profile-result',message:error.message},'https://script.google.com');})\n",
  "    .saveDesktopProfile(token,data.count,data.mapping??null);\n",
  "}\n",
  "function savePcMaster(data) {\n",
  "  const token=sessionToken;\n",
  "  const report=message=>window.top.postMessage({event:'jobstar-pc-master-result',message},'https://script.google.com');\n",
  "  if (!token || !pcExportAllowed) { report('3번 창에서 지정할 관리자 ID로 로그인하세요.'); return; }\n",
  "  google.script.run.withSuccessHandler(result=>{\n",
  "    if (sessionToken!==token) return;\n",
  "    pcSessionAllowed=true; postDesktopSession(token);\n",
  "    report(result.id+' · Apps Script 속성 2개 저장 완료');\n",
  "    exportPcConnection();\n",
  "  }).withFailureHandler(error=>{if(sessionToken===token) report(error.message);})\n",
  "    .saveWorklogPcMaster(token,data.masterId,data.spreadsheetId);\n",
  "}\n",
  "function exportPcConnection(automatic=false) {\n",
  "  const token=sessionToken, button=get('pc-export'), status=get('pc-export-status');\n",
  "  if (!token || !pcExportAllowed || button.disabled || button.hidden || get('staff-admin').hidden) return;\n",
  "  button.disabled=true; status.textContent='PC 연결 설정을 확인하는 중입니다.';\n",
  "  google.script.run.withSuccessHandler(settings=>{\n",
  "    button.disabled=false;\n",
  "    if (sessionToken!==token) return;\n",
  "    window.top.postMessage({event:'jobstar-connection-export',...settings,session:token,automatic},'https://script.google.com');\n",
  "    status.textContent='PC로 전달했습니다. 저장 결과는 PC 하단 상태줄에서 확인하세요.';\n",
  "  }).withFailureHandler(error=>{\n",
  "    button.disabled=false;\n",
  "    if (sessionToken===token) status.textContent=error.message;\n",
  "  }).worklogExportPcConnection(token);\n",
  "}\n",
  "get('pc-export').onclick=()=>exportPcConnection();\n",
  "if (window.top!==window)\n",
  "  window.top.postMessage({event:'jobstar-desktop-ready'},'https://script.google.com');\n",
  "for (const action of ['save','submit']) {\n",
  "  get('desktop-draft-'+action).onclick=()=>{\n",
  "    const accountId=get('workspace').dataset.accountId;\n",
  "    if (sessionToken && accountId && window.top!==window)\n",
  "      window.top.postMessage({event:'jobstar-draft-action',action,date:selected,accountId},'https://script.google.com');\n",
  "  };\n",
  "}\n",
  "get('logout').onclick=()=>{\n",
  "  if (!discardEdits()) return;\n",
  "  const token=sessionToken;\n",
  "  get('logout').disabled=true;\n",
  "  google.script.run.withSuccessHandler(()=>{\n",
  "    rememberedToken('');\n",
  "    get('login-password').value='';\n",
  "    showLogin();\n",
  "    get('logout').disabled=false;\n",
  "  }).withFailureHandler(error=>{\n",
  "    get('status').textContent='로그아웃 실패 · '+error.message;\n",
  "    get('logout').disabled=false;\n",
  "  }).worklogLogout(token);\n",
  "};\n",
  "const remembered=rememberedToken();\n",
  "if (remembered) {\n",
  "  requestLogin('worklogResume',[remembered],result=>{\n",
  "    if (result) { enterWorkspace(result,remembered); return; }\n",
  "    rememberedToken('');\n",
  "    showLogin(deniedMessage);\n",
  "  });\n",
  "}\n",
  "get('form').onsubmit = event => {\n",
  "  event.preventDefault();\n",
  "  const entry = {date:selected,mode:editing===null?'append':'replace',expected:editing,prefix:get('prefix').value.trim(),repair:get('repair').value,work:get('work').value,extra:extraBoxes().map(box=>box.value)};\n",
  "  if (!entry.prefix || ![entry.repair,entry.work,...entry.extra].some(value=>value.trim())) {\n",
  "    get('status').textContent = '제목과 두 내용 칸 중 하나 이상을 입력해 주세요.';\n",
  "    return;\n",
  "  }\n",
  "  const key = JSON.stringify(entry);\n",
  "  if (!pending || pending.key !== key) pending = {key,id:crypto.randomUUID()};\n",
  "  get('fields').disabled = true;\n",
  "  get('status').textContent = '저장 중…';\n",
  "  google.script.run.withSuccessHandler(result => {\n",
  "    get('status').textContent = '시트 저장 완료\\n'+result.title;\n",
  "    fillEditor(result);\n",
  "    get('fields').disabled = false;\n",
  "  }).withFailureHandler(error => {\n",
  "    if (endExpiredSession(error)) return;\n",
  "    get('status').textContent = '저장 결과를 확인하지 못했습니다. '+error.message;\n",
  "    get('fields').disabled = false;\n",
  "  }).saveDailyLog({...entry,id:pending.id},sessionToken);\n",
  "};\n",
  "render();\n",
  "</script></body></html>\n",
].join('');
// END OF AUTO.gs
